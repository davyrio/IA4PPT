import { LLMSettings } from '../state/settings';
import { PlanDoc } from '../planner/plan';
import { TemplateProfile } from '../template/profile';
import { buildDeck, Deck, DeckItem } from './deck';
import { writeSlideContent } from './content';
import { AnySpec } from './specs';
import { compose, hasTodo, labelledParas, mix, Style } from './compose';
import { addBox, addSlide, fitSize, KEEP_ZONES, mapZones, para, Para, setZone } from './office';

export interface BuildProgress {
  phase: 'writing' | 'building' | 'done';
  /** Diapositives créées / à créer */
  built: number;
  total: number;
  /** Contenus rédigés / à rédiger */
  written: number;
  toWrite: number;
  current?: string;
}

export interface BuildResult {
  created: number;
  firstSlideId?: string;
  /** Diapositives qui contiennent des éléments « [à compléter] » */
  todo: string[];
  /** Diapositives créées sans contenu détaillé (échec de la rédaction) */
  failed: { title: string; error: string }[];
  ms: number;
}

const CONCURRENCY = 4;

function styleFor(profile: TemplateProfile, accent: string, deck: Deck): Style {
  const sw = profile.palette.accents.find((a) => a.hex === accent);
  const rotation = deck.items.filter((i): i is Extract<DeckItem, { kind: 'section' }> => i.kind === 'section').map((i) => i.accent);
  return {
    heading: profile.fonts.heading || 'Arial',
    body: profile.fonts.body || 'Arial',
    text: '#1A1A1A',
    accent,
    onAccent: sw?.textOn ?? '#FFFFFF',
    tint: mix(accent, '#FFFFFF', 0.86),
    panel: '#F3F3F3',
    rule: '#D0D0D0',
    muted: '#595959',
    dark: '#1A1A1A',
    rotation: [...new Set(rotation)],
  };
}

/** Remplissage des zones d'une diapositive « à zones » ; renvoie les clés remplies. */
function fillZones(item: DeckItem, zones: Map<string, PowerPoint.Shape>, spec: AnySpec | undefined, deck: Deck): Set<string> {
  const filled = new Set<string>();
  const put = (key: string, paras: Para[] | string) => {
    const s = zones.get(key);
    if (!s) return false;
    setZone(s, typeof paras === 'string' ? [para(paras)] : paras);
    filled.add(key);
    return true;
  };
  put('footer', deck.footer);
  switch (item.kind) {
    case 'cover':
      put('title', item.title);
      put('subtitle', item.subtitle);
      break;
    case 'agenda':
      put('title', 'Sommaire');
      put('numbers', item.entries.map((e) => para(e.num)));
      if (!put('items', item.entries.map((e) => para(e.title)))) put('body', item.entries.map((e) => para(`${e.num}  ${e.title}`)));
      break;
    case 'section':
      put('title', item.title);
      put('number', item.num);
      break;
    case 'content': {
      put('title', item.title);
      const message = item.slide.message;
      const withMessage = (paras: Para[]) => (zones.has('subtitle') || !message ? paras : [para([{ t: message, bold: true }]), ...paras]);
      put('subtitle', message);
      if (!spec) break;
      if (spec.pattern === 'bullets' || spec.pattern === 'imageText') put(zones.has('body') ? 'body' : 'text1', withMessage(labelledParas(spec.spec.points)));
      if (spec.pattern === 'gallery') spec.spec.items.forEach((x, i) => put(`caption${i + 1}`, x.caption));
      if (spec.pattern === 'quote') {
        put('quote', [para(`« ${spec.spec.quote} »`), para([{ t: spec.spec.author, bold: true }])]);
        put('figure', [para(spec.spec.figure), para(spec.spec.figureLabel)]);
        put('list', spec.spec.points.map((p) => para(p)));
      }
      break;
    }
  }
  return filled;
}

export async function renderItem(item: DeckItem, deck: Deck, profile: TemplateProfile, spec: AnySpec | undefined, fallbackText?: string): Promise<string> {
  return PowerPoint.run(async (ctx) => {
    const layout = item.layout ?? deck.frame;
    if (!layout?.layoutId) throw new Error('Aucune disposition utilisable dans le masque');
    const slide = await addSlide(ctx, profile.master.id, layout);
    const zones = await mapZones(ctx, slide, layout);
    const composed = item.kind === 'content' && (item.composed || layout === deck.frame);
    const filled = fillZones(item, zones, composed ? undefined : spec, deck);

    // Zones restées vides : supprimées (sauf pied de page, numéro et images à venir)
    for (const [key, shape] of zones) if (!filled.has(key) && !KEEP_ZONES.test(key)) shape.delete();

    if (item.kind === 'content' && composed) {
      const st = styleFor(profile, item.accent, deck);
      const m = profile.messageArea;
      if (item.slide.message)
        addBox(slide.shapes, m, [para(item.slide.message)], { font: st.body, size: fitSize([item.slide.message], m.w, m.h - 0.2, 15, 11), bold: true, color: st.text, name: 'inexia-message' });
      if (spec) compose(slide.shapes, profile.contentArea, spec, st);
      else if (fallbackText) addBox(slide.shapes, profile.contentArea, [para(fallbackText)], { font: st.body, size: 14, color: st.muted, name: 'inexia-fallback' });
    }

    slide.tags.add('INEXIA_KIND', item.kind);
    if (item.kind === 'content') {
      slide.tags.add('INEXIA_PLAN_SLIDE', item.slide.id);
      slide.tags.add('INEXIA_PATTERN', item.slide.pattern);
      if (spec) slide.tags.add('INEXIA_SPEC', JSON.stringify(spec.spec).slice(0, 30000));
    }
    await ctx.sync();
    return slide.id;
  });
}

/** Première diapositive vide d'une présentation neuve : supprimée à la fin. */
async function emptyStarter(): Promise<string | undefined> {
  try {
    return await PowerPoint.run(async (ctx) => {
      const slides = ctx.presentation.slides.load('items/id');
      await ctx.sync();
      if (slides.items.length !== 1) return undefined;
      const shapes = slides.items[0].shapes.load('items/type');
      await ctx.sync();
      if (shapes.items.some((s) => s.type !== PowerPoint.ShapeType.placeholder)) return undefined;
      const texts = shapes.items.map((s) => s.textFrame.load('hasText'));
      await ctx.sync();
      return texts.some((t) => t.hasText) ? undefined : slides.items[0].id;
    });
  } catch {
    return undefined;
  }
}

/**
 * Crée la présentation : rédige le contenu de chaque diapositive (en parallèle), puis crée les
 * diapositives dans l'ordre, à la fin de la présentation ouverte.
 */
export async function buildPresentation(opts: {
  plan: PlanDoc;
  profile: TemplateProfile;
  settings: LLMSettings;
  brief: string;
  signal?: AbortSignal;
  onProgress?: (p: BuildProgress) => void;
}): Promise<BuildResult> {
  const t0 = performance.now();
  const { plan, profile } = opts;
  const deck = buildDeck(plan, profile);
  const contents = deck.items.filter((i): i is Extract<DeckItem, { kind: 'content' }> => i.kind === 'content');
  const progress: BuildProgress = { phase: 'writing', built: 0, total: deck.items.length, written: 0, toWrite: contents.length };
  const emit = (patch: Partial<BuildProgress>) => opts.onProgress?.({ ...Object.assign(progress, patch) });
  emit({});

  // Rédaction en parallèle (au plus CONCURRENCY appels à la fois), dans l'ordre du déroulé
  const specs = new Map<string, Promise<AnySpec>>();
  let next = 0;
  const waiters: (() => void)[] = [];
  let running = 0;
  const slot = () => (running < CONCURRENCY ? Promise.resolve() : new Promise<void>((r) => waiters.push(r)));
  for (const c of contents) {
    const p = (async () => {
      await slot();
      running++;
      try {
        return await writeSlideContent({ settings: opts.settings, plan, slide: c.slide, brief: opts.brief, signal: opts.signal });
      } finally {
        running--;
        waiters.shift()?.();
        emit({ written: ++next });
      }
    })();
    p.catch(() => undefined);
    specs.set(c.slide.id, p);
  }

  const starter = await emptyStarter();
  const result: BuildResult = { created: 0, todo: [], failed: [], ms: 0 };
  for (const item of deck.items) {
    if (opts.signal?.aborted) throw new DOMException('Arrêté', 'AbortError');
    let spec: AnySpec | undefined;
    let fallback: string | undefined;
    if (item.kind === 'content') {
      emit({ phase: progress.written < progress.toWrite ? 'writing' : 'building', current: item.slide.title });
      try {
        spec = await specs.get(item.slide.id)!;
        if (hasTodo(spec)) result.todo.push(item.title);
      } catch (e) {
        if (opts.signal?.aborted) throw e;
        fallback = item.slide.content;
        result.failed.push({ title: item.title, error: e instanceof Error ? e.message : String(e) });
      }
    }
    emit({ phase: 'building', current: item.kind === 'content' ? item.slide.title : undefined });
    const id = await renderItem(item, deck, profile, spec, fallback);
    result.firstSlideId ??= id;
    result.created++;
    emit({ built: result.created });
  }

  await PowerPoint.run(async (ctx) => {
    if (starter) ctx.presentation.slides.getItem(starter).delete();
    if (result.firstSlideId) ctx.presentation.setSelectedSlides([result.firstSlideId]);
    await ctx.sync();
  }).catch(() => undefined);

  result.ms = Math.round(performance.now() - t0);
  emit({ phase: 'done' });
  return result;
}
