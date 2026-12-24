import { lastThought } from '../llm/client';
import { LLMSettings } from '../state/settings';
import type { Attachment } from '../llm/attachments';
import type { WebSource } from '../llm/client';
import { lockedSlides, PlanDoc } from '../planner/plan';
import { Rect, TemplateProfile } from '../template/profile';
import { buildDeck, Deck, DeckItem } from './deck';
import { writeSlideContent } from './content';
import { unsourced } from '../data/verify';
import type { ConnectorTools } from '../llm/client';
import { AnySpec, SpecOf } from './specs';
import { placeChart } from './chart';
import { chartAsTable, chartBoxes, gapChartBox, gapChartKind, gapColors, readableAccent, tileRings, compose, hasTodo, labelledParas, mix, reserve, Style, takeaway } from './compose';
import { CARD_LOOKS } from './variety';
import { fillVisual, loadVisuals, pickVisual, placeVisual, takeawayOf, Visual, visualFits } from './visuals';
import { addBox, addSlide, fitSize, KEEP_ZONES, mapZones, para, Para, setZone } from './office';
import { croppedBase64, orientationOf, Photo, searchPhotos, trackUse } from '../images/search';
import { placePhoto, PlacedPhoto } from '../images/insert';
import { hasImageKeys } from '../state/settings';

export interface BuildProgress {
  phase: 'writing' | 'building' | 'images' | 'done';
  /** Images posées / à poser */
  images?: number;
  toPlace?: number;
  /** Diapositives créées / à créer */
  built: number;
  total: number;
  /** Contenus rédigés / à rédiger */
  written: number;
  toWrite: number;
  current?: string;
  /** Dernière pensée du modèle pendant la rédaction (si le modèle en fournit) */
  thought?: string;
}

export interface BuildResult {
  /** Diapositives créées, dans l'ordre */
  slideIds: string[];
  /** Sources web consultées pendant la rédaction */
  sources: WebSource[];
  /** Création interrompue : arrêt demandé ou erreur (message) */
  interrupted?: { stopped: boolean; error?: string };
  created: number;
  /** Diapositives protégées reprises telles quelles */
  kept: number;
  firstSlideId?: string;
  /** Zones d'image des diapositives créées, avec la photo posée */
  images: (PlacedPhoto & { slideTitle: string })[];
  /** Diapositives qui contiennent des éléments « [à compléter] » */
  todo: { title: string; slideId: string }[];
  /** Chiffres absents des données connues (fichiers, conversation, calculs) */
  unsourced: { title: string; slideId: string; numbers: string[] }[];
  /** Échecs (rédaction, mise en forme, image), rattachés à leur diapositive quand elle existe */
  failed: { title: string; error: string; slideId?: string }[];
  ms: number;
}

const CONCURRENCY = 4;

export function styleFor(profile: TemplateProfile, accent: string, deck: Deck): Style {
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

/** Description d'une diapositive de contenu, gardée dans ses étiquettes (INEXIA_SLIDE). */
export interface SlideMeta {
  title: string;
  message: string;
  content: string;
  /** Titre affiché (avec le numéro de partie) */
  heading: string;
  accent: string;
}

export interface RenderedSlide {
  slideId: string;
  /** Zones d'image laissées vides, à remplir */
  images: { zone: string; shapeId: string; ratio: number }[];
}

export async function renderItem(
  item: DeckItem,
  deck: Deck,
  profile: TemplateProfile,
  spec: AnySpec | undefined,
  fallbackText?: string,
  buildId?: string,
  visual?: Visual,
  look = 0
): Promise<RenderedSlide> {
  let pending: { xml: string; extra?: boolean } | undefined;
  let chart: { spec: SpecOf<'chart'>; box: Rect; st: Style; points?: string[] } | undefined;
  const rendered = await PowerPoint.run(async (ctx) => {
    const layout = item.layout ?? deck.frame;
    if (!layout?.layoutId) throw new Error('Aucune disposition utilisable dans le masque');
    const slide = await addSlide(ctx, profile.master.id, layout);
    try {
    const zones = await mapZones(ctx, slide, layout);
    const composed = item.kind === 'content' && (item.composed || layout === deck.frame);
    const filled = fillZones(item, zones, composed ? undefined : spec, deck);

    // Zones restées vides : supprimées (sauf pied de page, numéro et images à venir)
    for (const [key, shape] of zones) if (!filled.has(key) && !KEEP_ZONES.test(key)) shape.delete();

    if (item.kind === 'content' && composed) {
      const st = { ...styleFor(profile, item.accent, deck), look };
      const m = profile.messageArea;
      if (item.slide.message)
        addBox(slide.shapes, m, [para(item.slide.message)], { font: st.body, size: fitSize([item.slide.message], m.w, m.h - 0.2, 15, 11), bold: true, color: st.text, name: 'inexia-message' });
      if (spec && visual) {
        // Visuel de la trame : posé après coup (export, ajout du groupe, réinsertion)
        const note = takeawayOf(spec);
        const area = reserve(profile.contentArea, note);
        const v = fillVisual(visual, spec, area);
        pending = { xml: v.xml };
        if (note) takeaway(slide.shapes, profile.contentArea, v.box.y + v.box.h, note, st);
        slide.tags.add('INEXIA_VISUAL', visual.id);
      } else if (spec) {
        compose(slide.shapes, profile.contentArea, spec, st);
        if (spec.pattern === 'cards') slide.tags.add('INEXIA_LOOK', String(look));
        // Graphique natif : posé après coup, comme les visuels
        if (spec.pattern === 'chart') chart = { spec: spec.spec, box: chartBoxes(profile.contentArea, spec.spec).chart, st };
        if (spec.pattern === 'gap') {
          const s = spec.spec;
          const box = gapChartBox(profile.contentArea, s);
          if (box) chart = { spec: { kind: gapChartKind(s), categories: s.series.map((h) => h.label), series: [{ name: s.rows[0].label, values: s.series.map((h) => h.value) }], unit: s.unit.length > 3 ? '' : s.unit, highlights: [], source: '', takeaway: '' }, box, st, points: gapColors(s, st) };
        }
        if (spec.pattern === 'tiles' && spec.spec.tiles.some((t) => t.ring >= 0)) pending = { xml: tileRings(profile.contentArea, spec.spec, st), extra: true };
      }
      else if (fallbackText) addBox(slide.shapes, profile.contentArea, [para(fallbackText)], { font: st.body, size: 14, color: st.muted, name: 'inexia-fallback' });
    }

    slide.tags.add('INEXIA_KIND', item.kind);
    if (buildId) slide.tags.add('INEXIA_BUILD', buildId);
    if (item.kind === 'content') {
      slide.tags.add('INEXIA_PLAN_SLIDE', item.slide.id);
      slide.tags.add('INEXIA_PATTERN', item.slide.pattern);
      if (spec) slide.tags.add('INEXIA_SPEC', JSON.stringify(spec.spec).slice(0, 30000));
      // De quoi refaire la diapositive seule (Lot 2) : titre, message, contenu prévu, couleur
      const meta: SlideMeta = { title: item.slide.title, message: item.slide.message, content: item.slide.content, heading: item.title, accent: item.accent };
      slide.tags.add('INEXIA_SLIDE', JSON.stringify(meta).slice(0, 8000));
    }
    await ctx.sync();
    const images = [...zones]
      .filter(([key]) => /^image\d*$/.test(key))
      .map(([key, shape]) => {
        const box = layout.zones.find((z) => z.key === key)!.box;
        return { zone: key, shapeId: shape.id, ratio: box.w / box.h };
      })
      .sort((a, b) => a.zone.localeCompare(b.zone));
    return { slideId: slide.id, images };
    } catch (e) {
      // Diapositive à moitié construite : supprimée
      await PowerPoint.run(async (c) => {
        c.presentation.slides.getItem(slide.id).delete();
        await c.sync();
      }).catch(() => undefined);
      throw e;
    }
  });
  if (chart) {
    const c = chart;
    try {
      const slideId = await placeChart(rendered.slideId, c.spec, c.box, { colors: [c.st.accent, '#8C8C8C', c.st.rotation.find((x) => x.toUpperCase() !== c.st.accent.toUpperCase()) ?? c.st.dark], text: c.st.muted, accentText: readableAccent(c.st.accent), grid: '#D9D9D9', font: c.st.body, pointColors: c.points });
      return { ...rendered, slideId };
    } catch (e) {
      // Graphique refusé : les valeurs en tableau, à la même place
      await PowerPoint.run(async (ctx) => {
        chartAsTable(ctx.presentation.slides.getItem(rendered.slideId).shapes, c.box, c.spec, c.st);
        await ctx.sync();
      });
      console.warn('Graphique non posé', e);
      return rendered;
    }
  }
  if (!pending) return rendered;
  try {
    const slideId = await placeVisual(rendered.slideId, pending.xml);
    return { ...rendered, slideId };
  } catch (e) {
    // Anneaux refusés : les tuiles gardent leurs pourcentages en clair
    if (pending.extra) {
      console.warn('Anneaux non posés', e);
      return rendered;
    }
    // Visuel refusé : la diapositive reste, composée comme d'habitude
    await PowerPoint.run(async (ctx) => {
      const slide = ctx.presentation.slides.getItem(rendered.slideId);
      slide.tags.delete('INEXIA_VISUAL');
      if (item.kind === 'content' && spec) {
        const accent = item.accent;
        const notes = slide.shapes.load('items/name');
        await ctx.sync();
        notes.items.filter((s) => s.name === 'inexia-takeaway').forEach((s) => s.delete());
        compose(slide.shapes, profile.contentArea, spec, { ...styleFor(profile, accent, deck), look });
        if (spec.pattern === 'cards') slide.tags.add('INEXIA_LOOK', String(look));
      }
      await ctx.sync();
    });
    console.warn('Visuel non posé', visual?.id, e);
    return rendered;
  }
}

/** Diapositives à reprendre telles quelles (la dernière de chacune) et intercalaires rattachés au plan. */
async function keptSources(plan: PlanDoc): Promise<{ slides: Map<string, string>; dividers: string[] }> {
  const locked = new Set(lockedSlides(plan).map((x) => x.id));
  const sections = new Set(plan.sections.map((x) => x.id));
  const out = { slides: new Map<string, string>(), dividers: [] as string[] };
  await PowerPoint.run(async (ctx) => {
    const slides = ctx.presentation.slides.load('items/id');
    await ctx.sync();
    const tags = slides.items.map((s) => s.tags.load('items/key,items/value'));
    await ctx.sync();
    slides.items.forEach((s, i) => {
      const t = (k: string) => tags[i].items.find((x) => x.key === k)?.value;
      const id = t('INEXIA_PLAN_SLIDE');
      // Protégées, et ajoutées à la main (images ou tableaux que la rédaction ne saurait pas refaire)
      if (id && (locked.has(id) || t('INEXIA_KIND') === 'added' || t('INEXIA_KEEP'))) out.slides.set(id, s.id);
      // Intercalaires rattachés à une partie : remplacés avec l'ancienne série, même ajoutés à la main
      if (sections.has(t('INEXIA_SECTION') ?? '')) out.dividers.push(s.id);
    });
  });
  return out;
}

/** Copie une diapositive à la fin de la présentation, dans la série `buildId`. */
async function copyToEnd(sourceId: string, buildId: string): Promise<string> {
  return PowerPoint.run(async (ctx) => {
    const slides = ctx.presentation.slides.load('items/id');
    const file = ctx.presentation.slides.getItem(sourceId).exportAsBase64();
    await ctx.sync();
    const known = new Set(slides.items.map((s) => s.id));
    ctx.presentation.insertSlidesFromBase64(file.value, { formatting: PowerPoint.InsertSlideFormatting.useDestinationTheme, targetSlideId: slides.items[slides.items.length - 1].id });
    await ctx.sync();
    const after = ctx.presentation.slides.load('items/id');
    await ctx.sync();
    const copy = after.items.find((s) => !known.has(s.id));
    if (!copy) throw new Error('diapositive protégée non copiée');
    copy.tags.add('INEXIA_BUILD', buildId);
    await ctx.sync();
    return copy.id;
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
  /** Fichiers joints dans la conversation */
  attachments?: Attachment[];
  /** Série précédente à remplacer : supprimée seulement si la nouvelle va au bout */
  replace?: string[];
  /** Lecture et calcul sur les fichiers joints, pour la rédaction */
  tools?: ConnectorTools;
  /** Tout ce que l'on sait (échanges, fichiers, calculs) : un chiffre qui n'y figure pas est signalé */
  facts?: string;
}): Promise<BuildResult> {
  const buildId = `b${Date.now().toString(36)}`;
  const t0 = performance.now();
  const { plan, profile } = opts;
  const deck = buildDeck(plan, profile);
  const contents = deck.items.filter((i): i is Extract<DeckItem, { kind: 'content' }> => i.kind === 'content');
  const progress: BuildProgress = { phase: 'writing', built: 0, total: deck.items.length, written: 0, toWrite: contents.length };
  // Diapositives protégées déjà présentes : reprises telles quelles, sans nouvelle rédaction
  const sources = await keptSources(plan);
  const kept = sources.slides;
  const replace = [...(opts.replace ?? []), ...(opts.replace?.length ? sources.dividers : [])];
  const toWrite = contents.filter((c) => !kept.has(c.slide.id));
  progress.toWrite = toWrite.length;
  const emit = (patch: Partial<BuildProgress>) => opts.onProgress?.({ ...Object.assign(progress, patch) });
  emit({});

  const result: BuildResult = { slideIds: [], created: 0, kept: 0, todo: [], unsourced: [], failed: [], images: [], sources: [], ms: 0 };

  // Rédaction en parallèle (au plus CONCURRENCY appels à la fois), dans l'ordre du déroulé
  const specs = new Map<string, Promise<AnySpec>>();
  let next = 0;
  const waiters: (() => void)[] = [];
  let running = 0;
  const slot = () => (running < CONCURRENCY ? Promise.resolve() : new Promise<void>((r) => waiters.push(r)));
  for (const c of toWrite) {
    const p = (async () => {
      await slot();
      running++;
      try {
        return await writeSlideContent({
          settings: opts.settings,
          plan,
          slide: c.slide,
          brief: opts.brief,
          attachments: opts.attachments,
          signal: opts.signal,
          area: profile.contentArea,
          tools: opts.tools,
          onSources: (s) => result.sources.push(...s),
          onProgress: (p) => {
            const t = lastThought(p.thinking, 140);
            if (t && t !== progress.thought) emit({ thought: t });
          },
        });
      } finally {
        running--;
        waiters.shift()?.();
        emit({ written: ++next });
      }
    })();
    p.catch(() => undefined);
    specs.set(c.slide.id, p);
  }

  // Visuels de la trame : bibliothèque chargée une fois ; les visuels possibles tournent par modèle
  const library = opts.settings.visuals !== false ? await loadVisuals().catch(() => undefined) : undefined;
  const turns = new Map<string, number>();
  // Premier visuel et premier dessin tirés au sort : deux présentations ne commencent pas pareil
  const start = Math.floor(Math.random() * 60);
  let looks = start;
  let lastVisual: string | undefined;

  const starter = await emptyStarter();
  const todoTitles = new Set<string>();
  try {
  for (const item of deck.items) {
    if (opts.signal?.aborted) throw new DOMException('Arrêté', 'AbortError');
    const source = item.kind === 'content' ? kept.get(item.slide.id) : undefined;
    if (item.kind === 'content' && source) {
      emit({ phase: 'building', current: item.slide.title });
      try {
        const slideId = await copyToEnd(source, buildId);
        result.firstSlideId ??= slideId;
        result.slideIds.push(slideId);
        // En remplacement, l'original disparaît avec l'ancienne série : la copie prend sa place
        if (opts.replace?.length) replace.push(source);
        result.created++;
        result.kept++;
        emit({ built: result.created });
      } catch (e) {
        // Copie refusée : l'original reste en place, rien n'est réécrit
        result.failed.push({ title: item.title, slideId: source, error: `diapositive protégée laissée à sa place (${e instanceof Error ? e.message : String(e)})` });
      }
      continue;
    }
    let spec: AnySpec | undefined;
    let fallback: string | undefined;
    if (item.kind === 'content') {
      emit({ phase: progress.written < progress.toWrite ? 'writing' : 'building', current: item.slide.title });
      try {
        spec = await specs.get(item.slide.id)!;
        if (hasTodo(spec)) todoTitles.add(item.title);
      } catch (e) {
        if (opts.signal?.aborted) throw e;
        fallback = item.slide.content;
        result.failed.push({ title: item.title, error: e instanceof Error ? e.message : String(e) });
      }
    }
    emit({ phase: 'building', current: item.kind === 'content' ? item.slide.title : undefined });
    let r: RenderedSlide;
    try {
      let visual: Visual | undefined;
      // Restitution imposée par un Skill : toujours le même dessin, sans tirage de visuel
      const imposed = item.kind === 'content' && !!plan.imposed && !!item.slide.trame;
      if (library && spec && item.kind === 'content' && item.slide.visual !== 'none' && !imposed) {
        const area = reserve(profile.contentArea, takeawayOf(spec));
        // Visuel choisi dans le plan, s'il sait présenter le contenu rédigé ; sinon choix automatique
        const chosen = library.find((v) => v.id === item.slide.visual);
        if (chosen && visualFits(chosen, spec, area)) visual = chosen;
        else {
          const turn = turns.get(spec.pattern) ?? start;
          visual = pickVisual(library, spec, area, turn);
          // Deux cartes de suite n'ont pas le même visuel : à défaut d'un autre, un dessin composé
          if (visual && spec.pattern === 'cards' && visual.id === lastVisual) visual = pickVisual(library, spec, area, turn, visual.id);
          if (visual) turns.set(spec.pattern, turn + 1);
        }
      }
      if (item.kind === 'content') lastVisual = visual?.id;
      r = await renderItem(item, deck, profile, spec, fallback, buildId, visual, spec?.pattern === 'cards' && !visual && !imposed ? looks++ % CARD_LOOKS : 0);
    } catch (e) {
      // Contenu refusé par PowerPoint : diapositive refaite en texte simple, signalée
      if (item.kind !== 'content' || !spec) throw e;
      result.failed.push({ title: item.title, error: `mise en forme impossible (${e instanceof Error ? e.message : String(e)}), contenu en texte simple` });
      r = await renderItem(item, deck, profile, undefined, specText(spec) || item.slide.content, buildId);
    }
    result.firstSlideId ??= r.slideId;
    result.slideIds.push(r.slideId);
    if (item.kind === 'cover' && /\[à compléter/i.test(`${item.title} ${item.subtitle ?? ''}`)) result.todo.push({ title: 'Couverture', slideId: r.slideId });
    if (item.kind === 'content') {
      const odd = spec && opts.facts ? unsourced(specText(spec), `${opts.facts}\n${item.slide.title}\n${item.slide.message}\n${item.slide.content}`) : [];
      if (odd.length) result.unsourced.push({ title: item.title, slideId: r.slideId, numbers: odd.slice(0, 8) });
      if (todoTitles.has(item.title)) result.todo.push({ title: item.title, slideId: r.slideId });
      for (const f of result.failed) if (f.title === item.title) f.slideId ??= r.slideId;
    }
    if (item.kind === 'content' && spec) {
      const queries = spec.pattern === 'gallery' ? spec.spec.items.map((x) => x.imageQuery) : spec.pattern === 'imageText' ? [spec.spec.imageQuery] : [];
      r.images.forEach((z, i) => result.images.push({ ...z, slideId: r.slideId, query: (queries[i] ?? queries[0] ?? item.slide.title).trim(), slideTitle: item.title }));
    }
    result.created++;
    emit({ built: result.created });
  }

  // Images : une photo différente par zone (première trouvée non déjà utilisée)
  if (result.images.length && hasImageKeys(opts.settings) && !opts.signal?.aborted) {
    emit({ phase: 'images', images: 0, toPlace: result.images.length, current: undefined });
    const used = new Set<string>();
    for (const [i, target] of result.images.entries()) {
      if (opts.signal?.aborted) throw new DOMException('Arrêté', 'AbortError');
      emit({ current: target.slideTitle });
      try {
        const found = await searchPhotos(target.query, opts.settings, { perPage: 6, orientation: orientationOf(target.ratio, 1) });
        const photo = found.find((p) => !used.has(p.source + p.id)) ?? found[0];
        if (photo) {
          used.add(photo.source + photo.id);
          target.shapeId = await placePhoto(target, await croppedBase64(photo, target.ratio), photo);
          target.photo = slim(photo);
          trackUse(photo, opts.settings);
        } else result.failed.push({ title: `Image · ${target.slideTitle}`, slideId: target.slideId, error: `aucune photo pour « ${target.query} », zone laissée vide` });
      } catch (e) {
        result.failed.push({ title: `Image · ${target.slideTitle}`, slideId: target.slideId, error: e instanceof Error ? e.message : String(e) });
      }
      emit({ images: i + 1 });
    }
  }

  } catch (e) {
    // Arrêt ou erreur : on garde ce qui est créé, l'utilisateur choisit (recommencer, supprimer)
    result.interrupted = { stopped: !!opts.signal?.aborted, error: opts.signal?.aborted ? undefined : e instanceof Error ? e.message : String(e) };
  }

  // Série complète : elle prend la place de la précédente
  if (!result.interrupted && replace.length) await replaceSeries(replace, result.slideIds).catch((e) => {
    result.failed.push({ title: 'Ancienne série', error: `non supprimée (${e instanceof Error ? e.message : String(e)})` });
  });

  await PowerPoint.run(async (ctx) => {
    if (starter && !result.interrupted) ctx.presentation.slides.getItem(starter).delete();
    if (result.firstSlideId) ctx.presentation.setSelectedSlides([result.firstSlideId]);
    await ctx.sync();
  }).catch(() => undefined);

  result.sources = [...new Map(result.sources.map((x) => [x.url, x])).values()];
  result.ms = Math.round(performance.now() - t0);
  emit({ phase: 'done' });
  return result;
}

export const slim = (p: Photo): NonNullable<PlacedPhoto['photo']> => ({ id: p.id, source: p.source, thumb: p.thumb, author: p.author, authorUrl: p.authorUrl, pageUrl: p.pageUrl });

/** Contenu d'un modèle mis à plat (repli en texte simple). */
export function specText(spec: AnySpec): string {
  const out: string[] = [];
  const walk = (v: unknown) => {
    if (typeof v === 'string') { if (v.trim() && !/^[a-z ,-]+$/.test(v)) out.push(v.trim()); }
    else if (Array.isArray(v)) v.forEach(walk);
    else if (v && typeof v === 'object') Object.entries(v).forEach(([k, x]) => k !== 'imageQuery' && walk(x));
  };
  walk(spec.spec);
  return out.join('\n');
}

/**
 * Remplace une série par une autre : la nouvelle (créée à la fin) est déplacée à l'emplacement de
 * l'ancienne, puis l'ancienne est supprimée. Les diapositives déjà supprimées à la main sont ignorées.
 */
async function replaceSeries(oldIds: string[], newIds: string[]) {
  await PowerPoint.run(async (ctx) => {
    const slides = ctx.presentation.slides.load('items/id');
    await ctx.sync();
    const ids = slides.items.map((x) => x.id);
    const old = new Set(oldIds.filter((id) => ids.includes(id)));
    if (!old.size) return;
    const at = ids.findIndex((id) => old.has(id));
    newIds.forEach((id, i) => ctx.presentation.slides.getItem(id).moveTo(at + i));
    await ctx.sync();
    for (const id of old) ctx.presentation.slides.getItem(id).delete();
    await ctx.sync();
  });
}

/** Diapositives encore présentes parmi celles données. */
export async function existingSlides(ids: string[]): Promise<string[]> {
  if (!ids.length) return [];
  return PowerPoint.run(async (ctx) => {
    const slides = ctx.presentation.slides.load('items/id');
    await ctx.sync();
    const present = new Set(slides.items.map((x) => x.id));
    return ids.filter((id) => present.has(id));
  });
}

/** Supprime les diapositives données (celles qui existent encore). */
export async function deleteSlides(ids: string[]): Promise<number> {
  const keep = await existingSlides(ids);
  if (!keep.length) return 0;
  await PowerPoint.run(async (ctx) => {
    for (const id of keep) ctx.presentation.slides.getItem(id).delete();
    await ctx.sync();
  });
  return keep.length;
}

/** Affiche une diapositive dans PowerPoint ; faux si elle n'existe plus. */
export async function goToSlide(id: string): Promise<boolean> {
  try {
    return await PowerPoint.run(async (ctx) => {
      const s = ctx.presentation.slides.getItemOrNullObject(id);
      await ctx.sync();
      if (s.isNullObject) return false;
      ctx.presentation.setSelectedSlides([id]);
      await ctx.sync();
      return true;
    });
  } catch {
    return false;
  }
}
