import { z } from 'zod';
import { LLMClient } from '../llm/client';
import type { LLMSettings } from '../state/settings';
import type { Pattern, PatternId } from '../planner/catalog';
import { freshPattern } from '../render/variety';
import { PlanDoc, PlanSection, PlanSlide, planSlideOf, sectionNumbers } from '../planner/plan';
import { newId } from '../state/conversation';

/**
 * Le plan suit la structure de la présentation : diapositives ajoutées, déplacées ou supprimées à la
 * main. Seuls les changements de la présentation sont reportés (comparaison avec l'état noté au
 * dernier passage) : une réorganisation faite dans la carte du plan n'est pas défaite.
 */

export interface DocSlide {
  id: string;
  /** Position (1 = première) */
  index: number;
  kind?: string;
  planSlideId?: string;
  sectionId?: string;
  buildId?: string;
  ignored: boolean;
  /** Description gardée par InexIA dans la diapositive (reprise quand elle est collée) */
  meta?: { title: string; message: string; content: string };
  pattern?: PatternId;
  /** Lu sur les seules diapositives sans étiquette et les intercalaires */
  title: string;
  layoutId: string;
  /** Sans étiquette : la diapositive contient quelque chose */
  filled: boolean;
  /** Images, tableaux, graphiques posés (dits au modèle) */
  objects: string[];
}

/** Ordre des diapositives et diapositive affichée : lecture légère, pour savoir s'il faut relire. */
export async function structureSignature(): Promise<{ order: string; selected?: string }> {
  return PowerPoint.run(async (ctx) => {
    const all = ctx.presentation.slides.load('items/id');
    const sel = ctx.presentation.getSelectedSlides().load('items/id');
    await ctx.sync();
    return { order: all.items.map((s) => s.id).join(), selected: sel.items[0]?.id };
  });
}

function metaOf(json: string | undefined): DocSlide['meta'] {
  try {
    return json ? (JSON.parse(json) as DocSlide['meta']) : undefined;
  } catch {
    return undefined;
  }
}

export async function readStructure(): Promise<DocSlide[]> {
  return PowerPoint.run(async (ctx) => {
    const all = ctx.presentation.slides.load('items/id');
    await ctx.sync();
    const tags = all.items.map((s) => s.tags.load('items/key,items/value'));
    const layouts = all.items.map((s) => s.layout.load('id'));
    await ctx.sync();
    const out: DocSlide[] = all.items.map((s, i) => {
      const t = (k: string) => tags[i].items.find((x) => x.key === k)?.value;
      return { id: s.id, index: i + 1, kind: t('INEXIA_KIND'), planSlideId: t('INEXIA_PLAN_SLIDE'), sectionId: t('INEXIA_SECTION'), buildId: t('INEXIA_BUILD'), ignored: !!t('INEXIA_IGNORED'), meta: metaOf(t('INEXIA_SLIDE')), pattern: t('INEXIA_PATTERN') as PatternId | undefined, title: '', layoutId: layouts[i].id, filled: false, objects: [] };
    });
    const open = out.map((s, i) => ({ s, i })).filter(({ s }) => !s.ignored && (!s.kind || s.kind === 'section'));
    const shapes = open.map(({ i }) => all.items[i].shapes.load('items/type'));
    await ctx.sync();
    const phs = shapes.map((c) => c.items.map((x) => (x.type === PowerPoint.ShapeType.placeholder ? x.placeholderFormat.load('type,containedType') : null)));
    await ctx.sync();
    const textual = new Set<string>([PowerPoint.ShapeType.geometricShape, PowerPoint.ShapeType.textBox, PowerPoint.ShapeType.placeholder]);
    const frames = shapes.map((c, k) => c.items.map((x, j) => (textual.has(x.type) && !phs[k][j]?.containedType ? x.textFrame.textRange.load('text') : null)));
    await ctx.sync();
    open.forEach(({ s }, k) => {
      shapes[k].items.forEach((x, j) => {
        const ph = phs[k][j];
        const type = String(ph?.type ?? '');
        if (/footer|slideNumber|date/i.test(type)) return;
        const text = frames[k][j]?.text.trim() ?? '';
        if (/^(title|centerTitle)$/i.test(type) && text) s.title = text.replace(/\s+/g, ' ');
        if (text) s.filled = true;
        // Forme posée à la main (hors zone vide du masque)
        const object = ph ? (ph.containedType ? String(ph.containedType) : '') : text ? '' : String(x.type);
        if (object) {
          s.filled = true;
          s.objects.push(object);
        }
      });
    });
    return out;
  });
}

/** Ce que l'IA comprend d'une diapositive ajoutée à la main. */
export interface SlideDescription {
  title: string;
  message: string;
  content: string;
  pattern: PatternId;
}

export async function describeSlide(opts: { settings: LLMSettings; patterns: Pattern[]; title: string; texts: string[]; objects: string[]; signal?: AbortSignal }): Promise<SlideDescription> {
  const ids = opts.patterns.map((p) => p.id) as [PatternId, ...PatternId[]];
  return new LLMClient(opts.settings).structured(
    [
      {
        role: 'system',
        content: `Tu tiens à jour le plan d'une présentation In Extenso, en français. L'utilisateur a ajouté une diapositive à la main : décris-la pour le plan, sans rien inventer. title : 2 à 6 mots (le titre de la diapositive s'il y en a un, sinon tiré du contenu ; jamais vide). message : la phrase à retenir, 20 mots au plus. content : les éléments présents (points, chiffres, dates, étapes), en une ligne. pattern : le modèle qui présenterait le mieux ce contenu, parmi :\n${opts.patterns.map((p) => `- ${p.id} : ${p.label} — ${p.when}`).join('\n')}`,
      },
      {
        role: 'user',
        content: `Titre : ${opts.title || '(aucun)'}\nTextes :\n${opts.texts.map((t) => `- ${t.replace(/\s+/g, ' ')}`).join('\n').slice(0, 5000)}${opts.objects.length ? `\nAutres éléments : ${opts.objects.join(', ')}` : ''}`,
      },
    ],
    z.object({ title: z.string(), message: z.string(), content: z.string(), pattern: z.enum(ids) }),
    'diapositive_ajoutee',
    { signal: opts.signal }
  );
}

/** Mise en forme proposée pour une diapositive ajoutée à la main. */
export async function proposeLayout(opts: { settings: LLMSettings; patterns: Pattern[]; title: string; texts: string[]; slideId?: string; signal?: AbortSignal }): Promise<{ pattern: PatternId; reason: string; title: string }> {
  const ids = opts.patterns.map((p) => p.id) as [PatternId, ...PatternId[]];
  const out = await new LLMClient(opts.settings).structured(
    [
      {
        role: 'system',
        content: `Tu proposes la mise en forme d'une diapositive In Extenso, en français. Choisis le modèle qui sert le mieux son contenu : des points clés de même nature → cartes, ou lignes si chacun se résume à un libellé et son explication, ou colonnes s'ils se regroupent en 2 ou 3 thèmes ; des dates ou des jalons → frise ; des étapes successives → étapes ; des chiffres marquants → chiffres clés ; des données en lignes et colonnes → tableau, ou comparaison s'il s'agit d'options face à face ; des séries chiffrées → graphique. Modèles possibles :\n${opts.patterns.map((p) => `- ${p.id} : ${p.label} — ${p.when}`).join('\n')}\nchoices : 1 à 3 modèles différents qui conviennent vraiment à ce contenu, le meilleur d'abord ; un seul s'il s'impose (dates, données chiffrées, étapes). Pour chacun, reason : une phrase courte qui dit ce que contient la diapositive et pourquoi ce modèle. title : le titre de la diapositive ; s'il n'y en a pas, un titre court tiré du contenu.`,
      },
      { role: 'user', content: `Titre : ${opts.title || '(aucun)'}\nTextes :\n${opts.texts.map((t) => `- ${t}`).join('\n').slice(0, 5000)}` },
    ],
    z.object({ choices: z.array(z.object({ pattern: z.enum(ids), reason: z.string() })), title: z.string() }),
    'proposition_mise_en_forme',
    { signal: opts.signal }
  );
  if (!out.choices.length) throw new Error('aucun modèle ne convient à ce contenu');
  // Plusieurs modèles conviennent : le moins employé dans la présentation
  const fits = out.choices.map((c) => c.pattern);
  // La liste à puces ne change rien à l'original : seulement si rien d'autre ne convient
  const drawn = fits.filter((p) => p !== 'bullets');
  const pattern = await freshPattern(drawn.length ? drawn : fits, opts.slideId);
  return { pattern, reason: out.choices.find((c) => c.pattern === pattern)!.reason, title: out.title };
}

/** Étiquette à poser sur une diapositive pour la rattacher au plan. */
export interface SlideTagging {
  slideId: string;
  tags: Record<string, string>;
}

export interface StructureSync {
  plan: PlanDoc;
  /** Ordre noté pour la prochaine comparaison : « s:partie » et « c:diapositive » */
  tokens: string[];
  /** `plain` : sans modèle, une mise en forme peut être proposée */
  added: { slideId: string; index: number; title: string; divider: boolean; plain?: boolean }[];
  moved: string[];
  removed: string[];
  taggings: SlideTagging[];
  /** Diapositives ajoutées à décrire avant de les reporter */
  undescribed: DocSlide[];
}

const content = (s: DocSlide) => s.kind === 'content' || s.kind === 'added';

/** Plus longue sous-suite commune : ce qui n'en fait pas partie a été déplacé. */
function stable(a: string[], b: string[]): Set<string> {
  const d = Array.from({ length: a.length + 1 }, () => new Array<number>(b.length + 1).fill(0));
  for (let i = a.length - 1; i >= 0; i--) for (let j = b.length - 1; j >= 0; j--) d[i][j] = a[i] === b[j] ? d[i + 1][j + 1] + 1 : Math.max(d[i + 1][j], d[i][j + 1]);
  const out = new Set<string>();
  for (let i = 0, j = 0; i < a.length && j < b.length; ) {
    if (a[i] === b[j]) {
      out.add(a[i]);
      i++;
      j++;
    } else if (d[i + 1][j] >= d[i][j + 1]) i++;
    else j++;
  }
  return out;
}

/** Partie (intercalaire précédent) de chaque diapositive de contenu ; « » avant le premier. */
function membership(tokens: string[]): Map<string, string> {
  const out = new Map<string, string>();
  let section = '';
  for (const t of tokens) {
    if (t.startsWith('s:')) section = t.slice(2);
    else out.set(t.slice(2), section);
  }
  return out;
}

/** Place une diapositive dans le plan d'après celle qui la précède dans la présentation. */
function place(plan: PlanDoc, slide: PlanSlide, tokens: string[]) {
  for (let k = tokens.indexOf(`c:${slide.id}`) - 1; k >= 0; k--) {
    const t = tokens[k];
    if (t.startsWith('s:')) {
      const section = plan.sections.find((s) => s.id === t.slice(2));
      if (section) return void section.slides.unshift(slide);
      continue;
    }
    const host = plan.sections.find((s) => s.slides.some((x) => x.id === t.slice(2)));
    if (host) return void host.slides.splice(host.slides.findIndex((x) => x.id === t.slice(2)) + 1, 0, slide);
  }
  if (!plan.sections.length) plan.sections.push({ id: newId(), title: '', divider: false, slides: [] });
  plan.sections[0].slides.unshift(slide);
}

function take(plan: PlanDoc, id: string): PlanSlide | undefined {
  for (const s of plan.sections) {
    const k = s.slides.findIndex((x) => x.id === id);
    if (k >= 0) return s.slides.splice(k, 1)[0];
  }
  return undefined;
}

/**
 * Compare la présentation à l'ordre noté (`before`, absent au premier passage) et reporte les
 * changements dans le plan. `described` : descriptions des diapositives ajoutées déjà obtenues ;
 * les autres sont listées dans `undescribed`. `selected` : diapositive en cours de saisie, pas
 * encore reportée.
 */
export function syncStructure(opts: {
  plan: PlanDoc;
  slides: DocSlide[];
  before?: string[];
  described: Map<string, SlideDescription>;
  sectionLayouts: Set<string>;
  selected?: string;
}): StructureSync | undefined {
  const { slides, before, described } = opts;
  const plan: PlanDoc = structuredClone(opts.plan);
  const inPlan = (s: DocSlide) => content(s) && !!planSlideOf(plan, s.planSlideId);

  // Série suivie : celle qui a le plus de diapositives du plan (la plus récente à égalité)
  const counts = new Map<string, number>();
  for (const s of slides) if (inPlan(s) && s.buildId) counts.set(s.buildId, (counts.get(s.buildId) ?? 0) + 1);
  const build = [...counts].reduce<[string, number] | undefined>((best, x) => (!best || x[1] >= best[1] ? x : best), undefined)?.[0];
  if (!build) return undefined;
  const start = slides.findIndex((s) => s.buildId === build);

  const out: StructureSync = { plan, tokens: [], added: [], moved: [], removed: [], taggings: [], undescribed: [] };
  const seenSlides = new Set<string>();
  const seenSections = new Set<string>();
  const newSections: { section: PlanSection; after: string }[] = [];
  /** Diapositives à créer dans le plan, une fois l'ordre connu */
  const created: { slide: PlanSlide; doc: DocSlide }[] = [];
  let lastSection = '';
  /** Séries présentes en entier (avec leur couverture) : les autres étiquettes viennent d'un collage */
  const series = new Set(slides.filter((s) => s.kind === 'cover').map((s) => s.buildId));
  const pasted = (s: DocSlide) => !!s.buildId && s.buildId !== build && !series.has(s.buildId);

  slides.forEach((s, i) => {
    if (s.ignored || i < start) return;
    const divider = s.kind === 'section' ? s.buildId === build || pasted(s) : !s.kind && opts.sectionLayouts.has(s.layoutId);
    if (divider) {
      let section =
        plan.sections.find((x) => x.id === s.sectionId && !seenSections.has(x.id)) ??
        plan.sections.find((x) => x.divider && x.title === s.title && !seenSections.has(x.id));
      if (!section && s.kind === 'section') {
        // Titre retouché : la partie de la diapositive qui suit
        const next = slides.slice(i + 1).find((x) => x.kind === 'section' || inPlan(x));
        section = next && content(next) ? plan.sections.find((x) => !seenSections.has(x.id) && x.divider && x.slides.some((y) => y.id === next.planSlideId)) : undefined;
      }
      if (!section) {
        if (s.id === opts.selected || !s.title) return;
        section = { id: newId(), title: s.title, divider: true, slides: [] };
        newSections.push({ section, after: lastSection });
        plan.sections.push(section);
        out.added.push({ slideId: s.id, index: s.index, title: s.title, divider: true });
        out.taggings.push({ slideId: s.id, tags: { INEXIA_KIND: 'section', INEXIA_SECTION: section.id, INEXIA_BUILD: build } });
      } else if (s.sectionId !== section.id) out.taggings.push({ slideId: s.id, tags: { INEXIA_SECTION: section.id } });
      seenSections.add(section.id);
      lastSection = section.id;
      out.tokens.push(`s:${section.id}`);
      return;
    }

    if (content(s) && s.planSlideId && (s.buildId === build || s.kind === 'added' || pasted(s))) {
      const known = planSlideOf(plan, s.planSlideId);
      if (!known) {
        // Collée depuis une autre présentation : elle entre dans le plan avec ce qu'elle porte
        if (!pasted(s) || s.id === opts.selected) return;
        const title = s.meta?.title || s.title || 'Diapositive collée';
        const slide: PlanSlide = { id: newId(), title, message: s.meta?.message ?? '', pattern: s.pattern ?? 'bullets', content: s.meta?.content ?? '' };
        created.push({ slide, doc: s });
        out.tokens.push(`c:${slide.id}`);
        return;
      }
      if (!seenSlides.has(known.id)) {
        seenSlides.add(known.id);
        out.tokens.push(`c:${known.id}`);
        return;
      }
      // Diapositive dupliquée : sa copie entre dans le plan sous un nouvel identifiant
      const copy: PlanSlide = { ...known, id: newId(), locked: undefined };
      created.push({ slide: copy, doc: s });
      out.tokens.push(`c:${copy.id}`);
      return;
    }

    if (!s.kind && s.filled && s.id !== opts.selected) {
      const d = described.get(s.id);
      if (!d) return void out.undescribed.push(s);
      const slide: PlanSlide = { id: newId(), title: d.title, message: d.message, pattern: d.pattern, content: d.content };
      created.push({ slide, doc: s });
      out.tokens.push(`c:${slide.id}`);
    }
  });

  const present = new Set(slides.filter((s) => content(s) && s.planSlideId).map((s) => s.planSlideId!));

  // Intercalaires ajoutés : la partie se place après celle qui la précède
  for (const { section, after } of newSections) {
    plan.sections.splice(plan.sections.indexOf(section), 1);
    const at = plan.sections.findIndex((x) => x.id === after);
    plan.sections.splice(at >= 0 ? at + 1 : plan.sections[0] && !plan.sections[0].divider ? 1 : 0, 0, section);
  }

  const old = before ?? [];
  const ids = (t: string[], p: string) => t.filter((x) => x.startsWith(p)).map((x) => x.slice(2));

  // Parties déplacées : elles reprennent l'ordre des intercalaires
  const shared = ids(out.tokens, 's:').filter((x) => old.includes(`s:${x}`));
  if (shared.join() !== ids(old, 's:').filter((x) => shared.includes(x)).join()) {
    const order = ids(out.tokens, 's:');
    const moving = plan.sections.filter((s) => order.includes(s.id)).sort((a, b) => order.indexOf(a.id) - order.indexOf(b.id));
    let k = 0;
    plan.sections = plan.sections.map((s) => (order.includes(s.id) ? moving[k++] : s));
    out.moved.push(...moving.filter((s) => shared.includes(s.id)).map((s) => s.title));
  }

  // Diapositives déplacées, ou passées sous un autre intercalaire
  if (before) {
    const common = ids(out.tokens, 'c:').filter((x) => old.includes(`c:${x}`));
    const was = membership(old);
    const now = membership(out.tokens);
    const gone = new Set(ids(old, 's:').filter((x) => !out.tokens.includes(`s:${x}`)));
    // Ordre comparé partie par partie : une partie déplacée d'un bloc ne déplace pas ses diapositives
    const stayed = common.filter((x) => was.get(x) === now.get(x));
    const keep = new Set<string>();
    for (const section of new Set(stayed.map((x) => now.get(x)))) {
      const here = stayed.filter((x) => now.get(x) === section);
      stable(ids(old, 'c:').filter((x) => here.includes(x)), here).forEach((x) => keep.add(x));
    }
    for (const id of common) {
      // Intercalaire supprimé : ses diapositives ne changent pas de partie dans le plan
      if (keep.has(id) || gone.has(was.get(id)!)) continue;
      const slide = take(plan, id);
      if (!slide) continue;
      place(plan, slide, out.tokens);
      out.moved.push(slide.title);
    }
  }

  for (const { slide, doc } of created) {
    place(plan, slide, out.tokens);
    out.added.push({ slideId: doc.id, index: doc.index, title: slide.title, divider: false, plain: doc.kind !== 'content' });
    const section = plan.sections.find((s) => s.slides.includes(slide));
    const num = section ? sectionNumbers(plan).get(section.id) : undefined;
    out.taggings.push({
      slideId: doc.id,
      tags: {
        INEXIA_KIND: doc.kind === 'content' ? 'content' : 'added',
        INEXIA_PLAN_SLIDE: slide.id,
        INEXIA_BUILD: build,
        // Collée : « Recréer » la reprend telle quelle
        ...(pasted(doc) ? { INEXIA_KEEP: '1' } : {}),
        INEXIA_SLIDE: JSON.stringify({ title: slide.title, message: slide.message, content: slide.content, heading: num ? `${num} — ${slide.title}` : slide.title, accent: '' }).slice(0, 8000),
      },
    });
  }

  // Supprimées : présentes au dernier passage, plus nulle part dans la présentation
  const emptied = new Set<string>();
  for (const id of ids(old, 'c:')) {
    if (present.has(id)) continue;
    const host = plan.sections.find((s) => s.slides.some((x) => x.id === id));
    const slide = take(plan, id);
    if (!slide) continue;
    out.removed.push(slide.title);
    if (host && !host.slides.length) emptied.add(host.id);
  }
  // Intercalaire supprimé : la partie n'en a plus
  for (const id of ids(old, 's:')) {
    if (out.tokens.includes(`s:${id}`) || slides.some((s) => s.sectionId === id)) continue;
    const section = plan.sections.find((s) => s.id === id);
    if (!section?.divider) continue;
    section.divider = false;
    out.removed.push(`intercalaire « ${section.title} »`);
    if (!section.slides.length) emptied.add(id);
  }
  plan.sections = plan.sections.filter((s) => !emptied.has(s.id) || s.slides.length);
  return out;
}

/** Plan complété d'une diapositive posée après les `before` premières de la présentation. */
export function planWithAdded(plan: PlanDoc, slide: PlanSlide, slides: DocSlide[], before: number): PlanDoc {
  const next: PlanDoc = structuredClone(plan);
  const tokens = slides.slice(0, before).flatMap((s) => (s.kind === 'section' && s.sectionId ? [`s:${s.sectionId}`] : content(s) && s.planSlideId ? [`c:${s.planSlideId}`] : []));
  place(next, slide, [...tokens, `c:${slide.id}`]);
  return next;
}

export async function tagSlides(taggings: SlideTagging[]): Promise<void> {
  if (!taggings.length) return;
  await PowerPoint.run(async (ctx) => {
    for (const t of taggings) {
      const slide = ctx.presentation.slides.getItem(t.slideId);
      for (const [k, v] of Object.entries(t.tags)) slide.tags.add(k, v);
    }
    await ctx.sync();
  });
}

/** Annulation d'un ajout : la diapositive reste, mais n'est plus proposée au plan. */
export async function ignoreSlides(slideIds: string[]): Promise<void> {
  if (!slideIds.length) return;
  await PowerPoint.run(async (ctx) => {
    for (const id of slideIds) {
      const slide = ctx.presentation.slides.getItemOrNullObject(id);
      await ctx.sync();
      if (slide.isNullObject) continue;
      for (const k of ['INEXIA_KIND', 'INEXIA_PLAN_SLIDE', 'INEXIA_SECTION', 'INEXIA_BUILD', 'INEXIA_SLIDE']) slide.tags.delete(k);
      slide.tags.add('INEXIA_IGNORED', '1');
    }
    await ctx.sync();
  });
}
