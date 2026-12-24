import JSZip from 'jszip';
import { z } from 'zod';
import { ConnectorTools, LLMClient, toolOptions, LLMProgress } from '../llm/client';
import type { Attachment } from '../llm/attachments';
import { LLMSettings, hasImageKeys } from '../state/settings';
import { TemplateProfile } from '../template/profile';
import { availablePatterns, PatternId, patternLabel, PATTERNS } from '../planner/catalog';
import { PlanDoc, PlanSlide } from '../planner/plan';
import { buildDeck, contentItem } from '../render/deck';
import { writeSlideContent } from '../render/content';
import { AnySpec, LONG_TABLE_ROWS, normalise, SPEC_GUIDES, SPEC_SCHEMAS } from '../render/specs';
import { renderItem, RenderedSlide, SlideMeta, specText } from '../render/build';
import { mix, reserve } from '../render/compose';
import { chartData, charterChartXml } from './chartStyle';
import { freshAccent, freshLook, freshVisual, readUses, SlideUse } from '../render/variety';
import { loadVisuals, patchSlide, takeawayOf, Visual, visualsFor } from '../render/visuals';
import { croppedBase64, orientationOf, searchPhotos, trackUse } from '../images/search';
import { insertImage, placePhoto } from '../images/insert';

/**
 * Lot 2 : actions sur la diapositive sélectionnée (refaire, changer de modèle ou de visuel,
 * raccourcir, reformuler). Une diapositive créée par InexIA est refaite à partir de ses étiquettes ;
 * une autre diapositive est retouchée texte par texte.
 */

export interface SelectedSlide {
  id: string;
  /** Position (1 = première) */
  index: number;
  count: number;
  /** Titre lu sur la diapositive */
  title: string;
  /** Phrase à retenir lue sur la diapositive (zone « inexia-message » ou sous-titre) */
  message: string;
  /** Diapositive de contenu créée par InexIA (refaisable) */
  inexia: boolean;
  /** Ajoutée à la main puis reportée dans le plan : un modèle peut lui être appliqué */
  added: boolean;
  /** Porte un tableau : il peut être mis à la charte */
  table: boolean;
  /** Porte un graphique : idem */
  chart: boolean;
  /** Ni créée par InexIA (couverture, contenu…) : une mise en forme peut lui être proposée */
  free: boolean;
  layoutId?: string;
  pattern?: PatternId;
  spec?: AnySpec;
  visual?: string;
  meta?: SlideMeta;
  planSlideId?: string;
  buildId?: string;
}

const tag = (items: PowerPoint.Tag[], key: string) => items.find((t) => t.key === key)?.value;

function parse<T>(s: string | undefined): T | undefined {
  if (!s) return undefined;
  try {
    return JSON.parse(s) as T;
  } catch {
    return undefined;
  }
}

/** Diapositive sélectionnée dans PowerPoint (la première si plusieurs). */
export async function readSelectedSlide(): Promise<SelectedSlide | undefined> {
  const id = await PowerPoint.run(async (ctx) => {
    const sel = ctx.presentation.getSelectedSlides().load('items/id');
    await ctx.sync();
    return sel.items[0]?.id;
  });
  return id ? readSlide(id) : undefined;
}

/** Lit une diapositive (titre, message, étiquettes InexIA). */
export async function readSlide(slideId: string): Promise<SelectedSlide | undefined> {
  return PowerPoint.run(async (ctx) => {
    const all = ctx.presentation.slides.load('items/id');
    await ctx.sync();
    const slide = all.items.find((s) => s.id === slideId);
    if (!slide) return undefined;
    const tags = slide.tags.load('items/key,items/value');
    const shapes = slide.shapes.load('items/id,items/type,items/name');
    const layout = slide.layout.load('id');
    await ctx.sync();
    const phs = shapes.items.map((s) => (s.type === PowerPoint.ShapeType.placeholder ? s.placeholderFormat.load('type,containedType') : null));
    await ctx.sync();
    const titleShape = shapes.items.find((_, i) => phs[i] && /^(title|centerTitle)$/i.test(String(phs[i]!.type)));
    const messageShape = shapes.items.find((s) => s.name === 'inexia-message') ?? shapes.items.find((_, i) => phs[i] && /subtitle/i.test(String(phs[i]!.type)));
    const tt = titleShape?.textFrame.textRange.load('text');
    const mt = messageShape?.textFrame.textRange.load('text');
    await ctx.sync();
    const title = tt?.text.trim() ?? '';
    const message = mt?.text.trim() ?? '';
    const kind = tag(tags.items, 'INEXIA_KIND');
    const pattern = tag(tags.items, 'INEXIA_PATTERN') as PatternId | undefined;
    const specRaw = parse<unknown>(tag(tags.items, 'INEXIA_SPEC'));
    return {
      id: slide.id,
      index: all.items.findIndex((s) => s.id === slide.id) + 1,
      count: all.items.length,
      title,
      message,
      inexia: kind === 'content' && !!pattern,
      added: kind === 'added',
      free: !kind || kind === 'added',
      layoutId: layout.id,
      table: shapes.items.some((s, i) => String(s.type) === 'Table' || String(phs[i]?.containedType ?? '') === 'Table'),
      chart: shapes.items.some((s, i) => String(s.type) === 'Chart' || String(phs[i]?.containedType ?? '') === 'Chart'),
      pattern,
      spec: pattern && specRaw ? ({ pattern, spec: specRaw } as AnySpec) : undefined,
      visual: tag(tags.items, 'INEXIA_VISUAL'),
      meta: parse<SlideMeta>(tag(tags.items, 'INEXIA_SLIDE')),
      planSlideId: tag(tags.items, 'INEXIA_PLAN_SLIDE'),
      buildId: tag(tags.items, 'INEXIA_BUILD'),
    };
  });
}

/** Identifiants des diapositives sélectionnées (lecture légère). */
export async function selectedSlideIds(): Promise<string[]> {
  return PowerPoint.run(async (ctx) => {
    const sel = ctx.presentation.getSelectedSlides().load('items/id');
    await ctx.sync();
    return sel.items.map((s) => s.id);
  });
}

/** Sélectionne plusieurs diapositives. */
export async function selectSlides(ids: string[]): Promise<void> {
  await PowerPoint.run(async (ctx) => {
    ctx.presentation.setSelectedSlides(ids);
    await ctx.sync();
  });
}

/** Suit la sélection de diapositive dans PowerPoint. Renvoie de quoi arrêter le suivi. */
export function watchSelection(onChange: () => void): () => void {
  let timer: ReturnType<typeof setTimeout> | undefined;
  const handler = () => {
    clearTimeout(timer);
    timer = setTimeout(onChange, 250);
  };
  try {
    Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, handler);
  } catch {
    return () => undefined;
  }
  return () => {
    clearTimeout(timer);
    try {
      Office.context.document.removeHandlerAsync(Office.EventType.DocumentSelectionChanged, { handler });
    } catch {
      // volet en cours de fermeture
    }
  };
}

export type SlideAction =
  | { type: 'regenerate' }
  /** title : titre à donner à une diapositive qui n'en a pas */
  | { type: 'pattern'; pattern: PatternId; title?: string }
  /** visual : identifiant choisi ; « none » : dessin par le code ; absent : visuel suivant */
  | { type: 'visual'; visual?: string }
  | { type: 'shorten' }
  | { type: 'reword' }
  /** Tableau ou graphique collé : mis aux couleurs et polices de la charte, contenu conservé */
  | { type: 'charter' }
  /** Modification demandée par l'utilisateur (« @diapo5 … ») */
  | { type: 'instruct'; text: string };

export const actionLabel = (a: SlideAction) =>
  a.type === 'charter'
    ? 'Mise à la charte'
    : a.type === 'regenerate'
    ? 'Diapositive refaite'
    : a.type === 'pattern'
      ? `Modèle « ${patternLabel(a.pattern)} » appliqué`
      : a.type === 'visual'
        ? a.visual === 'none'
          ? 'Dessin sans visuel de la trame'
          : 'Visuel appliqué'
        : a.type === 'shorten'
          ? 'Textes raccourcis'
          : a.type === 'reword'
            ? 'Textes reformulés'
            : 'Modification appliquée';

export const actionRunning = (a: SlideAction) =>
  a.type === 'charter' ? 'Mise à la charte…' : a.type === 'regenerate' ? 'Rédaction de la diapositive…' : a.type === 'pattern' ? 'Changement de modèle…' : a.type === 'visual' ? 'Changement de visuel…' : a.type === 'shorten' ? 'Raccourcissement des textes…' : a.type === 'reword' ? 'Reformulation des textes…' : 'Modification de la diapositive…';

/** Modèle demandé dans une consigne (« en frise », « sous forme de tableau »), s'il diffère. */
export function patternAsked(text: string, profile: TemplateProfile, current?: PatternId): PatternId | undefined {
  const norm = (s: string) => s.normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();
  const t = norm(text);
  const ok = new Set(availablePatterns(profile).map((p) => p.id));
  for (const p of PATTERNS) {
    if (!ok.has(p.id) || p.id === current) continue;
    const l = norm(p.label).replace(/^(matrice|liste a) /, '').replace(/s$/, '');
    if (new RegExp(`\\b(en|sous forme d[e']|transforme[rz]? en|passe[rz]? en|format) (une? |des )?${l.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}s?\\b`).test(t)) return p.id;
  }
  return undefined;
}

/** Visuels de la trame qui conviennent au contenu de la diapositive (pour le choix en vignettes). */
export async function visualChoices(sel: SelectedSlide, profile: TemplateProfile): Promise<{ id: string; label: string }[]> {
  if (!sel.spec) return [];
  const lib = await loadVisuals().catch(() => undefined);
  if (!lib) return [];
  return visualsFor(lib, sel.spec, reserve(profile.contentArea, takeawayOf(sel.spec))).map((v) => ({ id: v.id, label: v.label }));
}

export interface ActionContext {
  settings: LLMSettings;
  profile: TemplateProfile;
  /** Plan de la conversation qui contient cette diapositive (contexte de rédaction), s'il existe */
  plan?: PlanDoc;
  brief: string;
  attachments?: Attachment[];
  signal?: AbortSignal;
  /** Outils des connecteurs : la modification peut consulter les données de l'utilisateur */
  tools?: ConnectorTools;
  /** Avancement de la rédaction (réflexion du modèle, texte produit) */
  onProgress?: (p: LLMProgress) => void;
  /** Contenu déjà rédigé (reprise d'un document) */
  written?: AnySpec;
  /** Image de la diapositive d'origine, posée dans la zone d'image du modèle */
  picture?: { base64: string; ratio: number };
}

/** Diapositive du plan après une action : de quoi mettre le plan à jour. */
export interface PlanSlideUpdate {
  planSlideId: string;
  title: string;
  message: string;
  pattern: PatternId;
  /** Contenu de la diapositive, en une ligne (devient le « contenu prévu » du plan) */
  content: string;
  before: { title: string; message: string; content: string };
}

/** Diapositive d'origine ; `source` : elle garde son propre masque quand elle est rétablie. */
export interface SlideUndo {
  base64: string;
  index: number;
  source?: boolean;
  /** Diapositive ajoutée : l'annuler la supprime */
  added?: boolean;
}

export interface ActionResult {
  slideId: string;
  /** Diapositive d'origine, pour annuler */
  undo?: SlideUndo;
  note?: string;
  /** Diapositive rattachée à un plan : nouvel état, pour mettre le plan à jour */
  updated?: PlanSlideUpdate;
}

const sys = (base: string, ctx: ActionContext) => (ctx.tools?.prompt ? `${base}\n\n${ctx.tools.prompt}` : base);

/** Copie d'une diapositive (pour annuler une action). */
export async function snapshot(slideId: string): Promise<string> {
  return PowerPoint.run(async (ctx) => {
    const r = ctx.presentation.slides.getItem(slideId).exportAsBase64();
    await ctx.sync();
    return r.value;
  });
}

/** Annule une action : remet la diapositive d'origine à sa place et supprime la nouvelle (« » : simple ajout retiré). */
export async function undoAction(currentId: string, undo: SlideUndo): Promise<string> {
  if (undo.added) {
    await PowerPoint.run(async (ctx) => {
      ctx.presentation.slides.getItem(currentId).delete();
      await ctx.sync();
    });
    return '';
  }
  return PowerPoint.run(async (ctx) => {
    const slides = ctx.presentation.slides.load('items/id');
    await ctx.sync();
    const known = new Set(slides.items.map((s) => s.id));
    const at = slides.items.findIndex((s) => s.id === currentId);
    const pos = at >= 0 ? at : Math.min(undo.index - 1, slides.items.length);
    ctx.presentation.insertSlidesFromBase64(undo.base64, { formatting: undo.source ? PowerPoint.InsertSlideFormatting.keepSourceFormatting : PowerPoint.InsertSlideFormatting.useDestinationTheme, targetSlideId: currentId });
    await ctx.sync();
    const after = ctx.presentation.slides.load('items/id');
    await ctx.sync();
    const restored = after.items.find((s) => !known.has(s.id))?.id;
    if (!restored) throw new Error('diapositive d\'origine non réinsérée');
    ctx.presentation.slides.getItem(restored).moveTo(pos);
    if (at >= 0) ctx.presentation.slides.getItem(currentId).delete();
    ctx.presentation.setSelectedSlides([restored]);
    await ctx.sync();
    return restored;
  });
}

/** Plan minimal autour d'une diapositive seule (contexte de rédaction quand le plan n'est plus là). */
function soloPlan(slide: PlanSlide): PlanDoc {
  return { title: slide.title, subtitle: '', agenda: false, closing: false, notes: '', revision: 1, createdAt: new Date().toISOString(), sections: [{ id: 's', title: '', divider: false, slides: [slide] }] };
}

/** Texte du pied de page de la diapositive (repris sur la nouvelle). */
export async function footerOf(slideId: string): Promise<string> {
  try {
    return await PowerPoint.run(async (ctx) => {
      const shapes = ctx.presentation.slides.getItem(slideId).shapes.load('items/type');
      await ctx.sync();
      const phs = shapes.items.map((s) => (s.type === PowerPoint.ShapeType.placeholder ? s.placeholderFormat.load('type') : null));
      await ctx.sync();
      const f = shapes.items.find((_, i) => phs[i]?.type === PowerPoint.PlaceholderType.footer);
      if (!f) return '';
      const t = f.textFrame.textRange.load('text');
      await ctx.sync();
      return t.text;
    });
  } catch {
    return '';
  }
}

const REWRITE = {
  shorten:
    'Raccourcis chaque texte d\'environ un tiers : garde les idées, les chiffres et les noms, supprime les redites et les mots inutiles. Ne change pas le nombre d\'éléments.',
  reword:
    'Reformule chaque texte pour qu\'il soit plus clair et plus percutant (style de consultant : phrases courtes, verbes d\'action), sans changer le sens, les chiffres ni le nombre d\'éléments, et sans l\'allonger.',
};

/** Contenu modifié selon la demande de l'utilisateur : même modèle ; titre et message modifiables. */
/** Groupes, lignes fortes et bandeaux d'un tableau posé par le code : l'IA ne les voit pas, ils suivent si les lignes sont les mêmes. */
function keepTableForm(before: AnySpec, after: AnySpec): AnySpec {
  if (before.pattern !== 'table' || after.pattern !== 'table') return after;
  const { strong, breaks, band } = before.spec as { strong?: number[]; breaks?: unknown[]; band?: boolean };
  const same = before.spec.rows.length === after.spec.rows.length;
  return { ...after, spec: { ...after.spec, ...(band ? { band } : {}), ...(same && strong ? { strong } : {}), ...(same && breaks ? { breaks } : {}) } } as AnySpec;
}

async function instructSpec(sel: SelectedSlide, meta: SlideMeta, text: string, ctx: ActionContext): Promise<{ spec: AnySpec; title: string; message: string }> {
  const spec = sel.spec!;
  const schema = z.object({ title: z.string(), message: z.string(), content: SPEC_SCHEMAS[spec.pattern] });
  const out = await new LLMClient(ctx.settings).structured(
    [
      {
        role: 'system',
        content: sys(
          `Tu modifies une diapositive In Extenso, en français, selon la demande de l'utilisateur. Applique exactement la demande ; garde tel quel ce qu'elle ne vise pas (textes, chiffres, nombre d'éléments), sauf le titre et le message s'ils deviennent faux : corrige-les alors au plus juste (par exemple « Quatre » devient « Cinq »), sinon renvoie-les à l'identique. N'invente pas de chiffres : s'ils viennent des données de l'utilisateur, consulte les outils disponibles (connecteurs) ; sinon, écris « à compléter ». title : titre court (sans numéro de partie) ; message : phrase à retenir. Format du contenu : ${SPEC_GUIDES[spec.pattern]}`,
          ctx
        ),
      },
      {
        role: 'user',
        content: [
          ctx.brief ? `Contexte (extraits de la conversation, données déjà consultées comprises) :\n${ctx.brief.slice(-8000)}` : '',
          `Diapositive actuelle (JSON) :\n${JSON.stringify({ title: meta.title, message: meta.message, content: spec.spec })}`,
          `Demande : ${text}`,
        ]
          .filter(Boolean)
          .join('\n\n'),
      },
    ],
    schema,
    `modif_${spec.pattern}`,
    { signal: ctx.signal, onProgress: ctx.onProgress, ...toolOptions(ctx.tools) }
  );
  return { spec: keepTableForm(spec, normalise({ pattern: spec.pattern, spec: out.content } as AnySpec)), title: out.title.trim() || meta.title, message: out.message.trim() };
}

/** Contenu raccourci ou reformulé, même modèle. */
async function rewriteSpec(spec: AnySpec, how: 'shorten' | 'reword', ctx: ActionContext): Promise<AnySpec> {
  const client = new LLMClient(ctx.settings);
  const out = await client.structured(
    [
      { role: 'system', content: `Tu retouches le contenu d'une diapositive In Extenso, en français. ${REWRITE[how]} Format : ${SPEC_GUIDES[spec.pattern]}` },
      { role: 'user', content: `Contenu actuel (JSON) :\n${JSON.stringify(spec.spec)}` },
    ],
    SPEC_SCHEMAS[spec.pattern],
    `retouche_${spec.pattern}`,
    { signal: ctx.signal, onProgress: ctx.onProgress }
  );
  return keepTableForm(spec, normalise({ pattern: spec.pattern, spec: out } as AnySpec));
}

/** Titre posé faute de mieux à l'ajout d'une diapositive : à remplacer. */
const noTitle = (t: string) => !t.trim() || t.trim() === 'Diapositive ajoutée';

/**
 * Titre et sous-titre d'une diapositive mise au modèle : ceux écrits sur la diapositive, sinon ceux
 * du plan, sinon tirés de son contenu.
 */
async function withHeadings(sel: SelectedSlide, meta: SlideMeta, proposed: string | undefined, ctx: ActionContext): Promise<SlideMeta> {
  // Numéro de partie, conservé devant le nouveau titre
  const number = meta.heading.match(/^\d{1,2}\s*[—–-]\s*/)?.[0] ?? '';
  const own = sel.inexia ? '' : sel.title.replace(/^\d{1,2}\s*[—–-]\s*/, '');
  let title = [own, meta.title, proposed ?? ''].find((t) => !noTitle(t)) ?? '';
  let message = (!sel.inexia && sel.message.trim()) || meta.message.trim();
  if (!title || !message) {
    const texts = sel.inexia ? [meta.content, sel.spec ? specText(sel.spec) : ''] : (await slideMaterial(sel.id)).texts;
    const head = await new LLMClient(ctx.settings).structured(
      [
        { role: 'system', content: 'Tu donnes à une diapositive In Extenso son titre et son sous-titre, en français, sans rien inventer. title : 2 à 6 mots. message : la phrase à retenir, 20 mots au plus.' },
        { role: 'user', content: `Titre : ${title || '(aucun)'}\nContenu :\n${texts.join('\n').slice(0, 4000)}` },
      ],
      z.object({ title: z.string(), message: z.string() }),
      'titre_et_sous_titre',
      { signal: ctx.signal, onProgress: ctx.onProgress }
    );
    title ||= head.title;
    message ||= head.message;
  }
  return { ...meta, title, message, heading: meta.heading.includes(title) ? meta.heading : `${number}${title}` };
}

/** Photos des modèles à image, si une banque d'images est configurée ; sinon la zone reste vide. */
export async function fillPhotos(r: RenderedSlide, spec: AnySpec, title: string, settings: LLMSettings): Promise<void> {
  if (!r.images.length || !hasImageKeys(settings)) return;
  const queries = spec.pattern === 'gallery' ? spec.spec.items.map((x) => x.imageQuery) : spec.pattern === 'imageText' ? [spec.spec.imageQuery] : [];
  for (const [i, z] of r.images.entries()) {
    const query = (queries[i] ?? queries[0] ?? title).trim();
    try {
      const found = await searchPhotos(query, settings, { perPage: 4, orientation: orientationOf(z.ratio, 1) });
      if (found[0]) {
        await placePhoto({ ...z, slideId: r.slideId, query }, await croppedBase64(found[0], z.ratio), found[0]);
        trackUse(found[0], settings);
      }
    } catch {
      // zone laissée vide : l'utilisateur peut y mettre une image
    }
  }
}

/** Refait une diapositive InexIA (même place, mêmes étiquettes de série). */
async function remake(sel: SelectedSlide, action: SlideAction, ctx: ActionContext): Promise<ActionResult> {
  const uses = await readUses().catch(() => [] as SlideUse[]);
  let meta = sel.meta ?? { title: sel.title.replace(/^\d{1,2}\s*[—–-]\s*/, ''), message: sel.message, content: '', heading: sel.title, accent: ctx.profile.palette.accents[0]?.hex ?? '#C00000' };
  // Consigne qui demande un autre modèle (« en frise ») : rédaction dans ce modèle, consigne comprise
  const asked = action.type === 'instruct' ? patternAsked(action.text, ctx.profile, sel.pattern) : undefined;
  const pattern = action.type === 'pattern' ? action.pattern : (asked ?? sel.pattern!);
  // Diapositive ajoutée à la main : numéro, couleur et contenu viennent du plan
  const planned = ctx.plan && buildDeck(ctx.plan, ctx.profile).items.find((i) => i.kind === 'content' && i.slide.id === sel.planSlideId);
  if (sel.added && planned?.kind === 'content') {
    meta = { title: planned.slide.title, message: planned.slide.message, content: planned.slide.content, heading: planned.title, accent: planned.accent };
  } else if (!planned && (!sel.inexia || action.type === 'pattern' || action.type === 'regenerate')) {
    // Hors plan : la couleur la moins employée dans la présentation
    meta = { ...meta, accent: freshAccent(ctx.profile, uses, sel.index - 1, sel.id, sel.inexia ? meta.accent : undefined) };
  }
  // Une diapositive mise au modèle a toujours un titre et un sous-titre (reportés dans le plan)
  if (action.type === 'pattern') meta = await withHeadings(sel, meta, action.title, ctx);
  // Le contenu actuel sert de matière : un changement de modèle ou une nouvelle rédaction garde le sujet
  const current = sel.spec ? specText(sel.spec).replace(/\n/g, ' ; ') : !sel.inexia ? (await slideMaterial(sel.id)).texts.join('\n') : '';
  const data = sel.table || sel.chart ? ' Les valeurs sont recopiées exactement, sans ligne oubliée ; des colonnes peuvent être réunies.' : '';
  // Diapositive écrite par l'utilisateur : mise en forme de son texte, sans le compléter
  const own = sel.inexia ? '' : ' Reprends seulement ce qui est écrit : ni élément ajouté, ni mention « à compléter » ; un champ sans matière reste vide.';
  const content = [meta.content, current && `Contenu actuel de la diapositive, à reprendre (faits, chiffres, mentions « à compléter »).${own}${data}\n${current}`, action.type === 'instruct' && `Modification demandée par l'utilisateur : ${action.text}`].filter(Boolean).join('\n');
  const planSlide: PlanSlide = { id: sel.planSlideId ?? `edit-${sel.id}`, title: meta.title, message: meta.message, pattern, content };
  const plan = ctx.plan && ctx.plan.sections.some((s) => s.slides.some((x) => x.id === planSlide.id)) ? ctx.plan : soloPlan(planSlide);
  const planWithSlide: PlanDoc = { ...plan, sections: plan.sections.map((s) => ({ ...s, slides: s.slides.map((x) => (x.id === planSlide.id ? planSlide : x)) })) };

  const long = !sel.inexia && sel.table && action.type === 'pattern' && action.pattern === 'table' ? (await slideMaterial(sel.id)).long : undefined;
  // Contenu : réécrit, retouché ou repris tel quel
  let spec: AnySpec;
  if (ctx.written) {
    spec = ctx.written;
  } else if (long) {
    spec = await longTableSpec(long, ctx);
  } else if (action.type === 'shorten' || action.type === 'reword') {
    if (!sel.spec) throw new Error('contenu d\'origine introuvable sur la diapositive');
    spec = await rewriteSpec(sel.spec, action.type, ctx);
  } else if (action.type === 'visual') {
    if (!sel.spec) throw new Error('contenu d\'origine introuvable sur la diapositive');
    spec = sel.spec;
  } else if (action.type === 'instruct' && !asked && sel.spec) {
    const r = await instructSpec(sel, meta, action.text, ctx);
    spec = r.spec;
    // Titre changé : le titre affiché (avec numéro de partie) suit
    const heading = meta.heading.includes(meta.title) ? meta.heading.replace(meta.title, r.title) : r.title;
    meta = { ...meta, title: r.title, message: r.message, heading };
    planSlide.title = r.title;
    planSlide.message = r.message;
  } else {
    spec = await writeSlideContent({ settings: ctx.settings, plan: planWithSlide, slide: planSlide, brief: ctx.brief, attachments: ctx.attachments, signal: ctx.signal, tools: ctx.tools, onProgress: ctx.onProgress, area: ctx.profile.contentArea });
  }

  // Visuel de la trame : le suivant pour « autre visuel », sinon le même s'il convient encore
  let visual: Visual | undefined;
  let note: string | undefined;
  if (ctx.settings.visuals !== false) {
    const lib = await loadVisuals().catch(() => undefined);
    if (lib) {
      const area = reserve(ctx.profile.contentArea, takeawayOf(spec));
      const options = visualsFor(lib, spec, area);
      if (action.type === 'visual' && action.visual === 'none') visual = undefined;
      else if (action.type === 'visual' && action.visual) {
        visual = options.find((v) => v.id === action.visual);
        if (!visual) throw new Error('ce visuel ne convient pas à ce contenu (nombre d\'éléments ou textes trop longs)');
      } else if (action.type === 'visual') {
        if (!options.length) throw new Error('aucun visuel de la trame ne convient à ce contenu (nombre d\'éléments ou textes trop longs)');
        const at = options.findIndex((v) => v.id === sel.visual);
        visual = at < 0 ? options[0] : options[(at + 1) % options.length];
        if (options.length === 1 && at === 0) note = 'Un seul visuel convient à ce contenu.';
      } else visual = options.find((v) => v.id === sel.visual) ?? freshVisual(options, uses, spec.pattern, sel.index - 1, sel.id);
    }
  }
  if (action.type === 'visual' && action.visual !== 'none' && !visual) throw new Error('visuels de la trame désactivés dans les Réglages');

  if (ctx.signal?.aborted) throw new DOMException('Arrêté', 'AbortError');
  if (!sel.inexia) {
    const parts = [`Modèle ${patternLabel(spec.pattern)}${visual ? `, visuel « ${visual.label} »` : ''}.`];
    if (sel.table || sel.chart) parts.push('Données reprises : vérifiez les chiffres.');
    if (await slideObjects(sel.id)) parts.push('Les images de l\'original ne sont pas reprises (« Annuler » les retrouve).');
    note = parts.join(' ');
  }
  const undo = { base64: await snapshot(sel.id), index: sel.index };
  // Étiquettes de la nouvelle diapositive : le contenu prévu d'origine, sans le texte repris
  const { item, deck } = contentItem(ctx.profile, { ...planSlide, content: meta.content }, meta.heading, meta.accent, (await footerOf(sel.id)) || ctx.plan?.title);
  // Même dessin après une simple retouche ; un autre quand la mise en forme est refaite
  const drawn = uses.find((u) => u.id === sel.id);
  const same = drawn?.pattern === 'cards' && !drawn.visual && action.type !== 'pattern' && action.type !== 'regenerate';
  const look = same ? (drawn.look ?? 0) : freshLook(uses, sel.id);
  const r = await renderItem(item, deck, ctx.profile, spec, undefined, sel.buildId, visual, look);
  await moveInPlace(r.slideId, sel.id);

  // Image d'origine, sinon (modèles à photo) nouvelle recherche
  if (ctx.picture && r.images[0]) await placeOwnImage(r.slideId, r.images[0].shapeId, ctx.picture);
  else await fillPhotos(r, spec, meta.title, ctx.settings);
  const updated: PlanSlideUpdate | undefined = sel.planSlideId
    ? {
        planSlideId: sel.planSlideId,
        title: meta.title,
        message: meta.message,
        pattern: spec.pattern,
        content: specText(spec).replace(/\n/g, ' ; '),
        before: { title: sel.meta?.title ?? sel.title, message: sel.meta?.message ?? sel.message, content: current },
      }
    : undefined;
  return { slideId: r.slideId, undo, note, updated };
}

/** La diapositive porte-t-elle des images ou des objets qu'un modèle ne reprend pas ? */
export async function slideObjects(slideId: string): Promise<boolean> {
  return PowerPoint.run(async (ctx) => {
    const shapes = ctx.presentation.slides.getItem(slideId).shapes.load('items/type');
    await ctx.sync();
    return shapes.items.some((s) => /image|group|media|unsupported|smartArt/i.test(String(s.type)));
  });
}

/** La nouvelle diapositive (créée à la fin) prend la place de l'ancienne, qui est supprimée. */
export async function moveInPlace(newId: string, oldId: string) {
  await PowerPoint.run(async (ctx) => {
    const slides = ctx.presentation.slides.load('items/id');
    await ctx.sync();
    const at = slides.items.findIndex((s) => s.id === oldId);
    if (at >= 0) ctx.presentation.slides.getItem(newId).moveTo(at);
    await ctx.sync();
    ctx.presentation.slides.getItem(oldId).delete();
    ctx.presentation.setSelectedSlides([newId]);
    await ctx.sync();
  });
}

/** Image entière dans la zone, à ses proportions (rien n'est rogné). */
async function placeOwnImage(slideId: string, shapeId: string, picture: { base64: string; ratio: number }) {
  const box = await PowerPoint.run(async (ctx) => {
    const slide = ctx.presentation.slides.getItem(slideId);
    const zone = slide.shapes.getItem(shapeId).load('left,top,width,height');
    await ctx.sync();
    const width = Math.min(zone.width, zone.height * picture.ratio);
    const height = width / picture.ratio;
    const at = { left: zone.left + (zone.width - width) / 2, top: zone.top + (zone.height - height) / 2, width, height };
    zone.delete();
    ctx.presentation.setSelectedSlides([slideId]);
    await ctx.sync();
    return at;
  });
  await insertImage(picture.base64, box);
}

/** Zones de texte retouchables d'une diapositive quelconque (hors pied de page, numéro, date). */
async function editableTexts(slideId: string): Promise<{ id: string; text: string }[]> {
  return PowerPoint.run(async (ctx) => {
    const shapes = ctx.presentation.slides.getItem(slideId).shapes.load('items/id,items/type');
    await ctx.sync();
    const phs = shapes.items.map((s) => (s.type === PowerPoint.ShapeType.placeholder ? s.placeholderFormat.load('type,containedType') : null));
    await ctx.sync();
    const textual = new Set<string>([PowerPoint.ShapeType.geometricShape, PowerPoint.ShapeType.textBox, PowerPoint.ShapeType.placeholder]);
    // Zone remplie (image, graphique) : pas de cadre de texte
    const texts = shapes.items.map((s, i) => (textual.has(s.type) && !phs[i]?.containedType ? s.textFrame.load('hasText') : null));
    await ctx.sync();
    const keep = shapes.items.filter((_, i) => texts[i]?.hasText && !/footer|slideNumber|date/i.test(String(phs[i]?.type ?? '')));
    const ranges = keep.map((s) => s.textFrame.textRange.load('text'));
    await ctx.sync();
    return keep.map((s, i) => ({ id: s.id, text: ranges[i].text })).filter((x) => x.text.trim().length > 2);
  });
}

/**
 * Tous les textes d'une diapositive (groupes et tableaux compris, hors numéro, pied de page et date)
 * et le nombre de formes. Lève une erreur si la diapositive n'existe plus.
 */
async function readAllTexts(slideId: string): Promise<{ count: number; parts: string[] }> {
  return PowerPoint.run(async (ctx) => {
      const textual = new Set<string>([PowerPoint.ShapeType.geometricShape, PowerPoint.ShapeType.textBox, PowerPoint.ShapeType.placeholder, PowerPoint.ShapeType.freeform]);
      const parts: string[] = [];
      let count = 0;
      // Formes d'un niveau, puis celles des groupes (visuels de la bibliothèque) et des tableaux
      const walk = async (shapes: PowerPoint.ShapeCollection | PowerPoint.ShapeScopedCollection, depth: number) => {
        shapes.load('items/id,items/type');
        await ctx.sync();
        const phs = shapes.items.map((s) => (s.type === PowerPoint.ShapeType.placeholder ? s.placeholderFormat.load('type,containedType') : null));
        await ctx.sync();
        // Numéro, pied de page et date changent sans retouche (diapositives déplacées) : ignorés
        const kept = shapes.items.filter((_, i) => !/footer|slideNumber|date/i.test(String(phs[i]?.type ?? '')));
        count += kept.length;
        const frames = kept.map((s) => (textual.has(s.type) && !phs[shapes.items.indexOf(s)]?.containedType ? s.textFrame.load('hasText') : null));
        const tables = kept.map((s) => (s.type === PowerPoint.ShapeType.table ? s.getTable().load('values') : null));
        await ctx.sync().catch(() => undefined);
        const ranges = kept.map((s, i) => (frames[i]?.hasText ? s.textFrame.textRange.load('text') : null));
        await ctx.sync();
        for (const [i, s] of kept.entries()) {
          parts.push(ranges[i]?.text ?? '');
          try {
            if (tables[i]) parts.push(JSON.stringify(tables[i]!.values));
          } catch {
            // tableau illisible avec cette version d'Office
          }
          if (s.type === PowerPoint.ShapeType.group && depth < 4) await walk(s.group.shapes, depth + 1);
        }
      };
      await walk(ctx.presentation.slides.getItem(slideId).shapes, 0);
      return { count, parts };
  });
}

/**
 * Empreinte d'une diapositive (ses textes et le nombre de formes) : sert à savoir si elle a été
 * retouchée depuis une action, avant de l'annuler. `null` si elle n'existe plus.
 */
export async function slideFingerprint(slideId: string): Promise<string | null> {
  try {
    const { count, parts } = await readAllTexts(slideId);
    const text = parts.join('\u0001');
    let h = 0;
    for (let i = 0; i < text.length; i++) h = (Math.imul(h, 31) + text.charCodeAt(i)) | 0;
    return `${PRINT_VERSION}${count}:${text.length}:${h}`;
  } catch {
    return null;
  }
}

/** Version du calcul d'empreinte : une empreinte d'une autre version est recalculée, pas comparée. */
const PRINT_VERSION = 'v2:';

/** Étiquette de la diapositive : son empreinte au dernier passage d'InexIA (création, modification). */
const PRINT_TAG = 'INEXIA_PRINT';
/** Textes au même moment : pour dire ce qu'une retouche a ajouté ou changé. */
const TEXTS_TAG = 'INEXIA_TEXTS';

/**
 * Note l'empreinte actuelle des diapositives : toute différence ultérieure sera une retouche
 * faite à la main. À appeler après chaque création ou modification par InexIA.
 */
export async function stampSlides(ids: string[]): Promise<void> {
  for (const id of ids) {
    const print = await slideFingerprint(id);
    if (!print) continue;
    const texts = await slideTexts(id).catch(() => undefined);
    await PowerPoint.run(async (ctx) => {
      if (texts) ctx.presentation.slides.getItem(id).tags.add(TEXTS_TAG, JSON.stringify(texts).slice(0, 20000));
      ctx.presentation.slides.getItem(id).tags.add(PRINT_TAG, print);
      await ctx.sync();
    }).catch(() => undefined);
  }
}

/**
 * Diapositive retouchée à la main depuis le dernier passage d'InexIA ? `undefined` si elle n'a pas
 * d'empreinte (créée avant ce suivi) : l'empreinte actuelle est alors notée comme référence.
 */
export async function manuallyEdited(slideId: string): Promise<boolean | undefined> {
  const saved = await PowerPoint.run(async (ctx) => {
    const tags = ctx.presentation.slides.getItem(slideId).tags.load('items/key,items/value');
    await ctx.sync();
    return { print: tag(tags.items, PRINT_TAG), content: /^(content|added)$/.test(tag(tags.items, 'INEXIA_KIND') ?? '') && !!tag(tags.items, 'INEXIA_PLAN_SLIDE') };
  }).catch(() => null);
  if (!saved?.content) return false;
  const now = await slideFingerprint(slideId);
  if (!now) return false;
  if (!saved.print || !saved.print.startsWith(PRINT_VERSION)) {
    await stampSlides([slideId]);
    return undefined;
  }
  return now !== saved.print;
}

/** Diapositives de contenu InexIA retouchées à la main (vérification à l'ouverture du volet). */
export async function scanManualEdits(): Promise<string[]> {
  const ids = await PowerPoint.run(async (ctx) => {
    const slides = ctx.presentation.slides.load('items/id');
    await ctx.sync();
    const tags = slides.items.map((s) => s.tags.load('items/key,items/value'));
    await ctx.sync();
    return slides.items.filter((_, i) => /^(content|added)$/.test(tag(tags[i].items, 'INEXIA_KIND') ?? '') && tag(tags[i].items, 'INEXIA_PLAN_SLIDE')).map((s) => s.id);
  });
  const out: string[] = [];
  for (const id of ids) if (await manuallyEdited(id)) out.push(id);
  return out;
}

/** Textes de la diapositive, dans l'ordre (pour décrire une retouche au modèle). */
export async function slideTexts(slideId: string): Promise<string[]> {
  return (await readAllTexts(slideId)).parts.map((t) => t.trim()).filter(Boolean);
}

/** Textes notés au dernier passage d'InexIA (avant retouche) ; absents sur les anciennes diapositives. */
export async function stampedTexts(slideId: string): Promise<string[] | undefined> {
  return PowerPoint.run(async (ctx) => {
    const tags = ctx.presentation.slides.getItem(slideId).tags.load('items/key,items/value');
    await ctx.sync();
    return parse<string[]>(tag(tags.items, TEXTS_TAG));
  });
}

/**
 * Matière d'une diapositive posée à la main : ses textes, les cellules de ses tableaux (colonnes
 * vides retirées) et les données de ses graphiques. `tooBig` : trop de données pour qu'un modèle
 * les reprenne toutes.
 */
export async function slideMaterial(slideId: string): Promise<{ texts: string[]; tooBig?: string; long?: LongTable }> {
  // Les tableaux sont relus à part : ceux d'une zone de contenu échappent à la lecture des textes
  const texts = (await slideTexts(slideId)).filter((t) => !t.startsWith('[['));
  let tooBig: string | undefined;
  let long: LongTable | undefined;
  const { tables, charts } = await PowerPoint.run(async (ctx) => {
    const shapes = ctx.presentation.slides.getItem(slideId).shapes.load('items/type');
    await ctx.sync();
    const phs = shapes.items.map((s) => (s.type === PowerPoint.ShapeType.placeholder ? s.placeholderFormat.load('containedType') : null));
    await ctx.sync();
    const is = (i: number, type: string) => String(shapes.items[i].type) === type || String(phs[i]?.containedType ?? '') === type;
    const found = shapes.items.filter((_, i) => is(i, 'Table')).map((s) => s.getTable().load('values'));
    await ctx.sync();
    return { tables: found.map((t) => t.values), charts: shapes.items.filter((_, i) => is(i, 'Chart')).length };
  });
  for (const values of tables) {
    const used = (values[0] ?? []).map((_, k) => values.slice(1).some((row) => row[k]?.trim()));
    const rows = values.map((row) => row.filter((_, k) => used[k]).map((c) => c.replace(/\s+/g, ' ').trim()));
    // Sans ligne d'en-têtes (collage d'Excel) : la première ligne porte déjà des valeurs
    const header = !rows[0]?.some((c) => /\d/.test(c) && /^[\d\s.,€%+\-−]+$/.test(c));
    const data = header ? rows.slice(1) : rows;
    if (data.length > 8) {
      // Seul sur sa diapositive et pas démesuré : repris en entier, cellule pour cellule
      if (tables.length === 1 && !charts && data.length <= LONG_TABLE_ROWS && (rows[0]?.length ?? 0) <= 6) long = { headers: header ? rows[0] : undefined, rows: data };
      else tooBig = `Tableau de ${data.length} lignes et ${rows[0]?.length ?? 0} colonnes`;
    }
    texts.push(`Tableau (première ligne : en-têtes) :\n${rows.map((r) => r.join(' | ')).join('\n')}`);
  }
  if (charts) {
    const r = await PowerPoint.run(async (ctx) => {
      const file = ctx.presentation.slides.getItem(slideId).exportAsBase64();
      await ctx.sync();
      return file.value;
    });
    const zip = await JSZip.loadAsync(r, { base64: true });
    const parts = Object.keys(zip.files).filter((n) => /^ppt\/charts\/chart[^/]*\.xml$/.test(n));
    // Format récent (cascade, compartimentage) : données illisibles ici
    if (!parts.length) tooBig = 'Graphique d\'un type non lu';
    for (const n of parts) {
      const d = chartData(await zip.file(n)!.async('string'));
      if (d.categories.length > 12 || d.series.length > 3) tooBig = `Graphique de ${d.series.length} séries sur ${d.categories.length} points`;
      texts.push(`Graphique « ${d.title} » — catégories : ${d.categories.join(' | ')}\n${d.series.map((s) => `${s.name} : ${s.values.join(' | ')}`).join('\n')}`);
    }
  }
  return { texts, tooBig, long };
}

/** Tableau trop long pour être réécrit par l'IA : ses cellules, et ses en-têtes s'il en a. */
export interface LongTable {
  headers?: string[];
  rows: string[][];
}

/** Modèle « Tableau » avec les cellules telles quelles ; seuls des en-têtes absents sont nommés. */
async function longTableSpec(t: LongTable, ctx: ActionContext): Promise<AnySpec> {
  let headers = t.headers;
  if (!headers) {
    const n = t.rows[0].length;
    const out = await new LLMClient(ctx.settings).structured(
      [
        { role: 'system', content: `Tu nommes les ${n} colonnes d'un tableau, en français, 1 à 3 mots chacune, d'après ses valeurs. headers : exactement ${n} intitulés.` },
        { role: 'user', content: t.rows.slice(0, 6).map((r) => r.join(' | ')).join('\n') },
      ],
      z.object({ headers: z.array(z.string()) }),
      'en_tetes_tableau',
      { signal: ctx.signal, onProgress: ctx.onProgress }
    );
    headers = Array.from({ length: n }, (_, i) => out.headers[i] ?? '');
  }
  return { pattern: 'table', spec: { headers, rows: t.rows, highlight: 0, takeaway: '' } };
}

/** Raccourcit, reformule ou modifie selon une consigne les textes d'une diapositive qui n'a pas été créée par InexIA. */
async function retouchTexts(sel: SelectedSlide, how: string, ctx: ActionContext, withTools = false): Promise<ActionResult> {
  const items = await editableTexts(sel.id);
  if (!items.length) throw new Error('aucun texte à retoucher sur cette diapositive');
  const schema = z.object({ texts: z.array(z.object({ id: z.string(), text: z.string() })) });
  const out = await new LLMClient(ctx.settings).structured(
    [
      {
        role: 'system',
        content: sys(
          `Tu retouches les textes d'une diapositive In Extenso, en français. ${how} Garde les retours à la ligne (un paragraphe par ligne) et le même nombre de lignes quand c'est une liste. Le titre reste court. Renvoie chaque texte avec son identifiant.${withTools ? ' Si la demande porte sur des données de l\'utilisateur, consulte les outils disponibles plutôt que d\'inventer.' : ''}`,
          withTools ? ctx : { ...ctx, tools: undefined }
        ),
      },
      {
        role: 'user',
        content: [withTools && ctx.brief ? `Contexte (extraits de la conversation) :\n${ctx.brief.slice(-6000)}` : '', `Textes de la diapositive :\n${JSON.stringify(items)}`].filter(Boolean).join('\n\n'),
      },
    ],
    schema,
    'retouche_textes',
    { signal: ctx.signal, onProgress: ctx.onProgress, ...(withTools ? toolOptions(ctx.tools) : {}) }
  );
  const undo = { base64: await snapshot(sel.id), index: sel.index };
  const byId = new Map(out.texts.map((t) => [t.id, t.text.replace(/\r\n?/g, '\n')]));
  await PowerPoint.run(async (c) => {
    const shapes = c.presentation.slides.getItem(sel.id).shapes;
    for (const it of items) {
      const t = byId.get(it.id);
      if (t && t.trim() && t !== it.text) shapes.getItem(it.id).textFrame.textRange.text = t;
    }
    await c.sync();
  });
  return { slideId: sel.id, undo };
}

/** Tableaux et graphiques d'une diapositive aux couleurs et polices de la charte, contenu conservé. */
async function charter(sel: SelectedSlide, ctx: ActionContext): Promise<ActionResult> {
  if (sel.table && !Office.context.requirements.isSetSupported('PowerPointApi', '1.9')) throw new Error('cette version de PowerPoint ne permet pas de mettre un tableau à la charte');
  // Couleur de la partie où se trouve la diapositive
  const planned = ctx.plan && buildDeck(ctx.plan, ctx.profile).items.find((i) => i.kind === 'content' && i.slide.id === sel.planSlideId);
  const accent = planned && planned.kind === 'content' ? planned.accent : freshAccent(ctx.profile, await readUses().catch(() => []), sel.index - 1, sel.id, sel.meta?.accent);
  const heading = ctx.profile.fonts.heading || 'Arial';
  const body = ctx.profile.fonts.body || 'Arial';
  const area = ctx.profile.contentArea;
  const pt = (cm: number) => cm * (72 / 2.54);
  const undo = { base64: await snapshot(sel.id), index: sel.index };
  let slideId = sel.id;
  if (sel.table) await charterTables();
  if (sel.chart) slideId = await charterCharts();
  const updated = sel.free ? await addHeadings(slideId) : undefined;
  return { slideId, undo, note: 'Les données sont conservées.', updated };

  /** Titre et sous-titre posés s'ils manquent, et reportés dans le plan. */
  async function addHeadings(id: string): Promise<PlanSlideUpdate | undefined> {
    const item = planned && planned.kind === 'content' ? planned : undefined;
    const before = { title: item?.slide.title ?? sel.title, message: item?.slide.message ?? sel.message, content: item?.slide.content ?? '' };
    const meta = await withHeadings(sel, { ...before, heading: item?.title ?? before.title, accent }, undefined, ctx);
    await PowerPoint.run(async (c) => {
      const shapes = c.presentation.slides.getItem(id).shapes.load('items/type,items/name');
      await c.sync();
      const phs = shapes.items.map((s) => (s.type === PowerPoint.ShapeType.placeholder ? s.placeholderFormat.load('type') : null));
      await c.sync();
      const ph = (re: RegExp) => shapes.items.find((_, i) => re.test(String(phs[i]?.type ?? '')));
      const put = (shape: PowerPoint.Shape | undefined, text: string, box: { x: number; y: number; w: number; h: number }, name: string, font: { size: number; color: string; name: string }) => {
        const target = shape ?? shapes.addTextBox(text, { left: pt(box.x), top: pt(box.y), width: pt(box.w), height: pt(box.h) });
        if (shape) target.textFrame.textRange.text = text;
        else {
          target.name = name;
          Object.assign(target.textFrame.textRange.font, { ...font, bold: true });
        }
      };
      if (!sel.title.trim()) put(ph(/^(title|centerTitle)$/i), meta.heading, { x: area.x, y: 0.8, w: area.w, h: 1.6 }, 'inexia-title', { size: 24, color: accent, name: heading });
      if (!sel.message.trim()) put(shapes.items.find((s) => s.name === 'inexia-message') ?? ph(/subtitle/i), meta.message, ctx.profile.messageArea, 'inexia-message', { size: 15, color: '#1A1A1A', name: body });
      await c.sync();
    });
    if (!sel.planSlideId || !item) return undefined;
    return { planSlideId: sel.planSlideId, title: meta.title, message: meta.message, pattern: item.slide.pattern, content: before.content, before };
  }

  /** Sur place : en-tête en couleur d'accent, lignes blanches séparées par un filet. */
  async function charterTables() {
    const count = await PowerPoint.run(async (c) => {
    const shapes = c.presentation.slides.getItem(sel.id).shapes.load('items/type,items/left,items/top,items/width');
    await c.sync();
    const phs = shapes.items.map((s) => (s.type === PowerPoint.ShapeType.placeholder ? s.placeholderFormat.load('containedType') : null));
    await c.sync();
    const tables = shapes.items.filter((s, i) => String(s.type) === 'Table' || String(phs[i]?.containedType ?? '') === 'Table');
    for (const shape of tables) {
      const table = shape.getTable();
      table.load('rowCount,columnCount');
      table.columns.load('items/width');
      await c.sync();
      const cells: { cell: PowerPoint.TableCell; row: number }[] = [];
      for (let r = 0; r < table.rowCount; r++)
        for (let k = 0; k < table.columnCount; k++) {
          const cell = table.getCellOrNullObject(r, k);
          cell.load('rowIndex');
          cells.push({ cell, row: r });
        }
      await c.sync();
      for (const { cell, row } of cells) {
        // Cellule absorbée par une fusion : rien à mettre en forme
        if (cell.isNullObject) continue;
        cell.fill.setSolidColor('#FFFFFF');
        cell.font.name = row === 0 ? heading : body;
        cell.font.size = row === 0 ? 12 : 11;
        cell.font.bold = row === 0;
        cell.font.italic = false;
        cell.font.color = row === 0 ? accent : '#1A1A1A';
        // Filets à effacer mis en blanc : PowerPoint applique `transparency` à l'envers
        for (const edge of row === 0 ? [cell.borders.left, cell.borders.right, cell.borders.top] : [cell.borders.left, cell.borders.right]) {
          edge.color = '#FFFFFF';
          edge.weight = 0.75;
        }
        cell.borders.bottom.color = row === 0 ? accent : '#D0D0D0';
        cell.borders.bottom.weight = row === 0 ? 1.5 : 0.75;
      }
      // Un seul tableau : replacé sur la zone de contenu, à sa largeur au plus
      if (tables.length === 1) {
        const ratio = Math.min(1, pt(area.w) / shape.width);
        if (ratio < 1) for (const col of table.columns.items) col.width = col.width * ratio;
        shape.left = pt(area.x);
        shape.top = pt(area.y);
      }
      await c.sync();
    }
      return tables.length;
    });
    if (!count) throw new Error('aucun tableau sur cette diapositive');
  }

  /** Un graphique seul est d'abord ramené dans la zone de contenu, puis son XML est réécrit. */
  async function charterCharts(): Promise<string> {
    await PowerPoint.run(async (c) => {
      const shapes = c.presentation.slides.getItem(sel.id).shapes.load('items/type,items/width,items/height');
      await c.sync();
      const charts = shapes.items.filter((s) => String(s.type) === 'Chart');
      if (charts.length !== 1 || sel.table) return;
      const [shape] = charts;
      const ratio = Math.min(1, pt(area.w) / shape.width, pt(area.h) / shape.height);
      const width = shape.width * ratio;
      shape.height = shape.height * ratio;
      shape.width = width;
      shape.left = pt(area.x + area.w / 2) - width / 2;
      shape.top = pt(area.y);
      await c.sync();
    });
    const others = ctx.profile.palette.accents.map((a) => a.hex).filter((x) => x.toUpperCase() !== accent.toUpperCase());
    const style = {
      colors: [accent, '#8C8C8C', others[0] ?? '#404040', others[1] ?? '#595959', mix(accent, '#FFFFFF', 0.5), '#BFBFBF'],
      text: '#595959',
      title: '#1A1A1A',
      grid: '#D9D9D9',
      heading,
      body,
    };
    return patchSlide(sel.id, async (zip, _path, slideXml) => {
      const parts = Object.keys(zip.files).filter((n) => /^ppt\/charts\/chart[^/]*\.xml$/.test(n));
      // Cascade, compartimentage… : format récent (« chartex ») non pris en charge
      if (!parts.length) throw new Error('ce type de graphique ne peut pas être mis à la charte');
      for (const n of parts) zip.file(n, charterChartXml(await zip.file(n)!.async('string'), style));
      return slideXml;
    });
  }
}

/** Applique une action à la diapositive sélectionnée. */
export async function runSlideAction(sel: SelectedSlide, action: SlideAction, ctx: ActionContext): Promise<ActionResult> {
  if (action.type === 'charter') return charter(sel, ctx);
  if (sel.inexia || action.type === 'pattern') return remake(sel, action, ctx);
  if (action.type === 'shorten' || action.type === 'reword') return retouchTexts(sel, REWRITE[action.type], ctx);
  if (action.type === 'instruct')
    return retouchTexts(sel, `Applique exactement la demande de l'utilisateur et laisse tel quel ce qu'elle ne vise pas : « ${action.text} ». Un texte inchangé est renvoyé à l'identique.`, ctx, true);
  throw new Error('cette diapositive n\'a pas été créée par InexIA : seules les retouches de texte sont possibles');
}

/**
 * Position (1 = première) de la diapositive créée pour une diapositive du plan ; dans la même série
 * que `buildId` de préférence (un plan créé deux fois a deux diapositives).
 */
export async function slideIndexOfPlanSlide(planSlideId: string, buildId?: string): Promise<number | undefined> {
  return PowerPoint.run(async (ctx) => {
    const slides = ctx.presentation.slides.load('items/id');
    await ctx.sync();
    const tags = slides.items.map((s) => s.tags.load('items/key,items/value'));
    await ctx.sync();
    const found = slides.items.map((_, i) => ({ i, plan: tag(tags[i].items, 'INEXIA_PLAN_SLIDE'), build: tag(tags[i].items, 'INEXIA_BUILD') })).filter((x) => x.plan === planSlideId);
    const best = found.find((x) => buildId && x.build === buildId) ?? found[found.length - 1];
    return best ? best.i + 1 : undefined;
  });
}

/** Sélectionne la diapositive n (1 = première) dans PowerPoint et la lit. */
export async function selectSlideAt(n: number): Promise<SelectedSlide | undefined> {
  const ok = await PowerPoint.run(async (ctx) => {
    const all = ctx.presentation.slides.load('items/id');
    await ctx.sync();
    const s = all.items[n - 1];
    if (!s) return false;
    ctx.presentation.setSelectedSlides([s.id]);
    await ctx.sync();
    return true;
  });
  return ok ? readSelectedSlide() : undefined;
}

/** Numéros et titres des diapositives (pour la mention « @diapo »). */
export async function slideTitles(): Promise<{ index: number; title: string }[]> {
  return PowerPoint.run(async (ctx) => {
    const all = ctx.presentation.slides.load('items/id');
    await ctx.sync();
    const shapes = all.items.map((s) => s.shapes.load('items/type,items/name'));
    await ctx.sync();
    const phs = shapes.map((c) => c.items.map((s) => (s.type === PowerPoint.ShapeType.placeholder ? s.placeholderFormat.load('type') : null)));
    await ctx.sync();
    const ranges = shapes.map((c, i) => {
      const t = c.items.find((_, j) => phs[i][j] && /^(title|centerTitle)$/i.test(String(phs[i][j]!.type)));
      return t ? t.textFrame.textRange.load('text') : null;
    });
    await ctx.sync();
    return all.items.map((_, i) => ({ index: i + 1, title: ranges[i]?.text.replace(/\s+/g, ' ').trim() ?? '' }));
  });
}

/** Mention « @diapo5 », « @diapo2,4-6 » (ou « @slide5 », « @d5 ») dans un message : numéros et demande sans la mention. */
export function slideMention(text: string): { index: number; indexes: number[]; request: string } | undefined {
  const m = /@(?:diapo(?:sitive)?|slide|d)\s?(\d{1,3}(?:[,-]\d{1,3})*)\b/i.exec(text);
  if (!m) return undefined;
  const indexes = new Set<number>();
  for (const part of m[1].split(',')) {
    const [a, b = a] = part.split('-').map(Number);
    for (let i = Math.min(a, b); i <= Math.max(a, b); i++) indexes.add(i);
  }
  return { index: [...indexes][0], indexes: [...indexes].sort((a, b) => a - b), request: (text.slice(0, m.index) + text.slice(m.index + m[0].length)).replace(/\s+([,;:.])/g, '$1').replace(/^\s*[:,-]\s*/, '').replace(/\s{2,}/g, ' ').trim() };
}
