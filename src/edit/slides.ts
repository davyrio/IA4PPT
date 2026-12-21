import { z } from 'zod';
import { LLMClient } from '../llm/client';
import type { Attachment } from '../llm/attachments';
import { LLMSettings, hasImageKeys } from '../state/settings';
import { TemplateProfile } from '../template/profile';
import { PatternId, patternLabel } from '../planner/catalog';
import { PlanDoc, PlanSlide } from '../planner/plan';
import { contentItem } from '../render/deck';
import { writeSlideContent } from '../render/content';
import { AnySpec, normalise, SPEC_GUIDES, SPEC_SCHEMAS } from '../render/specs';
import { renderItem, SlideMeta, specText } from '../render/build';
import { reserve } from '../render/compose';
import { loadVisuals, pickVisual, takeawayOf, Visual, visualsFor } from '../render/visuals';
import { croppedBase64, orientationOf, searchPhotos, trackUse } from '../images/search';
import { placePhoto } from '../images/insert';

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
  return PowerPoint.run(async (ctx) => {
    const sel = ctx.presentation.getSelectedSlides().load('items/id');
    const all = ctx.presentation.slides.load('items/id');
    await ctx.sync();
    const slide = sel.items[0];
    if (!slide) return undefined;
    const tags = slide.tags.load('items/key,items/value');
    const shapes = slide.shapes.load('items/id,items/type,items/name');
    await ctx.sync();
    const phs = shapes.items.map((s) => (s.type === PowerPoint.ShapeType.placeholder ? s.placeholderFormat.load('type') : null));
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
      pattern,
      spec: pattern && specRaw ? ({ pattern, spec: specRaw } as AnySpec) : undefined,
      visual: tag(tags.items, 'INEXIA_VISUAL'),
      meta: parse<SlideMeta>(tag(tags.items, 'INEXIA_SLIDE')),
      planSlideId: tag(tags.items, 'INEXIA_PLAN_SLIDE'),
      buildId: tag(tags.items, 'INEXIA_BUILD'),
    };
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

export type SlideAction = { type: 'regenerate' } | { type: 'pattern'; pattern: PatternId } | { type: 'visual' } | { type: 'shorten' } | { type: 'reword' };

export const actionLabel = (a: SlideAction) =>
  a.type === 'regenerate' ? 'Diapositive refaite' : a.type === 'pattern' ? `Modèle « ${patternLabel(a.pattern)} » appliqué` : a.type === 'visual' ? 'Autre visuel appliqué' : a.type === 'shorten' ? 'Textes raccourcis' : 'Textes reformulés';

export interface ActionContext {
  settings: LLMSettings;
  profile: TemplateProfile;
  /** Plan de la conversation qui contient cette diapositive (contexte de rédaction), s'il existe */
  plan?: PlanDoc;
  brief: string;
  attachments?: Attachment[];
  signal?: AbortSignal;
}

export interface ActionResult {
  slideId: string;
  /** Diapositive d'origine, pour annuler */
  undo?: { base64: string; index: number };
  note?: string;
}

/** Copie d'une diapositive (pour annuler une action). */
async function snapshot(slideId: string): Promise<string> {
  return PowerPoint.run(async (ctx) => {
    const r = ctx.presentation.slides.getItem(slideId).exportAsBase64();
    await ctx.sync();
    return r.value;
  });
}

/** Annule une action : remet la diapositive d'origine à sa place et supprime la nouvelle. */
export async function undoAction(currentId: string, undo: { base64: string; index: number }): Promise<string> {
  return PowerPoint.run(async (ctx) => {
    const slides = ctx.presentation.slides.load('items/id');
    await ctx.sync();
    const known = new Set(slides.items.map((s) => s.id));
    const at = slides.items.findIndex((s) => s.id === currentId);
    const pos = at >= 0 ? at : Math.min(undo.index - 1, slides.items.length);
    ctx.presentation.insertSlidesFromBase64(undo.base64, { formatting: PowerPoint.InsertSlideFormatting.useDestinationTheme, targetSlideId: currentId });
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
async function footerOf(slideId: string): Promise<string> {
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
    { signal: ctx.signal }
  );
  return normalise({ pattern: spec.pattern, spec: out } as AnySpec);
}

/** Refait une diapositive InexIA (même place, mêmes étiquettes de série). */
async function remake(sel: SelectedSlide, action: SlideAction, ctx: ActionContext): Promise<ActionResult> {
  const meta = sel.meta ?? { title: sel.title.replace(/^\d{1,2}\s*[—–-]\s*/, ''), message: sel.message, content: '', heading: sel.title, accent: ctx.profile.palette.accents[0]?.hex ?? '#C00000' };
  const pattern = action.type === 'pattern' ? action.pattern : sel.pattern!;
  // Le contenu actuel sert de matière : un changement de modèle ou une nouvelle rédaction garde le sujet
  const current = sel.spec ? specText(sel.spec).replace(/\n/g, ' ; ') : '';
  const content = [meta.content, current && `Contenu actuel de la diapositive, à reprendre (faits, chiffres, mentions « à compléter ») : ${current}`].filter(Boolean).join('\n');
  const planSlide: PlanSlide = { id: sel.planSlideId ?? `edit-${sel.id}`, title: meta.title, message: meta.message, pattern, content };
  const plan = ctx.plan && ctx.plan.sections.some((s) => s.slides.some((x) => x.id === planSlide.id)) ? ctx.plan : soloPlan(planSlide);
  const planWithSlide: PlanDoc = { ...plan, sections: plan.sections.map((s) => ({ ...s, slides: s.slides.map((x) => (x.id === planSlide.id ? planSlide : x)) })) };

  // Contenu : réécrit, retouché ou repris tel quel
  let spec: AnySpec;
  if (action.type === 'shorten' || action.type === 'reword') {
    if (!sel.spec) throw new Error('contenu d\'origine introuvable sur la diapositive');
    spec = await rewriteSpec(sel.spec, action.type, ctx);
  } else if (action.type === 'visual') {
    if (!sel.spec) throw new Error('contenu d\'origine introuvable sur la diapositive');
    spec = sel.spec;
  } else {
    spec = await writeSlideContent({ settings: ctx.settings, plan: planWithSlide, slide: planSlide, brief: ctx.brief, attachments: ctx.attachments, signal: ctx.signal });
  }

  // Visuel de la trame : le suivant pour « autre visuel », sinon le même s'il convient encore
  let visual: Visual | undefined;
  let note: string | undefined;
  if (ctx.settings.visuals !== false) {
    const lib = await loadVisuals().catch(() => undefined);
    if (lib) {
      const area = reserve(ctx.profile.contentArea, takeawayOf(spec));
      const options = visualsFor(lib, spec, area);
      if (action.type === 'visual') {
        if (!options.length) throw new Error('aucun visuel de la trame ne convient à ce contenu (nombre d\'éléments ou textes trop longs)');
        const at = options.findIndex((v) => v.id === sel.visual);
        visual = at < 0 ? options[0] : options[(at + 1) % options.length];
        if (options.length === 1 && at === 0) note = 'Un seul visuel convient à ce contenu.';
      } else visual = options.find((v) => v.id === sel.visual) ?? pickVisual(lib, spec, area);
    }
  }
  if (action.type === 'visual' && !visual) throw new Error('visuels de la trame désactivés dans les Réglages');

  if (ctx.signal?.aborted) throw new DOMException('Arrêté', 'AbortError');
  const undo = { base64: await snapshot(sel.id), index: sel.index };
  // Étiquettes de la nouvelle diapositive : le contenu prévu d'origine, sans le texte repris
  const { item, deck } = contentItem(ctx.profile, { ...planSlide, content: meta.content }, meta.heading, meta.accent, await footerOf(sel.id));
  const r = await renderItem(item, deck, ctx.profile, spec, undefined, sel.buildId, visual);
  await moveInPlace(r.slideId, sel.id);

  // Images (modèles à photo) : nouvelle recherche
  if (r.images.length && hasImageKeys(ctx.settings)) {
    const queries = spec.pattern === 'gallery' ? spec.spec.items.map((x) => x.imageQuery) : spec.pattern === 'imageText' ? [spec.spec.imageQuery] : [];
    for (const [i, z] of r.images.entries()) {
      const query = (queries[i] ?? queries[0] ?? meta.title).trim();
      try {
        const found = await searchPhotos(query, ctx.settings, { perPage: 4, orientation: orientationOf(z.ratio, 1) });
        if (found[0]) {
          await placePhoto({ ...z, slideId: r.slideId, query }, await croppedBase64(found[0], z.ratio), found[0]);
          trackUse(found[0], ctx.settings);
        }
      } catch {
        // zone laissée vide : l'utilisateur peut y mettre une image
      }
    }
  }
  return { slideId: r.slideId, undo, note };
}

/** La nouvelle diapositive (créée à la fin) prend la place de l'ancienne, qui est supprimée. */
async function moveInPlace(newId: string, oldId: string) {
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

/** Raccourcit ou reformule les textes d'une diapositive qui n'a pas été créée par InexIA. */
async function retouchTexts(sel: SelectedSlide, how: 'shorten' | 'reword', ctx: ActionContext): Promise<ActionResult> {
  const items = await editableTexts(sel.id);
  if (!items.length) throw new Error('aucun texte à retoucher sur cette diapositive');
  const schema = z.object({ texts: z.array(z.object({ id: z.string(), text: z.string() })) });
  const out = await new LLMClient(ctx.settings).structured(
    [
      {
        role: 'system',
        content: `Tu retouches les textes d'une diapositive In Extenso, en français. ${REWRITE[how]} Garde les retours à la ligne (un paragraphe par ligne) et le même nombre de lignes quand c'est une liste. Le titre reste court. Renvoie chaque texte avec son identifiant.`,
      },
      { role: 'user', content: `Textes de la diapositive :\n${JSON.stringify(items)}` },
    ],
    schema,
    'retouche_textes',
    { signal: ctx.signal }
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

/** Applique une action à la diapositive sélectionnée. */
export async function runSlideAction(sel: SelectedSlide, action: SlideAction, ctx: ActionContext): Promise<ActionResult> {
  if (sel.inexia) return remake(sel, action, ctx);
  if (action.type === 'shorten' || action.type === 'reword') return retouchTexts(sel, action.type, ctx);
  throw new Error('cette diapositive n\'a pas été créée par InexIA : seules les retouches de texte sont possibles');
}
