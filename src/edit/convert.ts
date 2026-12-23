import { z } from 'zod';
import { LLMClient } from '../llm/client';
import type { LLMSettings } from '../state/settings';
import { newId } from '../state/conversation';
import { availablePatterns, PatternId } from '../planner/catalog';
import { newPalette, PlanDoc, PlanSlide } from '../planner/plan';
import { TemplateProfile } from '../template/profile';
import { writeSlideContent } from '../render/content';
import { buildDeck } from '../render/deck';
import { renderItem, specText } from '../render/build';
import { AnySpec } from '../render/specs';
import { ActionContext, ActionResult, moveInPlace, readSlide, runSlideAction, SelectedSlide, slideMaterial, SlideUndo, slideTexts, snapshot, undoAction } from './slides';
import { DocSlide, SlideTagging } from './structure';
import { checkPresentation, fixFonts } from './check';
import { readExtras, SlideExtras, writeNotes } from './notes';
import { adoptMaster } from '../office/charter';
import { convertible, structuralRole } from './scan';

/**
 * Reprise de diapositives faites hors d'InexIA dans ses modèles : lecture complète de l'original,
 * déroulé proposé par l'IA, réécriture une à une sur place. Règle : rien ne se perd. Ce qu'un modèle
 * ne reprend pas va dans les commentaires ; une diapositive qu'il abîmerait est gardée telle quelle.
 */

export interface Source {
  sel: SelectedSlide;
  texts: string[];
  /** Tableau repris cellule pour cellule */
  long: boolean;
  /** Pas réécrite : la raison, dite à l'utilisateur */
  kept?: string;
  /** Données trop nombreuses pour un modèle : seulement mise à la charte */
  dataOnly: boolean;
  /** Image principale, à garder */
  picture?: string;
  /** Petites images (icônes, logos) qu'un modèle ne reprend pas */
  icons: number;
  /** Autre masque que celui de la charte */
  foreign: boolean;
  extras: SlideExtras;
}

const PICTURE = /^(image|picture|graphic)$/i;
const UNREADABLE = /smartart|media|video|audio|ole|contentapp|webvideo|diagram|unsupported|model3d|ink/i;

export async function readSource(slideId: string, profile: TemplateProfile): Promise<Source | undefined> {
  const sel = await readSlide(slideId);
  if (!sel) return undefined;
  const { shapes, foreign, area } = await PowerPoint.run(async (ctx) => {
    const slide = ctx.presentation.slides.getItem(slideId);
    const list = slide.shapes.load('items/id,items/type,items/width,items/height');
    const master = slide.slideMaster.load('id');
    await ctx.sync();
    const phs = list.items.map((s) => (s.type === PowerPoint.ShapeType.placeholder ? s.placeholderFormat.load('type,containedType') : null));
    const groups = list.items.map((s) => (s.type === PowerPoint.ShapeType.group ? s.group.shapes.load('items/type') : null));
    await ctx.sync();
    return {
      foreign: !!profile.master.id && master.id !== profile.master.id,
      area: profile.slide.width * profile.slide.height * (72 / 2.54) ** 2,
      shapes: list.items.map((s, i) => ({
        id: s.id,
        size: s.width * s.height,
        types: groups[i] ? groups[i]!.items.map((x) => String(x.type)) : [phs[i]?.containedType ? String(phs[i]!.containedType) : String(s.type)],
        group: !!groups[i],
      })),
    };
  });
  const [{ texts, tooBig, long }, extras] = await Promise.all([slideMaterial(slideId), snapshot(slideId).then(readExtras)]);
  const pictures = shapes.filter((s) => s.types.some((t) => PICTURE.test(t)));
  const big = pictures.filter((s) => s.size > area * 0.04);
  const out: Source = { sel, texts, long: !!long, dataOnly: false, icons: pictures.length - big.length, foreign, extras };
  const body = texts.filter((t) => t.trim() !== sel.title.trim());
  if (shapes.some((s) => s.types.some((t) => UNREADABLE.test(t)))) out.kept = 'elle contient un objet (SmartArt, vidéo, objet lié) que je ne sais pas reprendre';
  else if (!body.length) out.kept = big.length ? "elle ne contient qu'une image" : 'elle ne contient pas de texte à mettre en forme';
  else if (big.length > 1) out.kept = 'elle contient plusieurs images';
  else if (big.length && (sel.table || sel.chart)) out.kept = 'elle mêle une image et des données';
  else if (big.length && big[0].group) out.kept = 'elle contient un schéma illustré';
  else if (big.length) {
    if (availablePatterns(profile).some((p) => p.id === 'imageText') && Office.context.requirements.isSetSupported('PowerPointApi', '1.10')) out.picture = big[0].id;
    else out.kept = 'elle contient une image';
  } else if (tooBig) {
    out.dataOnly = true;
    out.kept = `${tooBig.charAt(0).toLowerCase()}${tooBig.slice(1)} : trop de données pour un modèle`;
  }
  return out;
}

export interface Outline {
  role: 'cover' | 'section' | 'closing' | 'content';
  title: string;
  message: string;
  pattern: PatternId;
}

const BATCH = 20;

/** Titre, message et modèle de chaque diapositive à reprendre. */
export async function outlineSources(opts: { settings: LLMSettings; profile: TemplateProfile; sources: Source[]; signal?: AbortSignal }): Promise<{ title: string; subtitle: string; slides: Map<string, Outline> }> {
  const patterns = availablePatterns(opts.profile).filter((p) => !['imageText', 'gallery'].includes(p.id));
  const ids = patterns.map((p) => p.id) as [PatternId, ...PatternId[]];
  const schema = z.object({
    title: z.string(),
    subtitle: z.string(),
    slides: z.array(z.object({ n: z.number(), role: z.enum(['cover', 'section', 'closing', 'content']), title: z.string(), message: z.string(), pattern: z.enum(ids) })),
  });
  const packs: Source[][] = [];
  for (let i = 0; i < opts.sources.length; i += BATCH) packs.push(opts.sources.slice(i, i + BATCH));
  const answers = await Promise.all(
    packs.map((pack) =>
      new LLMClient({ ...opts.settings, webSearch: false }).structured(
        [
          {
            role: 'system',
            content: `Tu reprends une présentation existante pour la mettre à la charte In Extenso, en français. Pour CHAQUE diapositive fournie, dans l'ordre, une entrée avec son numéro n ; n'en oublie aucune, n'en ajoute aucune, n'invente rien.\nrole : « cover » (page de titre), « section » (intercalaire : seulement un titre de partie), « closing » (remerciements, contacts), sinon « content ».\ntitle : le titre écrit sur la diapositive, à l'identique ; s'il n'y en a pas, 2 à 6 mots tirés du contenu.\nmessage : la phrase à retenir, tirée du contenu, 20 mots au plus.\npattern : le modèle qui présente tout le contenu sans rien écarter, parmi :\n${patterns.map((p) => `- ${p.id} : ${p.label} — ${p.when}`).join('\n')}\nUn nombre d'éléments au-delà de ce que le modèle accepte fait perdre du contenu : préfère alors table, rows ou bullets. Varie les modèles d'une diapositive à l'autre quand le contenu s'y prête.\ntitle et subtitle de la présentation : 2 à 8 mots chacun, tirés des diapositives.`,
          },
          { role: 'user', content: pack.map((s) => `Diapositive n=${s.sel.index}${s.sel.table ? ' (tableau)' : ''}${s.sel.chart ? ' (graphique)' : ''}\nTitre : ${s.sel.title || '(aucun)'}\nTextes :\n${s.texts.join('\n').slice(0, 2500)}`).join('\n\n---\n\n') },
        ],
        schema,
        'reprise_presentation',
        { signal: opts.signal }
      )
    )
  );
  const slides = new Map<string, Outline>();
  for (const s of opts.sources) {
    const a = answers.flatMap((x) => x.slides).find((x) => x.n === s.sel.index);
    slides.set(s.sel.id, {
      role: s.foreign ? (a?.role ?? 'content') : 'content',
      title: (s.sel.title || a?.title || s.texts[0]?.split('\n')[0].slice(0, 60) || `Diapositive ${s.sel.index}`).replace(/\s+/g, ' ').replace(/^\d{1,2}\s*[—–-]\s+/, '').trim(),
      message: s.sel.message.trim() || a?.message.trim() || '',
      pattern: s.long ? 'table' : s.picture ? 'imageText' : (a?.pattern ?? 'bullets'),
    });
  }
  return { title: answers[0]?.title ?? '', subtitle: answers[0]?.subtitle ?? '', slides };
}

/** Plan de toute la présentation, dans son ordre ; les diapositives d'InexIA gardent leur description. */
export function planOf(opts: { slides: DocSlide[]; sources: Map<string, Source>; outline: Awaited<ReturnType<typeof outlineSources>>; known: (planSlideId: string) => PlanSlide | undefined; profile: TemplateProfile; name: string; buildId: string; revision: number; model?: string }): { plan: PlanDoc; taggings: SlideTagging[]; planIds: Map<string, string> } {
  const { outline, buildId } = opts;
  const plan: PlanDoc = { title: outline.title || opts.name || 'Présentation', subtitle: outline.subtitle, agenda: false, closing: false, notes: '', model: opts.model, palette: newPalette(), revision: opts.revision, createdAt: new Date().toISOString(), sections: [] };
  const taggings: SlideTagging[] = [];
  const planIds = new Map<string, string>();
  const used = new Set<string>();
  const add = (slide: PlanSlide) => {
    if (!plan.sections.length) plan.sections.push({ id: newId(), title: '', divider: false, slides: [] });
    plan.sections[plan.sections.length - 1].slides.push(slide);
  };
  for (const s of opts.slides) {
    if (s.ignored) continue;
    const o = outline.slides.get(s.id);
    const todo = convertible(s, opts.profile) && !!o;
    const role = todo ? o.role : s.kind === 'content' ? 'content' : (structuralRole(s, opts.profile) ?? (s.kind === 'added' ? undefined : s.kind));
    const base = { INEXIA_BUILD: buildId };
    if (role === 'cover') {
      if (s.title && s.index === 1) plan.title = s.title;
      if (!todo) taggings.push({ slideId: s.id, tags: { ...base, INEXIA_KIND: 'cover' } });
    } else if (role === 'agenda' || role === 'closing') {
      if (role === 'agenda') plan.agenda = true;
      else plan.closing = true;
      if (!todo) taggings.push({ slideId: s.id, tags: { ...base, INEXIA_KIND: role } });
    } else if (role === 'section') {
      const section = { id: newId(), title: (o?.title ?? s.title) || 'Partie', divider: true, slides: [] };
      plan.sections.push(section);
      planIds.set(s.id, section.id);
      if (!todo) taggings.push({ slideId: s.id, tags: { ...base, INEXIA_KIND: 'section', INEXIA_SECTION: section.id } });
    } else if (todo) {
      const known = s.planSlideId && !used.has(s.planSlideId) ? opts.known(s.planSlideId) : undefined;
      const slide: PlanSlide = { id: known?.id ?? newId(), title: o.title, message: o.message, pattern: o.pattern, content: (opts.sources.get(s.id)?.texts ?? []).join(' ; ').slice(0, 3000), ...(known?.locked ? { locked: true } : {}) };
      used.add(slide.id);
      add(slide);
      planIds.set(s.id, slide.id);
      const meta = { title: slide.title, message: slide.message, content: slide.content, heading: slide.title, accent: '' };
      taggings.push({ slideId: s.id, tags: { ...base, INEXIA_KIND: 'added', INEXIA_PLAN_SLIDE: slide.id, INEXIA_SLIDE: JSON.stringify(meta).slice(0, 8000) } });
    } else if (s.kind === 'content') {
      const known = s.planSlideId ? opts.known(s.planSlideId) : undefined;
      const id = s.planSlideId && !used.has(s.planSlideId) ? s.planSlideId : newId();
      used.add(id);
      add(known ? { ...known, id } : { id, title: s.meta?.title ?? s.title, message: s.meta?.message ?? '', pattern: s.pattern ?? 'bullets', content: s.meta?.content ?? '' });
      taggings.push({ slideId: s.id, tags: { ...base, INEXIA_PLAN_SLIDE: id } });
    }
  }
  return { plan, taggings, planIds };
}

const words = (s: string) =>
  s
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    // Espaces des milliers : « 25 000 » et « 25000 » sont le même nombre
    .replace(/(\d)[\s\u202f\u00a0](?=\d{3}\b)/g, '$1')
    .match(/\d+(?:[.,]\d+)?|[a-z]{4,}/g) ?? [];

/** Lignes écrites sur la diapositive (sans les repères ajoutés à la lecture d'un tableau). */
const linesOf = (texts: string[]) =>
  texts
    .flatMap((t) => t.split(/[\r\n\v]+/))
    .map((l) => l.trim())
    .filter((l) => l && !/^Tableau \(première ligne/.test(l));

/** Lignes d'origine dont un chiffre, ou plus de la moitié des mots, ne se retrouve pas dans le résultat. */
export function missingLines(source: string[], result: string): string[] {
  const found = new Set(words(result).map((w) => w.slice(0, 5)));
  const numbers = new Set(words(result).filter((w) => /^\d/.test(w)).map((w) => w.replace(',', '.')));
  return linesOf(source).filter((l) => {
    const all = words(l);
    const letters = all.filter((w) => !/^\d/.test(w));
    return all.some((w) => /^\d/.test(w) && !numbers.has(w.replace(',', '.'))) || (letters.length > 0 && letters.filter((w) => found.has(w.slice(0, 5))).length < letters.length / 2);
  });
}

/** Rédige le contenu dans le modèle retenu ; une seconde fois si des informations manquent. */
export async function draftSource(s: Source, o: Outline, ctx: ActionContext): Promise<AnySpec | undefined> {
  if (s.kept || s.long || o.role !== 'content') return undefined;
  const slide: PlanSlide = { id: 'reprise', title: o.title, message: o.message, pattern: o.pattern, content: '' };
  const plan: PlanDoc = { title: ctx.plan?.title ?? o.title, subtitle: '', agenda: false, closing: false, notes: '', revision: 1, createdAt: '', sections: [{ id: 's', title: '', divider: false, slides: [slide] }] };
  const body = s.texts.filter((t) => t.trim() !== s.sel.title.trim());
  const write = async (extra: string) => {
    const spec = await ask(extra);
    // Encadré « à retenir » réduit à un signe : retiré
    const box = spec.spec as { takeaway?: string };
    if (box.takeaway && !/[a-zà-ÿ]{3}/i.test(box.takeaway)) box.takeaway = '';
    if (!/\[à compléter/i.test(specText(spec)) || /\[à compléter/i.test(body.join())) return spec;
    // Trop peu de matière pour ce modèle : liste simple, sans case à compléter
    o.pattern = slide.pattern = 'bullets';
    return ask(extra);
  };
  const ask = (extra: string) =>
    writeSlideContent({
      settings: { ...ctx.settings, webSearch: false },
      plan,
      slide: { ...slide, content: `Contenu de la diapositive d'origine, à reprendre en entier : chaque information, chaque chiffre, chaque nom. Reprends seulement ce qui est écrit : ni élément ajouté, ni mention « à compléter » ; un champ sans matière reste vide. Les valeurs sont recopiées exactement.\n${body.join('\n').slice(0, 8000)}${extra}` },
      brief: '',
      signal: ctx.signal,
      area: ctx.profile.contentArea,
      whole: true,
    });
  const first = await write('');
  const lost = missingLines(body, `${o.title} ${o.message} ${specText(first)}`);
  if (!lost.length) return first;
  const second = await write(`\n\nUn premier essai avait oublié ceci, à faire figurer :\n${lost.join('\n').slice(0, 3000)}`).catch((e) => {
    if (ctx.signal?.aborted) throw e;
    return first;
  });
  return missingLines(body, `${o.title} ${o.message} ${specText(second)}`).length <= lost.length ? second : first;
}

export interface Rewritten {
  /** Diapositive changée (annulable) ; absent : laissée telle quelle */
  result?: ActionResult;
  /** Gardée dans sa forme d'origine : raison */
  kept?: string;
  /** Texte d'origine placé dans les commentaires */
  inNotes?: boolean;
  /** Ce qui n'est pas repris (animations, icônes, bulles de relecture) */
  dropped: string[];
}

/** Reprend une diapositive à sa place. */
export async function rewriteSource(s: Source, o: Outline, spec: AnySpec | undefined, link: { planId?: string; buildId?: string }, ctx: ActionContext): Promise<Rewritten> {
  const { profile } = ctx;
  const accent = profile.palette.accents[0]?.hex ?? '#C00000';
  const undo = async (): Promise<SlideUndo> => ({ base64: await snapshot(s.sel.id), index: s.sel.index, source: s.foreign || undefined });
  if (s.kept) {
    // Forme d'origine conservée : tableau ou graphique trop gros mis à la charte, sinon les polices
    if (s.dataOnly) {
      const sel: SelectedSlide = { ...s.sel, planSlideId: link.planId ?? s.sel.planSlideId };
      const r = await runSlideAction(sel, { type: 'charter' }, ctx).catch(() => undefined);
      if (r) return { result: { ...r, undo: r.undo && { ...r.undo, source: s.foreign || undefined } }, kept: `${s.kept}, seulement mise à la charte`, dropped: [] };
    }
    const before = await undo();
    let slideId = s.sel.id;
    // Autre masque : objets gardés, sur le masque et avec les couleurs de la charte
    if (s.foreign && profile.master.id) {
      slideId = await adoptMaster(s.sel.id, profile.master.id);
      await moveInPlace(slideId, s.sel.id);
    }
    const report = await checkPresentation(profile, { layout: false });
    const fonts = report.issues.filter((i) => i.slideId === slideId && i.kind === 'font');
    if (fonts.length) await fixFonts({ ...report, issues: fonts });
    if (!fonts.length && slideId === s.sel.id) return { kept: s.kept, dropped: [] };
    return { result: { slideId, undo: before }, kept: `${s.kept} (${slideId === s.sel.id ? 'polices de la charte appliquées' : 'masque et couleurs de la charte appliqués'})`, dropped: [] };
  }

  let result: ActionResult;
  if (o.role !== 'content' && ctx.plan) {
    const deck = buildDeck(ctx.plan, profile);
    const planned = deck.items.find((i) => i.kind === o.role && (i.kind !== 'section' || i.title === o.title));
    if (!planned) throw new Error('disposition introuvable dans le masque');
    const rest = s.texts.filter((t) => t.trim() !== s.sel.title.trim()).map((t) => t.replace(/\s+/g, ' ').trim());
    const item = planned.kind === 'cover' ? { ...planned, title: o.title, subtitle: rest.join(' — ') } : planned;
    // Rétablie, elle garde sa forme : ni le plan ni le mode Auto ne la reprennent d'eux-mêmes
    await PowerPoint.run(async (c) => {
      c.presentation.slides.getItem(s.sel.id).tags.add('INEXIA_IGNORED', '1');
      await c.sync();
    });
    const before = await undo();
    const r = await renderItem(item, deck, profile, undefined, undefined, link.buildId);
    await moveInPlace(r.slideId, s.sel.id);
    if (link.planId)
      await PowerPoint.run(async (c) => {
        c.presentation.slides.getItem(r.slideId).tags.add('INEXIA_SECTION', link.planId!);
        await c.sync();
      });
    result = { slideId: r.slideId, undo: before };
  } else {
    const picture = s.picture ? await imageOf(s.sel.id, s.picture) : undefined;
    const sel: SelectedSlide = {
      ...s.sel,
      inexia: false,
      added: true,
      planSlideId: link.planId ?? s.sel.planSlideId,
      buildId: link.buildId ?? s.sel.buildId,
      meta: { title: o.title, message: o.message, content: '', heading: o.title, accent },
    };
    result = await runSlideAction(sel, { type: 'pattern', pattern: o.pattern, title: o.title }, { ...ctx, written: spec, picture });
    if (result.undo && s.foreign) result.undo.source = true;
  }

  // Ce qui manque encore est gardé dans les commentaires, avec ceux d'origine et les liens
  // Les valeurs d'un graphique ne se lisent pas dans les textes : le contenu rédigé compte aussi
  const shown = `${(await slideTexts(result.slideId)).join('\n')}\n${spec ? specText(spec) : ''}`;
  const lost = missingLines(s.texts, shown);
  const lines = [...s.extras.notes];
  const section = (title: string, more: string[]) => more.length && lines.push(...(lines.length ? [''] : []), title, ...more);
  section("Texte d'origine de la diapositive :", lost.length ? linesOf(s.texts) : []);
  section('Liens :', s.extras.links);
  if (lines.length) {
    try {
      result.slideId = await writeNotes(result.slideId, lines);
    } catch (e) {
      // Sans ses commentaires, la diapositive perdrait quelque chose : l'original revient
      console.warn('Commentaires non repris', e);
      if (result.undo) await undoAction(result.slideId, result.undo);
      return { kept: "ses commentaires n'ont pas pu être repris", dropped: [] };
    }
  }
  const dropped = [s.extras.animated && 'animations', s.extras.comments && 'bulles de commentaire', s.icons && `${s.icons} petite${s.icons > 1 ? 's' : ''} image${s.icons > 1 ? 's' : ''}`].filter((x): x is string => !!x);
  return { result, inNotes: lost.length > 0, dropped };
}

/** Image d'une forme, telle qu'affichée (recadrage compris). */
async function imageOf(slideId: string, shapeId: string): Promise<{ base64: string; ratio: number }> {
  return PowerPoint.run(async (ctx) => {
    const shape = ctx.presentation.slides.getItem(slideId).shapes.getItem(shapeId).load('width,height');
    const img = shape.getImageAsBase64({ width: 1600 });
    await ctx.sync();
    return { base64: img.value, ratio: shape.width / shape.height };
  });
}
