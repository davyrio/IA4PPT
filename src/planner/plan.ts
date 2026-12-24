import { z } from 'zod';
import { newId } from '../state/conversation';
import { Pattern, PatternId, patternLabel } from './catalog';

export interface PlanSlide {
  id: string;
  /** Titre court, sans numéro : « 01 — » est ajouté au rendu */
  title: string;
  /** Phrase à retenir, affichée sous le titre */
  message: string;
  pattern: PatternId;
  /** Visuel de la trame choisi par l'utilisateur ; « none » : sans visuel ; absent : automatique */
  visual?: string;
  /** Ce que la diapositive contiendra (points, chiffres, étapes) */
  content: string;
  /** Protégée : ni un nouveau plan ni « Recréer » ne l'écrasent (retouche à la main qui change le sens, ou choix de l'utilisateur) */
  locked?: boolean;
  /** Diapositive de la trame du Skill qu'elle remplit */
  trame?: string;
}

export interface PlanSection {
  id: string;
  title: string;
  /** Intercalaire avant la partie ; une synthèse d'ouverture n'en a pas */
  divider: boolean;
  slides: PlanSlide[];
}

export interface PlanDoc {
  title: string;
  subtitle: string;
  agenda: boolean;
  closing: boolean;
  sections: PlanSection[];
  /** Hypothèses de l'IA, informations à fournir */
  notes: string;
  model?: string;
  createdAt: string;
  /** Tirage de l'ordre des couleurs des parties ; absent : ordre du masque (anciens plans) */
  palette?: number;
  /** Restitution imposée par un Skill : ses diapositives gardent leur forme */
  imposed?: boolean;
  /** 1 pour le premier plan, puis +1 à chaque nouvelle proposition */
  revision: number;
}

export const newPalette = () => 1 + Math.floor(Math.random() * 1e6);

/** Schéma demandé au modèle (sans identifiants), avec les seuls modèles disponibles. */
export function planSchema(patterns: Pattern[], trame = false) {
  const ids = patterns.map((p) => p.id) as [PatternId, ...PatternId[]];
  return z.object({
    title: z.string(),
    subtitle: z.string(),
    agenda: z.boolean(),
    closing: z.boolean(),
    sections: z.array(
      z.object({
        title: z.string(),
        divider: z.boolean(),
        slides: z.array(
          z.object({
            id: z.string(),
            title: z.string(),
            message: z.string(),
            pattern: z.enum(ids),
            content: z.string(),
            ...(trame ? { trame: z.string() } : {}),
          })
        ),
      })
    ),
    notes: z.string(),
  });
}

type Drafted = z.infer<ReturnType<typeof planSchema>>;
export type PlanDraft = Omit<Drafted, 'sections'> & { sections: (Omit<Drafted['sections'][number], 'slides'> & { slides: (Omit<Drafted['sections'][number]['slides'][number], 'trame'> & { trame?: string })[] })[] };

/** Diapositive d'un plan par son identifiant. */
export const planSlideOf = (p: PlanDoc | undefined, id: string | undefined): PlanSlide | undefined => p?.sections.flatMap((s) => s.slides).find((x) => x.id === id);

export const lockedSlides = (p: PlanDoc | undefined): PlanSlide[] => p?.sections.flatMap((s) => s.slides).filter((x) => x.locked) ?? [];

export function setLocked(p: PlanDoc, id: string, locked: boolean): PlanDoc {
  return { ...p, sections: p.sections.map((s) => ({ ...s, slides: s.slides.map((x) => (x.id === id ? { ...x, locked: locked || undefined } : x)) })) };
}

/**
 * Plan proposé par le modèle. Les diapositives reprises de `previous` (même identifiant) le gardent,
 * ainsi que leur visuel ; les diapositives protégées restent telles quelles, remises en place si
 * le modèle les a écartées.
 */
export function fromDraft(d: PlanDraft, revision: number, model?: string, previous?: PlanDoc): PlanDoc {
  const used = new Set<string>();
  const slide = (x: PlanDraft['sections'][number]['slides'][number]): PlanSlide => {
    const old = used.has(x.id) ? undefined : planSlideOf(previous, x.id);
    const id = old?.id ?? newId();
    used.add(id);
    if (old?.locked) return old;
    const visual = old?.visual && old.pattern === x.pattern ? { visual: old.visual } : {};
    const trame = x.trame?.trim() || old?.trame;
    return { id, title: cleanTitle(x.title), message: x.message.trim(), pattern: x.pattern, content: x.content.trim(), ...visual, ...(trame ? { trame } : {}) };
  };
  return keepLocked(previous, {
    title: d.title.trim(),
    subtitle: d.subtitle.trim(),
    agenda: d.agenda,
    closing: d.closing,
    notes: d.notes.trim(),
    model,
    palette: previous?.palette ?? (previous && lockedSlides(previous).length ? undefined : newPalette()),
    revision,
    createdAt: new Date().toISOString(),
    sections: d.sections
      .filter((s) => s.slides.length)
      .map((s) => ({
        id: newId(),
        title: s.title.trim(),
        divider: s.divider,
        slides: s.slides.map(slide),
      })),
  });
}

/** Diapositives protégées absentes du nouveau plan : remises dans leur partie, sinon après leur voisine. */
function keepLocked(previous: PlanDoc | undefined, next: PlanDoc): PlanDoc {
  if (!previous) return next;
  const order = previous.sections.flatMap((s) => s.slides.map((x) => x.id));
  for (const from of previous.sections) {
    for (const [k, x] of from.slides.entries()) {
      if (!x.locked || planSlideOf(next, x.id)) continue;
      const sameTitle = next.sections.find((s) => s.title === from.title);
      if (sameTitle) {
        sameTitle.slides.splice(Math.min(k, sameTitle.slides.length), 0, x);
        continue;
      }
      const before = order.slice(0, order.indexOf(x.id)).reverse().find((id) => planSlideOf(next, id));
      const host = next.sections.find((s) => s.slides.some((y) => y.id === before));
      if (host) host.slides.splice(host.slides.findIndex((y) => y.id === before) + 1, 0, x);
      else next.sections.push({ id: newId(), title: from.title, divider: from.divider, slides: [x] });
    }
  }
  return next;
}

/** Le modèle ajoute parfois lui-même la numérotation : on la retire, le rendu s'en charge. */
const cleanTitle = (t: string) => t.trim().replace(/^\d{1,2}\s*[—–-]\s*/, '').replace(/\.$/, '');

export function toDraft(p: PlanDoc): PlanDraft {
  return {
    title: p.title,
    subtitle: p.subtitle,
    agenda: p.agenda,
    closing: p.closing,
    notes: p.notes,
    sections: p.sections.map((s) => ({ title: s.title, divider: s.divider, slides: s.slides.map(({ visual: _visual, locked: _locked, ...x }) => x) })),
  };
}

/** Numéro de partie (« 01 ») des parties avec intercalaire, dans l'ordre. */
export function sectionNumbers(p: PlanDoc): Map<string, string> {
  const out = new Map<string, string>();
  let n = 0;
  for (const s of p.sections) if (s.divider) out.set(s.id, String(++n).padStart(2, '0'));
  return out;
}

/** Nombre total de diapositives, structure comprise (couverture, sommaire, intercalaires, fin). */
export function countSlides(p: PlanDoc): { total: number; content: number } {
  const content = p.sections.reduce((n, s) => n + s.slides.length, 0);
  const dividers = p.sections.filter((s) => s.divider).length;
  return { content, total: 1 + (p.agenda ? 1 : 0) + dividers + content + (p.closing ? 1 : 0) };
}

/** Version texte du plan (copie, et contexte donné au modèle de conversation). */
export function planToText(p: PlanDoc): string {
  const nums = sectionNumbers(p);
  const lines: string[] = [`# ${p.title}`, p.subtitle ? `_${p.subtitle}_` : '', ''];
  lines.push('- Couverture');
  if (p.agenda) lines.push('- Sommaire');
  for (const s of p.sections) {
    const num = nums.get(s.id);
    lines.push('', `## ${num ? `${num} — ` : ''}${s.title}${s.divider ? ' (intercalaire)' : ''}`);
    for (const x of s.slides) lines.push(`- **${num ? `${num} — ` : ''}${x.title}** [${patternLabel(x.pattern)}] : ${x.message}${x.locked ? ' (protégée)' : ''}`);
  }
  if (p.closing) lines.push('', '- Diapositive de fin');
  if (p.notes) lines.push('', `> ${p.notes}`);
  return lines.join('\n').replace(/\n{3,}/g, '\n\n');
}

export const emptySlide = (pattern: PatternId = 'cards'): PlanSlide => ({ id: newId(), title: 'Nouvelle diapositive', message: '', pattern, content: '' });
export const emptySection = (): PlanSection => ({ id: newId(), title: 'Nouvelle partie', divider: true, slides: [emptySlide()] });

/**
 * Parties et diapositives déjà écrites dans un plan en cours de génération (JSON incomplet), pour
 * montrer l'avancement. Repose sur l'ordre des champs du schéma (titre puis divider ou message).
 */
export function partialOutline(json: string): { title?: string; items: { kind: 'section' | 'slide'; title: string }[]; slides: number } {
  const unescape = (s: string) => {
    try {
      return JSON.parse(`"${s}"`) as string;
    } catch {
      return s;
    }
  };
  const title = json.match(/^\s*\{\s*"title"\s*:\s*"((?:[^"\\]|\\.)*)"/)?.[1];
  const items: { kind: 'section' | 'slide'; title: string }[] = [];
  for (const m of json.matchAll(/"title"\s*:\s*"((?:[^"\\]|\\.)*)"\s*,\s*"(divider|message)"/g)) items.push({ kind: m[2] === 'divider' ? 'section' : 'slide', title: unescape(m[1]) });
  return { title: title === undefined ? undefined : unescape(title), items, slides: items.filter((i) => i.kind === 'slide').length };
}
