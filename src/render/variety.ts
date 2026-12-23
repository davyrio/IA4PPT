import type { PatternId } from '../planner/catalog';
import { TemplateProfile } from '../template/profile';
import { partAccents } from './deck';
import { Visual } from './visuals';

/**
 * Variété hors plan : une diapositive mise en forme seule prend la couleur, le visuel et le dessin
 * les moins employés dans la présentation, au lieu de toujours recevoir les premiers.
 */

export interface SlideUse {
  id: string;
  kind?: string;
  accent?: string;
  pattern?: PatternId;
  visual?: string;
  /** Dessin composé retenu (voir CARD_LOOKS) */
  look?: number;
}

/** Ce que portent déjà les diapositives, dans l'ordre du document. */
export async function readUses(): Promise<SlideUse[]> {
  return PowerPoint.run(async (ctx) => {
    const slides = ctx.presentation.slides.load('items/id');
    await ctx.sync();
    const tags = slides.items.map((s) => s.tags.load('items/key,items/value'));
    await ctx.sync();
    return slides.items.map((s, i) => {
      const t = (k: string) => tags[i].items.find((x) => x.key === k)?.value;
      let accent: string | undefined;
      try {
        accent = JSON.parse(t('INEXIA_SLIDE') ?? '{}').accent;
      } catch {
        // description tronquée : couleur inconnue
      }
      const look = t('INEXIA_LOOK');
      return { id: s.id, kind: t('INEXIA_KIND'), accent, pattern: t('INEXIA_PATTERN') as PatternId | undefined, visual: t('INEXIA_VISUAL'), look: look === undefined ? undefined : Number(look) };
    });
  });
}

/** Au hasard parmi les moins employés, en évitant `avoid` quand il reste un autre choix. */
export function leastUsed<T>(options: T[], used: (T | undefined)[], avoid: (T | undefined)[] = []): T | undefined {
  if (!options.length) return undefined;
  const count = (o: T) => used.filter((u) => u === o).length;
  const min = Math.min(...options.map(count));
  const least = options.filter((o) => count(o) === min);
  const free = least.filter((o) => !avoid.includes(o));
  const pool = free.length ? free : least;
  return pool[Math.floor(Math.random() * pool.length)];
}

/**
 * Couleur d'une diapositive hors plan, posée à la position `at` (0 = première).
 * Dans une partie ouverte par un intercalaire, celle de la partie ; sinon la moins employée,
 * différente des voisines. `current` est gardée si aucune autre diapositive ne la porte.
 */
export function freshAccent(profile: TemplateProfile, uses: SlideUse[], at: number, self?: string, current?: string): string {
  const others = uses.map((u) => (u.id === self ? { ...u, accent: undefined } : u));
  let from = -1;
  for (let i = Math.min(at, others.length) - 1; i >= 0 && from < 0; i--) if (others[i].kind === 'section') from = i;
  if (from >= 0) {
    const next = others.findIndex((u, i) => i > from && u.kind === 'section');
    const part = others.slice(from + 1, next < 0 ? undefined : next).find((u) => u.accent)?.accent;
    if (part) return part;
  }
  const used = others.map((u) => u.accent);
  if (current && !used.includes(current)) return current;
  const before = used.slice(0, at).reverse().find(Boolean);
  const after = used.slice(at).find(Boolean);
  return leastUsed(partAccents(profile), used, [before, after]) ?? '#C00000';
}

/** Visuel le moins employé ; pour des cartes, jamais celui d'une voisine (un dessin composé le remplace). */
export function freshVisual(options: Visual[], uses: SlideUse[], pattern: PatternId, at: number, self?: string): Visual | undefined {
  const others = uses.filter((u) => u.id !== self);
  const near = pattern === 'cards' ? [others[at - 1]?.visual, others[at]?.visual] : [];
  const ids = options.map((v) => v.id).filter((id) => !near.includes(id));
  const id = leastUsed(ids, others.map((u) => u.visual));
  return options.find((v) => v.id === id);
}

/** Dessins possibles des cartes quand aucun visuel de la trame ne convient. */
export const CARD_LOOKS = 4;

export const freshLook = (uses: SlideUse[], self?: string): number =>
  leastUsed(
    Array.from({ length: CARD_LOOKS }, (_, i) => i),
    uses.filter((u) => u.id !== self && u.pattern === 'cards' && !u.visual).map((u) => u.look ?? 0)
  ) ?? 0;

/** Modèle le moins employé parmi ceux qui conviennent (le premier est le préféré), en évitant les voisins. */
export async function freshPattern(fits: PatternId[], slideId?: string): Promise<PatternId> {
  const uses = slideId ? await readUses().catch(() => [] as SlideUse[]) : [];
  const at = uses.findIndex((u) => u.id === slideId);
  if (at < 0) return fits[0];
  const used = uses.map((u, i) => (i === at ? undefined : u.pattern));
  const count = (p: PatternId) => used.filter((u) => u === p).length + (used[at - 1] === p || used[at + 1] === p ? 1 : 0);
  return [...fits].sort((a, b) => count(a) - count(b))[0];
}
