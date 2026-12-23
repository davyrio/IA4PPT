import { z } from 'zod';
import { LLMClient } from '../llm/client';
import type { LLMSettings } from '../state/settings';
import { patternLabel } from '../planner/catalog';
import { PlanDoc, sectionNumbers } from '../planner/plan';
import type { PlanSlideUpdate } from './slides';

/**
 * Cohérence du plan après la modification d'une diapositive : le plan reprend son nouvel état, puis
 * l'IA cherche les autres diapositives que la modification rend fausses ou incomplètes (chiffre
 * repris ailleurs, synthèse, conclusion, recommandations qui en découlent).
 */

/** Plan avec la diapositive modifiée à jour (titre, message, modèle, contenu). */
export function applySlideUpdate(plan: PlanDoc, u: PlanSlideUpdate): PlanDoc {
  return {
    ...plan,
    sections: plan.sections.map((s) => ({
      ...s,
      slides: s.slides.map((x) => (x.id === u.planSlideId ? { ...x, title: u.title, message: u.message, pattern: u.pattern, content: u.content } : x)),
    })),
  };
}

export const planHasSlide = (plan: PlanDoc, id: string) => plan.sections.some((s) => s.slides.some((x) => x.id === id));

export interface SlideImpact {
  /** Identifiant de la diapositive du plan à mettre à jour */
  planSlideId: string;
  title: string;
  /** Pourquoi elle est touchée (affiché à l'utilisateur) */
  reason: string;
  /** Modification à lui appliquer, formulée comme une demande d'utilisateur */
  instruction: string;
}

const MAX_IMPACTS = 5;

function planListing(plan: PlanDoc): string {
  const nums = sectionNumbers(plan);
  const lines = [`Présentation : « ${plan.title} »${plan.subtitle ? ` — ${plan.subtitle}` : ''}`];
  for (const s of plan.sections) {
    lines.push('', `## ${nums.get(s.id) ? `${nums.get(s.id)} — ` : ''}${s.title}`);
    for (const x of s.slides) lines.push(`- [${x.id}] ${x.title} (${patternLabel(x.pattern)}) — message : ${x.message} — contenu : ${x.content.slice(0, 700)}`);
  }
  return lines.join('\n');
}

/** Diapositives du plan à mettre à jour après la modification `u` (souvent aucune). */
export async function planImpact(opts: { settings: LLMSettings; plan: PlanDoc; update: PlanSlideUpdate; request: string; signal?: AbortSignal }): Promise<SlideImpact[]> {
  const { plan, update: u } = opts;
  const schema = z.object({
    impacts: z.array(z.object({ slideId: z.string(), reason: z.string(), instruction: z.string() })),
  });
  const out = await new LLMClient(opts.settings).structured(
    [
      {
        role: 'system',
        content: `Tu veilles à la cohérence d'une présentation In Extenso, en français. Une diapositive vient d'être modifiée à la demande de l'utilisateur. Repère les AUTRES diapositives du plan que cette modification rend fausses, incohérentes ou incomplètes : un chiffre ou un fait repris ailleurs, une synthèse ou une conclusion qui la résume, des recommandations ou un plan d'action qui en découlent, un nombre d'éléments annoncé. N'en retiens aucune par simple proximité de sujet : dans la plupart des cas, la liste est vide. ${MAX_IMPACTS} au plus, les plus importantes d'abord. Pour chacune : slideId (identifiant entre crochets), reason (une phrase courte pour l'utilisateur), instruction (la modification à appliquer à cette diapositive, précise et autonome, comme une demande de l'utilisateur ; ne touche que ce qui est concerné).`,
      },
      {
        role: 'user',
        content: [
          `Plan (diapositive modifiée déjà à jour) :\n${planListing(plan)}`,
          `Diapositive modifiée : [${u.planSlideId}]`,
          `Demande de l'utilisateur : ${opts.request}`,
          `Avant : ${u.before.title} — ${u.before.message} — ${u.before.content.slice(0, 1500)}`,
          `Après : ${u.title} — ${u.message} — ${u.content.slice(0, 1500)}`,
        ].join('\n\n'),
      },
    ],
    schema,
    'impact_plan',
    { signal: opts.signal }
  );
  const titles = new Map(plan.sections.flatMap((s) => s.slides.map((x) => [x.id, x.title] as const)));
  const seen = new Set<string>();
  return out.impacts
    .map((i) => ({ ...i, slideId: i.slideId.replace(/^\[|\]$/g, '').trim() }))
    .filter((i) => i.slideId !== u.planSlideId && titles.has(i.slideId) && i.instruction.trim() && !seen.has(i.slideId) && seen.add(i.slideId))
    .slice(0, MAX_IMPACTS)
    .map((i) => ({ planSlideId: i.slideId, title: titles.get(i.slideId)!, reason: i.reason.trim(), instruction: i.instruction.trim() }));
}

export type EditLevel = 'cosmetique' | 'ajout' | 'changement';

/** Ce qu'une retouche à la main change pour le plan. */
export interface EditReview {
  level: EditLevel;
  /** Ce qui a été ajouté ou changé, en une phrase courte pour l'utilisateur */
  summary: string;
  /** Phrase à retenir et contenu prévu à reporter dans le plan */
  message: string;
  content: string;
}

/** Classe une retouche (forme, ajout de sens, changement de sens) et rédige la diapositive du plan. */
export async function reviewManualEdit(opts: {
  settings: LLMSettings;
  slide: { title: string; message: string; content: string };
  before?: string[];
  after: string[];
  signal?: AbortSignal;
}): Promise<EditReview> {
  const list = (t: string[]) => t.map((x) => `- ${x.replace(/\s+/g, ' ')}`).join('\n').slice(0, 5000);
  return new LLMClient(opts.settings).structured(
    [
      {
        role: 'system',
        content: `Tu tiens à jour le plan d'une présentation In Extenso, en français. L'utilisateur a retouché une diapositive à la main. Compare ses textes actuels à l'état précédent et à la diapositive du plan, puis classe la retouche (level) : « cosmetique » (orthographe, reformulation, raccourci, mise en forme : le sens ne change pas), « ajout » (une information, un point, un chiffre, un fait ou une nuance nouvelle), « changement » (le sujet, la conclusion ou la position de la diapositive change, ou des éléments importants sont retirés ou contredits). Dans le doute entre cosmetique et ajout, choisis ajout. summary : une phrase courte qui dit ce qui a été ajouté ou changé. message : la phrase à retenir de la diapositive après retouche (inchangée si elle reste juste). content : le contenu prévu de la diapositive, complet, reprenant tout ce que les textes actuels apportent (points, chiffres, exemples), en une ligne, sans rien inventer.`,
      },
      {
        role: 'user',
        content: [
          `Diapositive du plan :\nTitre : ${opts.slide.title}\nMessage : ${opts.slide.message}\nContenu prévu : ${opts.slide.content || '(non précisé)'}`,
          opts.before ? `Textes avant la retouche :\n${list(opts.before)}` : 'Textes avant la retouche : inconnus (compare avec la diapositive du plan).',
          `Textes actuels :\n${list(opts.after)}`,
        ].join('\n\n'),
      },
    ],
    z.object({ level: z.enum(['cosmetique', 'ajout', 'changement']), summary: z.string(), message: z.string(), content: z.string() }),
    'retouche_diapositive',
    { signal: opts.signal }
  );
}

