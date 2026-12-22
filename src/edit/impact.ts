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
