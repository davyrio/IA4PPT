import { LLMClient } from '../llm/client';
import { LLMSettings } from '../state/settings';
import { patternLabel, PATTERNS } from '../planner/catalog';
import { PlanDoc, PlanSlide, sectionNumbers } from '../planner/plan';
import { AnySpec, normalise, SPEC_GUIDES, SPEC_SCHEMAS } from './specs';

export const CONTENT_PROMPT_VERSION = 'content-1';

const SYSTEM = `Tu rédiges le contenu d'UNE diapositive d'une présentation professionnelle d'In Extenso (expertise comptable et conseil), en français.

Règles :
- La diapositive a déjà un titre et une ligne « message » (la phrase à retenir) : ton contenu les étaye, sans les répéter.
- Style de consultant : phrases courtes et factuelles, verbes d'action, pas de jargon creux, pas de point d'exclamation, pas d'emoji.
- Respecte strictement le nombre d'éléments et les budgets de mots du modèle : le texte doit tenir dans la place prévue.
- N'invente jamais de chiffre, de date, de nom ni de source. Si une donnée manque, écris « [à compléter : ce qu'il faut] » ; pour un chiffre clé inconnu, mets « XX » dans la valeur et précise dans le libellé.
- Reprends fidèlement les informations données par l'utilisateur.
- Pas de puce, de numéro ni de tiret en début de texte : la mise en forme est faite par l'application.
- Majuscule seulement en début de phrase et aux noms propres.`;

function outline(plan: PlanDoc, current: PlanSlide): string {
  const nums = sectionNumbers(plan);
  return plan.sections
    .map((s) => {
      const n = nums.get(s.id);
      const lines = s.slides.map((x) => `   ${x.id === current.id ? '→' : '-'} ${x.title} : ${x.message}`);
      return [`${n ? `${n} ` : ''}${s.title}`, ...lines].join('\n');
    })
    .join('\n');
}

/** Rédige le contenu détaillé d'une diapositive de contenu selon son modèle. */
export async function writeSlideContent(opts: { settings: LLMSettings; plan: PlanDoc; slide: PlanSlide; brief: string; signal?: AbortSignal }): Promise<AnySpec> {
  const { plan, slide } = opts;
  const pattern = slide.pattern;
  const def = PATTERNS.find((p) => p.id === pattern);
  const user = [
    `Présentation : « ${plan.title} »${plan.subtitle ? ` — ${plan.subtitle}` : ''}`,
    opts.brief ? `Demande de l'utilisateur (extraits) :\n${opts.brief}` : '',
    `Plan (→ = diapositive à rédiger) :\n${outline(plan, slide)}`,
    `Diapositive à rédiger :\n- Titre : ${slide.title}\n- Message : ${slide.message}\n- Contenu prévu : ${slide.content || '(non précisé)'}`,
    `Modèle « ${patternLabel(pattern)} » (${def?.when ?? ''}).\nFormat : ${SPEC_GUIDES[pattern]}`,
  ]
    .filter(Boolean)
    .join('\n\n');
  const client = new LLMClient(opts.settings);
  const spec = await client.structured(
    [
      { role: 'system', content: SYSTEM },
      { role: 'user', content: user },
    ],
    SPEC_SCHEMAS[pattern],
    `diapositive_${pattern}`,
    { signal: opts.signal }
  );
  return normalise({ pattern, spec } as AnySpec);
}
