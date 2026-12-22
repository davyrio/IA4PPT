import { LLMClient, WebSource, LLMProgress } from '../llm/client';
import { ConnectorTools, toolOptions } from '../llm/client';
import { Attachment } from '../llm/attachments';
import { LLMSettings } from '../state/settings';
import { patternLabel, PATTERNS } from '../planner/catalog';
import { libraryVisual } from '../state/library';
import { PlanDoc, PlanSlide, sectionNumbers } from '../planner/plan';
import { AnySpec, normalise, SPEC_GUIDES, SPEC_SCHEMAS } from './specs';

export const CONTENT_PROMPT_VERSION = 'content-4';

/** Au-delà, les fichiers ne sont pas renvoyés à chaque diapositive (le plan en a repris l'essentiel). */
const FILES_PER_SLIDE_MAX = 4 * 1024 * 1024;

const SYSTEM = `Tu rédiges le contenu d'UNE diapositive d'une présentation professionnelle d'In Extenso (expertise comptable et conseil), en français.

Règles :
- La diapositive a déjà un titre et une ligne « message » (la phrase à retenir) : ton contenu les étaye, sans les répéter.
- Style de consultant : phrases courtes et factuelles, verbes d'action, pas de jargon creux, pas de point d'exclamation, pas d'emoji.
- Respecte strictement le nombre d'éléments et les budgets de mots du modèle : le texte doit tenir dans la place prévue.
- N'invente jamais de chiffre, de date, de nom ni de source. Si une donnée manque, écris « [à compléter : ce qu'il faut] » ; pour un chiffre clé inconnu, mets « XX » dans la valeur et précise dans le libellé.
- Reprends fidèlement les informations données par l'utilisateur et celles des fichiers joints.
- Si la recherche web est disponible, utilise-la seulement pour un fait public précis (chiffre de marché, réglementation) et cite la source en fin de texte entre parenthèses (« source : … »).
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
export async function writeSlideContent(opts: {
  settings: LLMSettings;
  plan: PlanDoc;
  slide: PlanSlide;
  brief: string;
  attachments?: Attachment[];
  signal?: AbortSignal;
  onSources?: (s: WebSource[]) => void;
  /** Outils des connecteurs (données de l'utilisateur) et leurs consignes */
  tools?: ConnectorTools;
  /** Avancement de la rédaction (réflexion du modèle, texte produit) */
  onProgress?: (p: LLMProgress) => void;
}): Promise<AnySpec> {
  const files = opts.attachments?.length && opts.attachments.reduce((n, a) => n + (a.dataUrl?.length ?? a.text?.length ?? 0), 0) <= FILES_PER_SLIDE_MAX ? opts.attachments : undefined;
  const { plan, slide } = opts;
  const pattern = slide.pattern;
  const def = PATTERNS.find((p) => p.id === pattern);
  const chosen = libraryVisual(slide.visual);
  const user = [
    `Présentation : « ${plan.title} »${plan.subtitle ? ` — ${plan.subtitle}` : ''}`,
    opts.brief ? `Demande de l'utilisateur (extraits) :\n${opts.brief}` : '',
    `Plan (→ = diapositive à rédiger) :\n${outline(plan, slide)}`,
    `Diapositive à rédiger :\n- Titre : ${slide.title}\n- Message : ${slide.message}\n- Contenu prévu : ${slide.content || '(non précisé)'}`,
    `Modèle « ${patternLabel(pattern)} » (${def?.when ?? ''}).\nFormat : ${SPEC_GUIDES[pattern]}`,
    chosen?.grid && chosen.fits[pattern]
      ? `Visuel choisi par l'utilisateur : « ${chosen.label} », un tableau de ${chosen.grid.rows} lignes et ${chosen.grid.cols} colonnes de valeurs au plus${chosen.grid.highlight ? ', avec une colonne mise en avant : renseigne highlight (option recommandée)' : ''}. Textes très courts.`
      : chosen?.fits[pattern]?.length ? `Visuel choisi par l'utilisateur : « ${chosen.label} ». Produis exactement ${chosen.fits[pattern].join(' ou ')} éléments, aux textes courts.` : '',
  ]
    .filter(Boolean)
    .join('\n\n');
  const client = new LLMClient(opts.settings);
  const spec = await client.structured(
    [
      { role: 'system', content: opts.tools?.prompt ? `${SYSTEM}\n\n${opts.tools.prompt}` : SYSTEM },
      { role: 'user', content: user, attachments: files },
    ],
    SPEC_SCHEMAS[pattern],
    `diapositive_${pattern}`,
    { signal: opts.signal, webSearch: opts.settings.webSearch, onSources: opts.onSources, onProgress: opts.onProgress, ...toolOptions(opts.tools) }
  );
  return normalise({ pattern, spec } as AnySpec);
}
