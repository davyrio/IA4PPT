import { ConnectorTools, LLMClient, LLMProgress, toolOptions, WebSource } from '../llm/client';
import { toolDataOf } from '../connectors/tools';
import { Attachment } from '../llm/attachments';
import { LLMSettings } from '../state/settings';
import { Message } from '../state/conversation';
import { TemplateProfile } from '../template/profile';
import { describeCharter, PLAN_MARKER } from '../prompts/system';
import { planSystemPrompt, planUserPrompt } from '../prompts/plan';
import { availablePatterns } from './catalog';
import { applyOutline, hasOutline, outlinePrompt } from '../skills/outline';
import type { SkillMode, SkillOutline } from '../skills/types';
import { fromDraft, lockedSlides, planSchema, PlanDoc, PlanDraft, toDraft } from './plan';

/** Nombre de messages récents transmis pour rédiger le plan. */
const TRANSCRIPT_MESSAGES = 24;

export function transcriptOf(messages: Message[]): string {
  return messages
    .filter((m) => m.kind !== 'plan' && m.status !== 'error' && m.content.trim())
    .slice(-TRANSCRIPT_MESSAGES)
    .map((m) => `${m.role === 'user' ? 'Utilisateur' : 'InexIA'} : ${m.content.replace(PLAN_MARKER, '').trim()}${toolDataOf(m.tools)}`)
    .join('\n\n');
}

export async function generatePlan(opts: {
  settings: LLMSettings;
  profile?: TemplateProfile;
  messages: Message[];
  current?: PlanDoc;
  /** Plan écarté (« Proposer un autre plan ») : seules ses diapositives protégées sont reprises */
  discarded?: PlanDoc;
  /** Fichiers joints dans la conversation : transmis au modèle */
  attachments?: Attachment[];
  signal?: AbortSignal;
  /** Consignes du Skill choisi */
  skill?: string;
  /** Trame du Skill : respectée par le plan */
  outline?: SkillOutline;
  /** Lecture et calcul sur les fichiers joints */
  /** Restitution imposée ou méthode libre (Skill) */
  mode?: SkillMode;
  tools?: ConnectorTools;
  onSources?: (s: WebSource[]) => void;
  /** Avancement : réflexion du modèle et JSON du plan produit jusqu'ici */
  onProgress?: (p: LLMProgress) => void;
}): Promise<PlanDoc> {
  const patterns = availablePatterns(opts.profile);
  const charter = opts.profile ? describeCharter(opts.profile) : 'Masque du document inconnu : modèles composés uniquement.';
  const trame = hasOutline(opts.outline) ? opts.outline : undefined;
  const client = new LLMClient(opts.settings);
  const keep = opts.discarded ?? opts.current;
  const locked = lockedSlides(keep).map(({ id, title, message, pattern, content }) => ({ id, title, message, pattern, content }));
  const draft = await client.structured(
    [
      { role: 'system', content: planSystemPrompt(patterns, charter) + (opts.skill ?? '') + (trame ? outlinePrompt(trame, opts.mode) : '') + (opts.tools?.prompt ? `\n\n${opts.tools.prompt}` : '') },
      {
        role: 'user',
        content: planUserPrompt(transcriptOf(opts.messages), opts.current ? JSON.stringify(toDraft(opts.current)) : undefined, !!opts.attachments?.length, opts.settings.webSearch, locked.length ? JSON.stringify(locked) : undefined),
        attachments: opts.attachments,
      },
    ],
    planSchema(patterns, !!trame),
    'plan_presentation',
    { signal: opts.signal, webSearch: opts.settings.webSearch, onSources: opts.onSources, onProgress: opts.onProgress, ...toolOptions(opts.tools) }
  );
  if (!draft.sections.some((s) => s.slides.length)) throw new Error('Le plan proposé ne contient aucune diapositive');
  const plan = fromDraft(draft as PlanDraft, (opts.current?.revision ?? 0) + 1, opts.settings.model, keep);
  return trame ? applyOutline(plan, trame, patterns, opts.current, opts.mode) : plan;
}
