import type { SkillContext, SkillOutput } from '../../skills/types';

export const CONTEXTS: Record<SkillContext, string> = { any: "N'importe quand", mail: 'Un mail ouvert', draft: 'Un brouillon en cours', event: 'Un rendez-vous ouvert' };
export const OUTPUTS: Record<SkillOutput, string> = { answer: 'Une réponse dans le volet', draft: 'Un brouillon de mail', invitation: 'Une invitation' };
