import { Attachment, recallAttachment } from '../llm/attachments';
import type { Message } from '../state/conversation';
import type { UserConnector } from '../connectors/client';
import { toolResult } from '../connectors/tools';
import { dataToolkit, wantedInfo } from '../data/tools';
import { hasData } from '../data/session';
import { figuresText, skillEvaluator } from './figures';
import { Need, readNeeds } from './needs';
import type { SkillDef } from './types';

/** Ce qu'une conversation donne à un Skill : fichiers, faits, données attendues et calculs. Commun aux applications. */

/**
 * Fichiers joints d'un message, complets s'ils sont encore en mémoire ; sinon une mention
 * (le document n'en garde que le nom).
 */
export function fullAttachments(m: Message): Attachment[] | undefined {
  if (!m.attachments?.length) return undefined;
  return m.attachments.map(
    (a) => recallAttachment(a.id) ?? { ...a, kind: 'text', text: '(Contenu non disponible : le volet a été rechargé. Demandez à l\'utilisateur de joindre à nouveau ce fichier si besoin.)' }
  );
}

/** Tous les fichiers joints de la conversation (pour le plan et la rédaction). */
export function conversationAttachments(messages: Message[]): Attachment[] {
  return messages.flatMap((m) => fullAttachments(m) ?? []);
}

/** Tout ce qui a été dit, joint, consulté ou calculé : sert à repérer un chiffre sans origine. */
export function factsOf(messages: Message[], skill?: SkillDef): string {
  const seen = messages.flatMap((m) => m.tools ?? []).map((u) => toolResult(u.id) ?? '');
  return [...messages.map((m) => m.content), ...conversationAttachments(messages).map((a) => a.text ?? ''), ...seen, skill ? skill.instructions + figuresText(skill) : ''].join('\n');
}

/** Données attendues par le Skill, face à ce que la conversation a déjà. */
export function needsOf(skill: SkillDef | undefined, messages: Message[], connectors: UserConnector[] | null | undefined, off: string[]): Need[] {
  if (!skill?.inputs.length) return [];
  return readNeeds(skill, {
    ev: skillEvaluator(skill),
    files: conversationAttachments(messages).filter((a) => recallAttachment(a.id)).map((a) => a.name),
    uses: messages.flatMap((m) => m.tools ?? []),
    skills: skill.links?.skills,
    nameOf: (id) => skill.links?.connectors.find((c) => c.id === id)?.name ?? id,
    connectors: !connectors ? null : connectors.map((c) => ({ id: c.id, name: c.name, usable: c.connected && !off.includes(c.id) })),
  });
}

/** Lecture des classeurs joints et calculs, pour l'IA. */
export function localTools(messages: Message[], skill: SkillDef | undefined, connected = false) {
  const slides = skill?.outline.sections.flatMap((s) => s.slides) ?? [];
  return dataToolkit({
    figures: skill?.figures ?? [],
    wanted: wantedInfo(skill?.figures ?? [], slides.flatMap((x) => [x.data, x.message, x.title, x.condition])),
    calc: connected || !!skill?.figures.length || hasData(),
    source: () => factsOf(messages),
  });
}
