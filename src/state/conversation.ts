import { getDocSetting, setDocSetting } from '../office/documentSettings';

export type MessageStatus = 'done' | 'streaming' | 'error' | 'stopped';

export interface Message {
  id: string;
  role: 'user' | 'assistant';
  content: string;
  createdAt: string;
  status: MessageStatus;
  /** Modèle ayant produit la réponse */
  model?: string;
  error?: string;
}

export interface Conversation {
  id: string;
  createdAt: string;
  updatedAt: string;
  messages: Message[];
}

const KEY = 'inexia.conversation';
/** Limite pour rester loin du plafond de stockage du document. */
const MAX_MESSAGES = 60;

export const newId = () => Math.random().toString(36).slice(2, 10) + Date.now().toString(36);

export function emptyConversation(): Conversation {
  const now = new Date().toISOString();
  return { id: newId(), createdAt: now, updatedAt: now, messages: [] };
}

export function loadConversation(): Conversation {
  const saved = getDocSetting<Conversation>(KEY);
  if (!saved || !Array.isArray(saved.messages)) return emptyConversation();
  // Une réponse interrompue par la fermeture du volet n'est plus « en cours »
  return {
    ...saved,
    messages: saved.messages.map((m) => (m.status === 'streaming' ? { ...m, status: 'stopped' } : m)),
  };
}

export function saveConversation(c: Conversation): void {
  const messages = c.messages.filter((m) => m.status !== 'streaming').slice(-MAX_MESSAGES);
  setDocSetting(KEY, { ...c, messages });
}
