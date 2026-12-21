import { createContext, ReactNode, useCallback, useContext, useEffect, useMemo, useRef, useState } from 'react';
import { LLMClient, ChatMessage } from '../llm/client';
import { LLMSettings, loadSettings, saveSettings, isConfigured } from './settings';
import { Conversation, Message, emptyConversation, loadConversation, newId, saveConversation } from './conversation';
import { readTemplateSummary, TemplateSummary } from '../office/templateSummary';
import { systemPrompt } from '../prompts/system';

export type View = 'chat' | 'settings' | 'diagnostics';

interface Store {
  view: View;
  setView: (v: View) => void;
  settings: LLMSettings;
  configured: boolean;
  updateSettings: (s: LLMSettings) => void;
  conversation: Conversation;
  busy: boolean;
  send: (text: string) => Promise<void>;
  stop: () => void;
  retry: () => Promise<void>;
  newConversation: () => void;
  template: TemplateSummary;
  refreshTemplate: () => void;
}

const Ctx = createContext<Store | null>(null);

/** Nombre de messages récents envoyés au modèle (contexte). */
const CONTEXT_MESSAGES = 30;

export function StoreProvider({ children }: { children: ReactNode }) {
  const [settings, setSettings] = useState<LLMSettings>(loadSettings);
  const configured = isConfigured(settings);
  const [view, setView] = useState<View>(() => (isConfigured(loadSettings()) ? 'chat' : 'settings'));
  const [conversation, setConversation] = useState<Conversation>(loadConversation);
  const [busy, setBusy] = useState(false);
  const [template, setTemplate] = useState<TemplateSummary>({ status: 'loading' });
  const abortRef = useRef<AbortController | null>(null);

  const refreshTemplate = useCallback(() => {
    setTemplate({ status: 'loading' });
    readTemplateSummary().then(setTemplate);
  }, []);
  useEffect(refreshTemplate, [refreshTemplate]);

  // Enregistrement dans le document à chaque changement stable
  useEffect(() => {
    if (!busy) saveConversation(conversation);
  }, [conversation, busy]);

  const updateSettings = useCallback((s: LLMSettings) => {
    saveSettings(s);
    setSettings(s);
  }, []);

  const patchMessage = (id: string, patch: Partial<Message> | ((m: Message) => Partial<Message>)) =>
    setConversation((c) => ({
      ...c,
      updatedAt: new Date().toISOString(),
      messages: c.messages.map((m) => (m.id === id ? { ...m, ...(typeof patch === 'function' ? patch(m) : patch) } : m)),
    }));

  /** Lance la réponse de l'assistant à partir de l'historique donné. */
  const respond = useCallback(
    async (history: Message[]) => {
      const client = new LLMClient(settings);
      const answer: Message = { id: newId(), role: 'assistant', content: '', createdAt: new Date().toISOString(), status: 'streaming', model: settings.model };
      setConversation((c) => ({ ...c, updatedAt: answer.createdAt, messages: [...history, answer] }));
      setBusy(true);
      const controller = new AbortController();
      abortRef.current = controller;

      const messages: ChatMessage[] = [
        { role: 'system', content: systemPrompt(template) },
        ...history
          .filter((m) => m.status !== 'error' && m.content.trim())
          .slice(-CONTEXT_MESSAGES)
          .map((m) => ({ role: m.role, content: m.content })),
      ];

      try {
        await client.stream(messages, (delta) => patchMessage(answer.id, (m) => ({ content: m.content + delta })), { signal: controller.signal });
        patchMessage(answer.id, { status: controller.signal.aborted ? 'stopped' : 'done' });
      } catch (e) {
        patchMessage(answer.id, { status: 'error', error: e instanceof Error ? e.message : String(e) });
      } finally {
        abortRef.current = null;
        setBusy(false);
      }
    },
    [settings, template]
  );

  const send = useCallback(
    async (text: string) => {
      const content = text.trim();
      if (!content || busy) return;
      if (!configured) {
        setView('settings');
        return;
      }
      const userMsg: Message = { id: newId(), role: 'user', content, createdAt: new Date().toISOString(), status: 'done' };
      await respond([...conversation.messages, userMsg]);
    },
    [busy, configured, conversation.messages, respond]
  );

  const retry = useCallback(async () => {
    if (busy) return;
    const msgs = conversation.messages;
    const lastUser = msgs.map((m) => m.role).lastIndexOf('user');
    if (lastUser < 0) return;
    await respond(msgs.slice(0, lastUser + 1));
  }, [busy, conversation.messages, respond]);

  const stop = useCallback(() => abortRef.current?.abort(), []);

  const newConversation = useCallback(() => {
    abortRef.current?.abort();
    setConversation(emptyConversation());
  }, []);

  const value = useMemo<Store>(
    () => ({ view, setView, settings, configured, updateSettings, conversation, busy, send, stop, retry, newConversation, template, refreshTemplate }),
    [view, settings, configured, updateSettings, conversation, busy, send, stop, retry, newConversation, template, refreshTemplate]
  );

  return <Ctx.Provider value={value}>{children}</Ctx.Provider>;
}

export function useStore(): Store {
  const s = useContext(Ctx);
  if (!s) throw new Error('useStore hors de StoreProvider');
  return s;
}
