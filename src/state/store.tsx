import { createContext, ReactNode, useCallback, useContext, useEffect, useMemo, useRef, useState } from 'react';
import { LLMClient, ChatMessage } from '../llm/client';
import { LLMSettings, loadSettings, saveSettings, isConfigured } from './settings';
import { Conversation, Message, emptyConversation, loadConversation, newId, saveConversation } from './conversation';
import { loadTemplate, TemplateState } from '../office/templateLoader';
import { finalize } from '../template/classify';
import { saveProfile } from '../template/cache';
import { reviewProfile } from '../template/review';
import { RoleId, TemplateProfile } from '../template/profile';
import { PLAN_MARKER, systemPrompt } from '../prompts/system';
import { generatePlan } from '../planner/generate';
import { PlanDoc, planToText } from '../planner/plan';

/** Dernier plan de la conversation (celui qui est modifiable). */
export function latestPlanId(messages: Message[]): string | undefined {
  for (let i = messages.length - 1; i >= 0; i--) if (messages[i].plan) return messages[i].id;
  return undefined;
}

/** Messages envoyés au modèle de conversation : les cartes de plan sont converties en texte. */
function toChatMessages(history: Message[]): ChatMessage[] {
  const latest = latestPlanId(history);
  return history
    .filter((m) => m.status !== 'error' && (m.plan || m.content.trim()))
    .slice(-CONTEXT_MESSAGES)
    .map((m) => ({
      role: m.role,
      content: m.plan
        ? m.id === latest
          ? 'Plan proposé, affiché à l\'utilisateur dans une carte modifiable (version actuelle, modifications manuelles comprises) :\n\n' + planToText(m.plan)
          : '(Ancienne version du plan, remplacée depuis.)'
        : m.content,
    }));
}

export type View = 'chat' | 'settings' | 'diagnostics' | 'charter';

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
  template: TemplateState;
  /** Relit le masque ; `reanalyse` ignore le cache (les corrections manuelles sont gardées) */
  refreshTemplate: (reanalyse?: boolean) => void;
  /** Corrige le rôle d'une disposition ; `null` rend la main à l'analyse */
  setRoleOverride: (index: number, role: RoleId | null) => void;
  reviewTemplate: () => Promise<void>;
  reviewing: boolean;
  /** Prépare un nouveau plan à partir de la conversation et du plan actuel */
  regeneratePlan: () => Promise<void>;
  /** Enregistre les modifications manuelles d'une carte de plan */
  updatePlan: (messageId: string, plan: PlanDoc) => void;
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
  const [template, setTemplate] = useState<TemplateState>({ status: 'loading' });
  const [reviewing, setReviewing] = useState(false);
  const abortRef = useRef<AbortController | null>(null);

  const refreshTemplate = useCallback((reanalyse = false) => {
    setTemplate({ status: 'loading' });
    loadTemplate({ reanalyse }).then(setTemplate);
  }, []);
  useEffect(() => refreshTemplate(), [refreshTemplate]);

  /** Modifie le profil chargé, recalcule ce qui en dépend et le met en cache. */
  const updateProfile = useCallback((fn: (p: TemplateProfile) => TemplateProfile) => {
    setTemplate((t) => {
      if (t.status !== 'ready') return t;
      const profile = finalize(fn(t.profile));
      saveProfile(profile);
      return { ...t, profile };
    });
  }, []);

  const setRoleOverride = useCallback(
    (index: number, role: RoleId | null) =>
      updateProfile((p) => {
        const overrides = { ...p.overrides };
        if (role) overrides[index] = role;
        else delete overrides[index];
        return { ...p, overrides };
      }),
    [updateProfile]
  );

  const reviewTemplate = useCallback(async () => {
    if (template.status !== 'ready' || reviewing || !isConfigured(settings)) return;
    setReviewing(true);
    try {
      const review = await reviewProfile(template.profile, settings);
      updateProfile((p) => ({ ...p, review }));
    } finally {
      setReviewing(false);
    }
  }, [template, reviewing, settings, updateProfile]);

  // Relecture par l'IA, une seule fois par version du masque (le résultat est mis en cache)
  const reviewPending = template.status === 'ready' && template.profile.review.status === 'pending';
  useEffect(() => {
    if (reviewPending && configured) reviewTemplate();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [reviewPending, configured]);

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

  const profile = template.status === 'ready' ? template.profile : undefined;

  /** Prépare un plan (carte) à partir de l'historique donné, qui peut contenir un plan précédent. */
  const runPlan = useCallback(
    async (history: Message[]) => {
      const card: Message = { id: newId(), role: 'assistant', kind: 'plan', content: '', createdAt: new Date().toISOString(), status: 'streaming', model: settings.model };
      setConversation((c) => ({ ...c, updatedAt: card.createdAt, messages: [...history, card] }));
      setBusy(true);
      const controller = new AbortController();
      abortRef.current = controller;
      const currentId = latestPlanId(history);
      try {
        const plan = await generatePlan({
          settings,
          profile,
          messages: history,
          current: history.find((m) => m.id === currentId)?.plan,
          signal: controller.signal,
        });
        patchMessage(card.id, { plan, content: plan.notes, status: 'done' });
      } catch (e) {
        patchMessage(card.id, controller.signal.aborted ? { status: 'stopped' } : { status: 'error', error: e instanceof Error ? e.message : String(e) });
      } finally {
        abortRef.current = null;
        setBusy(false);
      }
    },
    [settings, profile]
  );

  /** Lance la réponse de l'assistant à partir de l'historique donné. */
  const respond = useCallback(
    async (history: Message[]) => {
      const client = new LLMClient(settings);
      const answer: Message = { id: newId(), role: 'assistant', content: '', createdAt: new Date().toISOString(), status: 'streaming', model: settings.model };
      setConversation((c) => ({ ...c, updatedAt: answer.createdAt, messages: [...history, answer] }));
      setBusy(true);
      const controller = new AbortController();
      abortRef.current = controller;

      const messages: ChatMessage[] = [{ role: 'system', content: systemPrompt(template) }, ...toChatMessages(history)];

      let full = '';
      let wantsPlan = false;
      try {
        await client.stream(
          messages,
          (delta) => {
            full += delta;
            // Le marqueur n'est jamais affiché, même pendant la diffusion
            patchMessage(answer.id, { content: full.replace(PLAN_MARKER, '').replace(/\[\[?P?L?A?N?\]?$/, '') });
          },
          { signal: controller.signal }
        );
        wantsPlan = !controller.signal.aborted && full.includes(PLAN_MARKER);
        patchMessage(answer.id, { content: full.replace(PLAN_MARKER, '').trim(), status: controller.signal.aborted ? 'stopped' : 'done' });
      } catch (e) {
        patchMessage(answer.id, { status: 'error', error: e instanceof Error ? e.message : String(e) });
      } finally {
        abortRef.current = null;
        setBusy(false);
      }
      if (wantsPlan) await runPlan([...history, { ...answer, content: full.replace(PLAN_MARKER, '').trim(), status: 'done' }]);
    },
    [settings, template, runPlan]
  );

  const regeneratePlan = useCallback(async () => {
    if (busy || !configured) return;
    await runPlan(conversation.messages);
  }, [busy, configured, conversation.messages, runPlan]);

  const updatePlan = useCallback((messageId: string, plan: PlanDoc) => patchMessage(messageId, { plan }), []);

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
    // Dernier message = carte de plan : on refait le plan, pas la réponse précédente
    if (msgs[msgs.length - 1]?.kind === 'plan') return runPlan(msgs.slice(0, -1));
    const lastUser = msgs.map((m) => m.role).lastIndexOf('user');
    if (lastUser < 0) return;
    await respond(msgs.slice(0, lastUser + 1));
  }, [busy, conversation.messages, respond, runPlan]);

  const stop = useCallback(() => abortRef.current?.abort(), []);

  const newConversation = useCallback(() => {
    abortRef.current?.abort();
    setConversation(emptyConversation());
  }, []);

  const value = useMemo<Store>(
    () => ({ view, setView, settings, configured, updateSettings, conversation, busy, send, stop, retry, newConversation, template, refreshTemplate, setRoleOverride, reviewTemplate, reviewing, regeneratePlan, updatePlan }),
    [view, settings, configured, updateSettings, conversation, busy, send, stop, retry, newConversation, template, refreshTemplate, setRoleOverride, reviewTemplate, reviewing, regeneratePlan, updatePlan]
  );

  return <Ctx.Provider value={value}>{children}</Ctx.Provider>;
}

export function useStore(): Store {
  const s = useContext(Ctx);
  if (!s) throw new Error('useStore hors de StoreProvider');
  return s;
}
