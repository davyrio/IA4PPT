import { createContext, ReactNode, useCallback, useContext, useEffect, useMemo, useRef, useState } from 'react';
import { listUserConnectors, UserConnector } from '../connectors/client';
import { connectorToolkit, toolDataOf, ToolUse } from '../connectors/tools';
import { mergeToolkits } from '../data/tools';
import { setDataScope } from '../data/session';
import { Attachment, attachmentStub, rememberAttachment } from '../llm/attachments';
import { ChatMessage, lastThought, LLMClient } from '../llm/client';
import { skillMailPrompt } from '../skills/prompt';
import { serviceGaps, withSkill } from '../skills/services';
import { conversationAttachments, fullAttachments, localTools, needsOf } from '../skills/session';
import type { SkillDef } from '../skills/types';
import { Conversation, emptyConversation, Message, newId, resumed } from '../state/conversation';
import { Core, CoreCtx } from '../state/core';
import { loadFromHistory, saveToHistory } from '../state/history';
import { useShared } from '../state/useShared';
import { account as readAccount, ewsId, login, logout } from './api';
import type { Card } from './cards';
import { openDraft, opensAlone } from './drafts';
import { myAddress, NOTHING, onItemChange, onSendSettings, OpenItem, openMail, readItem } from './mailbox';
import { domainOf } from './people';
import { Prefs, readPrefs, savePrefs } from './prefs';
import { outlookPrompt } from './prompt';
import { MailRefs, outlookToolkit } from './tools';
import { rememberWritten } from './written';
import { Account, DEFAULT_RULES, Mail, OutlookRules } from './types';

export type OutlookView = 'chat' | 'settings' | 'history' | 'journal';

export interface OutlookStore {
  view: OutlookView;
  setView: (v: OutlookView) => void;
  /** Augmente quand l'alerte à l'envoi demande ses réglages */
  sendSettings: number;
  item: OpenItem;
  /** undefined : lecture en cours ; null : serveur injoignable */
  account: Account | null | undefined;
  connect: () => Promise<void>;
  disconnect: () => Promise<void>;
  refreshAccount: () => Promise<void>;
  rules: OutlookRules;
  /** Domaines internes : celui de l'utilisateur et ceux de l'administration */
  domains: string[];
  prefs: Prefs;
  setPrefs: (p: Prefs) => Promise<void>;
  cards: Record<string, Card[]>;
  patchCard: (messageId: string, cardId: string, f: (c: Card) => Card) => void;
  mailOf: (ref: string, message?: Message) => Mail | undefined;
  /** Ouvre un mail dans Outlook, sinon sur le web */
  show: (id: string, webLink?: string) => Promise<void>;
}

const Ctx = createContext<OutlookStore | null>(null);
export function useOutlook(): OutlookStore {
  const c = useContext(Ctx);
  if (!c) throw new Error("useOutlook hors d'Outlook");
  return c;
}

const MAX_MESSAGES = 60;
/** Texte des questions et réponses seulement : ni mail, ni carte, ni résultat d'outil, ni fichier. */
const save = (c: Conversation) =>
  saveToHistory({ ...c, messages: c.messages.filter((m) => m.status !== 'streaming').slice(-MAX_MESSAGES).map((m) => ({ ...m, tools: undefined, thinking: undefined, ...(m.attachments ? { attachments: m.attachments.map(attachmentStub) } : {}) })) }, {});

export function OutlookProvider({ children }: { children: ReactNode }) {
  const [conversation, setConversation] = useState<Conversation>(emptyConversation);
  const conversationRef = useRef(conversation);
  conversationRef.current = conversation;
  const connectorsRef = useRef<UserConnector[] | null | undefined>(undefined);
  const activeSkill = useRef<SkillDef>();
  const shared = useShared({ conversation, setConversation, conversationRef, connectorsRef, activeSkill });
  const { userSettings, userRef, settings, configured, setConnectors, markLoggedOut, loadSkill, serverConfig } = shared;

  const [view, setView] = useState<OutlookView>(configured ? 'chat' : 'settings');
  const [busy, setBusy] = useState(false);
  const abortRef = useRef<AbortController | null>(null);
  const refs = useRef(new MailRefs());
  const [cards, setCards] = useState<Record<string, Card[]>>({});
  const [prefs, setPrefsState] = useState<Prefs>(readPrefs);

  // Élément ouvert : relu quand l'utilisateur en change (volet épinglé) et avant chaque demande
  const [item, setItem] = useState<OpenItem>(NOTHING);
  const refreshItem = useCallback(async () => {
    const i = await readItem().catch(() => NOTHING);
    setItem(i);
    return i;
  }, []);
  useEffect(() => {
    void refreshItem();
    return onItemChange(() => void refreshItem());
  }, [refreshItem]);

  const [sendSettings, setSendSettings] = useState(0);
  useEffect(
    () =>
      onSendSettings(() => {
        setView('settings');
        setSendSettings((n) => n + 1);
      }),
    [item.key]
  );

  const [account, setAccount] = useState<Account | null | undefined>(undefined);
  const refreshAccount = useCallback(async () => setAccount(await readAccount().catch(() => null)), []);
  useEffect(() => void refreshAccount(), [refreshAccount]);
  const connect = useCallback(async () => setAccount(await login()), []);
  const disconnect = useCallback(async () => {
    await logout();
    refs.current = new MailRefs();
    setCards({});
    await refreshAccount();
  }, [refreshAccount]);

  const rules = serverConfig?.outlook ?? DEFAULT_RULES;
  const me = account?.email || myAddress();
  const domains = useMemo(() => [...new Set([domainOf(me), ...rules.internalDomains].filter(Boolean))], [me, rules.internalDomains]);

  useEffect(() => {
    if (!busy && conversation.messages.length) save(conversation);
  }, [conversation, busy]);

  const patchMessage = useCallback((id: string, patch: Partial<Message>) => setConversation((c) => ({ ...c, updatedAt: new Date().toISOString(), messages: c.messages.map((m) => (m.id === id ? { ...m, ...patch } : m)) })), []);

  const patchCard = useCallback((messageId: string, cardId: string, f: (c: Card) => Card) => setCards((all) => ({ ...all, [messageId]: (all[messageId] ?? []).map((c) => (c.id === cardId ? f(c) : c)) })), []);

  const respond = useCallback(
    async (history: Message[]) => {
      const answer: Message = { id: newId(), role: 'assistant', content: '', createdAt: new Date().toISOString(), status: 'streaming', model: settings.model };
      setConversation((c) => ({ ...c, updatedAt: answer.createdAt, messages: [...history, answer] }));
      setBusy(true);
      const controller = new AbortController();
      abortRef.current = controller;
      const uses: ToolUse[] = [];
      const memory = refs.current;
      let full = '';
      let drafted = false;
      try {
        const open = await refreshItem();
        const before = connectorsRef.current;
        const fresh = await listUserConnectors().catch(() => before ?? []);
        setConnectors(fresh);
        const method = await loadSkill(conversationRef.current.skill);
        const live = withSkill(userRef.current, method, fresh);
        const online = await connectorToolkit(fresh.filter((c) => !live.connectorsOff.includes(c.id)), markLoggedOut).catch(() => null);
        setDataScope(conversationRef.current.id, conversationAttachments(history));
        for (const m of history) if (m.role === 'user') memory.readUser(m.content);

        const messages: ChatMessage[] = history.map((m) => ({ role: m.role, content: m.content + toolDataOf(m.tools), attachments: fullAttachments(m) }));
        const mailTools = outlookToolkit({
          item: open, refs: memory, domains, me, hours: prefs, rules,
          asked: [...history.filter((m) => m.role === 'user').map((m) => m.content), method?.instructions ?? ''].join('\n'),
          onCard: (card) => {
            if (card.kind === 'draft') rememberWritten(card.body, domains);
            setCards((all) => {
              const mine = all[answer.id] ?? [];
              // Un nouveau tri ou un nouveau guide remplace celui de la même réponse
              return { ...all, [answer.id]: [...mine.filter((c) => !(c.kind === card.kind && (c.kind === 'triage' || c.kind === 'style'))), card] };
            });
            // Une seule fenêtre par réponse : les autres brouillons s'ouvrent au clic
            if (drafted || controller.signal.aborted || !opensAlone(card, open.kind === 'compose' || open.kind === 'eventCompose')) return;
            drafted = true;
            const note = (p: { opened?: string; openError?: string }) => patchCard(answer.id, card.id, (c) => ({ ...c, ...p }) as Card);
            void openDraft(card).then((opened) => note({ opened }), (e) => note({ openError: e instanceof Error ? e.message : String(e) }));
          },
          // Fichier lu par le modèle lui-même : joint à la demande, l'appel suivant l'emporte
          onFile: (a) => {
            const last = messages[messages.length - 1];
            last.attachments = [...(last.attachments ?? []), a];
          },
        });
        const kit = mergeToolkits(mailTools, online, localTools(history, method, !!online?.specs.length))!;
        const known = before === null && !fresh.length ? null : fresh;
        const system = [
          outlookPrompt({ item: open, me: { name: account?.name ?? '', address: me }, domains, prefs, rules, connected: !!account?.connected }),
          method && skillMailPrompt(method, needsOf(method, history, known, live.connectorsOff), serviceGaps(method, known)),
          kit.prompt,
        ].filter(Boolean).join('\n\n');
        messages.unshift({ role: 'system', content: system });

        let thought = '';
        await new LLMClient(settings).stream(
          messages,
          (delta) => {
            full += delta;
            patchMessage(answer.id, { content: full });
          },
          {
            signal: controller.signal,
            webSearch: live.webSearch,
            onStatus: (st) => patchMessage(answer.id, { searching: st === 'searching' }),
            onSources: (sources) => patchMessage(answer.id, { sources }),
            onProgress: (p) => {
              const t = lastThought(p.thinking);
              if (t && t !== thought) patchMessage(answer.id, { thinking: (thought = t) });
            },
            tools: kit.specs,
            onToolCall: async (call) => {
              uses.push(kit.describe(call));
              patchMessage(answer.id, { tools: uses.slice() });
              const r = await kit.run(call, controller.signal);
              uses[uses.findIndex((u) => u.id === call.id)] = r.use;
              patchMessage(answer.id, { tools: uses.slice() });
              return r.output;
            },
          }
        );
        patchMessage(answer.id, { content: full, refs: memory.cited(full), status: controller.signal.aborted ? 'stopped' : 'done', searching: false, thinking: undefined });
      } catch (e) {
        patchMessage(answer.id, controller.signal.aborted ? { status: 'stopped', searching: false, thinking: undefined } : { status: 'error', searching: false, thinking: undefined, error: e instanceof Error ? e.message : String(e) });
      } finally {
        abortRef.current = null;
        setBusy(false);
        // Connexion expirée pendant la réponse : le bandeau propose de se reconnecter
        if (uses.some((u) => u.connector === 'outlook' && u.status === 'error')) void refreshAccount();
      }
    },
    [settings, refreshItem, setConnectors, loadSkill, userRef, markLoggedOut, domains, me, prefs, rules, account, patchMessage, patchCard, refreshAccount]
  );

  const send = useCallback(
    async (text: string, attachments?: Attachment[]) => {
      const files = attachments?.length ? attachments : undefined;
      const skill = conversationRef.current.skill;
      const content = text.trim() || (files ? 'Voici les fichiers joints.' : skill ? `Applique le Skill « ${skill.name} ».` : '');
      if (!content || busy) return;
      files?.forEach(rememberAttachment);
      if (!configured) return setView('settings');
      setView('chat');
      await respond([...conversationRef.current.messages, { id: newId(), role: 'user', content, createdAt: new Date().toISOString(), status: 'done', attachments: files }]);
    },
    [busy, configured, respond]
  );
  const stop = useCallback(() => abortRef.current?.abort(), []);
  const retry = useCallback(async () => {
    const l = conversationRef.current.messages;
    const last = l.map((m) => m.role).lastIndexOf('user');
    if (!busy && last >= 0) await respond(l.slice(0, last + 1));
  }, [busy, respond]);
  const newConversation = useCallback(() => {
    abortRef.current?.abort();
    refs.current = new MailRefs();
    setCards({});
    setConversation(emptyConversation());
  }, []);
  const openConversation = useCallback(
    (id: string) => {
      const c = busy ? undefined : loadFromHistory(id);
      if (!c) return;
      const memory = new MailRefs();
      c.messages.forEach((m) => memory.restore(m.refs ?? {}));
      refs.current = memory;
      setCards({});
      setConversation(resumed(c));
      setView('chat');
    },
    [busy]
  );

  const setPrefs = useCallback(async (p: Prefs) => {
    setPrefsState(p);
    await savePrefs(p);
  }, []);
  const mailOf = useCallback((ref: string) => refs.current.get(ref), []);
  const show = useCallback(async (id: string, webLink?: string) => {
    const ews = await ewsId(id).catch(() => '');
    if (openMail(ews)) return;
    // Hors d'Outlook : seulement vers Outlook sur le web
    if (webLink && /^https:\/\/outlook\.(office|office365|live)\.com\//.test(webLink)) window.open(webLink, '_blank', 'noopener');
    else throw new Error('Ce mail ne peut pas être ouvert ici.');
  }, []);

  const core: Core = { ...shared, settings: userSettings, live: settings, setView, busy, send, stop, retry, newConversation, openConversation };
  const value: OutlookStore = { view, setView, sendSettings, item, account, connect, disconnect, refreshAccount, rules, domains, prefs, setPrefs, cards, patchCard, mailOf, show };
  return (
    <CoreCtx.Provider value={core}>
      <Ctx.Provider value={value}>{children}</Ctx.Provider>
    </CoreCtx.Provider>
  );
}
