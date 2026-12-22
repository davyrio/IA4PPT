import { createContext, ReactNode, useCallback, useContext, useEffect, useMemo, useRef, useState } from 'react';
import { LLMClient, ChatMessage, ConnectorTools } from '../llm/client';
import { Attachment, recallAttachment, rememberAttachment } from '../llm/attachments';
import { LLMSettings, loadSettings, saveSettings, isConfigured } from './settings';
import { Conversation, Message, emptyConversation, loadConversation, newId, resumed, saveConversation } from './conversation';
import { isCurrentDocument, listHistory, loadFromHistory, refreshDocumentUrl } from './history';
import { Budget, fetchBudget, onUsage } from '../llm/usage';
import { eligibleModels, fetchServerConfig, ServerConfig } from './serverConfig';
import { fetchLibrary, LibrarySummary } from './library';
import type { LLMModel } from '../llm/client';
import { loadTemplate, TemplateState } from '../office/templateLoader';
import { finalize } from '../template/classify';
import { saveProfile } from '../template/cache';
import { reviewProfile } from '../template/review';
import { RoleId, TemplateProfile } from '../template/profile';
import { PLAN_MARKER, systemPrompt } from '../prompts/system';
import { generatePlan } from '../planner/generate';
import { PlanDoc, planToText } from '../planner/plan';
import { transcriptOf } from '../planner/generate';
import { buildPresentation, BuildProgress, deleteSlides, existingSlides, goToSlide, slim } from '../render/build';
import { croppedBase64, Photo, trackUse } from '../images/search';
import { placePhoto } from '../images/insert';
import { charterHealth } from '../template/health';
import { actionLabel, actionRunning, ActionResult, readSelectedSlide, runSlideAction, SelectedSlide, selectSlideAt, slideIndexOfPlanSlide, slideMention, SlideAction, undoAction, watchSelection } from '../edit/slides';
import { applySlideUpdate, planHasSlide, planImpact } from '../edit/impact';
import { checkPresentation, fixFonts } from '../edit/check';
import { connectorLogin, connectorLogout, listUserConnectors, UserConnector } from '../connectors/client';
import { connectorToolkit, toolDataOf, ToolUse } from '../connectors/tools';

/** Dernier plan de la conversation (celui qui est modifiable). */
export function latestPlanId(messages: Message[]): string | undefined {
  for (let i = messages.length - 1; i >= 0; i--) if (messages[i].plan) return messages[i].id;
  return undefined;
}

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
        : m.content + toolDataOf(m.tools),
      attachments: m.role === 'user' ? fullAttachments(m) : undefined,
    }));
}

export type View = 'chat' | 'settings' | 'diagnostics' | 'charter' | 'history' | 'admin';

interface Store {
  view: View;
  setView: (v: View) => void;
  settings: LLMSettings;
  configured: boolean;
  updateSettings: (s: LLMSettings) => void;
  conversation: Conversation;
  busy: boolean;
  send: (text: string, attachments?: Attachment[]) => Promise<void>;
  stop: () => void;
  retry: () => Promise<void>;
  newConversation: () => void;
  /** Reprend une conversation de l'historique (la conversation en cours y reste) */
  openConversation: (id: string) => void;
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
  /** Création des diapositives en cours (carte concernée et avancement) */
  building: { messageId: string; progress: BuildProgress } | null;
  /** Pourquoi la création est impossible (sinon `null`) */
  buildBlocker: string | null;
  /** replace : la nouvelle série prend la place de la précédente (si elle existe encore) */
  createSlides: (messageId: string, mode?: 'replace' | 'append') => Promise<void>;
  /** Diapositives encore présentes de la dernière série créée pour ce plan */
  builtSlides: (messageId: string) => Promise<string[]>;
  deleteBuilt: (messageId: string) => Promise<void>;
  goToSlide: (slideId: string) => Promise<boolean>;
  /** Remplace la photo d'une zone d'image créée */
  replacePhoto: (messageId: string, index: number, photo: Photo) => Promise<void>;
  /** Configuration publiée par le serveur (modèles autorisés) ; null s'il est injoignable */
  serverConfig: ServerConfig | null | undefined;
  /** Bibliothèque publiée par le serveur (modèles de diapositive, visuels) ; null s'il est injoignable */
  library: LibrarySummary | null | undefined;
  /** Modèles proposés : ceux de la clé ∩ ceux autorisés (null tant que la liste n'est pas lue) */
  models: LLMModel[] | null;
  /** Aucun modèle utilisable : message court, l'envoi est bloqué */
  modelBlocker: string | null;
  /** Budget de la clé LiteLLM (null : pas de plafond ; undefined : inconnu) */
  budget: Budget | null | undefined;
  /** Diapositive sélectionnée dans PowerPoint (actions du Lot 2) */
  selected: SelectedSlide | null;
  /** Action en cours ou dernier résultat sur la diapositive sélectionnée */
  slideTask: SlideTask | null;
  slideAction: (action: SlideAction, target?: SelectedSlide) => Promise<boolean>;
  undoSlideAction: () => Promise<void>;
  dismissSlideTask: () => void;
  /** Vérifie la conformité de la présentation (carte dans la conversation) */
  checkDeck: () => Promise<void>;
  /** Applique la police de la charte aux textes signalés, puis revérifie */
  fixCheckFonts: (messageId: string) => Promise<void>;
  /** Connecteurs proposés par l'administration (null : serveur injoignable ; undefined : en lecture) */
  connectors: UserConnector[] | null | undefined;
  refreshConnectors: () => Promise<void>;
  /** Connexion de l'utilisateur (fenêtre de l'éditeur) ; renvoie un message d'erreur ou null */
  loginConnector: (id: string) => Promise<string | null>;
  logoutConnector: (id: string) => Promise<void>;
  /** Utiliser ou non un connecteur dans les conversations */
  toggleConnector: (id: string) => void;
}

export interface SlideTask {
  running: boolean;
  label: string;
  slideId?: string;
  error?: string;
  note?: string;
  undo?: { base64: string; index: number };
}

const Ctx = createContext<Store | null>(null);

/** Nombre de messages récents envoyés au modèle (contexte). */
const CONTEXT_MESSAGES = 30;

export function StoreProvider({ children }: { children: ReactNode }) {
  const [settings, setSettings] = useState<LLMSettings>(loadSettings);
  const configured = isConfigured(settings);
  const [view, setView] = useState<View>(() => (location.hash.startsWith('#admin') ? 'admin' : isConfigured(loadSettings()) ? 'chat' : 'settings'));
  const [conversation, setConversation] = useState<Conversation>(loadConversation);
  const [busy, setBusy] = useState(false);
  const [connectors, setConnectors] = useState<UserConnector[] | null | undefined>(undefined);
  const [template, setTemplate] = useState<TemplateState>({ status: 'loading' });
  const [reviewing, setReviewing] = useState(false);
  const [building, setBuilding] = useState<Store['building']>(null);
  /** Création directe : plan à créer dès qu'il est prêt */
  const [pendingBuild, setPendingBuild] = useState<string | null>(null);
  const [selected, setSelected] = useState<SelectedSlide | null>(null);
  const [budget, setBudget] = useState<Budget | null | undefined>(undefined);
  const [serverConfig, setServerConfig] = useState<ServerConfig | null | undefined>(undefined);
  const [library, setLibrary] = useState<LibrarySummary | null | undefined>(undefined);
  const [userModels, setUserModels] = useState<LLMModel[] | null>(null);

  // Configuration du serveur (modèles autorisés) : au démarrage puis toutes les 5 minutes
  useEffect(() => {
    const load = () => {
      fetchServerConfig().then(setServerConfig);
      fetchLibrary().then(setLibrary);
    };
    load();
    const every = window.setInterval(load, 5 * 60000);
    return () => window.clearInterval(every);
  }, []);
  // Modèles de la clé de l'utilisateur
  useEffect(() => {
    if (!isConfigured(settings)) return setUserModels(null);
    LLMClient.listModels(settings.endpoint, settings.apiKey)
      .then(setUserModels)
      .catch(() => setUserModels(null));
  }, [settings.endpoint, settings.apiKey]); // eslint-disable-line react-hooks/exhaustive-deps
  const models = useMemo(() => (userModels && serverConfig !== undefined ? eligibleModels(userModels, serverConfig) : null), [userModels, serverConfig]);
  const modelBlocker = models && !models.length ? "Aucun modèle de votre clé n'est autorisé pour PowerPoint. Demandez à l'administrateur InexIA d'en ouvrir un." : null;
  // Modèle choisi devenu non autorisé : bascule sur le modèle par défaut (ou le premier autorisé)
  useEffect(() => {
    if (!models?.length || models.some((m) => m.id === settings.model)) return;
    const preferred = serverConfig?.models.default && models.some((m) => m.id === serverConfig.models.default) ? serverConfig.models.default : models[0].id;
    updateSettings({ ...settings, model: preferred });
  }, [models]); // eslint-disable-line react-hooks/exhaustive-deps

  // Budget de la clé : au démarrage, après chaque appel (regroupés) et toutes les 5 minutes
  const budgetTimer = useRef<number>();
  const refreshBudget = useCallback(() => {
    if (!isConfigured(settings)) return setBudget(undefined);
    fetchBudget(settings)
      .then(setBudget)
      .catch(() => setBudget(undefined));
  }, [settings]);
  useEffect(() => {
    refreshBudget();
    const every = window.setInterval(refreshBudget, 5 * 60000);
    return () => window.clearInterval(every);
  }, [refreshBudget]);
  // Coût de chaque appel ajouté à la conversation en cours
  useEffect(
    () =>
      onUsage((cost) => {
        setConversation((c) => ({ ...c, cost: (c.cost ?? 0) + cost }));
        window.clearTimeout(budgetTimer.current);
        budgetTimer.current = window.setTimeout(refreshBudget, 4000);
      }),
    [refreshBudget]
  );
  const [slideTask, setSlideTask] = useState<SlideTask | null>(null);
  const abortRef = useRef<AbortController | null>(null);
  const slideEditRef = useRef<((index: number, request: string, content: string) => Promise<void>) | null>(null);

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
          attachments: conversationAttachments(history),
          signal: controller.signal,
          onSources: (sources) => patchMessage(card.id, { sources }),
        });
        patchMessage(card.id, { plan, content: plan.notes, status: 'done' });
        if (settings.directBuild) setPendingBuild(card.id);
      } catch (e) {
        patchMessage(card.id, controller.signal.aborted ? { status: 'stopped' } : { status: 'error', error: e instanceof Error ? e.message : String(e) });
      } finally {
        abortRef.current = null;
        setBusy(false);
      }
    },
    [settings, profile]
  );

  const markLoggedOut = useCallback((id: string) => setConnectors((cs) => cs?.map((c) => (c.id === id ? { ...c, connected: false } : c))), []);

  /**
   * Outils des connecteurs pour une rédaction hors conversation (modification de diapositive) ;
   * chaque consultation est notée dans `uses`.
   */
  const slideTools = useCallback(
    async (uses: ToolUse[], signal?: AbortSignal): Promise<ConnectorTools | undefined> => {
      const active = (connectors ?? []).filter((c) => !settings.connectorsOff.includes(c.id));
      const kit = await connectorToolkit(active, markLoggedOut).catch(() => null);
      if (!kit) return undefined;
      return {
        specs: kit.specs,
        prompt: kit.prompt,
        onToolCall: async (call) => {
          uses.push(kit.describe(call));
          const r = await kit.run(call, signal);
          uses[uses.findIndex((u) => u.id === call.id)] = r.use;
          return r.output;
        },
      };
    },
    [connectors, settings.connectorsOff, markLoggedOut]
  );
  /** Dernière action sur une diapositive : résultat, consultations, conversation du plan concerné */
  const lastSlideResult = useRef<{ r: ActionResult; uses: ToolUse[]; hostId?: string } | null>(null);

  /** Lance la réponse de l'assistant à partir de l'historique donné. */
  const respond = useCallback(
    async (history: Message[]) => {
      const client = new LLMClient(settings);
      const answer: Message = { id: newId(), role: 'assistant', content: '', createdAt: new Date().toISOString(), status: 'streaming', model: settings.model };
      setConversation((c) => ({ ...c, updatedAt: answer.createdAt, messages: [...history, answer] }));
      setBusy(true);
      let searching = false;
      const controller = new AbortController();
      abortRef.current = controller;

      // Connecteurs de l'utilisateur : outils proposés au modèle, appelés via le serveur InexIA
      const active = (connectors ?? []).filter((c) => !settings.connectorsOff.includes(c.id));
      const kit = await connectorToolkit(active, markLoggedOut).catch(() => null);
      const uses: ToolUse[] = [];
      const setUses = () => patchMessage(answer.id, { tools: uses.slice() });

      const system = systemPrompt(template) + (kit?.prompt ? `\n\n${kit.prompt}` : '');
      const messages: ChatMessage[] = [{ role: 'system', content: system }, ...toChatMessages(history)];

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
          {
            signal: controller.signal,
            webSearch: settings.webSearch,
            onStatus: (st) => {
              if ((st === 'searching') !== searching) {
                searching = st === 'searching';
                patchMessage(answer.id, { searching });
              }
            },
            onSources: (sources) => patchMessage(answer.id, { sources }),
            ...(kit?.specs.length
              ? {
                  tools: kit.specs,
                  onToolCall: async (call) => {
                    uses.push(kit.describe(call));
                    setUses();
                    const r = await kit.run(call, controller.signal);
                    uses[uses.findIndex((u) => u.id === call.id)] = r.use;
                    setUses();
                    return r.output;
                  },
                }
              : {}),
          }
        );
        wantsPlan = !controller.signal.aborted && full.includes(PLAN_MARKER);
        patchMessage(answer.id, { content: full.replace(PLAN_MARKER, '').trim(), status: controller.signal.aborted ? 'stopped' : 'done', searching: false });
      } catch (e) {
        patchMessage(answer.id, { status: 'error', searching: false, error: e instanceof Error ? e.message : String(e) });
      } finally {
        abortRef.current = null;
        setBusy(false);
      }
      if (wantsPlan) await runPlan([...history, { ...answer, content: full.replace(PLAN_MARKER, '').trim(), status: 'done' }]);
    },
    [settings, template, runPlan, connectors, markLoggedOut]
  );

  const regeneratePlan = useCallback(async () => {
    if (busy || !configured) return;
    await runPlan(conversation.messages);
  }, [busy, configured, conversation.messages, runPlan]);

  const updatePlan = useCallback((messageId: string, plan: PlanDoc) => patchMessage(messageId, { plan }), []);

  const buildBlocker = !configured
    ? 'Configurez le modèle dans les Réglages'
    : template.status === 'loading'
      ? 'Lecture du masque en cours'
      : template.status !== 'ready' || template.source !== 'document'
        ? 'Disponible dans PowerPoint uniquement'
        : charterHealth(template.profile, true).level === 'blocking'
          ? 'Charte inutilisable : voir l\'écran Charte'
          : null;

  const replacePhoto = useCallback(
    async (messageId: string, index: number, photo: Photo) => {
      const target = conversation.messages.find((m) => m.id === messageId)?.built?.images?.[index];
      if (!target) return;
      let shapeId: string;
      try {
        shapeId = await placePhoto(target, await croppedBase64(photo, target.ratio), photo);
      } catch (e) {
        const msg = e instanceof Error ? e.message : String(e);
        throw new Error(/ItemNotFound|introuvable/i.test(msg) ? 'Diapositive introuvable : a-t-elle été supprimée ?' : msg);
      }
      trackUse(photo, settings);
      patchMessage(messageId, (m) => ({
        built: m.built && { ...m.built, images: m.built.images?.map((x, i) => (i === index ? { ...x, shapeId, photo: slim(photo) } : x)) },
      }));
    },
    [conversation.messages, settings]
  );

  const builtSlides = useCallback(
    async (messageId: string) => {
      const ids = conversation.messages.find((m) => m.id === messageId)?.built?.slideIds ?? [];
      return template.status === 'ready' && template.source === 'document' ? existingSlides(ids).catch(() => []) : [];
    },
    [conversation.messages, template]
  );

  const deleteBuilt = useCallback(
    async (messageId: string) => {
      const ids = conversation.messages.find((m) => m.id === messageId)?.built?.slideIds ?? [];
      await deleteSlides(ids);
      patchMessage(messageId, { built: undefined });
    },
    [conversation.messages]
  );

  const createSlides = useCallback(
    async (messageId: string, mode: 'replace' | 'append' = 'replace') => {
      const msg = conversation.messages.find((m) => m.id === messageId);
      if (!msg?.plan || busy || buildBlocker || template.status !== 'ready') return;
      const replace = mode === 'replace' ? msg.built?.slideIds ?? [] : [];
      const controller = new AbortController();
      abortRef.current = controller;
      setBusy(true);
      const plan = msg.plan;
      const at = new Date().toISOString();
      setBuilding({ messageId, progress: { phase: 'writing', built: 0, total: 0, written: 0, toWrite: 0 } });
      try {
        const r = await buildPresentation({
          plan,
          profile: template.profile,
          settings,
          brief: transcriptOf(conversation.messages).slice(-6000),
          attachments: conversationAttachments(conversation.messages),
          signal: controller.signal,
          replace,
          onProgress: (progress) => setBuilding({ messageId, progress }),
        });
        const it = r.interrupted;
        patchMessage(messageId, {
          built: {
            at,
            revision: plan.revision,
            created: r.created,
            ms: r.ms,
            todo: r.todo,
            failed: it?.error ? [{ title: 'Création interrompue', error: it.error }, ...r.failed] : r.failed,
            images: r.images,
            sources: r.sources,
            slideIds: r.slideIds,
            interrupted: !!it,
            stopped: it?.stopped,
          },
        });
      } catch (e) {
        // Erreur avant la première diapositive (masque, réglages…)
        patchMessage(messageId, {
          built: { at, revision: plan.revision, created: 0, ms: 0, todo: [], failed: [{ title: 'Création impossible', error: e instanceof Error ? e.message : String(e) }], stopped: controller.signal.aborted },
        });
      } finally {
        abortRef.current = null;
        setBuilding(null);
        setBusy(false);
      }
    },
    [conversation.messages, busy, buildBlocker, template, settings]
  );

  useEffect(() => {
    if (!pendingBuild || busy) return;
    setPendingBuild(null);
    if (!buildBlocker) createSlides(pendingBuild, 'append');
  }, [pendingBuild, busy, buildBlocker, createSlides]);

  const send = useCallback(
    async (text: string, attachments?: Attachment[]) => {
      const files = attachments?.length ? attachments : undefined;
      const content = text.trim() || (files ? 'Voici les fichiers joints.' : '');
      if (!content || busy) return;
      // « @diapo5 … » : modification de cette diapositive, sans repasser par le plan
      const mention = slideMention(content);
      if (mention && slideEditRef.current) {
        await slideEditRef.current(mention.index, mention.request, content);
        return;
      }
      files?.forEach(rememberAttachment);
      if (!configured) {
        setView('settings');
        return;
      }
      const userMsg: Message = { id: newId(), role: 'user', content, createdAt: new Date().toISOString(), status: 'done', attachments: files };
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
    // Demande « @diapo » : la modification est refaite
    const mention = slideMention(msgs[lastUser].content);
    if (mention && slideEditRef.current) {
      setConversation((c) => ({ ...c, messages: c.messages.slice(0, lastUser) }));
      return slideEditRef.current(mention.index, mention.request, msgs[lastUser].content);
    }
    await respond(msgs.slice(0, lastUser + 1));
  }, [busy, conversation.messages, respond, runPlan]);

  const stop = useCallback(() => abortRef.current?.abort(), []);

  const newConversation = useCallback(() => {
    abortRef.current?.abort();
    setConversation(emptyConversation());
  }, []);

  // Adresse du fichier : lue au démarrage, toutes les 5 s et au retour dans le volet (elle
  // apparaît ou change à l'enregistrement ; document.url, lui, reste figé)
  useEffect(() => {
    const refresh = () => void refreshDocumentUrl();
    refresh();
    const every = window.setInterval(refresh, 5000);
    window.addEventListener('focus', refresh);
    document.addEventListener('visibilitychange', refresh);
    return () => {
      window.clearInterval(every);
      window.removeEventListener('focus', refresh);
      document.removeEventListener('visibilitychange', refresh);
    };
  }, []);
  const openConversation = useCallback(
    (id: string) => {
      if (busy) return;
      const c = loadFromHistory(id);
      if (!c) return;
      // Repérer le document d'origine avant d'enregistrer la conversation ici
      const entry = listHistory().find((e) => e.id === id);
      const elsewhere = entry && (entry.docId || entry.docUrl) && !isCurrentDocument(entry) ? entry : null;
      if (conversation.messages.length) saveConversation(conversation);
      // Conversation d'un autre document : on en reprend une copie, l'originale reste liée à son fichier
      setConversation(elsewhere ? { ...resumed(c), id: newId() } : resumed(c));
      setView('chat');
    },
    [busy, conversation]
  );

  // Diapositive sélectionnée : suivie dans PowerPoint uniquement
  const inDocument = template.status === 'ready' && template.source === 'document';
  const refreshSelection = useCallback(() => {
    readSelectedSlide()
      .then((s) => setSelected(s ?? null))
      .catch(() => setSelected(null));
  }, []);
  useEffect(() => {
    if (!inDocument) return;
    refreshSelection();
    return watchSelection(refreshSelection);
  }, [inDocument, refreshSelection]);

  const current = selected;
  const slideAction = useCallback(
    async (action: SlideAction, target?: SelectedSlide) => {
      const selected = target ?? current;
      if (!selected || busy || template.status !== 'ready' || !configured) return false;
      const controller = new AbortController();
      abortRef.current = controller;
      setBusy(true);
      setSlideTask({ running: true, label: actionRunning(action), slideId: selected.id });
      let ok = false;
      lastSlideResult.current = null;
      try {
        const host = conversation.messages.find((m) => m.plan?.sections.some((s) => s.slides.some((x) => x.id === selected.planSlideId)));
        // Modification ou nouvelle rédaction : l'IA peut consulter les connecteurs
        const uses: ToolUse[] = [];
        const tools = action.type === 'instruct' || action.type === 'regenerate' ? await slideTools(uses, controller.signal) : undefined;
        const r = await runSlideAction(selected, action, {
          settings,
          profile: template.profile,
          plan: host?.plan,
          brief: transcriptOf(conversation.messages).slice(-12000),
          attachments: conversationAttachments(conversation.messages),
          signal: controller.signal,
          tools,
        });
        // Le plan suit la diapositive (titre, message, modèle, contenu)
        const upd = r.updated;
        if (upd && host?.plan && planHasSlide(host.plan, upd.planSlideId)) patchMessage(host.id, (m) => (m.plan ? { plan: applySlideUpdate(m.plan, upd) } : {}));
        lastSlideResult.current = { r, uses, hostId: host?.plan ? host.id : undefined };
        setSlideTask({ running: false, label: actionLabel(action), slideId: r.slideId, undo: r.undo, note: r.note });
        ok = true;
      } catch (e) {
        const stopped = controller.signal.aborted;
        setSlideTask({ running: false, label: stopped ? 'Action arrêtée' : 'Action impossible', error: stopped ? undefined : e instanceof Error ? e.message : String(e) });
      } finally {
        abortRef.current = null;
        setBusy(false);
        refreshSelection();
      }
      return ok;
    },
    [current, busy, template, configured, conversation.messages, settings, refreshSelection, slideTools]
  );

  // Modification d'une diapositive demandée dans la conversation (« @diapo5 … »)
  const editSlideFromChat = useCallback(
    async (index: number, request: string, content: string) => {
      const note = (text: string, error?: boolean): Message => ({ id: newId(), role: 'assistant', content: error ? '' : text, error: error ? text : undefined, createdAt: new Date().toISOString(), status: error ? 'error' : 'done' });
      const userMsg: Message = { id: newId(), role: 'user', content, createdAt: new Date().toISOString(), status: 'done' };
      const add = (...m: Message[]) => setConversation((c) => ({ ...c, messages: [...c.messages, ...m] }));
      if (!inDocument) return add(userMsg, note('La modification d\'une diapositive se fait dans PowerPoint, avec la présentation ouverte.', true));
      if (!request) return add(userMsg, note(`Que faut-il changer sur la diapositive ${index} ? Écrivez la demande après la mention, par exemple « @diapo${index} ajoute un chiffre sur le coût ».`, true));
      const target = await selectSlideAt(index).catch(() => undefined);
      if (!target) return add(userMsg, note(`La présentation n'a pas de diapositive ${index}.`, true));
      add(userMsg);
      const ok = await slideAction({ type: 'instruct', text: request }, target);
      const res = lastSlideResult.current;
      const host = res?.hostId ? conversation.messages.find((m) => m.id === res.hostId) : undefined;
      const upd = res?.r.updated;
      const followsPlan = ok && !!upd && !!host?.plan && planHasSlide(host.plan, upd.planSlideId);
      const done = note(
        ok
          ? `Diapositive ${index} modifiée${followsPlan ? ', plan mis à jour' : ''} (bouton « Annuler » sous la conversation pour revenir en arrière).`
          : `La diapositive ${index} n'a pas pu être modifiée : voir le message sous la conversation.`,
        !ok
      );
      add(res?.uses.length ? { ...done, tools: res.uses } : done);
      if (!followsPlan || !upd || !host?.plan || !profile) return;

      // Cohérence : autres diapositives du plan touchées par la modification, mises à jour une à une
      let plan = applySlideUpdate(host.plan, upd);
      const id = newId();
      const lines: string[] = [];
      const allUses: ToolUse[] = [];
      const show = (status: Message['status'], text: string) => patchMessage(id, { status, content: [text, ...lines].filter(Boolean).join('\n'), tools: allUses.length ? allUses.slice() : undefined });
      setConversation((c) => ({ ...c, messages: [...c.messages, { id, role: 'assistant', content: 'Recherche de l\'impact sur le reste du plan…', createdAt: new Date().toISOString(), status: 'streaming' }] }));
      const controller = new AbortController();
      abortRef.current = controller;
      setBusy(true);
      try {
        const impacts = await planImpact({ settings, plan, update: upd, request, signal: controller.signal });
        if (!impacts.length) {
          show('done', 'Aucune autre diapositive du plan n\'est concernée par cette modification.');
          return;
        }
        const head = `${impacts.length} autre${impacts.length > 1 ? 's' : ''} diapositive${impacts.length > 1 ? 's' : ''} concernée${impacts.length > 1 ? 's' : ''} :`;
        for (const [k, imp] of impacts.entries()) {
          if (controller.signal.aborted) break;
          show('streaming', `${head} mise à jour ${k + 1}/${impacts.length}…`);
          const at = await slideIndexOfPlanSlide(imp.planSlideId, target.buildId).catch(() => undefined);
          const sel = at ? await selectSlideAt(at).catch(() => undefined) : undefined;
          if (!sel?.inexia) {
            lines.push(`- « ${imp.title} » : ${imp.reason} — diapositive introuvable dans la présentation, à revoir à la main.`);
            continue;
          }
          try {
            const uses: ToolUse[] = [];
            const tools = await slideTools(uses, controller.signal);
            const r = await runSlideAction(sel, { type: 'instruct', text: imp.instruction }, {
              settings,
              profile: profile,
              plan,
              brief: transcriptOf(conversation.messages).slice(-12000),
              attachments: conversationAttachments(conversation.messages),
              signal: controller.signal,
              tools,
            });
            allUses.push(...uses);
            if (r.updated) {
              const u = r.updated;
              plan = applySlideUpdate(plan, u);
              patchMessage(host.id, (m) => (m.plan ? { plan: applySlideUpdate(m.plan, u) } : {}));
            }
            lines.push(`- Diapositive ${sel.index} « ${imp.title} » : ${imp.reason} — mise à jour.`);
          } catch (e) {
            if (controller.signal.aborted) break;
            lines.push(`- Diapositive ${sel.index} « ${imp.title} » : ${imp.reason} — échec (${e instanceof Error ? e.message : String(e)}).`);
          }
        }
        show(controller.signal.aborted ? 'stopped' : 'done', controller.signal.aborted ? `${head} mise à jour arrêtée.` : `${head}`);
      } catch (e) {
        if (controller.signal.aborted) show('stopped', 'Recherche de l\'impact arrêtée.');
        else patchMessage(id, { status: 'error', content: '', error: `Impact sur le plan non vérifié : ${e instanceof Error ? e.message : String(e)}` });
      } finally {
        abortRef.current = null;
        setBusy(false);
        // Retour sur la diapositive modifiée par l'utilisateur
        await selectSlideAt(index).catch(() => undefined);
        refreshSelection();
      }
    },
    [inDocument, slideAction, conversation.messages, profile, settings, slideTools, refreshSelection]
  );
  useEffect(() => {
    slideEditRef.current = editSlideFromChat;
  }, [editSlideFromChat]);

  const undoSlideAction = useCallback(async () => {
    if (!slideTask?.undo || !slideTask.slideId || busy) return;
    try {
      await undoAction(slideTask.slideId, slideTask.undo);
      setSlideTask({ running: false, label: 'Diapositive d\'origine rétablie' });
    } catch (e) {
      setSlideTask({ running: false, label: 'Annulation impossible', error: e instanceof Error ? e.message : String(e) });
    }
    refreshSelection();
  }, [slideTask, busy, refreshSelection]);

  const dismissSlideTask = useCallback(() => setSlideTask(null), []);

  const checkDeck = useCallback(async () => {
    if (busy || template.status !== 'ready' || template.source !== 'document') return;
    setBusy(true);
    const id = newId();
    const msg: Message = { id, role: 'assistant', kind: 'check', content: '', createdAt: new Date().toISOString(), status: 'streaming' };
    setConversation((c) => ({ ...c, updatedAt: msg.createdAt, messages: [...c.messages, msg] }));
    try {
      const check = await checkPresentation(template.profile);
      patchMessage(id, { check, status: 'done' });
    } catch (e) {
      patchMessage(id, { status: 'error', error: e instanceof Error ? e.message : String(e) });
    } finally {
      setBusy(false);
    }
  }, [busy, template]);

  const fixCheckFonts = useCallback(
    async (messageId: string) => {
      const report = conversation.messages.find((m) => m.id === messageId)?.check;
      if (!report || busy || template.status !== 'ready') return;
      setBusy(true);
      patchMessage(messageId, { status: 'streaming' });
      try {
        await fixFonts(report);
        patchMessage(messageId, { check: await checkPresentation(template.profile), status: 'done' });
      } catch (e) {
        patchMessage(messageId, { status: 'error', error: e instanceof Error ? e.message : String(e) });
      } finally {
        setBusy(false);
      }
    },
    [conversation.messages, busy, template]
  );

  const refreshConnectors = useCallback(async () => {
    try {
      setConnectors(await listUserConnectors());
    } catch {
      setConnectors(null);
    }
  }, []);
  useEffect(() => {
    refreshConnectors();
  }, [refreshConnectors]);
  const loginConnector = useCallback(
    async (id: string) => {
      try {
        await connectorLogin(id);
        await refreshConnectors();
        return null;
      } catch (e) {
        await refreshConnectors();
        return e instanceof Error ? e.message : String(e);
      }
    },
    [refreshConnectors]
  );
  const logoutConnector = useCallback(
    async (id: string) => {
      await connectorLogout(id).catch(() => undefined);
      await refreshConnectors();
    },
    [refreshConnectors]
  );
  const toggleConnector = useCallback(
    (id: string) => {
      const off = settings.connectorsOff.includes(id) ? settings.connectorsOff.filter((x) => x !== id) : [...settings.connectorsOff, id];
      updateSettings({ ...settings, connectorsOff: off });
    },
    [settings, updateSettings]
  );

  const value = useMemo<Store>(
    () => ({ view, setView, settings, configured, updateSettings, conversation, busy, send, stop, retry, newConversation, openConversation, serverConfig, library, models, modelBlocker, budget, template, refreshTemplate, setRoleOverride, reviewTemplate, reviewing, regeneratePlan, updatePlan, building, buildBlocker, createSlides, builtSlides, deleteBuilt, goToSlide, replacePhoto, selected, slideTask, slideAction, undoSlideAction, dismissSlideTask, checkDeck, fixCheckFonts, connectors, refreshConnectors, loginConnector, logoutConnector, toggleConnector }),
    [view, settings, configured, updateSettings, conversation, busy, send, stop, retry, newConversation, openConversation, serverConfig, library, models, modelBlocker, budget, template, refreshTemplate, setRoleOverride, reviewTemplate, reviewing, regeneratePlan, updatePlan, building, buildBlocker, createSlides, builtSlides, deleteBuilt, replacePhoto, selected, slideTask, slideAction, undoSlideAction, dismissSlideTask, checkDeck, fixCheckFonts, connectors, refreshConnectors, loginConnector, logoutConnector, toggleConnector]
  );

  return <Ctx.Provider value={value}>{children}</Ctx.Provider>;
}

export function useStore(): Store {
  const s = useContext(Ctx);
  if (!s) throw new Error('useStore hors de StoreProvider');
  return s;
}
