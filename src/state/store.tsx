import { createContext, ReactNode, useCallback, useContext, useEffect, useMemo, useRef, useState } from 'react';
import { LLMClient, ChatMessage, ConnectorTools, lastThought, LLMProgress, progressLine } from '../llm/client';
import { Attachment, recallAttachment, rememberAttachment } from '../llm/attachments';
import { LLMSettings, loadSettings, saveSettings, isConfigured } from './settings';
import { Conversation, Message, emptyConversation, loadConversation, newId, resumed, saveConversation } from './conversation';
import { isCurrentDocument, listHistory, loadFromHistory, refreshDocumentUrl } from './history';
import { Budget, fetchBudget, onUsage } from '../llm/usage';
import { eligibleModels, fetchServerConfig, reviewModel, ServerConfig } from './serverConfig';
import { fetchLibrary, LibrarySummary } from './library';
import type { LLMModel } from '../llm/client';
import { loadTemplate, TemplateState } from '../office/templateLoader';
import { finalize } from '../template/classify';
import { saveProfile } from '../template/cache';
import { reviewProfile } from '../template/review';
import { RoleId, TemplateProfile } from '../template/profile';
import { ChatAction, OpenDeck, readAnswer, systemPrompt } from '../prompts/system';
import { additionPlan, insertAddition, outlineAdditions } from '../edit/add';
import { writeSlideContent } from '../render/content';
import { buildDeck } from '../render/deck';
import { hasTodo } from '../render/compose';
import { generatePlan } from '../planner/generate';
import { PlanDoc, planToText, planSlideOf, setLocked } from '../planner/plan';
import { transcriptOf } from '../planner/generate';
import { buildPresentation, BuildProgress, deleteSlides, existingSlides, goToSlide, slim } from '../render/build';
import { croppedBase64, Photo, trackUse } from '../images/search';
import { placePhoto } from '../images/insert';
import { charterHealth } from '../template/health';
import { actionLabel, actionRunning, ActionResult, footerOf, manuallyEdited, PlanSlideUpdate, readSelectedSlide, readSlide, runSlideAction, scanManualEdits, SelectedSlide, selectedSlideIds, selectSlides, selectSlideAt, slideFingerprint, slideIndexOfPlanSlide, slideMaterial, slideMention, slideObjects, SlideAction, slideTexts, slideTitles, SlideUndo, stampedTexts, stampSlides, undoAction, watchSelection } from '../edit/slides';
import { availablePatterns, PatternId } from '../planner/catalog';
import { describeSlide, DocSlide, ignoreSlides, planWithAdded, proposeLayout, readStructure, SlideDescription, structureSignature, StructureSync, syncStructure, tagSlides } from '../edit/structure';
import { applySlideUpdate, planHasSlide, planImpact, EditLevel, EditReview, reviewManualEdit } from '../edit/impact';
import { checkPresentation, FIXABLE, fixFonts } from '../edit/check';
import { checkLayout, LayoutIssue } from '../edit/layout';
import { reviewDeck, reviewSlide } from '../edit/review';
import { fixSlide } from '../edit/layoutFix';
import { greeting, scanDeck, structuralRole, usesCharter } from '../edit/scan';
import { hasMaster, installCharter, removeStarter } from '../office/charter';
import { draftSource, outlineSources, planOf, readSource, rewriteSource, Rewritten, Source } from '../edit/convert';
import type { AnySpec } from '../render/specs';
import { connectorLogin, connectorLogout, listUserConnectors, UserConnector } from '../connectors/client';
import { fetchSkill, fetchSkills, SkillAccessError } from '../skills/client';
import { serviceChanges, serviceGaps, ServiceGap, withSkill } from '../skills/services';
import { setActiveSkill } from '../skills/active';
import { skillChatPrompt, skillPlanPrompt, skillWritePrompt } from '../skills/prompt';
import type { SkillDef, SkillSummary } from '../skills/types';
import { connectorToolkit, toolDataOf, toolResult, ToolUse } from '../connectors/tools';
import { dataToolkit, givenValue, mergeToolkits, wantedInfo } from '../data/tools';
import { addGiven, hasData, setDataScope } from '../data/session';
import { figuresText, resolveOutline, skillEvaluator } from '../skills/figures';
import { blocking, missingText, Need, readNeeds } from '../skills/needs';

/** Identifiants des diapositives, dans l'ordre de la présentation. */
const existingSlideIds = () =>
  PowerPoint.run(async (ctx) => {
    const slides = ctx.presentation.slides.load('items/id');
    await ctx.sync();
    return slides.items.map((s) => s.id);
  });

/** Dernier plan de la conversation (celui qui est modifiable). */
/** Plan le plus récent qui contient la diapositive (les identifiants se gardent d'un plan à l'autre). */
function hostOfSlide(messages: Message[], planSlideId: string | undefined): Message | undefined {
  return [...messages].reverse().find((m) => planSlideOf(m.plan, planSlideId));
}

/** Ce que la présentation a changé dans la structure du plan (annulable). */
export interface LayoutProposal {
  slideId: string;
  loading: boolean;
  pattern?: PatternId;
  /** La diapositive porte un tableau ou un graphique : la seule mise à la charte reste possible */
  charter?: boolean;
  /** Titre proposé quand la diapositive n'en a pas */
  title?: string;
  reason?: string;
  /** Des images ou schémas ne seraient pas repris : l'accord est demandé même en Auto */
  objects?: boolean;
  error?: string;
}

export interface StructureNotice {
  hostId: string;
  planBefore: PlanDoc;
  added: StructureSync['added'];
  moved: string[];
  removed: string[];
  /** En attente d'accord : le plan n'a pas encore changé */
  pending?: boolean;
}

/** Défauts de mise en page apparus sur une diapositive modifiée (mesures, sans IA). */
export interface LayoutNotice {
  slideId: string;
  index: number;
  issues: LayoutIssue[];
  /** Relecture demandée (mesures et IA) : affichée même sans remarque */
  reviewed?: boolean;
  /** Déjà corrigée : ce qui reste est à voir à la main */
  fixed?: boolean;
}

/** Dernier message refermé, que l'on peut rouvrir depuis la carte de la diapositive. */
interface ClosedMessages {
  task?: SlideTask;
  structure?: StructureNotice;
  layout?: LayoutNotice;
  manual?: ManualEdit[];
}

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

/** Tout ce qui a été dit, joint, consulté ou calculé : sert à repérer un chiffre sans origine. */
function factsOf(messages: Message[], skill?: SkillDef): string {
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
function localTools(messages: Message[], skill: SkillDef | undefined, connected = false) {
  const slides = skill?.outline.sections.flatMap((s) => s.slides) ?? [];
  return dataToolkit({
    figures: skill?.figures ?? [],
    wanted: wantedInfo(skill?.figures ?? [], slides.flatMap((x) => [x.data, x.message, x.title, x.condition])),
    calc: connected || !!skill?.figures.length || hasData(),
    source: () => factsOf(messages),
  });
}
/** Mêmes outils pour une rédaction hors conversation (plan, diapositives). */
function writerTools(messages: Message[], skill: SkillDef | undefined): ConnectorTools | undefined {
  const kit = hasData() ? localTools(messages, skill) : null;
  return kit ? { specs: kit.specs, prompt: kit.prompt, onToolCall: async (call) => (await kit.run(call)).output } : undefined;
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
  /** Réglages de l'utilisateur, seuls enregistrés */
  settings: LLMSettings;
  /** Réglages appliqués : ceux de l'utilisateur, sauf ce que le Skill impose le temps de son utilisation */
  live: LLMSettings;
  /** Ce que le Skill change, et les connecteurs qu'il demande sans que l'utilisateur puisse s'en servir */
  services: { on: string[]; off: string[]; gaps: ServiceGap[] };
  /** Relit les droits de l'utilisateur : connecteurs proposés et Skill */
  recheckAccess: () => Promise<void>;
  configured: boolean;
  /** Skills publiés (null : serveur injoignable ; undefined : en lecture) */
  skills: SkillSummary[] | null | undefined;
  refreshSkills: () => Promise<void>;
  /** Skill de la conversation ; `error` : il n'est plus proposé, ou serveur injoignable */
  skill: { ref: NonNullable<Conversation['skill']>; def?: SkillDef; error?: string } | null;
  pickSkill: (s: Pick<SkillSummary, 'id' | 'name' | 'code' | 'enabled'> | null) => void;
  /** Continue sans ces données du Skill (identifiants) et prépare le plan */
  goWithout: (ids: string[]) => Promise<void>;
  /** Valeurs saisies à la place d'une donnée absente, puis plan ou suite de la lecture */
  giveValues: (values: { label: string; value: string }[]) => Promise<void>;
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
  /** Diapositives sélectionnées ensemble (deux ou plus) */
  multi: SelectedSlide[] | null;
  /** Même action sur plusieurs diapositives ; « convert » : reprise dans les modèles InexIA */
  batchAction: (type: BatchType, targets: SelectedSlide[], text?: string) => Promise<boolean>;
  /** Réponse à l'accueil : reprendre le document, ou non */
  /** Sans message d'accueil (null) : reprise demandée par le bouton de la conversation */
  answerWelcome: (messageId: string | null, yes: boolean) => Promise<void>;
  undoSlideAction: () => Promise<void>;
  dismissSlideTask: () => void;
  /** Relit la présentation : conformité et mesures, puis regard de l'IA (carte dans la conversation) */
  checkDeck: (only?: string[]) => Promise<void>;
  /** Relit la diapositive sélectionnée : mesures et regard de l'IA sur son image */
  reviewSelected: () => Promise<void>;
  /** Corrige la mise en page d'une diapositive ; `messageId` : relecture de la présentation d'où vient la demande */
  fixLayout: (slideId: string, issues: LayoutIssue[], messageId?: string) => Promise<void>;
  /** Retire une carte de vérification de la conversation */
  removeCheck: (messageId: string) => void;
  /** Applique la police de la charte aux textes signalés, puis revérifie */
  fixCheckFonts: (messageId: string) => Promise<void>;
  /** Diapositives retouchées à la main, avec proposition de vérifier l'impact sur le plan */
  manualEdits: ManualEdit[];
  checkManualImpact: (slideId: string) => Promise<void>;
  dismissManualEdit: (slideId: string) => void;
  /** Relit la diapositive et la reporte dans le plan (même sans retouche détectée) */
  syncSlideToPlan: (slideId: string) => void;
  /** Reporte dans le plan une retouche jugée de forme */
  applyManualEdit: (slideId: string) => void;
  structureNotice: StructureNotice | null;
  dismissStructure: () => void;
  undoStructure: () => void;
  proposal: LayoutProposal | null;
  proposeFor: (slideId: string) => void;
  applyProposal: (charterOnly?: boolean) => void;
  layoutNotice: LayoutNotice | null;
  dismissLayout: () => void;
  closed: ClosedMessages | null;
  closeMessages: (keep?: string) => void;
  reopenMessages: () => void;
  /** Accepte le changement de structure en attente */
  applyStructure: () => void;
  autoAsk: { then?: () => void } | null;
  requestAutoApply: (then?: () => void) => void;
  cancelAutoApply: () => void;
  confirmAutoApply: () => void;
  dismissProposal: () => void;
  isLocked: (planSlideId?: string) => boolean;
  /** La diapositive figure dans un plan de la conversation */
  inPlan: (planSlideId?: string) => boolean;
  setSlideLock: (planSlideId: string, locked: boolean) => void;
  /** Remet la diapositive du plan dans son état d'avant la retouche */
  undoManualEdit: (slideId: string) => void;
  /** Avancement de la génération d'un plan (carte en préparation) */
  planProgress: { id: string; p: LLMProgress } | null;
  /** Ensembles de modifications annulables (par identifiant) */
  changes: Record<string, ChangeSet>;
  /** Annule tout l'ensemble, ou une seule de ses diapositives */
  undoChange: (id: string, entry?: number, force?: boolean) => Promise<void>;
  /** Connecteurs proposés par l'administration (null : serveur injoignable ; undefined : en lecture) */
  connectors: UserConnector[] | null | undefined;
  refreshConnectors: () => Promise<void>;
  /** Connexion de l'utilisateur (fenêtre de l'éditeur) ; renvoie un message d'erreur ou null */
  loginConnector: (id: string) => Promise<string | null>;
  logoutConnector: (id: string) => Promise<void>;
  /** Utiliser ou non un connecteur dans les conversations */
  toggleConnector: (id: string) => void;
}

export type BatchType = 'convert' | 'regenerate' | 'shorten' | 'reword' | 'instruct';

/** L'action a-t-elle un sens pour cette diapositive ? */
export const batchable = (type: BatchType, s: SelectedSlide, profile: TemplateProfile) =>
  type === 'convert' ? s.free && !structuralRole(s, profile) : type === 'regenerate' ? s.inexia : !s.inexia || !!s.spec;

export interface SlideTask {
  running: boolean;
  label: string;
  slideId?: string;
  error?: string;
  note?: string;
  undo?: SlideUndo;
  /** Annule une correction de mise en page (les formes reprennent leur place) */
  revert?: () => Promise<string>;
  /** Ensemble de modifications à annuler (avec les diapositives mises à jour par ricochet) */
  change?: string;
  /** Début de l'action (compteur de secondes) et dernière étape connue (réflexion, consultation) */
  since?: number;
  thought?: string;
}

/** Diapositive retouchée à la main, repérée par son empreinte et reportée dans le plan. */
export interface ManualEdit {
  /** Changement pas encore reporté dans le plan : attend l'accord */
  awaiting?: boolean;
  slideId: string;
  index: number;
  title: string;
  hostId: string;
  update: PlanSlideUpdate;
  buildId?: string;
  /** Plan avant la prise en compte de la retouche */
  planBefore: PlanDoc;
  /** Plan mis à jour */
  planChanged: boolean;
  /** Analyse de la retouche en cours */
  pending?: boolean;
  level?: EditLevel;
  summary?: string;
  /** Proposition de l'IA pour le plan (retouche jugée de forme : reportée sur demande) */
  review?: EditReview;
  error?: string;
}

/** Diapositive d'un ensemble de modifications annulable. */
export interface ChangeEntry {
  /** Diapositive actuelle (créée par l'action) */
  slideId: string;
  /** Diapositive d'origine et sa position */
  undo: SlideUndo;
  title: string;
  planSlideId?: string;
  /** Empreinte juste après l'action : une diapositive retouchée depuis n'est pas annulée */
  print: string | null;
  state: 'done' | 'undone' | 'kept';
  note?: string;
  /** Mise à jour par ricochet (sinon : la diapositive demandée) */
  impact?: boolean;
}
/**
 * Modification annulable d'un bloc : la diapositive demandée, celles mises à jour par ricochet et
 * le plan d'avant. En mémoire du volet seulement (copies de diapositives, données de dossiers).
 */
export interface ChangeSet {
  id: string;
  hostId?: string;
  planBefore?: PlanDoc;
  entries: ChangeEntry[];
  /** Message sous lequel les boutons d'annulation sont proposés */
  panelId?: string;
  running?: boolean;
}

const Ctx = createContext<Store | null>(null);

/** Nombre de messages récents envoyés au modèle (contexte). */
const CONTEXT_MESSAGES = 30;

export function StoreProvider({ children }: { children: ReactNode }) {
  const [userSettings, setSettings] = useState<LLMSettings>(loadSettings);
  const userRef = useRef(userSettings);
  userRef.current = userSettings;
  const configured = isConfigured(userSettings);
  const [view, setView] = useState<View>(() => (location.hash.startsWith('#admin') ? 'admin' : isConfigured(loadSettings()) ? 'chat' : 'settings'));
  const [conversation, setConversation] = useState<Conversation>(loadConversation);
  const [busy, setBusy] = useState(false);
  const [connectors, setConnectors] = useState<UserConnector[] | null | undefined>(undefined);
  const connectorsRef = useRef(connectors);
  connectorsRef.current = connectors;
  const [template, setTemplate] = useState<TemplateState>({ status: 'loading' });
  const [reviewing, setReviewing] = useState(false);
  const [building, setBuilding] = useState<Store['building']>(null);
  /** Création directe : plan à créer dès qu'il est prêt */
  const [pendingBuild, setPendingBuild] = useState<string | null>(null);
  /** Ajout ou modification décidés par l'assistant, lancés une fois sa réponse terminée */
  const [pendingAction, setPendingAction] = useState<Exclude<ChatAction, { type: 'plan' }> | null>(null);
  const [selected, setSelected] = useState<SelectedSlide | null>(null);
  const [budget, setBudget] = useState<Budget | null | undefined>(undefined);
  const [serverConfig, setServerConfig] = useState<ServerConfig | null | undefined>(undefined);
  const [library, setLibrary] = useState<LibrarySummary | null | undefined>(undefined);
  const conversationRef = useRef(conversation);
  conversationRef.current = conversation;
  const [skills, setSkills] = useState<SkillSummary[] | null | undefined>(undefined);
  const refreshSkills = useCallback(() => fetchSkills().then(setSkills, () => setSkills(null)), []);
  // Skill de la conversation : relu quand il change et avant chaque réponse (l'administrateur a pu le modifier)
  const skillRef = conversation.skill;
  const [skillDef, setSkillDef] = useState<{ id: string; def?: SkillDef; error?: string } | null>(null);
  const activeSkill = useRef<SkillDef | undefined>();
  const loadSkill = useCallback(async (ref: Conversation['skill']): Promise<SkillDef | undefined> => {
    if (!ref) {
      activeSkill.current = undefined;
      setActiveSkill(undefined);
      setSkillDef(null);
      return undefined;
    }
    if (activeSkill.current?.id !== ref.id) activeSkill.current = undefined;
    try {
      const def = await fetchSkill(ref.id, ref.code);
      activeSkill.current = def;
      setActiveSkill(def);
      setSkillDef({ id: ref.id, def });
    } catch (e) {
      // Droit retiré : le Skill ne s'applique plus. Serveur momentanément injoignable : la version déjà lue reste utilisée
      if (e instanceof SkillAccessError && e.denied) {
        activeSkill.current = undefined;
        setActiveSkill(undefined);
      }
      setSkillDef({ id: ref.id, def: activeSkill.current, error: e instanceof Error ? e.message : String(e) });
    }
    return activeSkill.current;
  }, []);
  useEffect(() => {
    void loadSkill(skillRef);
  }, [skillRef?.id, skillRef?.code, loadSkill]); // eslint-disable-line react-hooks/exhaustive-deps
  const skill = useMemo<Store['skill']>(() => (skillRef ? { ref: skillRef, def: skillDef?.id === skillRef.id ? skillDef.def : undefined, error: skillDef?.id === skillRef.id ? skillDef.error : undefined } : null), [skillRef, skillDef]);
  // Connecteurs et recherche web voulus par le Skill : jamais enregistrés dans les réglages
  const settings = useMemo(() => withSkill(userSettings, skill?.def, connectors), [userSettings, skill, connectors]);
  const services = useMemo(() => ({ ...serviceChanges(userSettings, skill?.def, connectors), gaps: serviceGaps(skill?.def, connectors) }), [userSettings, skill, connectors]);
  const pickSkill = useCallback<Store['pickSkill']>((s) => {
    const skill = s ? { id: s.id, name: s.name, ...(s.enabled ? {} : { code: s.code }) } : undefined;
    // Posé tout de suite : la demande peut partir dans la foulée (« /Skill demande »)
    conversationRef.current = { ...conversationRef.current, skill, waived: undefined };
    setConversation((c) => ({ ...c, updatedAt: new Date().toISOString(), skill, waived: undefined }));
  }, []);
  // Données des calculs : classeurs et balances de cette conversation seulement
  useEffect(() => setDataScope(conversation.id, conversationAttachments(conversation.messages)), [conversation.id, conversation.messages]);
  /** Demande de l'utilisateur donnée au rédacteur, précédée de la méthode du Skill. */
  const briefOf = useCallback((messages: Message[], max: number) => (activeSkill.current ? skillWritePrompt(activeSkill.current) : '') + transcriptOf(messages).slice(-max), []);
  const [userModels, setUserModels] = useState<LLMModel[] | null>(null);

  // Configuration du serveur (modèles autorisés) : au démarrage puis toutes les 5 minutes
  useEffect(() => {
    const load = () => {
      fetchServerConfig().then(setServerConfig);
      fetchLibrary().then(setLibrary);
      void refreshSkills();
    };
    load();
    const every = window.setInterval(load, 5 * 60000);
    return () => window.clearInterval(every);
  }, [refreshSkills]);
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
    updateSettings({ ...userSettings, model: preferred });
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
  const batchEditRef = useRef<((indexes: number[], request: string, content?: string) => Promise<void>) | null>(null);
  const slideEditRef = useRef<((index: number, request: string, content?: string) => Promise<void>) | null>(null);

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
    async (history: Message[], discarded?: PlanDoc) => {
      const card: Message = { id: newId(), role: 'assistant', kind: 'plan', content: '', createdAt: new Date().toISOString(), status: 'streaming', model: userRef.current.model };
      setConversation((c) => ({ ...c, updatedAt: card.createdAt, messages: [...history, card] }));
      setBusy(true);
      const controller = new AbortController();
      abortRef.current = controller;
      const currentId = latestPlanId(history);
      setPlanProgress(null);
      setDataScope(conversationRef.current.id, conversationAttachments(history));
      const method = activeSkill.current;
      // Skill choisi à l'instant : l'affichage n'est pas encore à jour, l'état est recalculé ici
      const settings = withSkill(userRef.current, method, connectorsRef.current);
      try {
        const trame = method && resolveOutline(method);
        const absent = missingText(needsOf(method, history, connectorsRef.current, settings.connectorsOff));
        const plan = await generatePlan({
          settings,
          profile,
          messages: history,
          current: history.find((m) => m.id === currentId)?.plan,
          discarded,
          skill: method && skillPlanPrompt(method, absent),
          outline: trame?.outline,
          mode: method?.mode,
          tools: writerTools(history, method),
          attachments: conversationAttachments(history),
          signal: controller.signal,
          onSources: (sources) => patchMessage(card.id, { sources }),
          onProgress: (p) => setPlanProgress({ id: card.id, p }),
        });
        if (trame?.dropped.length) plan.notes = `${plan.notes} Omises faute de données : ${trame.dropped.map((t) => `« ${t} »`).join(', ')}.`.trim();
        if (absent) plan.notes = `${plan.notes} Données non obtenues : ${absent}.`.trim();
        patchMessage(card.id, { plan, content: plan.notes, status: 'done' });
        if (settings.directBuild) setPendingBuild(card.id);
      } catch (e) {
        patchMessage(card.id, controller.signal.aborted ? { status: 'stopped' } : { status: 'error', error: e instanceof Error ? e.message : String(e) });
      } finally {
        abortRef.current = null;
        setPlanProgress(null);
        setBusy(false);
      }
    },
    [profile]
  );

  const markLoggedOut = useCallback((id: string) => setConnectors((cs) => cs?.map((c) => (c.id === id ? { ...c, connected: false } : c))), []);

  /**
   * Outils des connecteurs pour une rédaction hors conversation (modification de diapositive) ;
   * chaque consultation est notée dans `uses`.
   */
  const slideTools = useCallback(
    async (uses: ToolUse[], signal?: AbortSignal, onUse?: (u: ToolUse) => void): Promise<ConnectorTools | undefined> => {
      const fresh = await listUserConnectors().catch(() => connectors ?? []);
      const off = withSkill(userRef.current, activeSkill.current, fresh).connectorsOff;
      const active = fresh.filter((c) => !off.includes(c.id));
      const kit = mergeToolkits(await connectorToolkit(active, markLoggedOut).catch(() => null), localTools(conversationRef.current.messages, activeSkill.current, active.some((c) => c.connected)));
      if (!kit) return undefined;
      return {
        specs: kit.specs,
        prompt: kit.prompt,
        onToolCall: async (call) => {
          const u = kit.describe(call);
          uses.push(u);
          onUse?.(u);
          const r = await kit.run(call, signal);
          uses[uses.findIndex((u) => u.id === call.id)] = r.use;
          return r.output;
        },
      };
    },
    [connectors, markLoggedOut]
  );
  /** Dernière action sur une diapositive : résultat, consultations, conversation du plan concerné */
  const lastSlideResult = useRef<{ r: ActionResult; uses: ToolUse[]; hostId?: string; change?: string } | null>(null);

  // Modifications annulables : état (affichage) et copie à jour (actions asynchrones)
  const [planProgress, setPlanProgress] = useState<{ id: string; p: LLMProgress } | null>(null);
  const [changes, setChanges] = useState<Record<string, ChangeSet>>({});
  const changesRef = useRef(changes);
  const putChange = useCallback((id: string, f: (c: ChangeSet | undefined) => ChangeSet) => {
    const next = { ...changesRef.current, [id]: f(changesRef.current[id]) };
    changesRef.current = next;
    setChanges(next);
  }, []);
  const addEntry = useCallback(
    async (id: string, r: ActionResult, title: string, impact = false) => {
      if (!r.undo) return;
      const print = await slideFingerprint(r.slideId);
      const e: ChangeEntry = { slideId: r.slideId, undo: r.undo, title, planSlideId: r.updated?.planSlideId, print, state: 'done', impact };
      putChange(id, (c) => ({ ...(c ?? { id }), entries: [...(c?.entries ?? []), e] }));
    },
    [putChange]
  );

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

      // Connecteurs de l'utilisateur : outils proposés au modèle, appelés via le serveur InexIA.
      // Liste relue à chaque réponse (connecteur désactivé par l'admin, connexion expirée)
      const fresh = await listUserConnectors().catch(() => connectors ?? []);
      if (fresh !== connectors) setConnectors(fresh);
      const method = await loadSkill(conversationRef.current.skill);
      const live = withSkill(userRef.current, method, fresh);
      const active = fresh.filter((c) => !live.connectorsOff.includes(c.id));
      const online = await connectorToolkit(active, markLoggedOut).catch(() => null);
      const uses: ToolUse[] = [];
      const setUses = () => patchMessage(answer.id, { tools: uses.slice() });

      // Diapositives du document : l'assistant sait où ajouter et quoi modifier
      let deck: OpenDeck | undefined;
      if (template.status === 'ready' && template.source === 'document') deck = await Promise.all([slideTitles(), readSelectedSlide().catch(() => undefined)]).then(([slides, sel]) => ({ slides, selected: sel?.index })).catch(() => ({ slides: [] }));

      setDataScope(conversationRef.current.id, conversationAttachments(history));
      const kit = mergeToolkits(online, localTools(history, method, !!online?.specs.length));
      const offline = serviceGaps(method, connectors === null && !fresh.length ? null : fresh);
      const system = systemPrompt(template, deck) + (method ? `\n\n${skillChatPrompt(method, needsOf(method, history, connectors === null && !fresh.length ? null : fresh, live.connectorsOff), offline)}` : '') + (kit?.prompt ? `\n\n${kit.prompt}` : '');
      const messages: ChatMessage[] = [{ role: 'system', content: system }, ...toChatMessages(history)];

      let full = '';
      let action: ChatAction | undefined;
      let thought = '';
      try {
        await client.stream(
          messages,
          (delta) => {
            full += delta;
            // Le marqueur n'est jamais affiché, même pendant la diffusion
            patchMessage(answer.id, { content: readAnswer(full).text });
          },
          {
            signal: controller.signal,
            webSearch: live.webSearch,
            onStatus: (st) => {
              if ((st === 'searching') !== searching) {
                searching = st === 'searching';
                patchMessage(answer.id, { searching });
              }
            },
            onSources: (sources) => patchMessage(answer.id, { sources }),
            onProgress: (p) => {
              const t = lastThought(p.thinking);
              if (t && t !== thought) patchMessage(answer.id, { thinking: (thought = t) });
            },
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
        if (!controller.signal.aborted) action = readAnswer(full).action;
        patchMessage(answer.id, { content: readAnswer(full).text, status: controller.signal.aborted ? 'stopped' : 'done', searching: false, thinking: undefined });
      } catch (e) {
        patchMessage(answer.id, { status: 'error', searching: false, thinking: undefined, error: e instanceof Error ? e.message : String(e) });
      } finally {
        abortRef.current = null;
        setBusy(false);
      }
      // Données du Skill encore absentes : l'utilisateur choisit avant toute création
      const said: Message = { ...answer, ...(uses.length ? { tools: uses.slice() } : {}) };
      const open = controller.signal.aborted ? [] : blocking(needsOf(method, [...history, said], connectorsRef.current, live.connectorsOff), conversationRef.current.waived);
      const reading = uses.some((u) => u.connector !== 'donnees') || open.some((n) => n.offline || n.absent);
      if (open.length && (action?.type === 'plan' || (reading && !action && !history.some((m) => m.plan)))) {
        patchMessage(answer.id, { needs: true });
        return;
      }
      if (action?.type === 'plan') {
        // Le message affiché garde la trace des outils et des sources, que la réponse de départ n'a pas
        const shown = conversationRef.current.messages.find((m) => m.id === answer.id);
        await runPlan([...history, { ...answer, ...(shown?.sources ? { sources: shown.sources } : {}), ...(uses.length ? { tools: uses.slice() } : {}), content: readAnswer(full).text, status: 'done' }]);
      }
      else if (action && deck) setPendingAction(action);
    },
    [settings, template, runPlan, connectors, markLoggedOut, loadSkill]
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
      await stampSlides([target.slideId]);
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
      structureLock.current = true;
      try {
        await deleteSlides(ids);
        setConversation((c) => ({ ...c, structure: undefined }));
        patchMessage(messageId, { built: undefined });
      } finally {
        structureLock.current = false;
      }
    },
    [conversation.messages]
  );

  const createSlides = useCallback(
    async (messageId: string, mode: 'replace' | 'append' = 'replace') => {
      const msg = conversation.messages.find((m) => m.id === messageId);
      if (!msg?.plan || busy || buildBlocker || template.status !== 'ready') return;
      let replace = mode === 'replace' ? msg.built?.slideIds ?? [] : [];
      const controller = new AbortController();
      abortRef.current = controller;
      setBusy(true);
      const plan = msg.plan;
      const at = new Date().toISOString();
      setBuilding({ messageId, progress: { phase: 'writing', built: 0, total: 0, written: 0, toWrite: 0 } });
      try {
        // Diapositives refaites ou ajoutées depuis : même série, elles sont remplacées aussi
        if (replace.length) {
          const all = await readStructure();
          const series = new Set(all.filter((s) => replace.includes(s.id) && s.buildId).map((s) => s.buildId));
          replace = [...new Set([...replace, ...all.filter((s) => s.kind === 'content' && series.has(s.buildId) && planSlideOf(plan, s.planSlideId)).map((s) => s.id)])];
        }
        const r = await buildPresentation({
          plan,
          profile: template.profile,
          settings,
          brief: briefOf(conversation.messages, 6000),
          tools: writerTools(conversation.messages, activeSkill.current),
          facts: hasData() || activeSkill.current?.figures.length ? factsOf(conversation.messages, activeSkill.current) : undefined,
          attachments: conversationAttachments(conversation.messages),
          signal: controller.signal,
          replace,
          onProgress: (progress) => setBuilding({ messageId, progress }),
        });
        await stampSlides(r.slideIds);
        setConversation((c) => ({ ...c, structure: undefined }));
        setStructureNotice(null);
        const it = r.interrupted;
        patchMessage(messageId, {
          built: {
            at,
            revision: plan.revision,
            created: r.created,
            kept: r.kept,
            ms: r.ms,
            todo: r.todo,
            unsourced: r.unsourced,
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
    [conversation.messages, busy, buildBlocker, template, settings, briefOf]
  );

  useEffect(() => {
    if (!pendingBuild || busy) return;
    setPendingBuild(null);
    if (!buildBlocker) createSlides(pendingBuild, 'append');
  }, [pendingBuild, busy, buildBlocker, createSlides]);

  const send = useCallback(
    async (text: string, attachments?: Attachment[]) => {
      const files = attachments?.length ? attachments : undefined;
      const content = text.trim() || (files ? 'Voici les fichiers joints.' : conversationRef.current.skill && !conversationRef.current.messages.some((m) => m.role === 'user') ? `Applique le Skill « ${conversationRef.current.skill.name} ».` : '');
      if (!content || busy) return;
      // « @diapo5 … » : modification de cette diapositive, sans repasser par le plan
      const mention = slideMention(content);
      if (mention && slideEditRef.current) {
        if (mention.indexes.length > 1 && mention.request) await batchEditRef.current?.(mention.indexes, mention.request, content);
        else await slideEditRef.current(mention.index, mention.request, content);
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

  const goWithout = useCallback<Store['goWithout']>(
    async (ids) => {
      if (busy) return;
      const waived = [...new Set([...(conversationRef.current.waived ?? []), ...ids])];
      conversationRef.current = { ...conversationRef.current, waived };
      setConversation((c) => ({ ...c, waived }));
      await runPlan(conversationRef.current.messages);
    },
    [busy, runPlan]
  );
  const giveValues = useCallback<Store['giveValues']>(
    async (values) => {
      if (busy || !values.length) return;
      addGiven(values.map((v) => ({ label: v.label, shift: 0, value: givenValue(v.value.trim()), source: "saisi par l'utilisateur" })));
      const said: Message = { id: newId(), role: 'user', content: values.map((v) => `${v.label} : ${v.value.trim()}`).join('\n'), createdAt: new Date().toISOString(), status: 'done' };
      const history = [...conversationRef.current.messages, said];
      // Plus rien ne manque : le plan part tout de suite, sans repasser par l'IA
      const left = blocking(needsOf(activeSkill.current, history, connectorsRef.current, settings.connectorsOff), conversationRef.current.waived);
      if (left.length) await respond(history);
      else await runPlan(history);
    },
    [busy, respond, runPlan, settings.connectorsOff]
  );

  const retry = useCallback(async () => {
    if (busy) return;
    const msgs = conversation.messages;
    // Dernier message = carte de plan : on refait le plan, pas la réponse précédente
    if (msgs[msgs.length - 1]?.kind === 'plan') return runPlan(msgs.slice(0, -1), msgs[msgs.length - 1].plan);
    const lastUser = msgs.map((m) => m.role).lastIndexOf('user');
    if (lastUser < 0) return;
    // Demande « @diapo » : la modification est refaite
    const mention = slideMention(msgs[lastUser].content);
    if (mention && slideEditRef.current) {
      setConversation((c) => ({ ...c, messages: c.messages.slice(0, lastUser) }));
      if (mention.indexes.length > 1 && mention.request) return batchEditRef.current?.(mention.indexes, mention.request, msgs[lastUser].content);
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
  const [multi, setMulti] = useState<SelectedSlide[] | null>(null);
  const refreshSelection = useCallback(() => {
    readSelectedSlide()
      .then((s) => setSelected(s ?? null))
      .catch(() => setSelected(null));
    selectedSlideIds()
      .then(async (ids) => (ids.length > 1 ? (await Promise.all(ids.map((id) => readSlide(id)))).filter((s): s is SelectedSlide => !!s).sort((a, b) => a.index - b.index) : null))
      .then(setMulti)
      .catch(() => setMulti(null));
  }, []);
  useEffect(() => {
    if (!inDocument) return;
    refreshSelection();
    const stop = watchSelection(refreshSelection);
    // Filet de sécurité : PowerPoint ne signale pas toujours le changement de diapositive
    let last: string | undefined;
    const poll = setInterval(async () => {
      const id = (await selectedSlideIds().catch(() => [] as string[])).join();
      if (last !== undefined && id !== last) refreshSelection();
      last = id;
    }, 3000);
    return () => {
      clearInterval(poll);
      stop();
    };
  }, [inDocument, refreshSelection]);

  const current = selected;
  const slideAction = useCallback(
    async (action: SlideAction, target?: SelectedSlide) => {
      const selected = target ?? current;
      if (!selected || busy || template.status !== 'ready' || !configured) return false;
      // Diapositive protégée : l'outil ne la modifie pas tant que la protection est là
      if (planSlideOf(hostOfSlide(conversation.messages, selected.planSlideId)?.plan, selected.planSlideId)?.locked) {
        setSlideTask({ running: false, label: 'Diapositive protégée', slideId: selected.id, error: 'Retirez la protection (cadenas) pour la modifier avec InexIA.' });
        lastSlideResult.current = null;
        return false;
      }
      const controller = new AbortController();
      abortRef.current = controller;
      setBusy(true);
      slideTaskRef.current = true;
      setSlideTask({ running: true, label: actionRunning(action), slideId: selected.id, since: Date.now() });
      const step = (thought: string) => thought && setSlideTask((t) => (t?.running ? { ...t, thought } : t));
      let ok = false;
      lastSlideResult.current = null;
      try {
        const host = hostOfSlide(conversation.messages, selected.planSlideId);
        // Modification ou nouvelle rédaction : l'IA peut consulter les connecteurs
        const uses: ToolUse[] = [];
        const tools = action.type === 'instruct' || action.type === 'regenerate' ? await slideTools(uses, controller.signal, (u) => step(`${u.connectorName} : ${u.title}…`)) : undefined;
        const r = await runSlideAction(selected, action, {
          onProgress: (p) => step(progressLine(p)),
          settings,
          profile: template.profile,
          plan: host?.plan,
          brief: briefOf(conversation.messages, 12000),
          attachments: conversationAttachments(conversation.messages),
          signal: controller.signal,
          tools,
        });
        await stampSlides([r.slideId]);
        // Le plan suit la diapositive (titre, message, modèle, contenu)
        const upd = r.updated;
        const follows = !!upd && !!host?.plan && planHasSlide(host.plan, upd.planSlideId);
        const change = newId();
        putChange(change, () => ({ id: change, hostId: follows ? host!.id : undefined, planBefore: follows ? host!.plan : undefined, entries: [] }));
        await addEntry(change, r, upd?.title ?? selected.title);
        if (follows && upd) patchMessage(host!.id, (m) => (m.plan ? { plan: applySlideUpdate(m.plan, upd) } : {}));
        lastSlideResult.current = { r, uses, hostId: follows ? host!.id : undefined, change };
        setSlideTask({ running: false, label: actionLabel(action), slideId: r.slideId, undo: r.undo, note: r.note, change });
        ok = true;
      } catch (e) {
        const stopped = controller.signal.aborted;
        setSlideTask({ running: false, label: stopped ? 'Action arrêtée' : 'Action impossible', error: stopped ? undefined : e instanceof Error ? e.message : String(e) });
      } finally {
        abortRef.current = null;
        slideTaskRef.current = false;
        setBusy(false);
        refreshSelection();
      }
      return ok;
    },
    [current, busy, template, configured, conversation.messages, settings, refreshSelection, slideTools, putChange, addEntry, briefOf]
  );

  // Modification d'une diapositive demandée dans la conversation (« @diapo5 … »)
  /**
   * Cohérence du plan après une modification (par l'IA ou à la main) : diapositives concernées
   * cherchées dans le plan, puis mises à jour une à une ; message d'impact dans la conversation.
   */
  const cascadeImpact = useCallback(
    async (o: { host: Message; plan: PlanDoc; update: PlanSlideUpdate; request: string; index: number; buildId?: string; change?: string; intro?: string }) => {
      const { host, update, request, index, buildId, change } = o;
      let plan = o.plan;
      if (!profile) return;
      const id = newId();
      const lines: string[] = [];
      const allUses: ToolUse[] = [];
      const show = (status: Message['status'], text: string) => patchMessage(id, { status, content: [text, ...lines].filter(Boolean).join('\n'), tools: allUses.length ? allUses.slice() : undefined });
      setConversation((c) => ({ ...c, messages: [...c.messages, { id, role: 'assistant', content: o.intro ?? 'Recherche de l\'impact sur le reste du plan…', createdAt: new Date().toISOString(), status: 'streaming', change }] }));
      // Les boutons d'annulation passent sous le message d'impact
      if (change) putChange(change, (c) => ({ ...c!, panelId: id }));
      const controller = new AbortController();
      abortRef.current = controller;
      setBusy(true);
      try {
        const impacts = await planImpact({ settings, plan, update, request, signal: controller.signal });
        if (!impacts.length) {
          show('done', 'Aucune autre diapositive du plan n\'est concernée par cette modification.');
          return;
        }
        const head = `${impacts.length} autre${impacts.length > 1 ? 's' : ''} diapositive${impacts.length > 1 ? 's' : ''} concernée${impacts.length > 1 ? 's' : ''} :`;
        for (const [k, imp] of impacts.entries()) {
          if (controller.signal.aborted) break;
          if (planSlideOf(plan, imp.planSlideId)?.locked) {
            lines.push(`- « ${imp.title} » : ${imp.reason} — protégée, non modifiée : à revoir à la main ou après déprotection.`);
            continue;
          }
          show('streaming', `${head} mise à jour ${k + 1}/${impacts.length}…`);
          const at = await slideIndexOfPlanSlide(imp.planSlideId, buildId).catch(() => undefined);
          const sel = at ? await selectSlideAt(at).catch(() => undefined) : undefined;
          if (!sel?.inexia && !sel?.added) {
            lines.push(`- « ${imp.title} » : ${imp.reason} — diapositive introuvable dans la présentation, à revoir à la main.`);
            continue;
          }
          try {
            const uses: ToolUse[] = [];
            const stepHead = `${head} mise à jour ${k + 1}/${impacts.length}…`;
            const tools = await slideTools(uses, controller.signal, (u) => show('streaming', `${stepHead}\n*${u.connectorName} : ${u.title}…*`));
            const r = await runSlideAction(sel, { type: 'instruct', text: imp.instruction }, {
              onProgress: (p) => {
                const t = progressLine(p);
                if (t) show('streaming', `${stepHead}\n*${t}*`);
              },
              settings,
              profile: profile,
              plan,
              brief: briefOf(conversation.messages, 12000),
              attachments: conversationAttachments(conversation.messages),
              signal: controller.signal,
              tools,
            });
            allUses.push(...uses);
            if (change) await addEntry(change, r, r.updated?.title ?? imp.title, true);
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
    [profile, settings, conversation.messages, slideTools, refreshSelection, addEntry, putChange, briefOf]
  );

  const editSlideFromChat = useCallback(
    async (index: number, request: string, content?: string) => {
      const note = (text: string, error?: boolean): Message => ({ id: newId(), role: 'assistant', content: error ? '' : text, error: error ? text : undefined, createdAt: new Date().toISOString(), status: error ? 'error' : 'done' });
      const userMsg: Message = { id: newId(), role: 'user', content: content ?? '', createdAt: new Date().toISOString(), status: 'done' };
      // Sans `content` : la demande est déjà dans la conversation
      const add = (...m: Message[]) => setConversation((c) => ({ ...c, messages: [...c.messages, ...m.filter((x) => x !== userMsg || content !== undefined)] }));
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
          ? `Diapositive ${index} modifiée${followsPlan ? ', plan mis à jour' : ''}.`
          : `La diapositive ${index} n'a pas pu être modifiée : voir le message sous la conversation.`,
        !ok
      );
      const change = ok ? res?.change : undefined;
      add({ ...done, ...(res?.uses.length ? { tools: res.uses } : {}), ...(change ? { change } : {}) });
      if (change) putChange(change, (c) => ({ ...c!, panelId: done.id }));
      if (!followsPlan || !upd || !host?.plan || !profile) return;

      // Cohérence : autres diapositives du plan touchées par la modification, mises à jour une à une
      await cascadeImpact({ host, plan: applySlideUpdate(host.plan, upd), update: upd, request, index, buildId: target.buildId, change });
    },
    [inDocument, slideAction, conversation.messages, profile, cascadeImpact, putChange]
  );

  // Retouches faites à la main : repérées par l'empreinte des diapositives InexIA
  const busyRef = useRef(busy);
  busyRef.current = busy;
  const [manualEdits, setManualEdits] = useState<ManualEdit[]>([]);
  const dropManual = useCallback((slideId: string) => setManualEdits((list) => list.filter((x) => x.slideId !== slideId)), []);

  /**
   * Prend en compte une retouche : l'IA dit si elle ajoute ou change du sens ; le plan suit (titre,
   * message et, sauf retouche de forme, contenu prévu). `force` : relecture demandée, tout est reporté.
   */
  const reviewing_ = useRef(new Set<string>());
  const settingsRef = useRef(settings);
  settingsRef.current = settings;
  const putManual = useCallback((e: ManualEdit) => setManualEdits((list) => [...list.filter((x) => x.slideId !== e.slideId), e]), []);

  const takeManualEdit = useCallback(
    async (slideId: string, force = false) => {
      if (reviewing_.current.has(slideId)) return;
      reviewing_.current.add(slideId);
      try {
        const sl = await readSlide(slideId).catch(() => undefined);
        const before = await stampedTexts(slideId).catch(() => undefined);
        const after = await slideTexts(slideId).catch(() => [] as string[]);
        await stampSlides([slideId]);
        if (!(sl?.inexia || sl?.added) || !sl.planSlideId) return;
        const findHost = () => hostOfSlide(conversationRef.current.messages, sl.planSlideId);
        const planSlide = (plan?: PlanDoc) => planSlideOf(plan, sl.planSlideId);
        const host = findHost();
        const old = planSlide(host?.plan);
        if (!host?.plan || !old) return;
        const planBefore = host.plan;
        const title = sl.title || old.title;
        const base: ManualEdit = {
          slideId,
          index: sl.index,
          title,
          hostId: host.id,
          buildId: sl.buildId,
          planBefore,
          planChanged: false,
          update: { planSlideId: old.id, title, message: sl.message || old.message, pattern: old.pattern, content: old.content, before: { title: old.title, message: old.message, content: old.content } },
        };
        putManual({ ...base, pending: true });
        let review: EditReview | undefined;
        let error: string | undefined;
        try {
          review = await reviewManualEdit({ settings: settingsRef.current, slide: old, before: force ? undefined : before, after });
        } catch (e) {
          error = e instanceof Error ? e.message : String(e);
        }
        // Le plan a pu changer pendant l'analyse
        const now = findHost();
        const cur = planSlide(now?.plan);
        if (!now?.plan || !cur) return dropManual(slideId);
        const apply = !!review && (force || review.level !== 'cosmetique');
        // Message lu sur la diapositive s'il a été retouché, sinon celui de l'IA
        const message = sl.message && sl.message !== cur.message ? sl.message : apply ? review!.message || cur.message : cur.message;
        const update: PlanSlideUpdate = { ...base.update, title, message, content: apply ? review!.content : cur.content, before: { title: cur.title, message: cur.message, content: cur.content } };
        // Changement de sens : la diapositive est protégée (cadenas, retirable)
        const lock = review?.level === 'changement' && !cur.locked;
        const differs = update.title !== cur.title || update.message !== cur.message || update.content !== cur.content;
        // Sans application automatique, le texte attend l'accord ; la protection, elle, est immédiate
        const awaiting = differs && !force && !settingsRef.current.autoApply;
        const planChanged = lock || (differs && !awaiting);
        if (planChanged)
          patchMessage(now.id, (m) => {
            if (!m.plan) return {};
            const next = awaiting ? m.plan : applySlideUpdate(m.plan, update);
            return { plan: lock ? setLocked(next, cur.id, true) : next };
          });
        const done: ManualEdit = { ...base, hostId: now.id, planBefore: now.plan, update, planChanged, awaiting, level: review?.level, summary: review?.summary, review, error };
        if (settingsRef.current.autoApply && !force && !error) {
          dropManual(slideId);
          setClosed((c) => ({ ...c, manual: [done] }));
        } else putManual(done);
      } finally {
        reviewing_.current.delete(slideId);
      }
    },
    [putManual, dropManual]
  );

  const checkSlide = useCallback(
    async (slideId: string) => {
      if (busyRef.current) return;
      if (await manuallyEdited(slideId).catch(() => false)) await takeManualEdit(slideId);
    },
    [takeManualEdit]
  );

  // Messages refermés (clic ailleurs, croix) : le dernier reste accessible
  const [closed, setClosed] = useState<ClosedMessages | null>(null);
  // Mise en page : seuls les défauts apparus depuis l'arrivée sur la diapositive sont signalés
  const [layoutNotice, setLayoutNotice] = useState<LayoutNotice | null>(null);
  const layoutSeen = useRef(new Map<string, { signature: string; known: Set<string> }>());
  /** Diapositives présentes à l'ouverture du volet ; les autres (collées, créées) sont examinées en entier */
  const openedWith = useRef<Set<string> | null>(null);
  const issueKey = (i: LayoutIssue) => `${i.kind}:${i.shapeIds.join('+')}`;
  const noteLayout = useCallback(
    async (slideId: string) => {
      if (!inDocument || template.status !== 'ready' || layoutSeen.current.has(slideId)) return;
      try {
        openedWith.current ??= new Set(await existingSlideIds());
        const { signature, issues } = await checkLayout(slideId, template.profile);
        const fresh = !openedWith.current.has(slideId);
        if (!layoutSeen.current.has(slideId)) layoutSeen.current.set(slideId, { signature: fresh ? '' : signature, known: new Set(fresh ? [] : issues.map(issueKey)) });
      } catch {
        // Diapositive supprimée entre-temps
      }
    },
    [inDocument, template]
  );
  const reviewSettings = useMemo(() => ({ ...settings, model: reviewModel(models, serverConfig, settings.model) }), [settings, models, serverConfig]);
  /** `auto` : seulement les textes qui débordent, sans demander ; le résultat va dans « Dernier message » */
  const runLayoutFix = useCallback(
    async (slideId: string, issues: LayoutIssue[], opts: { messageId?: string; auto?: boolean } = {}) => {
      if (busyRef.current || template.status !== 'ready') return false;
      const sl = await readSlide(slideId).catch(() => undefined);
      if (!sl) {
        if (!opts.auto) setSlideTask({ running: false, label: 'Correction impossible', error: "Cette diapositive n'existe plus." });
        return false;
      }
      if (planSlideOf(hostOfSlide(conversationRef.current.messages, sl.planSlideId)?.plan, sl.planSlideId)?.locked) {
        if (!opts.auto) setSlideTask({ running: false, label: 'Diapositive protégée', slideId, error: 'Retirez la protection (cadenas) pour corriger sa mise en page.' });
        return false;
      }
      const controller = new AbortController();
      abortRef.current = controller;
      setBusy(true);
      if (!opts.auto) {
        setLayoutNotice(null);
        setSlideTask({ running: true, label: 'Correction de la mise en page', slideId, since: Date.now() });
      }
      try {
        const r = await fixSlide(slideId, issues, template.profile, { settings: opts.auto ? undefined : reviewSettings, only: opts.auto ? ['overflow'] : undefined, signal: controller.signal });
        // La diapositive corrigée devient la référence : la quitter ne redit pas ce qui reste
        const seen = await checkLayout(slideId, template.profile);
        layoutSeen.current.set(slideId, { signature: seen.signature, known: new Set(seen.issues.map(issueKey)) });
        if (opts.auto && !r.changed) return false;
        const report = opts.messageId ? conversationRef.current.messages.find((m) => m.id === opts.messageId)?.check : undefined;
        if (report && r.changed)
          patchMessage(opts.messageId!, {
            check: { ...report, issues: [...report.issues.filter((i) => i.slideId !== slideId || !FIXABLE.includes(i.kind)), ...r.left.map((i) => ({ ...i, slideId, index: sl.index }))] },
          });
        const task: SlideTask = {
          running: false,
          label: r.changed ? (opts.auto ? `Texte qui débordait corrigé, diapositive ${sl.index}` : 'Mise en page corrigée') : 'Aucune correction sûre',
          slideId,
          note: r.changed ? [r.removed.length ? `Supprimé : ${r.removed.map((t) => `« ${t.slice(0, 60)} »`).join(', ')}.` : '', r.left.length || opts.auto ? '' : 'Contrôle après correction : rien à revoir.'].filter(Boolean).join(' ') || undefined : 'Aucun déplacement ne règle ces points sans en gêner un autre : à voir à la main.',
          revert: r.revert && (async () => {
            const id = await r.revert!();
            const back = await checkLayout(id, template.profile);
            layoutSeen.current.set(id, { signature: back.signature, known: new Set(back.issues.map(issueKey)) });
            if (report) patchMessage(opts.messageId!, { check: { ...report, issues: report.issues.map((i) => (i.slideId === slideId ? { ...i, slideId: id } : i)) } });
            return id;
          }),
        };
        if (opts.auto) setClosed({ task });
        else {
          setSlideTask(task);
          if (r.left.length) setLayoutNotice({ slideId, index: sl.index, issues: r.left, reviewed: true, fixed: true });
        }
        return r.changed;
      } catch (e) {
        const stopped = controller.signal.aborted;
        if (!opts.auto) setSlideTask({ running: false, label: stopped ? 'Correction arrêtée' : 'Correction impossible', slideId, error: stopped ? undefined : e instanceof Error ? e.message : String(e) });
        return false;
      } finally {
        abortRef.current = null;
        setBusy(false);
      }
    },
    [template, reviewSettings]
  );
  const fixLayout = useCallback(async (slideId: string, issues: LayoutIssue[], messageId?: string) => void (await runLayoutFix(slideId, issues, { messageId })), [runLayoutFix]);

  const reviewLayout = useCallback(
    async (slideId: string) => {
      const seen = layoutSeen.current.get(slideId);
      if (!seen || busyRef.current || template.status !== 'ready') return;
      try {
        const { signature, issues } = await checkLayout(slideId, template.profile);
        if (signature === seen.signature) return;
        const found = issues.filter((i) => !seen.known.has(issueKey(i)));
        layoutSeen.current.set(slideId, { signature, known: new Set(issues.map(issueKey)) });
        const index = (await existingSlideIds()).indexOf(slideId) + 1;
        if (found.some((i) => i.kind === 'overflow') && settingsRef.current.autoApply && index && (await runLayoutFix(slideId, found, { auto: true }))) {
          const rest = (await checkLayout(slideId, template.profile)).issues.filter((i) => found.some((f) => issueKey(f) === issueKey(i)));
          if (rest.length) setLayoutNotice({ slideId, index, issues: rest });
          return;
        }
        if (found.length && index) setLayoutNotice({ slideId, index, issues: found });
        else setLayoutNotice((n) => (n?.slideId === slideId && !issues.length ? null : n));
      } catch {
        // Diapositive supprimée entre-temps
      }
    },
    [template, runLayoutFix]
  );

  // Diapositive quittée : vérifiée ; retour dans le volet : la diapositive affichée aussi
  const lastSlideRef = useRef<string | null>(null);
  useEffect(() => {
    const prev = lastSlideRef.current;
    lastSlideRef.current = selected?.id ?? null;
    if (prev && prev !== selected?.id) void checkSlide(prev).then(() => reviewLayout(prev));
    // État à l'arrivée : ce qui s'y trouvait déjà ne sera pas reproché à la prochaine modification
    if (selected?.id) void noteLayout(selected.id);
  }, [selected?.id, checkSlide, reviewLayout, noteLayout]);
  useEffect(() => {
    if (!inDocument) return;
    const onFocus = () => {
      const id = lastSlideRef.current;
      if (id) void checkSlide(id).then(() => reviewLayout(id));
    };
    window.addEventListener('focus', onFocus);
    return () => window.removeEventListener('focus', onFocus);
  }, [inDocument, checkSlide, reviewLayout]);
  // Ouverture du volet : retouches faites volet fermé
  const scanned = useRef(false);
  useEffect(() => {
    if (!inDocument || scanned.current) return;
    scanned.current = true;
    const t = setTimeout(async () => {
      const ids = await scanManualEdits().catch(() => [] as string[]);
      for (const id of ids) await takeManualEdit(id);
    }, 1500);
    return () => clearTimeout(t);
  }, [inDocument, takeManualEdit]);

  const isLocked = useCallback((planSlideId?: string) => !!planSlideOf(hostOfSlide(conversation.messages, planSlideId)?.plan, planSlideId)?.locked, [conversation.messages]);
  const inPlan = useCallback((planSlideId?: string) => !!planSlideOf(hostOfSlide(conversation.messages, planSlideId)?.plan, planSlideId), [conversation.messages]);
  const setSlideLock = useCallback(
    (planSlideId: string, locked: boolean) => {
      const host = hostOfSlide(conversation.messages, planSlideId);
      if (host) patchMessage(host.id, (m) => (m.plan ? { plan: setLocked(m.plan, planSlideId, locked) } : {}));
      if (!locked) setSlideTask((t) => (t?.label === 'Diapositive protégée' ? null : t));
    },
    [conversation.messages]
  );

  // Structure : diapositives ajoutées, déplacées ou supprimées à la main, reportées dans le plan
  const [structureNotice, setStructureNotice] = useState<StructureNotice | null>(null);
  const structureLock = useRef(false);
  const signatureRef = useRef('');
  const templateRef = useRef(template);
  templateRef.current = template;
  const slideTaskRef = useRef(false);
  const described = useRef(new Map<string, SlideDescription>());
  // Changement écarté par l'utilisateur : pas reproposé tant qu'il reste le même
  const declined = useRef('');
  const pendingKey = useRef('');
  /** Diapositives ajoutées à mettre en forme sans demander */
  const [autoQueue, setAutoQueue] = useState<string[]>([]);

  /** `agreed` : l'utilisateur vient d'accepter le changement proposé. */
  const followStructure = useCallback(async (agreed?: boolean) => {
    const tpl = templateRef.current;
    if (structureLock.current || busyRef.current || slideTaskRef.current || tpl.status !== 'ready') return;
    structureLock.current = true;
    try {
      const sig = await structureSignature();
      // Présentation en cours de transformation (annulation, remplacement) : au prochain passage
      await new Promise((r) => setTimeout(r, 800));
      const again = await structureSignature();
      if (again.order !== sig.order || busyRef.current) return;
      const slides = await readStructure();
      const planIds = new Set(slides.map((s) => s.planSlideId).filter((x): x is string => !!x));
      const findHost = () => [...conversationRef.current.messages].reverse().find((m) => m.plan?.sections.some((s) => s.slides.some((x) => planIds.has(x.id))));
      const host = findHost();
      if (!host?.plan) return;
      const patterns = availablePatterns(tpl.profile);
      const sectionLayouts = new Set(tpl.profile.layouts.filter((l) => l.role === 'section' && l.layoutId).map((l) => l.layoutId!));
      const run = (plan: PlanDoc) => syncStructure({ plan, slides, before: conversationRef.current.structure, described: described.current, sectionLayouts, selected: again.selected });
      let result = run(host.plan);
      if (!result) return;
      for (const s of result.undescribed) {
        const texts = await slideTexts(s.id).catch(() => [] as string[]);
        const fallback: SlideDescription = { title: s.title || texts[0]?.split('\n')[0].slice(0, 60) || 'Diapositive ajoutée', message: '', content: texts.join(' ; ') || s.objects.join(', '), pattern: patterns[0].id };
        const d = texts.length ? await describeSlide({ settings: settingsRef.current, patterns, title: s.title, texts, objects: s.objects }).catch(() => fallback) : fallback;
        described.current.set(s.id, { ...d, title: d.title || fallback.title });
      }
      const now = findHost();
      if (!now?.plan || busyRef.current) return;
      result = run(now.plan);
      if (!result) return;
      const { tokens, added, moved, removed, taggings, plan } = result;
      const changed = !!(added.length || moved.length || removed.length);
      // Changement défait dans la présentation : plus rien à accepter
      if (!changed) {
        declined.current = '';
        setStructureNotice((n) => (n?.pending ? null : n));
      }
      if (!changed && !taggings.length && tokens.join() === conversationRef.current.structure?.join()) return;
      const auto = settingsRef.current.autoApply;
      if (changed && !auto && !agreed) {
        pendingKey.current = JSON.stringify([added.map((a) => a.slideId), moved, removed]);
        if (pendingKey.current !== declined.current) setStructureNotice({ hostId: now.id, planBefore: now.plan, added, moved, removed, pending: true });
        return;
      }
      await tagSlides(taggings);
      await stampSlides(added.filter((a) => !a.divider).map((a) => a.slideId));
      setConversation((c) => ({ ...c, structure: tokens, messages: changed ? c.messages.map((m) => (m.id === now.id ? { ...m, plan } : m)) : c.messages }));
      if (changed && auto) {
        // Appliqué sans demander : pas d'avis affiché, il reste dans « Dernier message »
        setStructureNotice(null);
        setClosed((c) => ({ ...c, structure: { hostId: now.id, planBefore: now.plan!, added: added.map((x) => ({ ...x, plain: false })), moved, removed } }));
      } else if (changed)
        setStructureNotice((n) => ({
          hostId: now.id,
          planBefore: n?.hostId === now.id && !n.pending ? n.planBefore : now.plan!,
          added: [...(n && !n.pending ? n.added : []), ...added],
          moved: [...new Set([...(n && !n.pending ? n.moved : []), ...moved])],
          removed: [...(n && !n.pending ? n.removed : []), ...removed],
        }));
      // Après l'inscription au plan : la mise en forme en lit la partie, le numéro et le contenu
      if (auto) setAutoQueue((q) => [...new Set([...q, ...added.filter((a) => a.plain && !a.divider).map((a) => a.slideId)])]);
      refreshSelection();
    } catch (e) {
      console.warn('Structure non relue', e);
    } finally {
      structureLock.current = false;
    }
  }, [refreshSelection]);

  // Relue quand l'ordre des diapositives ou la diapositive affichée change
  useEffect(() => {
    if (!inDocument || busy || template.status !== 'ready') return;
    const check = async () => {
      if (structureLock.current) return;
      const sig = await structureSignature().catch(() => undefined);
      const key = sig && `${sig.order}|${sig.selected}`;
      if (!key || key === signatureRef.current) return;
      signatureRef.current = key;
      await followStructure();
    };
    signatureRef.current = '';
    const t = setInterval(() => void check(), 3000);
    return () => clearInterval(t);
  }, [inDocument, busy, template.status, followStructure]);

  // Mise en forme proposée à la demande, appliquée seulement si l'utilisateur l'accepte
  const [proposal, setProposal] = useState<LayoutProposal | null>(null);
  const dismissProposal = useCallback(() => setProposal(null), []);
  const proposeFor = useCallback(
    async (slideId: string) => {
      if (template.status !== 'ready') return;
      await goToSlide(slideId);
      setSlideTask(null);
      setProposal({ slideId, loading: true });
      try {
        const sl = await readSlide(slideId);
        if (!sl) throw new Error('diapositive introuvable');
        const charter = sl.table || sl.chart;
        const objects = await slideObjects(slideId).catch(() => true);
        // Mode Auto : appliqué sans demander, sauf si des images seraient perdues
        const offer = async (p: Omit<LayoutProposal, 'slideId' | 'loading'>) => {
          if (!settingsRef.current.autoApply || (objects && p.pattern)) return setProposal({ slideId, loading: false, objects, ...p });
          setProposal(null);
          await slideAction(p.pattern ? { type: 'pattern', pattern: p.pattern, title: p.title } : { type: 'charter' }, sl);
        };
        const { texts, tooBig, long } = await slideMaterial(slideId);
        if (long) return await offer({ charter, pattern: 'table', reason: `Tableau de ${long.rows.length} lignes : toutes reprises, telles quelles, dans le modèle Tableau.` });
        // Un modèle n'aurait gardé qu'une partie des données
        if (tooBig) return await offer({ charter, reason: `${tooBig} : trop de données pour un modèle, la diapositive est seulement mise à la charte.` });
        if (!texts.length) throw new Error('aucun contenu à mettre en forme sur cette diapositive');
        const p = await proposeLayout({ settings, patterns: availablePatterns(template.profile), title: sl.title, texts, slideId });
        await offer({ charter, pattern: p.pattern, reason: p.reason, title: p.title });
      } catch (e) {
        setProposal({ slideId, loading: false, error: e instanceof Error ? e.message : String(e) });
      }
    },
    [template, settings, slideAction]
  );
  const applyProposal = useCallback(async (charterOnly?: boolean) => {
    const p = proposal;
    if (!p || (!p.charter && !p.pattern)) return;
    setProposal(null);
    await goToSlide(p.slideId);
    const target = await readSlide(p.slideId).catch(() => undefined);
    if (target) await slideAction(charterOnly || !p.pattern ? { type: 'charter' } : { type: 'pattern', pattern: p.pattern, title: p.title }, target);
  }, [proposal, slideAction]);

  // Application automatique : une diapositive ajoutée à la fois, quand l'outil est libre
  const autoRunning = useRef(false);
  useEffect(() => {
    const slideId = autoQueue[0];
    if (!slideId || busy || autoRunning.current || template.status !== 'ready') return;
    autoRunning.current = true;
    void (async () => {
      try {
        const sl = await readSlide(slideId);
        // Images et graphismes ne seraient pas repris : laissée à la décision de l'utilisateur
        if (!sl?.free || (await slideObjects(slideId))) return;
        const { texts, tooBig, long } = await slideMaterial(slideId);
        if (long) await slideAction({ type: 'pattern', pattern: 'table' }, sl);
        else if (tooBig) await slideAction({ type: 'charter' }, sl);
        else if (texts.length) {
          const p = await proposeLayout({ settings, patterns: availablePatterns(template.profile), title: sl.title, texts, slideId });
          await slideAction({ type: 'pattern', pattern: p.pattern, title: p.title }, sl);
        }
        // Réussi : rangé dans « Dernier message » ; un échec reste affiché
        setSlideTask((t) => {
          if (!t || t.running || t.error) return t;
          setClosed((c) => ({ ...c, task: t }));
          return null;
        });
      } catch (e) {
        console.warn('Mise en forme automatique impossible', e);
      } finally {
        autoRunning.current = false;
        setAutoQueue((q) => q.filter((x) => x !== slideId));
      }
    })();
  }, [autoQueue, busy, template, settings, slideAction]);

  const dismissStructure = useCallback(() => {
    if (!structureNotice) return;
    if (structureNotice.pending) declined.current = pendingKey.current;
    setClosed({ structure: structureNotice });
    setStructureNotice(null);
  }, [structureNotice]);
  const dismissLayout = useCallback(() => {
    if (layoutNotice) setClosed((c) => ({ task: c?.task, layout: layoutNotice }));
    setLayoutNotice(null);
  }, [layoutNotice]);
  const closeMessages = useCallback((keep?: string) => {
    // `keep` : diapositive affichée, dont le résultat reste (un changement de diapositive n'est pas un clic)
    const task = slideTask && !slideTask.running && (!keep || (slideTask.slideId && slideTask.slideId !== keep)) ? slideTask : undefined;
    const manual = manualEdits.filter((e) => !e.pending);
    if (proposal && !proposal.loading) setProposal(null);
    const layout = layoutNotice && layoutNotice.slideId !== keep ? layoutNotice : undefined;
    if (!task && !structureNotice && !manual.length && !layout) return;
    if (structureNotice?.pending) declined.current = pendingKey.current;
    const onlyLayout = !!layout && !structureNotice && !manual.length;
    setClosed((c) => ({ task: task ?? (onlyLayout ? c?.task : undefined), structure: structureNotice ?? undefined, manual, layout }));
    if (task) setSlideTask(null);
    if (layout) setLayoutNotice(null);
    setStructureNotice(null);
    setManualEdits((list) => list.filter((e) => e.pending));
  }, [slideTask, structureNotice, manualEdits, proposal, layoutNotice]);
  const reopenMessages = useCallback(() => {
    if (!closed) return;
    if (closed.task) setSlideTask(closed.task);
    if (closed.structure) setStructureNotice(closed.structure);
    if (closed.layout) setLayoutNotice(closed.layout);
    closed.manual?.forEach(putManual);
    setClosed(null);
  }, [closed, putManual]);

  const applyStructure = useCallback(() => {
    setStructureNotice(null);
    setClosed(null);
    void followStructure(true);
  }, [followStructure]);

  // Confirmation avant d'activer l'application automatique ; `then` : ce qui était en attente
  const [autoAsk, setAutoAsk] = useState<{ then?: () => void } | null>(null);
  const requestAutoApply = useCallback((then?: () => void) => setAutoAsk({ then }), []);
  const cancelAutoApply = useCallback(() => setAutoAsk(null), []);
  const confirmAutoApply = useCallback(() => {
    updateSettings({ ...userSettings, autoApply: true });
    autoAsk?.then?.();
    setAutoAsk(null);
  }, [autoAsk, userSettings, updateSettings]);

  const undoStructure = useCallback(async () => {
    const n = structureNotice;
    if (!n) return;
    setStructureNotice(null);
    const ignored = n.added.map((a) => a.slideId);
    await ignoreSlides(ignored).catch(() => undefined);
    patchMessage(n.hostId, { plan: n.planBefore });
  }, [structureNotice]);

  const dismissManualEdit = useCallback(
    (slideId: string) => {
      const e = manualEdits.find((x) => x.slideId === slideId);
      if (e) setClosed({ manual: [e] });
      dropManual(slideId);
    },
    [manualEdits, dropManual]
  );
  const syncSlideToPlan = useCallback((slideId: string) => void takeManualEdit(slideId, true), [takeManualEdit]);

  const applyManualEdit = useCallback(
    (slideId: string) => {
      const e = manualEdits.find((x) => x.slideId === slideId);
      if (!e?.review) return;
      const update = { ...e.update, message: e.update.message !== e.update.before.message ? e.update.message : e.review.message || e.update.message, content: e.review.content };
      patchMessage(e.hostId, (m) => (m.plan ? { plan: applySlideUpdate(m.plan, update) } : {}));
      putManual({ ...e, update, planChanged: true, awaiting: false, level: e.awaiting ? e.level : 'ajout' });
    },
    [manualEdits, putManual]
  );

  const undoManualEdit = useCallback(
    (slideId: string) => {
      const e = manualEdits.find((x) => x.slideId === slideId);
      const old = e?.planBefore.sections.flatMap((x) => x.slides).find((x) => x.id === e.update.planSlideId);
      if (!e || !old) return;
      patchMessage(e.hostId, (m) => (m.plan ? { plan: { ...m.plan, sections: m.plan.sections.map((sec) => ({ ...sec, slides: sec.slides.map((x) => (x.id === old.id ? old : x)) })) } } : {}));
      dismissManualEdit(slideId);
    },
    [manualEdits, dismissManualEdit]
  );

  /** Vérifie l'impact d'une retouche manuelle sur le reste du plan, et met à jour les diapositives concernées. */
  const checkManualImpact = useCallback(
    async (slideId: string) => {
      const e = manualEdits.find((x) => x.slideId === slideId);
      const host = e && conversation.messages.find((m) => m.id === e.hostId);
      if (!e || !host?.plan || busy) return;
      dismissManualEdit(slideId);
      const texts = await slideTexts(slideId).catch(() => [] as string[]);
      const b = e.update.before;
      const request = [
        `Retouche faite à la main par l'utilisateur sur la diapositive ${e.index} « ${e.title} ».`,
        e.summary ? `Ce qui change : ${e.summary}` : '',
        e.planChanged ? `Avant la retouche : titre « ${b.title} », message « ${b.message} », contenu « ${b.content.slice(0, 800)} ».` : '',
        texts.length ? `Textes actuels de la diapositive :\n${texts.map((t) => `- ${t}`).join('\n')}` : '',
      ]
        .filter(Boolean)
        .join('\n')
        .slice(0, 4000);
      const change = newId();
      putChange(change, () => ({ id: change, hostId: host.id, planBefore: host.plan, entries: [] }));
      await cascadeImpact({ host, plan: host.plan, update: e.update, request, index: e.index, buildId: e.buildId, change, intro: `Diapositive ${e.index} retouchée à la main : recherche de l'impact sur le reste du plan…` });
    },
    [manualEdits, conversation.messages, busy, dismissManualEdit, putChange, cascadeImpact]
  );

  /**
   * Annule un ensemble de modifications (du dernier changement au premier), ou une seule de ses
   * diapositives : diapositive d'origine remise en place, plan rétabli pour cette diapositive. Une
   * diapositive retouchée ou supprimée depuis est laissée telle quelle et signalée.
   */
  const undoChange = useCallback(
    async (id: string, entry?: number, force = false) => {
      const set = changesRef.current[id];
      if (!set || set.running || busy) return;
      const order = entry !== undefined ? [entry] : set.entries.map((_, i) => i).reverse();
      // « Annuler quand même » : diapositive retouchée depuis, annulée sur demande expresse
      const todo = order.filter((i) => set.entries[i]?.state === 'done' || (force && set.entries[i]?.state === 'kept' && set.entries[i]?.note?.startsWith('retouchée')));
      if (!todo.length) return;
      setBusy(true);
      putChange(id, (c) => ({ ...c!, running: true }));
      setSlideTask({ running: true, label: todo.length > 1 ? `Annulation de ${todo.length} diapositives…` : 'Annulation…' });
      const patchEntry = (i: number, p: Partial<ChangeEntry>) => putChange(id, (c) => ({ ...c!, entries: c!.entries.map((e, k) => (k === i ? { ...e, ...p } : e)) }));
      let undone = 0;
      let kept = 0;
      for (const i of todo) {
        const e = changesRef.current[id].entries[i];
        try {
          const now = await slideFingerprint(e.slideId);
          if (now === null) {
            patchEntry(i, { state: 'kept', note: 'supprimée depuis' });
            kept++;
            continue;
          }
          if (!force && e.print && now !== e.print) {
            patchEntry(i, { state: 'kept', note: 'retouchée depuis, laissée telle quelle' });
            kept++;
            continue;
          }
          const restored = await undoAction(e.slideId, e.undo);
          if (restored) await stampSlides([restored]);
          patchEntry(i, { state: 'undone', slideId: restored, note: undefined });
          undone++;
          // Diapositive ajoutée : elle quitte aussi le plan
          if (e.undo.added && set.hostId)
            setConversation((c) => ({ ...c, structure: undefined, messages: c.messages.map((m) => (m.id === set.hostId && m.plan ? { ...m, plan: { ...m.plan, sections: m.plan.sections.map((s) => ({ ...s, slides: s.slides.filter((x) => x.id !== e.planSlideId) })) } } : m)) }));
          // Plan : la diapositive reprend son état d'avant la modification
          const before = e.planSlideId && set.planBefore?.sections.flatMap((s) => s.slides).find((x) => x.id === e.planSlideId);
          if (before && set.hostId)
            patchMessage(set.hostId, (m) => (m.plan ? { plan: { ...m.plan, sections: m.plan.sections.map((s) => ({ ...s, slides: s.slides.map((x) => (x.id === before.id ? before : x)) })) } } : {}));
        } catch (err) {
          patchEntry(i, { state: 'kept', note: `annulation impossible (${err instanceof Error ? err.message : String(err)})` });
          kept++;
        }
      }
      putChange(id, (c) => ({ ...c!, running: false }));
      setBusy(false);
      // Retour sur la diapositive demandée (rétablie ou non)
      const first = changesRef.current[id].entries[0];
      if (first?.slideId) await goToSlide(first.slideId).catch(() => false);
      const adding = !!first?.undo.added;
      setSlideTask({
        running: false,
        label: undone && adding ? `${undone > 1 ? `${undone} diapositives ajoutées retirées` : 'Diapositive ajoutée retirée'}${set.hostId ? ', plan rétabli' : ''}` : undone ? `${undone > 1 ? `${undone} diapositives rétablies` : 'Diapositive d\'origine rétablie'}${set.hostId ? ', plan rétabli' : ''}` : 'Rien n\'a été annulé',
        note: kept ? `${kept} diapositive${kept > 1 ? 's' : ''} laissée${kept > 1 ? 's' : ''} telle${kept > 1 ? 's' : ''} quelle${kept > 1 ? 's' : ''} (retouchée${kept > 1 ? 's' : ''} ou supprimée${kept > 1 ? 's' : ''} depuis).` : undefined,
      });
      refreshSelection();
    },
    [busy, putChange, refreshSelection]
  );
  useEffect(() => {
    slideEditRef.current = editSlideFromChat;
  }, [editSlideFromChat]);

  /** Ajoute les diapositives demandées dans la conversation, à leur place et sans plan (un plan existant est complété). */
  const addSlides = useCallback(async () => {
    if (busy || !configured || !profile || !inDocument) return;
    const id = newId();
    const history = conversation.messages;
    const uses: ToolUse[] = [];
    const say = (content: string) => patchMessage(id, { content, ...(uses.length ? { tools: uses.slice() } : {}) });
    setConversation((c) => ({ ...c, messages: [...c.messages, { id, role: 'assistant', content: 'Préparation…', createdAt: new Date().toISOString(), status: 'streaming', model: settings.model }] }));
    const controller = new AbortController();
    abortRef.current = controller;
    const { signal } = controller;
    setBusy(true);
    slideTaskRef.current = true;
    const think = (p: LLMProgress) => {
      const t = lastThought(p.thinking);
      if (t) patchMessage(id, { thinking: t });
    };
    const change = newId();
    const placed: { index: number; title: string; todo: boolean }[] = [];
    const failures: string[] = [];
    try {
      const [slides, titles, sel] = await Promise.all([readStructure(), slideTitles(), readSelectedSlide().catch(() => undefined)]);
      const texts = await Promise.all(slides.slice(0, 40).map((s) => slideTexts(s.id).catch(() => [] as string[])));
      const KIND: Record<string, string> = { cover: 'couverture', agenda: 'sommaire', section: 'intercalaire', closing: 'clôture' };
      const attachments = conversationAttachments(history);
      const o = await outlineAdditions({
        settings,
        profile,
        transcript: briefOf(history, 60000),
        deck: slides.map((s, i) => ({ index: s.index, title: titles[i]?.title ?? s.title, kind: KIND[s.kind ?? structuralRole(s, profile) ?? ''], pattern: s.pattern, text: (texts[i] ?? []).join(' ; ').replace(/\s+/g, ' ').slice(0, 500) })),
        selected: sel?.index,
        attachments,
        signal,
        onProgress: think,
      });

      // Plan des diapositives présentes, s'il y en a un : il est complété, pas refait
      const ids = new Set(slides.map((s) => s.planSlideId).filter(Boolean));
      const host = [...history].reverse().find((m) => m.plan?.sections.some((s) => s.slides.some((x) => ids.has(x.id))));
      let full = host?.plan;
      if (full) o.slides.forEach((s, k) => (full = planWithAdded(full!, s, [...slides.slice(0, o.after), ...o.slides.slice(0, k).map((x) => ({ kind: 'content', planSlideId: x.id }) as DocSlide)], o.after + k)));
      const near = slides[o.after - 1] ?? slides[0];
      const buildId = host && (near?.buildId ?? slides.find((s) => s.planSlideId && planSlideOf(host.plan, s.planSlideId))?.buildId);
      let footer = '';
      for (const s of [near, slides[o.after], ...slides.slice(1, 4)]) if (s && !footer) footer = await footerOf(s.id);
      const planned = full && buildDeck(full, profile).items;
      const context = full ?? additionPlan(titles[0]?.title || 'Présentation', o.slides);

      const n = o.slides.length;
      say(n > 1 ? `Rédaction de ${n} diapositives…` : `Rédaction de « ${o.slides[0].title} »…`);
      const tools = await slideTools(uses, signal, (u) => say(`${u.connectorName} : ${u.title}…`));
      const drafts = o.slides.map((slide) => writeSlideContent({ settings, area: profile.contentArea, plan: context, slide, brief: briefOf(history, 12000), attachments, signal, tools, onProgress: think }).then((spec) => ({ spec }), (error) => ({ error })));
      putChange(change, () => ({ id: change, hostId: host?.id, planBefore: host?.plan, entries: [] }));
      let plan = host?.plan;
      let around = slides.slice(0, o.after);
      for (const [k, slide] of o.slides.entries()) {
        const d = await drafts[k];
        if (signal.aborted) break;
        if (n > 1) say(`Mise en page ${k + 1}/${n} : « ${slide.title} »…`);
        try {
          if ('error' in d) throw d.error;
          const item = planned?.find((i) => i.kind === 'content' && i.slide.id === slide.id);
          const at = o.after + placed.length;
          const slideId = await insertAddition({
            slide,
            spec: d.spec,
            heading: item?.kind === 'content' ? item.title : slide.title,
            accent: item?.kind === 'content' ? item.accent : undefined,
            footer: footer || full?.title || '',
            buildId,
            at,
            turn: k,
            profile,
            settings,
          });
          await stampSlides([slideId]);
          await addEntry(change, { slideId, undo: { base64: '', index: at + 1, added: true }, updated: { planSlideId: slide.id, title: slide.title, message: slide.message, pattern: slide.pattern, content: slide.content, before: { title: '', message: '', content: '' } } }, slide.title);
          placed.push({ index: at + 1, title: slide.title, todo: hasTodo(d.spec) });
          if (plan && host) {
            plan = planWithAdded(plan, slide, around, around.length);
            around = [...around, { kind: 'content', planSlideId: slide.id } as DocSlide];
            const next = plan;
            setConversation((c) => ({ ...c, structure: undefined, messages: c.messages.map((m) => (m.id === host.id ? { ...m, plan: next } : m)) }));
          }
        } catch (e) {
          if (signal.aborted) break;
          failures.push(`« ${slide.title} » : ${e instanceof Error ? e.message : String(e)}`);
        }
      }
      if (!placed.length) {
        if (signal.aborted) return patchMessage(id, { content: "Arrêté : aucune diapositive n'a été ajoutée.", status: 'stopped', thinking: undefined });
        throw new Error(failures.join(' ; ') || 'aucune diapositive créée');
      }
      const todo = placed.filter((p) => p.todo).map((p) => p.index);
      const list = placed.length > 1 ? `${placed.length} diapositives ajoutées :\n${placed.map((p) => `- diapositive ${p.index} « ${p.title} »`).join('\n')}` : `Diapositive ${placed[0].index} « ${placed[0].title} » ajoutée.`;
      const more = [
        host && 'Le plan est à jour.',
        todo.length && `Des éléments sont à compléter sur la diapositive ${todo.join(', ')}.`,
        failures.length && `Non créée${failures.length > 1 ? 's' : ''} : ${failures.join(' ; ')}`,
        signal.aborted && 'Arrêté à votre demande.',
      ].filter(Boolean);
      patchMessage(id, { content: [list, more.join(' ')].filter(Boolean).join('\n\n'), status: 'done', change, thinking: undefined, ...(uses.length ? { tools: uses.slice() } : {}) });
      putChange(change, (c) => ({ ...c!, panelId: id }));
    } catch (e) {
      patchMessage(id, signal.aborted ? { content: "Arrêté : aucune diapositive n'a été ajoutée.", status: 'stopped', thinking: undefined } : { content: '', status: 'error', thinking: undefined, error: `Ajout impossible : ${e instanceof Error ? e.message : String(e)}` });
    } finally {
      abortRef.current = null;
      slideTaskRef.current = false;
      setBusy(false);
      const first = changesRef.current[change]?.entries[0];
      if (first) await goToSlide(first.slideId).catch(() => false);
      refreshSelection();
    }
  }, [busy, configured, profile, inDocument, conversation.messages, settings, slideTools, putChange, addEntry, refreshSelection, briefOf]);

  useEffect(() => {
    if (!pendingAction || busy) return;
    setPendingAction(null);
    // Après les autres effets : ils mettent à jour les fonctions gardées en référence
    setTimeout(() => {
      if (pendingAction.type === 'add') void addSlides();
      else if (pendingAction.indexes.length > 1) void batchEditRef.current?.(pendingAction.indexes, pendingAction.request);
      else void slideEditRef.current?.(pendingAction.indexes[0], pendingAction.request);
    });
  }, [pendingAction, busy, addSlides]);

  /** Contenus rédigés à l'avance (trois à la fois), diapositives posées une à une dans l'ordre. */
  const rewriteAll = useCallback(
    async (o: {
      sources: Source[];
      outline: Awaited<ReturnType<typeof outlineSources>>;
      signal: AbortSignal;
      profile: TemplateProfile;
      plan: () => PlanDoc | undefined;
      link: (slideId: string) => { planId?: string; buildId?: string };
      onStep: (k: number, s: Source) => void;
      onDone: (s: Source, r: Rewritten) => Promise<void>;
      onError: (s: Source, e: unknown) => void;
    }) => {
      const ctx = () => ({ settings, profile: o.profile, plan: o.plan(), brief: '', signal: o.signal });
      const drafts = new Map<number, Promise<{ spec?: AnySpec; error?: unknown }>>();
      const draft = (k: number) => {
        const s = o.sources[k];
        if (s && !drafts.has(k)) drafts.set(k, draftSource(s, o.outline.slides.get(s.sel.id)!, ctx()).then((spec) => ({ spec }), (error) => ({ error })));
      };
      for (const [k, s] of o.sources.entries()) {
        for (let i = k; i < k + 3; i++) draft(i);
        if (o.signal.aborted) return;
        o.onStep(k, s);
        try {
          const d = await drafts.get(k)!;
          if (o.signal.aborted) return;
          if (d.error) throw d.error;
          await o.onDone(s, await rewriteSource(s, o.outline.slides.get(s.sel.id)!, d.spec, o.link(s.sel.id), ctx()));
        } catch (e) {
          if (o.signal.aborted) return;
          o.onError(s, e);
        }
      }
    },
    [settings]
  );

  /** Profil In Extenso du document ; le masque y est d'abord ajouté s'il manque. */
  const ensureCharter = useCallback(async (p: TemplateProfile, say: () => void): Promise<TemplateProfile> => {
    if (usesCharter(p)) return p;
    say();
    await installCharter();
    const t = await loadTemplate();
    if (t.status !== 'ready' || !usesCharter(t.profile)) throw new Error("le masque In Extenso n'a pas pu être lu après son ajout");
    setTemplate(t);
    return t.profile;
  }, []);

  // Masque ajouté puis tout annulé : il est parti avec sa dernière diapositive, la charte est relue
  const masterId = inDocument ? profile?.master.id : undefined;
  useEffect(() => {
    if (busy || !masterId) return;
    void hasMaster(masterId)
      .then((there) => !there && !busyRef.current && refreshTemplate())
      .catch(() => undefined);
  }, [busy, masterId, refreshTemplate]);

  const lastBatch = useRef<{ change?: string; done: number }>({ done: 0 });
  const batchAction = useCallback(
    async (type: BatchType, targets: SelectedSlide[], text?: string) => {
      if (busy || !configured || !profile) return false;
      const messages = conversation.messages;
      const locked = targets.filter((s) => planSlideOf(hostOfSlide(messages, s.planSlideId)?.plan, s.planSlideId)?.locked);
      const todo = targets.filter((s) => batchable(type, s, profile) && !locked.includes(s));
      const verb = { convert: 'Mise à la charte', regenerate: 'Nouvelle rédaction', shorten: 'Raccourcissement', reword: 'Reformulation', instruct: 'Modification' }[type];
      if (!todo.length) {
        setSlideTask({ running: false, label: `${verb} : aucune diapositive concernée`, error: locked.length ? 'Les diapositives sont protégées : retirez la protection (cadenas) pour les modifier.' : undefined });
        return false;
      }
      const controller = new AbortController();
      abortRef.current = controller;
      setBusy(true);
      slideTaskRef.current = true;
      const since = Date.now();
      const show = (k: number, index?: number) => setSlideTask({ running: true, label: `${verb} : ${k}/${todo.length}${index ? `, diapositive ${index}` : ''}`, since });
      show(1);
      const host = todo.map((s) => hostOfSlide(messages, s.planSlideId)).find((m) => m?.plan);
      let plan = host?.plan;
      const change = newId();
      putChange(change, () => ({ id: change, hostId: host?.id, planBefore: plan, entries: [] }));
      const ids = new Map(targets.map((s) => [s.id, s.id]));
      const notes: string[] = [];
      let done = 0;
      const finish = async (s: SelectedSlide, r: ActionResult) => {
        await stampSlides([r.slideId]);
        ids.set(s.id, r.slideId);
        await addEntry(change, r, r.updated?.title ?? s.title);
        const u = r.updated;
        if (u && host && plan && planHasSlide(plan, u.planSlideId)) {
          plan = applySlideUpdate(plan, u);
          patchMessage(host.id, (m) => (m.plan ? { plan: applySlideUpdate(m.plan, u) } : {}));
        }
      };
      const failed = (index: number, e: unknown) => notes.push(`Diapositive ${index} : échec (${e instanceof Error ? e.message : String(e)}).`);
      let error: string | undefined;
      try {
        if (type === 'convert') {
          const charter = await ensureCharter(profile, () => setSlideTask({ running: true, label: 'Ajout du masque In Extenso…', since }));
          const sources = (await Promise.all(todo.map((s) => readSource(s.id, charter)))).filter((x): x is Source => !!x);
          const writable = sources.filter((s) => !s.kept);
          const outline = await outlineSources({ settings, profile: charter, sources: writable, signal: controller.signal });
          // Sans plan d'ensemble : ni couverture ni intercalaire à refaire
          for (const o of outline.slides.values()) o.role = 'content';
          for (const s of sources) if (!outline.slides.has(s.sel.id)) outline.slides.set(s.sel.id, { role: 'content', title: s.sel.title, message: '', pattern: 'bullets' });
          await rewriteAll({
            sources,
            outline,
            profile: charter,
            signal: controller.signal,
            plan: () => plan,
            link: () => ({}),
            onStep: (k, s) => show(k + 1, s.sel.index),
            onDone: async (s, r) => {
              if (r.result) await finish(s.sel, r.result);
              if (r.kept) notes.push(`Diapositive ${s.sel.index} gardée telle quelle : ${r.kept}.`);
              else done++;
              if (r.inNotes) notes.push(`Diapositive ${s.sel.index} : texte d'origine complet dans les commentaires.`);
              if (r.dropped.length) notes.push(`Diapositive ${s.sel.index}, non repris : ${r.dropped.join(', ')}.`);
            },
            onError: (s, e) => failed(s.sel.index, e),
          });
        } else {
          for (const [k, s] of todo.entries()) {
            if (controller.signal.aborted) break;
            show(k + 1, s.index);
            try {
              const action: SlideAction = type === 'instruct' ? { type, text: text ?? '' } : { type };
              const tools = type === 'instruct' || type === 'regenerate' ? await slideTools([], controller.signal) : undefined;
              await finish(s, await runSlideAction(s, action, { settings, profile, plan, brief: briefOf(messages, 12000), attachments: conversationAttachments(messages), signal: controller.signal, tools }));
              done++;
            } catch (e) {
              if (!controller.signal.aborted) failed(s.index, e);
            }
          }
        }
      } catch (e) {
        if (!controller.signal.aborted) error = e instanceof Error ? e.message : String(e);
      } finally {
        if (type === 'convert') await removeStarter().catch(() => undefined);
        const skipped = targets.length - todo.length - locked.length;
        if (locked.length) notes.push(`${locked.length} protégée${locked.length > 1 ? 's' : ''}, non modifiée${locked.length > 1 ? 's' : ''}.`);
        if (skipped) notes.push(`${skipped} non concernée${skipped > 1 ? 's' : ''}.`);
        const entries = changesRef.current[change].entries.length;
        setSlideTask({ running: false, label: `${verb} : ${done} diapositive${done > 1 ? 's' : ''} sur ${targets.length}${controller.signal.aborted ? ' (arrêtée)' : ''}`, error, note: notes.join(' ') || undefined, ...(entries ? { change, undo: changesRef.current[change].entries[0].undo } : {}) });
        lastSlideResult.current = null;
        abortRef.current = null;
        slideTaskRef.current = false;
        setBusy(false);
        await selectSlides([...ids.values()]).catch(() => undefined);
        refreshSelection();
        lastBatch.current = { change: entries ? change : undefined, done };
      }
      return done > 0;
    },
    [busy, configured, profile, conversation.messages, settings, putChange, addEntry, rewriteAll, ensureCharter, slideTools, refreshSelection, briefOf]
  );

  // Demande sur plusieurs diapositives dans la conversation (« @diapo2,4-6 … »)
  useEffect(() => {
    batchEditRef.current = async (indexes, request, content) => {
      const at = new Date().toISOString();
      if (content !== undefined) setConversation((c) => ({ ...c, messages: [...c.messages, { id: newId(), role: 'user', content, createdAt: at, status: 'done' }] }));
      const all = inDocument ? await existingSlideIds() : [];
      const targets = (await Promise.all(indexes.filter((i) => all[i - 1]).map((i) => readSlide(all[i - 1])))).filter((s): s is SelectedSlide => !!s);
      const ok = !!targets.length && (await batchAction('instruct', targets, request));
      const { change, done } = lastBatch.current;
      const id = newId();
      const text = `${done} diapositive${done > 1 ? 's' : ''} modifiée${done > 1 ? 's' : ''} sur ${indexes.length} demandée${indexes.length > 1 ? 's' : ''}.`;
      setConversation((c) => ({
        ...c,
        messages: [...c.messages, { id, role: 'assistant', content: ok ? text : '', error: ok ? undefined : "Ces diapositives n'ont pas pu être modifiées : voir le message sous la conversation.", createdAt: new Date().toISOString(), status: ok ? 'done' : 'error', ...(ok && change ? { change } : {}) }],
      }));
      if (ok && change) putChange(change, (c) => ({ ...c!, panelId: id }));
    };
  }, [inDocument, batchAction, putChange]);

  // Accueil : état du document ouvert, lu une fois à l'ouverture du volet (sans IA)
  const greeted = useRef(false);
  useEffect(() => {
    if (greeted.current || !inDocument || !configured || !profile || busy) return;
    greeted.current = true;
    const messages = conversationRef.current.messages;
    // Travail déjà engagé sur ce document : pas de nouvel accueil
    if (messages.some((m) => m.plan || m.kind === 'welcome')) return;
    void scanDeck(profile)
      .then((scan) => {
        const g = greeting(scan);
        // Conversation commencée : seulement s'il y a quelque chose à proposer
        if (!g || busyRef.current || (conversationRef.current.messages.length && !g.offer)) return;
        const msg: Message = { id: newId(), role: 'assistant', kind: 'welcome', content: g.text, createdAt: new Date().toISOString(), status: 'done', ...(g.offer ? { offer: {} } : {}) };
        setConversation((c) => ({ ...c, messages: [...c.messages, msg] }));
      })
      .catch((e) => console.warn("Document non examiné à l'ouverture", e));
  }, [inDocument, configured, profile, busy]);

  const answerWelcome = useCallback(
    async (messageId: string | null, yes: boolean) => {
      if (busy || !profile || !configured) return;
      const now = () => new Date().toISOString();
      const id = newId();
      setConversation((c) => ({
        ...c,
        messages: [
          // Une proposition restée ouverte plus haut reçoit la même réponse
          ...c.messages.map((m) => (m.id === messageId || (m.offer && !m.offer.answer) ? { ...m, offer: { answer: yes ? ('yes' as const) : ('no' as const) } } : m)),
          { id: newId(), role: 'user', content: !messageId ? 'Scanne le document et mets-le à la charte.' : yes ? 'Oui, scanne le document et mets-le à la charte.' : 'Non, pas cette fois.', createdAt: now(), status: 'done' },
          { id, role: 'assistant', content: yes ? 'Lecture des diapositives…' : "Très bien, j'attends vos instructions.", createdAt: now(), status: yes ? 'streaming' : 'done' },
        ],
      }));
      if (!yes) return;

      const controller = new AbortController();
      abortRef.current = controller;
      setBusy(true);
      slideTaskRef.current = true;
      const t0 = performance.now();
      const say = (content: string) => patchMessage(id, { content });
      const buildId = `b${Date.now().toString(36)}`;
      const planMsg = newId();
      const change = newId();
      let started = false;
      let done = 0;
      const kept: string[] = [];
      const inNotes: string[] = [];
      const dropped: string[] = [];
      const failures: string[] = [];
      try {
        const charter = await ensureCharter(profile, () => say('Ajout du masque In Extenso au document…'));
        const slides = await readStructure();
        const sources = new Map<string, Source>();
        const messages = conversationRef.current.messages;
        for (const s of slides) {
          if (controller.signal.aborted) throw new DOMException('Arrêté', 'AbortError');
          if (s.ignored || s.kind === 'content' || (s.kind && s.kind !== 'added') || !s.filled && !s.kind || structuralRole(s, charter)) continue;
          if (planSlideOf(hostOfSlide(messages, s.planSlideId)?.plan, s.planSlideId)?.locked) continue;
          say(`Lecture de la diapositive ${s.index} sur ${slides.length}…`);
          const src = await readSource(s.id, charter);
          if (src) sources.set(s.id, src);
        }
        const list = [...sources.values()];
        if (!list.length) throw new Error('aucune diapositive à reprendre dans ce document');
        say(`${list.length} diapositive${list.length > 1 ? 's' : ''} à reprendre. Préparation du plan…`);
        const outline = await outlineSources({ settings, profile: charter, sources: list, signal: controller.signal });
        const built = planOf({
          slides,
          sources,
          outline,
          known: (x) => planSlideOf(hostOfSlide(messages, x)?.plan, x),
          profile: charter,
          name: '',
          buildId,
          revision: (messages.find((m) => m.id === latestPlanId(messages))?.plan?.revision ?? 0) + 1,
          model: settings.model,
        });
        let plan = built.plan;
        // Rattachées au plan avant d'être reprises : une diapositive rétablie y reste
        await tagSlides(built.taggings);
        await stampSlides(list.map((s) => s.sel.id));
        started = true;
        putChange(change, () => ({ id: change, hostId: planMsg, planBefore: plan, entries: [] }));
        setConversation((c) => ({ ...c, structure: undefined, messages: c.messages.flatMap((m) => (m.id === id ? [{ id: planMsg, role: 'assistant' as const, kind: 'plan' as const, content: '', plan, createdAt: now(), status: 'done' as const, model: settings.model }, m] : [m])) }));
        await rewriteAll({
          sources: list,
          outline,
          profile: charter,
          signal: controller.signal,
          plan: () => plan,
          link: (x) => ({ planId: built.planIds.get(x), buildId }),
          onStep: (k, s) => say(`Plan prêt. Reprise de la diapositive ${s.sel.index} (${k + 1} sur ${list.length})…`),
          onDone: async (s, r) => {
            const o = outline.slides.get(s.sel.id)!;
            const label = `diapositive ${s.sel.index} « ${o.title} »`;
            if (r.result) {
              await stampSlides([r.result.slideId]);
              await addEntry(change, r.result, o.title);
              const u = r.result.updated;
              if (u) {
                plan = applySlideUpdate(plan, u);
                patchMessage(planMsg, (m) => (m.plan ? { plan: applySlideUpdate(m.plan, u) } : {}));
              }
            }
            if (r.kept) kept.push(`- ${label} : ${r.kept}`);
            else done++;
            if (r.inNotes) inNotes.push(label);
            if (r.dropped.length) dropped.push(`- ${label} : ${r.dropped.join(', ')}`);
          },
          onError: (s, e) => failures.push(`- diapositive ${s.sel.index} : ${e instanceof Error ? e.message : String(e)}`),
        });
        const stopped = controller.signal.aborted;
        const ids = (await readStructure()).filter((s) => s.buildId === buildId).map((s) => s.id);
        patchMessage(planMsg, { built: { at: now(), revision: plan.revision, created: done, ms: Math.round(performance.now() - t0), todo: [], failed: [], slideIds: ids } });
        const rest = list.length - done - kept.length - failures.length;
        const report = [
          `${done ? `${done} diapositive${done > 1 ? 's' : ''} reprise${done > 1 ? 's' : ''} dans les modèles InexIA` : 'Aucune diapositive reprise dans les modèles InexIA'}, le plan est à jour.${stopped ? ` Arrêté à votre demande : ${rest} diapositive${rest > 1 ? 's' : ''} inchangée${rest > 1 ? 's' : ''}. Pour continuer, sélectionnez-les ensemble puis « Mettre à la charte ».` : ''}`,
          kept.length && `**Gardées dans leur forme d'origine**\n${kept.join('\n')}`,
          inNotes.length && `**Texte résumé**, original complet dans les commentaires du présentateur : ${inNotes.join(', ')}.`,
          dropped.length && `**Non repris**\n${dropped.join('\n')}`,
          failures.length && `**Échecs**, diapositives inchangées\n${failures.join('\n')}`,
          done > 0 && 'Relisez les chiffres avant diffusion.',
        ];
        patchMessage(id, { content: report.filter(Boolean).join('\n\n'), status: 'done', change });
        putChange(change, (c) => ({ ...c!, panelId: id }));
      } catch (e) {
        const stopped = controller.signal.aborted;
        // Rien n'a commencé : la proposition reste ouverte
        if (!started && messageId) patchMessage(messageId, { offer: {} });
        patchMessage(id, stopped ? { content: "Arrêté : aucune diapositive n'a été modifiée.", status: 'stopped' } : { content: '', status: 'error', error: `Reprise impossible : ${e instanceof Error ? e.message : String(e)}`, ...(started ? { change } : {}) });
        if (started) putChange(change, (c) => ({ ...c!, panelId: id }));
      } finally {
        await removeStarter().catch(() => undefined);
        abortRef.current = null;
        slideTaskRef.current = false;
        setBusy(false);
        const first = changesRef.current[change]?.entries[0];
        if (first) await goToSlide(first.slideId).catch(() => false);
        refreshSelection();
      }
    },
    [busy, profile, configured, settings, putChange, addEntry, rewriteAll, ensureCharter, refreshSelection]
  );

  const undoSlideAction = useCallback(async () => {
    if (slideTask?.change && changesRef.current[slideTask.change]) return undoChange(slideTask.change);
    if (slideTask?.revert && !busy) {
      try {
        const slideId = await slideTask.revert();
        setLayoutNotice(null);
        setSlideTask({ running: false, label: "Mise en page d'origine rétablie", slideId });
        refreshSelection();
      } catch (e) {
        setSlideTask({ running: false, label: 'Annulation impossible', error: e instanceof Error ? e.message : String(e) });
      }
      return;
    }
    if (!slideTask?.undo || !slideTask.slideId || busy) return;
    try {
      await undoAction(slideTask.slideId, slideTask.undo);
      setSlideTask({ running: false, label: 'Diapositive d\'origine rétablie' });
    } catch (e) {
      setSlideTask({ running: false, label: 'Annulation impossible', error: e instanceof Error ? e.message : String(e) });
    }
    refreshSelection();
  }, [slideTask, busy, refreshSelection, undoChange]);

  const dismissSlideTask = useCallback(() => {
    if (slideTask && !slideTask.running) setClosed({ task: slideTask });
    setSlideTask(null);
  }, [slideTask]);

  const removeCheck = useCallback((messageId: string) => setConversation((c) => ({ ...c, messages: c.messages.filter((m) => m.id !== messageId || m.kind !== 'check') })), []);
  const reviewSelected = useCallback(async () => {
    if (!selected || busy || !configured || template.status !== 'ready') return;
    const { id, index } = selected;
    const controller = new AbortController();
    abortRef.current = controller;
    setBusy(true);
    setLayoutNotice(null);
    setSlideTask({ running: true, label: 'Relecture de la diapositive', slideId: id, since: Date.now() });
    try {
      const r = await reviewSlide(id, reviewSettings, template.profile, controller.signal);
      setSlideTask(null);
      setLayoutNotice({ slideId: id, index, issues: r.issues, reviewed: true });
    } catch (e) {
      const stopped = controller.signal.aborted;
      setSlideTask({ running: false, label: stopped ? 'Relecture arrêtée' : 'Relecture impossible', error: stopped ? undefined : e instanceof Error ? e.message : String(e) });
    } finally {
      abortRef.current = null;
      setBusy(false);
    }
  }, [selected, busy, configured, template, reviewSettings]);

  const checkDeck = useCallback(async (only?: string[]) => {
    if (busy || !configured || template.status !== 'ready' || template.source !== 'document') return;
    setBusy(true);
    const id = newId();
    const msg: Message = { id, role: 'assistant', kind: 'check', content: '', createdAt: new Date().toISOString(), status: 'streaming' };
    // La nouvelle vérification remplace la précédente
    setConversation((c) => ({ ...c, updatedAt: msg.createdAt, messages: [...c.messages.filter((m) => m.kind !== 'check'), msg] }));
    try {
      const check = await checkPresentation(template.profile);
      const controller = new AbortController();
      abortRef.current = controller;
      const all = await existingSlideIds();
      const ids = only ? all.filter((x) => only.includes(x)) : all;
      if (only) {
        check.only = ids;
        check.slides = ids.length;
        check.issues = check.issues.filter((x) => ids.includes(x.slideId));
      }
      const progress = (n: number) => patchMessage(id, { content: `Relecture par l'IA : ${n} / ${ids.length} diapositives` });
      progress(0);
      // IA indisponible : les contrôles faits sans elle restent affichés
      const r = await reviewDeck(ids, reviewSettings, template.profile, { signal: controller.signal, onProgress: progress });
      ids.forEach((slideId) => check.issues.push(...(r.remarks.get(slideId) ?? []).map((x) => ({ ...x, slideId, index: all.indexOf(slideId) + 1 }))));
      check.ai = { read: r.remarks.size, asked: r.asked, failed: r.failed, error: r.error, cost: r.cost, stopped: controller.signal.aborted };
      patchMessage(id, { check, content: '', status: 'done' });
    } catch (e) {
      patchMessage(id, { status: 'error', error: e instanceof Error ? e.message : String(e) });
    } finally {
      abortRef.current = null;
      setBusy(false);
    }
  }, [busy, template, configured, reviewSettings]);

  const fixCheckFonts = useCallback(
    async (messageId: string) => {
      const report = conversation.messages.find((m) => m.id === messageId)?.check;
      if (!report || busy || template.status !== 'ready') return;
      setBusy(true);
      patchMessage(messageId, { status: 'streaming' });
      try {
        await fixFonts(report);
        const check = await checkPresentation(template.profile);
        // Les remarques de l'IA restent valables : seule la police a changé
        check.issues.push(...report.issues.filter((i) => i.kind === 'visual' || i.kind === 'finish'));
        patchMessage(messageId, { check: { ...check, ai: report.ai }, status: 'done' });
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
      const off = userSettings.connectorsOff.includes(id) ? userSettings.connectorsOff.filter((x) => x !== id) : [...userSettings.connectorsOff, id];
      updateSettings({ ...userSettings, connectorsOff: off });
    },
    [userSettings, updateSettings]
  );
  const recheckAccess = useCallback(async () => {
    await Promise.all([refreshConnectors(), loadSkill(conversationRef.current.skill)]);
  }, [refreshConnectors, loadSkill]);

  const value = useMemo<Store>(
    () => ({ view, setView, settings: userSettings, live: settings, services, recheckAccess, configured, skills, refreshSkills, skill, pickSkill, goWithout, giveValues, updateSettings, conversation, busy, send, stop, retry, newConversation, openConversation, serverConfig, library, models, modelBlocker, budget, template, refreshTemplate, setRoleOverride, reviewTemplate, reviewing, regeneratePlan, updatePlan, building, buildBlocker, createSlides, builtSlides, deleteBuilt, goToSlide, replacePhoto, selected, slideTask, slideAction, multi, batchAction, answerWelcome, undoSlideAction, dismissSlideTask, checkDeck, reviewSelected, fixLayout, removeCheck, fixCheckFonts, connectors, refreshConnectors, loginConnector, logoutConnector, toggleConnector, changes, undoChange, planProgress, manualEdits, checkManualImpact, dismissManualEdit, syncSlideToPlan, applyManualEdit, undoManualEdit, isLocked, inPlan, setSlideLock, structureNotice, dismissStructure, undoStructure, proposal, proposeFor, applyProposal, dismissProposal, layoutNotice, dismissLayout, closed, closeMessages, reopenMessages, applyStructure, autoAsk, requestAutoApply, cancelAutoApply, confirmAutoApply }),
    [view, userSettings, settings, services, recheckAccess, configured, skills, refreshSkills, skill, pickSkill, goWithout, giveValues, updateSettings, conversation, busy, send, stop, retry, newConversation, openConversation, serverConfig, library, models, modelBlocker, budget, template, refreshTemplate, setRoleOverride, reviewTemplate, reviewing, regeneratePlan, updatePlan, building, buildBlocker, createSlides, builtSlides, deleteBuilt, replacePhoto, selected, slideTask, slideAction, multi, batchAction, answerWelcome, undoSlideAction, dismissSlideTask, checkDeck, reviewSelected, fixLayout, removeCheck, fixCheckFonts, connectors, refreshConnectors, loginConnector, logoutConnector, toggleConnector, changes, undoChange, planProgress, manualEdits, checkManualImpact, dismissManualEdit, syncSlideToPlan, applyManualEdit, undoManualEdit, isLocked, inPlan, setSlideLock, structureNotice, dismissStructure, undoStructure, proposal, proposeFor, applyProposal, dismissProposal, layoutNotice, dismissLayout, closed, closeMessages, reopenMessages, applyStructure, autoAsk, requestAutoApply, cancelAutoApply, confirmAutoApply]
  );

  return <Ctx.Provider value={value}>{children}</Ctx.Provider>;
}

export function useStore(): Store {
  const s = useContext(Ctx);
  if (!s) throw new Error('useStore hors de StoreProvider');
  return s;
}
