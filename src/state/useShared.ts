import { Dispatch, MutableRefObject, SetStateAction, useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { appName } from '../apps/current';
import { connectorLogin, connectorLogout, listUserConnectors, UserConnector } from '../connectors/client';
import { setDataScope } from '../data/session';
import { LLMClient, LLMModel } from '../llm/client';
import { Budget, fetchBudget, onUsage } from '../llm/usage';
import { setActiveSkill } from '../skills/active';
import { fetchSkill, fetchSkills, SkillAccessError } from '../skills/client';
import { serviceChanges, serviceGaps, withSkill } from '../skills/services';
import { conversationAttachments } from '../skills/session';
import type { SkillDef, SkillSummary } from '../skills/types';
import type { Conversation } from './conversation';
import { eligibleModels, fetchServerConfig, ServerConfig } from './serverConfig';
import { isConfigured, LLMSettings, loadSettings, saveSettings } from './settings';

/** Skill de la conversation ; `error` : il n'est plus proposé, ou serveur injoignable */
export interface ActiveSkill {
  ref: NonNullable<Conversation['skill']>;
  def?: SkillDef;
  error?: string;
}

/** États créés par l'application elle-même : ses fonctions s'en servent directement. */
export interface Held {
  conversation: Conversation;
  setConversation: Dispatch<SetStateAction<Conversation>>;
  conversationRef: MutableRefObject<Conversation>;
  connectorsRef: MutableRefObject<UserConnector[] | null | undefined>;
  activeSkill: MutableRefObject<SkillDef | undefined>;
}

export type Shared = ReturnType<typeof useShared>;

/**
 * État commun aux applications : réglages, modèles, budget, conversation, Skill choisi et connecteurs.
 * Chaque application y ajoute sa façon de répondre et ses actions (diapositives, mails…).
 */
export function useShared({ conversation, setConversation, conversationRef, connectorsRef, activeSkill }: Held) {
  const [userSettings, setSettings] = useState<LLMSettings>(loadSettings);
  const userRef = useRef(userSettings);
  userRef.current = userSettings;
  const configured = isConfigured(userSettings);
  const updateSettings = useCallback((s: LLMSettings) => {
    saveSettings(s);
    setSettings(s);
  }, []);
  const [connectors, setConnectors] = useState<UserConnector[] | null | undefined>(undefined);
  connectorsRef.current = connectors;
  const markLoggedOut = useCallback((id: string) => setConnectors((cs) => cs?.map((c) => (c.id === id ? { ...c, connected: false } : c))), []);
  const [budget, setBudget] = useState<Budget | null | undefined>(undefined);
  const [serverConfig, setServerConfig] = useState<ServerConfig | null | undefined>(undefined);
  const [skills, setSkills] = useState<SkillSummary[] | null | undefined>(undefined);
  const refreshSkills = useCallback(() => fetchSkills().then(setSkills, () => setSkills(null)), []);
  // Skill de la conversation : relu quand il change et avant chaque réponse (l'administrateur a pu le modifier)
  const skillRef = conversation.skill;
  const [skillDef, setSkillDef] = useState<{ id: string; def?: SkillDef; error?: string } | null>(null);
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
  }, [activeSkill]);
  useEffect(() => {
    void loadSkill(skillRef);
  }, [skillRef?.id, skillRef?.code, loadSkill]); // eslint-disable-line react-hooks/exhaustive-deps
  const skill = useMemo<ActiveSkill | null>(() => (skillRef ? { ref: skillRef, def: skillDef?.id === skillRef.id ? skillDef.def : undefined, error: skillDef?.id === skillRef.id ? skillDef.error : undefined } : null), [skillRef, skillDef]);
  // Connecteurs et recherche web voulus par le Skill : jamais enregistrés dans les réglages
  const settings = useMemo(() => withSkill(userSettings, skill?.def, connectors), [userSettings, skill, connectors]);
  const services = useMemo(() => ({ ...serviceChanges(userSettings, skill?.def, connectors), gaps: serviceGaps(skill?.def, connectors) }), [userSettings, skill, connectors]);
  const pickSkill = useCallback((s: Pick<SkillSummary, 'id' | 'name' | 'code' | 'enabled'> | null) => {
    const skill = s ? { id: s.id, name: s.name, ...(s.enabled ? {} : { code: s.code }) } : undefined;
    // Posé tout de suite : la demande peut partir dans la foulée (« /Skill demande »)
    conversationRef.current = { ...conversationRef.current, skill, waived: undefined };
    setConversation((c) => ({ ...c, updatedAt: new Date().toISOString(), skill, waived: undefined }));
  }, [conversationRef, setConversation]);
  // Données des calculs : classeurs et balances de cette conversation seulement
  useEffect(() => setDataScope(conversation.id, conversationAttachments(conversation.messages)), [conversation.id, conversation.messages]);
  const [userModels, setUserModels] = useState<LLMModel[] | null>(null);

  // Configuration du serveur (modèles autorisés) : au démarrage puis toutes les 5 minutes
  useEffect(() => {
    const load = () => {
      fetchServerConfig().then(setServerConfig);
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
  const modelBlocker = models && !models.length ? `Aucun modèle de votre clé n'est autorisé pour ${appName}. Demandez à l'administrateur InexIA d'en ouvrir un.` : null;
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
    [refreshBudget, setConversation]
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
  }, [refreshConnectors, loadSkill, conversationRef]);

  return {
    userRef,
    /** Réglages de l'utilisateur, seuls enregistrés */
    userSettings,
    /** Réglages appliqués (Skill compris) */
    settings,
    configured,
    updateSettings,
    conversation,
    connectors,
    setConnectors,
    markLoggedOut,
    refreshConnectors,
    loginConnector,
    logoutConnector,
    toggleConnector,
    loadSkill,
    services,
    skills,
    refreshSkills,
    skill,
    pickSkill,
    recheckAccess,
    serverConfig,
    models,
    modelBlocker,
    budget,
  };
}
