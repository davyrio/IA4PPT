import { getDocSetting, setDocSetting } from '../office/documentSettings';
import type { PlacedPhoto } from '../images/insert';
import type { PlanDoc } from '../planner/plan';
import { Attachment, attachmentStub } from '../llm/attachments';
import type { WebSource } from '../llm/client';
import type { CheckReport } from '../edit/check';
import type { ToolUse } from '../connectors/tools';
import { conversationForDocument, saveToHistory } from './history';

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
  /** Carte de plan : `plan` est rempli une fois le plan prêt (le texte reprend ses notes) */
  /** « welcome » : accueil à l'ouverture d'un document */
  kind?: 'plan' | 'check' | 'welcome';
  /** Reprise du document proposée (accueil) et réponse de l'utilisateur */
  offer?: { answer?: 'yes' | 'no' };
  plan?: PlanDoc;
  /** Vérification de conformité de la présentation (carte « check ») */
  check?: CheckReport;
  /** Dernière création des diapositives à partir de ce plan */
  built?: BuildSummary;
  /** Fichiers joints (message utilisateur) ; le document n'en garde que le nom */
  attachments?: Attachment[];
  /** Sources web consultées pour cette réponse */
  sources?: WebSource[];
  /** Recherche web en cours */
  searching?: boolean;
  /** Outils des connecteurs consultés pour cette réponse (résultats gardés en mémoire seulement) */
  tools?: ToolUse[];
  /** Modification de diapositives annulable depuis ce message (ensemble gardé en mémoire du volet) */
  change?: string;
  /** Des données du Skill manquent : la carte propose de les fournir ou de continuer sans */
  needs?: boolean;
  /** Outlook : mail cité sous chaque repère de la réponse (« m2 » → identifiant), sans son contenu */
  refs?: Record<string, string>;
  /** Réflexion du modèle pendant la réponse (dernière phrase, effacée à la fin) */
  thinking?: string;
}

export interface SlideRef {
  title: string;
  slideId: string;
}

export interface BuildSummary {
  at: string;
  revision: number;
  created: number;
  /** Diapositives protégées reprises telles quelles */
  kept?: number;
  ms: number;
  /** Diapositives contenant « [à compléter] » (anciennes versions : titres seuls) */
  todo: (SlideRef | string)[];
  /** Chiffres écrits par l'IA et introuvables dans les données connues */
  unsourced?: (SlideRef & { numbers: string[] })[];
  failed: (Partial<SlideRef> & { title: string; error: string })[];
  stopped?: boolean;
  /** Création interrompue (arrêt ou erreur) : diapositives créées jusque-là */
  interrupted?: boolean;
  /** Diapositives de la série, dans l'ordre (pour la remplacer ou la supprimer) */
  slideIds?: string[];
  /** Sources web consultées pendant la rédaction */
  sources?: WebSource[];
  /** Zones d'image des diapositives créées (photo posée, à changer depuis le volet) */
  images?: (PlacedPhoto & { slideTitle: string })[];
}

export interface Conversation {
  id: string;
  createdAt: string;
  updatedAt: string;
  messages: Message[];
  /** Skill choisi pour cette conversation (`code` : brouillon à l'essai) */
  skill?: { id: string; name: string; code?: string };
  /** Données du Skill dont l'utilisateur a accepté de se passer */
  waived?: string[];
  /** Ordre des diapositives au dernier passage, pour reporter ajouts, déplacements et suppressions */
  structure?: string[];
  /** Coût estimé des appels au modèle pour cette conversation (dollars) */
  cost?: number;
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
  const inDoc = getDocSetting<Conversation>(KEY);
  const docSaved = inDoc && Array.isArray(inDoc.messages) ? inDoc : undefined;
  // Copie locale du même document, plus récente si le fichier n'a pas été enregistré depuis
  const local = conversationForDocument();
  const saved = !docSaved ? local : local && local.id === docSaved.id && local.updatedAt > docSaved.updatedAt ? local : docSaved;
  if (!saved) return emptyConversation();
  // Une réponse interrompue par la fermeture du volet n'est plus « en cours »
  return {
    ...saved,
    messages: saved.messages.map((m) => (m.status === 'streaming' ? { ...m, status: 'stopped' } : m)),
  };
}

export function saveConversation(c: Conversation): void {
  const messages = c.messages
    // Accueil resté sans suite : refait à la prochaine ouverture, selon l'état du document
    .filter((m, i) => m.status !== 'streaming' && (m.kind !== 'welcome' || i < c.messages.length - 1))
    .slice(-MAX_MESSAGES)
    .map((m) => (m.attachments?.length ? { ...m, attachments: m.attachments.map(attachmentStub) } : m));
  setDocSetting(KEY, { ...c, messages });
  saveToHistory({ ...c, messages });
}

/** Conversation reprise depuis l'historique : les réponses interrompues ne sont plus « en cours ». */
export function resumed(c: Conversation): Conversation {
  return { ...c, messages: c.messages.map((m) => (m.status === 'streaming' ? { ...m, status: 'stopped' as const } : m)) };
}
