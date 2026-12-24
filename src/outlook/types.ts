/** Types de la messagerie, partagés par le volet Outlook et le serveur (aucune dépendance). */

/** Règles fixées par l'administration pour Outlook (config/outlook.yaml). */
export interface OutlookRules {
  /** Déplacement vers les éléments supprimés permis */
  allowDelete: boolean;
  /** Mails au plus par action confirmée */
  maxBatch: number;
  /** Charte rédactionnelle du cabinet, donnée à l'IA avec le style personnel */
  charter: string;
  /** Domaines internes, en plus de celui de l'utilisateur */
  internalDomains: string[];
}

export const DEFAULT_RULES: OutlookRules = { allowDelete: false, maxBatch: 50, charter: '', internalDomains: [] };

export interface Person {
  name: string;
  address: string;
}

export interface MailFile {
  id: string;
  name: string;
  type: string;
  size: number;
  /** Image de signature ou insérée dans le texte */
  inline: boolean;
  /** file : fichier ; mail : message joint ; link : lien vers un fichier en ligne */
  kind: 'file' | 'mail' | 'link';
}

export interface Mail {
  id: string;
  conversationId: string;
  subject: string;
  from: Person;
  to: Person[];
  cc: Person[];
  /** Date de réception (ISO, UTC) */
  at: string;
  preview: string;
  unread: boolean;
  flagged: boolean;
  hasFiles: boolean;
  important: boolean;
  folderId: string;
  webLink: string;
  /** Texte propre à ce message, en HTML, sans l'historique cité */
  html?: string;
  files?: MailFile[];
  meeting?: Meeting;
}

/** Rendez-vous porté par une invitation, une réponse ou une annulation */
export interface Meeting {
  subject: string;
  start: string;
  end: string;
  allDay: boolean;
  location: string;
  organizer: Person;
  attendees: Person[];
}

export interface MailList {
  mails: Mail[];
  /** D'autres résultats existent au-delà de ceux renvoyés */
  more: boolean;
}

export interface Folder {
  id: string;
  /** Chemin lisible : « Boîte de réception / Clients » */
  path: string;
  unread: number;
}

export type MailAction = 'archive' | 'move' | 'flag' | 'unflag' | 'read' | 'unread' | 'delete';

export interface JournalEntry {
  id: string;
  at: string;
  action: MailAction;
  /** Dossier d'arrivée, en clair */
  target?: string;
  items: { id: string; subject: string; folderId: string; unread: boolean; flagged: boolean }[];
  undone?: string;
}

export interface ActionResult {
  entry?: JournalEntry;
  done: string[];
  failed: { id: string; error: string }[];
}

export interface CalendarEvent {
  id: string;
  subject: string;
  /** ISO, UTC */
  start: string;
  end: string;
  allDay: boolean;
  /** free, tentative, busy, oof, workingElsewhere */
  showAs: string;
  location: string;
  organizer: Person;
  attendees: Person[];
  calendar: string;
  /** Dans un calendrier de l'utilisateur, pas dans celui qu'un collègue partage */
  mine: boolean;
  preview: string;
}

export interface Agenda {
  events: CalendarEvent[];
  /** Calendriers trouvés, et s'ils ont vraiment été lus */
  calendars: { name: string; owner: string; mine: boolean; read: boolean; error?: string }[];
}

export interface Schedule {
  person: string;
  busy: { start: string; end: string; status: string }[];
  error?: string;
}

export interface Account {
  ready: boolean;
  connected: boolean;
  name?: string;
  email?: string;
  connectedAt?: string;
  rights?: { read: boolean; write: boolean; calendar: boolean };
}
