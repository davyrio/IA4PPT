import type { JournalEntry, Mail, MailAction } from './types';

/**
 * Cartes sous une réponse. Elles contiennent des mails : gardées en mémoire du volet, jamais
 * enregistrées. Rien ne se fait dans Outlook avant le clic de l'utilisateur sur la carte.
 */
export type DraftMode = 'new' | 'reply' | 'replyAll' | 'forward' | 'edit';
export type Group = 'vous' | 'assistant' | 'bruit';

export interface Repeat {
  every: 'day' | 'week' | 'month';
  /** Date de fin AAAA-MM-JJ */
  until?: string;
}

export type Card = { id: string } & (
  | { kind: 'draft'; mode: DraftMode; mail?: Mail; subjects: string[]; to: string[]; cc: string[]; body: string; points: string[]; notes: string[]; /** Destinataires d'une réponse */ reached: string[]; opened?: string; openError?: string }
  | { kind: 'action'; action: MailAction; mails: Mail[]; folder?: { id: string; path: string }; reason: string; entry?: JournalEntry; failed?: number }
  | { kind: 'triage'; rows: { mail: Mail; group: Group; reason: string }[]; criteria: string; scope: string; gone: string[] }
  | { kind: 'event'; subject: string; start: string; end: string; people: string[]; place: string; body: string; repeat?: Repeat; conflicts: string[]; notes: string[]; focus: boolean }
  | { kind: 'style'; general: string; clients: string; colleagues: string; findings: string[]; mails: Mail[]; saved?: boolean }
  | { kind: 'search'; text: string; count: number; more: boolean }
  | { kind: 'calendars'; text: string; unread: string[] }
);

export const ACTION_LABEL: Record<MailAction, [string, string, string]> = {
  archive: ['Archiver', 'archivé', 'archivés'],
  move: ['Déplacer', 'déplacé', 'déplacés'],
  flag: ['Marquer pour suivi', 'marqué pour suivi', 'marqués pour suivi'],
  unflag: ['Retirer le suivi', 'sans suivi', 'sans suivi'],
  read: ['Marquer comme lu', 'marqué comme lu', 'marqués comme lus'],
  unread: ['Marquer comme non lu', 'marqué comme non lu', 'marqués comme non lus'],
  delete: ['Mettre à la corbeille', 'mis à la corbeille', 'mis à la corbeille'],
};
export const REPEAT_LABEL = { day: 'chaque jour ouvré', week: 'chaque semaine', month: 'chaque mois' } as const;
