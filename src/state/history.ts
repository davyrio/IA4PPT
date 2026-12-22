import { getDocSetting, setDocSetting } from '../office/documentSettings';
import type { Conversation } from './conversation';

/**
 * Historique des conversations, sur ce poste (localStorage) : la liste pour y revenir, et le
 * lien conversation ↔ document. Le document garde aussi sa conversation (réglages du document),
 * mais ceux-ci ne sont conservés que si le fichier est enregistré ensuite : l'historique local
 * permet de la retrouver par l'identifiant du document ou son chemin.
 */
const INDEX = 'inexia.history';
const ITEM = 'inexia.conv.';
const DOC_ID = 'inexia.docId';
const KEEP = 30;

export interface HistoryEntry {
  id: string;
  title: string;
  updatedAt: string;
  messages: number;
  /** Document de la conversation (identifiant technique, chemin et nom du fichier) */
  docId?: string;
  docUrl?: string;
  docName?: string;
}

const read = <T>(key: string, fallback: T): T => {
  try {
    const raw = localStorage.getItem(key);
    return raw ? (JSON.parse(raw) as T) : fallback;
  } catch {
    return fallback;
  }
};

export function listHistory(): HistoryEntry[] {
  return read<HistoryEntry[]>(INDEX, []).sort((a, b) => b.updatedAt.localeCompare(a.updatedAt));
}

export function loadFromHistory(id: string): Conversation | undefined {
  const c = read<Conversation | null>(ITEM + id, null);
  return c && Array.isArray(c.messages) ? c : undefined;
}

export function removeFromHistory(id: string) {
  localStorage.removeItem(ITEM + id);
  localStorage.setItem(INDEX, JSON.stringify(listHistory().filter((e) => e.id !== id)));
}

/** Adresse du fichier lue à jour (Office.context.document.url ne change pas après un enregistrement) */
let liveUrl: string | undefined;

/**
 * Relit l'adresse du fichier ouvert ; si elle a changé (document enregistré depuis l'ouverture
 * du volet), les conversations de ce document dans l'historique la reçoivent.
 */
export async function refreshDocumentUrl(): Promise<void> {
  if (typeof Office === 'undefined' || !Office.context?.document?.getFilePropertiesAsync) return;
  const url = await new Promise<string>((resolve) =>
    Office.context.document.getFilePropertiesAsync((r) => resolve(r.status === Office.AsyncResultStatus.Succeeded ? (r.value?.url ?? '') : ''))
  );
  if (!url || url === liveUrl) return;
  liveUrl = url;
  const doc = documentIdentity();
  if (!doc.docId) return;
  const index = listHistory();
  let changed = false;
  for (const e of index) {
    if (e.docId === doc.docId && e.docUrl !== doc.docUrl) {
      e.docUrl = doc.docUrl;
      e.docName = doc.docName;
      changed = true;
    }
  }
  if (changed) {
    try {
      localStorage.setItem(INDEX, JSON.stringify(index));
    } catch {
      /* stockage plein */
    }
  }
}

/** Identité du document ouvert : identifiant gardé dans le document, chemin du fichier. */
export function documentIdentity(): { docId?: string; docUrl?: string; docName?: string } {
  let docId: string | undefined;
  let docUrl: string | undefined;
  try {
    if (typeof Office !== 'undefined' && Office.context?.document) {
      docId = getDocSetting<string>(DOC_ID);
      if (!docId) {
        docId = Math.random().toString(36).slice(2, 10) + Date.now().toString(36);
        setDocSetting(DOC_ID, docId);
      }
      docUrl = liveUrl || Office.context.document.url || undefined;
    }
  } catch {
    /* hors d'Office */
  }
  const last = docUrl?.split(/[\\/]/).pop()?.split('?')[0];
  let docName = last?.replace(/\.pptx?$/i, '');
  try {
    if (docName) docName = decodeURIComponent(docName);
  } catch {
    /* nom laissé tel quel */
  }
  return { docId, docUrl, docName };
}

export function titleOf(c: Conversation): string {
  const first = c.messages.find((m) => m.role === 'user')?.content.trim() ?? '';
  const plan = c.messages.find((m) => m.plan)?.plan?.title;
  const t = plan || first.split('\n')[0] || 'Conversation sans titre';
  return t.length > 80 ? `${t.slice(0, 77)}…` : t;
}

/** Enregistre la conversation dans l'historique (les plus anciennes sont oubliées). */
export function saveToHistory(c: Conversation, doc = documentIdentity()) {
  if (!c.messages.length) return;
  const entry: HistoryEntry = { id: c.id, title: titleOf(c), updatedAt: c.updatedAt, messages: c.messages.length, ...doc };
  const index = [entry, ...listHistory().filter((e) => e.id !== c.id)];
  for (const old of index.slice(KEEP)) localStorage.removeItem(ITEM + old.id);
  let kept = index.slice(0, KEEP);
  // Stockage plein : on libère les plus anciennes jusqu'à ce que l'écriture passe
  for (;;) {
    try {
      localStorage.setItem(ITEM + c.id, JSON.stringify(c));
      localStorage.setItem(INDEX, JSON.stringify(kept));
      return;
    } catch {
      const last = kept[kept.length - 1];
      if (!last || last.id === c.id) return;
      localStorage.removeItem(ITEM + last.id);
      kept = kept.slice(0, -1);
    }
  }
}

/** Dernière conversation de ce document dans l'historique (document non enregistré depuis). */
export function conversationForDocument(doc = documentIdentity()): Conversation | undefined {
  const hit = listHistory().find((e) => (doc.docId && e.docId === doc.docId) || (doc.docUrl && e.docUrl === doc.docUrl));
  return hit ? loadFromHistory(hit.id) : undefined;
}

/** Le document d'origine peut-il être ouvert depuis le volet ? (fichier en ligne uniquement) */
export function canOpenDocument(url?: string): url is string {
  return !!url && /^https:\/\//i.test(url);
}

/**
 * Ouvre le document d'une conversation. Le volet ne peut pas ouvrir un fichier local : seul un
 * fichier OneDrive ou SharePoint (https) s'ouvre, dans le navigateur, qui propose ensuite
 * « Ouvrir dans l'application de bureau ».
 */
export function openDocument(url: string) {
  if (typeof Office !== 'undefined' && Office.context?.ui?.openBrowserWindow) Office.context.ui.openBrowserWindow(url);
  else window.open(url, '_blank', 'noopener');
}

/** Cette entrée concerne-t-elle le document ouvert ? */
export function isCurrentDocument(e: Pick<HistoryEntry, 'docId' | 'docUrl'>, doc = documentIdentity()): boolean {
  return !!((doc.docId && e.docId === doc.docId) || (doc.docUrl && e.docUrl === doc.docUrl));
}
