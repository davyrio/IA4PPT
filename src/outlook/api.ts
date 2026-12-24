import { currentApp } from '../apps/current';
import { sessionId } from '../connectors/client';
import { inOffice } from '../office/host';
import type { Account, ActionResult, Agenda, Folder, JournalEntry, Mail, MailAction, MailFile, MailList, Person, Schedule } from './types';

/** Boîte et compte Microsoft, par le serveur InexIA (server/mail.ts, server/microsoft.ts). */

export class MailError extends Error {
  constructor(message: string, readonly status: number, readonly needsLogin = false) {
    super(message);
  }
}

async function api<T>(path: string, o: { body?: unknown; signal?: AbortSignal } = {}): Promise<T> {
  let res: Response;
  try {
    res = await fetch(`${import.meta.env.BASE_URL}api/${path}`, {
      method: o.body === undefined ? 'GET' : 'POST',
      cache: 'no-store',
      signal: o.signal,
      headers: { 'Content-Type': 'application/json', 'X-Inexia-Session': sessionId(), 'X-Inexia-App': currentApp },
      body: o.body === undefined ? undefined : JSON.stringify(o.body),
    });
  } catch (e) {
    if (e instanceof DOMException && e.name === 'AbortError') throw e;
    throw new MailError('Serveur InexIA injoignable.', 0);
  }
  const data = (await res.json().catch(() => ({}))) as { error?: string; needsLogin?: boolean };
  if (!res.ok) throw new MailError(data.error || `Erreur ${res.status}`, res.status, !!data.needsLogin);
  return data as T;
}

const query = (q: Record<string, string | number | boolean | undefined>) => new URLSearchParams(Object.entries(q).flatMap(([k, v]) => (v === undefined || v === '' || v === false ? [] : [[k, v === true ? '1' : String(v)]]))).toString();

export const account = () => api<Account>('microsoft/me');
export const logout = () => api('microsoft/logout', { body: {} });

export interface SearchQuery {
  text?: string;
  from?: string;
  to?: string;
  subject?: string;
  after?: string;
  before?: string;
  unread?: boolean;
  files?: boolean;
  folder?: string;
  max?: number;
}
export const getThread = (id: string, signal?: AbortSignal) => api<MailList & { current: string }>(`mail/thread?${query({ id })}`, { signal });
export const getMessage = (id: string, signal?: AbortSignal) => api<Mail>(`mail/message?${query({ id })}`, { signal });
export const searchMails = (q: SearchQuery, signal?: AbortSignal) => api<MailList>(`mail/search?${query({ ...q })}`, { signal });
export const sentMails = (max: number, signal?: AbortSignal) => api<MailList>(`mail/sent?${query({ max })}`, { signal });
export const getFolders = (signal?: AbortSignal) => api<{ folders: Folder[] }>('mail/folders', { signal }).then((r) => r.folders);
export type FileContent = MailFile & { base64?: string; error?: string; mail?: { subject: string; from: Person; at: string; html: string } };
export const getFile = (message: string, id: string, signal?: AbortSignal) => api<FileContent>(`mail/file?${query({ message, id })}`, { signal });
export const getAgenda = (start: Date, end: Date, signal?: AbortSignal, mine = false) => api<Agenda>(`mail/agenda?${query({ start: start.toISOString(), end: end.toISOString(), mine })}`, { signal });
export const getSchedules = (people: string[], start: Date, end: Date, signal?: AbortSignal) => api<{ schedules: Schedule[] }>('mail/schedules', { body: { people, start, end }, signal }).then((r) => r.schedules);
export const act = (action: MailAction, ids: string[], folder?: string) => api<ActionResult>('mail/action', { body: { action, ids, folder } });
export const undo = (id: string) => api<ActionResult>('mail/undo', { body: { id } });
export const getJournal = () => api<{ entries: JournalEntry[] }>('mail/journal').then((r) => r.entries);
export const ewsId = (id: string) => api<{ id: string }>(`mail/ews-id?${query({ id })}`).then((r) => r.id);

// ——— Connexion ———

const url64 = (b: Uint8Array) => btoa(String.fromCharCode(...b)).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
const random = () => url64(crypto.getRandomValues(new Uint8Array(32)));

interface Back {
  type: string;
  code: string;
  state: string;
  error: string;
  message: string;
}

const CLOSED = 'Fenêtre de connexion fermée avant la fin. Si Microsoft y affichait un message, il en donne la raison.';

/**
 * Fenêtre de connexion : rend le message de /auth-callback. Selon la version d'Outlook, il arrive par
 * Office ou directement par le navigateur : les deux sont écoutés. Un message d'une autre connexion est ignoré.
 */
function loginWindow(url: string, state: string): Promise<Back> {
  return new Promise((resolve, reject) => {
    let close = () => {};
    let timer = 0;
    const stop = () => {
      window.clearInterval(timer);
      window.removeEventListener('message', on);
    };
    const receive = (m: Back) => {
      if (m?.type !== 'inexia-microsoft' || m.state !== state) return;
      stop();
      resolve(m);
      close();
    };
    const fail = (text: string) => {
      stop();
      reject(new Error(text));
    };
    // Le message peut arriver juste après la fermeture
    const closed = () => window.setTimeout(() => fail(CLOSED), 600);
    const on = (e: MessageEvent) => {
      if (e.origin === location.origin) receive(e.data as Back);
    };
    window.addEventListener('message', on);

    if (inOffice() && Office.context.ui?.displayDialogAsync) {
      Office.context.ui.displayDialogAsync(new URL(url, location.origin).href, { height: 70, width: 40, promptBeforeOpen: false }, (r) => {
        if (r.status !== Office.AsyncResultStatus.Succeeded) return fail(`Fenêtre de connexion impossible à ouvrir (${r.error.message}).`);
        const dialog = r.value;
        close = () => dialog.close();
        dialog.addEventHandler(Office.EventType.DialogMessageReceived, (a) => {
          // Seule notre page de retour est écoutée
          if (!('message' in a) || (a.origin && a.origin !== location.origin)) return;
          try {
            receive(JSON.parse(a.message) as Back);
          } catch {
            /* message d'une autre page */
          }
        });
        dialog.addEventHandler(Office.EventType.DialogEventReceived, (a) => {
          const code = 'error' in a ? a.error : 0;
          if (code === 12006) closed();
          else fail(`Fenêtre de connexion interrompue (code Office ${code}).`);
        });
      });
      return;
    }
    const popup = window.open(url, 'inexia-microsoft', 'width=540,height=720');
    if (!popup) return fail('Fenêtre de connexion bloquée par le navigateur : autorisez-la, puis recommencez.');
    close = () => popup.close();
    timer = window.setInterval(() => {
      if (!popup.closed) return;
      window.clearInterval(timer);
      closed();
    }, 700);
  });
}

/** Refus de Microsoft qui signifie que l'adresse de retour est déclarée « Web » : le serveur échange le code. */
const WEB_REDIRECT = /AADSTS(9002326|7000218|9002327)/;

export async function login(): Promise<Account> {
  const verifier = random();
  const state = random();
  const challenge = url64(new Uint8Array(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(verifier))));
  const m = await loginWindow(`${import.meta.env.BASE_URL}auth-start.html?${query({ state, challenge })}`, state);
  if (m.error) throw new Error(m.error === 'access_denied' ? 'Accès refusé dans la fenêtre Microsoft.' : m.message.split('Trace ID')[0].trim() || 'Connexion refusée par Microsoft.');
  const s = await api<{ clientId: string; tokenUrl: string; scope: string; redirectUri: string }>('microsoft/settings');
  let token: { access_token?: string; error_description?: string } = {};
  try {
    const res = await fetch(s.tokenUrl, { method: 'POST', body: new URLSearchParams({ client_id: s.clientId, grant_type: 'authorization_code', code: m.code, code_verifier: verifier, redirect_uri: s.redirectUri, scope: s.scope }) });
    token = await res.json();
  } catch {
    /* réponse illisible depuis le navigateur : le serveur essaie */
  }
  if (token.access_token) return api<Account>('microsoft/login', { body: { accessToken: token.access_token } });
  if (token.error_description && !WEB_REDIRECT.test(token.error_description)) throw new Error(token.error_description.split('Trace ID')[0].trim());
  return api<Account>('microsoft/login', { body: { code: m.code, verifier } });
}
