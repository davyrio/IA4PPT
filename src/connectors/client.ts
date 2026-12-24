/**
 * Connecteurs MCP côté volet. Le volet n'appelle jamais les serveurs MCP lui-même : la liste des
 * connecteurs, la connexion de l'utilisateur et les appels d'outils passent par le serveur InexIA
 * (server/connectors.ts), qui garde les jetons chiffrés. Le volet ne garde qu'un identifiant de
 * session opaque, envoyé dans l'en-tête X-Inexia-Session.
 */

import { currentApp } from '../apps/current';

const SID_KEY = 'inexia.sid';
const SID = /^[a-f0-9]{64}$/;

/** Identifiant de session de ce poste (partagé par le volet et l'administration ouverte ici). */
export function sessionId(): string {
  let v = localStorage.getItem(SID_KEY);
  if (!v || !SID.test(v)) {
    // Reprise de l'identifiant de l'administration (connexions faites avant l'unification)
    const old = localStorage.getItem('inexia.admin.sid');
    if (old && SID.test(old)) v = old;
    else {
      const b = new Uint8Array(32);
      crypto.getRandomValues(b);
      v = [...b].map((x) => x.toString(16).padStart(2, '0')).join('');
    }
    localStorage.setItem(SID_KEY, v);
  }
  return v;
}

export interface UserConnector {
  id: string;
  name: string;
  description: string;
  mode: 'none' | 'oauth' | 'header';
  connected: boolean;
  connectedAt?: string;
  loginHost?: string;
  instructions?: string;
}

export interface ConnectorTool {
  name: string;
  title?: string;
  description?: string;
  inputSchema?: Record<string, unknown>;
  /** Lecture seule : un appel sans réponse peut être refait */
  readOnly?: boolean;
}

export interface ToolResult {
  isError: boolean;
  text: string;
  truncated: boolean;
}

export class ConnectorError extends Error {
  needsLogin: boolean;
  status: number;
  constructor(message: string, status: number, needsLogin = false) {
    super(message);
    this.status = status;
    this.needsLogin = needsLogin;
  }
}

const base = () => `${import.meta.env.BASE_URL}api/`;

async function api<T>(path: string, init: RequestInit = {}): Promise<T> {
  const res = await fetch(base() + path, {
    ...init,
    cache: 'no-store',
    headers: { 'Content-Type': 'application/json', 'X-Inexia-Session': sessionId(), 'X-Inexia-App': currentApp, ...(init.headers ?? {}) },
  });
  const data = await res.json().catch(() => ({}));
  if (!res.ok) throw new ConnectorError((data as { error?: string }).error || `Erreur ${res.status}`, res.status, !!(data as { needsLogin?: boolean }).needsLogin);
  return data as T;
}

const cpath = (id: string, part: string) => `connectors/${encodeURIComponent(id)}/${part}`;

/** Connecteurs proposés par l'administration, avec l'état de connexion de l'utilisateur. */
export const listUserConnectors = () => api<{ connectors: UserConnector[] }>('connectors').then((r) => r.connectors);

export const connectorLogout = (id: string) => api<{ ok: true }>(cpath(id, 'logout'), { method: 'POST' });

/** Outils autorisés d'un connecteur (gardés une minute : un blocage par l'admin s'applique vite). */
const toolsCache = new Map<string, { at: number; tools: ConnectorTool[] }>();
export async function connectorTools(id: string): Promise<ConnectorTool[]> {
  const hit = toolsCache.get(id);
  if (hit && Date.now() - hit.at < 60_000) return hit.tools;
  const { tools } = await api<{ tools: ConnectorTool[] }>(cpath(id, 'tools'));
  toolsCache.set(id, { at: Date.now(), tools });
  return tools;
}
export const forgetConnectorTools = (id?: string) => (id ? toolsCache.delete(id) : toolsCache.clear());

export const callConnectorTool = (id: string, name: string, args: Record<string, unknown>, signal?: AbortSignal) =>
  api<ToolResult>(cpath(id, 'call'), { method: 'POST', body: JSON.stringify({ name, arguments: args }), signal });

/** Dernier événement de la fenêtre de connexion Office (diagnostic) */
export let lastDialogEvent: number | undefined;

interface OAuthMessage {
  type: 'inexia-oauth';
  status: 'ok' | 'error';
  connector?: string;
  message?: string;
}

/**
 * Connexion de l'utilisateur à un connecteur : page de connexion de l'éditeur dans une fenêtre
 * (boîte de dialogue Office dans une application Office, fenêtre du navigateur sinon). Résout une fois la
 * connexion terminée ; rejette si elle échoue ou si la fenêtre est fermée.
 */
export async function connectorLogin(id: string): Promise<void> {
  const inOffice = typeof Office !== 'undefined' && !!Office.context?.ui?.displayDialogAsync;
  // Fenêtre ouverte tout de suite hors Office (sinon bloquée par le navigateur)
  const popup = inOffice ? null : window.open('about:blank', 'inexia-oauth', 'width=540,height=760');
  let url: string;
  try {
    const r = await api<{ url: string }>(cpath(id, 'login'), { method: 'POST' });
    url = new URL(r.url, location.origin).href;
  } catch (e) {
    popup?.close();
    throw e;
  }
  const done = (m: OAuthMessage) => {
    forgetConnectorTools(id);
    if (m.status !== 'ok') throw new ConnectorError(m.message || 'Connexion impossible.', 400);
  };

  if (inOffice) {
    return new Promise((resolve, reject) => {
      Office.context.ui.displayDialogAsync(url, { height: 70, width: 40, promptBeforeOpen: false }, (res) => {
        if (res.status !== Office.AsyncResultStatus.Succeeded) return reject(new ConnectorError(`Fenêtre de connexion impossible à ouvrir (${res.error.message}).`, 400));
        const dialog = res.value;
        dialog.addEventHandler(Office.EventType.DialogMessageReceived, (arg) => {
          const raw = 'message' in arg ? arg.message : '';
          let m: OAuthMessage;
          try {
            m = JSON.parse(raw);
          } catch {
            return;
          }
          if (m.type !== 'inexia-oauth') return;
          dialog.close();
          try {
            done(m);
            resolve();
          } catch (e) {
            reject(e);
          }
        });
        dialog.addEventHandler(Office.EventType.DialogEventReceived, (arg) => {
          const code = 'error' in arg ? arg.error : 0;
          // 12006 : fenêtre fermée par l'utilisateur ; les autres codes sont de vraies erreurs
          const why: Record<number, string> = {
            12002: 'page de connexion introuvable',
            12003: 'adresse non sécurisée (HTTPS requis)',
            12007: 'une fenêtre de connexion est déjà ouverte',
            12009: 'fenêtres bloquées par les paramètres d\'Office',
            12011: 'fenêtre bloquée par les paramètres de sécurité du navigateur',
          };
          lastDialogEvent = code;
          reject(new ConnectorError(code === 12006 ? 'Connexion annulée.' : `Connexion impossible : ${why[code] ?? `erreur de la fenêtre Office ${code}`}.`, 400));
        });
      });
    });
  }

  if (!popup) {
    location.href = url;
    return new Promise(() => undefined);
  }
  popup.location.href = url;
  return new Promise((resolve, reject) => {
    const timer = window.setInterval(() => {
      if (popup.closed) {
        cleanup();
        reject(new ConnectorError('Connexion annulée.', 400));
      }
    }, 800);
    const on = (e: MessageEvent) => {
      if (e.origin !== location.origin || (e.data as OAuthMessage)?.type !== 'inexia-oauth') return;
      cleanup();
      try {
        done(e.data as OAuthMessage);
        resolve();
      } catch (err) {
        reject(err);
      }
    };
    const cleanup = () => {
      window.clearInterval(timer);
      window.removeEventListener('message', on);
    };
    window.addEventListener('message', on);
  });
}
