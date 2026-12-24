import { mayUseConnector } from './access.ts';
import { cleanApps } from '../src/apps/app.ts';
import type { AppId } from '../src/apps/app.ts';
import crypto from 'node:crypto';
import type { IncomingMessage } from 'node:http';
import { readConnectors, readSecrets, writeConnectors, writeSecrets } from './store.ts';
import type { ConnectorDef, ConnectorSecret } from './store.ts';
import { callTool, forgetSessions, listTools, McpAuthError, serverInfo } from './mcp.ts';
import type { McpTool, ToolResult } from './mcp.ts';
import { dropConnector, dropToken, getToken, setToken } from './vault.ts';
import type { UserToken } from './vault.ts';

/**
 * Connecteurs MCP : déclarés par l'admin, utilisés par le volet au travers du serveur.
 *
 * Connexion OAuth de l'utilisateur (spécification MCP : OAuth 2.1, PKCE S256, paramètre
 * « resource ») :
 *   1. le volet demande une connexion (POST /api/connectors/<id>/login) et reçoit une adresse
 *      /api/oauth/start?state=… sur ce serveur (la fenêtre de dialogue d'Office doit s'ouvrir sur
 *      le domaine du complément) ;
 *   2. /api/oauth/start renvoie vers la page de connexion de l'éditeur ;
 *   3. l'éditeur revient sur /api/oauth/callback : le code est échangé ici contre les jetons,
 *      rangés dans le coffre sous l'identifiant de session du volet ;
 *   4. la fenêtre finit sur /oauth-done.html, qui prévient le volet.
 */

export class HttpError extends Error {
  readonly status: number;
  readonly extra?: Record<string, unknown>;
  constructor(status: number, message: string, extra?: Record<string, unknown>) {
    super(message);
    this.status = status;
    this.extra = extra;
  }
}

const CLIENT_NAME = 'InexIA';

export function publicOrigin(req: IncomingMessage): string {
  const env = process.env.INEXIA_PUBLIC_URL?.trim().replace(/\/+$/, '');
  if (env) return env;
  const proto = String(req.headers['x-forwarded-proto'] ?? '').split(',')[0] || ((req.socket as { encrypted?: boolean }).encrypted ? 'https' : 'http');
  const host = String(req.headers['x-forwarded-host'] ?? req.headers.host ?? req.headers[':authority'] ?? 'localhost:3000').split(',')[0];
  return `${proto}://${host}`;
}

export const redirectUriFor = (req: IncomingMessage) => `${publicOrigin(req)}/api/oauth/callback`;

export function findConnector(id: string): ConnectorDef {
  const c = readConnectors().connectors.find((x) => x.id === id);
  if (!c) throw new HttpError(404, 'Connecteur inconnu.');
  return c;
}

const secretOf = (id: string): ConnectorSecret => readSecrets().connectors?.[id] ?? {};

function saveSecret(id: string, patch: Partial<ConnectorSecret> | null) {
  const s = readSecrets();
  s.connectors = { ...s.connectors };
  if (patch === null) delete s.connectors[id];
  else s.connectors[id] = { ...s.connectors[id], ...patch };
  writeSecrets(s);
}

// ——— Administration ———

const mask = (v?: string) => (v ? (v.length > 12 ? `${v.slice(0, 4)}…${v.slice(-4)}` : '••••') : '');

/** Vue admin d'un connecteur : définition et état des secrets (jamais leur valeur). */
export function adminView(c: ConnectorDef, req: IncomingMessage) {
  const s = secretOf(c.id);
  const expected = redirectUriFor(req);
  return {
    ...c,
    client: c.auth.mode === 'oauth' ? { clientId: s.clientId ?? '', hasSecret: !!s.clientSecret, registered: s.registered, redirectUri: s.redirectUri ?? '', redirectOk: !!s.redirectUri && s.redirectUri === expected } : undefined,
    header: c.auth.mode === 'header' ? { name: s.header?.name ?? c.auth.headerName ?? 'Authorization', set: !!s.header?.value, mask: mask(s.header?.value) } : undefined,
  };
}

const slug = (s: string) =>
  s
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, '-')
    .replace(/^-|-$/g, '')
    .slice(0, 40) || 'connecteur';

export interface ConnectorInput {
  id?: string;
  name?: string;
  url?: string;
  description?: string;
  enabled?: boolean;
  apps?: AppId[];
  auth?: ConnectorDef['auth'];
  allowedTools?: string[] | null;
  server?: ConnectorDef['server'];
  discoveredAt?: string;
  /** Mode header : valeur de l'en-tête (clé du service) ; vide : inchangée */
  headerValue?: string;
  headerName?: string;
  /** Client OAuth saisi à la main (pas d'inscription automatique) */
  clientId?: string;
  clientSecret?: string;
}

export function checkUrl(raw: string): string {
  let u: URL;
  try {
    u = new URL(raw.trim());
  } catch {
    throw new HttpError(400, 'Adresse du serveur MCP invalide.');
  }
  const local = /^(localhost|127\.0\.0\.1|\[::1\])$/.test(u.hostname);
  if (u.protocol !== 'https:' && !(u.protocol === 'http:' && local)) throw new HttpError(400, 'Le serveur MCP doit être en HTTPS.');
  u.hash = '';
  return u.toString();
}

/** Création ou mise à jour d'un connecteur. */
export function saveConnector(input: ConnectorInput, admin: string): ConnectorDef {
  const cfg = readConnectors();
  const prev = input.id ? cfg.connectors.find((c) => c.id === input.id) : undefined;
  if (input.id && !prev) throw new HttpError(404, 'Connecteur inconnu.');
  const name = (input.name ?? prev?.name ?? '').trim();
  if (!name) throw new HttpError(400, 'Donnez un nom au connecteur.');
  const url = checkUrl(input.url ?? prev?.url ?? '');
  const auth = input.auth ?? prev?.auth;
  if (!auth) throw new HttpError(400, "Lancez la découverte de l'authentification avant d'enregistrer.");
  let id = prev?.id ?? slug(name);
  if (!prev) for (let i = 2; cfg.connectors.some((c) => c.id === id); i++) id = `${slug(name)}-${i}`;
  const next: ConnectorDef = {
    id,
    name,
    url,
    description: (input.description ?? prev?.description ?? '').trim(),
    enabled: input.enabled ?? prev?.enabled ?? false,
    ...((cleanApps(input.apps) ?? prev?.apps) ? { apps: cleanApps(input.apps) ?? prev?.apps } : {}),
    auth,
    ...(input.allowedTools === null ? {} : (input.allowedTools ?? prev?.allowedTools) ? { allowedTools: [...new Set(input.allowedTools ?? prev?.allowedTools)] } : {}),
    ...((input.server ?? prev?.server) ? { server: input.server ?? prev?.server } : {}),
    ...((input.discoveredAt ?? prev?.discoveredAt) ? { discoveredAt: input.discoveredAt ?? prev?.discoveredAt } : {}),
  };
  // Changement de serveur ou de serveur d'autorisation : client et jetons à refaire
  if (prev && (prev.url !== next.url || prev.auth.authorizationServer !== next.auth.authorizationServer)) {
    saveSecret(id, { clientId: undefined, clientSecret: undefined, redirectUri: undefined, registered: undefined });
    dropConnector(id);
    forgetSessions(prev.url);
  }
  if (next.auth.mode === 'header' && (input.headerValue?.trim() || input.headerName?.trim()))
    saveSecret(id, { header: { name: input.headerName?.trim() || secretOf(id).header?.name || next.auth.headerName || 'Authorization', value: input.headerValue?.trim() || secretOf(id).header?.value || '' } });
  if (next.auth.mode === 'oauth' && input.clientId?.trim()) {
    saveSecret(id, { clientId: input.clientId.trim(), ...(input.clientSecret?.trim() ? { clientSecret: input.clientSecret.trim() } : {}), registered: 'manual', redirectUri: undefined });
    dropConnector(id);
  }
  writeConnectors({ version: cfg.version + 1, updatedAt: new Date().toISOString(), updatedBy: admin, connectors: prev ? cfg.connectors.map((c) => (c.id === id ? next : c)) : [...cfg.connectors, next] });
  forgetTools(id);
  return next;
}

export function removeConnector(id: string, admin: string) {
  const cfg = readConnectors();
  const c = cfg.connectors.find((x) => x.id === id);
  if (!c) throw new HttpError(404, 'Connecteur inconnu.');
  writeConnectors({ version: cfg.version + 1, updatedAt: new Date().toISOString(), updatedBy: admin, connectors: cfg.connectors.filter((x) => x.id !== id) });
  saveSecret(id, null);
  dropConnector(id);
  forgetSessions(c.url);
  forgetTools(id);
}

/** Inscription de l'application auprès du serveur d'autorisation (enregistrement dynamique, RFC 7591). */
export async function registerClient(c: ConnectorDef, redirectUri: string) {
  if (c.auth.mode !== 'oauth') throw new HttpError(400, "Ce connecteur n'utilise pas de connexion OAuth.");
  if (!c.auth.registrationEndpoint) throw new HttpError(400, "Le serveur d'autorisation ne propose pas d'inscription automatique : saisissez l'identifiant client fourni par l'éditeur.");
  const methods = c.auth.tokenAuthMethods ?? ['none'];
  const method = methods.includes('none') ? 'none' : methods.includes('client_secret_post') ? 'client_secret_post' : 'client_secret_basic';
  const res = await fetch(c.auth.registrationEndpoint, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Accept: 'application/json' },
    body: JSON.stringify({
      client_name: CLIENT_NAME,
      redirect_uris: [redirectUri],
      grant_types: ['authorization_code', 'refresh_token'],
      response_types: ['code'],
      token_endpoint_auth_method: method,
      ...(c.auth.scopes?.length ? { scope: c.auth.scopes.join(' ') } : {}),
    }),
    signal: AbortSignal.timeout(20_000),
  });
  const j = (await res.json().catch(() => ({}))) as { client_id?: string; client_secret?: string; error?: string; error_description?: string };
  if (!res.ok || !j.client_id) throw new HttpError(502, `Inscription refusée par le serveur d'autorisation (${res.status}${j.error_description || j.error ? ` : ${j.error_description ?? j.error}` : ''}).`);
  saveSecret(c.id, { clientId: j.client_id, clientSecret: j.client_secret, redirectUri, registered: 'dynamic' });
  // Les jetons obtenus avec l'ancien client ne se renouvelleront plus
  dropConnector(c.id);
  return { clientId: j.client_id };
}

// ——— Connexion de l'utilisateur ———

interface Pending {
  sid: string;
  connector: string;
  verifier: string;
  redirectUri: string;
  authorizeUrl: string;
  exp: number;
}

const pending = new Map<string, Pending>();
const b64url = (b: Buffer) => b.toString('base64').replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');

/** Prépare une connexion : renvoie l'adresse à ouvrir dans la fenêtre de connexion. */
export async function startLogin(c: ConnectorDef, sid: string, req: IncomingMessage): Promise<{ url: string }> {
  if (c.auth.mode !== 'oauth' || !c.auth.authorizationEndpoint) throw new HttpError(400, 'Ce connecteur ne demande pas de connexion.');
  const redirectUri = redirectUriFor(req);
  let s = secretOf(c.id);
  // Client absent, ou inscrit pour une autre adresse de retour (hébergement) : nouvelle inscription
  if (!s.clientId || (s.registered === 'dynamic' && s.redirectUri !== redirectUri)) {
    if (!c.auth.registrationEndpoint) throw new HttpError(409, "Connecteur incomplet : l'identifiant client n'est pas renseigné dans l'administration.");
    await registerClient(c, redirectUri);
    s = secretOf(c.id);
  }
  for (const [k, p] of pending) if (p.exp < Date.now()) pending.delete(k);
  const verifier = b64url(crypto.randomBytes(48));
  const state = b64url(crypto.randomBytes(24));
  const q = new URLSearchParams({
    response_type: 'code',
    client_id: s.clientId!,
    redirect_uri: s.redirectUri ?? redirectUri,
    code_challenge: b64url(crypto.createHash('sha256').update(verifier).digest()),
    code_challenge_method: 'S256',
    state,
    ...(c.auth.scopes?.length ? { scope: c.auth.scopes.join(' ') } : {}),
    ...(c.auth.resource ? { resource: c.auth.resource } : {}),
  });
  const authorizeUrl = `${c.auth.authorizationEndpoint}${c.auth.authorizationEndpoint.includes('?') ? '&' : '?'}${q}`;
  pending.set(state, { sid, connector: c.id, verifier, redirectUri: s.redirectUri ?? redirectUri, authorizeUrl, exp: Date.now() + 10 * 60_000 });
  return { url: `/api/oauth/start?state=${encodeURIComponent(state)}` };
}

export function authorizeUrlFor(state: string): string {
  const p = pending.get(state);
  if (!p || p.exp < Date.now()) throw new HttpError(400, 'Demande de connexion expirée : relancez-la depuis InexIA.');
  return p.authorizeUrl;
}

async function tokenRequest(c: ConnectorDef, form: Record<string, string>): Promise<UserToken> {
  const s = secretOf(c.id);
  const method = s.clientSecret ? ((c.auth.tokenAuthMethods ?? []).includes('client_secret_basic') && !(c.auth.tokenAuthMethods ?? []).includes('client_secret_post') ? 'basic' : 'post') : 'none';
  const body = new URLSearchParams({ ...form, client_id: s.clientId ?? '', ...(c.auth.resource ? { resource: c.auth.resource } : {}), ...(method === 'post' ? { client_secret: s.clientSecret! } : {}) });
  const res = await fetch(c.auth.tokenEndpoint!, {
    method: 'POST',
    headers: {
      'Content-Type': 'application/x-www-form-urlencoded',
      Accept: 'application/json',
      ...(method === 'basic' ? { Authorization: `Basic ${Buffer.from(`${encodeURIComponent(s.clientId!)}:${encodeURIComponent(s.clientSecret!)}`).toString('base64')}` } : {}),
    },
    body,
    signal: AbortSignal.timeout(20_000),
  });
  const j = (await res.json().catch(() => ({}))) as { access_token?: string; refresh_token?: string; expires_in?: number; scope?: string; error?: string; error_description?: string };
  if (!res.ok || !j.access_token) throw new HttpError(res.status === 400 || res.status === 401 ? 401 : 502, `Jeton refusé par le serveur d'autorisation${j.error_description || j.error ? ` : ${j.error_description ?? j.error}` : ` (${res.status})`}.`);
  return {
    accessToken: j.access_token,
    refreshToken: j.refresh_token ?? form.refresh_token,
    expiresAt: j.expires_in ? Date.now() + j.expires_in * 1000 : undefined,
    scope: j.scope,
    connectedAt: new Date().toISOString(),
    clientId: s.clientId,
  };
}

/** Retour de la page de connexion de l'éditeur : échange du code contre les jetons. */
export async function finishLogin(q: URLSearchParams): Promise<{ connector: string }> {
  const state = q.get('state') ?? '';
  const p = pending.get(state);
  if (!p || p.exp < Date.now()) throw new HttpError(400, 'Demande de connexion expirée ou inconnue : relancez-la depuis InexIA.');
  pending.delete(state);
  if (q.get('error')) throw new HttpError(400, q.get('error_description') ?? (q.get('error') === 'access_denied' ? 'Connexion refusée.' : `Connexion impossible (${q.get('error')}).`));
  const code = q.get('code');
  if (!code) throw new HttpError(400, 'Retour de connexion sans code.');
  const c = findConnector(p.connector);
  const t = await tokenRequest(c, { grant_type: 'authorization_code', code, redirect_uri: p.redirectUri, code_verifier: p.verifier });
  const prev = getToken(p.sid, c.id);
  setToken(p.sid, c.id, { ...t, connectedAt: prev?.connectedAt && prev.clientId === t.clientId ? prev.connectedAt : t.connectedAt });
  forgetSessions(`${c.url}|${p.sid}`);
  return { connector: c.id };
}

export function logout(c: ConnectorDef, sid: string) {
  dropToken(sid, c.id);
  forgetSessions(`${c.url}|${sid}`);
  toolCache.delete(toolKey(c, sid));
}

/** Jeton d'accès valide de l'utilisateur (renouvelé s'il expire dans la minute). */
async function accessToken(c: ConnectorDef, sid: string, force = false): Promise<string> {
  const t = getToken(sid, c.id);
  if (!t) throw new HttpError(401, `Connectez-vous à ${c.name}.`, { needsLogin: true });
  if (!force && (!t.expiresAt || t.expiresAt - 60_000 > Date.now())) return t.accessToken;
  if (!t.refreshToken) {
    dropToken(sid, c.id);
    throw new HttpError(401, `Connexion à ${c.name} expirée : reconnectez-vous.`, { needsLogin: true });
  }
  try {
    const n = await tokenRequest(c, { grant_type: 'refresh_token', refresh_token: t.refreshToken });
    setToken(sid, c.id, { ...n, connectedAt: t.connectedAt });
    return n.accessToken;
  } catch (e) {
    if (e instanceof HttpError && e.status === 401) {
      dropToken(sid, c.id);
      throw new HttpError(401, `Connexion à ${c.name} expirée : reconnectez-vous.`, { needsLogin: true });
    }
    throw e;
  }
}

/** En-têtes d'appel du serveur MCP et clé de session (par utilisateur ou partagée). */
async function access(c: ConnectorDef, sid: string | undefined, force = false): Promise<{ headers: Record<string, string>; key: string }> {
  if (c.auth.mode === 'none') return { headers: {}, key: 'shared' };
  if (c.auth.mode === 'header') {
    const h = secretOf(c.id).header;
    if (!h?.value) throw new HttpError(409, `${c.name} : la clé du service n'est pas renseignée dans l'administration.`);
    return { headers: { [h.name]: h.value }, key: 'shared' };
  }
  if (!sid) throw new HttpError(401, `Connectez-vous à ${c.name}.`, { needsLogin: true });
  return { headers: { Authorization: `Bearer ${await accessToken(c, sid, force)}` }, key: sid };
}

/** Appel au serveur MCP ; jeton refusé : un renouvellement puis un nouvel essai. */
async function withAccess<T>(c: ConnectorDef, sid: string | undefined, fn: (headers: Record<string, string>, key: string) => Promise<T>): Promise<T> {
  const a = await access(c, sid);
  try {
    return await fn(a.headers, a.key);
  } catch (e) {
    if (!(e instanceof McpAuthError)) throw e;
    if (c.auth.mode !== 'oauth' || !sid) throw new HttpError(502, `${c.name} : ${e.message}`);
    forgetSessions(`${c.url}|${sid}`);
    const b = await access(c, sid, true);
    try {
      return await fn(b.headers, b.key);
    } catch (e2) {
      if (e2 instanceof McpAuthError) {
        dropToken(sid, c.id);
        throw new HttpError(401, `Connexion à ${c.name} refusée : reconnectez-vous.`, { needsLogin: true });
      }
      throw e2;
    }
  }
}

/** Outil autorisé : liste de l'admin, ou à défaut les outils annoncés en lecture seule. */
export const toolAllowed = (c: ConnectorDef, t: McpTool) => (c.allowedTools ? c.allowedTools.includes(t.name) : t.annotations?.readOnlyHint === true);

/**
 * Liste des outils gardée 5 minutes par connecteur et utilisateur : chaque appel d'outil vérifie
 * l'autorisation sur cette liste sans la relire (les éditeurs limitent le nombre de requêtes).
 */
const TOOLS_TTL = 5 * 60_000;
const toolCache = new Map<string, { at: number; list: McpTool[] }>();
const toolKey = (c: ConnectorDef, sid: string | undefined) => `${c.id}|${c.url}|${c.auth.mode === 'oauth' ? (sid ?? '') : ''}`;
export const forgetTools = (id: string) => {
  for (const k of toolCache.keys()) if (k.startsWith(`${id}|`)) toolCache.delete(k);
};

export async function tools(c: ConnectorDef, sid: string | undefined, all = false, fresh = false): Promise<(McpTool & { allowed: boolean })[]> {
  const key = toolKey(c, sid);
  const hit = toolCache.get(key);
  let list: McpTool[];
  if (hit && !fresh && Date.now() - hit.at < TOOLS_TTL) list = hit.list;
  else {
    list = await withAccess(c, sid, (h, k) => listTools(c.url, h, k));
    toolCache.set(key, { at: Date.now(), list });
  }
  return list.map((t) => ({ ...t, allowed: toolAllowed(c, t) })).filter((t) => all || t.allowed);
}

export async function call(c: ConnectorDef, sid: string | undefined, name: string, args: Record<string, unknown>): Promise<ToolResult> {
  // L'autorisation se vérifie sur la liste du serveur (annotations) : un outil inconnu est refusé
  const list = await tools(c, sid, true);
  const t = list.find((x) => x.name === name);
  if (!t) throw new HttpError(404, `Outil « ${name} » inconnu de ${c.name}.`);
  if (!t.allowed) throw new HttpError(403, `Outil « ${name} » non autorisé par l'administration.`);
  return withAccess(c, sid, (h, k) => callTool(c.url, h, k, name, args));
}

/** Test d'un connecteur par l'admin (avec son propre compte en mode OAuth). */
export async function testConnector(c: ConnectorDef, sid: string | undefined) {
  const a = await access(c, sid);
  const info = await serverInfo(c.url, a.headers).catch((e) => {
    if (e instanceof McpAuthError) throw new HttpError(401, `Connexion à ${c.name} refusée : reconnectez-vous.`, { needsLogin: true });
    throw e;
  });
  const list = await tools(c, sid, true, true);
  return { server: info, tools: list };
}

/** Connecteurs proposés au volet, avec l'état de connexion de l'utilisateur. */
export function userConnectors(sid: string | undefined, app: AppId) {
  return readConnectors()
    .connectors.filter((c) => mayUseConnector(c, sid, app))
    .map((c) => {
      const t = c.auth.mode === 'oauth' && sid ? getToken(sid, c.id) : undefined;
      return {
        id: c.id,
        name: c.name,
        description: c.description,
        mode: c.auth.mode,
        connected: c.auth.mode !== 'oauth' || !!t,
        connectedAt: t?.connectedAt,
        loginHost: c.auth.mode === 'oauth' && c.auth.authorizationEndpoint ? new URL(c.auth.authorizationEndpoint).host : undefined,
        /** Consignes du serveur MCP (vocabulaire, choix des outils, limites), transmises à l'IA */
        instructions: c.server?.instructions?.slice(0, 12_000),
      };
    });
}
