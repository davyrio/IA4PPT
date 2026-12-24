import type { ConnectorAuth } from './store.ts';

/**
 * Client MCP du serveur (transport « Streamable HTTP ») et découverte de l'authentification.
 *
 * Les serveurs MCP et leurs serveurs de jetons n'acceptent en général pas les appels venus d'un
 * navigateur (CORS) : le volet passe toujours par ce relais. Découverte selon la spécification MCP :
 * réponse 401 → en-tête WWW-Authenticate (resource_metadata) → métadonnées de la ressource protégée
 * (RFC 9728) → métadonnées du serveur d'autorisation (RFC 8414, ou OpenID).
 */

export const PROTOCOL = '2025-06-18';
const CLIENT = { name: 'InexIA PowerPoint', version: '1.0.0' };
const TIMEOUT = 60_000;
/** Taille maximale d'un résultat d'outil transmis au volet (caractères de texte) */
const MAX_RESULT = 4_000_000;

export class McpAuthError extends Error {
  readonly wwwAuthenticate?: string;
  constructor(message: string, wwwAuthenticate?: string) {
    super(message);
    this.wwwAuthenticate = wwwAuthenticate;
  }
}

export interface McpTool {
  name: string;
  title?: string;
  description?: string;
  inputSchema?: Record<string, unknown>;
  annotations?: { title?: string; readOnlyHint?: boolean; destructiveHint?: boolean; openWorldHint?: boolean };
}

interface RpcResponse {
  id?: number | string;
  result?: Record<string, unknown>;
  error?: { code: number; message: string; data?: unknown };
}

/** Message JSON-RPC lu dans une réponse JSON ou un flux SSE. */
async function readRpc(res: Response, id: number): Promise<RpcResponse | undefined> {
  const type = res.headers.get('content-type') ?? '';
  const text = await res.text();
  if (!text.trim()) return undefined;
  if (type.includes('text/event-stream')) {
    for (const block of text.split(/\r?\n\r?\n/)) {
      const data = block
        .split(/\r?\n/)
        .filter((l) => l.startsWith('data:'))
        .map((l) => l.slice(5).replace(/^ /, ''))
        .join('\n');
      if (!data) continue;
      try {
        const msg = JSON.parse(data) as RpcResponse | RpcResponse[];
        const found = (Array.isArray(msg) ? msg : [msg]).find((m) => m.id === id);
        if (found) return found;
      } catch {
        // événement qui n'est pas du JSON (ping)
      }
    }
    return undefined;
  }
  const msg = JSON.parse(text) as RpcResponse | RpcResponse[];
  return (Array.isArray(msg) ? msg : [msg]).find((m) => m.id === id) ?? (Array.isArray(msg) ? undefined : msg);
}

interface Session {
  id?: string;
  protocol: string;
  server?: { name?: string; version?: string };
  instructions?: string;
  at: number;
}

const sessions = new Map<string, Session>();
const SESSION_TTL = 20 * 60_000;
let seq = 1;

async function post(url: string, headers: Record<string, string>, body: unknown, session?: Session): Promise<Response> {
  return fetch(url, {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json',
      Accept: 'application/json, text/event-stream',
      ...(session?.id ? { 'Mcp-Session-Id': session.id } : {}),
      ...(session ? { 'MCP-Protocol-Version': session.protocol } : {}),
      ...headers,
    },
    body: JSON.stringify(body),
    signal: AbortSignal.timeout(TIMEOUT),
    redirect: 'error',
  });
}

function check(res: Response, what: string) {
  if (res.status === 401 || res.status === 403) throw new McpAuthError(res.status === 401 ? 'Connexion requise ou expirée.' : 'Accès refusé par le serveur MCP.', res.headers.get('www-authenticate') ?? undefined);
  if (!res.ok) throw new Error(`${what} : le serveur MCP a répondu ${res.status}.`);
}

async function initialize(url: string, headers: Record<string, string>): Promise<Session> {
  const id = seq++;
  const res = await post(url, headers, { jsonrpc: '2.0', id, method: 'initialize', params: { protocolVersion: PROTOCOL, capabilities: {}, clientInfo: CLIENT } });
  check(res, 'Initialisation');
  const sessionId = res.headers.get('mcp-session-id') ?? undefined;
  const msg = await readRpc(res, id);
  if (!msg?.result) throw new Error(msg?.error ? `Initialisation refusée : ${msg.error.message}` : 'Réponse du serveur MCP illisible.');
  const r = msg.result as { protocolVersion?: string; serverInfo?: { name?: string; version?: string }; instructions?: string };
  const s: Session = { id: sessionId, protocol: r.protocolVersion ?? PROTOCOL, server: r.serverInfo, instructions: r.instructions, at: Date.now() };
  // Notification de fin d'initialisation (sans réponse attendue)
  await post(url, headers, { jsonrpc: '2.0', method: 'notifications/initialized' }, s)
    .then((x) => x.body?.cancel())
    .catch(() => undefined);
  return s;
}

/**
 * Appel JSON-RPC sur un serveur MCP, avec une session gardée par (serveur, utilisateur).
 * `key` distingue les utilisateurs (leurs jetons donnent des sessions différentes).
 */
export async function rpc(url: string, headers: Record<string, string>, key: string, method: string, params?: Record<string, unknown>): Promise<Record<string, unknown>> {
  const k = `${url}|${key}`;
  for (let attempt = 0; attempt < 2; attempt++) {
    let s = sessions.get(k);
    if (!s || Date.now() - s.at > SESSION_TTL) {
      s = await initialize(url, headers);
      sessions.set(k, s);
    }
    const id = seq++;
    const res = await post(url, headers, { jsonrpc: '2.0', id, method, ...(params ? { params } : {}) }, s);
    // Session expirée côté serveur : une nouvelle initialisation
    if ((res.status === 404 || res.status === 400) && s.id && attempt === 0) {
      sessions.delete(k);
      await res.body?.cancel();
      continue;
    }
    check(res, method);
    s.at = Date.now();
    const msg = await readRpc(res, id);
    if (!msg) throw new Error(`${method} : réponse vide du serveur MCP.`);
    if (msg.error) throw new Error(`${method} : ${msg.error.message}`);
    return msg.result ?? {};
  }
  throw new Error(`${method} : session MCP impossible à rétablir.`);
}

export function forgetSessions(prefix: string) {
  for (const k of sessions.keys()) if (k.startsWith(prefix)) sessions.delete(k);
}

/** Informations du serveur (nom, version, protocole) : une initialisation. */
export async function serverInfo(url: string, headers: Record<string, string>) {
  const s = await initialize(url, headers);
  return { name: s.server?.name, version: s.server?.version, protocol: s.protocol, instructions: s.instructions };
}

export async function listTools(url: string, headers: Record<string, string>, key: string): Promise<McpTool[]> {
  const tools: McpTool[] = [];
  let cursor: string | undefined;
  for (let page = 0; page < 20; page++) {
    const r = (await rpc(url, headers, key, 'tools/list', cursor ? { cursor } : undefined)) as { tools?: McpTool[]; nextCursor?: string };
    tools.push(...(r.tools ?? []));
    if (!r.nextCursor) break;
    cursor = r.nextCursor;
  }
  return tools;
}

export interface ToolResult {
  isError: boolean;
  /** Texte du résultat (contenus texte, données structurées, ressources), tronqué si trop long */
  text: string;
  truncated: boolean;
}

export async function callTool(url: string, headers: Record<string, string>, key: string, name: string, args: Record<string, unknown>): Promise<ToolResult> {
  const r = (await rpc(url, headers, key, 'tools/call', { name, arguments: args })) as {
    content?: { type: string; text?: string; resource?: { uri?: string; text?: string }; mimeType?: string }[];
    structuredContent?: unknown;
    isError?: boolean;
  };
  const parts = (r.content ?? []).map((c) =>
    c.type === 'text' ? (c.text ?? '') : c.type === 'resource' ? (c.resource?.text ?? `[ressource ${c.resource?.uri ?? ''}]`) : `[contenu ${c.type}${c.mimeType ? ` ${c.mimeType}` : ''} non transmis]`
  );
  if (!parts.length && r.structuredContent !== undefined) parts.push(JSON.stringify(r.structuredContent));
  const text = parts.join('\n');
  return { isError: !!r.isError, text: text.length > MAX_RESULT ? text.slice(0, MAX_RESULT) : text, truncated: text.length > MAX_RESULT };
}

// ——— Découverte de l'authentification ———

async function getJson(url: string): Promise<Record<string, unknown> | undefined> {
  try {
    const res = await fetch(url, { headers: { Accept: 'application/json' }, signal: AbortSignal.timeout(15_000) });
    if (!res.ok) return undefined;
    const j = (await res.json()) as unknown;
    return j && typeof j === 'object' && !Array.isArray(j) ? (j as Record<string, unknown>) : undefined;
  } catch {
    return undefined;
  }
}

const param = (header: string | undefined, name: string) => (header ? new RegExp(`${name}="([^"]*)"`, 'i').exec(header)?.[1] : undefined);

/** Adresses .well-known d'une URL avec chemin (RFC 8414 / 9728 : suffixe inséré avant le chemin). */
function wellKnown(base: string, suffix: string): string[] {
  const u = new URL(base);
  const p = u.pathname.replace(/\/+$/, '');
  return [...(p ? [`${u.origin}/.well-known/${suffix}${p}`] : []), `${u.origin}/.well-known/${suffix}`];
}

async function authServerMetadata(issuer: string) {
  const urls = [...wellKnown(issuer, 'oauth-authorization-server'), ...wellKnown(issuer, 'openid-configuration'), `${issuer.replace(/\/+$/, '')}/.well-known/openid-configuration`];
  for (const u of [...new Set(urls)]) {
    const j = await getJson(u);
    if (j?.authorization_endpoint && j?.token_endpoint) return j;
  }
  return undefined;
}

export interface Discovery {
  auth: ConnectorAuth;
  server?: { name?: string; version?: string; protocol?: string };
  /** Ce qui a été constaté, pour l'admin */
  steps: string[];
  warnings: string[];
}

/** Découvre le mode d'authentification d'un serveur MCP à partir de son URL. */
export async function discover(url: string): Promise<Discovery> {
  const steps: string[] = [];
  const warnings: string[] = [];
  const id = seq++;
  const res = await post(url, {}, { jsonrpc: '2.0', id, method: 'initialize', params: { protocolVersion: PROTOCOL, capabilities: {}, clientInfo: CLIENT } }).catch((e: Error) => {
    throw new Error(`Serveur injoignable : ${e.message}`);
  });

  if (res.ok) {
    const msg = await readRpc(res, id).catch(() => undefined);
    const r = msg?.result as { protocolVersion?: string; serverInfo?: { name?: string; version?: string } } | undefined;
    if (!r) throw new Error("Le serveur répond, mais pas comme un serveur MCP (réponse à « initialize » illisible).");
    steps.push('Le serveur répond sans authentification.');
    return { auth: { mode: 'none' }, server: { ...r.serverInfo, protocol: r.protocolVersion }, steps, warnings };
  }
  await res.body?.cancel();
  if (res.status !== 401 && res.status !== 403) throw new Error(`Le serveur a répondu ${res.status} à « initialize » : vérifiez l'adresse (elle se termine souvent par /mcp).`);

  const www = res.headers.get('www-authenticate') ?? undefined;
  steps.push(`Le serveur demande une authentification (${res.status}${www ? ` ; ${www.split(/[ ,]/)[0]}` : ''}).`);

  // Métadonnées de la ressource protégée (RFC 9728)
  const prmUrls = [...(param(www, 'resource_metadata') ? [param(www, 'resource_metadata')!] : []), ...wellKnown(url, 'oauth-protected-resource')];
  let prm: Record<string, unknown> | undefined;
  for (const u of prmUrls) {
    prm = await getJson(u);
    if (prm) {
      steps.push(`Ressource protégée décrite : ${u}`);
      break;
    }
  }
  const issuers = (prm?.authorization_servers as string[] | undefined) ?? [];
  // Serveurs antérieurs à 2025-06 : serveur d'autorisation à l'origine du serveur MCP
  if (!issuers.length) issuers.push(new URL(url).origin);
  let as: Record<string, unknown> | undefined;
  let issuer = '';
  for (const i of issuers) {
    as = await authServerMetadata(i);
    if (as) {
      issuer = i;
      break;
    }
  }

  if (!as) {
    steps.push("Aucun serveur d'autorisation OAuth trouvé : le serveur attend une clé fixe.");
    return { auth: { mode: 'header', headerName: 'Authorization' }, steps, warnings };
  }
  steps.push(`Serveur d'autorisation : ${issuer}`);
  const pkce = (as.code_challenge_methods_supported as string[] | undefined) ?? [];
  if (pkce.length && !pkce.includes('S256')) warnings.push("Le serveur d'autorisation n'annonce pas PKCE S256 : la connexion risque d'échouer.");
  if (!as.registration_endpoint) warnings.push("Pas d'inscription automatique : saisissez l'identifiant client fourni par l'éditeur.");
  else steps.push("Inscription automatique de l'application possible.");
  const scopes = (param(www, 'scope')?.split(' ') ?? (prm?.scopes_supported as string[] | undefined) ?? (as.scopes_supported as string[] | undefined) ?? []).filter(Boolean);

  return {
    auth: {
      mode: 'oauth',
      resource: (prm?.resource as string | undefined) ?? url,
      resourceName: prm?.resource_name as string | undefined,
      authorizationServer: issuer,
      authorizationEndpoint: as.authorization_endpoint as string,
      tokenEndpoint: as.token_endpoint as string,
      registrationEndpoint: as.registration_endpoint as string | undefined,
      scopes,
      tokenAuthMethods: as.token_endpoint_auth_methods_supported as string[] | undefined,
    },
    steps,
    warnings,
  };
}
