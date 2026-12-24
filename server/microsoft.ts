import crypto from 'node:crypto';
import type { IncomingMessage } from 'node:http';
import { HttpError, publicOrigin } from './connectors.ts';
import { readSecrets, writeSecrets } from './store.ts';
import { connectedCounts, dropConnector, dropToken, getToken, setToken } from './vault.ts';
import type { UserToken } from './vault.ts';

/**
 * Compte Microsoft de l'utilisateur (Outlook), avec l'accord « au nom de » (OBO).
 *
 *   1. le volet tire un secret PKCE et un état, qu'il garde, et ouvre /auth-start.html puis /api/microsoft/start dans une
 *      fenêtre ; elle part sur la page de connexion de Microsoft ;
 *   2. Microsoft revient sur /auth-callback, qui remet le code au seul volet ayant ouvert la fenêtre.
 *      Un lien de connexion envoyé à quelqu'un d'autre ne rattache donc jamais sa boîte à une autre session ;
 *   3. le volet échange le code contre un jeton destiné à cette application (access_as_user) et le
 *      remet au serveur, qui le vérifie puis obtient par OBO un jeton Microsoft Graph ;
 *   4. les jetons Graph restent dans le coffre du serveur, chiffrés ; le volet n'en voit aucun.
 */

/** Emplacement dans le coffre ; « @ » ne peut pas figurer dans l'identifiant d'un connecteur. */
const SLOT = '@microsoft';
/** Adresses remplaçables pour les essais avec un faux service (scripts/fake-microsoft.mjs). */
const LOGIN = (process.env.INEXIA_LOGIN_URL ?? 'https://login.microsoftonline.com').replace(/\/+$/, '');
const GRAPH = (process.env.INEXIA_GRAPH_URL ?? 'https://graph.microsoft.com/v1.0').replace(/\/+$/, '');
const GUID = /^[0-9a-f]{8}(-[0-9a-f]{4}){3}-[0-9a-f]{12}$/i;

interface Config {
  tenantId: string;
  clientId: string;
  clientSecret: string;
}

export function microsoftReady(): boolean {
  const m = readSecrets().microsoft;
  return !!(m?.tenantId && m.clientId && m.clientSecret);
}

function config(): Config {
  const m = readSecrets().microsoft;
  if (!m?.tenantId || !m.clientId || !m.clientSecret) throw new HttpError(503, "La connexion Microsoft n'est pas encore configurée : page « Compte Microsoft » de l'administration.");
  return m as Config;
}

const authority = (c: Config) => `${LOGIN}/${c.tenantId}/oauth2/v2.0`;
const scopeOf = (c: Config) => `api://${c.clientId}/access_as_user openid profile`;
const redirectUri = (req: IncomingMessage) => `${publicOrigin(req)}/auth-callback`;

// ——— Administration ———

export function microsoftView(req: IncomingMessage) {
  const m = readSecrets().microsoft ?? {};
  return { tenantId: m.tenantId ?? '', clientId: m.clientId ?? '', secretSet: !!m.clientSecret, redirectUri: redirectUri(req), users: connectedCounts()[SLOT] ?? 0 };
}

export function saveMicrosoft(v: { tenantId?: string; clientId?: string; clientSecret?: string }) {
  const tenantId = (v.tenantId ?? '').trim();
  const clientId = (v.clientId ?? '').trim();
  if (!GUID.test(tenantId) || !GUID.test(clientId)) throw new HttpError(400, "L'annuaire et l'application s'écrivent sous la forme xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx.");
  const s = readSecrets();
  const old = s.microsoft;
  s.microsoft = { tenantId, clientId, clientSecret: v.clientSecret?.trim() || old?.clientSecret };
  writeSecrets(s);
  // Autre application : ses jetons ne se renouvelleraient plus
  if (old && (old.clientId !== clientId || old.tenantId !== tenantId)) dropConnector(SLOT);
}

/** Vérifie l'identifiant et le secret auprès de Microsoft, sans lire aucune donnée. */
export async function testMicrosoft(): Promise<{ ok: boolean; message: string }> {
  const c = config();
  try {
    await tokenCall(c, { grant_type: 'client_credentials', scope: 'https://graph.microsoft.com/.default' });
    return { ok: true, message: "Microsoft reconnaît l'application et son secret. Les droits de chacun se vérifient à sa première connexion dans Outlook." };
  } catch (e) {
    return { ok: false, message: e instanceof Error ? e.message : String(e) };
  }
}

// ——— Jetons ———

interface TokenReply {
  access_token?: string;
  refresh_token?: string;
  expires_in?: number;
  scope?: string;
  error?: string;
  error_description?: string;
  error_codes?: number[];
}

const firstLine = (s = '') => s.split(/\r?\n/)[0].replace(/\s*Trace ID:.*$/, '');

/** Refus expliqué : consentement, session expirée, secret périmé. */
function refusal(j: TokenReply, status: number): HttpError {
  const code = j.error_codes?.[0] ?? Number(/AADSTS(\d+)/.exec(j.error_description ?? '')?.[1]);
  if (code === 65001) return new HttpError(403, "L'application n'a pas encore l'accord nécessaire pour lire la boîte : un administrateur Microsoft 365 doit l'accorder dans l'inscription de l'application.");
  if (code === 7000215 || code === 7000222) return new HttpError(502, "Le secret de l'application Microsoft est faux ou expiré : à renouveler dans l'administration.");
  if (j.error === 'invalid_grant' || j.error === 'interaction_required') return new HttpError(401, 'Votre connexion Microsoft a expiré : reconnectez-vous.', { needsLogin: true });
  return new HttpError(502, `Microsoft a refusé la connexion (${status}) : ${firstLine(j.error_description) || j.error || 'sans détail'}`);
}

async function tokenCall(c: Config, form: Record<string, string>): Promise<TokenReply & { access_token: string }> {
  let res: Response;
  try {
    res = await fetch(`${authority(c)}/token`, { method: 'POST', body: new URLSearchParams({ client_id: c.clientId, client_secret: c.clientSecret, ...form }), signal: AbortSignal.timeout(20_000) });
  } catch {
    throw new HttpError(502, 'Le service de connexion de Microsoft ne répond pas.');
  }
  const j = (await res.json().catch(() => ({}))) as TokenReply;
  if (!res.ok || !j.access_token) throw refusal(j, res.status);
  return j as TokenReply & { access_token: string };
}

type Claims = Record<string, unknown>;
const part = (s: string) => JSON.parse(Buffer.from(s, 'base64url').toString('utf8')) as Claims;

let keys: { at: number; tenant: string; list: (crypto.JsonWebKey & { kid?: string })[] } | undefined;
async function signingKey(c: Config, kid: string) {
  const find = () => (keys?.tenant === c.tenantId ? keys.list.find((k) => k.kid === kid) : undefined);
  // Clé inconnue : liste relue, au plus une fois par minute
  if (!find() && (!keys || keys.tenant !== c.tenantId || Date.now() - keys.at > 60_000)) {
    const res = await fetch(`${LOGIN}/${c.tenantId}/discovery/v2.0/keys`, { signal: AbortSignal.timeout(15_000) });
    if (!res.ok) throw new HttpError(502, 'Clés de signature de Microsoft illisibles.');
    keys = { at: Date.now(), tenant: c.tenantId, list: ((await res.json()) as { keys: (crypto.JsonWebKey & { kid?: string })[] }).keys };
  }
  return find();
}

/** Jeton remis par le volet : signature, application visée, annuaire, durée et droit vérifiés. */
export async function verifyToken(token: string): Promise<Claims> {
  const c = config();
  const bad = (why: string) => new HttpError(401, `Jeton Microsoft refusé (${why}).`, { needsLogin: true });
  const [h, p, s, extra] = token.split('.');
  if (!h || !p || !s || extra !== undefined) throw bad('illisible');
  let head: Claims;
  let claims: Claims;
  try {
    head = part(h);
    claims = part(p);
  } catch {
    throw bad('illisible');
  }
  if (head.alg !== 'RS256' || typeof head.kid !== 'string') throw bad('signature inattendue');
  const jwk = await signingKey(c, head.kid);
  if (!jwk || !crypto.verify('RSA-SHA256', Buffer.from(`${h}.${p}`), crypto.createPublicKey({ key: jwk, format: 'jwk' }), Buffer.from(s, 'base64url'))) throw bad('signature');
  const now = Date.now() / 1000;
  if (typeof claims.exp !== 'number' || claims.exp < now - 60 || (typeof claims.nbf === 'number' && claims.nbf > now + 300)) throw bad('expiré');
  if (claims.aud !== c.clientId && claims.aud !== `api://${c.clientId}`) throw bad('autre application');
  if (claims.tid !== c.tenantId || ![`${LOGIN}/${c.tenantId}/v2.0`, `https://login.microsoftonline.com/${c.tenantId}/v2.0`, `https://sts.windows.net/${c.tenantId}/`].includes(String(claims.iss))) throw bad('autre annuaire');
  if (!String(claims.scp ?? '').split(' ').includes('access_as_user')) throw bad('droit absent');
  return claims;
}

const stored = (j: TokenReply & { access_token: string }, prev: Partial<UserToken>): UserToken => ({
  accessToken: j.access_token,
  refreshToken: j.refresh_token ?? prev.refreshToken,
  expiresAt: Date.now() + (j.expires_in ?? 3600) * 1000,
  scope: j.scope ?? prev.scope,
  connectedAt: prev.connectedAt ?? new Date().toISOString(),
  user: prev.user,
});

/** Droits déjà accordés à l'application, sans en demander d'autres ; offline_access : pour renouveler. */
const GRAPH_SCOPE = 'https://graph.microsoft.com/.default offline_access';

async function signIn(sid: string, b: { accessToken?: string; code?: string; verifier?: string }, req: IncomingMessage) {
  const c = config();
  // Adresse de retour déclarée « Web » dans Azure : le code s'échange ici, avec le secret
  const token = b.code ? (await tokenCall(c, { grant_type: 'authorization_code', code: String(b.code), code_verifier: String(b.verifier ?? ''), redirect_uri: redirectUri(req), scope: scopeOf(c) })).access_token : String(b.accessToken ?? '');
  const claims = await verifyToken(token);
  const g = await tokenCall(c, { grant_type: 'urn:ietf:params:oauth:grant-type:jwt-bearer', assertion: token, requested_token_use: 'on_behalf_of', scope: GRAPH_SCOPE });
  const user = { id: String(claims.oid ?? ''), name: String(claims.name ?? ''), email: String(claims.preferred_username ?? claims.upn ?? '').toLowerCase() };
  setToken(sid, SLOT, stored(g, { user }));
  return me(sid);
}

/** Renouvellements en cours : deux lectures simultanées n'en lancent qu'un. */
const renewing = new Map<string, Promise<string>>();

async function graphToken(sid: string, force = false): Promise<string> {
  const t = getToken(sid, SLOT);
  if (!t) throw new HttpError(401, 'Connectez-vous avec votre compte Microsoft.', { needsLogin: true });
  if (!force && (t.expiresAt ?? 0) - 120_000 > Date.now()) return t.accessToken;
  const running = renewing.get(sid);
  if (running) return running;
  const job = (async () => {
    try {
      if (!t.refreshToken) throw new HttpError(401, 'Votre connexion Microsoft a expiré : reconnectez-vous.', { needsLogin: true });
      const n = await tokenCall(config(), { grant_type: 'refresh_token', refresh_token: t.refreshToken, scope: GRAPH_SCOPE });
      setToken(sid, SLOT, stored(n, t));
      return n.access_token;
    } catch (e) {
      if (e instanceof HttpError && e.status === 401) dropToken(sid, SLOT);
      throw e;
    } finally {
      renewing.delete(sid);
    }
  })();
  renewing.set(sid, job);
  return job;
}

export const userOf = (sid: string) => {
  const u = getToken(sid, SLOT)?.user;
  if (!u) throw new HttpError(401, 'Connectez-vous avec votre compte Microsoft.', { needsLogin: true });
  return u;
};

function me(sid: string) {
  const t = getToken(sid, SLOT);
  if (!t) return { ready: microsoftReady(), connected: false as const };
  const has = (r: RegExp) => (t.scope ?? '').split(' ').some((s) => r.test(s.replace(/^https:\/\/graph\.microsoft\.com\//, '')));
  return {
    ready: true,
    connected: true as const,
    name: t.user?.name ?? '',
    email: t.user?.email ?? '',
    connectedAt: t.connectedAt,
    rights: { read: has(/^Mail\.Read(Write)?$/i), write: has(/^Mail\.ReadWrite$/i), calendar: has(/^Calendars\.Read(Write)?$/i) },
  };
}

/** /api/microsoft/… ; `undefined` : adresse inconnue. */
export async function microsoftRoute(part: string, method: string, sid: string | undefined, req: IncomingMessage, body: () => Promise<unknown>): Promise<unknown> {
  if (!sid) throw new HttpError(400, 'Identifiant de session du volet manquant.');
  if (part === 'me' && method === 'GET') return me(sid);
  if (part === 'settings' && method === 'GET') {
    const c = config();
    return { clientId: c.clientId, tokenUrl: `${authority(c)}/token`, scope: scopeOf(c), redirectUri: redirectUri(req) };
  }
  if (part === 'login' && method === 'POST') return signIn(sid, (await body()) as { accessToken?: string }, req);
  if (part === 'logout' && method === 'POST') {
    dropToken(sid, SLOT);
    return { ok: true };
  }
  return undefined;
}

/** Première page de la fenêtre de connexion (elle doit être sur notre domaine) : renvoie chez Microsoft. */
export function authorizeUrl(q: URLSearchParams, req: IncomingMessage): string {
  const c = config();
  const state = q.get('state') ?? '';
  const challenge = q.get('challenge') ?? '';
  if (!/^[\w-]{20,100}$/.test(state) || !/^[\w-]{43}$/.test(challenge)) throw new HttpError(400, 'Demande de connexion incomplète : relancez-la depuis InexIA.');
  const p = new URLSearchParams({ client_id: c.clientId, response_type: 'code', response_mode: 'query', redirect_uri: redirectUri(req), scope: scopeOf(c), code_challenge: challenge, code_challenge_method: 'S256', state, prompt: 'select_account' });
  return `${authority(c)}/authorize?${p}`;
}

// ——— Microsoft Graph ———

export interface GraphOptions {
  method?: string;
  body?: unknown;
  headers?: Record<string, string>;
  /** Réponse brute (pièce jointe) */
  raw?: boolean;
}

const pause = (ms: number) => new Promise((r) => setTimeout(r, ms));

/** Appel à Graph au nom de l'utilisateur. Identifiants immuables : ils restent valables après un déplacement. */
export async function graph<T = Record<string, unknown>>(sid: string, path: string, o: GraphOptions = {}): Promise<T> {
  let token = await graphToken(sid);
  for (let tryNo = 0; ; tryNo++) {
    let res: Response;
    try {
      res = await fetch(`${GRAPH}${path}`, {
        method: o.method ?? 'GET',
        headers: { Authorization: `Bearer ${token}`, ...(o.body === undefined ? {} : { 'Content-Type': 'application/json' }), ...o.headers, Prefer: ['IdType="ImmutableId"', o.headers?.Prefer].filter(Boolean).join(', ') },
        body: o.body === undefined ? undefined : JSON.stringify(o.body),
        signal: AbortSignal.timeout(40_000),
      });
    } catch {
      throw new HttpError(502, 'Microsoft 365 ne répond pas. Réessayez dans un instant.');
    }
    if (res.ok) return (o.raw ? Buffer.from(await res.arrayBuffer()) : res.status === 204 ? {} : await res.json()) as T;
    // Jeton révoqué avant son terme : un renouvellement ; trop de requêtes : une attente
    if (res.status === 401 && tryNo === 0) {
      token = await graphToken(sid, true);
      continue;
    }
    if ((res.status === 429 || res.status === 503) && tryNo < 2) {
      await pause(Math.min(15, Number(res.headers.get('Retry-After')) || 2) * 1000);
      continue;
    }
    const e = ((await res.json().catch(() => ({}))) as { error?: { code?: string; message?: string } }).error ?? {};
    if (res.status === 401) throw new HttpError(401, 'Votre connexion Microsoft a expiré : reconnectez-vous.', { needsLogin: true });
    if (res.status === 403) throw new HttpError(403, "Votre compte ou l'application n'a pas ce droit dans Microsoft 365 : voyez avec votre administrateur.");
    if (res.status === 404) throw new HttpError(404, "Élément introuvable : il a peut-être été déplacé ou supprimé.");
    throw new HttpError(502, `Microsoft 365 a répondu ${res.status}${e.message ? ` : ${firstLine(e.message)}` : ''}.`);
  }
}
