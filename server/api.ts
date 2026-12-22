import type { IncomingMessage, ServerResponse } from 'node:http';
import crypto from 'node:crypto';
import { readModels, readSecrets, writeModels, writeSecrets } from './store.ts';
import type { ModelsConfig } from './store.ts';
import fs from 'node:fs';
import { activeVisuals, librarySummary, readCatalog, thumbFile, writeCatalog } from './library.ts';
import type { Catalog, CatalogPattern } from './library.ts';

/**
 * API du serveur InexIA PowerPoint (/api/…), montée dans le serveur de dev ou dans server/main.ts.
 *
 * Public :
 *   GET  /api/config                 configuration publiée pour le volet (modèles autorisés)
 *   GET  /api/library                bibliothèque active (modèles de diapositive, visuels sans formes)
 *   GET  /api/library/visuals        visuels actifs avec leurs formes (rendu)
 *   GET  /api/library/thumbs/<id>.png  vignette d'un visuel
 * Admin (jeton « Bearer » obtenu par /api/admin/login) :
 *   POST /api/admin/login            { user, password } → { token }
 *   GET  /api/admin/litellm          adresse du proxy, clé de l'application renseignée ou non
 *   PUT  /api/admin/litellm          { endpoint?, appKey? }
 *   GET  /api/admin/models           modèles vus par la clé de l'application + configuration
 *   PUT  /api/admin/models           { allowed: [{id,label?}], default? }
 *   GET  /api/admin/library          toute la bibliothèque (actifs et inactifs)
 *   PUT  /api/admin/library          { patterns, visuals } : libellés, consignes, actifs
 */

type Req = IncomingMessage & { url?: string };
type Next = (err?: unknown) => void;

const SESSION_MS = 8 * 3600 * 1000;
const sessions = new Map<string, number>();

function json(res: ServerResponse, status: number, body: unknown) {
  res.statusCode = status;
  res.setHeader('Content-Type', 'application/json; charset=utf-8');
  res.setHeader('Cache-Control', 'no-store');
  res.end(JSON.stringify(body));
}

function readBody<T>(req: Req, limit = 1_000_000): Promise<T> {
  return new Promise((ok, ko) => {
    let size = 0;
    const chunks: Buffer[] = [];
    req.on('data', (c: Buffer) => {
      size += c.length;
      if (size > limit) {
        ko(new Error('Requête trop volumineuse'));
        req.destroy();
      } else chunks.push(c);
    });
    req.on('end', () => {
      try {
        ok((chunks.length ? JSON.parse(Buffer.concat(chunks).toString('utf8')) : {}) as T);
      } catch {
        ko(new Error('JSON invalide'));
      }
    });
    req.on('error', ko);
  });
}

const safeEqual = (a: string, b: string) => {
  const x = Buffer.from(a);
  const y = Buffer.from(b);
  return x.length === y.length && crypto.timingSafeEqual(x, y);
};

function adminCredentials() {
  const s = readSecrets().admin ?? {};
  // Mot de passe provisoire tant que l'authentification d'entreprise n'est pas branchée
  return { user: s.user ?? 'admin', password: s.password ?? 'admin' };
}

function authorized(req: Req): boolean {
  const token = /^Bearer (.+)$/.exec(req.headers.authorization ?? '')?.[1];
  const exp = token ? sessions.get(token) : undefined;
  if (!token || !exp) return false;
  if (exp < Date.now()) {
    sessions.delete(token);
    return false;
  }
  return true;
}

const proxyBase = (endpoint: string) => endpoint.trim().replace(/\/+$/, '').replace(/\/v1$/, '');
const mask = (key?: string) => (key ? `${key.slice(0, 5)}…${key.slice(-4)}` : '');

interface ProxyModel {
  id: string;
  provider?: string;
  mode?: string;
  inputPerM?: number;
  outputPerM?: number;
  webSearch?: boolean;
  vision?: boolean;
  pdf?: boolean;
}

/** Modèles exposés par LiteLLM à la clé de l'application (avec tarifs et capacités). */
async function proxyModels(): Promise<ProxyModel[]> {
  const { endpoint, appKey } = readSecrets().litellm ?? {};
  if (!endpoint || !appKey) throw new Error("Renseignez l'adresse du proxy LiteLLM et la clé de l'application.");
  const res = await fetch(`${proxyBase(endpoint)}/model/info`, { headers: { Authorization: `Bearer ${appKey}` } });
  if (!res.ok) throw new Error(`LiteLLM a répondu ${res.status} : vérifiez la clé de l'application.`);
  const j = (await res.json()) as { data?: { model_name: string; litellm_params?: { model?: string }; model_info?: Record<string, unknown> }[] };
  const seen = new Map<string, ProxyModel>();
  for (const d of j.data ?? []) {
    if (seen.has(d.model_name)) continue;
    const i = d.model_info ?? {};
    const per = (v: unknown) => (typeof v === 'number' ? Math.round(v * 1e6 * 100) / 100 : undefined);
    seen.set(d.model_name, {
      id: d.model_name,
      provider: (i.litellm_provider as string) ?? d.litellm_params?.model?.split('/')[0],
      mode: i.mode as string | undefined,
      inputPerM: per(i.input_cost_per_token),
      outputPerM: per(i.output_cost_per_token),
      webSearch: (i.supports_web_search as boolean) ?? undefined,
      vision: (i.supports_vision as boolean) ?? undefined,
      pdf: (i.supports_pdf_input as boolean) ?? undefined,
    });
  }
  return [...seen.values()].sort((a, b) => a.id.localeCompare(b.id));
}

/** Configuration publiée pour le volet. */
function publicConfig() {
  const m = readModels();
  return {
    models: {
      version: m.version,
      // Liste vide : pas de filtre (aucune configuration encore faite)
      allowed: m.allowed.map((a) => a.id),
      labels: Object.fromEntries(m.allowed.filter((a) => a.label).map((a) => [a.id, a.label])),
      default: m.default,
    },
  };
}

async function route(req: Req, res: ServerResponse, url: URL) {
  const p = url.pathname;
  const m = req.method ?? 'GET';

  if (p === '/api/config' && m === 'GET') return json(res, 200, publicConfig());

  if (p === '/api/library' && m === 'GET') return json(res, 200, librarySummary());
  if (p === '/api/library/visuals' && m === 'GET') return json(res, 200, { visuals: activeVisuals() });
  const thumb = /^\/api\/library\/thumbs\/([\w-]+)\.png$/.exec(p);
  if (thumb && m === 'GET') {
    const f = thumbFile(thumb[1]);
    if (!f) return json(res, 404, { error: 'Vignette introuvable' });
    res.setHeader('Content-Type', 'image/png');
    res.setHeader('Cache-Control', 'public, max-age=300');
    return fs.createReadStream(f).pipe(res);
  }

  if (p === '/api/admin/login' && m === 'POST') {
    const { user = '', password = '' } = await readBody<{ user?: string; password?: string }>(req);
    const c = adminCredentials();
    if (!safeEqual(user, c.user) || !safeEqual(password, c.password)) return json(res, 401, { error: 'Identifiant ou mot de passe incorrect.' });
    const token = crypto.randomBytes(32).toString('hex');
    sessions.set(token, Date.now() + SESSION_MS);
    return json(res, 200, { token, expiresIn: SESSION_MS / 1000 });
  }

  if (p.startsWith('/api/admin/')) {
    if (!authorized(req)) return json(res, 401, { error: 'Session admin expirée : reconnectez-vous.' });

    if (p === '/api/admin/litellm') {
      if (m === 'GET') {
        const l = readSecrets().litellm ?? {};
        return json(res, 200, { endpoint: l.endpoint ?? '', keySet: !!l.appKey, keyMask: mask(l.appKey) });
      }
      if (m === 'PUT') {
        const b = await readBody<{ endpoint?: string; appKey?: string }>(req);
        const s = readSecrets();
        s.litellm = { ...s.litellm };
        if (typeof b.endpoint === 'string') s.litellm.endpoint = b.endpoint.trim();
        if (typeof b.appKey === 'string' && b.appKey.trim()) s.litellm.appKey = b.appKey.trim();
        writeSecrets(s);
        return json(res, 200, { endpoint: s.litellm.endpoint ?? '', keySet: !!s.litellm.appKey, keyMask: mask(s.litellm.appKey) });
      }
    }

    if (p === '/api/admin/models') {
      if (m === 'GET') {
        const config = readModels();
        try {
          return json(res, 200, { config, available: await proxyModels() });
        } catch (e) {
          return json(res, 200, { config, available: [], error: e instanceof Error ? e.message : String(e) });
        }
      }
      if (m === 'PUT') {
        const b = await readBody<{ allowed?: { id: string; label?: string }[]; default?: string }>(req);
        const allowed = (b.allowed ?? []).filter((a) => a && typeof a.id === 'string' && a.id.trim()).map((a) => ({ id: a.id.trim(), ...(a.label?.trim() ? { label: a.label.trim() } : {}) }));
        const prev = readModels();
        const next: ModelsConfig = {
          version: prev.version + 1,
          updatedAt: new Date().toISOString(),
          updatedBy: adminCredentials().user,
          default: b.default && allowed.some((a) => a.id === b.default) ? b.default : allowed[0]?.id,
          allowed,
        };
        writeModels(next);
        return json(res, 200, { config: next });
      }
    }

    if (p === '/api/admin/library') {
      if (m === 'GET') return json(res, 200, librarySummary(true));
      if (m === 'PUT') {
        const b = await readBody<Partial<Catalog>>(req);
        const prev = readCatalog();
        const known = new Map(prev.patterns.map((x) => [x.id, x]));
        // Modèles : seuls libellé, consigne, actif et ordre changent (les identifiants sont liés au code)
        const patterns: CatalogPattern[] = (b.patterns ?? prev.patterns)
          .filter((x) => known.has(x.id))
          .map((x) => ({ ...known.get(x.id)!, label: String(x.label || known.get(x.id)!.label).trim(), when: String(x.when || known.get(x.id)!.when).trim(), enabled: x.id === 'bullets' || x.enabled !== false }));
        for (const x of prev.patterns) if (!patterns.some((y) => y.id === x.id)) patterns.push(x);
        const visuals = (b.visuals ?? prev.visuals).filter((x) => x && /^[\w-]+$/.test(x.id)).map((x) => ({ id: x.id, label: String(x.label ?? '').trim(), enabled: x.enabled !== false }));
        writeCatalog({ version: prev.version + 1, updatedAt: new Date().toISOString(), updatedBy: adminCredentials().user, patterns, visuals });
        return json(res, 200, librarySummary(true));
      }
    }
  }

  return json(res, 404, { error: 'Ressource inconnue' });
}

/** Gestionnaire « connect » : à monter devant les fichiers statiques. */
export function apiHandler() {
  return (req: Req, res: ServerResponse, next: Next) => {
    const url = new URL(req.url ?? '/', 'http://localhost');
    if (!url.pathname.startsWith('/api/')) return next();
    route(req, res, url).catch((e) => json(res, 500, { error: e instanceof Error ? e.message : String(e) }));
  };
}
