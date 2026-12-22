import type { IncomingMessage, ServerResponse } from 'node:http';
import crypto from 'node:crypto';
import { readModels, readSecrets, writeModels, writeSecrets } from './store.ts';
import type { ModelsConfig } from './store.ts';
import fs from 'node:fs';
import { activeVisuals, addVisual, deleteVisual, restoreVisual, librarySummary, readCatalog, thumbFile, visualIds, writeCatalog } from './library.ts';
import type { StoredVisual } from './library.ts';
import { createImport, importSource, listImports, readImport, removeImport, slidePreview } from './imports.ts';
import { analyseSlide } from './analyse.ts';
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

function readRaw(req: Req, limit: number): Promise<Buffer> {
  return new Promise((ok, ko) => {
    let size = 0;
    const chunks: Buffer[] = [];
    req.on('data', (c: Buffer) => {
      size += c.length;
      if (size > limit) {
        ko(new Error('Fichier trop volumineux'));
        req.destroy();
      } else chunks.push(c);
    });
    req.on('end', () => ok(Buffer.concat(chunks)));
    req.on('error', ko);
  });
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

function authorized(req: Req, url?: URL): boolean {
  // Jeton dans l'adresse admis pour les images (aperçus affichés par <img>)
  const token = /^Bearer (.+)$/.exec(req.headers.authorization ?? '')?.[1] ?? url?.searchParams.get('t') ?? undefined;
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
    if (!authorized(req, m === 'GET' && /\/slides\/\d+\.png$/.test(p) ? url : undefined)) return json(res, 401, { error: 'Session admin expirée : reconnectez-vous.' });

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
        const visuals = [
          ...(b.visuals ?? prev.visuals).filter((x) => x && /^[\w-]+$/.test(x.id) && !prev.visuals.some((p) => p.id === x.id && p.deleted)).map((x) => ({ id: x.id, label: String(x.label ?? '').trim(), enabled: x.enabled !== false })),
          // Visuels livrés retirés : le restent
          ...prev.visuals.filter((x) => x.deleted),
        ];
        writeCatalog({ version: prev.version + 1, updatedAt: new Date().toISOString(), updatedBy: adminCredentials().user, patterns, visuals });
        return json(res, 200, librarySummary(true));
      }
    }

    // Import de PPTX : enregistrement, aperçus, source
    if (p === '/api/admin/imports' && m === 'GET') return json(res, 200, { imports: listImports() });
    if (p === '/api/admin/imports' && m === 'POST') {
      const name = decodeURIComponent(String(req.headers['x-file-name'] ?? 'import.pptx'));
      const data = await readRaw(req, 150 * 1024 * 1024);
      return json(res, 200, createImport(name, data));
    }
    const imp = /^\/api\/admin\/imports\/([a-f0-9]{12})(?:\/(source\.pptx|slides\/(\d+)\.png))?$/.exec(p);
    if (imp) {
      const [, id, part, n] = imp;
      if (!part && m === 'GET') return readImport(id) ? json(res, 200, readImport(id)) : json(res, 404, { error: 'Import introuvable' });
      if (!part && m === 'DELETE') {
        removeImport(id);
        return json(res, 200, { ok: true });
      }
      const f = part === 'source.pptx' ? importSource(id) : slidePreview(id, Number(n));
      if (m === 'GET' && f && fs.existsSync(f)) {
        res.setHeader('Content-Type', part === 'source.pptx' ? 'application/vnd.openxmlformats-officedocument.presentationml.presentation' : 'image/png');
        res.setHeader('Cache-Control', 'private, max-age=3600');
        return fs.createReadStream(f).pipe(res);
      }
      return json(res, 404, { error: 'Fichier introuvable' });
    }

    // Analyse d'une diapositive par l'IA (clé de l'application)
    if (p === '/api/admin/analyse' && m === 'POST') {
      const b = await readBody<{ importId: string; slide: number; shapes: unknown[]; patterns: unknown[] }>(req, 4_000_000);
      const img = slidePreview(b.importId, b.slide);
      return json(res, 200, await analyseSlide({ image: img ? fs.readFileSync(img) : undefined, shapes: b.shapes, patterns: b.patterns }));
    }

    // Visuels construits dans l'administration
    if (p === '/api/admin/library/visuals' && m === 'POST') {
      const b = await readBody<{ visual: StoredVisual; thumb?: string; replace?: boolean }>(req, 20_000_000);
      const v = b.visual;
      if (!v || !/^[a-z0-9][a-z0-9-]{1,40}$/.test(v.id)) return json(res, 400, { error: 'Identifiant de visuel invalide (minuscules, chiffres, tirets).' });
      if (typeof v.xml !== 'string' || !v.xml.startsWith('<p:grpSp') || !v.fits || !Array.isArray(v.boxes)) return json(res, 400, { error: 'Visuel incomplet.' });
      if (!b.replace && visualIds().has(v.id)) return json(res, 409, { error: `L'identifiant « ${v.id} » existe déjà.` });
      addVisual(v, b.thumb ? Buffer.from(b.thumb.replace(/^data:image\/png;base64,/, ''), 'base64') : undefined, adminCredentials().user);
      return json(res, 200, librarySummary(true));
    }
    const restore = /^\/api\/admin\/library\/visuals\/([\w-]+)\/restore$/.exec(p);
    if (restore && m === 'POST') {
      restoreVisual(restore[1], adminCredentials().user);
      return json(res, 200, librarySummary(true));
    }
    const del = /^\/api\/admin\/library\/visuals\/([\w-]+)$/.exec(p);
    if (del && m === 'DELETE') {
      const r = deleteVisual(del[1], adminCredentials().user);
      return r.removed ? json(res, 200, librarySummary(true)) : json(res, 404, { error: 'Visuel introuvable' });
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
