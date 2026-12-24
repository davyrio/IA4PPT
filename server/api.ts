import type { IncomingMessage, ServerResponse } from 'node:http';
import crypto from 'node:crypto';
import { cleanRules, readModels, readRules, readSecrets, writeModels, writeRules, writeSecrets } from './store.ts';
import { APP_IDS, isApp } from '../src/apps/app.ts';
import type { AppId } from '../src/apps/app.ts';
import type { OutlookRules } from '../src/outlook/types.ts';
import { authorizeUrl, microsoftReady, microsoftRoute, microsoftView, saveMicrosoft, testMicrosoft } from './microsoft.ts';
import { mailRoute } from './mail.ts';
import type { ModelsConfig } from './store.ts';
import fs from 'node:fs';
import { activeVisuals, addVisual, deleteVisual, restoreVisual, librarySummary, readCatalog, thumbFile, visualIds, writeCatalog } from './library.ts';
import type { StoredVisual } from './library.ts';
import { createImport, importSource, listImports, readImport, removeImport, slidePreview } from './imports.ts';
import { charterFile, charterInfo, setCharter } from './charter.ts';
import { analyseSlide } from './analyse.ts';
import { AssistError, assistReply } from './assist.ts';
import type { Catalog, CatalogPattern } from './library.ts';
import { DATA_DIR, readConnectors } from './store.ts';
import { adminView, authorizeUrlFor, call, checkUrl, findConnector, finishLogin, HttpError, logout, redirectUriFor, registerClient, removeConnector, saveConnector, startLogin, testConnector, tools, userConnectors } from './connectors.ts';
import type { ConnectorInput } from './connectors.ts';
import { mayUseConnector, mayUseSkill } from './access.ts';
import { discover } from './mcp.ts';
import { allSkills, createSkill, getSkill, publishSkill, removeSkill, restoreSkill, SkillError, skillVersions, summary, updateSkill, usableSkill } from './skills.ts';
import { exportSkill, previewImport, runImport } from './transfer.ts';
import type { ImportMap } from '../src/skills/transfer.ts';
import type { SkillContent } from '../src/skills/types.ts';
import { connectedCounts, getToken, SID } from './vault.ts';

/**
 * API du serveur InexIA (/api/…), montée dans le serveur de dev ou dans server/main.ts.
 *
 * Public :
 *   GET  /api/config                 configuration publiée pour le volet (modèles autorisés)
 *   GET  /api/library                bibliothèque active (modèles de diapositive, visuels sans formes)
 *   GET  /api/library/visuals        visuels actifs avec leurs formes (rendu)
 *   GET  /api/library/thumbs/<id>.png  vignette d'un visuel
 *   GET  /api/library/charter.pptx   masque In Extenso (une diapositive vide), pour les documents d'un autre masque
 * Admin (jeton « Bearer » obtenu par /api/admin/login) :
 *   POST /api/admin/login            { user, password } → { token }
 *   GET  /api/admin/litellm          adresse du proxy, clé de l'application renseignée ou non
 *   PUT  /api/admin/litellm          { endpoint?, appKey? }
 *   GET  /api/admin/models           modèles vus par la clé de l'application + configuration
 *   PUT  /api/admin/models           { allowed: [{id,label?}], default?, review? }
 *   GET  /api/admin/library          toute la bibliothèque (actifs et inactifs)
 *   PUT  /api/admin/library          { patterns, visuals } : libellés, consignes, actifs
 *   (imports de PPTX, analyse, visuels ajoutés : voir docs/DEV.md)
 *
 * Connecteurs MCP — volet (identifiant de session du volet dans l'en-tête X-Inexia-Session) :
 *   GET  /api/connectors                     connecteurs activés et état de connexion
 *   POST /api/connectors/<id>/login          → { url } à ouvrir dans la fenêtre de connexion
 *   POST /api/connectors/<id>/logout
 *   GET  /api/connectors/<id>/tools          outils autorisés
 *   POST /api/connectors/<id>/call           { name, arguments } → résultat
 *   GET  /api/oauth/start?state=…            → page de connexion de l'éditeur
 *   GET  /api/oauth/callback                 retour de l'éditeur → /oauth-done.html
 * Connecteurs MCP — admin :
 *   GET    /api/admin/connectors             connecteurs, adresse de retour, utilisateurs connectés
 *   POST   /api/admin/connectors/discover    { url } → mode d'authentification découvert
 *   POST   /api/admin/connectors             création ; PUT /api/admin/connectors/<id> : mise à jour
 *   DELETE /api/admin/connectors/<id>
 *   POST   /api/admin/connectors/<id>/register   inscription automatique du client OAuth
 *   POST   /api/admin/connectors/<id>/login | logout | test   avec le compte de l'admin
 *
 * Skills — volet :
 *   GET  /api/skills                 Skills publiés (sans leurs textes)
 *   GET  /api/skills/<id>?code=      Skill complet (publié, ou brouillon avec son code d'essai)
 *   GET  /api/skills/essai/<code>    brouillon portant ce code
 * Skills — admin :
 *   GET | POST        /api/admin/skills
 *   GET | PUT | DELETE /api/admin/skills/<id>      { skill, version, enabled }
 *   POST              /api/admin/assist             { messages } : assistant de création de Skills
 *   POST              /api/admin/skills/<id>/publish { enabled }
 *   GET               /api/admin/skills/<id>/export   → { package } à transporter
 *   POST              /api/admin/skills-import        { package } → aperçu ; { package, apply, map, expected } → import
 *   GET               /api/admin/skills/<id>/versions ; POST …/versions/<n>/restore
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

function redirect(res: ServerResponse, location: string) {
  res.statusCode = 302;
  res.setHeader('Location', location);
  res.setHeader('Cache-Control', 'no-store');
  res.end();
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
  // Mot de passe provisoire (admin) tant qu'il n'a pas été changé et que l'authentification
  // d'entreprise n'est pas branchée
  return { user: s.user ?? 'admin', password: s.password ?? 'admin', hash: s.passwordHash, provisional: !s.passwordHash && !s.password };
}

const hashPassword = (pw: string) => {
  const salt = crypto.randomBytes(16);
  return `scrypt$${salt.toString('base64')}$${crypto.scryptSync(pw, salt, 32).toString('base64')}`;
};

function checkPassword(pw: string): boolean {
  const c = adminCredentials();
  if (c.hash) {
    const [, salt, hash] = c.hash.split('$');
    const got = crypto.scryptSync(pw, Buffer.from(salt, 'base64'), 32);
    const want = Buffer.from(hash, 'base64');
    return got.length === want.length && crypto.timingSafeEqual(got, want);
  }
  return safeEqual(pw, c.password);
}

/** Synthèse pour le tableau de bord de l'administration. */
function overview(req: Req) {
  const l = readSecrets().litellm ?? {};
  const models = readModels();
  const lib = librarySummary(true);
  const conn = readConnectors();
  const counts = connectedCounts();
  const imports = listImports();
  return {
    litellm: { endpoint: l.endpoint ?? '', keySet: !!l.appKey },
    models: { allowed: models.allowed.length, default: models.default, version: models.version, updatedAt: models.updatedAt },
    library: {
      version: lib.version,
      patterns: lib.patterns.length,
      patternsOn: lib.patterns.filter((p) => p.enabled).length,
      visuals: lib.visuals.length,
      visualsOn: lib.visuals.filter((v) => v.enabled).length,
      added: lib.visuals.filter((v) => v.added).length,
      removed: lib.removed?.length ?? 0,
    },
    imports: { count: imports.length, last: imports[0]?.uploadedAt },
    connectors: conn.connectors.map((c) => ({ id: c.id, name: c.name, enabled: c.enabled, mode: c.auth.mode, users: counts[c.id] ?? 0 })),
    security: { user: adminCredentials().user, provisional: adminCredentials().provisional, changedAt: readSecrets().admin?.changedAt },
    microsoft: microsoftReady(),
    server: { origin: redirectUriFor(req).replace(/\/api\/oauth\/callback$/, ''), dataDir: DATA_DIR },
  };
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
function publicConfig(app: AppId) {
  const m = readModels();
  return {
    models: {
      version: m.version,
      // Liste vide : pas de filtre (aucune configuration encore faite)
      allowed: m.allowed.map((a) => a.id),
      labels: Object.fromEntries(m.allowed.filter((a) => a.label).map((a) => [a.id, a.label])),
      default: m.defaults?.[app] ?? m.default,
      ...(app === 'powerpoint' ? { review: m.review } : {}),
    },
    ...(app === 'outlook' ? { outlook: readRules() } : {}),
  };
}

async function route(req: Req, res: ServerResponse, url: URL) {
  const p = url.pathname;
  const m = req.method ?? 'GET';

  if (p === '/api/config' && m === 'GET') return json(res, 200, publicConfig(isApp(url.searchParams.get('app')) ? (url.searchParams.get('app') as AppId) : 'powerpoint'));

  if (p === '/api/library' && m === 'GET') return json(res, 200, librarySummary());
  if (p === '/api/library/visuals' && m === 'GET') return json(res, 200, { visuals: activeVisuals() });
  if (p === '/api/library/charter.pptx' && m === 'GET') {
    const data = await charterFile();
    if (!data) return json(res, 404, { error: 'Aucun masque In Extenso sur le serveur : importez un PPTX de la trame dans l\'administration.' });
    res.statusCode = 200;
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.presentationml.presentation');
    res.setHeader('Cache-Control', 'no-store');
    return res.end(data);
  }
  const thumb = /^\/api\/library\/thumbs\/([\w-]+)\.png$/.exec(p);
  if (thumb && m === 'GET') {
    const f = thumbFile(thumb[1]);
    if (!f) return json(res, 404, { error: 'Vignette introuvable' });
    res.setHeader('Content-Type', 'image/png');
    res.setHeader('Cache-Control', 'public, max-age=300');
    return fs.createReadStream(f).pipe(res);
  }

  // Connecteurs : volet
  const sidHeader = String(req.headers['x-inexia-session'] ?? '');
  const sid = SID.test(sidHeader) ? sidHeader : undefined;
  const app: AppId = isApp(req.headers['x-inexia-app']) ? req.headers['x-inexia-app'] : 'powerpoint';
  if (p === '/api/connectors' && m === 'GET') return json(res, 200, { connectors: userConnectors(sid, app) });
  const uc = /^\/api\/connectors\/([\w-]+)\/(login|logout|tools|call)$/.exec(p);
  if (uc) {
    const c = findConnector(uc[1]);
    if (!mayUseConnector(c, sid, app)) throw new HttpError(403, `${c.name} n'est pas ouvert à votre compte.`);
    if (uc[2] === 'login' && m === 'POST') {
      if (!sid) throw new HttpError(400, 'Identifiant de session du volet manquant.');
      return json(res, 200, await startLogin(c, sid, req));
    }
    if (uc[2] === 'logout' && m === 'POST') {
      if (sid) logout(c, sid);
      return json(res, 200, { ok: true });
    }
    if (uc[2] === 'tools' && m === 'GET') return json(res, 200, { tools: (await tools(c, sid)).map(({ name, title, description, inputSchema, annotations }) => ({ name, title: title ?? annotations?.title, description, inputSchema, readOnly: annotations?.readOnlyHint === true })) });
    if (uc[2] === 'call' && m === 'POST') {
      const b = await readBody<{ name?: string; arguments?: Record<string, unknown> }>(req);
      if (!b.name) throw new HttpError(400, 'Outil manquant.');
      return json(res, 200, await call(c, sid, b.name, b.arguments ?? {}));
    }
  }
  // Compte Microsoft et boîte de l'utilisateur : volet Outlook
  if (p === '/api/microsoft/start' && m === 'GET') {
    try {
      return redirect(res, authorizeUrl(url.searchParams, req));
    } catch (e) {
      return redirect(res, `/auth-callback?error=start&state=${encodeURIComponent(url.searchParams.get('state') ?? '')}&error_description=${encodeURIComponent(e instanceof Error ? e.message : String(e))}`);
    }
  }
  if (p.startsWith('/api/microsoft/')) {
    const r = await microsoftRoute(p.slice(15), m, sid, req, () => readBody(req, 200_000));
    if (r !== undefined) return json(res, 200, r);
  }
  if (p.startsWith('/api/mail/')) {
    if (!sid) throw new HttpError(401, 'Connectez-vous avec votre compte Microsoft.', { needsLogin: true });
    const r = await mailRoute(p.slice(10), m, sid, url.searchParams, () => readBody(req, 1_000_000));
    if (r !== undefined) return json(res, 200, r);
  }

  // Skills : volet
  if (p === '/api/skills' && m === 'GET') return json(res, 200, { skills: allSkills().filter((s) => mayUseSkill(s, sid, app)).map((s) => summary(s)) });
  const trial = /^\/api\/skills\/essai\/(essai-[\w-]+)$/.exec(p);
  if (trial && m === 'GET') {
    const s = allSkills().find((x) => x.code === trial[1] && x.app === app);
    if (!s) throw new HttpError(404, "Aucun Skill n'a ce code d'essai.");
    return json(res, 200, { skill: summary(s, true) });
  }
  const us = /^\/api\/skills\/([\w-]+)$/.exec(p);
  if (us && m === 'GET') return json(res, 200, { skill: usableSkill(us[1], url.searchParams.get('code') ?? undefined, sid, app) });

  if (p === '/api/oauth/start' && m === 'GET') {
    try {
      return redirect(res, authorizeUrlFor(url.searchParams.get('state') ?? ''));
    } catch (e) {
      return redirect(res, `/oauth-done.html?status=error&message=${encodeURIComponent(e instanceof Error ? e.message : String(e))}`);
    }
  }
  if (p === '/api/oauth/callback' && m === 'GET') {
    try {
      const r = await finishLogin(url.searchParams);
      return redirect(res, `/oauth-done.html?status=ok&connector=${encodeURIComponent(r.connector)}`);
    } catch (e) {
      return redirect(res, `/oauth-done.html?status=error&message=${encodeURIComponent(e instanceof Error ? e.message : String(e))}`);
    }
  }

  if (p === '/api/admin/login' && m === 'POST') {
    const { user = '', password = '' } = await readBody<{ user?: string; password?: string }>(req);
    const c = adminCredentials();
    if (!safeEqual(user, c.user) || !checkPassword(password)) return json(res, 401, { error: 'Identifiant ou mot de passe incorrect.' });
    const token = crypto.randomBytes(32).toString('hex');
    sessions.set(token, Date.now() + SESSION_MS);
    return json(res, 200, { token, expiresIn: SESSION_MS / 1000 });
  }

  if (p.startsWith('/api/admin/')) {
    if (!authorized(req, m === 'GET' && /\/slides\/\d+\.png$/.test(p) ? url : undefined)) return json(res, 401, { error: 'Session admin expirée : reconnectez-vous.' });

    // Skills : administration
    if (p === '/api/admin/skills') {
      if (m === 'GET') return json(res, 200, { skills: allSkills().map((s) => summary(s, true)) });
      if (m === 'POST') return json(res, 200, { skill: createSkill((await readBody<{ skill?: Partial<SkillContent> }>(req, 3_000_000)).skill ?? {}, adminCredentials().user) });
    }
    // Avant les routes par identifiant ; aperçu sans rien enregistrer, puis import confirmé
    if (p === '/api/admin/skills-import' && m === 'POST') {
      const b = await readBody<{ package?: unknown; apply?: boolean; map?: Partial<ImportMap>; expected?: number }>(req, 3_000_000);
      return json(res, 200, b.apply ? { skill: runImport(b.package, b.map ?? {}, adminCredentials().user, typeof b.expected === 'number' ? b.expected : undefined) } : { preview: previewImport(b.package) });
    }
    const sk = /^\/api\/admin\/skills\/([\w-]+)(?:\/(publish|versions|export)(?:\/(\d+)\/restore)?)?$/.exec(p);
    if (sk) {
      const [, id, part, version] = sk;
      const user = adminCredentials().user;
      if (!part && m === 'GET') return json(res, 200, { skill: getSkill(id) });
      if (!part && m === 'PUT') {
        const b = await readBody<{ skill?: Partial<SkillContent>; version?: number; enabled?: boolean }>(req, 3_000_000);
        return json(res, 200, { skill: updateSkill(id, { ...(b.skill ?? {}), enabled: b.enabled }, user, b.version) });
      }
      if (!part && m === 'DELETE') {
        removeSkill(id);
        return json(res, 200, { ok: true });
      }
      if (part === 'export' && m === 'GET') return json(res, 200, { package: exportSkill(id) });
      if (part === 'publish' && m === 'POST') return json(res, 200, { skill: publishSkill(id, !!(await readBody<{ enabled?: boolean }>(req)).enabled) });
      if (part === 'versions' && !version && m === 'GET') return json(res, 200, { versions: skillVersions(id) });
      if (part === 'versions' && version && m === 'POST') return json(res, 200, { skill: restoreSkill(id, Number(version), user) });
    }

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

    if (p === '/api/admin/outlook') {
      if (m === 'GET') return json(res, 200, { rules: readRules() });
      if (m === 'PUT') {
        const rules = cleanRules(await readBody<Partial<OutlookRules>>(req));
        writeRules(rules);
        return json(res, 200, { rules });
      }
    }
    if (p === '/api/admin/microsoft') {
      if (m === 'PUT') saveMicrosoft(await readBody<{ tenantId?: string; clientId?: string; clientSecret?: string }>(req));
      if (m === 'GET' || m === 'PUT') return json(res, 200, microsoftView(req));
    }
    if (p === '/api/admin/microsoft/test' && m === 'POST') return json(res, 200, await testMicrosoft());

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
        const b = await readBody<{ allowed?: { id: string; label?: string }[]; default?: string; defaults?: Record<string, unknown>; review?: string }>(req);
        const allowed = (b.allowed ?? []).filter((a) => a && typeof a.id === 'string' && a.id.trim()).map((a) => ({ id: a.id.trim(), ...(a.label?.trim() ? { label: a.label.trim() } : {}) }));
        const prev = readModels();
        const next: ModelsConfig = {
          version: prev.version + 1,
          updatedAt: new Date().toISOString(),
          updatedBy: adminCredentials().user,
          default: b.default && allowed.some((a) => a.id === b.default) ? b.default : allowed[0]?.id,
          // Liste vide : pas de filtre, tout modèle du proxy convient
          ...(b.review?.trim() && (!allowed.length || allowed.some((a) => a.id === b.review)) ? { review: b.review.trim() } : {}),
          defaults: Object.fromEntries(APP_IDS.flatMap((a) => (a !== 'powerpoint' && allowed.some((x) => x.id === b.defaults?.[a]) ? [[a, b.defaults![a]]] : []))),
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

    if (p === '/api/admin/overview' && m === 'GET') return json(res, 200, overview(req));
    if (p === '/api/admin/password' && m === 'PUT') {
      const b = await readBody<{ current?: string; next?: string }>(req);
      if (!checkPassword(b.current ?? '')) throw new HttpError(400, 'Mot de passe actuel incorrect.');
      const next = b.next ?? '';
      if (next.length < 10) throw new HttpError(400, 'Le nouveau mot de passe doit faire au moins 10 caractères.');
      if (/^admin/i.test(next) || /password|motdepasse/i.test(next)) throw new HttpError(400, 'Choisissez un mot de passe moins prévisible.');
      const s = readSecrets();
      s.admin = { user: s.admin?.user ?? 'admin', passwordHash: hashPassword(next), changedAt: new Date().toISOString() };
      writeSecrets(s);
      // Les autres sessions admin sont fermées
      const mine = /^Bearer (.+)$/.exec(req.headers.authorization ?? '')?.[1];
      for (const t of [...sessions.keys()]) if (t !== mine) sessions.delete(t);
      return json(res, 200, { ok: true, changedAt: s.admin.changedAt });
    }

    // Connecteurs MCP
    if (p === '/api/admin/connectors' && m === 'GET')
      return json(res, 200, { ...readConnectors(), connectors: readConnectors().connectors.map((c) => adminView(c, req)), redirectUri: redirectUriFor(req), connected: connectedCounts() });
    if (p === '/api/admin/connectors/discover' && m === 'POST') {
      const b = await readBody<{ url?: string }>(req);
      return json(res, 200, { url: checkUrl(b.url ?? ''), ...(await discover(checkUrl(b.url ?? ''))) });
    }
    if (p === '/api/admin/connectors' && m === 'POST') return json(res, 200, adminView(saveConnector({ ...(await readBody<ConnectorInput>(req)), id: undefined }, adminCredentials().user), req));
    const ac = /^\/api\/admin\/connectors\/([\w-]+)(?:\/(register|login|logout|test|me))?$/.exec(p);
    if (ac) {
      const [, id, action] = ac;
      if (!action && m === 'PUT') return json(res, 200, adminView(saveConnector({ ...(await readBody<ConnectorInput>(req)), id }, adminCredentials().user), req));
      if (!action && m === 'DELETE') {
        removeConnector(id, adminCredentials().user);
        return json(res, 200, { ok: true });
      }
      const c = findConnector(id);
      if (action === 'register' && m === 'POST') {
        await registerClient(c, redirectUriFor(req));
        return json(res, 200, adminView(findConnector(id), req));
      }
      if (action === 'login' && m === 'POST') {
        if (!sid) throw new HttpError(400, 'Identifiant de session manquant.');
        return json(res, 200, await startLogin(c, sid, req));
      }
      if (action === 'logout' && m === 'POST') {
        if (sid) logout(c, sid);
        return json(res, 200, { ok: true });
      }
      if (action === 'test' && m === 'POST') return json(res, 200, await testConnector(c, sid));
      if (action === 'me' && m === 'GET') {
        const t = sid && c.auth.mode === 'oauth' ? getToken(sid, c.id) : undefined;
        return json(res, 200, { connected: c.auth.mode !== 'oauth' || !!t, connectedAt: t?.connectedAt });
      }
    }

    // Import de PPTX : enregistrement, aperçus, source
    if (p === '/api/admin/imports' && m === 'GET') return json(res, 200, { imports: listImports() });
    if (p === '/api/admin/imports' && m === 'POST') {
      const name = decodeURIComponent(String(req.headers['x-file-name'] ?? 'import.pptx'));
      const data = await readRaw(req, 150 * 1024 * 1024);
      return json(res, 200, createImport(name, data));
    }
    // Masque ajouté aux documents d'un autre masque : tiré d'un import au choix
    if (p === '/api/admin/charter' && m === 'GET') {
      await charterFile();
      return json(res, 200, { charter: charterInfo() });
    }
    if (p === '/api/admin/charter' && m === 'PUT') {
      const { id } = await readBody<{ id?: string }>(req);
      try {
        return json(res, 200, { charter: await setCharter(String(id ?? '')) });
      } catch (e) {
        return json(res, 400, { error: e instanceof Error ? e.message : String(e) });
      }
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

    // Assistant de création de Skills (exemples en mémoire le temps de l'appel)
    if (p === '/api/admin/assist' && m === 'POST') {
      try {
        return json(res, 200, await assistReply((await readBody<{ messages?: unknown }>(req, 40_000_000)).messages));
      } catch (e) {
        if (e instanceof AssistError) return json(res, 502, { error: e.message });
        throw e;
      }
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
    // Retour de Microsoft : page servie à l'adresse déclarée dans Azure
    if (url.pathname === '/auth-callback') req.url = `/auth-callback.html${url.search}`;
    if (!url.pathname.startsWith('/api/')) return next();
    route(req, res, url).catch((e) => (e instanceof SkillError ? json(res, e.status, { error: e.message }) : e instanceof HttpError ? json(res, e.status, { error: e.message, ...e.extra }) : json(res, 500, { error: e instanceof Error ? e.message : String(e) })));
  };
}
