import type { AppId } from '../apps/app';
import type { OutlookRules } from '../outlook/types';
import type { ImportMap, ImportPreview, SkillPackage } from '../skills/transfer';
import { sessionId } from '../connectors/client';
import type { SkillContent, SkillDef, SkillSummary } from '../skills/types';
/** Appels à l'API d'administration du serveur (jeton de session gardé pour l'onglet). */
const TOKEN = 'inexia.admin.token';

export const adminToken = () => sessionStorage.getItem(TOKEN);
export const adminLogout = () => sessionStorage.removeItem(TOKEN);

export class AdminError extends Error {
  status: number;
  /** Connexion au connecteur requise (et non session d'administration expirée) */
  needsLogin: boolean;
  constructor(message: string, status: number, needsLogin = false) {
    super(message);
    this.status = status;
    this.needsLogin = needsLogin;
  }
}

async function call<T>(path: string, init: RequestInit = {}): Promise<T> {
  const res = await fetch(`/api/admin/${path}`, {
    ...init,
    headers: { 'Content-Type': 'application/json', ...(adminToken() ? { Authorization: `Bearer ${adminToken()}` } : {}), ...(init.headers ?? {}) },
  });
  const body = await res.json().catch(() => ({}));
  // 401 avec needsLogin : connexion de l'admin au connecteur, pas sa session d'administration
  if (res.status === 401 && !body.needsLogin) adminLogout();
  if (!res.ok) throw new AdminError(body.error ?? `Erreur ${res.status}`, res.status, !!body.needsLogin);
  return body as T;
}

export async function adminLogin(user: string, password: string) {
  const r = await call<{ token: string }>('login', { method: 'POST', body: JSON.stringify({ user, password }) });
  sessionStorage.setItem(TOKEN, r.token);
}

export interface LiteLLMInfo {
  endpoint: string;
  keySet: boolean;
  keyMask: string;
}
export const getLiteLLM = () => call<LiteLLMInfo>('litellm');
export const putLiteLLM = (v: { endpoint?: string; appKey?: string }) => call<LiteLLMInfo>('litellm', { method: 'PUT', body: JSON.stringify(v) });

export interface ProxyModel {
  id: string;
  provider?: string;
  mode?: string;
  inputPerM?: number;
  outputPerM?: number;
  webSearch?: boolean;
  vision?: boolean;
  pdf?: boolean;
}
export interface ModelsConfig {
  version: number;
  updatedAt?: string;
  updatedBy?: string;
  /** Modèle par défaut de PowerPoint, et des applications sans choix propre */
  default?: string;
  /** Modèle par défaut des autres applications */
  defaults?: Partial<Record<AppId, string>>;
  /** Modèle qui relit l'image des diapositives */
  review?: string;
  allowed: { id: string; label?: string }[];
}
export const getModels = () => call<{ config: ModelsConfig; available: ProxyModel[]; error?: string }>('models');
export const putModels = (v: { allowed: { id: string; label?: string }[]; default?: string; defaults?: ModelsConfig['defaults']; review?: string }) => call<{ config: ModelsConfig }>('models', { method: 'PUT', body: JSON.stringify(v) });

export interface AdminLibrary {
  version: number;
  patterns: { id: string; label: string; when: string; needs?: string[]; enabled?: boolean }[];
  visuals: { id: string; label: string; fits: Record<string, number[]>; count: number; grid?: { rows: number; cols: number; highlight: number }; source: number | string; enabled: boolean; thumb: boolean; added?: boolean }[];
  /** Visuels livrés retirés de la bibliothèque (restaurables) */
  removed?: { id: string; label: string }[];
}
export const getLibrary = () => call<AdminLibrary>('library');
export const putLibrary = (v: { patterns: { id: string; label: string; when: string; enabled: boolean }[]; visuals: { id: string; label: string; enabled: boolean }[] }) =>
  call<AdminLibrary>('library', { method: 'PUT', body: JSON.stringify(v) });

export const deleteLibraryVisual = (id: string) => call<AdminLibrary>(`library/visuals/${encodeURIComponent(id)}`, { method: 'DELETE' });
export const restoreLibraryVisual = (id: string) => call<AdminLibrary>(`library/visuals/${encodeURIComponent(id)}/restore`, { method: 'POST' });
export const addLibraryVisual = (visual: unknown, thumb?: string, replace = false) => call<AdminLibrary>('library/visuals', { method: 'POST', body: JSON.stringify({ visual, thumb, replace }) });

/** PPTX importés (aperçus rendus par PowerPoint sur le serveur) */
export interface ImportMeta {
  id: string;
  name: string;
  uploadedAt: string;
  size: number;
  status: 'rendering' | 'ready' | 'no-preview' | 'error';
  total?: number;
  rendered: number;
  error?: string;
}
export const listImports = () => call<{ imports: ImportMeta[] }>('imports');
export const getImport = (id: string) => call<ImportMeta>(`imports/${id}`);
export const deleteImport = (id: string) => call<{ ok: true }>(`imports/${id}`, { method: 'DELETE' });

/** Masque In Extenso ajouté aux documents qui en utilisent un autre */
export interface CharterInfo {
  importId: string;
  name: string;
  at: string;
}
export const getCharter = () => call<{ charter: CharterInfo | null }>('charter');
export const putCharter = (id: string) => call<{ charter: CharterInfo | null }>('charter', { method: 'PUT', body: JSON.stringify({ id }) });

export async function uploadImport(file: File): Promise<ImportMeta> {
  const res = await fetch('/api/admin/imports', {
    method: 'POST',
    headers: { Authorization: `Bearer ${adminToken()}`, 'X-File-Name': encodeURIComponent(file.name), 'Content-Type': 'application/octet-stream' },
    body: file,
  });
  const body = await res.json().catch(() => ({}));
  if (!res.ok) throw new AdminError(body.error ?? `Erreur ${res.status}`, res.status);
  return body as ImportMeta;
}

export async function importSource(id: string): Promise<ArrayBuffer> {
  const res = await fetch(`/api/admin/imports/${id}/source.pptx`, { headers: { Authorization: `Bearer ${adminToken()}` } });
  if (!res.ok) throw new AdminError(`Fichier introuvable (${res.status})`, res.status);
  return res.arrayBuffer();
}

/** Aperçu d'une diapositive importée (jeton dans l'adresse : affiché par <img>). */
export const slidePreviewUrl = (id: string, n: number) => `/api/admin/imports/${id}/slides/${n}.png?t=${encodeURIComponent(adminToken() ?? '')}`;

export interface AnalyseProposal {
  suitable: boolean;
  pattern: string;
  count: number;
  label: string;
  alsoFits: { pattern: string; count: number }[];
  items: { shapes: { id: number; paras: string[] }[] }[];
  remove: number[];
  diagnostic: string;
  highlight: number;
}
export const analyseSlide = (v: { importId: string; slide: number; shapes: unknown[]; patterns: unknown[] }) =>
  call<{ proposal?: AnalyseProposal; model: string; error?: string }>('analyse', { method: 'POST', body: JSON.stringify(v) });

// ——— Tableau de bord, sécurité ———

export interface Overview {
  litellm: { endpoint: string; keySet: boolean };
  models: { allowed: number; default?: string; version: number; updatedAt?: string };
  library: { version: number; patterns: number; patternsOn: number; visuals: number; visualsOn: number; added: number; removed: number };
  imports: { count: number; last?: string };
  connectors: { id: string; name: string; enabled: boolean; mode: ConnectorMode; users: number }[];
  security: { user: string; provisional: boolean; changedAt?: string };
  /** Connexion Microsoft configurée */
  microsoft: boolean;
  server: { origin: string; dataDir: string };
}
export const getOverview = () => call<Overview>('overview');
export const changePassword = (current: string, next: string) => call<{ ok: true; changedAt: string }>('password', { method: 'PUT', body: JSON.stringify({ current, next }) });

// ——— Connecteurs MCP ———

export type ConnectorMode = 'none' | 'oauth' | 'header';

export interface ConnectorAuth {
  mode: ConnectorMode;
  resource?: string;
  resourceName?: string;
  authorizationServer?: string;
  authorizationEndpoint?: string;
  tokenEndpoint?: string;
  registrationEndpoint?: string;
  scopes?: string[];
  tokenAuthMethods?: string[];
  headerName?: string;
}

export interface AdminConnector {
  id: string;
  name: string;
  url: string;
  description: string;
  enabled: boolean;
  /** Applications où il est proposé ; absent : toutes */
  apps?: AppId[];
  auth: ConnectorAuth;
  allowedTools?: string[];
  server?: { name?: string; version?: string; protocol?: string; instructions?: string };
  discoveredAt?: string;
  client?: { clientId: string; hasSecret: boolean; registered?: 'dynamic' | 'manual'; redirectUri: string; redirectOk: boolean };
  header?: { name: string; set: boolean; mask: string };
}

export interface Discovery {
  url: string;
  auth: ConnectorAuth;
  server?: { name?: string; version?: string; protocol?: string };
  steps: string[];
  warnings: string[];
}

export interface McpToolInfo {
  name: string;
  title?: string;
  description?: string;
  inputSchema?: Record<string, unknown>;
  annotations?: { title?: string; readOnlyHint?: boolean; destructiveHint?: boolean; openWorldHint?: boolean };
  allowed: boolean;
}

export interface ConnectorInput {
  name?: string;
  url?: string;
  description?: string;
  enabled?: boolean;
  apps?: AppId[];
  auth?: ConnectorAuth;
  allowedTools?: string[] | null;
  server?: AdminConnector['server'];
  discoveredAt?: string;
  headerName?: string;
  headerValue?: string;
  clientId?: string;
  clientSecret?: string;
}

/** Identifiant de session de l'admin pour ses propres connexions aux connecteurs (test). */
export const adminSid = sessionId;
const asMe = () => ({ 'X-Inexia-Session': adminSid() });
const cpath = (id: string, part = '') => `connectors/${encodeURIComponent(id)}${part ? `/${part}` : ''}`;

export const listConnectors = () => call<{ version: number; updatedAt?: string; connectors: AdminConnector[]; redirectUri: string; connected: Record<string, number> }>('connectors');
export const discoverConnector = (url: string) => call<Discovery>('connectors/discover', { method: 'POST', body: JSON.stringify({ url }) });
export const createConnector = (v: ConnectorInput) => call<AdminConnector>('connectors', { method: 'POST', body: JSON.stringify(v) });
export const updateConnector = (id: string, v: ConnectorInput) => call<AdminConnector>(cpath(id), { method: 'PUT', body: JSON.stringify(v) });
export const deleteConnector = (id: string) => call<{ ok: true }>(cpath(id), { method: 'DELETE' });
export const registerConnector = (id: string) => call<AdminConnector>(cpath(id, 'register'), { method: 'POST' });
export const connectorMe = (id: string) => call<{ connected: boolean; connectedAt?: string }>(cpath(id, 'me'), { headers: asMe() });
export const connectorLogin = (id: string) => call<{ url: string }>(cpath(id, 'login'), { method: 'POST', headers: asMe() });
export const connectorLogout = (id: string) => call<{ ok: true }>(cpath(id, 'logout'), { method: 'POST', headers: asMe() });
export const testConnectorApi = (id: string) =>
  call<{ server: { name?: string; version?: string; protocol?: string; instructions?: string }; tools: McpToolInfo[] }>(cpath(id, 'test'), { method: 'POST', headers: asMe() });

// ——— Outlook et compte Microsoft ———

export const getOutlookRules = () => call<{ rules: OutlookRules }>('outlook').then((r) => r.rules);
export const putOutlookRules = (rules: OutlookRules) => call<{ rules: OutlookRules }>('outlook', { method: 'PUT', body: JSON.stringify(rules) }).then((r) => r.rules);

export interface MicrosoftInfo {
  tenantId: string;
  clientId: string;
  secretSet: boolean;
  redirectUri: string;
  users: number;
}
export const getMicrosoft = () => call<MicrosoftInfo>('microsoft');
export const putMicrosoft = (v: { tenantId: string; clientId: string; clientSecret?: string }) => call<MicrosoftInfo>('microsoft', { method: 'PUT', body: JSON.stringify(v) });
export const testMicrosoft = () => call<{ ok: boolean; message: string }>('microsoft/test', { method: 'POST' });

// ——— Skills ———

export const assistCall = (messages: unknown[], signal?: AbortSignal) => call<{ text: string }>('assist', { method: 'POST', body: JSON.stringify({ messages }), signal }).then((r) => r.text);
export const listSkills = () => call<{ skills: SkillSummary[] }>('skills').then((r) => r.skills);
export const getSkill = (id: string) => call<{ skill: SkillDef }>(`skills/${encodeURIComponent(id)}`).then((r) => r.skill);
export const createSkill = (skill: SkillContent) => call<{ skill: SkillDef }>('skills', { method: 'POST', body: JSON.stringify({ skill }) }).then((r) => r.skill);
export const saveSkill = (id: string, skill: SkillContent, version: number) => call<{ skill: SkillDef }>(`skills/${encodeURIComponent(id)}`, { method: 'PUT', body: JSON.stringify({ skill, version }) }).then((r) => r.skill);
export const publishSkill = (id: string, enabled: boolean) => call<{ skill: SkillDef }>(`skills/${encodeURIComponent(id)}/publish`, { method: 'POST', body: JSON.stringify({ enabled }) }).then((r) => r.skill);
export const deleteSkill = (id: string) => call<{ ok: true }>(`skills/${encodeURIComponent(id)}`, { method: 'DELETE' });
export const exportSkill = (id: string) => call<{ package: SkillPackage }>(`skills/${encodeURIComponent(id)}/export`).then((r) => r.package);
export const previewImport = (pkg: unknown) => call<{ preview: ImportPreview }>('skills-import', { method: 'POST', body: JSON.stringify({ package: pkg }) }).then((r) => r.preview);
/** `expected` : version à remplacer ; absente : nouveau Skill en brouillon */
export const importPackage = (pkg: unknown, map: ImportMap, expected?: number) => call<{ skill: SkillDef }>('skills-import', { method: 'POST', body: JSON.stringify({ package: pkg, apply: true, map, expected }) }).then((r) => r.skill);
export interface SkillVersion {
  version: number;
  name: string;
  updatedAt: string;
  updatedBy: string;
}
export const skillVersions = (id: string) => call<{ versions: SkillVersion[] }>(`skills/${encodeURIComponent(id)}/versions`).then((r) => r.versions);
export const restoreSkill = (id: string, version: number) => call<{ skill: SkillDef }>(`skills/${encodeURIComponent(id)}/versions/${version}/restore`, { method: 'POST' }).then((r) => r.skill);
