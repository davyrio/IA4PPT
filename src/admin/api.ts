/** Appels à l'API d'administration du serveur (jeton de session gardé pour l'onglet). */
const TOKEN = 'inexia.admin.token';

export const adminToken = () => sessionStorage.getItem(TOKEN);
export const adminLogout = () => sessionStorage.removeItem(TOKEN);

export class AdminError extends Error {
  constructor(
    message: string,
    public status: number
  ) {
    super(message);
  }
}

async function call<T>(path: string, init: RequestInit = {}): Promise<T> {
  const res = await fetch(`/api/admin/${path}`, {
    ...init,
    headers: { 'Content-Type': 'application/json', ...(adminToken() ? { Authorization: `Bearer ${adminToken()}` } : {}), ...(init.headers ?? {}) },
  });
  const body = await res.json().catch(() => ({}));
  if (res.status === 401) adminLogout();
  if (!res.ok) throw new AdminError(body.error ?? `Erreur ${res.status}`, res.status);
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
  default?: string;
  allowed: { id: string; label?: string }[];
}
export const getModels = () => call<{ config: ModelsConfig; available: ProxyModel[]; error?: string }>('models');
export const putModels = (v: { allowed: { id: string; label?: string }[]; default?: string }) => call<{ config: ModelsConfig }>('models', { method: 'PUT', body: JSON.stringify(v) });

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
