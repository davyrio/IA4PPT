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
  visuals: { id: string; label: string; fits: Record<string, number[]>; count: number; source: number; enabled: boolean; thumb: boolean }[];
}
export const getLibrary = () => call<AdminLibrary>('library');
export const putLibrary = (v: { patterns: { id: string; label: string; when: string; enabled: boolean }[]; visuals: { id: string; label: string; enabled: boolean }[] }) =>
  call<AdminLibrary>('library', { method: 'PUT', body: JSON.stringify(v) });
