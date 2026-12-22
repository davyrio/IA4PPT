import type { LLMModel } from '../llm/client';

/** Configuration publiée par le serveur InexIA (GET /api/config). */
export interface ServerConfig {
  models: { version: number; allowed: string[]; labels: Record<string, string>; default?: string };
}

/** Configuration du serveur ; null s'il est injoignable (le volet fonctionne alors sans filtre). */
export async function fetchServerConfig(): Promise<ServerConfig | null> {
  try {
    const res = await fetch(`${import.meta.env.BASE_URL}api/config`, { cache: 'no-store' });
    if (!res.ok) return null;
    return (await res.json()) as ServerConfig;
  } catch {
    return null;
  }
}

/** Modèles proposés à l'utilisateur : ceux de sa clé ∩ ceux autorisés par l'admin (liste vide : tous). */
export function eligibleModels(userModels: LLMModel[], cfg: ServerConfig | null | undefined): LLMModel[] {
  const allowed = cfg?.models.allowed ?? [];
  if (!allowed.length) return userModels;
  return userModels.filter((m) => allowed.includes(m.id));
}

export const modelLabel = (id: string, cfg: ServerConfig | null | undefined) => cfg?.models.labels[id] || id;
