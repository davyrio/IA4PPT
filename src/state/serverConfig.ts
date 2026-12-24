import { currentApp } from '../apps/current';
import type { OutlookRules } from '../outlook/types';
import type { LLMModel } from '../llm/client';

/** Configuration publiée par le serveur InexIA (GET /api/config). */
export interface ServerConfig {
  models: { version: number; allowed: string[]; labels: Record<string, string>; default?: string; review?: string };
  /** Règles d'Outlook, dans ce volet seulement */
  outlook?: OutlookRules;
}

/** Configuration du serveur ; null s'il est injoignable (le volet fonctionne alors sans filtre). */
export async function fetchServerConfig(): Promise<ServerConfig | null> {
  try {
    const res = await fetch(`${import.meta.env.BASE_URL}api/config?app=${currentApp}`, { cache: 'no-store' });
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

/** Modèle qui relit les diapositives : celui de l'administration si la clé de l'utilisateur y a droit. */
export function reviewModel(models: LLMModel[] | null, cfg: ServerConfig | null | undefined, own: string): string {
  const wanted = cfg?.models.review;
  return wanted && models?.some((m) => m.id === wanted) ? wanted : own;
}

export const modelLabel = (id: string, cfg: ServerConfig | null | undefined) => cfg?.models.labels[id] || id;
