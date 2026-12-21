import type { LLMSettings } from '../state/settings';

/**
 * Connecteurs (préparation) : outils externes que le modèle pourra appeler pendant la conversation
 * et la rédaction.
 * - mcp : serveur MCP, appelé par le proxy LiteLLM (outil « mcp » de l'API Responses) ; le volet
 *   n'appelle jamais le serveur lui-même, ce qui évite les blocages CORS et garde les secrets côté
 *   proxy quand c'est possible.
 * - api : API interne décrite comme une fonction (appelée par le volet, à venir).
 *
 * Rien n'est encore branché dans l'interface de réglage : la structure, le menu « + » et le
 * passage au client existent pour accueillir les premiers connecteurs.
 */
export interface ConnectorConfig {
  id: string;
  name: string;
  kind: 'mcp' | 'api';
  /** mcp : URL du serveur, ou « litellm_proxy » pour un serveur déclaré dans LiteLLM */
  url: string;
  /** Description donnée au modèle : quand utiliser ce connecteur */
  description?: string;
  /** En-têtes (ex. Authorization) : enregistrés sur ce poste uniquement */
  headers?: Record<string, string>;
  /** Outils autorisés (vide = tous) */
  allowedTools?: string[];
  enabled: boolean;
}

export interface ConnectorSummary {
  id: string;
  name: string;
  status: string;
}

export function connectorSummaries(settings: LLMSettings): ConnectorSummary[] {
  return (settings.connectors ?? []).map((c) => ({ id: c.id, name: c.name, status: `${c.kind.toUpperCase()} · ${c.enabled ? 'activé' : 'désactivé'}` }));
}

/** Outils à déclarer dans une requête de l'API Responses pour les connecteurs activés. */
export function connectorTools(settings: LLMSettings): Record<string, unknown>[] {
  return (settings.connectors ?? [])
    .filter((c) => c.enabled && c.kind === 'mcp' && c.url)
    .map((c) => ({
      type: 'mcp',
      server_label: c.name.toLowerCase().replace(/[^a-z0-9_-]+/g, '_').slice(0, 40) || c.id,
      server_url: c.url,
      ...(c.description ? { server_description: c.description } : {}),
      ...(c.headers && Object.keys(c.headers).length ? { headers: c.headers } : {}),
      ...(c.allowedTools?.length ? { allowed_tools: c.allowedTools } : {}),
      require_approval: 'never',
    }));
}
