import fs from 'node:fs';
import path from 'node:path';
import { parse, stringify } from 'yaml';
import type { AppId } from '../src/apps/app.ts';
import { DEFAULT_RULES } from '../src/outlook/types.ts';
import type { OutlookRules } from '../src/outlook/types.ts';

/**
 * Fichiers administrables du serveur (YAML), dans le dossier de données :
 * INEXIA_DATA, ou server-data/ à la racine du projet (hors git).
 * - config/*.yaml : configuration publiée (modèles autorisés…), une copie datée gardée à chaque
 *   enregistrement dans history/ pour revenir en arrière ;
 * - secrets.yaml : clé LiteLLM de l'application et mot de passe admin, jamais renvoyés au volet.
 */
export const DATA_DIR = path.resolve(process.env.INEXIA_DATA ?? path.join(process.cwd(), 'server-data'));

const file = (...p: string[]) => path.join(DATA_DIR, ...p);

export function readYaml<T>(rel: string, fallback: T): T {
  try {
    const raw = fs.readFileSync(file(rel), 'utf8');
    return (parse(raw) as T) ?? fallback;
  } catch {
    return fallback;
  }
}

export function writeYaml(rel: string, value: unknown, header?: string) {
  const target = file(rel);
  fs.mkdirSync(path.dirname(target), { recursive: true });
  // Copie de la version précédente avant de la remplacer
  if (fs.existsSync(target) && rel.startsWith('config/')) {
    const stamp = new Date().toISOString().replace(/[:.]/g, '-');
    const hist = file('history', `${path.basename(rel, '.yaml')}-${stamp}.yaml`);
    fs.mkdirSync(path.dirname(hist), { recursive: true });
    fs.copyFileSync(target, hist);
  }
  const body = stringify(value, { lineWidth: 0 });
  fs.writeFileSync(target, header ? `${header.trim().replace(/^/gm, '# ')}\n${body}` : body, 'utf8');
}

export interface Secrets {
  litellm?: { endpoint?: string; appKey?: string };
  /** Compte admin : mot de passe haché (scrypt) ; `password` en clair n'est lu que pour compatibilité */
  admin?: { user?: string; password?: string; passwordHash?: string; changedAt?: string };
  /** Clé de chiffrement du coffre des jetons des utilisateurs (base64, créée au premier usage) */
  vaultKey?: string;
  /** Application Entra ID : connexion des utilisateurs et accès à Microsoft Graph en leur nom */
  microsoft?: { tenantId?: string; clientId?: string; clientSecret?: string };
  /** Connecteurs : client OAuth inscrit, ou en-tête partagé (clé d'API du service) */
  connectors?: Record<string, ConnectorSecret>;
}

export interface ConnectorSecret {
  clientId?: string;
  clientSecret?: string;
  /** Adresse de retour déclarée à l'inscription du client OAuth */
  redirectUri?: string;
  /** Inscription automatique (enregistrement dynamique) ou client saisi par l'admin */
  registered?: 'dynamic' | 'manual';
  header?: { name: string; value: string };
}

export const readSecrets = () => readYaml<Secrets>('secrets.yaml', {});
export const writeSecrets = (s: Secrets) => writeYaml('secrets.yaml', s, 'Secrets du serveur InexIA : ne pas partager, ne pas versionner.');

/** Modèles autorisés, communs aux applications (config/models.yaml). */
export interface ModelsConfig {
  version: number;
  updatedAt?: string;
  updatedBy?: string;
  /** Modèle proposé par défaut (parmi les autorisés) */
  default?: string;
  /** Modèle qui relit l'image des diapositives ; absent : celui de l'utilisateur */
  review?: string;
  /** Modèle par défaut par application ; absent : `default` */
  defaults?: Partial<Record<AppId, string>>;
  allowed: { id: string; label?: string }[];
}

export const readModels = () => readYaml<ModelsConfig>('config/models.yaml', { version: 0, allowed: [] });
export const writeModels = (m: ModelsConfig) =>
  writeYaml('config/models.yaml', m, "Modèles autorisés pour InexIA. Côté utilisateur : modèles de sa clé LiteLLM ∩ cette liste.\nListe vide : aucun filtre.");

/** Connecteurs déclarés par l'admin (config/connectors.yaml), sans secret. */
export interface ConnectorAuth {
  /** none : aucune ; oauth : connexion de chaque utilisateur ; header : clé fixe du service */
  mode: 'none' | 'oauth' | 'header';
  resource?: string;
  resourceName?: string;
  authorizationServer?: string;
  authorizationEndpoint?: string;
  tokenEndpoint?: string;
  registrationEndpoint?: string;
  scopes?: string[];
  /** Méthodes d'authentification du client acceptées par le serveur de jetons */
  tokenAuthMethods?: string[];
  /** En-tête attendu en mode header (Authorization par défaut) */
  headerName?: string;
}

export interface ConnectorDef {
  id: string;
  name: string;
  url: string;
  /** Description donnée à l'IA : quand utiliser ce connecteur */
  description: string;
  enabled: boolean;
  /** Applications où il est proposé ; absent : toutes */
  apps?: AppId[];
  auth: ConnectorAuth;
  /** Outils autorisés ; absent : tous ceux en lecture seule */
  allowedTools?: string[];
  /** Nom et version annoncés par le serveur MCP */
  /** Nom, version et consignes d'usage annoncés par le serveur MCP (consignes transmises à l'IA) */
  server?: { name?: string; version?: string; protocol?: string; instructions?: string };
  discoveredAt?: string;
}

export interface ConnectorsConfig {
  version: number;
  updatedAt?: string;
  updatedBy?: string;
  connectors: ConnectorDef[];
}

export const readConnectors = () => readYaml<ConnectorsConfig>('config/connectors.yaml', { version: 0, connectors: [] });
export const writeConnectors = (c: ConnectorsConfig) =>
  writeYaml('config/connectors.yaml', c, "Connecteurs MCP d'InexIA (sans secret : clients OAuth et clés dans secrets.yaml).");

/** Règles d'Outlook (config/outlook.yaml) : valeurs prudentes tant que rien n'est enregistré. */
export function readRules(): OutlookRules {
  return cleanRules(readYaml<Partial<OutlookRules>>('config/outlook.yaml', {}));
}
export const writeRules = (r: OutlookRules) => writeYaml('config/outlook.yaml', r, "Règles d'InexIA dans Outlook.");

export function cleanRules(v: Partial<OutlookRules>): OutlookRules {
  const n = Math.round(Number(v.maxBatch));
  return {
    allowDelete: v.allowDelete === true,
    maxBatch: n >= 1 ? Math.min(200, n) : DEFAULT_RULES.maxBatch,
    charter: typeof v.charter === 'string' ? v.charter.trim().slice(0, 8000) : '',
    internalDomains: [...new Set((Array.isArray(v.internalDomains) ? v.internalDomains : []).map((d) => String(d).trim().toLowerCase().replace(/^@/, '')).filter((d) => /^[a-z0-9-]+(\.[a-z0-9-]+)+$/.test(d)))].slice(0, 50),
  };
}
