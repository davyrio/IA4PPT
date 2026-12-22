import fs from 'node:fs';
import path from 'node:path';
import { parse, stringify } from 'yaml';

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
  admin?: { user?: string; password?: string };
}

export const readSecrets = () => readYaml<Secrets>('secrets.yaml', {});
export const writeSecrets = (s: Secrets) => writeYaml('secrets.yaml', s, 'Secrets du serveur InexIA PowerPoint : ne pas partager, ne pas versionner.');

/** Modèles autorisés pour PowerPoint (config/models.yaml). */
export interface ModelsConfig {
  version: number;
  updatedAt?: string;
  updatedBy?: string;
  /** Modèle proposé par défaut (parmi les autorisés) */
  default?: string;
  allowed: { id: string; label?: string }[];
}

export const readModels = () => readYaml<ModelsConfig>('config/models.yaml', { version: 0, allowed: [] });
export const writeModels = (m: ModelsConfig) =>
  writeYaml('config/models.yaml', m, "Modèles autorisés pour InexIA PowerPoint. Côté utilisateur : modèles de sa clé LiteLLM ∩ cette liste.\nListe vide : aucun filtre.");
