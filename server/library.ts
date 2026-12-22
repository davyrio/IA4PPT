import fs from 'node:fs';
import path from 'node:path';
import { parse } from 'yaml';
import { DATA_DIR, writeYaml } from './store.ts';

/**
 * Bibliothèque : catalogue (YAML) des modèles de diapositive et des visuels de la trame,
 * visuels (JSON, formes et jetons) et vignettes (PNG).
 * Chaque fichier est lu dans server-data/library/ s'il existe, sinon dans server/seed/library/
 * (valeurs livrées avec l'application). Les modifications de l'admin vont dans server-data.
 */
const SEED = path.resolve(process.cwd(), 'server', 'seed', 'library');
const DATA = path.join(DATA_DIR, 'library');

const pick = (...rel: string[]) => {
  const own = path.join(DATA, ...rel);
  return fs.existsSync(own) ? own : path.join(SEED, ...rel);
};

export interface CatalogPattern {
  id: string;
  label: string;
  when: string;
  needs?: string[];
  enabled?: boolean;
}
export interface CatalogVisual {
  id: string;
  label: string;
  enabled?: boolean;
}
export interface Catalog {
  version: number;
  updatedAt?: string;
  updatedBy?: string;
  patterns: CatalogPattern[];
  visuals: CatalogVisual[];
}

interface StoredVisual {
  id: string;
  label: string;
  source: number | string;
  fits: Record<string, number[]>;
  count: number;
  [k: string]: unknown;
}

const readFile = (file: string): Catalog | undefined => {
  try {
    const c = parse(fs.readFileSync(file, 'utf8')) as Catalog;
    return { version: c.version ?? 0, patterns: c.patterns ?? [], visuals: c.visuals ?? [], updatedAt: c.updatedAt, updatedBy: c.updatedBy };
  } catch {
    return undefined;
  }
};

/** Catalogue de l'admin, complété des modèles et visuels livrés depuis (nouvelle version de l'application). */
export function readCatalog(): Catalog {
  const seed = readFile(path.join(SEED, 'catalog.yaml')) ?? { version: 0, patterns: [], visuals: [] };
  const own = fs.existsSync(path.join(DATA, 'catalog.yaml')) ? readFile(path.join(DATA, 'catalog.yaml')) : undefined;
  if (!own) return seed;
  const patterns = [...own.patterns, ...seed.patterns.filter((p) => !own.patterns.some((o) => o.id === p.id))];
  const visuals = [...own.visuals, ...seed.visuals.filter((v) => !own.visuals.some((o) => o.id === v.id))];
  return { ...own, patterns, visuals };
}

export function writeCatalog(c: Catalog) {
  writeYaml('library/catalog.yaml', c, "Bibliothèque InexIA PowerPoint (modèles de diapositive, visuels de la trame).\nLes identifiants de modèles sont liés au code de rendu : on ne peut pas en ajouter ici.");
}

let cache: { file: string; mtime: number; visuals: StoredVisual[] } | undefined;

function storedVisuals(): StoredVisual[] {
  const file = pick('visuels.json');
  const mtime = fs.statSync(file).mtimeMs;
  if (cache?.file !== file || cache.mtime !== mtime) {
    cache = { file, mtime, visuals: (JSON.parse(fs.readFileSync(file, 'utf8')) as { visuals: StoredVisual[] }).visuals };
  }
  return cache.visuals;
}

/** Visuels actifs, libellés du catalogue appliqués (avec formes : pour le rendu). */
export function activeVisuals() {
  const cat = new Map(readCatalog().visuals.map((v) => [v.id, v]));
  return storedVisuals()
    .filter((v) => cat.get(v.id)?.enabled !== false)
    .map((v) => ({ ...v, label: cat.get(v.id)?.label || v.label }));
}

/** Résumé de la bibliothèque (sans formes) : pour le choix dans le plan et l'administration. */
export function librarySummary(all = false) {
  const cat = readCatalog();
  const byId = new Map(cat.visuals.map((v) => [v.id, v]));
  const visuals = storedVisuals()
    .map((v) => ({
      id: v.id,
      label: byId.get(v.id)?.label || v.label,
      fits: v.fits,
      count: v.count,
      source: Number(v.source),
      enabled: byId.get(v.id)?.enabled !== false,
      thumb: fs.existsSync(pick('thumbs', `${v.id}.png`)),
    }))
    .filter((v) => all || v.enabled);
  // Tous les modèles, avec leur état : le volet applique libellés, ordre et désactivations
  return { version: cat.version, patterns: cat.patterns.map((p) => ({ ...p, enabled: p.enabled !== false })), visuals };
}

/** Vignette d'un visuel (chemin), ou undefined. */
export function thumbFile(id: string): string | undefined {
  if (!/^[\w-]+$/.test(id)) return undefined;
  const f = pick('thumbs', `${id}.png`);
  return fs.existsSync(f) ? f : undefined;
}
