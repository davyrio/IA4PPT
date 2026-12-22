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
  /** Visuel livré retiré de la bibliothèque par l'admin */
  deleted?: boolean;
}
export interface Catalog {
  version: number;
  updatedAt?: string;
  updatedBy?: string;
  patterns: CatalogPattern[];
  visuals: CatalogVisual[];
}

export interface StoredVisual {
  id: string;
  label: string;
  /** Visuel en tableau (lignes, colonnes, colonne mise en avant…) */
  grid?: { rows: number; cols: number; highlight: number };
  /** Page de la trame (nombre) ou « fichier, p. N » pour un visuel importé */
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

const cache = new Map<string, { mtime: number; visuals: StoredVisual[] }>();
const ADDED = path.join(DATA, 'visuels-ajouts.json');

function readVisualsFile(file: string): StoredVisual[] {
  if (!fs.existsSync(file)) return [];
  const mtime = fs.statSync(file).mtimeMs;
  const c = cache.get(file);
  if (c?.mtime === mtime) return c.visuals;
  const visuals = (JSON.parse(fs.readFileSync(file, 'utf8')) as { visuals: StoredVisual[] }).visuals ?? [];
  cache.set(file, { mtime, visuals });
  return visuals;
}

/** Visuels livrés (sauf ceux retirés) et visuels ajoutés par l'administration. */
function storedVisuals(): StoredVisual[] {
  const removed = new Set(readCatalog().visuals.filter((v) => v.deleted).map((v) => v.id));
  const added = readVisualsFile(ADDED);
  return [...readVisualsFile(pick('visuels.json')).filter((v) => !added.some((a) => a.id === v.id)), ...added].filter((v) => !removed.has(v.id));
}

/** Ajoute (ou remplace) un visuel construit dans l'administration, avec sa vignette. */
export function addVisual(v: StoredVisual, thumb: Buffer | undefined, user: string) {
  const added = readVisualsFile(ADDED).filter((a) => a.id !== v.id);
  fs.mkdirSync(DATA, { recursive: true });
  fs.writeFileSync(ADDED, JSON.stringify({ version: 1, visuals: [...added, v] }));
  if (thumb) {
    fs.mkdirSync(path.join(DATA, 'thumbs'), { recursive: true });
    fs.writeFileSync(path.join(DATA, 'thumbs', `${v.id}.png`), thumb);
  }
  const cat = readCatalog();
  const visuals = [...cat.visuals.filter((x) => x.id !== v.id), { id: v.id, label: v.label, enabled: true }];
  writeCatalog({ ...cat, version: cat.version + 1, updatedAt: new Date().toISOString(), updatedBy: user, visuals });
}

/** Retire un visuel : supprimé s'il a été ajouté, marqué retiré s'il est livré avec l'application. */
export function deleteVisual(id: string, user: string) {
  const added = readVisualsFile(ADDED);
  const wasAdded = added.some((a) => a.id === id);
  if (wasAdded) {
    fs.writeFileSync(ADDED, JSON.stringify({ version: 1, visuals: added.filter((a) => a.id !== id) }));
    fs.rmSync(path.join(DATA, 'thumbs', `${id}.png`), { force: true });
  }
  const cat = readCatalog();
  const shipped = readVisualsFile(path.join(SEED, 'visuels.json')).some((v) => v.id === id);
  const visuals = cat.visuals.filter((x) => x.id !== id);
  if (shipped) visuals.push({ id, label: cat.visuals.find((x) => x.id === id)?.label ?? id, enabled: false, deleted: true });
  writeCatalog({ ...cat, version: cat.version + 1, updatedAt: new Date().toISOString(), updatedBy: user, visuals });
  return { removed: wasAdded || shipped };
}

/** Remet un visuel livré retiré, actif. */
export function restoreVisual(id: string, user: string) {
  const cat = readCatalog();
  const visuals = cat.visuals.map((x) => (x.id === id ? { id, label: x.label, enabled: true } : x));
  writeCatalog({ ...cat, version: cat.version + 1, updatedAt: new Date().toISOString(), updatedBy: user, visuals });
}

/** Identifiants déjà pris (visuels présents ou retirés). */
export const visualIds = () => new Set([...readVisualsFile(path.join(SEED, 'visuels.json')), ...readVisualsFile(ADDED)].map((v) => v.id));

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
      grid: v.grid ? { rows: v.grid.rows, cols: v.grid.cols, highlight: v.grid.highlight } : undefined,
      source: v.source,
      added: readVisualsFile(ADDED).some((a) => a.id === v.id),
      enabled: byId.get(v.id)?.enabled !== false,
      thumb: fs.existsSync(pick('thumbs', `${v.id}.png`)),
    }))
    .filter((v) => all || v.enabled);
  // Tous les modèles, avec leur état : le volet applique libellés, ordre et désactivations
  const removed = all ? cat.visuals.filter((v) => v.deleted).map((v) => ({ id: v.id, label: v.label })) : undefined;
  return { version: cat.version, patterns: cat.patterns.map((p) => ({ ...p, enabled: p.enabled !== false })), visuals, removed };
}

/** Vignette d'un visuel (chemin), ou undefined. */
export function thumbFile(id: string): string | undefined {
  if (!/^[\w-]+$/.test(id)) return undefined;
  const f = pick('thumbs', `${id}.png`);
  return fs.existsSync(f) ? f : undefined;
}
