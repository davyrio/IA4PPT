import { applyCatalog } from '../planner/catalog';

/** Bibliothèque publiée par le serveur (GET /api/library) : modèles de diapositive et visuels de la trame. */
export interface LibraryVisual {
  id: string;
  label: string;
  /** Modèles et nombres d'éléments que le visuel sait présenter */
  fits: Record<string, number[]>;
  count: number;
  /** Visuel en tableau : lignes et colonnes au plus, colonne mise en avant */
  grid?: { rows: number; cols: number; highlight: number };
  source: number | string;
  enabled: boolean;
  thumb: boolean;
}
export interface LibraryPattern {
  id: string;
  label: string;
  when: string;
  needs?: string[];
  enabled?: boolean;
}
export interface LibrarySummary {
  version: number;
  patterns: LibraryPattern[];
  visuals: LibraryVisual[];
}

let current: LibrarySummary | null = null;

export const thumbUrl = (id: string) => `${import.meta.env.BASE_URL}api/library/thumbs/${id}.png`;

/** Bibliothèque du serveur, appliquée au catalogue des modèles ; null si le serveur est injoignable. */
export async function fetchLibrary(): Promise<LibrarySummary | null> {
  try {
    const res = await fetch(`${import.meta.env.BASE_URL}api/library`, { cache: 'no-store' });
    if (!res.ok) return current;
    current = (await res.json()) as LibrarySummary;
    if (current.patterns.length) applyCatalog(current.patterns);
    return current;
  } catch {
    return current;
  }
}

/** Visuel connu de la bibliothèque (dernière lecture). */
export const libraryVisual = (id?: string) => (id ? current?.visuals.find((v) => v.id === id) : undefined);

/** Visuels qui savent présenter ce modèle. */
export const visualsForPattern = (lib: LibrarySummary | null | undefined, pattern: string) => (lib?.visuals ?? []).filter((v) => v.fits[pattern]?.length);
