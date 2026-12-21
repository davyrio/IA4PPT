import { LLMSettings } from '../state/settings';

/** Photo libre de droits, quelle que soit la source. */
export interface Photo {
  id: string;
  source: 'unsplash' | 'pexels';
  /** Vignette pour le volet */
  thumb: string;
  /** Image à recadrer (≈ 2000 px) */
  url: string;
  width: number;
  height: number;
  author: string;
  authorUrl: string;
  /** Page de la photo chez la source */
  pageUrl: string;
  alt: string;
  /** Unsplash : à appeler quand la photo est utilisée (règle de l'API) */
  downloadLocation?: string;
}

export type Orientation = 'landscape' | 'portrait' | 'squarish';

export function orientationOf(w: number, h: number): Orientation {
  const r = w / h;
  return r > 1.2 ? 'landscape' : r < 0.83 ? 'portrait' : 'squarish';
}

const UTM = 'utm_source=inexia&utm_medium=referral';

/** Champs utilisés des réponses Unsplash et Pexels */
interface UnsplashRaw {
  id: string;
  width: number;
  height: number;
  urls: { raw: string; small: string };
  links?: { html?: string; download_location?: string };
  user?: { name?: string; links?: { html?: string } };
  alt_description?: string | null;
  description?: string | null;
}
interface PexelsRaw {
  id: number;
  width: number;
  height: number;
  url?: string;
  photographer?: string;
  photographer_url?: string;
  alt?: string;
  src: { original: string; medium: string };
}

async function unsplash(query: string, key: string, perPage: number, orientation?: Orientation, page = 1): Promise<Photo[]> {
  const u = new URL('https://api.unsplash.com/search/photos');
  u.searchParams.set('query', query);
  u.searchParams.set('per_page', String(perPage));
  u.searchParams.set('page', String(page));
  u.searchParams.set('content_filter', 'high');
  if (orientation) u.searchParams.set('orientation', orientation);
  const res = await fetch(u, { headers: { Authorization: `Client-ID ${key}`, 'Accept-Version': 'v1' } });
  if (!res.ok) throw new Error(`Unsplash : ${res.status === 401 ? 'clé refusée' : `erreur ${res.status}`}`);
  const data = await res.json();
  return (data.results ?? []).map(
    (p: UnsplashRaw): Photo => ({
      id: p.id,
      source: 'unsplash',
      thumb: p.urls.small,
      url: `${p.urls.raw}&w=2000&q=80&fm=jpg`,
      width: p.width,
      height: p.height,
      author: p.user?.name ?? 'Unsplash',
      authorUrl: `${p.user?.links?.html ?? 'https://unsplash.com'}?${UTM}`,
      pageUrl: `${p.links?.html ?? 'https://unsplash.com'}?${UTM}`,
      alt: p.alt_description ?? p.description ?? query,
      downloadLocation: p.links?.download_location,
    })
  );
}

async function pexels(query: string, key: string, perPage: number, orientation?: Orientation, page = 1): Promise<Photo[]> {
  const u = new URL('https://api.pexels.com/v1/search');
  u.searchParams.set('query', query);
  u.searchParams.set('per_page', String(perPage));
  u.searchParams.set('page', String(page));
  if (orientation) u.searchParams.set('orientation', orientation === 'squarish' ? 'square' : orientation);
  const res = await fetch(u, { headers: { Authorization: key } });
  if (!res.ok) throw new Error(`Pexels : ${res.status === 401 ? 'clé refusée' : `erreur ${res.status}`}`);
  const data = await res.json();
  return (data.photos ?? []).map(
    (p: PexelsRaw): Photo => ({
      id: String(p.id),
      source: 'pexels',
      thumb: p.src.medium,
      url: `${p.src.original}?auto=compress&cs=tinysrgb&w=2000`,
      width: p.width,
      height: p.height,
      author: p.photographer ?? 'Pexels',
      authorUrl: p.photographer_url ?? 'https://www.pexels.com',
      pageUrl: p.url ?? 'https://www.pexels.com',
      alt: p.alt || query,
    })
  );
}

/**
 * Recherche dans les sources configurées et entrelace les résultats (Unsplash, Pexels, …).
 * Une source en erreur n'empêche pas l'autre ; erreur seulement si aucune ne répond.
 */
export async function searchPhotos(query: string, settings: LLMSettings, opts: { perPage?: number; orientation?: Orientation; page?: number } = {}): Promise<Photo[]> {
  const perPage = opts.perPage ?? 6;
  const calls: Promise<Photo[]>[] = [];
  if (settings.unsplashKey?.trim()) calls.push(unsplash(query, settings.unsplashKey.trim(), perPage, opts.orientation, opts.page));
  if (settings.pexelsKey?.trim()) calls.push(pexels(query, settings.pexelsKey.trim(), perPage, opts.orientation, opts.page));
  if (!calls.length) throw new Error('Aucune clé Unsplash ou Pexels dans les Réglages');
  const settled = await Promise.allSettled(calls);
  const lists = settled.filter((r): r is PromiseFulfilledResult<Photo[]> => r.status === 'fulfilled').map((r) => r.value);
  if (!lists.length) throw (settled[0] as PromiseRejectedResult).reason;
  const out: Photo[] = [];
  for (let i = 0; i < Math.max(...lists.map((l) => l.length), 0); i++) for (const l of lists) if (l[i]) out.push(l[i]);
  return out;
}

/** Unsplash demande de signaler chaque photo utilisée (sans bloquer l'insertion). */
export function trackUse(p: Photo, settings: LLMSettings) {
  if (p.source === 'unsplash' && p.downloadLocation && settings.unsplashKey)
    fetch(p.downloadLocation, { headers: { Authorization: `Client-ID ${settings.unsplashKey.trim()}` } }).catch(() => undefined);
}

export const creditOf = (p: Photo) => `Photo : ${p.author} sur ${p.source === 'unsplash' ? 'Unsplash' : 'Pexels'} (${p.pageUrl})`;

/**
 * Télécharge la photo et la recadre aux proportions exactes de la zone (recadrage centré,
 * « remplir »), en JPEG base64 sans préfixe : prêt pour Office.
 */
export async function croppedBase64(p: Photo, ratio: number, maxWidth = 1800): Promise<string> {
  const res = await fetch(p.url);
  if (!res.ok) throw new Error(`Téléchargement de l'image impossible (${res.status})`);
  const bmp = await createImageBitmap(await res.blob());
  let sw = bmp.width;
  let sh = bmp.height;
  if (sw / sh > ratio) sw = Math.round(sh * ratio);
  else sh = Math.round(sw / ratio);
  const sx = Math.round((bmp.width - sw) / 2);
  const sy = Math.round((bmp.height - sh) / 2);
  const w = Math.min(maxWidth, sw);
  const h = Math.round(w / ratio);
  const canvas = document.createElement('canvas');
  canvas.width = w;
  canvas.height = h;
  canvas.getContext('2d')!.drawImage(bmp, sx, sy, sw, sh, 0, 0, w, h);
  bmp.close();
  return canvas.toDataURL('image/jpeg', 0.85).split(',')[1];
}
