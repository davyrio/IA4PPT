/** Applications Office servies par InexIA (types partagés par le volet, l'administration et le serveur). */
export type AppId = 'powerpoint' | 'outlook';

export const APPS: Record<AppId, { id: AppId; name: string; path: string }> = {
  powerpoint: { id: 'powerpoint', name: 'PowerPoint', path: '/powerpoint' },
  outlook: { id: 'outlook', name: 'Outlook', path: '/outlook' },
};
export const APP_IDS = Object.keys(APPS) as AppId[];

export const isApp = (v: unknown): v is AppId => typeof v === 'string' && Object.prototype.hasOwnProperty.call(APPS, v);

/** Liste d'applications venue d'un fichier ou d'une requête ; absente : toutes. */
export const cleanApps = (v: unknown): AppId[] | undefined => (Array.isArray(v) ? APP_IDS.filter((a) => v.includes(a)) : undefined);

/** Application demandée par une adresse ; la racine reste à PowerPoint (manifeste déjà installé). */
export function appOfPath(path: string): AppId {
  const first = path.split('/').filter(Boolean)[0]?.toLowerCase();
  return isApp(first) ? first : 'powerpoint';
}

export const isAdminHash = (hash: string) => /^#admin(\/|$)/i.test(hash);
