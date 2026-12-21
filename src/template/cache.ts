import { TemplateProfile } from './profile';

/**
 * Cache des profils de charte, sur ce poste, indexé par l'empreinte du masque.
 * Un masque modifié a une autre empreinte : il est réanalysé.
 */
const PREFIX = 'inexia.charter.';
const INDEX = 'inexia.charter.index';
const KEEP = 5;

export function getCachedProfile(fingerprint: string): TemplateProfile | undefined {
  try {
    const raw = localStorage.getItem(PREFIX + fingerprint);
    const p = raw ? (JSON.parse(raw) as TemplateProfile) : undefined;
    return p?.version === 1 ? p : undefined;
  } catch {
    return undefined;
  }
}

export function saveProfile(profile: TemplateProfile) {
  try {
    // L'identifiant PowerPoint des dispositions dépend du document : il n'est pas mis en cache
    const stored: TemplateProfile = { ...profile, layouts: profile.layouts.map(({ layoutId: _id, ...l }) => l) };
    localStorage.setItem(PREFIX + profile.fingerprint, JSON.stringify(stored));
    const index: string[] = JSON.parse(localStorage.getItem(INDEX) ?? '[]');
    const next = [profile.fingerprint, ...index.filter((f) => f !== profile.fingerprint)];
    for (const old of next.slice(KEEP)) localStorage.removeItem(PREFIX + old);
    localStorage.setItem(INDEX, JSON.stringify(next.slice(0, KEEP)));
  } catch {
    /* stockage plein ou indisponible : le profil sera recalculé */
  }
}
