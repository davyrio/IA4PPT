/**
 * Stockage clé/valeur attaché au document PowerPoint (Office.context.document.settings).
 * Les valeurs sont enregistrées avec le document lors de sa sauvegarde.
 * Hors d'Office (navigateur de développement), repli sur localStorage.
 */
const inOffice = () => typeof Office !== 'undefined' && !!Office.context?.document?.settings;

export function getDocSetting<T>(key: string): T | undefined {
  try {
    if (inOffice()) {
      const v = Office.context.document.settings.get(key);
      return v === null || v === undefined ? undefined : (v as T);
    }
    const raw = localStorage.getItem(`doc:${key}`);
    return raw ? (JSON.parse(raw) as T) : undefined;
  } catch {
    return undefined;
  }
}

let saveTimer: number | undefined;

/** Écrit la valeur ; l'enregistrement dans le document est regroupé (500 ms). */
export function setDocSetting<T>(key: string, value: T | undefined): void {
  if (inOffice()) {
    const s = Office.context.document.settings;
    if (value === undefined) s.remove(key);
    else s.set(key, value);
    window.clearTimeout(saveTimer);
    saveTimer = window.setTimeout(() => s.saveAsync(), 500);
    return;
  }
  if (value === undefined) localStorage.removeItem(`doc:${key}`);
  else localStorage.setItem(`doc:${key}`, JSON.stringify(value));
}
