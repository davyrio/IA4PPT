/**
 * Préférences de l'utilisateur : style, horaires, contrôle à l'envoi. Gardées dans sa boîte
 * (elles le suivent d'un poste à l'autre et le contrôle à l'envoi les lit) et sur ce poste.
 */
export interface Prefs {
  style: { general: string; clients: string; colleagues: string };
  startHour: number;
  endHour: number;
  checkOnSend: boolean;
  /** Rappel à l'envoi quand le texte vient d'InexIA et n'a presque pas changé */
  checkWritten: boolean;
  /** Date d'enregistrement : la version la plus récente l'emporte */
  savedAt?: number;
}

const KEY = 'inexia.prefs';
export const WRITTEN_KEY = 'inexia.written';
const DEFAULTS: Prefs = { style: { general: '', clients: '', colleagues: '' }, startHour: 9, endHour: 18, checkOnSend: false, checkWritten: true };
export const STYLE_MAX = 4_000;

const roaming = () => (typeof Office !== 'undefined' ? Office.context?.roamingSettings : undefined);
const hourOf = (v: unknown, d: number) => (typeof v === 'number' && v >= 0 && v <= 24 ? v : d);

const local = <T>(key: string): T | undefined => {
  try {
    return JSON.parse(localStorage.getItem(key) ?? 'null') ?? undefined;
  } catch {
    return undefined;
  }
};
/** Chaque volet ouvert a sa copie des réglages de la boîte : celle de ce poste peut être plus récente. */
function latest(): Partial<Prefs> | undefined {
  const [a, b] = [roaming()?.get(KEY) as Partial<Prefs> | undefined, local<Partial<Prefs>>(KEY)];
  return a && b ? ((b.savedAt ?? 0) > (a.savedAt ?? 0) ? b : a) : a ?? b;
}

export function readPrefs(): Prefs {
  const v = latest();
  const p = { ...DEFAULTS, ...v, style: { ...DEFAULTS.style, ...v?.style } };
  return { ...p, startHour: hourOf(p.startHour, 9), endHour: hourOf(p.endHour, 18) };
}

export async function savePrefs(prefs: Prefs): Promise<void> {
  const p = { ...prefs, savedAt: Date.now() };
  localStorage.setItem(KEY, JSON.stringify(p));
  const r = roaming();
  if (!r) return;
  r.set(KEY, p);
  // Un autre volet a pu noter des textes depuis l'ouverture de celui-ci
  const written = local(WRITTEN_KEY);
  if (written) r.set(WRITTEN_KEY, written);
  await save(r);
}

/** Autre donnée gardée comme les préférences, sans écraser celles qu'un autre volet vient d'enregistrer. */
export async function remember<T>(key: string, change: (old: T | undefined) => T): Promise<void> {
  const r = roaming();
  const v = change(local<T>(key) ?? (r?.get(key) as T | undefined));
  localStorage.setItem(key, JSON.stringify(v));
  if (!r) return;
  const p = latest();
  if (p) r.set(KEY, p);
  r.set(key, v);
  await save(r);
}

const save = (r: Office.RoamingSettings) =>
  new Promise<void>((resolve, reject) => r.saveAsync((x) => (x.status === Office.AsyncResultStatus.Succeeded ? resolve() : reject(new Error(`Préférences gardées sur ce poste seulement : ${x.error.message}`)))));
