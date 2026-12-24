/**
 * Préférences de l'utilisateur : style, horaires, contrôle à l'envoi. Gardées dans sa boîte
 * (elles le suivent d'un poste à l'autre et le contrôle à l'envoi les lit) et sur ce poste.
 */
export interface Prefs {
  style: { general: string; clients: string; colleagues: string };
  startHour: number;
  endHour: number;
  checkOnSend: boolean;
}

const KEY = 'inexia.prefs';
const DEFAULTS: Prefs = { style: { general: '', clients: '', colleagues: '' }, startHour: 9, endHour: 18, checkOnSend: false };
export const STYLE_MAX = 4_000;

const roaming = () => (typeof Office !== 'undefined' ? Office.context?.roamingSettings : undefined);
const hourOf = (v: unknown, d: number) => (typeof v === 'number' && v >= 0 && v <= 24 ? v : d);

export function readPrefs(): Prefs {
  let v: Partial<Prefs> | undefined;
  try {
    v = (roaming()?.get(KEY) as Partial<Prefs>) ?? JSON.parse(localStorage.getItem(KEY) ?? 'null') ?? undefined;
  } catch {
    /* préférences illisibles : valeurs par défaut */
  }
  const p = { ...DEFAULTS, ...v, style: { ...DEFAULTS.style, ...v?.style } };
  return { ...p, startHour: hourOf(p.startHour, 9), endHour: hourOf(p.endHour, 18) };
}

export async function savePrefs(p: Prefs): Promise<void> {
  localStorage.setItem(KEY, JSON.stringify(p));
  const r = roaming();
  if (!r) return;
  r.set(KEY, p);
  await new Promise<void>((resolve, reject) => r.saveAsync((x) => (x.status === Office.AsyncResultStatus.Succeeded ? resolve() : reject(new Error(`Préférences gardées sur ce poste seulement : ${x.error.message}`)))));
}
