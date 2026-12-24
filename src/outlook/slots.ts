/** Créneaux libres, calculés par le code : le modèle ne compte pas les heures lui-même. Heure du poste. */

export interface Span {
  start: number;
  end: number;
}

export interface SlotQuery {
  busy: Span[];
  from: Date;
  to: Date;
  /** Durée en minutes */
  minutes: number;
  /** Heures de travail */
  startHour: number;
  endHour: number;
  /** Marge à laisser avant et après chaque rendez-vous, en minutes */
  buffer?: number;
  max?: number;
  perDay?: number;
}

const MIN = 60_000;
export const dayKey = (d: Date) => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;

/** Jours fériés français (métropole). */
export function holidays(year: number): Set<string> {
  const a = year % 19;
  const b = Math.floor(year / 100);
  const c = year % 100;
  const h = (19 * a + b - Math.floor(b / 4) - Math.floor((b - Math.floor((b + 8) / 25) + 1) / 3) + 15) % 30;
  const l = (32 + 2 * (b % 4) + 2 * Math.floor(c / 4) - h - (c % 4)) % 7;
  const m = Math.floor((a + 11 * h + 22 * l) / 451);
  const n = h + l - 7 * m + 114;
  const easter = (add: number) => dayKey(new Date(year, Math.floor(n / 31) - 1, (n % 31) + 1 + add));
  return new Set([...['01-01', '05-01', '05-08', '07-14', '08-15', '11-01', '11-11', '12-25'].map((d) => `${year}-${d}`), easter(1), easter(39), easter(50)]);
}

export function freeSlots(q: SlotQuery): Span[] {
  const out: Span[] = [];
  const pad = (q.buffer ?? 0) * MIN;
  const length = q.minutes * MIN;
  const busy = q.busy.map((b) => ({ start: b.start - pad, end: b.end + pad })).sort((a, b) => a.start - b.start);
  for (const day = new Date(q.from.getFullYear(), q.from.getMonth(), q.from.getDate()); day <= q.to; day.setDate(day.getDate() + 1)) {
    if ([0, 6].includes(day.getDay()) || holidays(day.getFullYear()).has(dayKey(day))) continue;
    const open = new Date(day);
    open.setHours(q.startHour, 0, 0, 0);
    const close = new Date(day);
    close.setHours(q.endHour, 0, 0, 0);
    let n = 0;
    for (let t = open.getTime(); t + length <= Math.min(close.getTime(), q.to.getTime()) && n < (q.perDay ?? 3); ) {
      if (t < q.from.getTime()) {
        t += 30 * MIN;
        continue;
      }
      const hit = busy.find((b) => b.start < t + length && b.end > t);
      if (hit) {
        // Reprise à la demi-heure qui suit le rendez-vous
        t += Math.max(1, Math.ceil((hit.end - t) / (30 * MIN))) * 30 * MIN;
        continue;
      }
      out.push({ start: t, end: t + length });
      n++;
      if (out.length >= (q.max ?? 8)) return out;
      t += Math.ceil(length / (30 * MIN)) * 30 * MIN;
    }
  }
  return out;
}

/** « 2027-01-12T10:00 » ou « 2027-01-12 » lus à l'heure du poste ; undefined si illisible. */
export function localDate(v: unknown, endOfDay = false): Date | undefined {
  const m = /^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2}))?/.exec(String(v ?? ''));
  if (!m) return undefined;
  const d = m[4] ? new Date(+m[1], +m[2] - 1, +m[3], +m[4], +m[5]) : new Date(+m[1], +m[2] - 1, +m[3], endOfDay ? 23 : 0, endOfDay ? 59 : 0);
  // Date impossible (31 février) : JavaScript la décalerait sans rien dire
  return d.getMonth() === +m[2] - 1 && d.getDate() === +m[3] ? d : undefined;
}

export const localIso = (d: Date) => `${dayKey(d)}T${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}`;
export const longDate = (v: string | number | Date, time = true) =>
  new Date(v).toLocaleString('fr-FR', { weekday: 'short', day: 'numeric', month: 'short', ...(new Date(v).getFullYear() === new Date().getFullYear() ? {} : { year: 'numeric' }), ...(time ? { hour: '2-digit', minute: '2-digit' } : {}) });
/** « 45 min », « 1 h 30 » */
export const lasting = (start: string, end: string) => {
  const m = Math.round((Date.parse(end) - Date.parse(start)) / 60_000);
  return m < 60 ? `${m} min` : `${Math.floor(m / 60)} h${m % 60 ? ` ${String(m % 60).padStart(2, '0')}` : ''}`;
};
export const hour = (v: string | number | Date) => new Date(v).toLocaleTimeString('fr-FR', { hour: '2-digit', minute: '2-digit' });
