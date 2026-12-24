import { parseNumber } from './workbook';

/** Chiffres écrits par l'IA qui ne se retrouvent dans aucune donnée connue. */

const NUMBER = /(?<![\p{L}\d.,])[-+−]?\d{1,3}(?:[ \u00a0\u202f]\d{3})+(?:,\d+)?|(?<![\p{L}\d.,])[-+−]?\d+(?:[.,]\d+)?/gu;

/** Nombres d'un texte, avec la précision affichée et l'échelle de leur unité. */
export function numbersIn(text: string): { raw: string; value: number; step: number; scale: number }[] {
  const out = [];
  for (const m of text.matchAll(NUMBER)) {
    const value = parseNumber(m[0]);
    if (value === null) continue;
    const dec = /[.,](\d+)$/.exec(m[0].replace(/[ \u00a0\u202f]/g, ''))?.[1].length ?? 0;
    const after = text.slice(m.index + m[0].length, m.index + m[0].length + 12).replace(/^[ \u00a0\u202f]+/, '');
    const scale = /^(k€|K€|k\b|milliers)/.test(after) ? 1e3 : /^(M€|millions?)/.test(after) ? 1e6 : 1;
    const unit = /^(%|€|k€|K€|M€|pts?\b|points?\b|jours?\b|h\b)/.exec(after)?.[0] ?? '';
    out.push({ raw: `${m[0]}${unit ? `\u00a0${unit}` : ''}`.trim(), value: Math.abs(value), step: 10 ** -dec, scale });
  }
  return out;
}

const cache = new Map<string, number[]>();
/** Valeurs absolues connues d'un texte, triées. */
function known(text: string): number[] {
  const hit = cache.get(text);
  if (hit) return hit;
  const list = [...new Set(numbersIn(text).flatMap((n) => [n.value * n.scale, n.value]))].sort((a, b) => a - b);
  if (cache.size > 8) cache.clear();
  cache.set(text, list);
  return list;
}

function near(list: number[], v: number, tolerance: number): boolean {
  let lo = 0;
  let hi = list.length;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if (list[mid] < v - tolerance) lo = mid + 1;
    else hi = mid;
  }
  return lo < list.length && list[lo] <= v + tolerance;
}

export const hasNumber = (text: string, v: number) => near(known(text), Math.abs(v), 1e-6);

/** Chiffres de `text` absents de `source`, arrondis et changements d'unité admis. */
export function unsourced(text: string, source: string): string[] {
  const list = known(source);
  const out = new Set<string>();
  for (const n of numbersIn(text)) {
    const plain = n.scale === 1 && n.step === 1;
    // Petits nombres (rangs, comptages) et années : pas des données chiffrées
    if (plain && !/%|€/.test(n.raw) && (n.value <= 31 || (n.value >= 1990 && n.value <= 2100))) continue;
    const tol = n.step * n.scale * 0.51;
    if (!near(list, n.value * n.scale, tol) && !near(list, n.value, n.step * 0.51)) out.add(n.raw);
  }
  return [...out];
}
