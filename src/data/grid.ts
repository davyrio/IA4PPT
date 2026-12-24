import type { AnySpec } from '../render/specs';
import { Evaluator, formatResult, parseFormat, parseFormula, Result } from './formula';

/**
 * Données d'une diapositive de la trame, écrites en lignes et posées par le code.
 *
 *   Poste | {annee} | {annee[-1]} | Évolution        cellules séparées par « | »
 *   Chiffre d'affaires | {ca} | {ca[-1]} | {EVOL(ca):+%}
 *   ? Subventions | {subventions} | …                 « ? » : ligne omise si tout est à zéro
 *   = Total | {total} | {total[-1]}                   « = » : ligne de total, mise en valeur
 *   SIG | {ca[-4..0]}                                 une cellule par exercice disponible
 *   > L'activité {TENDANCE(ca)}.                      phrase de conclusion
 *   * {ca:k€} | Chiffre d'affaires                    chiffre à retenir d'un graphique
 */
export interface GridCell {
  text: string;
  /** Valeur mise à l'échelle du format (graphiques) et son unité */
  n?: number;
  unit?: string;
  missing?: boolean;
}
export interface Grid {
  rows: GridCell[][];
  /** Lignes mises en valeur (index dans `rows`) */
  strong: number[];
  takeaway: string;
  highlights: GridCell[][];
  /** Valeurs calculées, et celles qui manquent */
  values: number;
  missing: string[];
  errors: string[];
}

/** Découpe au séparateur, hors accolades et guillemets. */
function split(s: string, sep: string): string[] {
  const out = [''];
  let depth = 0;
  let quoted = false;
  for (const ch of s) {
    if (ch === '"') quoted = !quoted;
    else if (!quoted && ch === '{') depth++;
    else if (!quoted && ch === '}') depth--;
    if (ch === sep && !depth && !quoted) out.push('');
    else out[out.length - 1] += ch;
  }
  return out;
}

/** « formule:format » : le format suit le dernier « : » hors guillemets. */
function splitFormat(s: string): [string, string] {
  let quoted = false;
  let at = -1;
  for (let i = 0; i < s.length; i++) {
    if (s[i] === '"') quoted = !quoted;
    else if (s[i] === ':' && !quoted) at = i;
  }
  return at < 0 ? [s.trim(), ''] : [s.slice(0, at).trim(), s.slice(at + 1).trim()];
}

const RANGE = /^([\s\S]*)\[\s*(-?\d+)\s*\.\.\s*(-?\d+)\s*\]$/;

interface Piece {
  result: Result;
  fmt: string;
  text: string;
  missing: string[];
  error?: string;
}

function piece(ev: Evaluator, body: string, shift = 0, forced = ''): Piece {
  const [expr, fmt] = splitFormat(body);
  // Format par défaut : celui du calcul cité seul, éventuellement décalé
  const alone = /^\(?\s*([\p{L}_][\p{L}\p{N}_]*)\s*\)?(?:\[-?\d+\])?$/u.exec(expr)?.[1];
  const format = fmt || forced || (alone && ev.figure(alone)?.format) || '';
  const r = ev.evaluate(expr, shift);
  return { result: r.value, fmt: format, text: r.error ? `[formule : ${r.error}]` : formatResult(r.value, format), missing: r.missing, error: r.error };
}

/** Phrase avec ses {formules} remplacées ; `keep` : laisse les accolades qui ne sont pas des calculs. */
export function fillText(ev: Evaluator, s: string, keep = false): { text: string; missing: string[]; errors: string[]; values: number } {
  const missing: string[] = [];
  const errors: string[] = [];
  let values = 0;
  const text = s.replace(/\{([^{}]*)\}/g, (whole, body: string) => {
    if (keep) {
      try {
        parseFormula(splitFormat(body)[0]);
      } catch {
        return whole;
      }
    }
    const p = piece(ev, body);
    if (keep && (p.error || p.result === null)) return whole;
    if (p.error) errors.push(p.error);
    missing.push(...p.missing);
    if (p.result !== null) values++;
    return p.text;
  });
  return { text: text.replace(/ {2,}/g, ' ').trim(), missing, errors, values };
}

function cells(ev: Evaluator, raw: string, grid: Grid): GridCell[] {
  const src = raw.trim();
  const only = /^\{([^{}]*)\}$/.exec(src);
  const add = (p: Piece): GridCell => {
    if (p.error) grid.errors.push(p.error);
    else if (p.result === null) grid.missing.push(...p.missing);
    else grid.values++;
    const f = parseFormat(p.fmt || 'nb');
    return typeof p.result === 'number' && f ? { text: p.text, n: Number((p.result * f.scale).toFixed(Math.max(f.decimals, 1))), unit: f.unit } : { text: p.text, missing: p.result === null };
  };
  if (only) {
    const [expr, fmt] = splitFormat(only[1]);
    const m = RANGE.exec(expr);
    if (m) {
      const [a, b] = [Number(m[2]), Number(m[3])];
      const out: GridCell[] = [];
      for (let k = a; a <= b ? k <= b : k >= b; k += a <= b ? 1 : -1) if (ev.hasShift(k)) out.push(add(piece(ev, fmt ? `${m[1]}:${fmt}` : m[1], k)));
      return out;
    }
    return [add(piece(ev, only[1]))];
  }
  const t = fillText(ev, src);
  grid.errors.push(...t.errors);
  grid.missing.push(...t.missing);
  grid.values += t.values;
  return [{ text: t.text }];
}

export function readGrid(ev: Evaluator, data: string, pattern: string): Grid {
  const grid: Grid = { rows: [], strong: [], takeaway: '', highlights: [], values: 0, missing: [], errors: [] };
  for (const raw of data.split('\n')) {
    const line = raw.trim();
    if (!line) continue;
    if (line.startsWith('>')) {
      const t = fillText(ev, line.slice(1));
      grid.errors.push(...t.errors);
      // Phrase dont une valeur manque : retirée plutôt que d'afficher « n.d. »
      if (!t.missing.length) grid.takeaway = [grid.takeaway, t.text].filter(Boolean).join(' ');
      else grid.missing.push(...t.missing);
      continue;
    }
    const star = line.startsWith('*');
    const optional = line.startsWith('?');
    const strong = line.startsWith('=');
    const parts = split(star || optional || strong ? line.slice(1) : line, '|');
    // Ligne facultative : ses manques ne sont pas des erreurs
    const target: Grid = optional ? { ...grid, missing: [], errors: grid.errors } : grid;
    const got = parts.map((p) => cells(ev, p, target));
    if (optional) {
      grid.values = target.values;
      const nums = got.flat().filter((c) => c.n !== undefined && c.unit !== '%' && c.unit !== 'pt');
      const any = got.flat().filter((c) => c.n !== undefined);
      if (!(nums.length ? nums : any).some((c) => Math.abs(c.n!) >= (nums.length ? 0.5 : 1e-9))) continue;
    }
    if (star) grid.highlights.push(got.flat());
    // Graphique : une ligne par exercice quand les cellules en couvrent plusieurs
    else if (pattern === 'chart' && got.some((g) => g.length > 1)) {
      const n = Math.max(...got.map((g) => g.length));
      for (let k = 0; k < n; k++) grid.rows.push(got.map((g) => g[k] ?? g[0] ?? { text: '' }));
    } else {
      if (strong) grid.strong.push(grid.rows.length);
      grid.rows.push(got.flat());
    }
  }
  grid.missing = [...new Set(grid.missing)];
  grid.errors = [...new Set(grid.errors)];
  return grid;
}

/** Contenu lisible de la grille (carte du plan, consignes de rédaction). */
export const gridText = (g: Grid) => [...g.rows.map((r) => r.map((c) => c.text).join(' | ')), ...g.highlights.map((r) => `À retenir : ${r.map((c) => c.text).join(', ')}`), g.takeaway && `Conclusion : ${g.takeaway}`].filter(Boolean).join('\n');

/** Modèles dont le contenu peut être posé entièrement par le code. */
export const DATA_PATTERNS = ['table', 'comparison', 'chart', 'kpis', 'cards', 'rows', 'bullets', 'swot', 'pyramid', 'funnel'] as const;

const KINDS: [RegExp, 'line' | 'column' | 'bar'][] = [
  [/courbe|ligne/i, 'line'],
  [/barre/i, 'bar'],
  [/./, 'column'],
];

/** Diapositive remplie par le code ; undefined si le modèle ne s'y prête pas ou s'il n'y a aucune valeur. */
export function specFromGrid(pattern: string, g: Grid, source = ''): AnySpec | undefined {
  if (!g.rows.length || (!g.values && !g.highlights.length)) return undefined;
  const t = (c?: GridCell) => c?.text ?? '';
  const takeaway = g.takeaway;
  const two = () => g.rows.map((r) => ({ title: t(r[0]), text: r.slice(1).map(t).join(' ') }));
  switch (pattern) {
    case 'table': {
      if (g.rows.length < 2) return undefined;
      const width = Math.max(...g.rows.map((r) => r.length));
      const pad = (r: GridCell[]) => [...r.map(t), ...Array.from({ length: width - r.length }, () => '')];
      return { pattern, spec: { headers: pad(g.rows[0]), rows: g.rows.slice(1).map(pad), highlight: 0, takeaway, ...(g.strong.length ? { strong: g.strong.map((i) => i - 1) } : {}) } } as AnySpec;
    }
    case 'comparison':
      if (g.rows.length < 2) return undefined;
      return { pattern, spec: { options: g.rows[0].slice(1).map(t), rows: g.rows.slice(1).map((r) => ({ label: t(r[0]), cells: r.slice(1).map(t) })), highlight: 0, takeaway } };
    case 'chart': {
      const [head, ...rows] = g.rows;
      const names = head.slice(1).map(t);
      // Catégorie dont une valeur manque : retirée, un graphique ne montre pas de faux zéro
      const full = rows.filter((r) => names.every((_, i) => r[i + 1]?.n !== undefined));
      if (!names.length || full.length < 2) return undefined;
      return {
        pattern,
        spec: {
          kind: KINDS.find(([re]) => re.test(t(head[0])))![1],
          categories: full.map((r) => t(r[0])),
          series: names.map((name, i) => ({ name, values: full.map((r) => r[i + 1].n!) })),
          unit: full[0][1].unit ?? '',
          highlights: g.highlights.slice(0, 3).map((r) => ({ value: t(r[0]), label: r.slice(1).map(t).join(' ') })),
          source,
          takeaway,
        },
      };
    }
    case 'kpis':
      return { pattern, spec: { kpis: g.rows.map((r) => ({ value: t(r[0]), label: t(r[1]), detail: t(r[2]) })), takeaway } };
    case 'cards':
      return { pattern, spec: { cards: two(), takeaway } };
    case 'swot':
    case 'pyramid':
    case 'funnel':
      return { pattern, spec: { items: two(), takeaway } } as AnySpec;
    case 'rows':
      return { pattern, spec: { rows: two().map((x) => ({ label: x.title, text: x.text })), takeaway } };
    case 'bullets':
      return { pattern, spec: { points: [...two().map((x) => (x.text ? { label: x.title, text: x.text } : { label: '', text: x.title })), ...(takeaway ? [{ label: '', text: takeaway }] : [])] } };
  }
  return undefined;
}
