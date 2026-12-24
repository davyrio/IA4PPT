import type { AnySpec } from '../render/specs';
import { monthRank, parseMonth } from './workbook';
import { additive, Evaluator, formatResult, parseFormat, parseFormula, Result } from './formula';

/**
 * Données d'une diapositive de la trame, écrites en lignes et posées par le code.
 *
 *   Poste | {annee} | {annee[-1]} | Évolution        cellules séparées par « | »
 *   Chiffre d'affaires | {ca} | {ca[-1]} | {EVOL(ca):+%}
 *   ? Subventions | {subventions} | …                 « ? » : ligne omise si tout est à zéro
 *   = Total | {total} | {total[-1]}                   « = » : ligne de total, mise en valeur
 *   ~ Service ; 8 | {SOMME("*";"Coût";"Service";element)}   une ligne par service, les 8 premiers puis « Autres »
 *   ~ Date (mois) ; 12 ; mois | {…}                    les 12 mois finissant au mois présenté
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

const LOOP = /^([^;|]+?)\s*(?:;\s*(\d+)\s*(?:;\s*(.+))?)?$/;

/** Ligne répétée pour chaque valeur d'une colonne : les plus fortes d'abord, le reste regroupé ; mois dans l'ordre du temps. */
function loopRows(ev: Evaluator, parts: string[], grid: Grid, pattern: string): GridCell[][] {
  const m = LOOP.exec(parts[0].trim());
  if (!m) {
    grid.errors.push(`ligne « ~ » : « ~ Colonne ; nombre | … » attendu`);
    return [];
  }
  const column = m[1].replace(/^"|"$/g, '').trim();
  const months = /\(mois\)\s*$/i.test(column);
  const max = Math.max(1, Number(m[2] ?? (months ? 12 : 10)));
  const el = ev.elements(column);
  if (!el.list) {
    // Formules vérifiées même sans fichier
    ev.withElement('', () => parts.slice(1).forEach((p) => cells(ev, p, { ...grid, missing: [], values: 0 })));
    grid.missing.push(el.missing);
    return [];
  }
  const label = (x: string) => (x === '(vide)' ? 'Non renseigné' : x);
  const got = el.list.map((x) => {
    const own: Grid = { ...grid, values: 0, missing: [] };
    // En chiffres clés, la valeur précède le nom
    const row = ev.withElement(x, () => parts.slice(1).flatMap((p) => cells(ev, p, own)));
    return { row: pattern === 'kpis' ? [row[0] ?? { text: '' }, { text: label(x) }, ...row.slice(1)] : [{ text: label(x) }, ...row], own };
  });
  const main = (r: GridCell[]) => r.find((c) => c.n !== undefined)?.n ?? 0;
  const live = got.filter((g) => g.row.some((c) => c.n !== undefined && Math.abs(c.n) > 1e-9));
  if (!live.length) {
    grid.missing.push(...got.flatMap((g) => g.own.missing), ...(got.some((g) => g.own.missing.length) ? [] : [`valeurs par « ${column} »`]));
    return [];
  }
  live.forEach((g) => {
    grid.values += g.own.values;
    grid.missing.push(...g.own.missing);
  });
  if (months) {
    // « ~ Date (mois) ; 12 ; mois » : la série s'arrête au mois présenté
    const end = m[3] ? ev.evaluate(m[3]) : undefined;
    if (end?.error) grid.errors.push(end.error);
    const stop = end && typeof end.value === 'string' ? parseMonth(end.value) : undefined;
    return live.filter((g) => !stop || monthRank(parseMonth(g.row[pattern === 'kpis' ? 1 : 0].text)!) <= monthRank(stop)).slice(-max).map((g) => g.row);
  }
  live.sort((a, b) => Math.abs(main(b.row)) - Math.abs(main(a.row)));
  const rest = live.slice(max);
  const rows = live.slice(0, max).map((g) => g.row);
  if (!rest.length || pattern === 'kpis') return rows;
  const bodies = parts.slice(1).map((p) => /^\{([^{}]*)\}$/.exec(p.trim())?.[1]);
  const other: GridCell[] = [{ text: `Autres (${rest.length})` }];
  bodies.forEach((b, i) => {
    const [expr, fmt] = b ? splitFormat(b) : ['', ''];
    let sums = false;
    try {
      sums = !!expr && additive(parseFormula(expr));
    } catch {
      // Déjà signalé
    }
    if (!sums) return other.push({ text: '' });
    // Somme refaite sur les valeurs exactes, pas sur les arrondis affichés
    const total = rest.reduce((s, g) => {
      const v = ev.withElement(g.row[0].text === 'Non renseigné' ? '(vide)' : g.row[0].text, () => ev.evaluate(expr).value);
      return s + (typeof v === 'number' ? v : 0);
    }, 0);
    const f = parseFormat(fmt || 'nb');
    other.push(f ? { text: formatResult(total, fmt), n: Number((total * f.scale).toFixed(Math.max(f.decimals, 1))), unit: f.unit } : { text: formatResult(total) });
    return i;
  });
  return [...rows, other];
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
    if (line.startsWith('~')) {
      grid.rows.push(...loopRows(ev, split(line.slice(1), '|'), grid, pattern));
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
