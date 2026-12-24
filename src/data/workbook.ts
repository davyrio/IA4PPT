import type JSZip from 'jszip';

/**
 * Classeur lu dans le volet : toutes les lignes, valeurs typées, dates en clair, adresse de chaque
 * cellule. Les calculs (sommes, recherches) sont faits ici, jamais par l'IA.
 */
export type Value = string | number | boolean | null;

export interface Cell {
  v: Value;
  /** Nombre affiché en date ou en pourcentage */
  kind?: 'date' | 'pct';
}

export interface Sheet {
  name: string;
  hidden: boolean;
  /** rows[0] : ligne 1 ; cellules par index de colonne */
  rows: (Cell | undefined)[][];
  cols: number;
}

export interface Workbook {
  file: string;
  sheets: Sheet[];
  /** Points à signaler : formules sans valeur, cellules en erreur */
  warnings: string[];
}

const decode = (s: string) =>
  s
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#x([0-9a-f]+);/gi, (_, n) => String.fromCodePoint(parseInt(n, 16)))
    .replace(/&#(\d+);/g, (_, n) => String.fromCodePoint(Number(n)))
    .replace(/&amp;/g, '&');

export const norm = (s: unknown) =>
  String(s ?? '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[’']/g, "'")
    .replace(/[\s\u00a0\u202f]+/g, ' ')
    .trim()
    .toLowerCase();

export function colIndex(letters: string): number {
  let n = 0;
  for (const c of letters.toUpperCase()) n = n * 26 + c.charCodeAt(0) - 64;
  return n - 1;
}
export function colName(i: number): string {
  let s = '';
  for (let n = i + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
}
export const ref = (row: number, col: number) => `${colName(col)}${row + 1}`;

/** Date Excel (jours depuis 1900) → AAAA-MM-JJ */
export function isoDate(serial: number): string {
  return new Date(Math.round((serial - 25569) * 86400) * 1000).toISOString().slice(0, 10);
}
const MONTHS = ['janvier', 'fevrier', 'mars', 'avril', 'mai', 'juin', 'juillet', 'aout', 'septembre', 'octobre', 'novembre', 'decembre'];
const MONTHS_FR = ['janvier', 'février', 'mars', 'avril', 'mai', 'juin', 'juillet', 'août', 'septembre', 'octobre', 'novembre', 'décembre'];

/** Cellule vide, comme élément d'un regroupement ou comme critère */
export const EMPTY = '(vide)';

export interface Month {
  y: number;
  /** 1 à 12 */
  m: number;
}
/** Mois lu dans « septembre 2026 », « sept. 2026 », « 2026-09 », « 09/2026 » ou une date entière. */
export function parseMonth(s: string): Month | undefined {
  const t = norm(s);
  const ok = (y: number, m: number) => (m >= 1 && m <= 12 && y >= 1900 && y < 2200 ? { y, m } : undefined);
  let x = /^(\d{4})[-/.](\d{1,2})(?:[-/.]\d{1,2})?$/.exec(t);
  if (x) return ok(Number(x[1]), Number(x[2]));
  x = /^(?:\d{1,2}[-/.])?(\d{1,2})[-/.](\d{4})$/.exec(t);
  if (x) return ok(Number(x[2]), Number(x[1]));
  x = /^(?:\d{1,2}(?:er)? )?([a-z]{3,9})\.? (\d{4})$/.exec(t);
  const i = x ? MONTHS.findIndex((n) => n === x![1] || (x![1].length >= 4 && n.startsWith(x![1])) || (n.startsWith(x![1]) && !['jui'].includes(x![1]))) : -1;
  return i >= 0 ? ok(Number(x![2]), i + 1) : undefined;
}
export const monthRank = ({ y, m }: Month) => y * 12 + m - 1;
export const monthName = ({ y, m }: Month) => `${MONTHS_FR[m - 1]} ${y}`;
export const shiftMonth = (x: Month, by: number): Month => {
  const n = monthRank(x) + by;
  return { y: Math.floor(n / 12), m: (((n % 12) + 12) % 12) + 1 };
};

/** Nombre d'une cellule : valeur numérique, ou texte comme « 1 234,50 € » ou « (120) ». */
export function numberOf(c: Cell | undefined): number | null {
  if (!c || c.v === null || typeof c.v === 'boolean') return null;
  if (typeof c.v === 'number') return Number.isFinite(c.v) ? c.v : null;
  return parseNumber(c.v);
}
export function parseNumber(s: string): number | null {
  let t = s.replace(/[\s\u00a0\u202f€$%]/g, '').replace(/[−–]/g, '-');
  if (!/\d/.test(t)) return null;
  const neg = /^\(.*\)$/.test(t);
  if (neg) t = t.slice(1, -1);
  if (/^[-+]?\d{1,3}(\.\d{3})+(,\d+)?$/.test(t)) t = t.replace(/\./g, '');
  else if (/^[-+]?\d{1,3}(,\d{3})+(\.\d+)?$/.test(t) && (t.match(/,/g)!.length > 1 || t.includes('.'))) t = t.replace(/,/g, '');
  t = t.replace(',', '.');
  if (!/^[-+]?\d*\.?\d+(e[-+]?\d+)?$/i.test(t)) return null;
  const n = Number(t);
  return Number.isFinite(n) ? (neg ? -n : n) : null;
}

/** Texte d'une cellule, comme on la lirait dans Excel (nombres sans zéros inutiles). */
export function textOf(c: Cell | undefined): string {
  if (!c || c.v === null) return '';
  if (typeof c.v === 'boolean') return c.v ? 'VRAI' : 'FAUX';
  if (typeof c.v === 'number') {
    if (c.kind === 'date') return isoDate(c.v);
    if (c.kind === 'pct') return `${trim(c.v * 100, 2)} %`;
    return trim(c.v, Math.abs(c.v) >= 1000 ? 2 : 4);
  }
  return c.v;
}
const trim = (n: number, d: number) => String(Number(n.toFixed(d))).replace('.', ',');

/** Formats de nombre du classeur : quels styles affichent une date ou un pourcentage. */
function styleKinds(xml: string): (Cell['kind'] | undefined)[] {
  const custom = new Map<number, string>();
  for (const m of xml.matchAll(/<numFmt [^>]*>/g)) {
    const id = /numFmtId="(\d+)"/.exec(m[0]);
    const code = /formatCode="([^"]*)"/.exec(m[0]);
    if (id && code) custom.set(Number(id[1]), decode(code[1]));
  }
  const xfs = /<cellXfs[^>]*>([\s\S]*?)<\/cellXfs>/.exec(xml)?.[1] ?? '';
  return [...xfs.matchAll(/<xf [^>]*>/g)].map((m) => {
    const id = Number(/numFmtId="(\d+)"/.exec(m[0])?.[1] ?? 0);
    const code = (custom.get(id) ?? '').replace(/"[^"]*"|\\.|\[(?!h|m|s)[^\]]*\]/gi, '');
    if (id === 9 || id === 10 || code.includes('%')) return 'pct';
    if ((id >= 14 && id <= 17) || id === 22 || (id >= 27 && id <= 36) || (id >= 50 && id <= 58) || (/[dy]|mmm/i.test(code) && !/[#0]/.test(code))) return 'date';
    return undefined;
  });
}

const attr = (tag: string, name: string) => new RegExp(`(?:^|\\s)${name}="([^"]*)"`).exec(tag)?.[1];

/** Classeur .xlsx ou .xlsm. */
export async function readWorkbook(zip: JSZip, file: string): Promise<Workbook> {
  const text = async (p: string) => (await zip.file(p)?.async('string')) ?? '';
  const [wb, rels, ss, styles] = await Promise.all([text('xl/workbook.xml'), text('xl/_rels/workbook.xml.rels'), text('xl/sharedStrings.xml'), text('xl/styles.xml')]);
  const shared: string[] = [];
  for (const m of ss.matchAll(/<si>([\s\S]*?)<\/si>|<si\/>/g)) shared.push([...(m[1] ?? '').replace(/<rPh[\s\S]*?<\/rPh>/g, '').matchAll(/<t(?:\s[^>]*)?>([^<]*)<\/t>/g)].map((t) => decode(t[1])).join(''));
  const kinds = styleKinds(styles);
  const target = new Map<string, string>();
  for (const m of rels.matchAll(/<Relationship [^>]*>/g)) {
    const t = attr(m[0], 'Target') ?? '';
    target.set(attr(m[0], 'Id') ?? '', t.startsWith('/') ? t.slice(1) : `xl/${t.replace(/^\.\//, '')}`);
  }
  const base1904 = /date1904="(1|true)"/.test(wb) ? 1462 : 0;
  const warnings: string[] = [];
  const sheets: Sheet[] = [];
  for (const m of wb.matchAll(/<sheet [^>]*>/g)) {
    const name = decode(attr(m[0], 'name') ?? '');
    const path = target.get(attr(m[0], 'r:id') ?? '') ?? '';
    if (!/worksheets\//.test(path)) continue; // feuille de graphique
    const xml = await text(path);
    const rows: Sheet['rows'] = [];
    let cols = 0;
    let noValue = 0;
    let errors = 0;
    let r = -1;
    for (const row of xml.matchAll(/<row(?:\s([^>]*?))?(?:\/>|>([\s\S]*?)<\/row>)/g)) {
      const at = row[1] && attr(row[1], 'r');
      r = at ? Number(at) - 1 : r + 1;
      if (!row[2]) continue;
      const cells: (Cell | undefined)[] = [];
      let c = -1;
      for (const cell of row[2].matchAll(/<c(?:\s([^>]*?))?(?:\/>|>([\s\S]*?)<\/c>)/g)) {
        const a = cell[1] ?? '';
        const where = attr(a, 'r');
        c = where ? colIndex(where.replace(/\d+/g, '')) : c + 1;
        const inner = cell[2];
        if (!inner) continue;
        const type = attr(a, 't');
        const raw = /<v(?:\s[^>]*)?>([^<]*)<\/v>/.exec(inner)?.[1];
        let v: Value = null;
        if (type === 'inlineStr') v = [...inner.matchAll(/<t(?:\s[^>]*)?>([^<]*)<\/t>/g)].map((t) => decode(t[1])).join('');
        else if (raw === undefined) {
          if (/<f[\s>/]/.test(inner)) noValue++;
        } else if (type === 's') v = shared[Number(raw)] ?? '';
        else if (type === 'str') v = decode(raw);
        else if (type === 'b') v = raw === '1';
        else if (type === 'e') errors++;
        else if (type === 'd') v = raw.slice(0, 10);
        else v = Number(raw);
        if (v === null || v === '') continue;
        const kind = typeof v === 'number' ? kinds[Number(attr(a, 's') ?? 0)] : undefined;
        cells[c] = kind === 'date' ? { v: (v as number) + base1904, kind } : kind ? { v, kind } : { v };
        if (c + 1 > cols) cols = c + 1;
      }
      if (cells.length) rows[r] = cells;
    }
    for (let i = 0; i < rows.length; i++) rows[i] ??= [];
    if (noValue) warnings.push(`« ${name} » : ${noValue} formule${noValue > 1 ? 's' : ''} sans résultat enregistré (ouvrir puis enregistrer le classeur dans Excel).`);
    if (errors) warnings.push(`« ${name} » : ${errors} cellule${errors > 1 ? 's' : ''} en erreur (#VALEUR!, #REF!…), ignorée${errors > 1 ? 's' : ''}.`);
    sheets.push({ name, hidden: /state="(hidden|veryHidden)"/.test(m[0]), rows, cols });
  }
  return { file, sheets, warnings };
}

/** Texte d'un fichier CSV : UTF-8, sinon Windows-1252 (exports comptables français). */
export function decodeText(bytes: Uint8Array): string {
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(bytes).replace(/^\uFEFF/, '');
  } catch {
    return new TextDecoder('windows-1252').decode(bytes);
  }
}

/** « 05/11/2025 » ou « 2025-11-05 » (avec ou sans heure) → date Excel. */
function csvDate(t: string, american: boolean): number | undefined {
  const iso = /^(\d{4})-(\d{2})-(\d{2})(?:[T ]\d{1,2}:\d{2}.*)?$/.exec(t);
  const fr = iso ? null : /^(\d{1,2})[/.](\d{1,2})[/.](\d{4})(?: \d{1,2}:\d{2}.*)?$/.exec(t);
  if (!iso && !fr) return undefined;
  const [y, m, d] = iso ? iso.slice(1).map(Number) : american ? [Number(fr![3]), Number(fr![1]), Number(fr![2])] : [Number(fr![3]), Number(fr![2]), Number(fr![1])];
  const at = new Date(Date.UTC(y, m - 1, d));
  return at.getUTCMonth() === m - 1 && at.getUTCDate() === d ? at.getTime() / 86400000 + 25569 : undefined;
}

export function readCsv(text: string, file: string): Workbook {
  const head = text.slice(0, 5000).split(/\r?\n/).slice(0, 10).join('\n');
  const count = (d: string) => head.split(d).length;
  const sep = [';', '\t', ','].sort((a, b) => count(b) - count(a))[0];
  // Dates jour/mois/année, sauf si le fichier montre l'ordre américain (« 09/25/2026 »)
  const days = [...text.matchAll(/(?<![\d/])(\d{1,2})\/(\d{1,2})\/\d{4}(?!\d)/g)];
  const american = days.some((d) => Number(d[2]) > 12) && !days.some((d) => Number(d[1]) > 12);
  const rows: Sheet['rows'] = [];
  let row: string[] = [];
  let cur = '';
  let quoted = false;
  const flush = () => {
    row.push(cur);
    cur = '';
  };
  const endRow = () => {
    flush();
    // Les codes à zéro initial (« 0012 ») restent du texte
    rows.push(row.map((s) => {
      const t = s.trim();
      if (!t) return undefined;
      const date = csvDate(t, american);
      if (date !== undefined) return { v: date, kind: 'date' as const };
      const n = /^0\d/.test(t) ? null : parseNumber(t);
      return n !== null ? (t.endsWith('%') ? { v: n / 100, kind: 'pct' as const } : { v: n }) : { v: t };
    }));
    row = [];
  };
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (quoted) {
      if (ch === '"' && text[i + 1] === '"') {
        cur += '"';
        i++;
      } else if (ch === '"') quoted = false;
      else cur += ch;
    } else if (ch === '"' && !cur) quoted = true;
    else if (ch === sep) flush();
    else if (ch === '\n') endRow();
    else if (ch !== '\r') cur += ch;
  }
  if (cur || row.length) endRow();
  return { file, sheets: [{ name: file.replace(/\.\w+$/, ''), hidden: false, rows, cols: rows.reduce((n, r) => Math.max(n, r.length), 0) }], warnings: [] };
}

// ——— Recherches et agrégats ———

/** Feuille par son nom (exact, puis partiel) ; « * » ou vide : toutes. */
export function findSheets(books: Workbook[], name: string): { book: Workbook; sheet: Sheet }[] {
  const all = books.flatMap((book) => book.sheets.map((sheet) => ({ book, sheet })));
  const n = norm(name);
  if (!n || n === '*') return all;
  const exact = all.filter((x) => norm(x.sheet.name) === n);
  if (exact.length) return exact;
  return all.filter((x) => norm(x.sheet.name).includes(n) || (x.book.sheets.length === 1 && norm(x.book.file).includes(n)));
}

const match = (cell: Cell | undefined, wanted: string, exact: boolean) => {
  if (!cell || cell.v === null) return false;
  const t = norm(textOf(cell));
  return exact ? t === wanted : t.includes(wanted);
};

/** Ligne d'en-tête où figurent toutes ces colonnes, et leur position ; `like` : nom partiel accepté. */
export function locateColumns(sheet: Sheet, names: string[]): { header: number; cols: number[] } | undefined {
  const wanted = names.map(norm);
  for (const exact of [true, false]) {
    for (let r = 0; r < Math.min(sheet.rows.length, 40); r++) {
      const cols = wanted.map((w) => sheet.rows[r].findIndex((c) => typeof c?.v !== 'number' || c.kind === 'date' || /^\d+$/.test(w) ? match(c, w, exact) : false));
      if (cols.every((c) => c >= 0)) return { header: r, cols };
    }
  }
  return undefined;
}

export interface Filter {
  column: string;
  op: '=' | '<>' | '>' | '>=' | '<' | '<=' | 'contient';
  value: string;
}

/** Critère écrit comme dans Excel : « >=5 », « <>Total », « *azur* » ; sinon égalité. */
export function parseCriterion(column: string, raw: string): Filter {
  const s = raw.trim();
  const m = /^(>=|<=|<>|>|<|=)\s*(.*)$/.exec(s);
  if (m) return { column, op: m[1] as Filter['op'], value: m[2] };
  if (/^\*.*\*$/.test(s) && s.length > 2) return { column, op: 'contient', value: s.slice(1, -1) };
  return { column, op: '=', value: s };
}

/** Une date se compare aussi à « 2026-06 », « juin », « juin 2026 » ou « 01/06/2026 ». */
function dateMatches(iso: string, wanted: string): boolean {
  const [y, m, d] = iso.split('-').map(Number);
  const w = wanted.replace(/^1er /, '1 ');
  const month = MONTHS[m - 1];
  return [iso, iso.slice(0, 7), iso.slice(0, 4), month, `${month} ${y}`, `${d} ${month} ${y}`, `${String(d).padStart(2, '0')}/${String(m).padStart(2, '0')}/${y}`, `${String(m).padStart(2, '0')}/${y}`].includes(w);
}

export function passes(cell: Cell | undefined, f: Filter): boolean {
  const wanted = norm(f.value);
  const text = norm(textOf(cell));
  if (wanted === norm(EMPTY) && (f.op === '=' || f.op === '<>')) return (text === '') === (f.op === '=');
  if (f.op === 'contient') return text.includes(wanted);
  const isDate = cell?.kind === 'date' && typeof cell.v === 'number';
  if (f.op === '=' || f.op === '<>') {
    let same = text === wanted;
    if (!same && isDate) same = dateMatches(isoDate(cell.v as number), wanted);
    if (!same && wanted && !isDate) {
      const a = numberOf(cell);
      const b = parseNumber(f.value);
      same = a !== null && b !== null && typeof cell?.v === 'number' && Math.abs(a - b) < 1e-9;
      // Mois ou date écrits en texte (« 2026-09 », « sept. 2026 ») face à un mois
      if (!same && typeof cell?.v === 'string' && /\d{4}/.test(text) && !/^\d{1,2}(er)?[ /.-]\S+[ /.-]\d{4}$|^\d{4}-\d+-\d+$/.test(wanted)) {
        const [x, y] = [parseMonth(text), parseMonth(wanted)];
        same = !!x && !!y && monthRank(x) === monthRank(y);
      }
    }
    return f.op === '=' ? same : !same;
  }
  let a: number | string | null = numberOf(cell);
  let b: number | string | null = parseNumber(f.value);
  if (isDate) {
    a = isoDate(cell.v as number);
    b = /^\d{2}\/\d{2}\/\d{4}$/.test(f.value.trim()) ? f.value.trim().split('/').reverse().join('-') : f.value.trim();
    // « <= 2026-06 » couvre tout le mois
    a = a.slice(0, String(b).length);
  }
  if (a === null || b === null) return false;
  return f.op === '>' ? a > b : f.op === '>=' ? a >= b : f.op === '<' ? a < b : a <= b;
}

export type Aggregate = 'somme' | 'moyenne' | 'nombre' | 'min' | 'max' | 'distincts';

export interface AggregateResult {
  groups: { key: string[]; value: number | null; count: number }[];
  total: number | null;
  count: number;
  /** Lignes de total écartées pour ne pas compter deux fois */
  skippedTotals: number;
  /** Cellules de la colonne qui ne sont pas des nombres */
  notNumbers: number;
  source: string;
}

const isTotalRow = (row: (Cell | undefined)[]) => {
  const first = row.find((c) => c && c.v !== null);
  return typeof first?.v === 'string' && /^(sous[- ]?)?total(\s|$|\b)/.test(norm(first.v));
};

/** Clé de regroupement : les dates sont regroupées au jour, ou au mois avec « (mois) ». */
const keyOf = (c: Cell | undefined, byMonth: boolean) => {
  if (c?.kind === 'date' && typeof c.v === 'number') {
    const iso = isoDate(c.v);
    return byMonth ? `${MONTHS_FR[Number(iso.slice(5, 7)) - 1]} ${iso.slice(0, 4)}` : iso;
  }
  return textOf(c) || EMPTY;
};

/** Valeurs distinctes d'une colonne, dans l'ordre du fichier ; « Date (mois) » : mois, du plus ancien au plus récent. */
export function elementsOf(sheet: Sheet, column: string): string[] | undefined {
  const byMonth = /\(mois\)\s*$/i.test(column);
  const at = locateColumns(sheet, [column.replace(/\s*\(mois\)\s*$/i, '')]);
  if (!at) return undefined;
  const seen = new Map<string, number>();
  for (const row of sheet.rows.slice(at.header + 1)) {
    if (!row.some((c) => c && c.v !== null) || isTotalRow(row)) continue;
    const c = row[at.cols[0]];
    const key = keyOf(c, byMonth);
    if (byMonth && !parseMonth(key)) continue;
    if (!seen.has(key)) seen.set(key, byMonth ? monthRank(parseMonth(key)!) : 0);
  }
  const list = [...seen];
  return (byMonth ? list.sort((a, b) => a[1] - b[1]) : list).map(([k]) => (byMonth ? monthName(parseMonth(k)!) : k));
}

/** Agrégat d'une colonne avec filtres et regroupements ; undefined si une colonne est introuvable. */
export function aggregate(sheet: Sheet, op: Aggregate, column: string, filters: Filter[] = [], groupBy: string[] = []): AggregateResult | undefined {
  const byMonth = groupBy.map((g) => /\(mois\)\s*$/i.test(g));
  const names = [column, ...filters.map((f) => f.column), ...groupBy.map((g) => g.replace(/\s*\(mois\)\s*$/i, ''))];
  const at = locateColumns(sheet, names);
  if (!at) return undefined;
  const [main, ...rest] = at.cols;
  const fc = rest.slice(0, filters.length);
  const gc = rest.slice(filters.length);
  const groups = new Map<string, { key: string[]; values: number[]; seen: Set<string>; count: number }>();
  const all = { values: [] as number[], seen: new Set<string>(), count: 0 };
  let skippedTotals = 0;
  let notNumbers = 0;
  for (let r = at.header + 1; r < sheet.rows.length; r++) {
    const row = sheet.rows[r];
    if (!row.length) continue;
    if (isTotalRow(row)) {
      skippedTotals++;
      continue;
    }
    if (!filters.every((f, i) => passes(row[fc[i]], f))) continue;
    const cell = row[main];
    if (!cell || cell.v === null) continue;
    const n = numberOf(cell);
    if (n === null && op !== 'nombre' && op !== 'distincts') {
      notNumbers++;
      continue;
    }
    const key = gc.map((c, i) => keyOf(row[c], byMonth[i]));
    const id = key.join('\u0001');
    let g = groups.get(id);
    if (!g) groups.set(id, (g = { key, values: [], seen: new Set(), count: 0 }));
    for (const x of [g, all]) {
      x.count++;
      if (n !== null) x.values.push(n);
      if (op === 'distincts') x.seen.add(norm(textOf(cell)));
    }
  }
  const compute = (x: { values: number[]; seen: Set<string>; count: number }): number | null => {
    if (op === 'nombre') return x.count;
    if (op === 'distincts') return x.seen.size;
    if (!x.values.length) return null;
    if (op === 'min' || op === 'max') return x.values.reduce((a, b) => (op === 'min' ? Math.min(a, b) : Math.max(a, b)));
    const sum = x.values.reduce((a, b) => a + b, 0);
    return op === 'somme' ? sum : sum / x.values.length;
  };
  return {
    groups: groupBy.length ? [...groups.values()].map((g) => ({ key: g.key, value: compute(g), count: g.count })) : [],
    total: compute(all),
    count: all.count,
    skippedTotals,
    notNumbers,
    source: `${sheet.name}!${colName(main)}${at.header + 2}:${colName(main)}${sheet.rows.length}`,
  };
}

/** Valeur au croisement d'un libellé de ligne et d'un libellé de colonne. */
export function lookup(sheet: Sheet, rowLabel: string, colLabel: string): { value: number; cell: Cell; at: string } | undefined {
  const rl = norm(rowLabel);
  const cl = norm(colLabel);
  for (const exact of [true, false]) {
    for (let r = 0; r < sheet.rows.length; r++) {
      const c0 = sheet.rows[r].findIndex((c) => typeof c?.v === 'string' && match(c, rl, exact));
      if (c0 < 0) continue;
      // En-tête le plus proche au-dessus, à droite du libellé
      for (let h = r - 1; h >= 0; h--) {
        const c1 = sheet.rows[h].findIndex((c, i) => i > c0 && !!c && (match(c, cl, exact) || (c.kind === 'date' && typeof c.v === 'number' && dateMatches(isoDate(c.v), cl))));
        if (c1 < 0) continue;
        const cell = sheet.rows[r][c1];
        const value = numberOf(cell);
        if (value !== null) return { value, cell: cell!, at: `${sheet.name}!${ref(r, c1)}` };
        break;
      }
    }
  }
  return undefined;
}
