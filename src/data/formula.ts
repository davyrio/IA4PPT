import { aggregate, Aggregate, elementsOf, findSheets, monthName, parseMonth, shiftMonth, lookup, norm, parseCriterion, ref, textOf, colIndex, Workbook } from './workbook';
import { Balance, selectAccounts } from './balance';

/**
 * Formules des Skills : un petit langage déclaratif proche d'Excel, lu et calculé ici (aucun code
 * n'est exécuté). Une donnée absente donne une valeur manquante (null), jamais zéro.
 *
 *   -SOLDE("70")                      solde débit − crédit des comptes 70…
 *   marge / production                autres calculs du Skill
 *   (ca - ca[-1]) / ABS(ca[-1])       [-1] : exercice précédent
 *   SOMME("Data"; "Coût"; "Mois"; "juin 2026"; "Service"; "<>Autres")
 *   VALEUR("Analyse"; "Total"; "sept.")
 *   MOIS(DONNEE("Mois"); -1)          mois précédent, « août 2026 » ; DERNIER_MOIS("*"; "Date")
 */
export type Result = number | string | boolean | null;

type Node =
  | { t: 'lit'; v: Result }
  | { t: 'ref'; id: string }
  | { t: 'call'; fn: string; args: Node[] }
  | { t: 'bin'; op: string; a: Node; b: Node }
  | { t: 'neg'; a: Node }
  | { t: 'shift'; a: Node; by: number };

// ——— Lecture ———

type Token = { k: 'num' | 'str' | 'id' | 'op'; v: string };

function tokenize(src: string): Token[] {
  const out: Token[] = [];
  const re = /\s*(?:(\d+(?:[.,]\d+)?)|"((?:[^"]|"")*)"|«\s*([^»]*?)\s*»|([\p{L}_][\p{L}\p{N}_]*)|(<=|>=|<>|[-+*/&=<>();[\]%−×÷]))/uy;
  let at = 0;
  while (at < src.length) {
    if (!src.slice(at).trim()) break;
    re.lastIndex = at;
    const m = re.exec(src);
    if (!m) throw new Error(`caractère inattendu « ${src.slice(at).trim()[0]} »`);
    at = re.lastIndex;
    if (m[1] !== undefined) out.push({ k: 'num', v: m[1].replace(',', '.') });
    else if (m[2] !== undefined) out.push({ k: 'str', v: m[2].replace(/""/g, '"') });
    else if (m[3] !== undefined) out.push({ k: 'str', v: m[3] });
    else if (m[4] !== undefined) out.push({ k: 'id', v: m[4] });
    else out.push({ k: 'op', v: { '−': '-', '×': '*', '÷': '/' }[m[5]] ?? m[5] });
  }
  return out;
}

const cache = new Map<string, Node | Error>();

export function parseFormula(src: string): Node {
  const hit = cache.get(src);
  if (hit) {
    if (hit instanceof Error) throw hit;
    return hit;
  }
  try {
    const n = parse(src);
    cache.set(src, n);
    return n;
  } catch (e) {
    const err = e instanceof Error ? e : new Error(String(e));
    cache.set(src, err);
    throw err;
  }
}

function parse(src: string): Node {
  const toks = tokenize(src.replace(/^\s*=/, ''));
  let i = 0;
  const peek = (...ops: string[]) => toks[i]?.k === 'op' && ops.includes(toks[i].v);
  const take = (op: string) => {
    if (!peek(op)) throw new Error(`« ${op} » attendu${toks[i] ? ` avant « ${toks[i].v} »` : ' à la fin'}`);
    i++;
  };
  const left = (next: () => Node, ...ops: string[]) => () => {
    let a = next();
    while (peek(...ops)) {
      const op = toks[i++].v;
      a = { t: 'bin', op, a, b: next() };
    }
    return a;
  };
  const primary = (): Node => {
    const k = toks[i++];
    if (!k) throw new Error('formule incomplète');
    if (k.k === 'num') {
      let v = Number(k.v);
      if (peek('%')) {
        i++;
        v /= 100;
      }
      return { t: 'lit', v };
    }
    if (k.k === 'str') return { t: 'lit', v: k.v };
    if (k.k === 'id') {
      if (!peek('(')) return { t: 'ref', id: k.v.toLowerCase() };
      i++;
      const args: Node[] = [];
      if (!peek(')')) {
        args.push(expr());
        while (peek(';')) {
          i++;
          args.push(expr());
        }
      }
      take(')');
      const fn = norm(k.v).toUpperCase();
      if (!FUNCTIONS.has(fn)) throw new Error(`fonction ${k.v} inconnue`);
      return { t: 'call', fn, args };
    }
    if (k.v === '(') {
      const e = expr();
      take(')');
      return e;
    }
    throw new Error(`« ${k.v} » inattendu`);
  };
  const postfix = (): Node => {
    let a = primary();
    while (peek('[')) {
      i++;
      const neg = peek('-') ? (i++, -1) : 1;
      const n = toks[i++];
      if (n?.k !== 'num' || n.v.includes('.')) throw new Error('décalage attendu entre crochets, par exemple [-1]');
      take(']');
      a = { t: 'shift', a, by: neg * Number(n.v) };
    }
    return a;
  };
  const unary = (): Node => {
    if (peek('-')) {
      i++;
      return { t: 'neg', a: unary() };
    }
    if (peek('+')) i++;
    return postfix();
  };
  const expr: () => Node = left(left(left(left(unary, '*', '/'), '+', '-'), '&'), '=', '<>', '<', '>', '<=', '>=');
  const out = expr();
  if (i < toks.length) throw new Error(`« ${toks[i].v} » inattendu`);
  return out;
}

const FUNCTIONS = new Set([
  'SOLDE', 'DEBIT', 'CREDIT', 'DEBITEURS', 'CREDITEURS',
  'CELLULE', 'VALEUR', 'SOMME', 'MOYENNE', 'NB', 'MIN', 'MAX',
  'ABS', 'ARRONDI', 'SI', 'ET', 'OU', 'EXISTE', 'ZERO', 'TEXTE',
  'EVOL', 'TENDANCE', 'POINTS', 'ECARTS_FORTS', 'PLUS_FORTS', 'DONNEE', 'INDICATEUR', 'SECTEUR', 'MOIS', 'DERNIER_MOIS',
]);

/** Noms de calculs utilisés par une formule. */
export function refsOf(n: Node): string[] {
  if (n.t === 'ref') return [n.id];
  if (n.t === 'call') return n.args.flatMap(refsOf);
  if (n.t === 'bin') return [...refsOf(n.a), ...refsOf(n.b)];
  if (n.t === 'neg' || n.t === 'shift') return refsOf(n.a);
  return [];
}
/** Expression dont les résultats s'additionnent d'un élément à l'autre (sommes et écarts, pas les taux). */
export function additive(n: Node): boolean {
  if (n.t === 'call') return (n.fn === 'SOMME' && n.args[0]?.t === 'lit') || n.fn === 'NB';
  if (n.t === 'bin') return (n.op === '+' || n.op === '-') && additive(n.a) && additive(n.b);
  return n.t === 'neg' && additive(n.a);
}
/** Informations demandées par DONNEE("…") dans une formule. */
export function givenOf(n: Node): string[] {
  if (n.t === 'call') return n.fn === 'DONNEE' && n.args[0]?.t === 'lit' ? [String(n.args[0].v)] : n.args.flatMap(givenOf);
  if (n.t === 'bin') return [...givenOf(n.a), ...givenOf(n.b)];
  if (n.t === 'neg' || n.t === 'shift') return givenOf(n.a);
  return [];
}

// ——— Formats ———

const NBSP = '\u00a0';
export function formatNumber(v: number, decimals = 0, fixed = false): string {
  const r = Number(v.toFixed(decimals));
  const [int, dec = ''] = Math.abs(r).toFixed(decimals).split('.');
  const d = fixed ? dec : dec.replace(/0+$/, '');
  return `${r < 0 ? '-' : ''}${int.replace(/\B(?=(\d{3})+$)/g, NBSP)}${d ? `,${d}` : ''}`;
}

const UNITS: Record<string, { scale: number; unit: string; decimals: number; fixed?: boolean }> = {
  '€': { scale: 1, unit: '€', decimals: 0 },
  'k€': { scale: 1e-3, unit: 'k€', decimals: 1 },
  'm€': { scale: 1e-6, unit: 'M€', decimals: 2 },
  '%': { scale: 100, unit: '%', decimals: 2 },
  pt: { scale: 100, unit: 'pt', decimals: 1 },
  j: { scale: 1, unit: 'jours', decimals: 0 },
  nb: { scale: 1, unit: '', decimals: 0 },
};

/** « € », « k€ », « M€ », « % », « pt », « j », « nb » ; « + » devant : signe affiché ; chiffre derrière : décimales. */
export function parseFormat(fmt: string) {
  const m = /^(\+?)\s*(k€|m€|€|%|pts?|j|jours|nb)?\s*(\d)?$/i.exec(fmt.trim());
  if (!m) return undefined;
  const key = (m[2] ?? 'nb').toLowerCase().replace('pts', 'pt').replace('jours', 'j');
  const u = UNITS[key];
  return { ...u, signed: !!m[1], decimals: m[3] ? Number(m[3]) : u.decimals };
}

export function formatResult(v: Result, fmt = ''): string {
  if (v === null) return 'n.d.';
  if (typeof v === 'boolean') return v ? 'oui' : 'non';
  if (typeof v === 'string') return v;
  const f = parseFormat(fmt || 'nb') ?? parseFormat('nb')!;
  const s = formatNumber(v * f.scale, f.decimals);
  return `${f.signed && Number((v * f.scale).toFixed(f.decimals)) > 0 ? '+' : ''}${s}${f.unit ? `${NBSP}${f.unit}` : ''}`;
}

// ——— Calcul ———

export interface FigureDef {
  id: string;
  label: string;
  formula: string;
  format: string;
}
export interface Given {
  label: string;
  /** Décalage d'exercice (0 : exercice présenté) */
  shift: number;
  value: number | string;
  source: string;
}
/** Indicateur lu par un connecteur (effectifs, heures, entrées…), mois par mois. */
export interface Indicator {
  name: string;
  /** Cumul de l'année (heures, entrées) ; sinon moyenne des mois connus (effectif) */
  total: boolean;
  points: { year: number; month: number; value: number | null }[];
  source: string;
}
/** Moyenne d'un échantillon d'entreprises comparables. */
export interface SectorValue {
  name: string;
  year: number;
  /** Part du chiffre d'affaires (0,35 pour 35 %) */
  ratio: number | null;
  value: number | null;
  source: string;
}
export interface Sources {
  indicators?: Indicator[];
  sector?: SectorValue[];
  figures: FigureDef[];
  books: Workbook[];
  balances: Map<number, Balance>;
  given: Given[];
}
export interface Evaluated {
  value: Result;
  /** D'où vient la valeur : cellules, comptes, information donnée */
  sources: string[];
  /** Pourquoi elle manque */
  missing: string[];
  error?: string;
}

const isNum = (v: Result): v is number => typeof v === 'number';

/** Variation relative ; « » quand elle n'a pas de sens (base nulle, changement de signe, plus de 1000 %). */
function evolution(n: number, a: number): number | '' {
  if (Math.abs(a) < 1e-9 || n * a < 0) return '';
  const v = (n - a) / Math.abs(a);
  return Math.abs(v) <= 10 ? v : '';
}

export class Evaluator {
  private memo = new Map<string, Evaluated>();
  private stack: string[] = [];
  /** Élément en cours dans une ligne répétée (« ~ Service ») */
  private element: string | null = null;
  private byId: Map<string, FigureDef>;
  private src: Sources;

  constructor(src: Sources) {
    this.src = src;
    this.byId = new Map(src.figures.map((f) => [f.id.toLowerCase(), f]));
  }

  get figures() {
    return this.src.figures;
  }
  figure(id: string) {
    return this.byId.get(id.toLowerCase());
  }
  /** Exercices consécutifs disponibles, en partant de l'exercice présenté. */
  get exercises(): number {
    let n = 0;
    while (this.src.balances.has(-n)) n++;
    return n;
  }
  hasShift(shift: number) {
    return !this.src.balances.size ? shift === 0 : this.src.balances.has(shift);
  }

  value(id: string, shift = 0): Evaluated {
    const key = `${id.toLowerCase()}@${shift}`;
    const hit = this.memo.get(key);
    if (hit) return hit;
    const f = this.byId.get(id.toLowerCase());
    if (!f) return { value: null, sources: [], missing: [], error: `calcul « ${id} » inconnu` };
    if (this.stack.includes(key)) return { value: null, sources: [], missing: [], error: `« ${id} » dépend de lui-même` };
    this.stack.push(key);
    // Un calcul du Skill ne dépend pas de la ligne en cours
    const element = this.element;
    this.element = null;
    const r = this.evaluate(f.formula, shift);
    this.element = element;
    this.stack.pop();
    this.memo.set(key, r);
    return r;
  }

  /** Calcule avec « element » remplacé ; une somme sans ligne pour cet élément connu vaut zéro. */
  withElement<T>(element: string, f: () => T): T {
    this.element = element;
    try {
      return f();
    } finally {
      this.element = null;
    }
  }
  /** Valeurs distinctes d'une colonne : « Service », « Date (mois) » ou « Feuille!Colonne ». */
  elements(column: string): { list?: string[]; missing: string } {
    const m = /^(.*)!([^!]+)$/.exec(column);
    const name = (m ? m[2] : column).trim();
    if (!this.src.books.length) return { missing: 'le fichier Excel' };
    for (const { sheet } of findSheets(this.src.books, m ? m[1] : '*')) {
      const list = elementsOf(sheet, name);
      if (list?.length) return { list, missing: '' };
    }
    return { missing: `colonne « ${name} »` };
  }

  evaluate(formula: string, shift = 0): Evaluated {
    const e: Evaluated = { value: null, sources: [], missing: [] };
    try {
      e.value = this.run(parseFormula(formula), shift, e);
      if (isNum(e.value) && !Number.isFinite(e.value)) e.value = null;
    } catch (err) {
      e.error = err instanceof Error ? err.message : String(err);
    }
    e.sources = [...new Set(e.sources)];
    e.missing = [...new Set(e.missing)];
    return e;
  }

  private run(n: Node, shift: number, e: Evaluated): Result {
    switch (n.t) {
      case 'lit':
        return n.v;
      case 'shift':
        return this.run(n.a, shift + n.by, e);
      case 'neg': {
        const v = this.run(n.a, shift, e);
        return v === null || v === '' ? v : -this.num(v);
      }
      case 'ref':
        return this.reference(n.id, shift, e);
      case 'bin':
        return this.binary(n.op, this.run(n.a, shift, e), this.run(n.b, shift, e));
      case 'call':
        return this.call(n, shift, e);
    }
  }

  private reference(id: string, shift: number, e: Evaluated): Result {
    if (id === 'annee' || id === 'année') {
      const b = this.src.balances.get(shift);
      if (b) return b.year ? String(b.year) : shift ? `N${shift}` : 'N';
      const top = this.src.balances.get(0)?.year;
      if (top) return String(top + shift);
      e.missing.push("l'exercice");
      return null;
    }
    if (id === 'exercices') return this.exercises;
    if ((id === 'element' || id === 'élément') && this.element !== null) return this.element;
    if (id === 'vrai') return true;
    if (id === 'faux') return false;
    const r = this.value(id, shift);
    e.sources.push(...r.sources);
    e.missing.push(...r.missing);
    if (r.error) throw new Error(this.byId.has(id) ? `« ${id} » : ${r.error}` : r.error);
    return r.value;
  }

  private num(v: Result): number {
    if (typeof v === 'number') return v;
    if (typeof v === 'boolean') return v ? 1 : 0;
    const n = typeof v === 'string' && /^-?\d+([.,]\d+)?$/.test(v.trim()) ? Number(v.replace(',', '.')) : NaN;
    if (Number.isNaN(n)) throw new Error(`« ${v} » n'est pas un nombre`);
    return n;
  }

  private binary(op: string, a: Result, b: Result): Result {
    if (op === '&') return a === null || b === null ? null : `${formatResult(a)}${formatResult(b)}`;
    if (a === null || b === null) return null;
    if (['=', '<>', '<', '>', '<=', '>='].includes(op)) {
      const bothNum = isNum(a) && isNum(b);
      const x = bothNum ? a : norm(formatResult(a));
      const y = bothNum ? b : norm(formatResult(b));
      return op === '=' ? x === y : op === '<>' ? x !== y : op === '<' ? x < y : op === '>' ? x > y : op === '<=' ? x <= y : x >= y;
    }
    if (a === '' || b === '') return '';
    const x = this.num(a);
    const y = this.num(b);
    if (op === '+') return x + y;
    if (op === '-') return x - y;
    if (op === '*') return x * y;
    return Math.abs(y) < 1e-12 ? null : x / y;
  }

  private call(n: Extract<Node, { t: 'call' }>, shift: number, e: Evaluated): Result {
    const { fn, args } = n;
    const arg = (i: number): Result => (args[i] ? this.run(args[i], shift, e) : null);
    const need = (min: number, usage: string) => {
      if (args.length < min) throw new Error(`${fn} s'écrit ${usage}`);
    };
    const str = (i: number) => {
      const v = arg(i);
      return v === null ? '' : formatResult(v);
    };
    switch (fn) {
      case 'SOLDE':
      case 'DEBIT':
      case 'CREDIT':
      case 'DEBITEURS':
      case 'CREDITEURS': {
        need(1, `${fn}("comptes")`);
        const b = this.src.balances.get(shift);
        if (!b) {
          e.missing.push(shift ? `la balance de l'exercice N${shift}` : 'la balance comptable');
          return null;
        }
        const sel = str(0);
        const list = selectAccounts(b, sel);
        e.sources.push(`balance ${b.year ?? (shift ? `N${shift}` : 'N')}, comptes ${sel}`);
        const net = (x: { debit: number; credit: number }) => x.debit - x.credit;
        if (fn === 'SOLDE') return list.reduce((s, x) => s + net(x), 0);
        if (fn === 'DEBIT') return list.reduce((s, x) => s + x.debit, 0);
        if (fn === 'CREDIT') return list.reduce((s, x) => s + x.credit, 0);
        return list.reduce((s, x) => s + Math.max(0, fn === 'DEBITEURS' ? net(x) : -net(x)), 0);
      }
      case 'CELLULE': {
        need(2, 'CELLULE("Feuille"; "B5")');
        const m = /^\$?([a-z]{1,3})\$?(\d+)$/i.exec(str(1).trim());
        if (!m) throw new Error(`« ${str(1)} » n'est pas une adresse de cellule`);
        const at = this.sheets(str(0), e)[0];
        if (!at) return null;
        const [r, c] = [Number(m[2]) - 1, colIndex(m[1])];
        const cell = at.sheet.rows[r]?.[c];
        if (!cell || cell.v === null) {
          e.missing.push(`${at.sheet.name}!${ref(r, c)}, vide`);
          return null;
        }
        e.sources.push(`${at.book.file}, ${at.sheet.name}!${ref(r, c)}`);
        return cell.kind === 'date' ? textOf(cell) : (cell.v as Result);
      }
      case 'VALEUR': {
        need(3, 'VALEUR("Feuille"; "libellé de ligne"; "libellé de colonne")');
        for (const { book, sheet } of this.sheets(str(0), e)) {
          const hit = lookup(sheet, str(1), str(2));
          if (!hit) continue;
          e.sources.push(`${book.file}, ${hit.at}`);
          return hit.value;
        }
        if (this.src.books.length) e.missing.push(`ligne « ${str(1)} », colonne « ${str(2)} »`);
        return null;
      }
      case 'SOMME':
      case 'MOYENNE':
      case 'NB':
      case 'MIN':
      case 'MAX': {
        const first = arg(0);
        if (typeof first === 'string' && args.length >= 2 && first !== '') {
          const filters = [];
          if (args.length % 2) throw new Error(`${fn}("Feuille"; "Colonne"; "Critère"; "valeur"…) : un critère n'a pas de valeur`);
          for (let i = 2; i < args.length; i += 2) {
            const v = arg(i + 1);
            // Critère inconnu : pas de somme sur un critère vide
            if (v === null) return null;
            filters.push(parseCriterion(str(i), formatResult(v)));
          }
          const op = ({ SOMME: 'somme', MOYENNE: 'moyenne', NB: 'nombre', MIN: 'min', MAX: 'max' } as Record<string, Aggregate>)[fn];
          for (const { book, sheet } of this.sheets(first, e)) {
            const r = aggregate(sheet, op, str(1), filters);
            if (!r) continue;
            const what = [r.source, ...filters.map((f) => `${f.column} ${f.op} ${f.value}`), r.skippedTotals ? 'hors lignes de total' : ''].filter(Boolean).join(', ');
            e.sources.push(`${book.file}, ${what} (${r.count} ligne${r.count > 1 ? 's' : ''})`);
            if (!r.count && fn === 'SOMME' && this.element !== null) return 0;
            if (!r.count && fn !== 'NB') e.missing.push(`aucune ligne pour ${filters.map((f) => `${f.column} ${f.op} ${f.value}`).join(', ') || str(1)}`);
            return r.count || fn === 'NB' ? r.total : null;
          }
          if (this.src.books.length) e.missing.push(`colonne « ${str(1)} »`);
          return null;
        }
        if (fn === 'NB') throw new Error('NB("Feuille"; "Colonne"…) attendu');
        need(1, `${fn}(valeur; valeur…)`);
        const vals = args.map((_, i) => arg(i));
        if (vals.some((v) => v === null)) return null;
        const nums = vals.map((v) => this.num(v));
        if (fn === 'MIN') return Math.min(...nums);
        if (fn === 'MAX') return Math.max(...nums);
        const s = nums.reduce((a, b) => a + b, 0);
        return fn === 'SOMME' ? s : s / nums.length;
      }
      case 'ABS': {
        const v = arg(0);
        return v === null || v === '' ? v : Math.abs(this.num(v));
      }
      case 'ARRONDI': {
        const v = arg(0);
        if (v === null || v === '') return v;
        const d = args[1] ? this.num(arg(1)) : 0;
        const p = 10 ** d;
        return Math.round((this.num(v) + Number.EPSILON) * p) / p;
      }
      case 'SI': {
        need(2, 'SI(condition; si vrai; si faux)');
        const c = arg(0);
        if (c === null) return null;
        return c && c !== 0 ? arg(1) : args[2] ? arg(2) : '';
      }
      case 'ET':
      case 'OU': {
        const v = args.map((_, i) => arg(i));
        const known = v.filter((x) => x !== null);
        if (fn === 'ET') return known.some((x) => !x) ? false : known.length < v.length ? null : true;
        return known.some((x) => !!x) ? true : known.length < v.length ? null : false;
      }
      case 'EXISTE': {
        const probe: Evaluated = { value: null, sources: [], missing: [] };
        return !!args[0] && this.run(args[0], shift, probe) !== null;
      }
      case 'ZERO': {
        const probe: Evaluated = { value: null, sources: [], missing: [] };
        const v = args[0] ? this.run(args[0], shift, probe) : null;
        e.sources.push(...probe.sources);
        return v === null || v === '' ? 0 : v;
      }
      case 'TEXTE': {
        const v = arg(0);
        return v === null ? null : formatResult(v, str(1));
      }
      case 'EVOL': {
        need(1, 'EVOL(valeur; valeur de référence)');
        const [a, b] = this.pair(args, shift, e);
        return a === null || b === null ? null : evolution(a, b);
      }
      case 'TENDANCE': {
        need(1, 'TENDANCE(valeur; valeur de référence; "format")');
        const [a, b] = this.pair(args, shift, e);
        if (a === null || b === null) return null;
        const fmt = args[2] ? str(2) : '€';
        const v = evolution(a, b);
        if (v === '') return `passe de ${formatResult(b, fmt)} à ${formatResult(a, fmt)}`;
        if (Math.abs(v) < 0.02) return `est stable (${formatResult(v, '+%')})`;
        return `${v > 0 ? 'progresse' : 'recule'} de ${formatResult(Math.abs(v), '%')} (${formatResult(a - b, `+${fmt}`)})`;
      }
      case 'POINTS': {
        need(1, 'POINTS(taux; taux de référence)');
        const [a, b] = this.pair(args, shift, e);
        if (a === null || b === null) return null;
        const d = (a - b) * 100;
        if (Math.abs(d) < 0.5) return 'se maintient';
        return `${d > 0 ? 'gagne' : 'perd'} ${formatNumber(Math.abs(d), 1)}${NBSP}point${Math.abs(d) >= 2 ? 's' : ''}`;
      }
      case 'ECARTS_FORTS':
      case 'PLUS_FORTS': {
        need(2, `${fn}(nombre; calcul; calcul…)`);
        const list = args.slice(1).map((a) => {
          if (a.t !== 'ref' || !this.byId.has(a.id)) throw new Error(`${fn} attend des noms de calculs`);
          const now = this.run(a, shift, e);
          const before = fn === 'ECARTS_FORTS' ? this.run(a, shift - 1, e) : 0;
          return { f: this.byId.get(a.id)!, d: now === null || before === null ? 0 : this.num(now) - this.num(before) };
        });
        const top = list.filter((x) => Math.abs(x.d) >= 1).sort((a, b) => Math.abs(b.d) - Math.abs(a.d)).slice(0, Math.max(1, this.num(arg(0))));
        const lower = (s: string) => (/^[A-ZÉÈÀ]{2}/.test(s) ? s : s.charAt(0).toLowerCase() + s.slice(1));
        return top.map((x) => `${lower(x.f.label)} (${formatResult(x.d, `+${(x.f.format || '€').replace(/^\+/, '')}`)})`).join(', ');
      }
      case 'MOIS': {
        need(1, 'MOIS(mois; décalage)');
        const v = arg(0);
        if (v === null) return null;
        const m = parseMonth(formatResult(v));
        if (!m) {
          e.missing.push(`un mois et son année (reçu « ${formatResult(v)} »)`);
          return null;
        }
        return monthName(shiftMonth(m, args[1] ? Math.round(this.num(arg(1))) : 0));
      }
      case 'DERNIER_MOIS': {
        need(2, 'DERNIER_MOIS("Feuille"; "Colonne de dates")');
        for (const { book, sheet } of this.sheets(str(0), e)) {
          const last = elementsOf(sheet, `${str(1)} (mois)`)?.pop();
          if (!last) continue;
          e.sources.push(`${book.file}, ${sheet.name}, dernier mois de « ${str(1)} »`);
          return last;
        }
        if (this.src.books.length) e.missing.push(`dates dans la colonne « ${str(1)} »`);
        return null;
      }
      case 'INDICATEUR': {
        need(1, 'INDICATEUR("Nombre d\'employés")');
        const label = str(0);
        const y = this.src.balances.get(0)?.year === undefined ? undefined : this.src.balances.get(0)!.year! + shift;
        const s = this.src.indicators?.find((x) => norm(x.name) === norm(label));
        const pts = s?.points.filter((p) => p.year === y) ?? [];
        const known = pts.filter((p) => p.value !== null);
        // Un cumul sur une année incomplète tromperait : il reste manquant
        if (!s || !known.length || (s.total && known.length < 12)) {
          e.missing.push(`${label}${y ? ` ${y}` : ''}${s && known.length ? ` : ${known.length} mois connus sur 12` : ''}`);
          return null;
        }
        const sum = known.reduce((a, p) => a + p.value!, 0);
        e.sources.push(`${s.source}, « ${s.name} » ${y}${s.total ? '' : `, moyenne de ${known.length} mois`}`);
        return s.total ? sum : sum / known.length;
      }
      case 'SECTEUR': {
        need(1, 'SECTEUR("Achats consommés"; "taux" ou "montant")');
        const label = str(0);
        const y = this.src.balances.get(0)?.year === undefined ? undefined : this.src.balances.get(0)!.year! + shift;
        const s = this.src.sector?.find((x) => norm(x.name) === norm(label) && x.year === y);
        const v = s ? (args[1] && /montant|valeur/i.test(str(1)) ? s.value : (s.ratio ?? (args[1] ? null : s.value))) : null;
        if (v === null) {
          e.missing.push(`moyenne du secteur : ${label}`);
          return null;
        }
        e.sources.push(s!.source);
        return v;
      }
      case 'DONNEE': {
        need(1, 'DONNEE("information")');
        const label = str(0);
        const g = this.src.given.find((x) => norm(x.label) === norm(label) && x.shift === shift);
        if (!g) {
          e.missing.push(`${label}${shift ? ` (N${shift})` : ''}`);
          return null;
        }
        e.sources.push(g.source);
        return g.value;
      }
    }
    throw new Error(`fonction ${fn} inconnue`);
  }

  /** Valeur et référence ; sans second argument : l'exercice précédent. */
  private pair(args: Node[], shift: number, e: Evaluated): [number | null, number | null] {
    const a = this.run(args[0], shift, e);
    const b = args[1] ? this.run(args[1], shift, e) : this.run(args[0], shift - 1, e);
    return [a === null || a === '' ? null : this.num(a), b === null || b === '' ? null : this.num(b)];
  }

  private sheets(name: string, e: Evaluated) {
    if (!this.src.books.length) {
      e.missing.push('le fichier Excel');
      return [];
    }
    const l = findSheets(this.src.books, name);
    if (!l.length) e.missing.push(`la feuille « ${name} »`);
    return l;
  }
}

/** Erreurs d'écriture d'un ensemble de calculs (noms inconnus, boucles, syntaxe). */
export function checkFigures(figures: FigureDef[]): Map<string, string> {
  const out = new Map<string, string>();
  const known = new Set([...figures.map((f) => f.id.toLowerCase()), 'annee', 'année', 'exercices', 'vrai', 'faux']);
  const deps = new Map<string, string[]>();
  for (const f of figures) {
    if (!f.formula.trim()) {
      out.set(f.id, 'formule vide');
      continue;
    }
    try {
      const refs = refsOf(parseFormula(f.formula));
      const bad = refs.find((r) => !known.has(r));
      if (bad) out.set(f.id, `calcul « ${bad} » inconnu`);
      deps.set(f.id.toLowerCase(), refs);
    } catch (e) {
      out.set(f.id, e instanceof Error ? e.message : String(e));
    }
    if (f.format && !parseFormat(f.format) && !/^texte$/i.test(f.format)) out.set(f.id, `format « ${f.format} » inconnu`);
  }
  // Boucles : une formule ne peut pas dépendre d'elle-même
  for (const f of figures) {
    const self = f.id.toLowerCase();
    const seen = new Set<string>();
    const todo = [...(deps.get(self) ?? [])];
    while (todo.length) {
      const d = todo.pop()!;
      if (seen.has(d)) continue;
      seen.add(d);
      todo.push(...(deps.get(d) ?? []));
    }
    if (seen.has(self) && !out.has(f.id)) out.set(f.id, 'dépend de lui-même');
  }
  return out;
}

