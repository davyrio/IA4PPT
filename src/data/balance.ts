import { Cell, colName, norm, numberOf, Sheet, textOf, Workbook } from './workbook';

/** Balance comptable d'un exercice, lue dans un classeur ou dans la réponse d'un connecteur. */
export interface Account {
  account: string;
  label: string;
  /** G général, C client, F fournisseur, E salarié (auxiliaires) */
  type: string;
  debit: number;
  credit: number;
}
export interface Balance {
  /** Année de clôture ; absente quand rien ne l'indique */
  year?: number;
  /** Décalage connu sans année (colonnes « N » et « N-1 ») */
  offset?: number;
  source: string;
  accounts: Account[];
}

const yearIn = (s: string): number | undefined => {
  const all = [...s.matchAll(/(?:^|[^\d])(20[0-4]\d)(?!\d)/g)].map((m) => Number(m[1]));
  return all.length ? Math.max(...all) : undefined;
};

/** Réponse « sums » du connecteur Fulll : mouvements par compte et par mois, cumulés sur l'exercice. */
export function balanceFromSums(data: unknown, source: string): Balance | undefined {
  const sums = (data as { sums?: unknown[] })?.sums;
  if (!Array.isArray(sums) || !sums.length) return undefined;
  let year = 0;
  const by = new Map<string, Account>();
  for (const raw of sums) {
    const x = raw as { account?: unknown; label?: unknown; type?: unknown; period?: unknown; debit?: unknown; credit?: unknown };
    if (x.account === undefined || (x.debit === undefined && x.credit === undefined)) return undefined;
    const y = Number(String(x.period ?? '').slice(-4));
    // L'exercice porte l'année de sa dernière période (clôtures en cours d'année comprises)
    if (y > 1990 && y < 2100) year = Math.max(year, y);
    const type = String(x.type ?? 'G');
    const key = `${type}:${x.account}`;
    let a = by.get(key);
    if (!a) by.set(key, (a = { account: String(x.account), label: String(x.label ?? ''), type, debit: 0, credit: 0 }));
    a.debit += Number(x.debit) || 0;
    a.credit += Number(x.credit) || 0;
  }
  return { year: year || undefined, source, accounts: [...by.values()] };
}

const ACCOUNT = /^(n[°o]?\.? ?(de )?)?(compte|cpte)( (general|comptable))?$|^numero (de )?compte$|^code compte$|^compte n[°o]?$/;

/** Type d'un code de compte lu dans un tableur : les codes numériques sont des comptes généraux. */
const typeOf = (code: string) => (/^\d/.test(code) ? 'G' : /^c/i.test(code) ? 'C' : /^f/i.test(code) ? 'F' : 'E');

interface Columns {
  debit?: number;
  credit?: number;
  solde?: number;
  year?: number;
  offset?: number;
}

/** Balances d'une feuille : colonnes débit/crédit ou solde, pour un ou plusieurs exercices. */
export function balancesOfSheet(sheet: Sheet, file: string): Balance[] {
  for (let h = 0; h < Math.min(sheet.rows.length, 25); h++) {
    const head = sheet.rows[h];
    const acc = head.findIndex((c) => ACCOUNT.test(norm(textOf(c))));
    if (acc < 0) continue;
    const titles = head.map((c: Cell | undefined) => norm(textOf(c)));
    const label = titles.findIndex((t) => /libelle|intitule|designation/.test(t));
    // L'année peut être dans l'en-tête de colonne, juste au-dessus, ou dans le titre
    const above = (c: number) => (h > 0 ? norm(textOf(sheet.rows[h - 1][c])) : '');
    const sets: Columns[] = [];
    const slot = (key: string, make: Columns) => {
      let s = sets.find((x) => `${x.year ?? ''}/${x.offset ?? ''}` === key);
      if (!s) sets.push((s = make));
      return s;
    };
    titles.forEach((t, c) => {
      if (c === acc || c === label) return;
      const full = `${t} ${above(c)}`;
      const year = yearIn(full);
      const rel = /\bn ?- ?(\d)\b/.exec(full);
      const offset = year ? undefined : rel ? -Number(rel[1]) : /\bn\b/.test(full) ? 0 : undefined;
      const s = () => slot(`${year ?? ''}/${offset ?? ''}`, { year, offset });
      const solde = /solde/.test(full);
      if (/debit/.test(t)) {
        const x = s();
        if (x.debit === undefined || solde) x.debit = c;
      } else if (/credit/.test(t)) {
        const x = s();
        if (x.credit === undefined || solde) x.credit = c;
      } else if (/solde|montant|balance/.test(t) || ((year || offset !== undefined) && !/ecart|variation|%/.test(t))) {
        const x = s();
        if (x.solde === undefined) x.solde = c;
      }
    });
    const usable = sets.filter((s) => (s.debit !== undefined && s.credit !== undefined) || s.solde !== undefined);
    if (!usable.length) continue;
    const title = sheet.rows.slice(0, h).flatMap((r) => r.map((c) => textOf(c))).join(' ');
    const fallback = usable.length === 1 ? (yearIn(title) ?? yearIn(sheet.name) ?? yearIn(file)) : undefined;
    const out: Balance[] = [];
    for (const s of usable) {
      const accounts: Account[] = [];
      for (const row of sheet.rows.slice(h + 1)) {
        const code = textOf(row[acc]).replace(/\s/g, '');
        if (!/^(\d{3,}\w*|[a-z]{1,3}[\w-]*\d*)$/i.test(code) || /^total/i.test(code)) continue;
        let debit = s.debit !== undefined && s.credit !== undefined ? (numberOf(row[s.debit]) ?? 0) : 0;
        let credit = s.debit !== undefined && s.credit !== undefined ? (numberOf(row[s.credit]) ?? 0) : 0;
        if (s.debit === undefined || s.credit === undefined) {
          const v = numberOf(row[s.solde!]) ?? 0;
          debit = Math.max(0, v);
          credit = Math.max(0, -v);
        }
        if (!debit && !credit) continue;
        accounts.push({ account: code, label: textOf(row[label]), type: typeOf(code), debit, credit });
      }
      const where = s.debit !== undefined && s.credit !== undefined ? `${colName(s.debit)}:${colName(s.credit)}` : colName(s.solde!);
      if (accounts.length >= 3) out.push({ year: s.year ?? fallback, offset: s.offset, source: `${file}, ${sheet.name}!${where}`, accounts });
    }
    if (out.length) return out;
  }
  return [];
}

export const balancesOf = (books: Workbook[]): Balance[] => books.flatMap((b) => b.sheets.flatMap((s) => balancesOfSheet(s, b.file)));

/** Balances rangées par exercice, du plus récent (0) au plus ancien ; `year` : exercice présenté. */
export function byExercise(list: Balance[], year?: number): Map<number, Balance> {
  const out = new Map<number, Balance>();
  const dated = list.filter((b) => b.year !== undefined);
  const top = year ?? (dated.length ? Math.max(...dated.map((b) => b.year!)) : undefined);
  for (const b of list) {
    const k = b.year !== undefined && top !== undefined ? b.year - top : (b.offset ?? 0);
    // Exercice déjà lu : la dernière lecture fait foi
    if (k <= 0) out.set(k, b);
  }
  return out;
}

/** Écart entre débits et crédits : une balance complète est équilibrée. */
export const imbalance = (b: Balance) => b.accounts.reduce((n, a) => n + a.debit - a.credit, 0);

/**
 * Comptes choisis : « 601 602-605 sauf 6094 », « C: » (tous les clients), « F:401 ». Quand
 * plusieurs préfixes conviennent, le plus long décide (« 4 4198 sauf 41 » garde 4198).
 */
export function selectAccounts(b: Balance, selection: string): Account[] {
  const include: { type: string; prefix: string }[] = [];
  const exclude: typeof include = [];
  let to = include;
  for (const token of selection.split(/[\s,]+/).filter(Boolean)) {
    if (/^sauf$/i.test(token)) {
      to = exclude;
      continue;
    }
    const m = /^(?:([a-z]):)?(\w*?)(?:-(\d+))?$/i.exec(token);
    if (!m) throw new Error(`comptes « ${token} » non compris`);
    const type = (m[1] ?? 'G').toUpperCase();
    if (m[3]) {
      if (m[2].length !== m[3].length || Number(m[3]) < Number(m[2]) || Number(m[3]) - Number(m[2]) > 500) throw new Error(`suite de comptes « ${token} » non comprise`);
      for (let n = Number(m[2]); n <= Number(m[3]); n++) to.push({ type, prefix: String(n) });
    } else to.push({ type, prefix: m[2] });
  }
  const best = (list: typeof include, a: Account) => list.reduce((n, p) => (p.type === a.type && a.account.startsWith(p.prefix) ? Math.max(n, p.prefix.length) : n), -1);
  return b.accounts.filter((a) => {
    const i = best(include, a);
    return i >= 0 && i > best(exclude, a);
  });
}
