import { balancesOf, imbalance } from './balance';
import { formatNumber } from './formula';
import { Cell, colName, isoDate, norm, numberOf, Sheet, textOf, Workbook } from './workbook';

/** Au-delà, l'IA reçoit un aperçu et interroge le classeur avec ses outils. */
const FULL_CELLS = 5000;
const FULL_CHARS = 60_000;
const SHEET_CELLS = 900;

const count = (s: Sheet) => s.rows.reduce((n, r) => n + r.reduce((k, c) => k + (c ? 1 : 0), 0), 0);
const short = (s: string, n = 80) => (s.length > n ? `${s.slice(0, n - 1)}…` : s).replace(/\s+/g, ' ');

/** Lignes d'une feuille avec leur numéro, colonnes vides de fin retirées. */
export function rowsText(s: Sheet, from = 0, to = s.rows.length - 1, c0 = 0, c1 = s.cols - 1, cellMax = 160): string {
  const out: string[] = [];
  for (let r = from; r <= Math.min(to, s.rows.length - 1); r++) {
    const cells: string[] = [];
    for (let c = c0; c <= c1; c++) cells.push(short(textOf(s.rows[r][c]), cellMax));
    while (cells.length && !cells[cells.length - 1]) cells.pop();
    if (cells.length) out.push(`${r + 1} | ${cells.join(' | ')}`);
  }
  return out.join('\n');
}
export const lettersLine = (c0: number, c1: number) => `ligne | ${Array.from({ length: c1 - c0 + 1 }, (_, i) => colName(c0 + i)).join(' | ')}`;

/** Ligne d'en-tête probable : la première presque aussi remplie que les suivantes, en texte. */
export function headerRow(s: Sheet): number {
  const text = (r: (Cell | undefined)[]) => r.filter((c) => typeof c?.v === 'string').length;
  const top = s.rows.slice(0, 30).map(text);
  const max = Math.max(0, ...top);
  return Math.max(0, top.findIndex((n) => n >= Math.max(2, max * 0.7)));
}

function columnLine(s: Sheet, header: number, c: number): string {
  const title = short(textOf(s.rows[header][c]), 60) || '(sans titre)';
  let nums = 0;
  let dates = 0;
  let texts = 0;
  let min = Infinity;
  let max = -Infinity;
  const seen = new Map<string, number>();
  for (let r = header + 1; r < s.rows.length; r++) {
    const x = s.rows[r][c];
    if (!x || x.v === null) continue;
    const n = typeof x.v === 'number' ? numberOf(x) : null;
    if (n !== null) {
      if (x.kind === 'date') dates++;
      else nums++;
      min = Math.min(min, n);
      max = Math.max(max, n);
    } else {
      texts++;
      if (seen.size < 400) seen.set(textOf(x), (seen.get(textOf(x)) ?? 0) + 1);
    }
  }
  const head = `- ${colName(c)} « ${title} »`;
  if (!nums && !dates && !texts) return `${head} : vide`;
  if (dates >= nums && dates >= texts) return `${head} : dates, du ${isoDate(min)} au ${isoDate(max)}`;
  if (nums >= texts) return `${head} : nombres, de ${formatNumber(min, 2)} à ${formatNumber(max, 2)}${texts ? ` (${texts} textes)` : ''}`;
  const common = [...seen].sort((a, b) => b[1] - a[1]).slice(0, 12).map(([v]) => short(v, 40));
  return `${head} : texte, ${seen.size >= 400 ? '400 valeurs ou plus' : `${seen.size} valeur${seen.size > 1 ? 's' : ''}`} : ${common.join(' ; ')}${seen.size > 12 ? ' ; …' : ''}`;
}

/** Ce que l'IA voit d'un classeur joint : tout s'il est court, sinon sa structure. */
export function workbookText(w: Workbook): string {
  const total = w.sheets.reduce((n, s) => n + count(s), 0);
  const notes = [...w.warnings];
  for (const b of balancesOf([w])) {
    const gap = imbalance(b);
    notes.push(`Balance comptable reconnue (${b.source.split(', ').pop()})${b.year ? `, exercice ${b.year}` : ''} : ${b.accounts.length} comptes, ${Math.abs(gap) < 1 ? 'équilibrée' : `écart débit − crédit de ${formatNumber(gap, 2)}`}.`);
  }
  const tail = notes.length ? `\n\nRemarques :\n${notes.map((x) => `- ${x}`).join('\n')}` : '';
  const head = (s: Sheet) => `--- Feuille « ${s.name} »${s.hidden ? ' (masquée)' : ''} : ${s.rows.length} lignes, ${s.cols} colonnes ---`;
  if (total <= FULL_CELLS) {
    const all = w.sheets.map((s) => `${head(s)}\n${s.cols ? `${lettersLine(0, s.cols - 1)}\n${rowsText(s)}` : '(vide)'}`).join('\n\n');
    if (all.length <= FULL_CHARS) return all + tail;
  }
  const parts = w.sheets.map((s) => {
    const n = count(s);
    if (!n) return `${head(s)}\n(vide)`;
    if (n <= SHEET_CELLS) return `${head(s)}\n${lettersLine(0, s.cols - 1)}\n${rowsText(s, 0, s.rows.length - 1, 0, s.cols - 1, 80)}`;
    const h = headerRow(s);
    const cols = Array.from({ length: Math.min(s.cols, 40) }, (_, c) => c).filter((c) => s.rows[h][c] || s.rows.slice(h + 1, h + 50).some((r) => r[c]));
    return `${head(s)}\nEn-têtes en ligne ${h + 1}. Colonnes :\n${cols.map((c) => columnLine(s, h, c)).join('\n')}\nPremières lignes :\n${lettersLine(0, s.cols - 1)}\n${rowsText(s, 0, h + 4, 0, s.cols - 1, 40)}\n…`;
  });
  return `APERÇU SEULEMENT (classeur volumineux) : toutes les lignes sont dans l'application, à interroger avec les outils excel_*. N'additionne pas les lignes de cet aperçu.\n\n${parts.join('\n\n')}${tail}`;
}

/** Recherche d'un texte dans les feuilles. */
export function searchText(sheets: { sheet: Sheet }[], text: string, max = 40): string {
  const w = norm(text);
  const out: string[] = [];
  let more = 0;
  for (const { sheet } of sheets) {
    sheet.rows.forEach((row, r) => {
      const c = row.findIndex((x) => x && norm(textOf(x)).includes(w));
      if (c < 0) return;
      if (out.length >= max) more++;
      else out.push(`${sheet.name}!${colName(c)}${r + 1} → ${rowsText(sheet, r, r, 0, sheet.cols - 1, 60)}`);
    });
  }
  return out.length ? out.join('\n') + (more ? `\n… et ${more} autres lignes` : '') : `Aucune cellule ne contient « ${text} ».`;
}
