import { useSyncExternalStore } from 'react';
import type { Attachment } from '../llm/attachments';
import type { SkillFigure } from '../skills/types';
import { Balance, balanceFromSums, balancesOf, byExercise, imbalance } from './balance';
import { Evaluator, formatNumber, Given } from './formula';
import type { Workbook } from './workbook';

/**
 * Données de la conversation en cours, en mémoire du volet seulement : classeurs joints, balances
 * lues par un connecteur, informations données par l'utilisateur. Jamais écrites dans le document.
 */
const workbooks = new Map<string, Workbook>();
export const rememberWorkbook = (attachmentId: string, w: Workbook) => void workbooks.set(attachmentId, w);

let scope = '';
let files: string[] = [];
let read: { company: string; balance: Balance }[] = [];
let given: Given[] = [];
let year: number | undefined;

let version = 0;
const listeners = new Set<() => void>();
const changed = () => {
  version++;
  listeners.forEach((f) => f());
};
export const useDataVersion = () =>
  useSyncExternalStore(
    (f) => {
      listeners.add(f);
      return () => listeners.delete(f);
    },
    () => version
  );

/** Nouvelle conversation : rien de la précédente ne sert à ses calculs. */
export function setDataScope(conversationId: string, attachments: Attachment[]) {
  const ids = attachments.map((a) => a.id).filter((id) => workbooks.has(id));
  if (conversationId === scope && ids.join() === files.join()) return;
  if (conversationId !== scope) {
    read = [];
    given = [];
    year = undefined;
  }
  scope = conversationId;
  files = ids;
  changed();
}

export const sessionBooks = () => files.map((id) => workbooks.get(id)!);
/** Exercice présenté, choisi par l'utilisateur ou le plus récent. */
export function setExercise(y: number | undefined) {
  year = y;
  changed();
}

/** Balances utilisables : celles du dossier lu en dernier, puis celles des classeurs. */
function balances(): Balance[] {
  const last = read[read.length - 1]?.company;
  const own = read.filter((x) => x.company === last).map((x) => x.balance);
  return [...balancesOf(sessionBooks()), ...own];
}
export const exercises = () => [...new Set(balances().flatMap((b) => (b.year ? [b.year] : [])))].sort((a, b) => b - a);

let cached: { version: number; figures: SkillFigure[]; ev: Evaluator } | undefined;
export function dataEvaluator(figures: SkillFigure[] = []): Evaluator {
  if (cached?.version === version && cached.figures === figures) return cached.ev;
  const ev = new Evaluator({ figures, books: sessionBooks(), balances: byExercise(balances(), year), given });
  cached = { version, figures, ev };
  return ev;
}
export const presentedYear = () => dataEvaluator(cached?.figures ?? []).evaluate('annee').value;
export const hasData = () => files.length > 0 || read.length > 0;

/** Points à signaler sur les données : balance déséquilibrée. */
export function dataWarnings(): string[] {
  return balances()
    .map((b) => ({ b, gap: imbalance(b) }))
    .filter((x) => Math.abs(x.gap) >= 1)
    .map(({ b, gap }) => `Balance ${b.year ?? ''} non équilibrée : écart de ${formatNumber(gap, 2)} € (${b.source}).`.replace('  ', ' '));
}

const PARTIAL = /^(class|period_?start|period_?end|date_?start|date_?end|excluded_.*)$/i;

/**
 * Balance reconnue dans la réponse d'un connecteur : gardée pour les calculs, et rendue à l'IA
 * cumulée par compte (au lieu des mouvements mensuels, trop longs).
 */
export function takeConnectorResult(text: string, args: Record<string, unknown>, connector: string): string | undefined {
  if (!text.includes('"sums"')) return undefined;
  let data: unknown;
  try {
    data = JSON.parse(text);
    if (Array.isArray(data) && typeof (data[0] as { text?: unknown })?.text === 'string') data = JSON.parse((data[0] as { text: string }).text);
  } catch {
    return undefined;
  }
  const b = balanceFromSums(data, connector);
  if (!b) return undefined;
  const partial = Object.entries(args).some(([k, v]) => PARTIAL.test(k) && v !== undefined && v !== '');
  const company = String(Object.entries(args).find(([k]) => /company|dossier|societe/i.test(k))?.[1] ?? '');
  if (!partial) {
    read = [...read.filter((x) => x.company !== company || x.balance.year !== b.year), { company, balance: b }];
    changed();
  }
  const gap = imbalance(b);
  const lines = b.accounts.map((a) => `${a.type};${a.account};${a.label.slice(0, 40)};${a.debit.toFixed(2)};${a.credit.toFixed(2)};${(a.debit - a.credit).toFixed(2)}`);
  return `Balance${b.year ? ` ${b.year}` : ''} cumulée par compte (${b.accounts.length} comptes, ${Math.abs(gap) < 1 ? 'équilibrée' : `écart débit − crédit ${gap.toFixed(2)}`})${partial ? ', PARTIELLE (appel filtré) : non utilisée par les calculs' : ', gardée par l\'application pour les calculs'}.\ntype;compte;libellé;débit;crédit;solde\n${lines.join('\n')}`;
}

export function addGiven(list: Given[]) {
  given = [...given.filter((g) => !list.some((x) => x.label.toLowerCase() === g.label.toLowerCase() && x.shift === g.shift)), ...list];
  changed();
}
export const givenValues = () => given;
