import assert from 'node:assert/strict';
import test from 'node:test';
import { aggregate, lookup, parseCriterion, parseNumber, readCsv, isoDate } from '../src/data/workbook';
import { balancesOf, byExercise, balanceFromSums, imbalance, selectAccounts } from '../src/data/balance';
import { checkFigures, Evaluator, FigureDef, formatResult } from '../src/data/formula';
import { readGrid, specFromGrid } from '../src/data/grid';
import { dataEvaluator, setDataScope, takeConnectorResult } from '../src/data/session';
import { unsourced } from '../src/data/verify';

const nb = (s: string) => s.replace(/\u00a0/g, ' ');

const csv = `Compte;Libellé;Débit 2025;Crédit 2025;Solde 2024
101000;Capital;;10 000,00;-10000
411000;Clients;5 000,00;;4000
512000;Banque;17 000,00;;8000
607000;Achats;8 000,00;;6000
609700;RRR obtenus;;500,00;0
641000;Salaires;20 000,00;1 000,00;22000
707000;Ventes;;38 500,00;-30000
TOTAL;;50 000,00;50 000,00;0`;

const fig = (id: string, formula: string, format = '€', label = id): FigureDef => ({ id, label, formula, format });
const ev = (figures: FigureDef[] = [], given: { label: string; shift: number; value: number | string; source: string }[] = []) => {
  const books = [readCsv(csv, 'balance.csv')];
  return new Evaluator({ figures, books, balances: byExercise(balancesOf(books)), given });
};

test('nombres français, dates et critères', () => {
  assert.equal(parseNumber('1 234,50 €'), 1234.5);
  assert.equal(parseNumber('(120)'), -120);
  assert.equal(parseNumber('1.234.567,8'), 1234567.8);
  assert.equal(parseNumber('REF-12'), null);
  assert.equal(isoDate(46174), '2026-06-01');
});

test('balance : exercices séparés, totaux ignorés, équilibre', () => {
  const b = byExercise(balancesOf([readCsv(csv, 'balance.csv')]));
  assert.deepEqual([...b.keys()].sort(), [-1, 0]);
  assert.equal(b.get(0)!.year, 2025);
  assert.equal(b.get(0)!.accounts.length, 7);
  assert.equal(imbalance(b.get(0)!), 0);
  assert.equal(imbalance(b.get(-1)!), 0);
});

test('choix des comptes : plages, exclusions, préfixe le plus long', () => {
  const b = byExercise(balancesOf([readCsv(csv, 'balance.csv')])).get(0)!;
  const pick = (s: string) => selectAccounts(b, s).map((a) => a.account);
  assert.deepEqual(pick('60 sauf 6097'), ['607000']);
  assert.deepEqual(pick('606-608'), ['607000']);
  assert.deepEqual(pick('6 sauf 60 6097'), ['641000']);
  assert.throws(() => pick('60;x'));
});

test('calculs : exercice précédent, provenance, manque jamais transformé en zéro', () => {
  const e = ev([fig('ca', '-SOLDE("70")'), fig('achats', 'SOLDE("60")'), fig('marge', 'ca - achats'), fig('taux', 'marge / ca', '%'), fig('vide', 'ca[-5]'), fig('div', 'ca / 0')]);
  assert.equal(e.value('ca').value, 38500);
  assert.equal(e.value('marge', -1).value, 24000);
  assert.equal(nb(formatResult(e.evaluate('EVOL(ca)').value, '+%')), '+28,33 %');
  assert.equal(nb(e.evaluate('TENDANCE(ca)').value as string), 'progresse de 28,33 % (+8 500 €)');
  assert.match(e.value('ca').sources[0], /balance 2025, comptes 70/);
  assert.equal(e.value('vide').value, null);
  assert.ok(e.value('vide').missing.length);
  assert.equal(e.value('div').value, null);
  assert.equal(e.evaluate('SI(ca > 1000; "oui"; "non")').value, 'oui');
  assert.equal(e.evaluate('DONNEE("Effectif")').value, null);
});

test('formules fausses signalées', () => {
  const bad = checkFigures([fig('a', 'b + 1'), fig('b', 'a'), fig('c', 'inconnu * 2'), fig('d', 'SOLDE("70"'), fig('e', 'process(1)'), fig('f', '1 + 1')]);
  assert.deepEqual([...bad.keys()].sort(), ['a', 'b', 'c', 'd', 'e']);
});

test('somme avec critères, regroupement, lignes de total écartées', () => {
  const b = readCsv('Service;Mois;Coût\nA;2026-06;10\nB;2026-06;5,5\nA;2026-07;20\nTotal;;35,5', 'x.csv');
  const s = b.sheets[0];
  const r = aggregate(s, 'somme', 'cout', [], ['Service'])!;
  assert.equal(r.total, 35.5);
  assert.equal(r.skippedTotals, 1);
  assert.deepEqual(r.groups.map((g) => [g.key[0], g.value]), [['A', 30], ['B', 5.5]]);
  assert.equal(aggregate(s, 'somme', 'Coût', [parseCriterion('Service', '<>A')])!.total, 5.5);
  assert.equal(aggregate(s, 'nombre', 'Coût', [parseCriterion('Coût', '>=10')])!.total, 2);
  assert.equal(aggregate(s, 'somme', 'Inconnue'), undefined);
  assert.equal(lookup(s, 'B', 'Coût')!.at, 'x!C3');
});

test('grille posée par le code : tableau, graphique, ligne facultative, phrase incomplète', () => {
  const e = ev([fig('ca', '-SOLDE("70")', '€', "Chiffre d'affaires"), fig('sub', '-SOLDE("74")')]);
  const g = readGrid(e, 'Poste | {annee} | {annee[-1]} | Évol.\nCA | {ca} | {ca[-1]} | {EVOL(ca):+%1}\n? Subventions | {sub} | {sub[-1]} |\n> Le CA {TENDANCE(ca)}.\n> Effectif : {DONNEE("Effectif")}.', 'table');
  const t = specFromGrid('table', g)!.spec as { headers: string[]; rows: string[][]; takeaway: string };
  assert.deepEqual(t.headers, ['Poste', '2025', '2024', 'Évol.']);
  assert.deepEqual(t.rows.map((r) => r.map(nb)), [['CA', '38 500 €', '30 000 €', '+28,3 %']]);
  assert.match(t.takeaway, /^Le CA progresse/);
  assert.deepEqual(g.missing, ['Effectif']);
  const c = specFromGrid('chart', readGrid(e, 'Colonnes | CA\n{annee[-4..0]} | {ca[-4..0]:k€}', 'chart'))!.spec as { categories: string[]; series: { values: number[] }[]; unit: string };
  assert.deepEqual([c.categories, c.series[0].values, c.unit], [['2024', '2025'], [30, 38.5], 'k€']);
});

test('réponse de connecteur cumulée par compte', () => {
  const b = balanceFromSums({ sums: [{ account: '707', type: 'G', period: '01/2025', debit: 0, credit: 5 }, { account: '707', type: 'G', period: '02/2025', debit: 1, credit: 7 }] }, 'x')!;
  assert.deepEqual([b.year, b.accounts[0].debit, b.accounts[0].credit], [2025, 1, 12]);
});

test('balances de connecteur : appel filtré écarté, dossiers jamais mélangés', () => {
  const sums = (y: number, v: number) => JSON.stringify({ sums: [{ account: '707', type: 'G', period: `12/${y}`, debit: 0, credit: v }] });
  const figures = [fig('ca', '-SOLDE("70")')];
  setDataScope('c1', []);
  takeConnectorResult(sums(2025, 100), { companyId: 1, exercice: '2025' }, 'Fulll');
  takeConnectorResult(sums(2024, 80), { companyId: 1, exercice: '2024' }, 'Fulll');
  assert.match(takeConnectorResult(sums(2025, 7), { companyId: 1, class: '707' }, 'Fulll')!, /PARTIELLE/);
  assert.deepEqual([dataEvaluator(figures).value('ca').value, dataEvaluator(figures).value('ca', -1).value], [100, 80]);
  // Autre dossier : sa balance N ne se compare pas au N-1 du précédent
  takeConnectorResult(sums(2025, 500), { companyId: 2, exercice: '2025' }, 'Fulll');
  assert.deepEqual([dataEvaluator(figures).value('ca').value, dataEvaluator(figures).value('ca', -1).value], [500, null]);
  setDataScope('c2', []);
  assert.equal(dataEvaluator(figures).value('ca').value, null);
});

test('chiffres sans origine repérés, arrondis et unités admis', () => {
  const src = 'CA 1 015 951 €, marge 68,62 %, coût 57246.19';
  assert.deepEqual(unsourced('CA de 1 016 k€, 68,6 % de marge, 57 246 € en 2025, 3 axes', src), []);
  assert.deepEqual(unsourced('Hausse de 42 % et 12 500 €', src).map(nb), ['42 %', '12 500 €']);
});
