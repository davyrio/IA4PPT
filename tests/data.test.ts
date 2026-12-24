import assert from 'node:assert/strict';
import test from 'node:test';
import { aggregate, lookup, parseCriterion, parseNumber, readCsv, isoDate } from '../src/data/workbook';
import { balancesOf, byExercise, balanceFromSums, imbalance, selectAccounts } from '../src/data/balance';
import { checkFigures, Evaluator, FigureDef, formatResult } from '../src/data/formula';
import { fillText, readGrid, specFromGrid } from '../src/data/grid';
import { dataEvaluator, setDataScope, takeConnectorResult } from '../src/data/session';
import { unsourced } from '../src/data/verify';
import { findLeaks } from '../src/skills/sensitive';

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

test('mois : lecture, décalage, dernier mois du fichier', () => {
  const book = readCsv('Date;Service;Coût\n05/11/2025;A;10\n20/12/2025;A;20\n03/01/2026;A;30\n04/01/2026;B;5', 'export.csv');
  const ev = new Evaluator({ figures: [fig('mois', 'DERNIER_MOIS("*";"Date")', 'texte'), fig('prec', 'MOIS(mois;-1)', 'texte')], books: [book], balances: new Map(), given: [] });
  assert.deepEqual([ev.value('mois').value, ev.value('prec').value], ['janvier 2026', 'décembre 2025']);
  for (const x of ['déc. 2025', '2025-12', '12/2025', '31/12/2025', 'Décembre 2025']) assert.equal(ev.evaluate(`MOIS("${x}")`).value, 'décembre 2025');
  assert.equal(ev.evaluate('MOIS("jui 2025")').value, null);
  assert.equal(ev.evaluate('SOMME("*";"Coût";"Date";prec)').value, 20);
  // Critère inconnu : valeur manquante, jamais une somme sur tout
  assert.equal(ev.evaluate('SOMME("*";"Coût";"Service";DONNEE("Service"))').value, null);
});

test('lignes répétées : les plus fortes, « Autres », vides et mois', () => {
  const book = readCsv('Date;Service;Coût\n05/08/2026;A;100\n05/09/2026;A;300\n05/09/2026;B;900\n06/09/2026;C;50\n07/09/2026;D;25,4\n08/09/2026;;7\n05/08/2026;E;12', 'export.csv');
  const ev = new Evaluator({ figures: [fig('mois', 'DERNIER_MOIS("*";"Date")', 'texte')], books: [book], balances: new Map(), given: [] });
  const c = (m: string) => `SOMME("*";"Coût";"Service";element;"Date";${m})`;
  const g = readGrid(ev, `Service | {mois} | Écart | Taux\n~ Service ; 2 | {${c('mois')}:€} | {${c('mois')} - ${c('MOIS(mois;-1)')}:+€} | {${c('mois')} / 1000:%}\n= Total | {SOMME("*";"Coût";"Date";mois):€} | |`, 'table');
  assert.deepEqual(g.errors, []);
  assert.deepEqual(g.rows.map((r) => r.map((x) => nb(x.text))), [
    ['Service', 'septembre 2026', 'Écart', 'Taux'],
    ['B', '900 €', '+900 €', '90 %'],
    ['A', '300 €', '+200 €', '30 %'],
    ['Autres (4)', '82 €', '+70 €', ''],
    ['Total', '1 282 €', '', ''],
  ]);
  assert.deepEqual(g.strong, [4]);
  const m = readGrid(ev, 'Colonnes | Coût\n~ Date (mois) | {SOMME("*";"Coût";"Date";element):€}', 'chart');
  assert.deepEqual(m.rows.slice(1).map((r) => [r[0].text, r[1].n]), [['août 2026', 112], ['septembre 2026', 1282.4]]);
  assert.deepEqual(readGrid(ev, '~ Date (mois) ; 12 ; MOIS(mois;-1) | {SOMME("*";"Coût";"Date";element):€}', 'chart').rows.map((r) => r[0].text), ['août 2026']);
  assert.equal(readGrid(ev, '~ Agence | {SOMME("*";"Coût";"Agence";element)}', 'table').rows.length, 0);
  assert.match(readGrid(ev, 'x | {element}', 'table').errors[0], /inconnu/);
});

test('CSV : dates françaises, ISO et américaines ; mois en texte', () => {
  const day = (csv: string) => readCsv(csv, 'x.csv').sheets[0].rows[1][0];
  assert.deepEqual([day('D;V\n05/11/2025;1'), day('D;V\n2025-11-05 10:30;1'), day('D,V\n11/05/2025,1\n11/25/2025,2')].map((c) => [c!.kind, isoDate(c!.v as number)]), Array(3).fill(['date', '2025-11-05']));
  assert.equal(day('D;V\n31/02/2025;1')!.kind, undefined);
  const s = readCsv('Mois;V\nsept. 2026;4\n2026-09;5\noct. 2026;9', 'x.csv').sheets[0];
  assert.equal(aggregate(s, 'somme', 'V', [parseCriterion('Mois', 'septembre 2026')])!.total, 9);
});

test('contrôle avant publication : données de client repérées, règles générales admises', () => {
  const base = { mode: 'fixed' as const, name: 'Suivi des coûts', description: '', instructions: 'Comparer au mois précédent. Exemple : « juin 2026 ». Seuil 10 %.', references: [], inputs: [], connectors: [], outline: { agenda: true, closing: true, extra: true, sections: [] }, figures: [fig('ca', '-SOLDE("707000 708")')] };
  assert.deepEqual(findLeaks(base, 'Coût total 29 875 € ; compte 707000', ['Valmirande SAS']), []);
  const bad = findLeaks({ ...base, instructions: 'Pour Valmirande SAS, 29 875 €, contact a.b@exemple.fr, SIREN 123 456 789.' }, 'Coût total 29 875 €', ['Valmirande SAS']);
  assert.deepEqual(bad.map((l) => nb(l.text)).sort(), ['123 456 789', '29 875 €', 'Valmirande SAS', 'a.b@exemple.fr']);
});

test('effectifs et secteur lus par connecteur : année incomplète et petit échantillon écartés', () => {
  const months = (y: number, v: (m: number) => number | null) => Array.from({ length: 12 }, (_, i) => ({ x: `${y}-${String(i + 1).padStart(2, '0')}-01T00:00:00.000Z`, y: v(i + 1) }));
  const atom = (name: string, computationType: string, values: unknown[]) => ({ atomDefinition: { name, computationType }, values });
  const dsn = JSON.stringify({ data: { valuesByDataType: [atom("Nombre d'employés", 'LAST', [...months(2024, (m) => (m < 6 ? null : 4)), ...months(2025, (m) => (m < 7 ? 4 : 6))]), atom('Heures', 'SUM', [...months(2024, (m) => (m < 6 ? null : 10)), ...months(2025, () => 10)])] } });
  const bench = (quality: string) => JSON.stringify({ data: { multiSourcesBenchmark: { accounting: { info: { sampleSize: 36.2, sampleQuality: quality }, items: [{ name: 'Achats', values: [{ date: '2025-01-01', benchmarkValue: 1000, benchmarkRatio: 0.33 }] }] } } } });
  setDataScope('c3', []);
  const sums = (y: number) => JSON.stringify({ sums: [{ account: '707', type: 'G', period: `12/${y}`, debit: 0, credit: 5 }] });
  takeConnectorResult(sums(2025), { companyId: 1 }, 'Fulll');
  takeConnectorResult(dsn, { companyId: 1 }, 'Fulll');
  assert.match(takeConnectorResult(bench('INSUFFICIENT'), { companyId: 1 }, 'Fulll')!, /insuffisant/);
  assert.equal(dataEvaluator([]).evaluate('SECTEUR("Achats")').value, null);
  takeConnectorResult(bench('GOOD'), { companyId: 1 }, 'Fulll');
  const v = (f: string) => dataEvaluator([]).evaluate(f).value;
  assert.deepEqual([v('INDICATEUR("Nombre d\'employés")'), v('INDICATEUR("Heures")'), v('INDICATEUR("Heures")[-1]')], [5, 120, null]);
  assert.deepEqual([v('SECTEUR("Achats")'), v('SECTEUR("Achats";"montant")'), v('SECTEUR("Échantillon")')], [0.33, 1000, 36]);
  // Un autre dossier ne reprend pas ces valeurs
  takeConnectorResult(sums(2025), { companyId: 2 }, 'Fulll');
  assert.equal(dataEvaluator([]).evaluate('SECTEUR("Achats")').value, null);
});

test('grille : groupes de lignes, écart, tuiles et bilan empilé', () => {
  const e = ev([fig('ca', '-SOLDE("70")', '€')]);
  const g = readGrid(e, '| {annee} | {annee[-1]}\nCA | {ca} | {ca[-1]}\n--- Charges\n? Vide | {ca - ca} |\n---\n= Total | {ca} | {ca[-1]}', 'table');
  const t = specFromGrid('table', g)!.spec as { rows: string[][]; breaks: unknown; strong: number[] };
  assert.deepEqual([t.rows.length, t.breaks, t.strong], [2, [{ at: 1, title: '' }], [1]]);
  const s = specFromGrid('gap', readGrid(e, '| {annee} | {annee[-1]} | Écart | Évolution\nCA | {ca} | {ca[-1]} | {ca - ca[-1]:+€} | {EVOL(ca):+%1}\n* 12 % | Rappel\n---\n{annee[-2..0]} | {ca[-2..0]:k€}', 'gap'))!.spec as { compared: string[]; rows: { gap: string }[]; series: { label: string; value: number }[]; unit: string; reminders: unknown[] };
  assert.deepEqual([s.compared, nb(s.rows[0].gap), s.series, s.unit, s.reminders.length], [['2025', '2024'], '+8 500 €', [{ label: '2024', value: 30 }, { label: '2025', value: 38.5 }], 'k€', 1]);
  const k = specFromGrid('tiles', readGrid(e, '= {ca} | CA | |\n{ca} | Part | | {ca[-1] / ca:%1}', 'tiles'))!.spec as { lead: number; tiles: { ring: number }[] };
  assert.deepEqual([k.lead, k.tiles.map((x) => x.ring)], [1, [-1, 77.9]]);
  type Stack = { scale: string; groups: { label: string; stacks: { title: string; parts: { label: string; family: string }[] }[] }[] };
  const two = specFromGrid('stack', readGrid(e, 'Emplois | {annee} | {annee[-1]}\n[Fixe] A | {ca} | {ca[-1]}\n= Total | {ca} | {ca[-1]}\n--- Ressources\nP | {ca} | {ca[-1]}\nN | {ca - ca} | {ca[-1]}', 'stack'))!.spec as Stack;
  assert.deepEqual(two.groups.map((y) => y.stacks.map((x) => [x.title, x.parts.length])), [[['Emplois', 1], ['Ressources', 1]], [['Emplois', 1], ['Ressources', 2]]]);
  assert.deepEqual([two.scale, two.groups[0].stacks[0].parts[0].label, two.groups[0].stacks[0].parts[0].family], ['value', 'A', 'Fixe']);
  // Sans finance : trois sites, base 100 ; une part négative ou inconnue ne donne pas de fausse composition
  const sites = specFromGrid('stack', readGrid(e, 'Heures (100 %) | Lyon | Nantes | Lille\nConseil | {120} | {80} | {60}\nSupport | {30} | {90} | {SECTEUR("x")}', 'stack'))!.spec as Stack;
  assert.deepEqual([sites.scale, sites.groups.map((x) => x.label), sites.groups[0].stacks.length], ['percent', ['Lyon', 'Nantes'], 1]);
  assert.equal(specFromGrid('stack', readGrid(e, 'X | A\nU | {10}\nV | {-5}', 'stack')), undefined);
});

test('grille : colonne sans valeur retirée, phrase à valeur manquante reconnue', () => {
  const e = ev([fig('ca', '-SOLDE("70")', '€')]);
  const t = specFromGrid('table', readGrid(e, '| {annee} | Secteur\nCA | {ca} | {SECTEUR("Achats")}\nCA bis | {ca} |', 'table'))!.spec as { headers: string[]; rows: string[][] };
  assert.deepEqual([t.headers, t.rows[0].length], [['', '2025'], 2]);
  assert.equal(fillText(e, 'Secteur {SECTEUR("Achats")}.', true).missing.length > 0, true);
  // Emplacement laissé à l'IA : ce n'est pas une valeur manquante
  assert.deepEqual(fillText(e, '{nom de la société}', true).missing, []);
});
