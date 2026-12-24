import type { ToolCall, ToolSpec } from '../llm/client';
import { ConnectorToolkit, keepResult, ToolUse } from '../connectors/tools';
import type { SkillDef, SkillFigure } from '../skills/types';
import { formatNumber, formatResult, givenOf, parseFormula } from './formula';
import { lettersLine, rowsText, searchText } from './overview';
import { figuresText } from '../skills/figures';
import { addGiven, dataEvaluator, sessionBooks } from './session';
import { hasNumber } from './verify';
import { aggregate, Aggregate, colIndex, findSheets, norm, parseCriterion, parseNumber } from './workbook';

const MAX_OUT = 30_000;

export const FORMULA_HELP = `Formules (comme dans Excel, séparateur « ; », textes entre guillemets) :
- SOLDE("70") : solde débit − crédit des comptes commençant par 70 (un produit est négatif : écrire -SOLDE("70")). Plusieurs comptes : "601 602 604-608 sauf 6094". Auxiliaires : "C:" clients, "F:" fournisseurs. DEBIT, CREDIT, DEBITEURS, CREDITEURS sur le même principe.
- SOMME("Feuille";"Colonne";"Critère";"valeur"…), MOYENNE, NB, MIN, MAX : critères "juin 2026", ">=100", "<>Total", "*partie*". Feuille "*" : la première qui a ces colonnes, à préférer quand le nom du fichier ou de la feuille peut changer.
- VALEUR("Feuille";"libellé de ligne";"libellé de colonne"), CELLULE("Feuille";"B5").
- MOIS("septembre 2026";-1) : mois décalé (« août 2026 »), utilisable comme critère sur une colonne de dates. DERNIER_MOIS("*";"Date") : mois le plus récent du fichier.
- INDICATEUR("Nombre d'employés") : indicateur social lu mois par mois par un connecteur (moyenne pour un effectif, cumul pour des heures ou des entrées ; manquant si l'année est incomplète). SECTEUR("Achats consommés") : part moyenne du chiffre d'affaires dans l'échantillon du secteur ; SECTEUR("…";"montant") : montant moyen ; SECTEUR("Échantillon") : nombre d'entreprises.
- + - * / ( ) & = <> < > <= >=, SI, ET, OU, ABS, ARRONDI, EXISTE, ZERO, EVOL(a;b) variation relative, TENDANCE(a;b) phrase.
- calcul[-1] : même calcul sur l'exercice précédent ; annee : exercice présenté. L'outil « calculer » donne chaque formule pour tous les exercices lus : une seule formule suffit, sans la répéter par année.`;

/** Valeur donnée en texte : nombre, pourcentage, sinon le texte. */
export const givenValue = (raw: string): number | string => {
  const n = parseNumber(raw);
  return n === null ? raw : raw.includes('%') ? n / 100 : n;
};

/** Informations que les calculs du Skill attendent de l'utilisateur. */
export function wantedInfo(figures: SkillFigure[], texts: string[] = []): string[] {
  const out = new Set<string>();
  for (const f of figures) {
    try {
      givenOf(parseFormula(f.formula)).forEach((x) => out.add(x));
    } catch {
      // Formule fausse : signalée dans l'administration
    }
  }
  for (const t of texts) for (const m of t.matchAll(/DONNEE\(\s*"([^"]+)"/gi)) out.add(m[1]);
  return [...out];
}

/** Information facultative : le calcul qui l'emploie a déjà sa valeur par un connecteur (indicateurs, secteur). */
function alreadyRead(figures: SkillFigure[], label: string): boolean {
  const uses = figures.filter((f) => /INDICATEUR\(|SECTEUR\(/i.test(f.formula) && norm(f.formula).includes(norm(`DONNEE("${label}")`)));
  if (!uses.length) return false;
  const ev = dataEvaluator(figures);
  return uses.every((f) => ev.value(f.id).value !== null);
}

const str = { type: 'string' };
const obj = (properties: Record<string, unknown>, required: string[]) => ({ type: 'object', properties, required, additionalProperties: false });

/**
 * Outils de lecture et de calcul exécutés dans le volet : l'IA demande, le code lit et calcule sur
 * toutes les lignes. `source` : textes où une information donnée par l'utilisateur doit se trouver.
 */
export function dataToolkit(opts: { figures: SkillFigure[]; wanted: string[]; calc: boolean; source?: () => string }): ConnectorToolkit | null {
  opts = { ...opts, wanted: opts.wanted.filter((x) => !alreadyRead(opts.figures, x)) };
  const books = sessionBooks();
  const specs: ToolSpec[] = [];
  if (books.length)
    specs.push(
      { name: 'excel_agreger', description: "Calcule sur TOUTES les lignes d'une feuille Excel jointe : somme, moyenne, nombre, min, max ou valeurs distinctes d'une colonne, avec filtres et regroupements. À utiliser pour tout total ou classement.", parameters: obj({ feuille: str, operation: { type: 'string', enum: ['somme', 'moyenne', 'nombre', 'min', 'max', 'distincts'] }, colonne: { type: 'string', description: 'Titre de la colonne calculée' }, filtres: { type: 'array', items: obj({ colonne: str, critere: { type: 'string', description: '« juin 2026 », « >=100 », « <>Total », « *partie* »' } }, ['colonne', 'critere']) }, par: { type: 'array', items: str, description: 'Colonnes de regroupement (2 au plus) ; « Date (mois) » regroupe par mois' }, tri: { type: 'string', enum: ['valeur', 'origine'] }, limite: { type: 'integer' } }, ['feuille', 'operation', 'colonne']) },
      { name: 'excel_lire', description: "Lit une plage d'une feuille Excel jointe, avec les numéros de ligne.", parameters: obj({ feuille: str, plage: { type: 'string', description: 'Par exemple A1:H60 (300 lignes au plus)' } }, ['feuille', 'plage']) },
      { name: 'excel_chercher', description: 'Cherche un texte dans les feuilles Excel jointes et renvoie les lignes trouvées.', parameters: obj({ texte: str, feuille: str }, ['texte']) }
    );
  if (opts.calc || books.length)
    specs.push({ name: 'calculer', description: "Calcule des formules sur les données (balance comptable, classeurs, calculs du Skill) : écarts, pourcentages, ratios, totaux. Ne fais jamais ces calculs toi-même.", parameters: obj({ formules: { type: 'array', items: obj({ nom: str, formule: str, format: { type: 'string', enum: ['€', 'k€', 'M€', '%', '+%', 'pt', 'j', 'nb', 'nb2'] } }, ['nom', 'formule']) } }, ['formules']) });
  if (opts.wanted.length)
    specs.push({ name: 'renseigner', description: "Enregistre pour les calculs les informations que l'utilisateur a données ou qu'un connecteur a renvoyées. Jamais une estimation.", parameters: obj({ informations: { type: 'array', items: obj({ information: { type: 'string', enum: opts.wanted }, valeur: { type: 'string', description: 'Un pourcentage s\'écrit « 35 % »' }, exercice: { type: 'integer', description: '0 : exercice présenté ; -1 : précédent' } }, ['information', 'valeur', 'exercice']) } }, ['informations']) });
  if (!specs.length) return null;

  const TITLES: Record<string, string> = { excel_agreger: 'Calcul sur le classeur', excel_lire: 'Lecture de cellules', excel_chercher: 'Recherche', calculer: 'Calcul', renseigner: 'Informations retenues' };
  const names = new Set(specs.map((s) => s.name));
  const prompt = `## Données et calculs
Les chiffres sont lus et calculés par l'application, jamais par toi : ni addition, ni pourcentage, ni écart de tête. Utilise les outils ${[...names].join(', ')}, en regroupant les demandes. Un résultat « manquant » reste manquant : écris « [à compléter : …] », ne l'estime pas.${opts.wanted.length ? `\nInformations attendues de l'utilisateur pour les calculs : ${opts.wanted.join(' ; ')}. Si la conversation en donne une, enregistre-la avec « renseigner » avant toute réponse et avant le plan : les calculs en dépendent.` : ''}
${specs.some((s) => s.name === 'calculer') ? FORMULA_HELP : ''}`;

  const run = (name: string, a: Record<string, unknown>): string => {
    const text = (k: string) => String(a[k] ?? '').trim();
    if (name === 'calculer') {
      const ev = dataEvaluator(opts.figures);
      const list = Array.isArray(a.formules) ? (a.formules as { nom?: string; formule?: string; format?: string }[]) : [];
      return list
        .slice(0, 60)
        .map((f) => {
          const at = (shift: number) => ev.evaluate(String(f.formule ?? ''), shift);
          const show = (x: ReturnType<typeof at>) =>
            x.error ? `ERREUR, ${x.error}` : x.value === null ? `manquant (${x.missing.join(' ; ') || 'division par zéro'})` : formatResult(x.value, f.format ?? (typeof x.value === 'number' ? 'nb2' : ''));
          const r = at(0);
          // Balance lue sur plusieurs exercices : chaque exercice avec son année, pour ne jamais prendre l'un pour l'autre
          const n = r.error || typeof r.value !== 'number' ? 1 : Math.min(5, ev.exercises);
          const value = n > 1 ? Array.from({ length: n }, (_, i) => `${formatResult(ev.evaluate('annee', -i).value)} : ${show(at(-i))}`).join(' ; ') : show(r);
          return `${f.nom ?? f.formule} = ${value}${r.sources.length ? `   [${r.sources.slice(0, 3).join(' ; ')}]` : ''}`;
        })
        .join('\n');
    }
    if (name === 'renseigner') {
      const list = Array.isArray(a.informations) ? (a.informations as { information?: string; valeur?: unknown; exercice?: number }[]) : [];
      const src = opts.source?.() ?? '';
      const done = list
        .map((x) => {
          const label = opts.wanted.find((w) => norm(w) === norm(x.information));
          if (!label) return `« ${x.information} » : information inconnue`;
          if (alreadyRead(opts.figures, label) && !Number(x.exercice)) return `« ${label} » : déjà lu par le connecteur et utilisé par les calculs, rien à enregistrer ni à confirmer`;
          const raw = String(x.valeur ?? '').trim();
          const n = parseNumber(raw);
          if (!raw || (n !== null ? !hasNumber(src, n) : !norm(src).includes(norm(raw)))) return `« ${label} » : ${raw || 'valeur vide'} refusé, introuvable dans la conversation et les données`;
          addGiven([{ label, shift: Math.min(0, Math.round(Number(x.exercice) || 0)), value: givenValue(raw), source: "information donnée dans la conversation" }]);
          return `« ${label} » : ${raw} retenu`;
        })
        .join('\n');
      const now = figuresText({ figures: opts.figures } as SkillDef);
      return now ? `${done}\n\nCalculs mis à jour, ils remplacent ceux donnés plus haut :${now}` : done;
    }
    const found = findSheets(sessionBooks(), text('feuille'));
    if (!found.length) return `Erreur : feuille « ${text('feuille')} » introuvable. Feuilles : ${sessionBooks().flatMap((b) => b.sheets.map((s) => s.name)).join(', ')}.`;
    if (name === 'excel_chercher') return searchText(found, text('texte'));
    const { sheet } = found[0];
    if (name === 'excel_lire') {
      const m = /^\$?([a-z]{1,3})\$?(\d+)(?::\$?([a-z]{1,3})\$?(\d+))?$/i.exec(text('plage'));
      if (!m) return 'Erreur : plage attendue sous la forme A1:H60.';
      const [c0, r0] = [colIndex(m[1]), Number(m[2]) - 1];
      const [c1, r1] = m[3] ? [Math.min(colIndex(m[3]), sheet.cols - 1), Math.min(Number(m[4]) - 1, r0 + 299)] : [c0, r0];
      return `${sheet.name}\n${lettersLine(c0, Math.max(c0, c1))}\n${rowsText(sheet, r0, r1, c0, c1) || '(plage vide)'}`;
    }
    const filters = (Array.isArray(a.filtres) ? (a.filtres as { colonne?: string; critere?: unknown }[]) : []).map((f) => parseCriterion(String(f.colonne ?? ''), String(f.critere ?? '')));
    const by = (Array.isArray(a.par) ? a.par.map(String) : []).slice(0, 2);
    const op = text('operation') as Aggregate;
    for (const { sheet: s } of found) {
      const r = aggregate(s, op, text('colonne'), filters, by);
      if (!r) continue;
      const groups = a.tri === 'origine' ? r.groups : [...r.groups].sort((x, y) => (y.value ?? 0) - (x.value ?? 0));
      const max = Math.min(300, Math.max(1, Number(a.limite) || 100));
      const n = (v: number | null) => (v === null ? 'aucune valeur' : formatNumber(v, 2));
      const rest = op === 'somme' && groups.length > max ? groups.slice(max).reduce((k, g) => k + (g.value ?? 0), 0) : undefined;
      return [
        `${op} de « ${text('colonne')} » (${r.source}${filters.length ? `, ${filters.map((f) => `${f.column} ${f.op} ${f.value}`).join(', ')}` : ''}) = ${n(r.total)} sur ${r.count} lignes`,
        ...groups.slice(0, max).map((g) => `${g.key.join(' | ')} = ${n(g.value)}${op === 'somme' && r.total ? ` (${formatNumber(((g.value ?? 0) / r.total) * 100, 1)} %)` : ''}, ${g.count} ligne${g.count > 1 ? 's' : ''}`),
        rest !== undefined ? `Autres (${groups.length - max} groupes) = ${n(rest)}` : '',
        r.skippedTotals ? `Lignes de total écartées : ${r.skippedTotals}` : '',
        r.notNumbers ? `Cellules non numériques ignorées : ${r.notNumbers}` : '',
      ]
        .filter(Boolean)
        .join('\n');
    }
    return `Erreur : colonne introuvable dans « ${sheet.name} » (${[text('colonne'), ...filters.map((f) => f.column), ...by].join(', ')}). Lis d'abord les en-têtes avec excel_lire.`;
  };

  const describe = (call: ToolCall): ToolUse => ({ id: call.id, connector: 'donnees', connectorName: call.name.startsWith('excel') ? 'Excel' : 'Calculs', tool: call.name, title: TITLES[call.name], args: call.args, status: 'running' });
  return {
    specs,
    prompt,
    describe,
    run: async (call) => {
      const t = performance.now();
      const use = describe(call);
      let output: string;
      try {
        output = names.has(call.name) ? run(call.name, call.args) : `Erreur : outil « ${call.name} » inconnu.`;
      } catch (e) {
        output = `Erreur : ${e instanceof Error ? e.message : String(e)}`;
      }
      const truncated = output.length > MAX_OUT;
      if (truncated) output = `${output.slice(0, MAX_OUT)}\n…(tronqué : affine la demande)`;
      keepResult(call.id, output);
      const error = output.startsWith('Erreur') ? output : undefined;
      return { use: { ...use, status: error ? 'error' : 'done', ms: Math.round(performance.now() - t), truncated, ...(error ? { error: error.slice(0, 200) } : {}) }, output };
    },
  };
}

/** Outils des connecteurs et du volet réunis. */
export function mergeToolkits(...kits: (ConnectorToolkit | null)[]): ConnectorToolkit | null {
  const list = kits.filter((k): k is ConnectorToolkit => !!k);
  if (list.length < 2) return list[0] ?? null;
  const owner = (name: string) => list.find((k) => k.specs.some((s) => s.name === name)) ?? list[0];
  return {
    specs: list.flatMap((k) => k.specs),
    prompt: list.map((k) => k.prompt).filter(Boolean).join('\n\n'),
    describe: (c) => owner(c.name).describe(c),
    run: (c, signal) => owner(c.name).run(c, signal),
  };
}
