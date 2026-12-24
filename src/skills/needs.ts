import type { Evaluator } from '../data/formula';
import type { ToolUse } from '../connectors/tools';
import { matchInputs } from './client';
import type { SkillContent, SkillInput } from './types';

/**
 * Données attendues par un Skill : ce qui est là, ce qui manque, ce que l'utilisateur peut donner à
 * la place et les diapositives touchées. Décidé par le code : l'IA ne juge pas si une donnée est lue.
 */

/** État d'un connecteur utile au Skill. */
export interface NeedConnector {
  id: string;
  name: string;
  /** Connecté et activé pour cet utilisateur */
  usable: boolean;
}

export interface NeedContext {
  ev: Evaluator;
  files: string[];
  uses: ToolUse[];
  /** null : liste non lue, on ne conclut pas à une absence de droit */
  connectors: NeedConnector[] | null;
  /** Autres Skills dont celui-ci dépend */
  skills?: { id: string; name: string; available: boolean }[];
  /** Nom d'un connecteur que l'utilisateur n'a pas */
  nameOf?: (id: string) => string;
}

export interface Need {
  input: SkillInput;
  ok: boolean;
  /** Connecteur non connecté ou désactivé */
  offline?: NeedConnector;
  /** Nom du connecteur ou du Skill qui n'est pas ouvert à cet utilisateur */
  absent?: string;
  /** Informations (DONNEE) que l'utilisateur peut saisir pour la remplacer */
  ask: string[];
  /** Titres des diapositives qui en dépendent */
  slides: string[];
}

const fold = (s: string) => s.normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().trim();

/** Sources de données citées dans une formule. */
function sourcesIn(formula: string): Set<string> {
  const out = new Set<string>();
  for (const m of formula.matchAll(/\b(DONNEE|INDICATEUR)\(\s*"([^"]+)"/gi)) out.add(`${m[1].toUpperCase()}:${fold(m[2])}`);
  if (/\bSECTEUR\(/i.test(formula)) out.add('SECTEUR');
  if (/\b(SOLDE|DEBIT|CREDIT|DEBITEURS|CREDITEURS)\(|\bexercices\b/i.test(formula)) out.add('BALANCE');
  if (/\b(SOMME|MOYENNE|NB|MIN|MAX|VALEUR|CELLULE|DERNIER_MOIS)\(\s*"/i.test(formula)) out.add('CLASSEUR');
  return out;
}

const refsIn = (formula: string, ids: Set<string>) => [...formula.replace(/"[^"]*"/g, '').matchAll(/[a-z_]\w*/gi)].map((m) => m[0].toLowerCase()).filter((x) => ids.has(x));
const meets = (a: Set<string>, b: Set<string>) => [...a].some((x) => b.has(x));

/** Sources qu'une donnée attendue apporte : selon son contrôle, sinon selon sa nature. */
function sourcesOf(i: SkillInput): Set<string> {
  const own = sourcesIn(i.check);
  if (own.size) return own;
  if (i.kind === 'text') return new Set([`DONNEE:${fold(i.label)}`]);
  if (i.kind === 'file') return new Set(/balance|compta/i.test(i.label) ? ['BALANCE', 'CLASSEUR'] : ['CLASSEUR']);
  return own;
}

/** Diapositives qui emploient une donnée, directement ou par les calculs qui en dépendent. */
export function slidesUsing(s: Pick<SkillContent, 'figures' | 'outline'>, i: SkillInput): string[] {
  const wanted = sourcesOf(i);
  if (!wanted.size) return [];
  const ids = new Set(s.figures.map((f) => f.id.toLowerCase()));
  const hit = new Set(s.figures.filter((f) => meets(sourcesIn(f.formula), wanted)).map((f) => f.id.toLowerCase()));
  for (let before = -1; before !== hit.size; ) {
    before = hit.size;
    for (const f of s.figures) if (refsIn(f.formula, ids).some((r) => hit.has(r))) hit.add(f.id.toLowerCase());
  }
  return s.outline.sections
    .flatMap((p) => p.slides)
    .filter((x) => {
      const code = [...`${x.data}\n${x.title}\n${x.message}`.matchAll(/\{([^{}]*)\}/g)].map((m) => m[1]).concat(x.condition.trim().startsWith('=') ? x.condition : '');
      return code.some((c) => meets(sourcesIn(c), wanted) || refsIn(c, ids).some((r) => hit.has(r)));
    })
    .map((x) => x.title);
}

/** Informations saisies qui remplacent une donnée : celles des calculs prévoyant les deux origines. */
export function replacements(s: Pick<SkillContent, 'figures'>, i: SkillInput): string[] {
  const wanted = sourcesOf(i);
  const out = new Set<string>(i.kind === 'text' ? [i.label] : []);
  if (i.kind !== 'text' && !wanted.has('BALANCE') && !wanted.has('CLASSEUR'))
    for (const f of s.figures) if (meets(sourcesIn(f.formula), wanted)) for (const m of f.formula.matchAll(/DONNEE\(\s*"([^"]+)"/gi)) out.add(m[1]);
  return [...out];
}

export function readNeeds(s: SkillContent, c: NeedContext): Need[] {
  const value = (f: string) => {
    const v = c.ev.evaluate(f).value;
    return v !== null && v !== false && v !== '';
  };
  const asked = new Set(s.figures.flatMap((f) => [...sourcesIn(f.formula)]).concat(s.outline.sections.flatMap((p) => p.slides.flatMap((x) => [...sourcesIn(x.data)]))));
  const needs = matchInputs(s.inputs, c.files).map(({ input: i, file }): Need => {
    const connector = i.kind === 'connector' ? c.connectors?.find((x) => x.id === i.connector) : undefined;
    const other = i.kind === 'skill' ? c.skills?.find((x) => x.id === i.skill) : undefined;
    const absent = i.kind === 'connector' && c.connectors && !connector ? (c.nameOf?.(i.connector) ?? i.connector) : i.kind === 'skill' && !other?.available ? (other?.name ?? i.label) : undefined;
    const ask = replacements(s, i);
    let ok: boolean;
    if (i.kind === 'skill') ok = !!other?.available;
    else if (i.check.trim()) ok = value(i.check) || (i.kind === 'connector' && ask.length > 0 && ask.every((l) => value(`DONNEE("${l}")`)));
    else if (i.kind === 'file') ok = !!file;
    // Information sans calcul : l'IA la demande et la lit dans la conversation, le code ne peut pas en juger
    else if (i.kind === 'text') ok = !asked.has(`DONNEE:${fold(i.label)}`) || value(`DONNEE("${i.label}")`);
    else ok = c.uses.some((u) => u.connector === i.connector && u.status === 'done');
    return { input: i, ok, ...(connector && !connector.usable ? { offline: connector } : {}), ...(!ok && absent ? { absent } : {}), ask, slides: ok ? [] : slidesUsing(s, i) };
  });
  // Information qui remplace une lecture : inutile si la lecture a répondu, sinon déjà proposée avec elle
  const covered = (n: Need) => n.input.kind === 'text' && needs.some((x) => x.input.kind !== 'text' && x.ask.includes(n.input.label) && (x.ok || x.input.missing !== 'skip'));
  return needs.map((n) => (!n.ok && covered(n) ? { ...n, ok: true, slides: [] } : n));
}

/** Ce qui arrête la création tant que l'utilisateur n'a pas choisi (« Continuer sans » retenu dans `waived`). */
export const blocking = (needs: Need[], waived: string[] = []) => needs.filter((n) => !n.ok && (n.input.missing === 'stop' || (n.input.missing === 'ask' && !waived.includes(n.input.id))));

/** Données absentes, pour les notes du plan et les consignes de rédaction. */
export const missingText = (needs: Need[]) => needs.filter((n) => !n.ok).map((n) => n.input.label).join(', ');

/** Échecs de connecteur que rien n'a rattrapé ensuite (même outil appelé avec succès). */
export const lastingErrors = (uses: ToolUse[]) => uses.filter((u, i) => u.status === 'error' && !uses.slice(i + 1).some((x) => x.connector === u.connector && x.tool === u.tool && x.status === 'done'));
