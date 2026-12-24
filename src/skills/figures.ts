import { Evaluator, formatResult } from '../data/formula';
import { fillText, Grid, gridText, readGrid, specFromGrid } from '../data/grid';
import { dataEvaluator, dataWarnings, hasData } from '../data/session';
import type { AnySpec } from '../render/specs';
import { readNeeds } from './needs';
import type { SkillDef, SkillOutline, SkillSlide } from './types';

/** Calculs d'un Skill appliqués à sa trame et donnés à l'IA. */

/** Première ligne du contenu posé par le code ; retirée par l'utilisateur, l'IA rédige à sa place. */
export const DATA_MARK = "Données calculées par l'application :";

export const skillEvaluator = (s?: SkillDef) => dataEvaluator(s?.figures);

export const slideGrid = (ev: Evaluator, x: SkillSlide): Grid => readGrid(ev, x.data, x.pattern);

/**
 * Trame prête pour le plan : titres et messages calculés, données posées, diapositives facultatives
 * tranchées par le code quand leur condition est une formule (« =exercices >= 3 »).
 */
export function resolveOutline(s: SkillDef, ev = skillEvaluator(s)): { outline: SkillOutline; dropped: string[] } {
  const dropped: string[] = [];
  const text = (t: string) => fillText(ev, t, true).text;
  const slides = (x: SkillSlide): SkillSlide[] => {
    const title = text(x.title);
    let { required, condition, content } = x;
    if (!required && condition.trim().startsWith('=')) {
      const c = ev.evaluate(condition.trim().slice(1));
      if (c.value !== true && !(typeof c.value === 'number' && c.value)) {
        dropped.push(title);
        return [];
      }
      required = true;
      condition = '';
    }
    if (x.data) {
      const g = slideGrid(ev, x);
      if (g.values) {
        content = `${DATA_MARK}\n${gridText(g)}${x.content ? `\nIntention : ${text(x.content)}` : ''}`;
        if (!required && !condition) required = true;
      } else if (!required && !condition) {
        dropped.push(title);
        return [];
      } else if (g.missing.length) content = `${text(x.content)}\n[à compléter : ${g.missing.slice(0, 4).join(', ')}]`.trim();
    } else content = text(content);
    // Phrase imposée dont une valeur manque : l'IA rédige avec ce qui est connu
    const m = fillText(ev, x.message, true);
    return [{ ...x, title, required, condition, content, message: m.missing.length || (/\{[^}]*\}/.test(m.text) && m.text !== x.message) ? '' : m.text }];
  };
  const sections = s.outline.sections.map((p) => ({ ...p, title: text(p.title), slides: p.slides.flatMap(slides) })).filter((p) => p.slides.length);
  // Valeur manquante : la couverture est laissée à l'IA
  const cover = (t?: string) => (t && !fillText(ev, t, true).missing.length ? text(t) : '');
  return { outline: { ...s.outline, title: cover(s.outline.title), subtitle: cover(s.outline.subtitle), sections }, dropped };
}

/** Contenu de la diapositive entièrement posé par le code, quand son modèle et ses données le permettent. */
export function dataSpec(s: SkillDef | undefined, x: SkillSlide | undefined, pattern: string, content: string): AnySpec | undefined {
  if (!s || !x?.data || !content.startsWith(DATA_MARK)) return undefined;
  return specFromGrid(pattern, slideGrid(skillEvaluator(s), { ...x, pattern }));
}

/**
 * Ce que le Skill attend encore des connecteurs, rappelé à l'IA après chaque balance lue : exercices,
 * indicateurs sociaux, moyennes du secteur. Un modèle rapide s'arrête volontiers à la première balance.
 */
export function stillToRead(s: SkillDef | undefined): string {
  if (!s) return '';
  const ev = skillEvaluator(s);
  // Données déclarées dans le Skill, avec leur contrôle : la liste de l'administrateur fait foi
  const declared = s.inputs.filter((i) => i.kind === 'connector' && i.check.trim());
  if (declared.length) {
    const left = readNeeds(s, { ev, files: [], uses: [], connectors: [] }).filter((n) => !n.ok && declared.includes(n.input));
    return left.length ? toRead(left.map((n) => `${n.input.label}${n.input.hint ? ` (${n.input.hint})` : ''}`)) : figuresText(s);
  }
  const texts = [...s.figures.map((f) => f.formula), ...s.outline.sections.flatMap((p) => p.slides.map((x) => `${x.data}\n${x.condition}`))].join('\n');
  const named = (fn: string) => [...new Set([...texts.matchAll(new RegExp(`${fn}\\(\\s*"([^"]+)"`, 'gi'))].map((m) => m[1]))];
  const known = (fn: string, x: string) => ev.evaluate(`${fn}("${x}")`).value !== null || ev.evaluate(`${fn}("${x}")`, -1).value !== null;
  const depth = 1 + Math.max(0, ...[...texts.matchAll(/\[\s*-(\d+)/g)].map((m) => Number(m[1])));
  const out: string[] = [];
  if (ev.exercises < depth) out.push(`les balances des exercices précédents (${ev.exercises} lu${ev.exercises > 1 ? 's' : ''}, le Skill en présente ${depth}), si elles existent`);
  const social = named('INDICATEUR').filter((x) => !known('INDICATEUR', x));
  if (social.length) out.push(`les indicateurs ${social.map((x) => `« ${x} »`).join(', ')}, mois par mois sur deux ans`);
  const sector = named('SECTEUR');
  if (sector.length && !sector.some((x) => known('SECTEUR', x))) out.push("les moyennes du secteur d'activité");
  return out.length ? toRead(out) : figuresText(s);
}

function toRead(out: string[]): string {
  return `\n\nÀ lire encore avec ce connecteur, avant de répondre ou de déclencher le plan (paramètres dans les annexes du Skill) : ${out.join(' ; ')}. Un refus du connecteur ne bloque pas la suite. Les calculs du Skill sont faits par l'application sur ces lectures : ne les refais pas.`;
}

/** Tableau des calculs donné à l'IA pour ses commentaires. */
export function figuresText(s: SkillDef | undefined): string {
  if (!s?.figures.length || !hasData()) return '';
  const ev = skillEvaluator(s);
  const n = Math.max(1, Math.min(5, ev.exercises));
  const years = Array.from({ length: n }, (_, i) => formatResult(ev.evaluate('annee', -i).value));
  const lines: string[] = [];
  const missing: string[] = [];
  for (const f of s.figures) {
    const r = ev.value(f.id);
    if (r.error || r.value === null) {
      missing.push(f.label || f.id);
      continue;
    }
    lines.push(`${f.id} | ${f.label} | ${years.map((_, i) => formatResult(ev.value(f.id, -i).value, f.format)).join(' | ')}`);
  }
  if (!lines.length) return '';
  return `\n\n<calculs>\nCalculés par l'application, seuls chiffres à citer (à reprendre exactement, sans les recalculer) :\nnom | libellé | ${years.join(' | ')}\n${lines.join('\n')}${missing.length ? `\nNon calculables, à ne pas inventer : ${missing.join(', ')}` : ''}${dataWarnings().map((w) => `\nContrôle : ${w}`).join('')}\n</calculs>`;
}
