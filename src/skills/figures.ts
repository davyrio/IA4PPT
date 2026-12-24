import { Evaluator, formatResult } from '../data/formula';
import { fillText, Grid, gridText, readGrid, specFromGrid } from '../data/grid';
import { dataEvaluator, dataWarnings, hasData } from '../data/session';
import type { AnySpec } from '../render/specs';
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
    return [{ ...x, title, required, condition, content, message: /\{[^}]*\}/.test(m.text) && m.text !== x.message ? '' : m.text }];
  };
  const sections = s.outline.sections.map((p) => ({ ...p, title: text(p.title), slides: p.slides.flatMap(slides) })).filter((p) => p.slides.length);
  return { outline: { ...s.outline, sections }, dropped };
}

/** Contenu de la diapositive entièrement posé par le code, quand son modèle et ses données le permettent. */
export function dataSpec(s: SkillDef | undefined, x: SkillSlide | undefined, pattern: string, content: string): AnySpec | undefined {
  if (!s || !x?.data || !content.startsWith(DATA_MARK)) return undefined;
  return specFromGrid(pattern, slideGrid(skillEvaluator(s), { ...x, pattern }));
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
