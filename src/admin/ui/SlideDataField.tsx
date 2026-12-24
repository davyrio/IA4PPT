import { useMemo } from 'react';
import { DATA_PATTERNS, readGrid, specFromGrid } from '../../data/grid';
import { checkFigures } from '../../data/formula';
import type { SkillFigure, SkillSlide } from '../../skills/types';
import { Field } from './kit';
import { Trial, trialEvaluator } from '../../skills/trial';

/** Lignes de données d'une diapositive de la trame, avec leur aperçu sur le classeur d'essai. */
export default function SlideDataField({ slide, figures, trial, onChange }: { slide: SkillSlide; figures: SkillFigure[]; trial: Trial; onChange: (v: string) => void }) {
  const grid = useMemo(() => {
    if (!slide.data.trim()) return null;
    const bad = checkFigures(figures);
    return readGrid(trialEvaluator(figures.filter((f) => !bad.has(f.id)), trial), slide.data, slide.pattern);
  }, [slide.data, slide.pattern, figures, trial]);
  const usable = (DATA_PATTERNS as readonly string[]).includes(slide.pattern);
  return (
    <Field
      label="Données posées par l'application"
      hint="Une ligne par rangée, cellules séparées par « | », calculs entre accolades : « Marge | {marge} | {marge[-1]} | {EVOL(marge):+%} ». La première ligne donne les titres d'un tableau ou d'un graphique. « ? » devant une ligne : omise si tout est à zéro ; « = » : ligne de total. « --- Titre » : nouveau groupe de lignes. « > » : phrase de conclusion."
    >
      <textarea className="field min-h-24 whitespace-pre font-mono text-[12px]" spellCheck={false} value={slide.data} onChange={(e) => onChange(e.target.value)} />
      {slide.data.trim() && !usable && <p className="mt-1 text-[12px] text-amber-700 dark:text-amber-400">Avec ce modèle, l'IA rédige à partir des données. Tableau, comparaison, graphique, chiffres clés et cartes sont remplis directement.</p>}
      {grid?.errors.map((e) => (
        <p key={e} className="mt-1 text-[12px] text-brand-700 dark:text-brand-100">{e}</p>
      ))}
      {trial.book && grid && !grid.errors.length && (
        <div className="mt-2 overflow-x-auto rounded-lg border border-ink-200 dark:border-ink-700">
          <table className="w-full text-[12px] tabular-nums">
            <tbody className="divide-y divide-ink-100 dark:divide-ink-800">
              {[...grid.rows, ...grid.highlights].map((r, i) => (
                <tr key={i}>
                  {r.map((c, k) => (
                    <td key={k} className={`px-2 py-1 ${k ? 'text-right' : ''} ${c.missing ? 'text-amber-700 dark:text-amber-400' : ''}`}>
                      {c.text}
                    </td>
                  ))}
                </tr>
              ))}
            </tbody>
          </table>
          {grid.takeaway && <p className="border-t border-ink-100 px-2 py-1 text-[12px] text-ink-500 dark:border-ink-800">{grid.takeaway}</p>}
          {usable && !specFromGrid(slide.pattern, grid) && <p className="px-2 py-1 text-[12px] text-amber-700 dark:text-amber-400">Trop peu de valeurs avec ce classeur : la diapositive serait rédigée par l'IA, ou à compléter.</p>}
        </div>
      )}
    </Field>
  );
}
