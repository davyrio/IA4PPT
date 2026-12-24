import { useMemo, useState } from 'react';
import { AlertTriangle, Calculator, X } from 'lucide-react';
import { useStore } from '../state/store';
import { dataWarnings, exercises, hasData, setExercise, useDataVersion } from '../data/session';
import { formatResult } from '../data/formula';
import { skillEvaluator } from '../skills/figures';
import type { SkillDef } from '../skills/types';

/** Calculs du Skill : combien sont faits, et leur détail (valeur, origine, ce qui manque). */
export default function FiguresPanel({ def }: { def: SkillDef }) {
  const { busy } = useStore();
  const [open, setOpen] = useState(false);
  const version = useDataVersion();
  const view = useMemo(() => {
    void version;
    if (!hasData()) return null;
    const ev = skillEvaluator(def);
    const before = ev.hasShift(-1);
    const rows = def.figures.map((f) => ({ f, now: ev.value(f.id), prev: before ? ev.value(f.id, -1) : undefined }));
    return { rows, year: formatResult(ev.evaluate('annee').value), prevYear: before ? formatResult(ev.evaluate('annee', -1).value) : '', years: exercises(), warnings: dataWarnings(), done: rows.filter((r) => r.now.value !== null).length };
  }, [def, version]);
  if (!def.figures.length || !view) return null;
  const known = view.rows.filter((r) => r.now.value !== null);
  const missing = view.rows.filter((r) => r.now.value === null);
  return (
    <>
      <button className="mt-1 flex w-full items-center gap-1.5 text-left text-ink-600 hover:text-ink-900 dark:text-ink-300 dark:hover:text-white" onClick={() => setOpen(true)}>
        <Calculator className="h-3 w-3 shrink-0 text-ink-400" />
        <span className="underline decoration-ink-300 underline-offset-2">
          {view.done} calcul{view.done > 1 ? 's' : ''} sur {view.rows.length}
        </span>
        {view.years.length > 0 && <span className="text-ink-400">exercice {view.year}</span>}
        {view.warnings.length > 0 && <AlertTriangle className="h-3 w-3 shrink-0 text-amber-600" />}
      </button>
      {open && (
        <div className="fixed inset-0 z-50 flex flex-col bg-white text-[12px] dark:bg-ink-900" role="dialog" aria-label="Calculs du Skill" onKeyDown={(e) => e.key === 'Escape' && setOpen(false)}>
          <div className="flex items-center gap-2 border-b border-ink-100 px-3 py-2.5 dark:border-ink-800">
            <p className="min-w-0 flex-1 truncate text-[13px] font-semibold">Calculs</p>
            {view.years.length > 1 && (
              <label className="flex items-center gap-1.5 text-ink-500">
                Exercice
                <select className="field w-auto py-0.5 text-[12px]" value={view.year} disabled={busy} onChange={(e) => setExercise(Number(e.target.value))}>
                  {view.years.map((y) => (
                    <option key={y}>{y}</option>
                  ))}
                </select>
              </label>
            )}
            <button className="rounded p-1 text-ink-400 hover:text-ink-700 dark:hover:text-ink-100" autoFocus onClick={() => setOpen(false)} aria-label="Fermer" title="Fermer">
              <X className="h-4 w-4" />
            </button>
          </div>
          <div className="min-h-0 flex-1 space-y-3 overflow-y-auto px-3 py-2.5">
            {view.warnings.map((w) => (
              <p key={w} className="flex gap-1.5 text-amber-800 dark:text-amber-200">
                <AlertTriangle className="mt-0.5 h-3 w-3 shrink-0" /> {w}
              </p>
            ))}
            {known.length > 0 && (
              <table className="w-full tabular-nums">
                {view.prevYear && (
                  <thead className="text-ink-400">
                    <tr>
                      <th />
                      <th className="pb-1 text-right font-normal">{view.year}</th>
                      <th className="pb-1 text-right font-normal">{view.prevYear}</th>
                    </tr>
                  </thead>
                )}
                <tbody className="divide-y divide-ink-100 dark:divide-ink-800">
                  {known.map(({ f, now, prev }) => (
                    <tr key={f.id} title={[f.formula, ...now.sources].join('\n')}>
                      <td className="py-1 pr-2">
                        {f.label || f.id}
                        <span className="line-clamp-1 text-[10.5px] text-ink-400">{now.sources[0]}</span>
                      </td>
                      <td className="whitespace-nowrap py-1 text-right font-medium">{formatResult(now.value, f.format)}</td>
                      {view.prevYear && <td className="whitespace-nowrap py-1 pl-2 text-right text-ink-500">{formatResult(prev?.value ?? null, f.format)}</td>}
                    </tr>
                  ))}
                </tbody>
              </table>
            )}
            {missing.length > 0 && (
              <div>
                <p className="mb-1 font-medium">Non calculés</p>
                <ul className="space-y-0.5 text-ink-500">
                  {missing.map(({ f, now }) => (
                    <li key={f.id}>
                      {f.label || f.id} : {now.error ?? (now.missing.length ? `il manque ${now.missing.slice(0, 2).join(', ')}` : 'division par zéro')}
                    </li>
                  ))}
                </ul>
              </div>
            )}
          </div>
        </div>
      )}
    </>
  );
}
