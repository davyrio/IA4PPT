import { useMemo, useRef, useState } from 'react';
import { Calculator, FileSpreadsheet, Plus } from 'lucide-react';
import { checkFigures, formatResult } from '../../data/formula';
import { wantedInfo } from '../../data/tools';
import { balancesOf } from '../../data/balance';
import { Trial, trialEvaluator } from '../../skills/trial';
import type { SkillContent, SkillFigure } from '../../skills/types';
import { Card, Empty, Notice } from './kit';
import { useAdmin } from './hooks';
import { Remove, SetDraft } from './SkillParts';

const FORMATS: [string, string][] = [
  ['€', '1 234 €'],
  ['k€', '1,2 k€'],
  ['M€', '1,23 M€'],
  ['%', '12,5 %'],
  ['j', 'jours'],
  ['nb', '1 234'],
  ['nb2', '1 234,56'],
  ['texte', 'texte'],
];

const EXAMPLES: [string, string][] = [
  ['-SOLDE("70")', "Chiffre d'affaires : comptes 70, produit donc créditeur"],
  ['SOLDE("60 sauf 6094")', 'Comptes 60, sauf 6094'],
  ['marge / ca', "Autres calculs, par leur nom"],
  ['(ca - ca[-1]) / ABS(ca[-1])', "[-1] : exercice précédent. Plus court : EVOL(ca)"],
  ['SOMME("Data"; "Coût"; "Mois"; "juin 2026")', "Colonne d'une feuille Excel, avec critères"],
  ['VALEUR("Synthèse"; "Total"; "2026")', 'Croisement d\'une ligne et d\'une colonne'],
  ['CELLULE("Synthèse"; "B12")', 'Une cellule précise'],
  ['MOIS(DONNEE("Mois à présenter"); -1)', 'Mois précédent celui que donne l\'utilisateur'],
  ['DERNIER_MOIS("*"; "Date")', 'Mois le plus récent ; « * » : la feuille qui a cette colonne'],
  ['DONNEE("Effectif moyen")', "Information demandée à l'utilisateur"],
];

/** Calculs déclarés du Skill, vérifiés pendant la saisie et essayés sur un classeur. */
export default function FiguresTab({ draft, setDraft, trial, setTrial }: { draft: SkillContent; setDraft: SetDraft; trial: Trial; setTrial: (t: Trial) => void }) {
  const { notify } = useAdmin();
  const input = useRef<HTMLInputElement>(null);
  const [help, setHelp] = useState(false);
  const errors = useMemo(() => checkFigures(draft.figures), [draft.figures]);
  const ev = useMemo(() => trialEvaluator(draft.figures, trial), [draft.figures, trial]);
  const set = (i: number, v: Partial<SkillFigure>) => setDraft((d) => ({ ...d, figures: d.figures.map((f, k) => (k === i ? { ...f, ...v } : f)) }));
  const add = () => setDraft((d) => ({ ...d, figures: [...d.figures, { id: `calcul_${d.figures.length + 1}`, label: '', formula: '', format: '€' }] }));
  const load = async (file?: File) => {
    if (!file) return;
    try {
      const [{ default: JSZip }, w] = await Promise.all([import('jszip'), import('../../data/workbook')]);
      const book = /\.csv$/i.test(file.name) ? w.readCsv(w.decodeText(new Uint8Array(await file.arrayBuffer())), file.name) : await w.readWorkbook(await JSZip.loadAsync(file), file.name);
      setTrial({ ...trial, book });
    } catch {
      notify('Classeur illisible : un fichier .xlsx ou .csv est attendu.', 'error');
    }
  };
  const { book } = trial;
  const balances = book ? balancesOf([book]) : [];
  const wanted = useMemo(() => wantedInfo(draft.figures, draft.outline.sections.flatMap((s) => s.slides.map((x) => `${x.data}\n${x.message}`))), [draft.figures, draft.outline]);
  return (
    <>
      <Card
        title="Essayer sur un classeur"
        description="Le fichier reste dans votre navigateur : il n'est ni envoyé, ni gardé."
        actions={
          <button className="btn-secondary px-3 py-1.5 text-[13px]" onClick={() => input.current?.click()}>
            <FileSpreadsheet className="h-3.5 w-3.5" /> {book ? 'Changer de fichier' : 'Choisir un fichier'}
          </button>
        }
      >
        <input ref={input} type="file" accept=".xlsx,.xlsm,.csv" className="hidden" onChange={(e) => { void load(e.target.files?.[0]); e.target.value = ''; }} />
        <p className="text-[13px] text-ink-500">
          {book
            ? `${book.file} : ${book.sheets.map((s) => s.name).join(', ')}.${balances.length ? ` Balance reconnue : ${balances.map((b) => b.year ?? (b.offset ? `N${b.offset}` : 'N')).join(', ')}.` : ''}`
            : 'Avec un classeur ou une balance, chaque calcul montre son résultat.'}
        </p>
        {wanted.length > 0 && (
          <div className="mt-4 grid gap-3 sm:grid-cols-2 lg:grid-cols-3">
            {wanted.map((w) => (
              <label key={w} className="block text-[12.5px] text-ink-600 dark:text-ink-300">
                {w}
                <input className="field mt-1 text-[13px]" placeholder="Valeur d'essai" value={trial.given[w] ?? ''} onChange={(e) => setTrial({ ...trial, given: { ...trial.given, [w]: e.target.value } })} />
              </label>
            ))}
          </div>
        )}
      </Card>
      <Card
        padded={false}
        title="Calculs"
        description="Faits par l'application, jamais par l'IA. Une donnée absente reste « à compléter »."
        actions={
          <>
            <button className="px-2 text-[13px] text-ink-500 underline underline-offset-2" onClick={() => setHelp(!help)} aria-expanded={help}>
              Écrire une formule
            </button>
            <button className="btn-secondary px-3 py-1.5 text-[13px]" onClick={add}>
              <Plus className="h-3.5 w-3.5" /> Ajouter
            </button>
          </>
        }
      >
        {help && (
          <dl className="grid gap-x-6 gap-y-1.5 border-b border-ink-100 bg-ink-50/50 px-5 py-4 text-[12.5px] md:grid-cols-[auto_1fr] dark:border-ink-800 dark:bg-ink-950/30">
            {EXAMPLES.map(([f, t]) => (
              <div key={f} className="contents">
                <dt className="font-mono text-[12px]">{f}</dt>
                <dd className="text-ink-500">{t}</dd>
              </div>
            ))}
          </dl>
        )}
        {errors.size > 0 && (
          <div className="px-5 pt-4">
            <Notice tone="warning" title={`${errors.size} formule${errors.size > 1 ? 's' : ''} à corriger`}>
              Un calcul en erreur n'est pas présenté.
            </Notice>
          </div>
        )}
        {!draft.figures.length ? (
          <Empty icon={<Calculator className="h-5 w-5" />} title="Aucun calcul">
            Déclarez les chiffres clés : leurs valeurs seront exactes, et leur origine affichée.
          </Empty>
        ) : (
          <ul className="divide-y divide-ink-100 dark:divide-ink-800">
            {draft.figures.map((f, i) => {
              const error = errors.get(f.id);
              const r = (book || Object.values(trial.given).some(Boolean)) && !error ? ev.value(f.id) : undefined;
              return (
                <li key={i} className="px-5 py-2.5">
                  <div className="flex flex-wrap items-center gap-2 md:flex-nowrap">
                    <input className="field w-40 shrink-0 font-mono text-[12px]" aria-label="Nom" value={f.id} onChange={(e) => set(i, { id: e.target.value.replace(/[^\w]/g, '_').toLowerCase() })} />
                    <input className="field w-52 shrink-0 text-[13px]" aria-label="Libellé" placeholder="Libellé" value={f.label} onChange={(e) => set(i, { label: e.target.value })} />
                    <input className={`field min-w-40 flex-1 font-mono text-[12px] ${error ? 'border-danger-500' : ''}`} aria-label="Formule" placeholder='-SOLDE("70")' value={f.formula} onChange={(e) => set(i, { formula: e.target.value })} />
                    <select className="field w-28 shrink-0 text-[12.5px]" aria-label="Format" value={f.format} onChange={(e) => set(i, { format: e.target.value })}>
                      {!FORMATS.some(([v]) => v === f.format) && <option value={f.format}>{f.format || 'nombre'}</option>}
                      {FORMATS.map(([v, label]) => (
                        <option key={v} value={v}>
                          {label}
                        </option>
                      ))}
                    </select>
                    <Remove label="Retirer le calcul" onClick={() => setDraft((d) => ({ ...d, figures: d.figures.filter((_, k) => k !== i) }))} />
                  </div>
                  {error ? (
                    <p className="mt-1 text-[12px] text-danger-700 dark:text-danger-100">{error}</p>
                  ) : (
                    r && (
                      <p className="mt-1 truncate text-[12px] text-ink-500" title={r.sources.join('\n')}>
                        {r.value === null ? (
                          <span className="text-amber-700 dark:text-amber-400">{r.error ?? `Manque ${r.missing.slice(0, 2).join(', ') || 'une valeur (division par zéro)'}`}</span>
                        ) : (
                          <>
                            <span className="font-medium tabular-nums text-ink-800 dark:text-ink-100">{formatResult(r.value, f.format)}</span> · {r.sources[0]}
                          </>
                        )}
                      </p>
                    )
                  )}
                </li>
              );
            })}
          </ul>
        )}
      </Card>
    </>
  );
}
