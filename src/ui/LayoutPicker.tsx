import { useEffect, useLayoutEffect, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import { Check, ChevronDown } from 'lucide-react';
import { Pattern, PatternId, patternLabel } from '../planner/catalog';
import { LibrarySummary, thumbUrl, visualsForPattern } from '../state/library';
import PatternThumb from './PatternThumb';

/**
 * Choix de la mise en page d'une diapositive du plan, par vignettes : le modèle, puis s'il y en a,
 * un visuel de la trame (automatique par défaut, ou sans visuel).
 */
export default function LayoutPicker({
  pattern,
  visual,
  patterns,
  library,
  visualsOn,
  disabled,
  onChange,
}: {
  pattern: PatternId;
  visual?: string;
  patterns: Pattern[];
  library: LibrarySummary | null | undefined;
  /** Visuels de la trame activés dans les réglages */
  visualsOn: boolean;
  disabled?: boolean;
  onChange: (pattern: PatternId, visual?: string) => void;
}) {
  const [open, setOpen] = useState(false);
  const box = useRef<HTMLDivElement>(null);
  const pop = useRef<HTMLDivElement>(null);
  const [place, setPlace] = useState<{ left: number; top?: number; bottom?: number; maxHeight: number } | null>(null);

  // Fenêtre flottante (hors du cadre du plan) : sous le bouton, ou au-dessus s'il y a plus de place
  useLayoutEffect(() => {
    if (!open || !box.current) return;
    const at = () => {
      const r = box.current!.getBoundingClientRect();
      const width = Math.min(280, window.innerWidth - 16);
      const left = Math.max(8, Math.min(r.left, window.innerWidth - width - 8));
      const below = window.innerHeight - r.bottom - 8;
      const above = r.top - 8;
      setPlace(below >= 260 || below >= above ? { left, top: r.bottom + 4, maxHeight: below - 4 } : { left, bottom: window.innerHeight - r.top + 4, maxHeight: above - 4 });
    };
    at();
    window.addEventListener('resize', at);
    window.addEventListener('scroll', at, true);
    return () => {
      window.removeEventListener('resize', at);
      window.removeEventListener('scroll', at, true);
    };
  }, [open]);

  useEffect(() => {
    if (!open) return;
    const close = (e: MouseEvent) => !box.current?.contains(e.target as Node) && !pop.current?.contains(e.target as Node) && setOpen(false);
    const esc = (e: KeyboardEvent) => e.key === 'Escape' && setOpen(false);
    document.addEventListener('mousedown', close);
    document.addEventListener('keydown', esc);
    return () => {
      document.removeEventListener('mousedown', close);
      document.removeEventListener('keydown', esc);
    };
  }, [open]);

  const visuals = visualsOn ? visualsForPattern(library, pattern) : [];
  const chosen = visual && visual !== 'none' ? library?.visuals.find((v) => v.id === visual) : undefined;
  const current = patterns.find((p) => p.id === pattern);
  const list = current ? patterns : [...patterns, { id: pattern, label: patternLabel(pattern), when: '' } as Pattern];

  return (
    <div ref={box} className="relative">
      <button
        type="button"
        aria-label="Mise en page"
        aria-expanded={open}
        disabled={disabled}
        title={current?.when}
        onClick={() => setOpen(!open)}
        className="flex items-center gap-1.5 rounded-full border border-ink-200 bg-white py-0.5 pl-1 pr-1.5 text-[10.5px] text-ink-600 hover:border-ink-300 disabled:opacity-100 dark:border-ink-700 dark:bg-ink-900 dark:text-ink-300"
      >
        {chosen?.thumb ? <img src={thumbUrl(chosen.id)} alt="" className="h-3.5 w-6 rounded-sm object-contain" /> : <PatternThumb id={pattern} className="h-3.5 w-6" />}
        <span className="max-w-[9rem] truncate">{chosen ? chosen.label : patternLabel(pattern)}</span>
        {!disabled && <ChevronDown className="h-3 w-3 shrink-0 text-ink-400" />}
      </button>
      {open &&
        place &&
        createPortal(
        <div
          ref={pop}
          style={{ left: place.left, top: place.top, bottom: place.bottom, maxHeight: place.maxHeight }}
          className="fixed z-50 w-[17.5rem] max-w-[calc(100vw-16px)] overflow-y-auto rounded-xl border border-ink-200 bg-white p-2 shadow-lg dark:border-ink-700 dark:bg-ink-900"
        >
          <p className="px-1 pb-1 text-[10px] font-semibold uppercase tracking-wide text-ink-400">Modèle</p>
          <div className="grid grid-cols-3 gap-1">
            {list.map((p) => (
              <button
                key={p.id}
                type="button"
                title={p.when}
                onClick={() => {
                  // Le visuel choisi ne vaut que pour son modèle
                  onChange(p.id, p.id === pattern ? visual : undefined);
                  if (!(visualsOn && visualsForPattern(library, p.id).length)) setOpen(false);
                }}
                className={`flex flex-col items-center gap-0.5 rounded-lg border p-1 text-[10px] leading-tight ${p.id === pattern ? 'border-brand-500 bg-brand-50 text-ink-900 dark:bg-brand-500/10 dark:text-ink-50' : 'border-transparent text-ink-600 hover:bg-ink-50 dark:text-ink-300 dark:hover:bg-ink-800'}`}
              >
                <PatternThumb id={p.id} className="h-8 w-14" />
                <span className="w-full truncate text-center">{p.label}</span>
              </button>
            ))}
          </div>
          {visuals.length > 0 && (
            <>
              <p className="px-1 pb-1 pt-2 text-[10px] font-semibold uppercase tracking-wide text-ink-400">Visuel de la trame</p>
              <div className="grid grid-cols-2 gap-1">
                {[
                  { id: undefined, label: 'Automatique', hint: 'selon le contenu' },
                  { id: 'none', label: 'Sans visuel', hint: 'mise en page simple' },
                ].map((o) => (
                  <button
                    key={o.label}
                    type="button"
                    onClick={() => {
                      onChange(pattern, o.id);
                      setOpen(false);
                    }}
                    className={`flex items-center gap-1 rounded-lg border px-2 py-1 text-left text-[10.5px] ${(visual ?? undefined) === o.id ? 'border-brand-500 bg-brand-50 dark:bg-brand-500/10' : 'border-ink-100 hover:bg-ink-50 dark:border-ink-800 dark:hover:bg-ink-800'}`}
                  >
                    <span className="min-w-0 flex-1">
                      <span className="block text-ink-800 dark:text-ink-100">{o.label}</span>
                      <span className="block text-[9.5px] text-ink-400">{o.hint}</span>
                    </span>
                    {(visual ?? undefined) === o.id && <Check className="h-3 w-3 shrink-0 text-brand-500" />}
                  </button>
                ))}
                {visuals.map((v) => (
                  <button
                    key={v.id}
                    type="button"
                    title={v.label}
                    onClick={() => {
                      onChange(pattern, v.id);
                      setOpen(false);
                    }}
                    className={`flex flex-col gap-0.5 rounded-lg border p-1 text-left ${visual === v.id ? 'border-brand-500 bg-brand-50 dark:bg-brand-500/10' : 'border-ink-100 hover:bg-ink-50 dark:border-ink-800 dark:hover:bg-ink-800'}`}
                  >
                    <span className="flex h-14 items-center justify-center rounded bg-white">{v.thumb ? <img src={thumbUrl(v.id)} alt="" loading="lazy" className="max-h-14 max-w-full object-contain" /> : <PatternThumb id={pattern} className="h-8 w-14" />}</span>
                    <span className="truncate text-[10px] text-ink-700 dark:text-ink-200">{v.label}</span>
                    <span className="text-[9.5px] text-ink-400">{v.grid ? `jusqu'à ${v.grid.rows} × ${v.grid.cols}` : `${v.fits[pattern].join(' ou ')} éléments`}</span>
                  </button>
                ))}
              </div>
            </>
          )}
        </div>,
          document.body
        )}
    </div>
  );
}
