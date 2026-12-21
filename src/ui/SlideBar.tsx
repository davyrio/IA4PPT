import { useState } from 'react';
import { AlertCircle, Check, Loader2, Minimize2, PenLine, RotateCcw, Shapes, Square, Undo2, X } from 'lucide-react';
import { useStore } from '../state/store';
import { availablePatterns, patternLabel, PatternId } from '../planner/catalog';

/**
 * Barre au-dessus de la zone de saisie : actions sur la diapositive sélectionnée dans PowerPoint
 * (refaire, changer de modèle ou de visuel, raccourcir, reformuler), puis résultat et annulation.
 */
export default function SlideBar() {
  const { selected, slideTask, slideAction, undoSlideAction, dismissSlideTask, busy, stop, configured, template, goToSlide } = useStore();
  const [picking, setPicking] = useState(false);
  if (!configured || template.status !== 'ready' || template.source !== 'document') return null;

  if (slideTask) {
    const running = slideTask.running;
    return (
      <div className="mx-3 mb-1 flex items-start gap-2 rounded-xl border border-ink-200 bg-ink-50 px-3 py-2 text-[12px] dark:border-ink-700 dark:bg-ink-900">
        {running ? <Loader2 className="mt-0.5 h-3.5 w-3.5 shrink-0 animate-spin text-brand-500" /> : slideTask.error ? <AlertCircle className="mt-0.5 h-3.5 w-3.5 shrink-0 text-brand-600" /> : <Check className="mt-0.5 h-3.5 w-3.5 shrink-0 text-emerald-600" />}
        <div className="min-w-0 flex-1">
          <p className="text-ink-800 dark:text-ink-100">
            {slideTask.label}
            {!running && slideTask.slideId && !slideTask.error && (
              <>
                {' · '}
                <button className="underline decoration-ink-300 underline-offset-2" onClick={() => goToSlide(slideTask.slideId!)}>
                  afficher
                </button>
              </>
            )}
          </p>
          {slideTask.error && <p className="text-brand-700 dark:text-brand-100">{slideTask.error}</p>}
          {slideTask.note && <p className="text-ink-500">{slideTask.note}</p>}
        </div>
        {running ? (
          <button className="icon-btn h-6 w-6" title="Arrêter" onClick={stop}>
            <Square className="h-3 w-3" />
          </button>
        ) : (
          <>
            {slideTask.undo && (
              <button className="inline-flex items-center gap-1 rounded-md px-1.5 py-0.5 text-[11px] text-ink-600 hover:bg-ink-200 dark:text-ink-300 dark:hover:bg-ink-800" onClick={undoSlideAction} disabled={busy} title="Remettre la diapositive d'avant">
                <Undo2 className="h-3 w-3" /> Annuler
              </button>
            )}
            <button className="icon-btn h-6 w-6" title="Fermer" onClick={dismissSlideTask}>
              <X className="h-3 w-3" />
            </button>
          </>
        )}
      </div>
    );
  }

  if (!selected) return null;
  const s = selected;
  const patterns = template.status === 'ready' ? availablePatterns(template.profile).filter((p) => p.id !== s.pattern) : [];
  const btn = 'inline-flex items-center gap-1 rounded-md px-1.5 py-1 text-[11px] text-ink-600 hover:bg-ink-100 disabled:opacity-40 dark:text-ink-300 dark:hover:bg-ink-800';

  return (
    <div className="relative mx-3 mb-1 rounded-xl border border-ink-200 px-2.5 py-1.5 text-[12px] dark:border-ink-700">
      <p className="truncate text-ink-500" title={s.title}>
        Diapositive {s.index}/{s.count}
        {s.title ? ` · ${s.title}` : ''}
        {s.inexia && s.pattern ? <span className="text-ink-400"> · {patternLabel(s.pattern)}</span> : null}
      </p>
      <div className="mt-0.5 flex flex-wrap items-center gap-0.5">
        {s.inexia && (
          <>
            <button className={btn} disabled={busy} onClick={() => slideAction({ type: 'regenerate' })} title="Rédiger à nouveau le contenu de cette diapositive">
              <RotateCcw className="h-3 w-3" /> Refaire
            </button>
            <button className={btn} disabled={busy} onClick={() => setPicking(!picking)} title="Présenter ce contenu avec un autre modèle" aria-expanded={picking}>
              <Shapes className="h-3 w-3" /> Modèle
            </button>
            {s.spec && (
              <button className={btn} disabled={busy} onClick={() => slideAction({ type: 'visual' })} title="Autre visuel de la trame graphique pour le même contenu">
                <Shapes className="h-3 w-3" /> Autre visuel
              </button>
            )}
          </>
        )}
        <button className={btn} disabled={busy || (s.inexia && !s.spec)} onClick={() => slideAction({ type: 'shorten' })} title="Raccourcir les textes d'environ un tiers">
          <Minimize2 className="h-3 w-3" /> Raccourcir
        </button>
        <button className={btn} disabled={busy || (s.inexia && !s.spec)} onClick={() => slideAction({ type: 'reword' })} title="Reformuler les textes, plus clairs et plus percutants">
          <PenLine className="h-3 w-3" /> Reformuler
        </button>
      </div>
      {picking && (
        <div className="absolute bottom-full left-0 z-20 mb-1 max-h-64 w-60 overflow-y-auto rounded-xl border border-ink-200 bg-white p-1 shadow-lg dark:border-ink-700 dark:bg-ink-900">
          {patterns.map((p) => (
            <button
              key={p.id}
              className="block w-full rounded-lg px-2 py-1.5 text-left hover:bg-ink-100 dark:hover:bg-ink-800"
              onClick={() => {
                setPicking(false);
                slideAction({ type: 'pattern', pattern: p.id as PatternId });
              }}
            >
              <span className="text-[12px] font-medium text-ink-800 dark:text-ink-100">{p.label}</span>
              <span className="block text-[10.5px] leading-snug text-ink-500">{p.when}</span>
            </button>
          ))}
        </div>
      )}
    </div>
  );
}
