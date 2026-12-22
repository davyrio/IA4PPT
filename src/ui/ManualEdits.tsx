import { PenLine, X } from 'lucide-react';
import { useStore } from '../state/store';

/**
 * Diapositives retouchées à la main : le plan a suivi (titre, message) ; vérifier l'impact sur les
 * autres diapositives reste au choix de l'utilisateur (une retouche est souvent cosmétique).
 */
export default function ManualEdits() {
  const { manualEdits, checkManualImpact, dismissManualEdit, busy, goToSlide } = useStore();
  if (!manualEdits.length) return null;
  return (
    <div className="mx-3 mb-1 space-y-1">
      {manualEdits.slice(-3).map((e) => (
        <div key={e.slideId} className="flex items-start gap-2 rounded-xl border border-amber-200 bg-amber-50 px-3 py-2 text-[12px] dark:border-amber-700/50 dark:bg-amber-900/20">
          <PenLine className="mt-0.5 h-3.5 w-3.5 shrink-0 text-amber-600" />
          <div className="min-w-0 flex-1">
            <p className="text-ink-800 dark:text-ink-100">
              <button className="underline decoration-ink-300 underline-offset-2" onClick={() => goToSlide(e.slideId)} title="Afficher la diapositive">
                Diapositive {e.index}
              </button>{' '}
              retouchée à la main{e.planChanged ? ', plan mis à jour' : ''}.
            </p>
            <button className="mt-0.5 text-[11.5px] font-medium text-amber-800 underline underline-offset-2 hover:text-amber-950 disabled:opacity-50 dark:text-amber-300" onClick={() => checkManualImpact(e.slideId)} disabled={busy} title="Cherche les autres diapositives du plan concernées et les met à jour une à une">
              Vérifier l'impact sur les autres diapositives
            </button>
          </div>
          <button className="icon-btn h-6 w-6" title="Ignorer" onClick={() => dismissManualEdit(e.slideId)}>
            <X className="h-3 w-3" />
          </button>
        </div>
      ))}
    </div>
  );
}
