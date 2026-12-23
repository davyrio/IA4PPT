import { useEffect } from 'react';
import { useStore } from '../state/store';

/** Ce que fera l'application automatique, à accepter avant de l'activer. */
export default function AutoApplyDialog() {
  const { autoAsk, confirmAutoApply, cancelAutoApply } = useStore();
  useEffect(() => {
    if (!autoAsk) return;
    const esc = (e: KeyboardEvent) => e.key === 'Escape' && cancelAutoApply();
    document.addEventListener('keydown', esc);
    return () => document.removeEventListener('keydown', esc);
  }, [autoAsk, cancelAutoApply]);
  if (!autoAsk) return null;
  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/40 p-4" onMouseDown={(e) => e.stopPropagation()}>
      <div role="dialog" aria-modal="true" aria-labelledby="auto-title" className="max-h-full w-full max-w-sm overflow-y-auto rounded-xl border border-ink-200 bg-white p-4 text-[12.5px] text-ink-700 shadow-xl dark:border-ink-700 dark:bg-ink-900 dark:text-ink-200">
        <h2 id="auto-title" className="text-sm font-semibold text-ink-900 dark:text-ink-50">
          Appliquer automatiquement ?
        </h2>
        <p className="mt-2">Sans vous demander votre accord, InexIA :</p>
        <ul className="mt-1 list-disc space-y-1 pl-4">
          <li>ajoutera au plan les diapositives créées ou collées, et déplacera celles que vous déplacez ;</li>
          <li>retirera du plan les diapositives que vous supprimez ;</li>
          <li>reportera dans le plan le sens de vos retouches ;</li>
          <li>
            <strong>réécrira les diapositives ajoutées</strong> dans un modèle et un visuel adaptés (tableaux et graphiques compris : vérifiez les chiffres).
          </li>
        </ul>
        <p className="mt-2 text-ink-500">Les diapositives avec des images ne sont pas réécrites. Vous pouvez désactiver l'option à tout moment dans le menu « + ».</p>
        <div className="mt-3 flex justify-end gap-2">
          <button className="rounded-lg px-3 py-1.5 text-xs hover:bg-ink-100 dark:hover:bg-ink-800" onClick={cancelAutoApply}>
            Annuler
          </button>
          <button className="btn-primary px-3 py-1.5 text-xs" onClick={confirmAutoApply} autoFocus>
            Activer
          </button>
        </div>
      </div>
    </div>
  );
}
