import { Loader2, Undo2 } from 'lucide-react';
import { useStore } from '../state/store';

/**
 * Annulation d'une modification de diapositives depuis la conversation : tout l'ensemble (la
 * diapositive demandée et celles mises à jour par ricochet), ou une diapositive à la fois.
 */
export default function ChangeUndo({ id, messageId }: { id?: string; messageId: string }) {
  const { changes, undoChange, busy } = useStore();
  const set = id ? changes[id] : undefined;
  if (!set || set.panelId !== messageId || !set.entries.length) return null;
  const open = set.entries.filter((e) => e.state === 'done').length;
  const kept = set.entries.some((e) => e.state === 'kept');
  const several = set.entries.length > 1;
  const verb = set.entries.every((e) => e.undo.added) ? 'ajoutée' : 'modifiée';
  return (
    <div className="mt-2 rounded-lg border border-ink-200 bg-ink-50/60 px-2.5 py-2 text-[11.5px] dark:border-ink-700 dark:bg-ink-800/40">
      <div className="flex items-center gap-2">
        <span className="flex-1 text-ink-600 dark:text-ink-300">
          {open ? (several ? `${set.entries.length} diapositives ${verb}s${set.hostId ? ', plan mis à jour' : ''}` : `Diapositive ${verb}${set.hostId ? ', plan mis à jour' : ''}`) : verb === 'ajoutée' ? (kept ? 'Ajout annulé en partie' : 'Ajout annulé') : kept ? 'Modification annulée en partie' : 'Modification annulée'}
        </span>
        {open > 0 && (
          <button
            className="inline-flex items-center gap-1 rounded-md border border-ink-200 bg-white px-2 py-0.5 font-medium text-ink-700 hover:bg-ink-100 disabled:opacity-50 dark:border-ink-600 dark:bg-ink-900 dark:text-ink-200"
            onClick={() => undoChange(set.id)}
            disabled={busy || set.running}
            title={verb === 'ajoutée' ? 'Retire ce qui vient d\'être ajouté' : several ? 'Rétablit toutes ces diapositives et le plan d\'avant' : 'Rétablit la diapositive et le plan d\'avant'}
          >
            {set.running ? <Loader2 className="h-3 w-3 animate-spin" /> : <Undo2 className="h-3 w-3" />} {several ? 'Tout annuler' : 'Annuler'}
          </button>
        )}
      </div>
      {several && (
        <ul className="mt-1.5 space-y-1">
          {set.entries.map((e, i) => (
            <li key={i} className="flex items-center gap-2">
              <span className="min-w-0 flex-1 truncate text-ink-600 dark:text-ink-300" title={e.title}>
                {e.impact ? '↳ ' : ''}Diapositive {e.undo.index} « {e.title} »
              </span>
              {e.state === 'done' ? (
                <button className="shrink-0 text-ink-500 underline decoration-ink-300 underline-offset-2 hover:text-ink-800 disabled:opacity-50" onClick={() => undoChange(set.id, i)} disabled={busy || set.running}>
                  Annuler
                </button>
              ) : (
                <span className={`shrink-0 ${e.state === 'kept' ? 'text-amber-700 dark:text-amber-300' : 'text-ink-400'}`} title={e.note}>
                  {e.state === 'undone' ? 'annulée' : e.note ?? 'conservée'}
                  {e.state === 'kept' && e.note?.startsWith('retouchée') && (
                    <button className="ml-1.5 text-ink-500 underline decoration-ink-300 underline-offset-2 hover:text-ink-800 disabled:opacity-50" onClick={() => undoChange(set.id, i, true)} disabled={busy || set.running} title="Rétablit la diapositive d'origine : vos retouches faites depuis sont perdues">
                      Annuler quand même
                    </button>
                  )}
                </span>
              )}
            </li>
          ))}
        </ul>
      )}
      {!several && set.entries[0].state === 'kept' && (
        <p className="mt-1 text-amber-700 dark:text-amber-300">
          {set.entries[0].note}
          {set.entries[0].note?.startsWith('retouchée') && (
            <button className="ml-1.5 underline underline-offset-2 disabled:opacity-50" onClick={() => undoChange(set.id, 0, true)} disabled={busy || set.running}>
              Annuler quand même
            </button>
          )}
        </p>
      )}
    </div>
  );
}
