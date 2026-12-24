import { useCallback, useEffect, useState } from 'react';
import { Loader2, Undo2 } from 'lucide-react';
import { getJournal, undo } from '../api';
import { ACTION_LABEL } from '../cards';
import { longDate } from '../slots';
import type { JournalEntry } from '../types';

/** Actions faites sur la boîte depuis InexIA, annulables. */
export default function Journal() {
  const [entries, setEntries] = useState<JournalEntry[] | null>(null);
  const [error, setError] = useState('');
  const [busy, setBusy] = useState('');
  const load = useCallback(() => getJournal().then(setEntries), []);
  const fail = (e: unknown) => setError(e instanceof Error ? e.message : String(e));
  useEffect(() => {
    load().catch(fail);
  }, [load]);
  const back = async (id: string) => {
    setBusy(id);
    setError('');
    try {
      const r = await undo(id);
      if (r.failed.length) setError(`${r.failed.length} mail(s) non rétabli(s) : ${r.failed[0].error}`);
      await load();
    } catch (e) {
      fail(e);
    }
    setBusy('');
  };
  return (
    <div className="flex-1 overflow-y-auto px-4 py-4 text-xs">
      <p className="mb-3 text-ink-500">Ce qu'InexIA a fait dans votre boîte après votre accord, pendant 30 jours. La liste est chiffrée sur le serveur.</p>
      {error && (
        <p role="alert" className="mb-2 text-danger-700 dark:text-danger-100">
          {error}
        </p>
      )}
      {!entries ? !error && <Loader2 className="h-4 w-4 animate-spin text-ink-400" /> : !entries.length && <p>Aucune action pour l'instant.</p>}
      <ul className="space-y-2">
        {entries?.map((e) => (
          <li key={e.id} className="rounded-xl border border-ink-200 px-3 py-2.5 dark:border-ink-700">
            <div className="flex items-start gap-2">
              <div className="min-w-0 flex-1">
                <p className="font-medium">
                  {ACTION_LABEL[e.action][0]} : {e.items.length} mail{e.items.length > 1 ? 's' : ''}
                  {e.action === 'move' && ` vers ${e.target}`}
                </p>
                <p className="text-ink-500">{longDate(e.at)}</p>
              </div>
              {e.undone ? (
                <span className="text-ink-500">Annulé</span>
              ) : (
                <button className="btn-secondary px-2.5 py-1 text-xs" disabled={!!busy} onClick={() => void back(e.id)}>
                  {busy === e.id ? <Loader2 className="h-3 w-3 animate-spin" /> : <Undo2 className="h-3 w-3" />} Annuler
                </button>
              )}
            </div>
            <ul className="mt-1.5 text-ink-600 dark:text-ink-300">
              {e.items.slice(0, 5).map((i) => (
                <li key={i.id} className="truncate">
                  {i.subject}
                </li>
              ))}
              {e.items.length > 5 && <li className="text-ink-500">et {e.items.length - 5} autres</li>}
            </ul>
          </li>
        ))}
      </ul>
    </div>
  );
}
