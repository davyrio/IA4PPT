import { useEffect, useState } from 'react';
import { ExternalLink, FileText, MessageSquare, Trash2 } from 'lucide-react';
import { useStore } from '../../state/store';
import { canOpenDocument, documentIdentity, HistoryEntry, listHistory, openDocument, refreshDocumentUrl, removeFromHistory } from '../../state/history';

function when(iso: string) {
  const d = new Date(iso);
  const days = Math.floor((Date.now() - d.getTime()) / 86400000);
  if (days < 1 && d.getDate() === new Date().getDate()) return `aujourd'hui, ${d.toLocaleTimeString('fr-FR', { hour: '2-digit', minute: '2-digit' })}`;
  if (days < 2) return 'hier';
  if (days < 7) return d.toLocaleDateString('fr-FR', { weekday: 'long' });
  return d.toLocaleDateString('fr-FR', { day: 'numeric', month: 'short', year: d.getFullYear() === new Date().getFullYear() ? undefined : 'numeric' });
}

/** Conversations précédentes (sur ce poste) : celles de ce document d'abord. */
export default function HistoryView() {
  const { conversation, openConversation, busy } = useStore();
  const [items, setItems] = useState<HistoryEntry[]>(listHistory);
  // Document enregistré depuis : son adresse est rattachée à ses conversations
  useEffect(() => {
    refreshDocumentUrl().then(() => setItems(listHistory()));
  }, []);
  const doc = documentIdentity();
  const mine = (e: HistoryEntry) => e.id === conversation.id || (doc.docId && e.docId === doc.docId) || (doc.docUrl && e.docUrl === doc.docUrl);
  const here = items.filter(mine);
  const others = items.filter((e) => !mine(e));

  const row = (e: HistoryEntry) => {
    const current = e.id === conversation.id;
    return (
      <li key={e.id} className="group flex items-start gap-2 rounded-lg px-2 py-2 hover:bg-ink-50 dark:hover:bg-ink-900">
        <MessageSquare className="mt-0.5 h-3.5 w-3.5 shrink-0 text-ink-400" />
        <button className="min-w-0 flex-1 text-left disabled:cursor-default" disabled={current || busy} onClick={() => openConversation(e.id)} title={current ? 'Conversation en cours' : 'Reprendre cette conversation'}>
          <p className="truncate text-[13px] text-ink-900 dark:text-ink-50">{e.title}</p>
          <p className="truncate text-[11px] text-ink-500">
            {when(e.updatedAt)} · {e.messages} message{e.messages > 1 ? 's' : ''}
            {e.docName && !mine(e) ? (
              <>
                {' · '}
                <FileText className="inline h-3 w-3" /> {e.docName}
              </>
            ) : null}
            {current ? <span className="text-brand-600"> · en cours</span> : null}
          </p>
        </button>
        {!mine(e) && canOpenDocument(e.docUrl) && (
          <button className="icon-btn h-6 w-6" title={`Rouvrir « ${e.docName ?? 'le document'} »`} onClick={() => openDocument(e.docUrl!)}>
            <ExternalLink className="h-3 w-3" />
          </button>
        )}
        {!current && (
          <button
            className="icon-btn h-6 w-6 opacity-0 group-hover:opacity-100 focus:opacity-100"
            title="Retirer de l'historique"
            onClick={() => {
              removeFromHistory(e.id);
              setItems(listHistory());
            }}
          >
            <Trash2 className="h-3 w-3" />
          </button>
        )}
      </li>
    );
  };

  return (
    <div className="flex-1 overflow-y-auto px-2 py-3">
      {!items.length && <p className="px-2 text-xs text-ink-500">Aucune conversation enregistrée pour l'instant.</p>}
      {here.length > 0 && (
        <section className="mb-3">
          <h2 className="px-2 pb-1 text-[11px] font-medium uppercase tracking-wide text-ink-400">Ce document</h2>
          <ul>{here.map(row)}</ul>
        </section>
      )}
      {others.length > 0 && (
        <section>
          <h2 className="px-2 pb-1 text-[11px] font-medium uppercase tracking-wide text-ink-400">{here.length ? 'Autres documents' : 'Conversations'}</h2>
          <ul>{others.map(row)}</ul>
        </section>
      )}
      <p className="mt-3 px-2 text-[11px] leading-snug text-ink-400">Les 30 dernières conversations sont gardées sur ce poste. Chaque document garde aussi la sienne quand il est enregistré.</p>
    </div>
  );
}
