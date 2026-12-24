import { ArrowLeft, History, ListChecks, Settings2, ShieldCheck, SquarePen } from 'lucide-react';
import { inOffice } from '../../office/host';
import { useCore } from '../../state/core';
import { Logo } from '../../ui/Logo';
import { useOutlook } from '../store';

const TITLES = { settings: 'Réglages', history: 'Conversations', journal: 'Actions sur la boîte' } as const;

export default function Header() {
  const { view, setView, account } = useOutlook();
  const { newConversation, conversation, busy } = useCore();
  if (view !== 'chat')
    return (
      <header className="flex h-12 shrink-0 items-center gap-2 border-b border-ink-100 px-2 dark:border-ink-800">
        <button className="icon-btn" onClick={() => setView('chat')} title="Retour à la conversation">
          <ArrowLeft className="h-4 w-4" />
        </button>
        <h1 className="text-sm font-semibold">{TITLES[view]}</h1>
      </header>
    );
  const first = account?.connected ? account.name?.split(' ')[0] : '';
  return (
    <header className="flex h-12 shrink-0 items-center gap-2 border-b border-ink-100 px-3 dark:border-ink-800">
      <Logo />
      <span className="text-sm font-semibold tracking-tight">InexIA</span>
      {first && (
        <span className="min-w-0 truncate text-[11px] text-ink-500" title={`Connecté : ${account?.email}`}>
          {account?.name}
        </span>
      )}
      <div className="ml-auto flex shrink-0 items-center">
        <button className="icon-btn" onClick={() => setView('journal')} title="Actions sur la boîte, à annuler si besoin">
          <ListChecks className="h-4 w-4" />
        </button>
        <button className="icon-btn" onClick={() => setView('history')} title="Conversations précédentes">
          <History className="h-4 w-4" />
        </button>
        <button className="icon-btn" onClick={newConversation} disabled={busy || !conversation.messages.length} title="Nouvelle conversation">
          <SquarePen className="h-4 w-4" />
        </button>
        {!inOffice() && (
          <button className="icon-btn" onClick={() => (location.hash = '#admin')} title="Administration">
            <ShieldCheck className="h-4 w-4" />
          </button>
        )}
        <button className="icon-btn" onClick={() => setView('settings')} title="Réglages">
          <Settings2 className="h-4 w-4" />
        </button>
      </div>
    </header>
  );
}
