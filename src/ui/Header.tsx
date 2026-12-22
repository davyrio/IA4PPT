import { ArrowLeft, History, Settings2, ShieldCheck, Stethoscope, SquarePen } from 'lucide-react';
import { useStore } from '../state/store';
import TemplateChip from './TemplateChip';

export function Logo({ size = 22 }: { size?: number }) {
  return (
    <span
      className="inline-flex items-center justify-center rounded-md bg-brand-500 font-bold italic text-white"
      style={{ width: size, height: size, fontSize: size * 0.45, fontFamily: '"Arial Narrow", Arial, sans-serif' }}
      aria-hidden
    >
      IA
    </span>
  );
}

const TITLES = { settings: 'Réglages', diagnostics: 'Diagnostic', charter: 'Charte du document', history: 'Conversations', admin: 'Administration' } as const;

/** L'administration ne s'ouvre que hors de PowerPoint (navigateur). */
const inPowerPoint = () => typeof Office !== 'undefined' && Office.context?.host === Office.HostType.PowerPoint;

export default function Header() {
  const { view, setView, newConversation, conversation, busy } = useStore();

  if (view !== 'chat') {
    return (
      <header className="flex h-12 shrink-0 items-center gap-2 border-b border-ink-100 px-2 dark:border-ink-800">
        <button className="icon-btn" onClick={() => setView('chat')} title="Retour à la conversation">
          <ArrowLeft className="h-4 w-4" />
        </button>
        <h1 className="text-sm font-semibold">{TITLES[view]}</h1>
      </header>
    );
  }

  return (
    <header className="flex h-12 shrink-0 items-center gap-2 border-b border-ink-100 px-3 dark:border-ink-800">
      <Logo />
      <span className="text-sm font-semibold tracking-tight">InexIA</span>
      <TemplateChip />
      <div className="ml-auto flex items-center">
        <button className="icon-btn" onClick={() => setView('history')} title="Conversations précédentes">
          <History className="h-4 w-4" />
        </button>
        <button
          className="icon-btn"
          onClick={newConversation}
          disabled={busy || conversation.messages.length === 0}
          title="Nouvelle conversation"
        >
          <SquarePen className="h-4 w-4" />
        </button>
        {!inPowerPoint() && (
          <button
            className="icon-btn"
            onClick={() => {
              location.hash = '#admin';
              setView('admin');
            }}
            title="Administration"
          >
            <ShieldCheck className="h-4 w-4" />
          </button>
        )}
        <button className="icon-btn" onClick={() => setView('diagnostics')} title="Diagnostic">
          <Stethoscope className="h-4 w-4" />
        </button>
        <button className="icon-btn" onClick={() => setView('settings')} title="Réglages">
          <Settings2 className="h-4 w-4" />
        </button>
      </div>
    </header>
  );
}
