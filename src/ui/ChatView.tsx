import { useCallback, useEffect, useRef, useState } from 'react';
import { Presentation, ListTree, FileText, Lightbulb } from 'lucide-react';
import { useStore } from '../state/store';
import MessageItem from './MessageItem';
import Composer from './Composer';
import SlideBar from './SlideBar';
import ManualEdits from './ManualEdits';
import { Logo } from './Header';

const SUGGESTIONS = [
  {
    icon: Presentation,
    title: 'Nouvelle présentation',
    prompt: 'Je dois préparer une présentation sur ',
  },
  {
    icon: FileText,
    title: 'À partir de mes notes',
    prompt: 'Transforme ces notes en plan de présentation :\n\n',
  },
  {
    icon: ListTree,
    title: 'Restructurer un plan',
    prompt: 'Voici mon plan actuel, aide-moi à le restructurer selon la charte :\n\n',
  },
  {
    icon: Lightbulb,
    title: 'Trouver les messages clés',
    prompt: 'Aide-moi à formuler les messages clés pour présenter ',
  },
];

function EmptyState({ onPick }: { onPick: (prompt: string) => void }) {
  return (
    <div className="flex flex-1 flex-col justify-center px-4 py-6">
      <div className="mb-5 flex flex-col items-center text-center">
        <Logo size={36} />
        <h2 className="mt-3 text-lg font-semibold tracking-tight">Bonjour, que voulez-vous présenter ?</h2>
        <p className="mt-1 max-w-[280px] text-xs text-ink-500 dark:text-ink-400">
          Décrivez votre sujet et votre public : InexIA vous aide à construire une présentation conforme à la charte.
        </p>
      </div>
      <div className="grid grid-cols-1 gap-2 min-[380px]:grid-cols-2">
        {SUGGESTIONS.map(({ icon: Icon, title, prompt }) => (
          <button
            key={title}
            onClick={() => onPick(prompt)}
            className="flex items-center gap-2 rounded-xl border border-ink-200 px-3 py-2.5 text-left text-xs font-medium text-ink-700 transition-colors hover:border-ink-300 hover:bg-ink-50 dark:border-ink-700 dark:text-ink-200 dark:hover:bg-ink-900"
          >
            <Icon className="h-4 w-4 shrink-0 text-brand-500" />
            {title}
          </button>
        ))}
      </div>
    </div>
  );
}

export default function ChatView() {
  const { conversation, busy, configured, regeneratePlan } = useStore();
  const [draft, setDraft] = useState<string | undefined>();
  const scrollRef = useRef<HTMLDivElement>(null);
  const stickToBottom = useRef(true);
  const messages = conversation.messages;
  const clearDraft = useCallback(() => setDraft(undefined), []);

  // Suit le bas de la conversation, sauf si l'utilisateur a remonté
  const onScroll = () => {
    const el = scrollRef.current;
    if (el) stickToBottom.current = el.scrollHeight - el.scrollTop - el.clientHeight < 60;
  };
  const last = messages[messages.length - 1];
  useEffect(() => {
    const el = scrollRef.current;
    if (el && stickToBottom.current) el.scrollTop = el.scrollHeight;
  }, [messages.length, last?.content, last?.status]);

  // Raccourci : préparer le plan sans attendre que l'assistant le propose
  const hasPlan = messages.some((m) => m.plan);
  const canPlan = configured && !busy && messages.some((m) => m.role === 'user') && last?.kind !== 'plan';

  return (
    <div className="flex min-h-0 flex-1 flex-col">
      <div ref={scrollRef} onScroll={onScroll} className="flex min-h-0 flex-1 flex-col overflow-y-auto">
        {messages.length === 0 ? (
          <EmptyState onPick={setDraft} />
        ) : (
          <div className="space-y-5 px-4 py-4">
            {messages.map((m, i) => (
              <MessageItem key={m.id} message={m} isLast={i === messages.length - 1} />
            ))}
          </div>
        )}
      </div>
      {canPlan && (
        <div className="flex justify-center px-4 pb-1">
          <button className="inline-flex items-center gap-1.5 rounded-full border border-ink-200 bg-white px-3 py-1 text-[11px] text-ink-700 shadow-sm hover:bg-ink-50 dark:border-ink-700 dark:bg-ink-900 dark:text-ink-200 dark:hover:bg-ink-800" onClick={regeneratePlan}>
            <ListTree className="h-3.5 w-3.5 text-brand-500" /> {hasPlan ? 'Refaire le plan avec cette discussion' : 'Préparer le plan'}
          </button>
        </div>
      )}
      <ManualEdits />
      <SlideBar />
      <Composer draft={draft} onDraftConsumed={clearDraft} />
    </div>
  );
}
