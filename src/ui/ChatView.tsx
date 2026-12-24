import { useCallback, useEffect, useRef, useState } from 'react';
import { Palette, Presentation, ScanEye, ListTree, FileText, Lightbulb } from 'lucide-react';
import { useStore } from '../state/store';
import MessageItem from './MessageItem';
import SlideComposer from './SlideComposer';
import SlideBar from './SlideBar';
import AutoApplyDialog from './AutoApplyDialog';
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

/** Idées de départ, sous l'accueil. */
function Suggestions({ onPick }: { onPick: (prompt: string) => void }) {
  return (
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
  );
}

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
      <Suggestions onPick={onPick} />
    </div>
  );
}

const PILL = 'inline-flex items-center gap-1.5 rounded-full border border-ink-200 bg-white px-3 py-1 text-[11px] text-ink-700 shadow-sm hover:bg-ink-50 dark:border-ink-700 dark:bg-ink-900 dark:text-ink-200 dark:hover:bg-ink-800';

export default function ChatView() {
  const { conversation, busy, configured, regeneratePlan, checkDeck, selected, answerWelcome } = useStore();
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
  // Plan en cours (ou en rédaction) : fixé au-dessus de la carte de la diapositive, hors de la conversation
  const pinned = last?.kind === 'plan' && last.status === 'streaming' ? last : [...messages].reverse().find((m) => m.plan);
  // Nouveau message : retour en bas
  useEffect(() => {
    stickToBottom.current = true;
  }, [messages.length]);
  // Le contenu grandit aussi sans nouveau texte (plan mis à jour, avancement, vignettes)
  const contentRef = useRef<HTMLDivElement>(null);
  const empty = messages.length === 0;
  useEffect(() => {
    const content = contentRef.current;
    if (!content) return;
    const observer = new ResizeObserver(() => {
      const el = scrollRef.current;
      if (el && stickToBottom.current) el.scrollTop = el.scrollHeight;
    });
    observer.observe(content);
    // La zone rétrécit aussi quand la carte de la diapositive s'agrandit
    if (scrollRef.current) observer.observe(scrollRef.current);
    return () => observer.disconnect();
  }, [empty]);

  // Raccourci (pas après un simple ajout ou une modification) : préparer le plan sans attendre que l'assistant le propose
  const hasPlan = messages.some((m) => m.plan);
  const canPlan = configured && !busy && messages.some((m) => m.role === 'user') && last?.kind !== 'plan' && (hasPlan || !last?.change);
  // `selected` n'existe que dans PowerPoint
  const canReview = configured && !busy && !!selected;
  // Sans plan : reprise de tout le document, sauf si l'accueil la propose déjà juste au-dessus
  const canConvert = canReview && !hasPlan && !(last?.offer && !last.offer.answer);

  return (
    <div className="flex min-h-0 flex-1 flex-col">
      <div ref={scrollRef} onScroll={onScroll} className="flex min-h-24 flex-1 flex-col overflow-y-auto">
        {messages.length === 0 ? (
          <EmptyState onPick={setDraft} />
        ) : (
          /* Clic dans un message (déplier un plan…) : la vue ne saute plus en bas */
          <div ref={contentRef} className="space-y-5 px-4 py-4" onPointerDown={() => (stickToBottom.current = false)}>
            {messages.map((m) => m !== pinned && <MessageItem key={m.id} message={m} isLast={m === last} />)}
            {messages.every((m) => m.kind === 'welcome') && <Suggestions onPick={setDraft} />}
          </div>
        )}
      </div>
      {(canPlan || canReview) && (
        <div className="flex flex-wrap justify-center gap-1.5 px-4 pb-1">
          {canPlan && (
            <button className={PILL} onClick={regeneratePlan}>
              <ListTree className="h-3.5 w-3.5 text-brand-500" /> {hasPlan ? 'Refaire le plan avec cette discussion' : 'Préparer le plan'}
            </button>
          )}
          {canReview && (
            <button className={PILL} onClick={() => checkDeck()} title={`L'IA regarde l'image de chaque diapositive (${selected?.count}) et signale ce qui gêne la lecture ; rien n'est modifié`}>
              <ScanEye className="h-3.5 w-3.5 text-sky-600 dark:text-sky-400" /> Relire la présentation
            </button>
          )}
          {canConvert && (
            <button className={PILL} onClick={() => void answerWelcome(null, true)} title="Lit les diapositives, prépare le plan et reprend leur contenu dans les modèles InexIA ; annulable">
              <Palette className="h-3.5 w-3.5 text-violet-600 dark:text-violet-400" /> Scanner et mettre à la charte
            </button>
          )}
        </div>
      )}
      {pinned && (
        <div className="max-h-[45%] min-h-12 overflow-y-auto border-t border-ink-100 px-3 pb-1 pt-2 dark:border-ink-800">
          <MessageItem key={pinned.id} message={pinned} isLast={pinned === last} />
        </div>
      )}
      <SlideBar />
      <SlideComposer draft={draft} onDraftConsumed={clearDraft} />
      <AutoApplyDialog />
    </div>
  );
}
