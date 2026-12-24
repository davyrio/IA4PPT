import ReactMarkdown from 'react-markdown';
import remarkGfm from 'remark-gfm';
import { AlertCircle, Globe, RotateCcw } from 'lucide-react';
import AttachmentChip from './AttachmentChip';
import Sources from './Sources';
import { CopyButton, Thought, Waiting } from './MessageParts';
import { PROSE } from './proseClass';
import ToolUses from './ToolUses';
import ChangeUndo from './ChangeUndo';
import { Message } from '../state/conversation';
import { useStore } from '../state/store';
import PlanCard from './PlanCard';
import CheckCard from './CheckCard';
import NeedsCard from './NeedsCard';
import { lastThought } from '../llm/client';

export default function MessageItem({ message, isLast }: { message: Message; isLast: boolean }) {
  const { retry, busy, planProgress, answerWelcome, configured } = useStore();

  if (message.role === 'user') {
    return (
      <div className="flex flex-col items-end gap-1 animate-fadein">
        {message.attachments?.length ? (
          <div className="flex max-w-[88%] flex-wrap justify-end gap-1">
            {message.attachments.map((a) => (
              <AttachmentChip key={a.id} name={a.name} attachment={a} />
            ))}
          </div>
        ) : null}
        <div className="max-w-[88%] whitespace-pre-wrap rounded-2xl rounded-br-md bg-ink-100 px-3.5 py-2 text-sm leading-relaxed text-ink-900 dark:bg-ink-800 dark:text-ink-100">
          {message.content}
        </div>
      </div>
    );
  }

  if (message.kind === 'welcome') {
    const open = message.offer && !message.offer.answer;
    return (
      <div className="animate-fadein text-sm leading-relaxed text-ink-900 dark:text-ink-100">
        <p className="whitespace-pre-line">{message.content}</p>
        {open && (
          <div className="mt-2.5 flex flex-wrap gap-1.5">
            <button className="btn-primary px-3 py-1.5 text-xs" disabled={busy || !configured} onClick={() => void answerWelcome(message.id, true)}>
              Oui, scanner et mettre à la charte
            </button>
            <button className="rounded-lg border border-ink-200 px-3 py-1.5 text-xs font-medium text-ink-700 hover:bg-ink-50 disabled:opacity-50 dark:border-ink-700 dark:text-ink-200 dark:hover:bg-ink-800" disabled={busy} onClick={() => void answerWelcome(message.id, false)}>
              Non, pas cette fois
            </button>
          </div>
        )}
      </div>
    );
  }

  if (message.kind === 'check') {
    return (
      <div className="animate-fadein">
        <CheckCard message={message} />
      </div>
    );
  }

  if (message.kind === 'plan') {
    const thought = message.status === 'streaming' && planProgress?.id === message.id ? lastThought(planProgress.p.thinking) : '';
    return (
      <div className="animate-fadein">
        {thought && <Thought text={thought} />}
        <PlanCard message={message} isLast={isLast} />
      </div>
    );
  }

  const streaming = message.status === 'streaming';
  const empty = !message.content.trim();

  return (
    <div className="group animate-fadein">
      {streaming && <ToolUses uses={message.tools} streaming />}
      {message.searching && (
        <p className="mb-1 inline-flex items-center gap-1.5 text-[11px] text-sky-700 dark:text-sky-300">
          <Globe className="h-3 w-3 animate-pulse" /> Recherche sur le web…
        </p>
      )}
      {streaming && empty ? (
        <Waiting />
      ) : (
        <div
          className={PROSE}
        >
          <ReactMarkdown remarkPlugins={[remarkGfm]}>{message.content}</ReactMarkdown>
          {streaming && <span className="ml-0.5 inline-block h-3.5 w-1.5 translate-y-0.5 animate-blink bg-ink-400" />}
        </div>
      )}
      {streaming && message.thinking && <Thought text={message.thinking} />}

      {message.status === 'error' && (
        <div className="mt-2 flex items-start gap-2 rounded-lg border border-danger-100 bg-danger-50 px-3 py-2 text-xs text-danger-700 dark:border-danger-700/40 dark:bg-danger-700/10 dark:text-danger-100">
          <AlertCircle className="mt-0.5 h-3.5 w-3.5 shrink-0" />
          <span className="flex-1">{message.error ?? 'Erreur inconnue'}</span>
        </div>
      )}
      {!streaming && <ToolUses uses={message.tools} streaming={false} />}
      {!streaming && isLast && message.needs && <NeedsCard />}
      {!streaming && <ChangeUndo id={message.change} messageId={message.id} />}
      {!streaming && <Sources sources={message.sources} />}
      {message.status === 'stopped' && <p className="mt-1 text-[11px] italic text-ink-400">Réponse interrompue.</p>}

      {!streaming && (
        <div className={`mt-1 flex items-center gap-0.5 ${isLast ? '' : 'opacity-0 transition-opacity group-hover:opacity-100'}`}>
          {!empty && <CopyButton text={message.content} />}
          {isLast && (
            <button className="icon-btn h-7 w-7" title="Régénérer" onClick={retry} disabled={busy}>
              <RotateCcw className="h-3.5 w-3.5" />
            </button>
          )}
          {message.model && <span className="ml-1 text-[10px] text-ink-400">{message.model}</span>}
        </div>
      )}
    </div>
  );
}
