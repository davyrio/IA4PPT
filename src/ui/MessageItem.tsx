import { useState } from 'react';
import ReactMarkdown from 'react-markdown';
import remarkGfm from 'remark-gfm';
import { AlertCircle, Brain, Check, Copy, Globe, RotateCcw } from 'lucide-react';
import AttachmentChip from './AttachmentChip';
import Sources from './Sources';
import ToolUses from './ToolUses';
import ChangeUndo from './ChangeUndo';
import { Message } from '../state/conversation';
import { useStore } from '../state/store';
import PlanCard from './PlanCard';
import CheckCard from './CheckCard';
import NeedsCard from './NeedsCard';
import { lastThought } from '../llm/client';

function CopyButton({ text }: { text: string }) {
  const [done, setDone] = useState(false);
  return (
    <button
      className="icon-btn h-7 w-7"
      title="Copier"
      onClick={() => {
        navigator.clipboard.writeText(text);
        setDone(true);
        setTimeout(() => setDone(false), 1200);
      }}
    >
      {done ? <Check className="h-3.5 w-3.5" /> : <Copy className="h-3.5 w-3.5" />}
    </button>
  );
}

/** Réflexion du modèle en cours (résumé fourni par le modèle), en une ligne discrète. */
function Thought({ text }: { text: string }) {
  return (
    <p className="mb-1.5 mt-1 flex items-start gap-1.5 text-[11px] italic text-ink-400" title={text}>
      <Brain className="mt-px h-3 w-3 shrink-0 animate-pulse not-italic" />
      <span className="line-clamp-2">{text}</span>
    </p>
  );
}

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
        <div className="flex items-center gap-1 py-2" aria-label="Réponse en cours">
          {[0, 150, 300].map((d) => (
            <span key={d} className="h-1.5 w-1.5 animate-pulse rounded-full bg-ink-400" style={{ animationDelay: `${d}ms` }} />
          ))}
        </div>
      ) : (
        <div
          className="prose prose-sm max-w-none text-ink-900 dark:prose-invert dark:text-ink-100
            prose-headings:font-semibold prose-headings:text-ink-900 dark:prose-headings:text-ink-50
            prose-h1:text-base prose-h2:text-[15px] prose-h3:text-sm
            prose-p:my-2 prose-p:leading-relaxed prose-li:my-0.5 prose-ul:my-2 prose-ol:my-2
            prose-strong:text-ink-900 dark:prose-strong:text-ink-50
            prose-code:rounded prose-code:bg-ink-100 prose-code:px-1 prose-code:py-0.5 prose-code:before:content-none prose-code:after:content-none dark:prose-code:bg-ink-800
            prose-table:text-xs prose-th:px-2 prose-td:px-2"
        >
          <ReactMarkdown remarkPlugins={[remarkGfm]}>{message.content}</ReactMarkdown>
          {streaming && <span className="ml-0.5 inline-block h-3.5 w-1.5 translate-y-0.5 animate-blink bg-ink-400" />}
        </div>
      )}
      {streaming && message.thinking && <Thought text={message.thinking} />}

      {message.status === 'error' && (
        <div className="mt-2 flex items-start gap-2 rounded-lg border border-brand-100 bg-brand-50 px-3 py-2 text-xs text-brand-700 dark:border-brand-700/40 dark:bg-brand-700/10 dark:text-brand-100">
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
