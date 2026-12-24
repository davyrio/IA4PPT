import { useCallback, useState } from 'react';
import { AlertCircle, Globe, Reply, RotateCcw } from 'lucide-react';
import { useCore } from '../../state/core';
import type { Message as Msg } from '../../state/conversation';
import AttachmentChip from '../../ui/AttachmentChip';
import { CopyButton, Thought, Waiting } from '../../ui/MessageParts';
import { PROSE } from '../../ui/proseClass';
import Sources from '../../ui/Sources';
import ToolUses from '../../ui/ToolUses';
import { draftHtml } from '../html';
import { openReply } from '../mailbox';
import { useOutlook } from '../store';
import { rememberWritten } from '../written';
import Cards from './Cards';
import Markdown from './Markdown';

export default function Message({ message, isLast }: { message: Msg; isLast: boolean }) {
  const { retry, busy, conversation } = useCore();
  const { item, cards, domains } = useOutlook();
  const [error, setError] = useState('');
  const onError = useCallback((m: string) => setError(m), []);
  if (message.role === 'user')
    return (
      <div className="flex animate-fadein flex-col items-end gap-1">
        {!!message.attachments?.length && (
          <div className="flex max-w-[88%] flex-wrap justify-end gap-1">
            {message.attachments.map((a) => (
              <AttachmentChip key={a.id} name={a.name} attachment={a} />
            ))}
          </div>
        )}
        <div className="max-w-[88%] whitespace-pre-wrap break-words rounded-2xl rounded-br-md bg-ink-100 px-3.5 py-2 text-sm leading-relaxed dark:bg-ink-800">{message.content}</div>
      </div>
    );
  const streaming = message.status === 'streaming';
  const empty = !message.content.trim();
  const clean = message.content.replace(/\s*\[m\d+(?:[,;\s]+m\d+)*\]/g, '');
  // Le modèle a pu écrire la réponse ici au lieu de l'ouvrir dans Outlook
  const asked = conversation.messages[conversation.messages.findIndex((m) => m.id === message.id) - 1]?.content ?? '';
  const writes = isLast && !empty && item.kind === 'read' && /répon[ds]|réponse|rédige|reformule/i.test(asked) && !cards[message.id]?.some((c) => c.kind === 'draft');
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
        <div className={`${PROSE} break-words`}>
          <Markdown text={message.content} refs={message.refs} onError={onError} />
        </div>
      )}
      {streaming && message.thinking && <Thought text={message.thinking} />}
      <Cards messageId={message.id} />
      {(message.status === 'error' || error) && (
        <div role="alert" className="mt-2 flex items-start gap-2 rounded-lg border border-danger-100 bg-danger-50 px-3 py-2 text-xs text-danger-700 dark:border-danger-700/40 dark:bg-danger-700/10 dark:text-danger-100">
          <AlertCircle className="mt-0.5 h-3.5 w-3.5 shrink-0" />
          <span className="flex-1">{error || message.error || 'Erreur inconnue'}</span>
        </div>
      )}
      {!streaming && <ToolUses uses={message.tools} streaming={false} />}
      {!streaming && <Sources sources={message.sources} />}
      {message.status === 'stopped' && <p className="mt-1 text-[11px] italic text-ink-400">Réponse interrompue.</p>}
      {!streaming && (
        <div className={`mt-1 flex items-center gap-0.5 ${isLast ? '' : 'opacity-0 transition-opacity focus-within:opacity-100 group-hover:opacity-100'}`}>
          {!empty && <CopyButton text={clean} />}
          {isLast && (
            <button className="icon-btn h-7 w-7" title="Régénérer" onClick={() => void retry()} disabled={busy}>
              <RotateCcw className="h-3.5 w-3.5" />
            </button>
          )}
          {writes && (
            <button className="icon-btn h-7 w-auto gap-1 px-2 text-[11px]" title="Ouvre une réponse au mail affiché avec ce texte" onClick={() => {
              rememberWritten(clean, domains);
              void openReply(draftHtml(clean), false).catch((e) => setError(e instanceof Error ? e.message : String(e)));
            }}>
              <Reply className="h-3.5 w-3.5" /> Répondre avec ce texte
            </button>
          )}
          {message.model && <span className="ml-1 text-[10px] text-ink-400">{message.model}</span>}
        </div>
      )}
    </div>
  );
}
