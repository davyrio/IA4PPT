import { useCallback, useEffect, useRef, useState } from 'react';
import { CalendarClock, CalendarSearch, ClipboardCheck, Focus, Inbox, LucideIcon, MailQuestion, PenLine, Reply, ScrollText, Search, Send, Users } from 'lucide-react';
import { useCore } from '../../state/core';
import Composer from '../../ui/Composer';
import { Logo } from '../../ui/Logo';
import type { OpenItem } from '../mailbox';
import { useOutlook } from '../store';
import ConnectBanner from './ConnectBanner';
import ItemBar from './ItemBar';
import Message from './Message';

interface Quick {
  icon: LucideIcon;
  title: string;
  prompt: string;
  /** Texte à compléter avant l'envoi */
  fill?: boolean;
}
const SORT: Quick = { icon: Inbox, title: 'Trier mes non lus', prompt: 'Trie mes mails non lus.' };
const FIND: Quick = { icon: Search, title: 'Retrouver un mail', prompt: 'Cherche dans ma boîte ', fill: true };
const SLOT: Quick = { icon: CalendarSearch, title: 'Trouver un créneau', prompt: 'Trouve-moi un créneau de 45 minutes avec ', fill: true };
const FOCUS: Quick = { icon: Focus, title: 'Réserver du temps', prompt: 'Propose-moi trois temps de concentration de 2 heures cette semaine ou la suivante.' };
const WRITE: Quick = { icon: Send, title: 'Écrire un mail', prompt: 'Écris un mail à ', fill: true };

const QUICK: Record<OpenItem['kind'], { hello: string; list: Quick[] }> = {
  read: {
    hello: 'Que faire de ce mail ?',
    list: [
      { icon: ScrollText, title: 'Résumer le fil', prompt: 'Résume ce fil : décisions, points ouverts, qui doit quoi.' },
      { icon: Reply, title: 'Préparer une réponse', prompt: 'Prépare une réponse à ce mail.' },
      { icon: MailQuestion, title: 'Ce qu\'on attend de moi', prompt: "Qu'attend-on de moi dans ce fil, et pour quand ?" },
      SORT, FIND,
      { icon: CalendarClock, title: 'Proposer un rendez-vous', prompt: "Propose un rendez-vous d'une heure avec les participants de ce fil." },
    ],
  },
  compose: {
    hello: 'Où en est votre mail ?',
    list: [
      { icon: ClipboardCheck, title: 'Relire avant envoi', prompt: 'Relis mon brouillon : pièce jointe oubliée, destinataires, montants, dates, ton.' },
      { icon: PenLine, title: 'Améliorer le texte', prompt: 'Améliore mon brouillon sans en changer le fond.' },
      { icon: ScrollText, title: 'Raccourcir', prompt: 'Raccourcis mon brouillon de moitié en gardant les demandes et les dates.' },
      { icon: Send, title: 'Rédiger', prompt: 'Rédige ce mail : ', fill: true },
    ],
  },
  event: {
    hello: 'Préparer ce rendez-vous ?',
    list: [
      { icon: Users, title: 'Préparer la réunion', prompt: 'Prépare ce rendez-vous : objet, derniers échanges avec les participants, questions à poser.' },
      { icon: Send, title: 'Écrire aux participants', prompt: 'Écris un mail aux participants de ce rendez-vous pour ', fill: true },
      SLOT, FOCUS,
    ],
  },
  eventCompose: {
    hello: 'Quelle invitation préparer ?',
    list: [
      SLOT,
      { icon: PenLine, title: "Rédiger l'ordre du jour", prompt: "Rédige l'ordre du jour de cette invitation : ", fill: true },
      { icon: ClipboardCheck, title: 'Vérifier les conflits', prompt: 'Vérifie que cet horaire est libre pour moi et pour les participants.' },
    ],
  },
  none: { hello: 'Bonjour, par où commencer ?', list: [SORT, FIND, WRITE, SLOT, FOCUS] },
};
const MOVE: Quick = { icon: CalendarClock, title: 'Proposer un autre créneau', prompt: 'Trouve un autre créneau pour ce rendez-vous, de même durée et avec les mêmes participants, puis prépare ma réponse.' };
const HINT = { read: 'Une question sur ce mail… (/ pour un Skill)', compose: 'Que changer dans ce brouillon ? (/ pour un Skill)', event: 'Une question sur ce rendez-vous… (/ pour un Skill)', eventCompose: 'Décrivez votre invitation… (/ pour un Skill)', none: 'Demandez à InexIA… (/ pour un Skill)' };

export default function ChatView() {
  const { conversation, configured, busy, send } = useCore();
  const { item, setView } = useOutlook();
  const [draft, setDraft] = useState<string | undefined>();
  const clear = useCallback(() => setDraft(undefined), []);
  const scroll = useRef<HTMLDivElement>(null);
  const content = useRef<HTMLDivElement>(null);
  const stick = useRef(true);
  const messages = conversation.messages;
  const empty = !messages.length;
  useEffect(() => {
    stick.current = true;
  }, [messages.length]);
  useEffect(() => {
    if (!content.current) return;
    const o = new ResizeObserver(() => {
      if (scroll.current && stick.current) scroll.current.scrollTop = scroll.current.scrollHeight;
    });
    o.observe(content.current);
    return () => o.disconnect();
  }, [empty]);
  const { hello, list: usual } = QUICK[item.kind];
  // Mail d'invitation : le changement de créneau passe devant
  const list = item.kind === 'read' && item.start ? [MOVE, ...usual.filter((q) => q.title !== 'Proposer un rendez-vous')] : usual;
  const pick = (q: Quick) => (q.fill || !configured ? setDraft(q.prompt) : void send(q.prompt));
  return (
    <div className="flex min-h-0 flex-1 flex-col">
      <div
        ref={scroll}
        className="flex min-h-24 flex-1 flex-col overflow-y-auto"
        onScroll={() => {
          const e = scroll.current;
          if (e) stick.current = e.scrollHeight - e.scrollTop - e.clientHeight < 60;
        }}
      >
        <ConnectBanner />
        {empty ? (
          <div className="flex flex-1 flex-col justify-center px-4 py-6">
            <div className="mb-5 flex flex-col items-center text-center">
              <Logo size={36} />
              <h2 className="mt-3 text-lg font-semibold tracking-tight">{hello}</h2>
              <p className="mt-1 max-w-[280px] text-xs text-ink-500 dark:text-ink-400">InexIA lit, résume et prépare. Vous relisez et vous envoyez.</p>
              {!configured && (
                <button className="btn-secondary mt-3 px-3 py-1.5 text-xs" onClick={() => setView('settings')}>
                  Renseigner la clé du modèle
                </button>
              )}
            </div>
            <div className="grid grid-cols-1 gap-2 min-[340px]:grid-cols-2">
              {list.map((q) => (
                <button key={q.title} disabled={busy} onClick={() => pick(q)} className="flex items-center gap-2 rounded-xl border border-ink-200 px-3 py-2.5 text-left text-xs font-medium text-ink-700 transition-colors hover:border-ink-300 hover:bg-ink-50 dark:border-ink-700 dark:text-ink-200 dark:hover:bg-ink-900">
                  <q.icon className="h-4 w-4 shrink-0 text-brand-500" />
                  {q.title}
                </button>
              ))}
            </div>
          </div>
        ) : (
          <div ref={content} className="space-y-5 px-4 py-4" onPointerDown={() => (stick.current = false)}>
            {messages.map((m) => (
              <Message key={m.id} message={m} isLast={m === messages[messages.length - 1]} />
            ))}
          </div>
        )}
      </div>
      {!empty && !busy && (
        <div className="flex flex-wrap gap-1.5 px-4 pb-1.5">
          {list.slice(0, 3).map((q) => (
            <button key={q.title} onClick={() => pick(q)} className="inline-flex shrink-0 items-center gap-1.5 rounded-full border border-ink-200 bg-white px-3 py-1 text-[11px] text-ink-700 hover:bg-ink-50 dark:border-ink-700 dark:bg-ink-900 dark:text-ink-200 dark:hover:bg-ink-800">
              <q.icon className="h-3.5 w-3.5 text-brand-500" /> {q.title}
            </button>
          ))}
        </div>
      )}
      <ItemBar />
      <Composer draft={draft} onDraftConsumed={clear} placeholder={HINT[item.kind]} />
    </div>
  );
}
