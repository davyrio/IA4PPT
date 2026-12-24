import { ReactNode, useState } from 'react';
import { AlertTriangle, Archive, CalendarPlus, CalendarSearch, Check, Inbox, Loader2, Mail as MailIcon, PenLine, Reply, Search, Undo2 } from 'lucide-react';
import { useCore } from '../../state/core';
import { act, ewsId, getMessage, undo } from '../api';
import { ACTION_LABEL, Card, Group, REPEAT_LABEL } from '../cards';
import { draftHtml, plainText } from '../html';
import { fillEvent, fillMessage, insertHtml, openEvent, openNew, openReply } from '../mailbox';
import { STYLE_MAX } from '../prefs';
import { hour, localDate, longDate } from '../slots';
import { useOutlook } from '../store';
import type { Mail } from '../types';

type Of<K extends Card['kind']> = Extract<Card, { kind: K }>;
type Patch<K extends Card['kind']> = (p: Partial<Of<K>>) => void;
const errorText = (e: unknown) => (e instanceof Error ? e.message : String(e));
const BTN = 'inline-flex items-center gap-1.5 rounded-lg border border-ink-200 bg-white px-2.5 py-1.5 text-xs font-medium text-ink-700 hover:bg-ink-50 disabled:opacity-50 dark:border-ink-700 dark:bg-ink-900 dark:text-ink-200 dark:hover:bg-ink-800';
const MAIN = 'btn-primary px-3 py-1.5 text-xs';

/** Une action à la fois par carte, avec son erreur. */
function useTask() {
  const [state, setState] = useState<{ busy?: string; error?: string; done?: string }>({});
  const run = async (busy: string, f: () => Promise<string | void> | string | void) => {
    setState({ busy });
    try {
      setState({ done: (await f()) || undefined });
    } catch (e) {
      setState({ error: errorText(e) });
    }
  };
  return { ...state, run };
}
type Task = ReturnType<typeof useTask>;

function Frame({ icon: Icon, title, children }: { icon: typeof MailIcon; title: string; children: ReactNode }) {
  return (
    <section className="mt-2 overflow-hidden rounded-xl border border-ink-200 text-xs dark:border-ink-700" aria-label={title}>
      <h3 className="flex items-center gap-1.5 border-b border-ink-100 bg-ink-50 px-3 py-2 text-[12px] font-semibold dark:border-ink-800 dark:bg-ink-900">
        <Icon className="h-3.5 w-3.5 shrink-0 text-brand-500" /> {title}
      </h3>
      <div className="space-y-2 px-3 py-2.5">{children}</div>
    </section>
  );
}

const Outcome = ({ task }: { task: Task }) => (
  <>
    {task.error && (
      <p role="alert" className="text-danger-700 dark:text-danger-100">
        {task.error}
      </p>
    )}
    {task.done && (
      <p role="status" className="flex items-center gap-1 text-emerald-700 dark:text-emerald-300">
        <Check className="h-3.5 w-3.5 shrink-0" /> {task.done}
      </p>
    )}
  </>
);

const Notes = ({ notes }: { notes: string[] }) =>
  notes.length ? (
    <ul className="space-y-1 rounded-lg bg-amber-50 px-2.5 py-2 text-amber-900 dark:bg-amber-500/10 dark:text-amber-200">
      {notes.map((n) => (
        <li key={n} className="flex gap-1.5">
          <AlertTriangle className="mt-0.5 h-3 w-3 shrink-0" /> <span className="min-w-0 break-words">{n}</span>
        </li>
      ))}
    </ul>
  ) : null;

function MailLine({ mail, reason, onError }: { mail: Mail; reason?: string; onError: (m: string) => void }) {
  const { show } = useOutlook();
  return (
    <button className="min-w-0 flex-1 text-left hover:underline" title="Ouvrir le mail" onClick={() => show(mail.id, mail.webLink).catch((e) => onError(errorText(e)))}>
      <span className="block truncate font-medium text-ink-800 dark:text-ink-100">{mail.subject}</span>
      <span className="block truncate text-[11px] text-ink-500">
        {mail.from.name || mail.from.address}
        {mail.at && `, ${longDate(mail.at)}`}
      </span>
      {reason && <span className="block text-[11px] text-ink-600 dark:text-ink-300">{reason}</span>}
    </button>
  );
}

function DraftCard({ card }: { card: Of<'draft'> }) {
  const { item } = useOutlook();
  const task = useTask();
  const [subject, setSubject] = useState(card.subjects[0] ?? '');
  const html = draftHtml(card.body);
  const composing = item.kind === 'compose' || item.kind === 'eventCompose';
  const all = card.mode === 'replyAll';
  const title = { new: 'Nouveau mail', reply: 'Réponse', replyAll: 'Réponse à tous', forward: 'Transfert', edit: 'Texte proposé' }[card.mode];
  /** Outlook ne répond qu'au mail ouvert : vérifié au moment du clic, l'utilisateur a pu en changer. */
  const reply = async () => {
    if (item.kind !== 'read' || !item.id || (await getMessage(item.id)).id !== card.mail!.id) throw new Error('Ouvrez d\'abord le mail concerné dans Outlook, puis cliquez de nouveau.');
    openReply(html, all);
    return 'Réponse ouverte dans Outlook : relisez, puis envoyez.';
  };
  const create = async () => {
    const attach = card.mode === 'forward' ? { ewsId: await ewsId(card.mail!.id), name: card.mail!.subject } : undefined;
    openNew({ to: card.to, cc: card.cc, subject, html, attach });
    return 'Mail ouvert dans Outlook : relisez, puis envoyez.';
  };
  const isReply = card.mode === 'reply' || all;
  return (
    <Frame icon={PenLine} title={title}>
      {card.mail && <p className="truncate text-ink-500">{card.mode === 'forward' ? 'Mail transféré' : 'En réponse à'} : {card.mail.subject}</p>}
      {(card.to.length > 0 || card.cc.length > 0) && (
        <p className="break-words text-ink-600 dark:text-ink-300">
          {isReply && 'À ajouter vous-même. '}
          {card.to.length > 0 && `À : ${card.to.join(', ')}`}
          {card.cc.length > 0 && ` Copie : ${card.cc.join(', ')}`}
        </p>
      )}
      {!isReply && card.subjects.length > 0 && (
        <fieldset className="space-y-1">
          <legend className="mb-1 text-ink-500">Objet</legend>
          {card.subjects.map((s) => (
            <label key={s} className="flex items-start gap-2">
              {card.subjects.length > 1 && <input type="radio" name={card.id} className="mt-0.5 accent-brand-500" checked={subject === s} onChange={() => setSubject(s)} />}
              <span className="font-medium">{s}</span>
            </label>
          ))}
        </fieldset>
      )}
      <div className="max-h-72 overflow-y-auto rounded-lg border border-ink-100 px-3 py-2 text-[13px] leading-relaxed dark:border-ink-800 [&_li]:ml-4 [&_ol]:list-decimal [&_p]:my-2 [&_span]:text-ink-900 [&_ul]:list-disc" dangerouslySetInnerHTML={{ __html: html }} />
      {card.points.length > 0 && (
        <div>
          <p className="font-medium">À vérifier</p>
          <ul className="ml-4 list-disc text-ink-600 dark:text-ink-300">
            {card.points.map((p) => (
              <li key={p}>{p}</li>
            ))}
          </ul>
        </div>
      )}
      <Notes notes={card.notes} />
      <div className="flex flex-wrap gap-1.5">
        {isReply && (
          <button className={MAIN} disabled={!!task.busy} onClick={() => void task.run('open', reply)}>
            <Reply className="h-3.5 w-3.5" /> {all ? 'Répondre à tous dans Outlook' : 'Répondre dans Outlook'}
          </button>
        )}
        {(card.mode === 'new' || card.mode === 'forward') && (
          <button className={composing ? BTN : MAIN} disabled={!!task.busy} onClick={() => void task.run('open', create)}>
            <MailIcon className="h-3.5 w-3.5" /> Ouvrir dans Outlook
          </button>
        )}
        {composing && (
          <button className={card.mode === 'forward' ? BTN : MAIN} disabled={!!task.busy} title="Remplace le texte sélectionné ; sans sélection, insère au curseur" onClick={() => void task.run('insert', async () => { await insertHtml(html); return 'Texte inséré dans votre brouillon.'; })}>
            <PenLine className="h-3.5 w-3.5" /> Insérer dans le brouillon
          </button>
        )}
        {item.kind === 'compose' && (subject || card.to.length > 0 || card.cc.length > 0) && (
          <button className={BTN} disabled={!!task.busy} onClick={() => void task.run('fill', async () => { await fillMessage(subject, card.to, card.cc); return 'Objet et destinataires repris.'; })}>
            Reprendre l'objet{card.to.length + card.cc.length > 0 && ' et les destinataires'}
          </button>
        )}
        <button className={BTN} onClick={() => void task.run('copy', async () => { await navigator.clipboard.writeText(plainText(card.body)); return 'Texte copié.'; })}>
          Copier
        </button>
      </div>
      {composing && <p className="text-[11px] text-ink-500">Le texte remplace votre sélection ; sans sélection, il s'insère au curseur.</p>}
      <Outcome task={task} />
    </Frame>
  );
}

function ActionCard({ card, patch }: { card: Of<'action'>; patch: Patch<'action'> }) {
  const task = useTask();
  const [off, setOff] = useState<Set<string>>(new Set());
  const [verb, one, many] = ACTION_LABEL[card.action];
  const chosen = card.mails.filter((m) => !off.has(m.id));
  const n = chosen.length;
  const plural = (k: number) => `${k} mail${k > 1 ? 's' : ''}`;
  const confirm = async () => {
    const r = await act(card.action, chosen.map((m) => m.id), card.folder?.id);
    patch({ entry: r.entry, failed: r.failed.length });
    if (!r.entry) throw new Error(r.failed[0]?.error ?? 'Rien n\'a été fait.');
  };
  const back = async () => {
    const r = await undo(card.entry!.id);
    if (r.failed.length) throw new Error(`${plural(r.failed.length)} non rétabli${r.failed.length > 1 ? 's' : ''} : ${r.failed[0].error}`);
    patch({ entry: undefined, failed: 0 });
    return 'Action annulée : les mails sont revenus à leur état d\'origine.';
  };
  return (
    <Frame icon={Archive} title={`${verb} : ${plural(card.mails.length)}${card.folder ? ` vers ${card.folder.path}` : ''}`}>
      {card.reason && <p className="text-ink-600 dark:text-ink-300">{card.reason}</p>}
      <ul className="max-h-60 space-y-1.5 overflow-y-auto">
        {card.mails.map((m) => (
          <li key={m.id} className="flex items-start gap-2">
            {!card.entry && <input type="checkbox" className="mt-0.5 accent-brand-500" aria-label={`Inclure « ${m.subject} »`} checked={!off.has(m.id)} onChange={() => setOff((s) => { const x = new Set(s); if (!x.delete(m.id)) x.add(m.id); return x; })} />}
            <MailLine mail={m} onError={(e) => void task.run('', () => { throw new Error(e); })} />
          </li>
        ))}
      </ul>
      {card.entry ? (
        <div className="flex flex-wrap items-center gap-2">
          <p role="status" className="flex items-center gap-1 text-emerald-700 dark:text-emerald-300">
            <Check className="h-3.5 w-3.5" /> {plural(card.entry.items.length)} {card.entry.items.length > 1 ? many : one}
            {card.failed ? `, ${card.failed} en échec` : ''}.
          </p>
          <button className={BTN} disabled={!!task.busy} onClick={() => void task.run('undo', back)}>
            <Undo2 className="h-3.5 w-3.5" /> Annuler
          </button>
        </div>
      ) : (
        <button className={MAIN} disabled={!!task.busy || !n} onClick={() => void task.run('do', confirm)}>
          {task.busy === 'do' && <Loader2 className="h-3.5 w-3.5 animate-spin" />} {verb} {n > 1 ? `ces ${n} mails` : n ? 'ce mail' : ''}
        </button>
      )}
      <Outcome task={task} />
    </Frame>
  );
}

const GROUPS: [Group, string][] = [
  ['vous', 'À traiter par vous'],
  ['assistant', 'InexIA peut préparer la suite'],
  ['bruit', 'À archiver'],
];

function TriageCard({ card, patch }: { card: Of<'triage'>; patch: Patch<'triage'> }) {
  const { send, busy } = useCore();
  const { mailOf } = useOutlook();
  const task = useTask();
  const [off, setOff] = useState<Set<string>>(new Set());
  const [last, setLast] = useState<{ id: string; ids: string[] } | null>(null);
  const rows = card.rows.filter((r) => !card.gone.includes(r.mail.id));
  const noise = rows.filter((r) => r.group === 'bruit' && !off.has(r.mail.id)).map((r) => r.mail.id);
  const onError = (e: string) => void task.run('', () => { throw new Error(e); });
  const archive = async () => {
    const r = await act('archive', noise);
    if (!r.entry) throw new Error(r.failed[0]?.error ?? "Rien n'a été archivé.");
    patch({ gone: [...card.gone, ...r.done] });
    setLast({ id: r.entry.id, ids: r.done });
    return `${r.done.length} mail${r.done.length > 1 ? 's' : ''} archivé${r.done.length > 1 ? 's' : ''}${r.failed.length ? `, ${r.failed.length} en échec` : ''}.`;
  };
  const back = async () => {
    const r = await undo(last!.id);
    patch({ gone: card.gone.filter((x) => !r.done.includes(x)) });
    setLast(null);
    if (r.failed.length) throw new Error(`${r.failed.length} mail(s) non rétabli(s).`);
    return 'Archivage annulé.';
  };
  return (
    <Frame icon={Inbox} title={`Tri : ${card.scope}`}>
      {GROUPS.map(([g, title]) => {
        const l = rows.filter((r) => r.group === g);
        if (!l.length) return null;
        return (
          <div key={g}>
            <p className="mb-1 font-semibold">
              {title} <span className="font-normal text-ink-400">{l.length}</span>
            </p>
            <ul className="space-y-1.5">
              {l.map(({ mail, reason }) => (
                <li key={mail.id} className="flex items-start gap-2">
                  {g === 'bruit' && <input type="checkbox" className="mt-0.5 accent-brand-500" aria-label={`Archiver « ${mail.subject} »`} checked={!off.has(mail.id)} onChange={() => setOff((s) => { const x = new Set(s); if (!x.delete(mail.id)) x.add(mail.id); return x; })} />}
                  <MailLine mail={mail} reason={reason} onError={onError} />
                  {g === 'assistant' && (
                    <button className={BTN} disabled={busy} onClick={() => {
                      const ref = Array.from({ length: 200 }, (_, i) => `m${i + 1}`).find((r) => mailOf(r)?.id === mail.id);
                      void send(`Prépare la suite à donner au mail [${ref}].`);
                    }}>
                      Préparer
                    </button>
                  )}
                </li>
              ))}
            </ul>
            {g === 'bruit' && (
              <button className={`${MAIN} mt-2`} disabled={!!task.busy || !noise.length} onClick={() => void task.run('archive', archive)}>
                {task.busy === 'archive' ? <Loader2 className="h-3.5 w-3.5 animate-spin" /> : <Archive className="h-3.5 w-3.5" />} Archiver {noise.length > 1 ? `ces ${noise.length} mails` : 'ce mail'}
              </button>
            )}
          </div>
        );
      })}
      {last && (
        <button className={BTN} disabled={!!task.busy} onClick={() => void task.run('undo', back)}>
          <Undo2 className="h-3.5 w-3.5" /> Annuler l'archivage
        </button>
      )}
      <Outcome task={task} />
      {card.criteria && <p className="border-t border-ink-100 pt-2 text-[11px] text-ink-500 dark:border-ink-800">Critères : {card.criteria}</p>}
    </Frame>
  );
}

function EventCard({ card }: { card: Of<'event'> }) {
  const { item } = useOutlook();
  const task = useTask();
  const event = { subject: card.subject, start: new Date(card.start), end: new Date(card.end), people: card.people, place: card.place, body: plainText(card.body) };
  const until = card.repeat?.until ? localDate(card.repeat.until, true) : undefined;
  return (
    <Frame icon={CalendarPlus} title={card.focus ? 'Temps de concentration' : 'Invitation'}>
      <p className="text-[13px] font-medium">{card.subject}</p>
      <p>
        {longDate(card.start)} à {hour(card.end)}
        {card.place && `, ${card.place}`}
      </p>
      {card.repeat && <p>Se répète {REPEAT_LABEL[card.repeat.every]}{until ? ` jusqu'au ${longDate(until, false)}` : ''}</p>}
      {card.people.length > 0 && <p className="break-words text-ink-600 dark:text-ink-300">Avec {card.people.join(', ')}</p>}
      {card.body && <p className="max-h-40 overflow-y-auto whitespace-pre-line rounded-lg border border-ink-100 px-2.5 py-2 dark:border-ink-800">{plainText(card.body)}</p>}
      <Notes notes={[...card.conflicts.map((c) => `Conflit : ${c}`), ...card.notes, ...(card.repeat && item.kind !== 'eventCompose' ? ["Outlook n'accepte la répétition que dans l'invitation ouverte : ouvrez-la, affichez InexIA dans sa fenêtre et demandez-y la même invitation, ou réglez la répétition vous-même."] : [])]} />
      {item.kind === 'eventCompose' ? (
        <button className={MAIN} disabled={!!task.busy} onClick={() => void task.run('fill', async () => { await fillEvent(event, card.repeat && { every: card.repeat.every, until }); return 'Invitation remplie : relisez, puis envoyez.'; })}>
          Remplir cette invitation
        </button>
      ) : (
        <button className={MAIN} disabled={!!task.busy} onClick={() => void task.run('open', () => { openEvent(event); return `Ouvert dans Outlook : relisez, puis ${card.people.length ? 'envoyez' : 'enregistrez'}.`; })}>
          <CalendarPlus className="h-3.5 w-3.5" /> Ouvrir dans Outlook
        </button>
      )}
      <Outcome task={task} />
    </Frame>
  );
}

function StyleCard({ card, patch }: { card: Of<'style'>; patch: Patch<'style'> }) {
  const { prefs, setPrefs } = useOutlook();
  const task = useTask();
  const field = (k: 'general' | 'clients' | 'colleagues', label: string) => (
    <label className="block">
      <span className="font-medium">{label}</span>
      <textarea className="field mt-1 min-h-20 text-xs" maxLength={STYLE_MAX} value={card[k]} onChange={(e) => patch({ [k]: e.target.value, saved: false })} />
    </label>
  );
  return (
    <Frame icon={PenLine} title="Votre style de rédaction">
      {card.findings.length > 0 && (
        <ul className="ml-4 list-disc text-ink-600 dark:text-ink-300">
          {card.findings.map((f) => (
            <li key={f}>{f}</li>
          ))}
        </ul>
      )}
      {field('general', 'En général')}
      {field('clients', 'Avec les clients')}
      {field('colleagues', 'Avec les collègues')}
      <details>
        <summary className="cursor-pointer text-ink-500">Mails analysés ({card.mails.length})</summary>
        <ul className="mt-1.5 max-h-40 space-y-1.5 overflow-y-auto">
          {card.mails.map((m) => (
            <li key={m.id} className="flex">
              <MailLine mail={m} onError={(e) => void task.run('', () => { throw new Error(e); })} />
            </li>
          ))}
        </ul>
      </details>
      <button className={MAIN} disabled={!!task.busy || card.saved} onClick={() => void task.run('save', async () => { await setPrefs({ ...prefs, style: { general: card.general.trim(), clients: card.clients.trim(), colleagues: card.colleagues.trim() } }); patch({ saved: true }); return 'Style enregistré. Vous le retrouvez dans les réglages.'; })}>
        Enregistrer ce style
      </button>
      <Outcome task={task} />
    </Frame>
  );
}

const Trace = ({ icon: Icon, children }: { icon: typeof Search; children: ReactNode }) => (
  <p className="mt-1.5 flex items-start gap-1.5 text-[11px] text-ink-500">
    <Icon className="mt-0.5 h-3 w-3 shrink-0" /> <span className="min-w-0 break-words">{children}</span>
  </p>
);

/** Cartes d'une réponse : recherches et agendas consultés, puis propositions. */
export default function Cards({ messageId }: { messageId: string }) {
  const { cards, patchCard } = useOutlook();
  return (
    <>
      {(cards[messageId] ?? []).map((c) => {
        const patch = (p: object) => patchCard(messageId, c.id, (x) => ({ ...x, ...p }) as Card);
        if (c.kind === 'draft') return <DraftCard key={c.id} card={c} />;
        if (c.kind === 'action') return <ActionCard key={c.id} card={c} patch={patch} />;
        if (c.kind === 'triage') return <TriageCard key={c.id} card={c} patch={patch} />;
        if (c.kind === 'event') return <EventCard key={c.id} card={c} />;
        if (c.kind === 'style') return <StyleCard key={c.id} card={c} patch={patch} />;
        if (c.kind === 'search')
          return (
            <Trace key={c.id} icon={Search}>
              Recherché : {c.text}. {c.count ? `${c.count} mail${c.count > 1 ? 's' : ''}${c.more ? ' affichés, il y en a d\'autres' : ''}.` : <strong className="font-semibold text-ink-700 dark:text-ink-200">Rien trouvé.</strong>}
            </Trace>
          );
        return (
          <Trace key={c.id} icon={CalendarSearch}>
            {c.text}.{c.unread.length > 0 && <strong className="font-semibold text-amber-700 dark:text-amber-300"> {c.unread.join(' ; ')}.</strong>}
          </Trace>
        );
      })}
    </>
  );
}
