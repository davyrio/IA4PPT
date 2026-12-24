import type { Person } from './types';

/** Élément ouvert dans Outlook, et ce que le volet peut y écrire (Office.js). */
export interface OpenItem {
  kind: 'read' | 'compose' | 'event' | 'eventCompose' | 'none';
  /** Change quand l'utilisateur passe à un autre élément */
  key: string;
  /** Identifiant pour Microsoft Graph (mail ou rendez-vous enregistré) */
  id?: string;
  subject: string;
  from?: Person;
  people: Person[];
  start?: string;
  end?: string;
  place?: string;
}
export const NOTHING: OpenItem = { kind: 'none', key: '', subject: '', people: [] };

type Any = Record<string, unknown>;
type Async<T> = { getAsync: (...a: unknown[]) => void } & { _t?: T };

// Essais hors d'Outlook, en développement seulement (voir dev.ts)
let fakeBox: Office.Mailbox | undefined;
export const useFakeMailbox = (m: Office.Mailbox) => void (fakeBox = import.meta.env.DEV ? m : undefined);
export const mailbox = (): Office.Mailbox | undefined => (typeof Office !== 'undefined' ? Office.context?.mailbox : undefined) ?? fakeBox;

/** Appel Office en promesse. */
const call = <T>(f: (cb: (r: Office.AsyncResult<T>) => void) => void) =>
  new Promise<T>((resolve, reject) => f((r) => (String(r.status) === 'succeeded' ? resolve(r.value) : reject(new Error(r.error?.message || 'Outlook a refusé cette action.')))));
const value = async <T>(field: unknown, empty: T): Promise<T> => {
  const f = field as Async<T> | undefined;
  if (typeof f?.getAsync !== 'function') return (field as T) ?? empty;
  return call<T>((cb) => f.getAsync(cb)).catch(() => empty);
};
const people = (l: unknown): Person[] => (Array.isArray(l) ? (l as Any[]).map((p) => ({ name: String(p.displayName ?? ''), address: String(p.emailAddress ?? '').toLowerCase() })).filter((p) => p.address) : []);
const iso = (d: unknown) => (d instanceof Date && !Number.isNaN(d.getTime()) ? d.toISOString() : undefined);
const restId = (id: unknown) => (typeof id === 'string' && id ? (mailbox()!.convertToRestId?.(id, 'v2.0' as Office.MailboxEnums.RestVersion) ?? id) : undefined);

export async function readItem(): Promise<OpenItem> {
  const item = mailbox()?.item as unknown as Any | null | undefined;
  // Volet épinglé sans élément choisi : pas d'élément
  if (!item) return NOTHING;
  const compose = typeof (item.subject as Async<string>)?.getAsync === 'function';
  const id = restId(item.itemId);
  const subject = await value(item.subject, '');
  if (item.itemType === 'appointment') {
    const [required, optional, start, end] = await Promise.all([value(item.requiredAttendees, []), value(item.optionalAttendees, []), value<unknown>(item.start, undefined), value<unknown>(item.end, undefined)]);
    const org = compose ? undefined : people([item.organizer])[0];
    return { kind: compose ? 'eventCompose' : 'event', key: id ?? 'evenement', id, subject, from: org, people: [...people(required), ...people(optional)], start: iso(start), end: iso(end) };
  }
  const [to, cc] = await Promise.all([value(item.to, []), value(item.cc, [])]);
  // Invitation reçue, réponse ou annulation : Outlook donne aussi l'horaire du rendez-vous
  const meeting = !compose && /^IPM\.Schedule\.Meeting/i.test(String(item.itemClass ?? ''));
  const when = meeting ? { start: iso(item.start), end: iso(item.end), place: typeof item.location === 'string' ? item.location : undefined } : {};
  return { ...when, kind: compose ? 'compose' : 'read', key: id ?? 'brouillon', id, subject, from: compose ? undefined : people([item.from])[0], people: [...people(to), ...people(cc)] };
}

/** Volet épinglé : prévient quand l'utilisateur ouvre un autre élément. */
export function onItemChange(f: () => void): () => void {
  const m = mailbox();
  const type = 'olkItemSelectedChanged' as unknown as Office.EventType;
  try {
    m?.addHandlerAsync?.((typeof Office !== 'undefined' && Office.EventType?.ItemChanged) || type, f);
  } catch {
    /* volet non épinglable : l'élément ne change pas */
  }
  return () => {
    try {
      m?.removeHandlerAsync?.((typeof Office !== 'undefined' && Office.EventType?.ItemChanged) || type);
    } catch {
      /* rien à retirer */
    }
  };
}

/** Prévient quand le volet est ouvert par « Régler ce contrôle », dans l'alerte à l'envoi (outlook-envoi.js). */
export function onSendSettings(f: () => void): () => void {
  const item = mailbox()?.item as unknown as Office.MessageCompose | undefined;
  if (typeof item?.getInitializationContextAsync !== 'function') return () => {};
  const read = () =>
    item.getInitializationContextAsync((r) => {
      if (String(r.status) === 'succeeded' && /"reglages-envoi"/.test(typeof r.value === 'string' ? r.value : JSON.stringify(r.value ?? ''))) f();
    });
  read();
  // Volet déjà ouvert : Outlook ne le recharge pas
  const type = typeof Office !== 'undefined' ? Office.EventType?.InitializationContextChanged : undefined;
  try {
    if (type) item.addHandlerAsync?.(type, read);
  } catch {
    /* version d'Outlook sans cet événement : lu à l'ouverture seulement */
  }
  return () => {
    try {
      if (type) item.removeHandlerAsync?.(type);
    } catch {
      /* rien à retirer */
    }
  };
}

const HTML = 'html' as unknown as Office.CoercionType;
const itemOf = () => mailbox()?.item as unknown as Office.MessageCompose & Office.AppointmentCompose;

/** Brouillon ou invitation en cours : texte HTML, pièces jointes, sélection. */
export async function readCompose(): Promise<{ html: string; files: string[] }> {
  const item = itemOf();
  const html = await call<string>((cb) => item.body.getAsync(HTML, cb));
  const files = item.getAttachmentsAsync ? await call<Office.AttachmentDetailsCompose[]>((cb) => item.getAttachmentsAsync(cb)).catch(() => []) : [];
  return { html, files: files.filter((f) => !f.isInline).map((f) => f.name) };
}

/** Texte d'un rendez-vous ouvert en lecture. */
export const readBody = () => call<string>((cb) => (mailbox()!.item as Office.AppointmentRead).body.getAsync(HTML, cb));

/** Remplace la sélection, sinon insère au curseur. */
export const insertHtml = (html: string) => call<void>((cb) => itemOf().body.setSelectedDataAsync(html, { coercionType: HTML }, cb));

export async function fillMessage(subject: string | undefined, to: string[], cc: string[]) {
  const item = itemOf();
  if (subject) await call<void>((cb) => item.subject.setAsync(subject, cb));
  if (to.length) await call<void>((cb) => item.to.addAsync(to, cb));
  if (cc.length) await call<void>((cb) => item.cc.addAsync(cc, cb));
}

/** Limite d'Outlook pour le texte d'une fenêtre ouverte par un complément. */
const MAX_BODY = 32_000;
const fits = (s: string) => {
  if (s.length > MAX_BODY) throw new Error("Texte trop long pour être ouvert par Outlook : copiez-le, puis collez-le dans votre mail.");
  return s;
};
const needBox = () => {
  const m = mailbox();
  if (!m) throw new Error("Ouvrez InexIA dans Outlook pour faire cette action.");
  return m;
};

/** Ouvre la réponse avec son texte ; la forme asynchrone (Outlook récent) dit si Outlook a refusé. */
export async function openReply(html: string, all: boolean) {
  const item = needBox().item as Office.MessageRead;
  const form = { htmlBody: fits(html) };
  if (typeof item.displayReplyFormAsync === 'function') return call<void>((cb) => (all ? item.displayReplyAllFormAsync(form, cb) : item.displayReplyFormAsync(form, cb)));
  if (all) item.displayReplyAllForm(form);
  else item.displayReplyForm(form);
}

/** Nouveau mail ; `attach` : mail joint en entier (transfert). */
export function openNew(o: { to: string[]; cc: string[]; subject: string; html: string; attach?: { ewsId: string; name: string } }) {
  needBox().displayNewMessageForm({
    toRecipients: o.to,
    ccRecipients: o.cc,
    subject: o.subject.slice(0, 255),
    htmlBody: fits(o.html),
    ...(o.attach ? { attachments: [{ type: 'item', itemId: o.attach.ewsId, name: o.attach.name }] } : {}),
  });
}

export interface NewEvent {
  subject: string;
  start: Date;
  end: Date;
  people: string[];
  place: string;
  body: string;
}
export function openEvent(e: NewEvent) {
  needBox().displayNewAppointmentForm({ requiredAttendees: e.people, optionalAttendees: [], start: e.start, end: e.end, location: e.place, resources: [], subject: e.subject.slice(0, 255), body: fits(e.body) } as unknown as Office.AppointmentForm);
}

/** Remplit l'invitation déjà ouverte, répétition comprise (Outlook ne la permet qu'ici). */
export async function fillEvent(e: NewEvent, repeat?: { every: 'day' | 'week' | 'month'; until?: Date }) {
  const item = itemOf();
  await call<void>((cb) => item.subject.setAsync(e.subject.slice(0, 255), cb));
  await call<void>((cb) => item.start.setAsync(e.start, cb));
  await call<void>((cb) => item.end.setAsync(e.end, cb));
  if (e.place) await call<void>((cb) => item.location.setAsync(e.place, cb));
  if (e.people.length) await call<void>((cb) => item.requiredAttendees.addAsync(e.people, cb));
  if (e.body) await insertHtml(e.body.split('\n').map((l) => l.replace(/&/g, '&amp;').replace(/</g, '&lt;')).join('<br>'));
  if (!repeat) return;
  if (!item.recurrence?.setAsync) throw new Error('Répétition non prise en charge ici : réglez-la dans l\'invitation.');
  const pad = (n: number) => String(n).padStart(2, '0');
  const day = (d: Date) => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
  const time = new (Office as unknown as { SeriesTime: new () => Office.SeriesTime }).SeriesTime();
  time.setStartDate(day(e.start));
  if (repeat.until) time.setEndDate(day(repeat.until));
  time.setStartTime(e.start.getHours(), e.start.getMinutes());
  time.setDuration(Math.round((e.end.getTime() - e.start.getTime()) / 60_000));
  const days = ['sun', 'mon', 'tue', 'wed', 'thu', 'fri', 'sat'];
  const rule =
    repeat.every === 'day'
      ? { recurrenceType: 'weekday', recurrenceProperties: {} }
      : repeat.every === 'week'
        ? { recurrenceType: 'weekly', recurrenceProperties: { interval: 1, days: [days[e.start.getDay()]], firstDayOfWeek: 'mon' } }
        : { recurrenceType: 'monthly', recurrenceProperties: { interval: 1, dayOfMonth: e.start.getDate() } };
  await call<void>((cb) => item.recurrence.setAsync({ ...rule, seriesTime: time } as unknown as Office.Recurrence, cb));
}

/** Ouvre un mail dans Outlook ; faux si ce n'est pas possible ici. */
export function openMail(ewsId: string): boolean {
  const m = mailbox();
  if (!m?.displayMessageForm || !ewsId) return false;
  m.displayMessageForm(ewsId);
  return true;
}

export const myAddress = () => mailbox()?.userProfile?.emailAddress?.toLowerCase() ?? '';
