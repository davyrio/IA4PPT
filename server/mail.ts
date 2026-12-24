import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import type { ActionResult, Agenda, CalendarEvent, Folder, JournalEntry, Mail, MailAction, MailFile, MailList, Meeting, Person, Schedule } from '../src/outlook/types.ts';
import { HttpError } from './connectors.ts';
import { graph, userOf } from './microsoft.ts';
import { DATA_DIR, readRules } from './store.ts';
import { open, seal } from './vault.ts';

/**
 * Boîte et agenda de l'utilisateur, lus par Microsoft Graph en son nom (/api/mail/…).
 * Rien n'est envoyé ni supprimé définitivement d'ici. Les actions sur la boîte respectent les règles
 * de l'administration, se notent dans un journal chiffré et s'annulent.
 */

const FIELDS = 'id,conversationId,subject,from,toRecipients,ccRecipients,receivedDateTime,bodyPreview,isRead,flag,hasAttachments,importance,parentFolderId,webLink';
const MAX_FILE = 15 * 1024 * 1024;
const MAX_HTML = 400_000;

type G = Record<string, unknown>;
type Address = { emailAddress?: { name?: string; address?: string } };
const person = (a?: Address): Person => ({ name: a?.emailAddress?.name ?? '', address: (a?.emailAddress?.address ?? '').toLowerCase() });
const people = (l: unknown): Person[] => (Array.isArray(l) ? l.map((a) => person(a as Address)) : []);
const enc = encodeURIComponent;

/** Identifiant venu du volet : jamais un morceau de chemin. */
function idOf(v: unknown): string {
  const s = String(v ?? '');
  if (!/^[\w\-=+/]{10,600}$/.test(s)) throw new HttpError(400, 'Identifiant de mail invalide.');
  return enc(s);
}
const dateOf = (v: string | null): string | undefined => {
  if (!v) return undefined;
  const d = new Date(v);
  if (Number.isNaN(d.getTime())) throw new HttpError(400, `Date invalide : ${v.slice(0, 40)}`);
  return d.toISOString();
};
const countOf = (v: string | null, def: number, max: number) => Math.min(max, Math.max(1, Math.round(Number(v)) || def));

function mail(m: G): Mail {
  const body = (m.uniqueBody ?? m.body) as { content?: string } | undefined;
  return {
    id: String(m.id),
    conversationId: String(m.conversationId ?? ''),
    subject: String(m.subject ?? '') || '(sans objet)',
    from: person(m.from as Address),
    to: people(m.toRecipients),
    cc: people(m.ccRecipients),
    at: String(m.receivedDateTime ?? ''),
    preview: String(m.bodyPreview ?? '').slice(0, 255),
    unread: m.isRead === false,
    flagged: (m.flag as { flagStatus?: string } | undefined)?.flagStatus === 'flagged',
    hasFiles: m.hasAttachments === true,
    important: m.importance === 'high',
    folderId: String(m.parentFolderId ?? ''),
    webLink: String(m.webLink ?? ''),
    ...(body?.content !== undefined ? { html: body.content.slice(0, MAX_HTML) } : {}),
    ...(Array.isArray(m.attachments) ? { files: (m.attachments as G[]).map(file) } : {}),
  };
}

function file(a: G): MailFile {
  const type = String(a['@odata.type'] ?? '');
  return { id: String(a.id), name: String(a.name ?? 'Pièce jointe'), type: String(a.contentType ?? ''), size: Number(a.size) || 0, inline: a.isInline === true, kind: /itemAttachment/i.test(type) ? 'mail' : /referenceAttachment/i.test(type) ? 'link' : 'file' };
}

/** Rendez-vous des invitations : une lecture de plus par mail concerné, sans gêner celle du fil si elle échoue. */
async function meetings(sid: string, raw: G[]): Promise<Map<string, Meeting>> {
  const found = new Map<string, Meeting>();
  await each(raw.filter((m) => /eventMessage/i.test(String(m['@odata.type'] ?? ''))).slice(-10), async (m) => {
    try {
      const e = (await graph<G>(sid, `/me/messages/${enc(String(m.id))}?$expand=microsoft.graph.eventMessage/event`)).event as G | undefined;
      if (!e?.start) return;
      found.set(String(m.id), { subject: String(e.subject ?? ''), start: iso(e.start), end: iso(e.end), allDay: e.isAllDay === true, location: String((e.location as { displayName?: string })?.displayName ?? ''), organizer: person(e.organizer as Address), attendees: people(e.attendees) });
    } catch {
      /* rendez-vous retiré de l'agenda : le mail se lit quand même */
    }
  });
  return found;
}

async function message(sid: string, id: string): Promise<Mail> {
  const raw = await graph<G>(sid, `/me/messages/${id}?$select=${FIELDS},body&${FILES}`);
  const meeting = (await meetings(sid, [raw])).get(String(raw.id));
  return { ...mail(raw), ...(meeting ? { meeting } : {}) };
}

const list = (r: G): MailList => ({ mails: ((r.value as G[]) ?? []).map(mail), more: !!r['@odata.nextLink'] });
const FILES = '$expand=attachments($select=id,name,contentType,size,isInline)';

/** Quelques appels à la fois : Graph limite les lectures simultanées d'une même boîte à quatre. */
async function each<A, B>(items: A[], fn: (a: A) => Promise<B>, width = 4): Promise<B[]> {
  const out: B[] = new Array(items.length);
  let at = 0;
  await Promise.all(
    Array.from({ length: Math.min(width, items.length) }, async () => {
      for (let i = at++; i < items.length; i = at++) out[i] = await fn(items[i]);
    })
  );
  return out;
}

// ——— Lecture ———

async function thread(sid: string, id: string): Promise<MailList & { current: string }> {
  const one = await graph<G>(sid, `/me/messages/${id}?$select=id,conversationId`);
  // Tri fait ici : Graph refuse de trier un fil par date
  const q = `$filter=${enc(`conversationId eq '${String(one.conversationId).replace(/'/g, "''")}' and isDraft eq false`)}&$select=${FIELDS},uniqueBody&${FILES}&$top=50`;
  const raw = await graph<G>(sid, `/me/messages?${q}`);
  const r = list(raw);
  const invites = await meetings(sid, ((raw.value as G[]) ?? []).sort((a, b) => String(a.receivedDateTime).localeCompare(String(b.receivedDateTime))));
  r.mails = r.mails.map((m) => (invites.has(m.id) ? { ...m, meeting: invites.get(m.id) } : m));
  // Le même message peut être dans deux dossiers (copie à soi-même)
  const seen = new Set<string>();
  r.mails = r.mails.sort((a, b) => a.at.localeCompare(b.at)).filter((m) => {
    const k = `${m.from.address}|${m.at}|${m.preview}`;
    return !seen.has(k) && !!seen.add(k);
  });
  // Identifiant immuable du mail demandé : le volet le connaît sous une autre forme
  return { ...r, current: String(one.id) };
}

/** Terme de recherche : guillemets et opérateurs retirés, il ne peut pas changer la requête. */
const term = (v: string | null) => (v ?? '').replace(/["\\():<>=*]/g, ' ').replace(/\b(AND|OR|NOT|NEAR)\b/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 200);
const words = (field: string, v: string) => v.split(' ').filter(Boolean).map((w) => (field ? `${field}:${w}` : w));

async function search(sid: string, q: URLSearchParams): Promise<MailList> {
  const top = countOf(q.get('max'), 25, 50);
  const after = dateOf(q.get('after'));
  const before = dateOf(q.get('before'));
  const folder = q.get('folder');
  const base = folder ? `/me/mailFolders/${folder === 'inbox' ? 'inbox' : idOf(folder)}/messages` : '/me/messages';
  const unread = q.get('unread') === '1';
  const files = q.get('files') === '1';
  const text = [...words('', term(q.get('text'))), ...words('from', term(q.get('from'))), ...words('to', term(q.get('to'))), ...words('subject', term(q.get('subject')))];
  if (text.length) {
    if (after) text.push(`received>=${after.slice(0, 10)}`);
    if (before) text.push(`received<=${before.slice(0, 10)}`);
    if (files) text.push('hasattachment:true');
    const r = list(await graph<G>(sid, `${base}?$search=${enc(`"${text.join(' AND ')}"`)}&$select=${FIELDS}&$top=${unread ? 50 : top}`));
    // Non lu : filtre absent du langage de recherche, appliqué ici
    const kept = unread ? r.mails.filter((m) => m.unread) : r.mails;
    return { mails: kept.slice(0, top), more: r.more || kept.length > top };
  }
  // La propriété triée doit être la première du filtre
  const filter = [`receivedDateTime ge ${after ?? '1990-01-01T00:00:00Z'}`, before && `receivedDateTime le ${before}`, unread && 'isRead eq false', files && 'hasAttachments eq true', 'isDraft eq false'].filter(Boolean).join(' and ');
  return list(await graph<G>(sid, `${base}?$filter=${enc(filter)}&$orderby=receivedDateTime%20desc&$select=${FIELDS}&$top=${top}`));
}

async function attachment(sid: string, message: string, id: string) {
  const base = `/me/messages/${message}/attachments/${id}`;
  const a = await graph<G>(sid, `${base}?$select=id,name,contentType,size,isInline`);
  const f = file(a);
  if (f.kind === 'link') return { ...f, error: 'Lien vers un fichier en ligne : ouvrez-le pour le lire.' };
  if (f.size > MAX_FILE) return { ...f, error: `Fichier trop volumineux (${Math.round(f.size / 1024 / 1024)} Mo, 15 au plus).` };
  if (f.kind === 'mail') {
    const x = await graph<G>(sid, `${base}?$expand=microsoft.graph.itemattachment/item`);
    const item = (x.item ?? {}) as G;
    return { ...f, mail: { subject: String(item.subject ?? f.name), from: person(item.from as Address), at: String(item.receivedDateTime ?? ''), html: String((item.body as { content?: string })?.content ?? '').slice(0, MAX_HTML) } };
  }
  return { ...f, base64: (await graph<Buffer>(sid, `${base}/$value`, { raw: true })).toString('base64') };
}

const NAMES: Record<string, string> = { inbox: 'Boîte de réception', archive: 'Archive', sentitems: 'Éléments envoyés', deleteditems: 'Éléments supprimés' };

async function folders(sid: string): Promise<Folder[]> {
  const r = await graph<G>(sid, '/me/mailFolders?$top=100&$select=id,displayName,unreadItemCount&$expand=childFolders($select=id,displayName,unreadItemCount;$top=100)');
  return ((r.value as G[]) ?? []).flatMap((f) => [
    { id: String(f.id), path: String(f.displayName), unread: Number(f.unreadItemCount) || 0 },
    ...((f.childFolders as G[]) ?? []).map((c) => ({ id: String(c.id), path: `${f.displayName} / ${c.displayName}`, unread: Number(c.unreadItemCount) || 0 })),
  ]);
}

// ——— Actions, journal, annulation ———

const KEEP = 100;
const KEEP_DAYS = 30;
const journalFile = (sid: string) => path.join(DATA_DIR, 'mail-journal', crypto.createHash('sha256').update(userOf(sid).id || sid).digest('hex'));

export function journal(sid: string): JournalEntry[] {
  try {
    const since = new Date(Date.now() - KEEP_DAYS * 86_400_000).toISOString();
    return (open<JournalEntry[]>(fs.readFileSync(journalFile(sid), 'utf8')) ?? []).filter((e) => e.at > since);
  } catch {
    return [];
  }
}

function saveJournal(sid: string, l: JournalEntry[]) {
  const f = journalFile(sid);
  fs.mkdirSync(path.dirname(f), { recursive: true });
  fs.writeFileSync(f, seal(l.slice(0, KEEP)), { encoding: 'utf8', mode: 0o600 });
}

const ACTIONS: MailAction[] = ['archive', 'move', 'flag', 'unflag', 'read', 'unread', 'delete'];
const move = (sid: string, id: string, destinationId: string) => graph(sid, `/me/messages/${enc(id)}/move`, { method: 'POST', body: { destinationId } });
const patch = (sid: string, id: string, body: G) => graph(sid, `/me/messages/${enc(id)}`, { method: 'PATCH', body });
const flagOf = (on: boolean) => ({ flag: { flagStatus: on ? 'flagged' : 'notFlagged' } });
const reason = (e: unknown) => (e instanceof Error ? e.message : String(e));

export async function act(sid: string, b: { action?: unknown; ids?: unknown; folder?: unknown }): Promise<ActionResult> {
  const action = b.action as MailAction;
  if (!ACTIONS.includes(action)) throw new HttpError(400, 'Action inconnue.');
  const ids = [...new Set((Array.isArray(b.ids) ? b.ids : []).map((x) => decodeURIComponent(idOf(x))))];
  const rules = readRules();
  if (!ids.length) throw new HttpError(400, 'Aucun mail choisi.');
  if (ids.length > rules.maxBatch) throw new HttpError(400, `${ids.length} mails choisis : ${rules.maxBatch} au plus à la fois.`);
  if (action === 'delete' && !rules.allowDelete) throw new HttpError(403, "La suppression n'est pas ouverte par votre administrateur : archivez plutôt.");
  let target: { id: string; name: string } | undefined;
  if (action === 'move') {
    const f = await graph<G>(sid, `/me/mailFolders/${idOf(b.folder)}?$select=id,displayName`);
    target = { id: String(f.id), name: String(f.displayName) };
  } else if (action === 'archive' || action === 'delete') {
    const id = action === 'archive' ? 'archive' : 'deleteditems';
    target = { id, name: NAMES[id] };
  }
  const failed: ActionResult['failed'] = [];
  const items = (
    await each(ids, async (id) => {
      try {
        const m = mail(await graph<G>(sid, `/me/messages/${enc(id)}?$select=id,subject,parentFolderId,isRead,flag`));
        if (target) await move(sid, id, target.id);
        else await patch(sid, id, action === 'read' || action === 'unread' ? { isRead: action === 'read' } : flagOf(action === 'flag'));
        return { id, subject: m.subject, folderId: m.folderId, unread: m.unread, flagged: m.flagged };
      } catch (e) {
        failed.push({ id, error: reason(e) });
        return undefined;
      }
    })
  ).filter((x): x is JournalEntry['items'][number] => !!x);
  if (!items.length) return { done: [], failed };
  const entry: JournalEntry = { id: crypto.randomUUID(), at: new Date().toISOString(), action, ...(target ? { target: target.name } : {}), items };
  saveJournal(sid, [entry, ...journal(sid)]);
  return { entry, done: items.map((x) => x.id), failed };
}

/** Remet chaque mail où il était, dans l'état où il était. */
export async function undo(sid: string, id: string): Promise<ActionResult> {
  const l = journal(sid);
  const e = l.find((x) => x.id === id);
  if (!e || e.undone) throw new HttpError(404, 'Action introuvable, ou déjà annulée.');
  const failed: ActionResult['failed'] = [];
  const done: string[] = [];
  await each(e.items, async (x) => {
    try {
      if (e.action === 'read' || e.action === 'unread') await patch(sid, x.id, { isRead: !x.unread });
      else if (e.action === 'flag' || e.action === 'unflag') await patch(sid, x.id, flagOf(x.flagged));
      else await move(sid, x.id, x.folderId);
      done.push(x.id);
    } catch (err) {
      failed.push({ id: x.id, error: reason(err) });
    }
  });
  // Annulation partielle : ce qui reste peut être repris
  const now = new Date().toISOString();
  saveJournal(sid, journal(sid).map((x) => (x.id !== id ? x : failed.length ? { ...x, items: x.items.filter((i) => failed.some((f) => f.id === i.id)) } : { ...x, undone: now })));
  return { done, failed };
}

// ——— Agenda ———

const iso = (d: unknown) => {
  const s = String((d as { dateTime?: string })?.dateTime ?? '');
  return s ? new Date(/Z$/.test(s) ? s : `${s.replace(/\.\d+$/, '')}Z`).toISOString() : '';
};

function event(e: G, calendar: string, mine: boolean): CalendarEvent {
  const secret = e.sensitivity === 'private' || e.sensitivity === 'confidential';
  return {
    id: String(e.id),
    subject: secret ? 'Rendez-vous privé' : String(e.subject ?? '') || '(sans objet)',
    start: iso(e.start),
    end: iso(e.end),
    allDay: e.isAllDay === true,
    showAs: String(e.showAs ?? 'busy'),
    location: secret ? '' : String((e.location as { displayName?: string })?.displayName ?? ''),
    organizer: person(e.organizer as Address),
    attendees: secret ? [] : people(e.attendees),
    calendar,
    mine,
    preview: secret ? '' : String(e.bodyPreview ?? '').slice(0, 255),
  };
}

const MAX_PERIOD = 62 * 86_400_000;

async function agenda(sid: string, q: URLSearchParams): Promise<Agenda> {
  const start = dateOf(q.get('start'));
  const end = dateOf(q.get('end'));
  if (!start || !end || end <= start || Date.parse(end) - Date.parse(start) > MAX_PERIOD) throw new HttpError(400, 'Période d\'agenda invalide (deux mois au plus).');
  const cals = (((await graph<G>(sid, '/me/calendars?$top=20&$select=id,name,owner,isDefaultCalendar')).value as G[]) ?? []).sort((a, b) => Number(b.isDefaultCalendar === true) - Number(a.isDefaultCalendar === true));
  // Les calendriers partagés par des collègues figurent aussi dans la liste : leurs rendez-vous n'occupent pas l'utilisateur
  const ownerOf = (c: G) => String((c.owner as { address?: string })?.address ?? '').toLowerCase();
  const self = [ownerOf(cals.find((c) => c.isDefaultCalendar === true) ?? {}), userOf(sid).email].filter(Boolean);
  const own = (c: G) => !ownerOf(c) || self.includes(ownerOf(c));
  const events: CalendarEvent[] = [];
  const calendars = await each(q.get('mine') === '1' ? cals.filter(own) : cals, async (c) => {
    const base = { name: String(c.name ?? 'Calendrier'), owner: ownerOf(c), mine: own(c) };
    try {
      const r = await graph<G>(sid, `/me/calendars/${enc(String(c.id))}/calendarView?startDateTime=${enc(start)}&endDateTime=${enc(end)}&$top=250&$select=id,subject,start,end,isAllDay,showAs,location,organizer,attendees,sensitivity,isCancelled,bodyPreview&$orderby=start/dateTime`);
      events.push(...((r.value as G[]) ?? []).filter((e) => e.isCancelled !== true).map((e) => event(e, base.name, base.mine)));
      return r['@odata.nextLink'] ? { ...base, read: true, error: 'seuls les 250 premiers rendez-vous de la période sont lus' } : { ...base, read: true };
    } catch (e) {
      return { ...base, read: false, error: reason(e) };
    }
  });
  return { events: events.sort((a, b) => a.start.localeCompare(b.start)), calendars };
}

const EMAIL = /^[^\s@,;<>"]+@[^\s@,;<>"]+\.[^\s@,;<>"]+$/;

/** Disponibilités des collègues : libre ou occupé, sans l'objet de leurs rendez-vous. */
async function schedules(sid: string, b: { people?: unknown; start?: string; end?: string }): Promise<Schedule[]> {
  const who = (Array.isArray(b.people) ? b.people : []).map(String).filter((p) => EMAIL.test(p)).slice(0, 20);
  const [start, end] = [dateOf(b.start ?? null), dateOf(b.end ?? null)];
  if (!who.length || !start || !end) throw new HttpError(400, 'Indiquez les personnes et la période.');
  const at = (d: string) => ({ dateTime: d.replace(/\.\d+Z$/, ''), timeZone: 'UTC' });
  const r = await graph<G>(sid, '/me/calendar/getSchedule', { method: 'POST', body: { schedules: who, startTime: at(start), endTime: at(end), availabilityViewInterval: 30 } });
  return ((r.value as G[]) ?? []).map((s) => ({
    person: String(s.scheduleId),
    busy: ((s.scheduleItems as G[]) ?? []).filter((i) => i.status !== 'free').map((i) => ({ start: iso(i.start), end: iso(i.end), status: String(i.status) })),
    ...(s.error ? { error: 'agenda non accessible' } : {}),
  }));
}

/** /api/mail/… ; `undefined` : adresse inconnue. */
export async function mailRoute(part: string, method: string, sid: string, q: URLSearchParams, body: () => Promise<unknown>): Promise<unknown> {
  if (method === 'GET') {
    if (part === 'thread') return thread(sid, idOf(q.get('id')));
    if (part === 'message') return message(sid, idOf(q.get('id')));
    if (part === 'search') return search(sid, q);
    if (part === 'sent') return list(await graph<G>(sid, `/me/mailFolders/sentitems/messages?$select=${FIELDS},uniqueBody&$orderby=sentDateTime%20desc&$top=${countOf(q.get('max'), 20, 40)}`));
    if (part === 'file') return attachment(sid, idOf(q.get('message')), idOf(q.get('id')));
    if (part === 'folders') return { folders: await folders(sid) };
    if (part === 'journal') return { entries: journal(sid) };
    if (part === 'agenda') return agenda(sid, q);
    if (part === 'ews-id') {
      const r = await graph<G>(sid, '/me/translateExchangeIds', { method: 'POST', body: { inputIds: [decodeURIComponent(idOf(q.get('id')))], sourceIdType: 'restImmutableEntryId', targetIdType: 'ewsId' } });
      return { id: String((r.value as G[])?.[0]?.targetId ?? '') };
    }
  }
  if (method === 'POST') {
    if (part === 'action') return act(sid, (await body()) as G);
    if (part === 'undo') return undo(sid, String(((await body()) as G).id ?? ''));
    if (part === 'schedules') return { schedules: await schedules(sid, (await body()) as G) };
  }
  return undefined;
}
