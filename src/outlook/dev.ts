import { useFakeMailbox as provide } from './mailbox';

/**
 * Essais dans un navigateur, en développement : /outlook?essai=read|invite|compose|event|eventCompose
 * remplace Outlook par une boîte fictive. Chaque action du volet est notée dans window.essai.
 */
export function startTrial() {
  const mode = new URLSearchParams(location.search).get('essai');
  if (!mode) return;
  const log: unknown[] = [];
  (window as unknown as { essai: unknown[] }).essai = log;
  const ok = (value: unknown) => ({ status: 'succeeded', value });
  const get = (value: unknown) => ({ getAsync: (...a: unknown[]) => (a[a.length - 1] as (r: unknown) => void)(ok(value)) });
  const set = (name: string) => (...a: unknown[]) => {
    log.push([name, ...a.slice(0, -1)]);
    (a[a.length - 1] as (r: unknown) => void)(ok(undefined));
  };
  const note = (name: string) => (...a: unknown[]) => void log.push([name, ...a]);
  const nadia = { displayName: 'Nadia Exemple', emailAddress: 'nadia@boulangerie.test' };
  const moi = { displayName: 'Camille Test', emailAddress: 'camille@cabinet.test' };
  const start = new Date(Date.now() + 86_400_000);
  const end = new Date(start.getTime() + 3_600_000);
  const body = '<p>Bonjour Nadia,</p><p>Vous trouverez le bilan en pièce jointe. Montant : [à compléter].</p>';
  const items: Record<string, unknown> = {
    read: { itemType: 'message', itemId: `AAMkFAKE${'62696c616e33'.padEnd(40, '0')}=`, subject: 'RE: Clôture 2025', from: nadia, to: [moi], cc: [], displayReplyForm: note('displayReplyForm'), displayReplyAllForm: note('displayReplyAllForm') },
    invite: { itemType: 'message', itemClass: 'IPM.Schedule.Meeting.Request', itemId: `AAMkFAKE${'696e76697465'.padEnd(40, '0')}=`, subject: 'Point BlackSmith', from: { displayName: 'Paul Collègue', emailAddress: 'paul@cabinet.test' }, to: [moi, nadia], cc: [], start, end: new Date(start.getTime() + 45 * 60_000), location: 'Teams', displayReplyForm: note('displayReplyForm'), displayReplyAllForm: note('displayReplyAllForm') },
    compose: { itemType: 'message', getInitializationContextAsync: (cb: (r: unknown) => void) => cb(ok(new URLSearchParams(location.search).has('reglages') ? '{"inexia":"reglages-envoi"}' : '')), subject: { ...get('Bilan 2025'), setAsync: set('subject') }, to: { ...get([nadia]), addAsync: set('to') }, cc: { ...get([]), addAsync: set('cc') }, body: { ...get(body), setSelectedDataAsync: set('body') }, getAttachmentsAsync: get([]).getAsync },
    event: { itemType: 'appointment', itemId: `AAMkFAKE${'657631'.padEnd(40, '0')}=`, subject: 'Rendez-vous de bilan', organizer: moi, requiredAttendees: [nadia], optionalAttendees: [], start, end, body: get('<p>Point sur la clôture</p>') },
    eventCompose: { itemType: 'appointment', subject: { ...get(''), setAsync: set('subject') }, requiredAttendees: { ...get([]), addAsync: set('people') }, optionalAttendees: get([]), start: { ...get(start), setAsync: set('start') }, end: { ...get(end), setAsync: set('end') }, location: { ...get(''), setAsync: set('location') }, body: { ...get(''), setSelectedDataAsync: set('body') } },
  };
  provide({ item: items[mode] ?? null, userProfile: moi, displayMessageForm: note('displayMessageForm'), displayNewMessageForm: note('displayNewMessageForm'), displayNewAppointmentForm: note('displayNewAppointmentForm') } as unknown as Office.Mailbox);
}
