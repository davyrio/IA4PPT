import assert from 'node:assert/strict';
import fs from 'node:fs';
import type { IncomingMessage } from 'node:http';
import os from 'node:os';
import path from 'node:path';
import { after, before, test } from 'node:test';
import { CLIENT, fakeMicrosoft, SECRET, TENANT } from '../scripts/fake-microsoft.mjs';
import type { Agenda, MailList, Schedule } from '../src/outlook/types';

// Faux Microsoft et dossier temporaire : posés avant de charger le serveur
const data = fs.mkdtempSync(path.join(os.tmpdir(), 'inexia-mail-'));
process.env.INEXIA_DATA = data;
const fake = fakeMicrosoft();
const sid = 'a'.repeat(64);
const req = { headers: { host: 'localhost:3000', 'x-forwarded-proto': 'https' }, socket: {} } as unknown as IncomingMessage;
let ms: typeof import('../server/microsoft');
let mailApi: typeof import('../server/mail');
let store: typeof import('../server/store');
const get = <T>(part: string, q: Record<string, string> = {}) => mailApi.mailRoute(part, 'GET', sid, new URLSearchParams(q), async () => ({})) as Promise<T>;
const login = (body: object, s = sid) => ms.microsoftRoute('login', 'POST', s, req, async () => body);

before(async () => {
  const base = await fake.listen();
  process.env.INEXIA_LOGIN_URL = base;
  process.env.INEXIA_GRAPH_URL = `${base}/v1.0`;
  ms = await import('../server/microsoft');
  mailApi = await import('../server/mail');
  store = await import('../server/store');
  ms.saveMicrosoft({ tenantId: TENANT, clientId: CLIENT, clientSecret: SECRET });
});
after(() => {
  fake.close();
  fs.rmSync(data, { recursive: true, force: true });
});

test('connexion : jeton falsifié, périmé ou destiné à une autre application refusé', async () => {
  const now = Math.floor(Date.now() / 1000);
  for (const [change, why] of [
    [{ aud: 'autre' }, /autre application/],
    [{ tid: 'autre' }, /autre annuaire/],
    [{ iss: 'https://pirate.test' }, /autre annuaire/],
    [{ exp: now - 600 }, /expiré/],
    [{ scp: 'autre' }, /droit absent/],
  ] as const)
    await assert.rejects(login({ accessToken: fake.token(change) }), why);
  await assert.rejects(login({ accessToken: fake.token({}, fake.otherKey()) }), /signature/);
  const none = `${Buffer.from('{"alg":"none","kid":"k1"}').toString('base64url')}.${fake.token().split('.')[1]}.x`;
  await assert.rejects(login({ accessToken: none }), /signature/);
  assert.deepEqual(await ms.microsoftRoute('me', 'GET', sid, req, async () => ({})), { ready: true, connected: false });
  await assert.rejects(get('search'), /Connectez-vous/);
});

test('connexion : compte reconnu, jeton jamais renvoyé ni écrit en clair, renouvelé avant son terme', async () => {
  fake.state.expiresIn = 60;
  const me = (await login({ accessToken: fake.token() })) as Record<string, unknown>;
  assert.deepEqual([me.connected, me.email, me.rights], [true, 'camille@cabinet.test', { read: true, write: true, calendar: true }]);
  assert.doesNotMatch(JSON.stringify(me), /graph-|renouvellement/);
  assert.doesNotMatch(fs.readFileSync(path.join(data, 'vault.json'), 'utf8'), /graph-|renouvellement|camille/);
  const before = fake.state.tokens;
  fake.state.expiresIn = 3600;
  await Promise.all([get('search'), get('search')]);
  assert.equal(fake.state.tokens, before + 1);
  assert.throws(() => ms.authorizeUrl(new URLSearchParams({ state: 'x', challenge: 'y' }), req), /incomplète/);
});

test('fil : ordre des dates, pièces jointes, identifiant contrôlé', async () => {
  const l = await get<MailList>('thread', { id: fake.id('bilan3') });
  assert.deepEqual(l.mails.map((m) => m.id), ['bilan1', 'bilan2', 'bilan3'].map(fake.id));
  assert.deepEqual(l.mails[1].files?.map((f) => f.kind), ['file', 'link']);
  const f = await get<{ base64: string }>('file', { message: fake.id('bilan2'), id: l.mails[1].files![0].id });
  assert.match(Buffer.from(f.base64, 'base64').toString(), /Loyer/);
  await assert.rejects(get('thread', { id: '../../users/autre' }), /invalide/);
});

test('invitation : horaire et participants du rendez-vous joints au mail', async () => {
  const l = await get<MailList>('thread', { id: fake.id('invite') });
  assert.deepEqual([l.mails[0].meeting?.start, l.mails[0].meeting?.end, l.mails[0].meeting?.attendees.length], ['2027-01-08T09:00:00.000Z', '2027-01-08T09:45:00.000Z', 2]);
  assert.equal((await get<{ meeting?: { location: string } }>('message', { id: fake.id('invite') })).meeting?.location, 'Teams');
  assert.equal((await get<{ meeting?: unknown }>('message', { id: fake.id('bilan3') })).meeting, undefined);
});

test('recherche : termes et période transmis, opérateurs neutralisés', async () => {
  const l = await get<MailList>('search', { text: 'four', after: '2020-01-01' });
  assert.equal(l.mails.length, 3);
  await get('search', { text: 'x" OR from:patron) (', unread: '1' });
  const sent = new URLSearchParams(fake.state.calls.filter((c: { query: string }) => c.query.includes('search')).pop()!.query).get('$search');
  assert.equal(sent, '"x AND from AND patron"');
  assert.deepEqual((await get<MailList>('search', { unread: '1', folder: 'inbox-folder-id' })).mails.map((m) => m.unread), [true, true, true]);
});

test('actions : règles, journal, annulation', async () => {
  const ids = [fake.id('news'), fake.id('paul')];
  const folderOf = (k: string) => fake.state.mails.find((m: { id: string }) => m.id === fake.id(k)).parentFolderId;
  await assert.rejects(mailApi.act(sid, { action: 'delete', ids }), /pas ouverte/);
  await assert.rejects(mailApi.act(sid, { action: 'purge', ids }), /inconnue/);
  store.writeRules({ ...store.readRules(), maxBatch: 1 });
  await assert.rejects(mailApi.act(sid, { action: 'archive', ids }), /1 au plus/);
  store.writeRules({ ...store.readRules(), maxBatch: 50 });

  const r = await mailApi.act(sid, { action: 'archive', ids: [...ids, fake.id('absent')] });
  assert.deepEqual([r.done.length, r.failed.length, folderOf('news')], [2, 1, 'archive-folder-id']);
  // Journal chiffré : les objets des mails ne sont pas lisibles sur le disque
  const files = fs.readdirSync(path.join(data, 'mail-journal'));
  assert.doesNotMatch(fs.readFileSync(path.join(data, 'mail-journal', files[0]), 'utf8'), /hebdomadaire/);
  assert.equal(mailApi.journal(sid)[0].items.some((x) => /hebdomadaire/.test(x.subject)), true);

  const u = await mailApi.undo(sid, r.entry!.id);
  assert.deepEqual([u.done.length, folderOf('news'), folderOf('paul')], [2, 'inbox-folder-id', 'inbox-folder-id']);
  await assert.rejects(mailApi.undo(sid, r.entry!.id), /déjà annulée/);

  // Marquer comme lu puis annuler : l'état d'origine de chacun revient
  const mark = await mailApi.act(sid, { action: 'read', ids: [fake.id('paul'), fake.id('bilan1')] });
  await mailApi.undo(sid, mark.entry!.id);
  assert.deepEqual(['paul', 'bilan1'].map((k) => fake.state.mails.find((m: { id: string }) => m.id === fake.id(k)).isRead), [false, true]);
});

test('agenda : calendrier illisible annoncé, rendez-vous privé masqué', async () => {
  const start = new Date().toISOString();
  const end = new Date(Date.now() + 7 * 86_400_000).toISOString();
  const a = await get<Agenda>('agenda', { start, end });
  assert.deepEqual(a.calendars.map((c) => [c.name, c.read]), [['Calendrier', true], ['Équipe', false], ['Paul', true]]);
  // Un calendrier partagé par un collègue n'occupe pas l'utilisateur
  assert.equal(a.events.find((e) => e.subject === 'Rendez-vous de Paul')?.mine, false);
  assert.deepEqual((await get<Agenda>('agenda', { start, end, mine: '1' })).calendars.map((c) => c.name), ['Calendrier', 'Équipe']);
  const secret = a.events.find((e) => e.showAs === 'oof')!;
  assert.deepEqual([secret.subject, secret.location], ['Rendez-vous privé', '']);
  const { schedules } = (await mailApi.mailRoute('schedules', 'POST', sid, new URLSearchParams(), async () => ({ people: ['paul@cabinet.test', 'x@externe.test'], start, end }))) as { schedules: Schedule[] };
  assert.deepEqual(schedules.map((s) => [s.busy.length, !!s.error]), [[1, false], [0, true]]);
});

test('accès : connecteur et Skill réservés à leur application', async () => {
  const { mayUseConnector } = await import('../server/access');
  assert.deepEqual([mayUseConnector({ enabled: true }, sid, 'outlook'), mayUseConnector({ enabled: true, apps: ['powerpoint'] }, sid, 'outlook'), mayUseConnector({ enabled: false }, sid, 'powerpoint')], [true, false, false]);
  const { createSkill, publishSkill, usableSkill, updateSkill } = await import('../server/skills');
  const { exportSkill } = await import('../server/transfer');
  const s = createSkill({ app: 'outlook', name: 'Relance', output: 'draft', mode: 'fixed', outline: { agenda: true, closing: true, extra: true, sections: [{ id: 'a', title: 'A', divider: true, slides: [] }] } }, 'admin');
  assert.deepEqual([s.app, s.output, s.mode, s.outline.sections.length], ['outlook', 'draft', 'free', 0]);
  publishSkill(s.id, true);
  assert.equal(usableSkill(s.id, undefined, sid, 'outlook').name, 'Relance');
  assert.throws(() => usableSkill(s.id, undefined, sid, 'powerpoint'), /pas ouvert/);
  assert.equal(updateSkill(s.id, { ...s, app: 'powerpoint' }, 'admin').app, 'outlook');
  assert.equal(exportSkill(s.id).formatVersion, 2);
  assert.equal(exportSkill(createSkill({ name: 'Ancien' }, 'admin').id).formatVersion, 1);
});
