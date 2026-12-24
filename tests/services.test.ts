import assert from 'node:assert/strict';
import { test } from 'node:test';
import { Evaluator } from '../src/data/formula';
import { blocking, readNeeds } from '../src/skills/needs';
import { skillChatPrompt } from '../src/skills/prompt';
import { serviceChanges, serviceGaps, withSkill } from '../src/skills/services';
import { emptySkill, SkillDef, SkillInput } from '../src/skills/types';
import { cleanSkill } from '../server/skills';

const input = (id: string, v: Partial<SkillInput>): SkillInput => ({ id, label: id, kind: 'file', accept: '', hint: '', connector: '', skill: '', check: '', missing: 'ask', ...v });
const def = (v: Partial<SkillDef>): SkillDef => ({ ...emptySkill(), id: 'x', enabled: true, code: '', version: 1, updatedAt: '', updatedBy: '', name: 'X', ...v });
const list = [
  { id: 'erp', name: 'ERP', connected: true },
  { id: 'crm', name: 'CRM', connected: true },
  { id: 'doc', name: 'Docs', connected: false },
];
const user = { webSearch: true, connectorsOff: ['erp'] };

test('services : le Skill impose, les réglages de l\'utilisateur restent intacts', () => {
  const before = structuredClone(user);
  const s = def({ web: 'off', connectors: ['erp'], connectorsOff: ['crm'] });
  assert.deepEqual(withSkill(user, s, list), { webSearch: false, connectorsOff: ['crm'] });
  assert.deepEqual(serviceChanges(user, s, list), { on: ['ERP'], off: ['CRM', 'la recherche web'] });
  assert.deepEqual(user, before);
  // Fin du Skill : les réglages de départ, tels quels ; Skill sans avis : rien à annoncer
  assert.equal(withSkill(user, undefined, list), user);
  assert.deepEqual(serviceChanges(user, def({}), list), { on: [], off: [] });
});

test('services : « tous les autres » coupe aussi un connecteur ajouté plus tard, jamais celui d\'une donnée attendue', () => {
  const s = def({ connectorsOff: ['*'], inputs: [input('Comptes', { kind: 'connector', connector: 'erp' })] });
  assert.deepEqual(withSkill(user, s, [...list, { id: 'neuf', name: 'Neuf', connected: true }]).connectorsOff.sort(), ['crm', 'doc', 'neuf']);
  // Coupé alors qu'il n'est pas connecté : rien à annoncer
  assert.deepEqual(serviceChanges(user, s, list), { on: ['ERP'], off: ['CRM'] });
});

test('services : connecteur non ouvert à l\'utilisateur, sans connexion, ou liste non lue', () => {
  const s = def({ connectors: ['doc', 'paie'], links: { connectors: [{ id: 'paie', name: 'Paie', available: false }], skills: [] } });
  assert.deepEqual(serviceGaps(s, list), [{ id: 'doc', name: 'Docs', state: 'login' }, { id: 'paie', name: 'Paie', state: 'absent' }]);
  assert.deepEqual(serviceGaps(s, null), []);
  const prompt = skillChatPrompt({ ...s, web: 'off' }, [], serviceGaps(s, list));
  assert.match(prompt, /Paie : non ouvert à cet utilisateur/);
  assert.match(prompt, /Recherche web : coupée/);
});

test('données : connecteur ou autre Skill non ouvert, conduite prévue respectée', () => {
  const s = def({ inputs: [input('Salaires', { kind: 'connector', connector: 'paie', missing: 'stop' }), input('Rédaction', { kind: 'skill', skill: 'style' }), input('Ton', { kind: 'skill', skill: 'ton' })] });
  const skills = [{ id: 'style', name: 'Style maison', available: false }, { id: 'ton', name: 'Ton', available: true }];
  const read = (connectors: { id: string; name: string; usable: boolean }[] | null) => readNeeds(s, { ev: new Evaluator({ figures: [], books: [], balances: new Map(), given: [] }), files: [], uses: [], connectors, skills, nameOf: () => 'Paie' });
  assert.deepEqual(read([]).map((n) => [n.ok, n.absent]), [[false, 'Paie'], [false, 'Style maison'], [true, undefined]]);
  assert.deepEqual(blocking(read([]), ['Salaires', 'Rédaction']).map((n) => n.input.id), ['Salaires']);
  assert.equal(read(null)[0].absent, undefined);
  // La méthode de l'autre Skill, quand elle est ouverte, est donnée en annexe
  const linked = def({ links: { connectors: [], skills: [{ id: 'ton', name: 'Ton', available: true, instructions: 'Phrases courtes.' }, { id: 'style', name: 'Style maison', available: false }] } });
  assert.match(skillChatPrompt(linked, []), /Skill « Ton »\nPhrases courtes\./);
});

test('Skill enregistré : services relus, activé l\'emporte sur coupé', () => {
  const c = cleanSkill({ name: 'X', web: 'off', connectors: ['erp'], connectorsOff: ['erp', '*', '../x'] } as never);
  assert.deepEqual([c.web, c.connectors, c.connectorsOff], ['off', ['erp'], ['*']]);
  assert.equal(cleanSkill({ name: 'X' }).web, 'user');
});
