import assert from 'node:assert/strict';
import { test } from 'node:test';
import { checkDraft } from '../src/admin/assist';
import { failCause } from '../src/connectors/errors';
import type { ToolUse } from '../src/connectors/tools';
import { Evaluator } from '../src/data/formula';
import { blocking, lastingErrors, missingText, readNeeds, replacements, slidesUsing } from '../src/skills/needs';
import { emptySkill, SkillContent, SkillInput, SkillSlide } from '../src/skills/types';
import { cleanSkill } from '../server/skills';

const input = (id: string, v: Partial<SkillInput>): SkillInput => ({ id, label: id, kind: 'file', accept: '', hint: '', connector: '', skill: '', check: '', missing: 'ask', ...v });
const slide = (title: string, data: string): SkillSlide => ({ id: title, title, message: '', pattern: 'table', content: '', required: true, condition: '', data });
const skill: SkillContent = {
  ...emptySkill(),
  name: 'Suivi',
  inputs: [
    input('Comptes', { kind: 'connector', connector: 'erp', check: 'exercices >= 1', missing: 'stop' }),
    input('Effectifs', { kind: 'connector', connector: 'erp', check: 'INDICATEUR("Effectif")' }),
    input('Secteur', { kind: 'connector', connector: 'erp', check: 'SECTEUR("Achats")', missing: 'skip' }),
    input('Public', { kind: 'text' }),
  ],
  figures: [
    { id: 'ca', label: 'CA', formula: '-SOLDE("70")', format: '€' },
    { id: 'eff', label: 'Effectif', formula: 'SI(EXISTE(DONNEE("Effectif moyen"));DONNEE("Effectif moyen");INDICATEUR("Effectif"))', format: 'nb' },
    { id: 'par_tete', label: 'CA par personne', formula: 'ca / eff', format: '€' },
  ],
  outline: { agenda: false, closing: false, extra: false, sections: [{ id: 'p', title: 'P', divider: false, slides: [slide('Activité', 'eff | {ca}'), slide('Équipe', 'CA par tête | {par_tete}')] }] },
};
const evaluator = (given: Record<string, number> = {}) => new Evaluator({ figures: skill.figures, books: [], balances: new Map(), given: Object.entries(given).map(([label, value]) => ({ label, shift: 0, value, source: '' })) });
const erp = { id: 'erp', name: 'ERP', usable: true };
const use = (tool: string, status: ToolUse['status']): ToolUse => ({ id: tool + status, connector: 'erp', connectorName: 'ERP', tool, args: {}, status });

test('données attendues : manques, remplacements et diapositives touchées', () => {
  const at = (ev: Evaluator, usable = true) => readNeeds(skill, { ev, files: [], uses: [], connectors: [{ ...erp, usable }] });
  const none = at(evaluator(), false);
  assert.deepEqual(none.map((n) => [n.input.id, n.ok, !!n.offline]), [['Comptes', false, true], ['Effectifs', false, true], ['Secteur', false, true], ['Public', true, false]]);
  assert.equal(missingText(none), 'Comptes, Effectifs, Secteur');
  // « Continuer sans » lève une demande, jamais une donnée indispensable ; « signaler » n'arrête rien
  assert.deepEqual(blocking(none).map((n) => n.input.id), ['Comptes', 'Effectifs']);
  assert.deepEqual(blocking(none, ['Comptes', 'Effectifs']).map((n) => n.input.id), ['Comptes']);
  // Un libellé homonyme d'un calcul (« eff ») n'est pas une dépendance ; un calcul indirect en est une
  assert.deepEqual(slidesUsing(skill, skill.inputs[1]), ['Équipe']);
  assert.deepEqual(slidesUsing(skill, skill.inputs[0]), ['Activité', 'Équipe']);
  assert.deepEqual(replacements(skill, skill.inputs[1]), ['Effectif moyen']);
  assert.equal(at(evaluator({ 'Effectif moyen': 4 }))[1].ok, true);
  // Saisie de remplacement déclarée aussi comme information : demandée une seule fois, avec la lecture
  const both = { ...skill, inputs: [skill.inputs[1], input('Effectif moyen', { kind: 'text' })] };
  assert.deepEqual(blocking(readNeeds(both, { ev: evaluator(), files: [], uses: [], connectors: [erp] })).map((n) => n.input.id), ['Effectifs']);
});

test('échecs de connecteur : cause reconnue, échec rattrapé distingué', () => {
  assert.deepEqual(
    ['a parameter was rejected as invalid (HTTP 400). The API says: "400: Invalid turnover range {"min":700000}"', "400: Your company doesn't have access to INDUSTRY benchmark data.", 'the user does not have sufficient rights (HTTP 403)', 'tools/call : le serveur MCP a répondu 503.', 'The operation was aborted due to timeout', 'HTTP 429 Too Many Requests'].map((t) => failCause(t)),
    ['params', 'rights', 'rights', 'down', 'down', 'busy']
  );
  assert.deepEqual(lastingErrors([use('a', 'error'), use('b', 'error'), use('a', 'done')]).map((u) => u.tool), ['b']);
});

test('assistant : absence non prévue relevée, prévue annoncée', () => {
  const known = [{ id: 'erp', name: 'ERP', description: '', tools: [] }];
  assert.deepEqual(checkDraft(skill, null, '', {}, known).problems, []);
  assert.match(checkDraft(skill, null, '', {}, known).notes.join(), /« Comptes », pas de création/);
  const bare = checkDraft({ ...skill, inputs: [input('Effectifs', { kind: 'connector', connector: 'crm', check: 'exercices >' })], figures: [...skill.figures, { id: 's', label: '', formula: 'SECTEUR("Achats")', format: '%' }, { id: 'm', label: '', formula: 'DONNEE("Mois")', format: 'texte' }] }, null, '', {}, known).problems.join('\n');
  for (const re of [/check/, /« crm » inconnu/, /INDICATEUR/, /SECTEUR/, /Mois/]) assert.match(bare, re);
});

test('Skill enregistré avant : obligatoire et facultatif traduits, ancien nom de modèle repris', () => {
  const old = cleanSkill({ name: 'X', inputs: [{ label: 'A', kind: 'file', required: true }, { label: 'B', kind: 'text', required: false }], outline: { sections: [{ title: 'P', slides: [{ title: 'S', pattern: 'balance' }] }] } } as unknown as Partial<SkillContent>);
  assert.deepEqual([old.inputs.map((i) => i.missing), old.outline.sections[0].slides[0].pattern], [['ask', 'skip'], 'stack']);
});
