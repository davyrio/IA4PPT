import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { after, test } from 'node:test';
import { emptySkill, SkillContent } from '../src/skills/types';

// Données dans un dossier temporaire : posé avant de charger le serveur
const data = fs.mkdtempSync(path.join(os.tmpdir(), 'inexia-transfer-'));
process.env.INEXIA_DATA = data;
after(() => fs.rmSync(data, { recursive: true, force: true }));

const content: SkillContent = {
  ...emptySkill(),
  name: 'Suivi mensuel',
  web: 'off',
  instructions: 'Phrases courtes.',
  connectors: ['erp'],
  connectorsOff: ['*'],
  inputs: [
    { id: 'a', label: 'Comptes', kind: 'connector', connector: 'erp', skill: '', accept: '', hint: '', check: 'exercices >= 1', missing: 'stop' },
    { id: 'b', label: 'Style', kind: 'skill', connector: '', skill: 'style-maison', accept: '', hint: '', check: '', missing: 'skip' },
  ],
  figures: [{ id: 'ca', label: 'CA', formula: '-SOLDE("70")', format: '€' }],
  outline: { title: '', subtitle: '', agenda: false, closing: false, extra: false, sections: [{ id: 'p', title: 'P', divider: false, slides: [{ id: 's', title: 'S', message: '', pattern: 'table', content: '', required: true, condition: '', data: 'CA | {ca:€}' }] }] },
};

test('export puis import : contenu identique, correspondances, mise à jour du même Skill', async () => {
  const { createSkill, getSkill, removeSkill, updateSkill, publishSkill } = await import('../server/skills');
  const { exportSkill, previewImport, runImport } = await import('../server/transfer');
  const { writeConnectors } = await import('../server/store');
  const connectors = (id: string) => writeConnectors({ version: 1, updatedAt: '', updatedBy: '', connectors: [{ id, name: 'ERP', url: 'https://secret.exemple/mcp', enabled: true }] } as never);

  // Départ
  connectors('erp');
  const style = createSkill({ ...emptySkill(), name: 'Style maison' }, 'dupont');
  const first = createSkill(content, 'dupont');
  const file = JSON.parse(JSON.stringify(exportSkill(first.id)));
  assert.deepEqual(file.skill, content);
  // Ni auteur, ni code d'essai, ni adresse
  assert.doesNotMatch(JSON.stringify(file), /dupont|essai-|secret\.exemple/);

  // Arrivée : autre environnement, connecteur au même nom mais à un autre identifiant, sans le Skill lié
  removeSkill(first.id);
  removeSkill(style.id);
  connectors('erp-prod');
  const seen = previewImport(file);
  assert.equal(seen.existing, undefined);
  assert.deepEqual([seen.connectors[0].match, seen.skills[0].match], ['erp-prod', '']);
  const got = runImport(file, { connectors: { erp: 'erp-prod' }, skills: { 'style-maison': 'inconnu' } }, 'martin');
  assert.deepEqual([got.enabled, got.connectors, got.inputs[0].connector, got.inputs[1].skill, got.version], [false, ['erp-prod'], 'erp-prod', 'style-maison', 1]);

  // Version suivante : reconnue, publiée comme avant ; modification faite ici signalée
  publishSkill(got.id, true);
  const next = { ...file, version: 2, skill: { ...file.skill, name: 'Suivi du mois' } };
  assert.deepEqual([previewImport(next).existing?.id, previewImport(next).existing?.source, previewImport(next).existing?.edited], [got.id, 1, false]);
  const up = runImport(next, { connectors: { erp: 'erp-prod' } }, 'martin', 1);
  assert.deepEqual([up.id, up.version, up.enabled, up.name], [got.id, 2, true, 'Suivi du mois']);
  updateSkill(up.id, up, 'martin', 2);
  assert.equal(previewImport(next).existing?.edited, true);
  assert.throws(() => runImport(next, {}, 'martin', 2), /modifié entre-temps/);

  // Copie à côté : sa propre identité, l'original n'est pas touché
  const copy = runImport(next, {}, 'martin');
  assert.notEqual(copy.uid, up.uid);
  assert.equal(getSkill(up.id).version, 3);
});

test('import : fichier étranger, trop récent ou malveillant', async () => {
  const { previewImport, readPackage } = await import('../server/transfer');
  const pkg = { format: 'inexia-skill', formatVersion: 1, uid: '../../x', version: -4, requires: { connectors: [{ id: '../a', name: 'x' }] }, skill: { ...content, extra: 'inconnu' } };
  assert.throws(() => previewImport({ name: 'autre' }), /n'est pas un Skill/);
  assert.throws(() => previewImport({ ...pkg, formatVersion: 9 }), /plus récente/);
  const p = readPackage(pkg);
  assert.deepEqual([p.uid, p.version, p.requires.connectors, 'extra' in p.skill], ['', 1, [], false]);
});
