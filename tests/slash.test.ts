import assert from 'node:assert/strict';
import test from 'node:test';
import { parseSlash } from '../src/skills/client';
import type { SkillSummary } from '../src/skills/types';

const skills = ['Suivi des coûts', 'Suivi des coûts mensuels'].map((name, i) => ({ id: `s${i}`, name, description: '', enabled: true }) as SkillSummary);

test("« / » suivi d'un Skill et d'une demande", () => {
  assert.deepEqual(parseSlash("/essai-ab12cd fais l'analyse\npour 2025", skills), { code: 'essai-ab12cd', rest: "fais l'analyse\npour 2025" });
  assert.deepEqual(parseSlash(' /Essai-AB12cd : août', skills), { code: 'essai-ab12cd', rest: 'août' });
  assert.deepEqual(parseSlash('/suivi des couts mensuels août 2026', skills), { skill: skills[1], rest: 'août 2026' });
  assert.deepEqual(parseSlash('/Suivi des coûts, août', skills), { skill: skills[0], rest: 'août' });
  assert.deepEqual(parseSlash('/autre chose', skills), { unknown: 'autre' });
  assert.equal(parseSlash('Ajoute une diapositive 1/2', skills), null);
  assert.equal(parseSlash('/ 3 diapositives', skills), null);
});
