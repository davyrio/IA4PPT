import assert from 'node:assert/strict';
import { test } from 'node:test';
import { PATTERNS } from '../src/planner/catalog';
import type { PlanDoc, PlanSlide } from '../src/planner/plan';
import { applyOutline } from '../src/skills/outline';
import type { SkillOutline, SkillSlide } from '../src/skills/types';

const ts = (id: string, v: Partial<SkillSlide> = {}): SkillSlide => ({ id, title: `Titre ${id}`, message: '', pattern: 'cards', content: '', required: true, condition: '', data: '', ...v });
const ps = (id: string, trame?: string, v: Partial<PlanSlide> = {}): PlanSlide => ({ id, title: `IA ${id}`, message: 'm', pattern: 'bullets', content: 'c', trame, ...v });
const plan = (...sections: PlanSlide[][]): PlanDoc => ({ title: 't', subtitle: '', agenda: false, closing: false, notes: '', createdAt: '', revision: 1, sections: sections.map((slides, i) => ({ id: `p${i}`, title: `Partie IA ${i}`, divider: false, slides })) });
const outline = (extra = true): SkillOutline => ({ agenda: true, closing: true, extra, sections: [{ id: 's1', title: 'Activité', divider: true, slides: [ts('a'), ts('b', { required: false })] }, { id: 's2', title: 'Bilan au {date}', divider: true, slides: [ts('c', { title: 'Bilan {année}', pattern: 'table' }), ts('d')] }] });
const ids = (p: PlanDoc) => p.sections.map((s) => s.slides.map((x) => x.trame ?? x.id).join(','));
const run = (p: PlanDoc, o = outline(), prev?: PlanDoc) => applyOutline(p, o, PATTERNS, prev);

test('ordre, titres et modèles de la trame rétablis', () => {
  const r = run(plan([ps('1', 'd'), ps('2', 'c')], [ps('3', 'a')]));
  assert.deepEqual(ids(r), ['a', 'c,d']);
  assert.equal(r.sections[0].title, 'Activité');
  assert.equal(r.sections[0].slides[0].title, 'Titre a');
  assert.equal(r.sections[0].slides[0].pattern, 'cards');
  assert.equal(r.sections[1].slides[0].title, 'IA 2', 'un titre à compléter vient de la rédaction');
  assert.equal(r.sections[1].slides[0].pattern, 'table');
  assert.ok(r.agenda && r.closing);
});

test('obligatoire absente ajoutée à compléter, facultative signalée', () => {
  const r = run(plan([ps('1', 'a'), ps('2', 'c')]));
  assert.deepEqual(ids(r), ['a', 'c,d']);
  assert.match(r.sections[1].slides[1].content, /à compléter/);
  assert.match(r.notes, /« Titre d »/);
  assert.match(r.notes, /non retenues : « Titre b »/);
});

test('diapositives hors trame gardées à leur place, ou écartées', () => {
  const p = plan([ps('1', 'a'), ps('x')], [ps('y'), ps('z')], [ps('2', 'c'), ps('3', 'd')]);
  assert.deepEqual(ids(run(p)), ['a,x', 'y,z', 'c,d']);
  assert.deepEqual(ids(run(p, outline(false))), ['a', 'c,d']);
});

test('ce que l\'utilisateur a retiré, renommé ou protégé est respecté', () => {
  const prev = plan([ps('1', 'a', { title: 'Mon titre', pattern: 'rows' }), ps('2', 'c', { locked: true, title: 'Protégée' })]);
  const r = run(plan([ps('1', 'a', { title: 'Mon titre', pattern: 'rows' }), ps('2', 'c', { locked: true, title: 'Protégée' })]), outline(), prev);
  assert.deepEqual(ids(r), ['a', 'c'], 'd retirée par l\'utilisateur, non rétablie');
  assert.equal(r.sections[0].slides[0].title, 'Mon titre');
  assert.equal(r.sections[0].slides[0].pattern, 'cards', 'la forme reste celle de la trame');
  assert.equal(r.sections[1].slides[0].title, 'Protégée');
});

test('identifiant de trame répété : la seconde devient une diapositive ordinaire', () => {
  assert.deepEqual(ids(run(plan([ps('1', 'a'), ps('2', 'a'), ps('3', 'c'), ps('4', 'd')]))), ['a,2', 'c,d']);
});

test('couverture imposée, et méthode libre : forme gardée, chiffres posés', () => {
  const o = { ...outline(), title: 'Société', subtitle: 'Vos indicateurs' };
  const r = run(plan([ps('1', 'a'), ps('2', 'c')]), o);
  assert.deepEqual([r.imposed, r.title, r.subtitle], [true, 'Société', 'Vos indicateurs']);
  const withData = { ...outline(), sections: [{ ...outline().sections[0], slides: [ts('a', { data: 'A | {ca}', content: 'chiffres posés' })] }] };
  const free = applyOutline(plan([ps('x'), ps('1', 'a', { title: 'Mon angle', pattern: 'rows' })]), withData, PATTERNS, undefined, 'free');
  assert.equal(free.imposed, undefined);
  assert.deepEqual(ids(free), ['x,a']);
  const s = free.sections[0].slides[1];
  assert.deepEqual([s.title, s.pattern, s.content], ['Mon angle', 'rows', 'chiffres posés']);
});
