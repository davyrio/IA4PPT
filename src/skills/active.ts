import type { SkillDef, SkillSlide } from './types';

/** Skill de la conversation en cours, posé par le store (même principe que la bibliothèque). */
let current: SkillDef | undefined;
export const setActiveSkill = (s: SkillDef | undefined) => void (current = s);
export const activeSkillDef = () => current;

/** Diapositive de la trame suivie par une diapositive du plan. */
export const trameSlide = (id?: string): SkillSlide | undefined => (id ? current?.outline.sections.flatMap((s) => s.slides).find((x) => x.id === id) : undefined);
