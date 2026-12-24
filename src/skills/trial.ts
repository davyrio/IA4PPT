import { balancesOf, byExercise } from '../data/balance';
import { Evaluator } from '../data/formula';
import { givenValue } from '../data/tools';
import type { Workbook } from '../data/workbook';
import type { SkillFigure } from './types';

/** Essai de l'administration, gardé le temps de la page : classeur et informations saisies, jamais enregistrés. */
export interface Trial {
  book: Workbook | null;
  given: Record<string, string>;
}
export const NO_TRIAL: Trial = { book: null, given: {} };

export const trialEvaluator = (figures: SkillFigure[], { book, given }: Trial) =>
  new Evaluator({
    figures,
    books: book ? [book] : [],
    balances: book ? byExercise(balancesOf([book])) : new Map(),
    given: Object.entries(given).filter(([, v]) => v.trim()).map(([label, v]) => ({ label, shift: 0, value: givenValue(v.trim()), source: "valeur d'essai" })),
  });
