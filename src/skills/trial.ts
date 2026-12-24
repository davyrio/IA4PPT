import { balancesOf, byExercise } from '../data/balance';
import { Evaluator } from '../data/formula';
import type { Workbook } from '../data/workbook';
import type { SkillFigure } from './types';

/** Classeur d'essai de l'administration, gardé le temps de la page : jamais envoyé au serveur. */
export type Trial = Workbook | null;
export const trialEvaluator = (figures: SkillFigure[], trial: Trial) => new Evaluator({ figures, books: trial ? [trial] : [], balances: trial ? byExercise(balancesOf([trial])) : new Map(), given: [] });
