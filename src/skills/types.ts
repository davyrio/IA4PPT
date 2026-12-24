import type { AppId } from '../apps/app.ts';

/**
 * Skill : méthode réutilisable d'une application. Des consignes, des fichiers attendus et des calculs
 * déclaratifs, avec une trame (PowerPoint) ou un contexte et un résultat (Outlook) ; jamais de code exécutable.
 * Types partagés par le volet, l'administration et le serveur.
 */

/** Texte de référence joint au Skill (règles de calcul, catalogue, vocabulaire…). */
export interface SkillReference {
  name: string;
  text: string;
}

/** Donnée absente : demander à l'utilisateur (il peut continuer sans), continuer en le signalant, ou ne pas créer. */
export type SkillMissing = 'ask' | 'skip' | 'stop';

/** Donnée dont le Skill a besoin. */
export interface SkillInput {
  id: string;
  label: string;
  /** Fichier à joindre, information à donner dans la conversation, lecture par un connecteur, ou méthode d'un autre Skill */
  kind: 'file' | 'text' | 'connector' | 'skill';
  /** Extensions acceptées (« xlsx, csv ») ; vide : tout fichier pris en charge */
  accept: string;
  hint: string;
  /** Connecteur qui la donne (identifiant de l'administration) */
  connector: string;
  /** Autre Skill dont les consignes complètent celui-ci (identifiant) */
  skill: string;
  /** Formule vraie, ou qui a une valeur, quand la donnée est là : « exercices >= 2 » ; vide : jugé selon le type */
  check: string;
  missing: SkillMissing;
}

/** Diapositive de la trame. */
export interface SkillSlide {
  id: string;
  title: string;
  /** Phrase à retenir imposée ; vide : rédigée par l'IA */
  message: string;
  /** Modèle de diapositive */
  pattern: string;
  /** Contenu attendu, en clair */
  content: string;
  required: boolean;
  /** Quand la garder (diapositive facultative), en clair */
  condition: string;
  /** Données posées par le code : une ligne par rangée, cellules séparées par « | », valeurs {calcul} */
  data: string;
}

export interface SkillSection {
  id: string;
  title: string;
  divider: boolean;
  slides: SkillSlide[];
}

/**
 * Restitution imposée : diapositives, ordre, tableaux et calculs fixés, l'IA n'écrit que les
 * commentaires laissés libres. Méthode : règles et calculs du métier, forme au choix de l'utilisateur.
 */
export type SkillMode = 'fixed' | 'free';

export interface SkillOutline {
  /** Titre et sous-titre de couverture ; vides : rédigés par l'IA */
  title?: string;
  subtitle?: string;
  agenda: boolean;
  closing: boolean;
  /** L'IA peut ajouter des diapositives à la trame */
  extra: boolean;
  sections: SkillSection[];
}

/** Valeur calculée par le code à partir des données fournies. */
export interface SkillFigure {
  /** Nom repris dans les formules et la trame : « ca », « taux_marge » */
  id: string;
  label: string;
  formula: string;
  format: string;
}

/** Outlook : ce que l'utilisateur doit avoir ouvert, et ce que le Skill produit. */
export type SkillContext = 'any' | 'mail' | 'draft' | 'event';
export type SkillOutput = 'answer' | 'draft' | 'invitation';

export interface SkillContent {
  /** Application du Skill, choisie à la création */
  app: AppId;
  context: SkillContext;
  output: SkillOutput;
  mode: SkillMode;
  name: string;
  description: string;
  instructions: string;
  references: SkillReference[];
  inputs: SkillInput[];
  /** Connecteurs activés pendant le Skill (identifiants de l'administration) */
  connectors: string[];
  /** Connecteurs coupés pendant le Skill ; « * » : tous ceux qu'il n'active pas */
  connectorsOff: string[];
  /** Recherche web pendant le Skill : au choix de l'utilisateur, activée ou coupée */
  web: 'user' | 'on' | 'off';
  outline: SkillOutline;
  figures: SkillFigure[];
}

/** Ce dont un Skill dépend, vu par l'utilisateur qui l'emploie (ajouté par le serveur à la lecture). */
export interface SkillLinks {
  connectors: { id: string; name: string; available: boolean }[];
  /** Autres Skills ; textes donnés seulement s'ils sont ouverts à l'utilisateur */
  skills: { id: string; name: string; available: boolean; instructions?: string; references?: SkillReference[] }[];
}

export interface SkillDef extends SkillContent {
  id: string;
  /** Identité gardée d'un environnement à l'autre (export, import) */
  uid?: string;
  /** Version de départ, si cette version vient d'un import ; absente dès qu'elle est modifiée ici */
  source?: { version: number; exportedAt: string };
  links?: SkillLinks;
  /** Publié : proposé aux utilisateurs ; sinon brouillon, essayé avec son code */
  enabled: boolean;
  /** Code d'essai du brouillon, à taper après « / » */
  code: string;
  version: number;
  updatedAt: string;
  updatedBy: string;
}

/** Entrée de la liste (sans les textes). */
export interface SkillSummary {
  id: string;
  app: AppId;
  name: string;
  description: string;
  enabled: boolean;
  version: number;
  updatedAt: string;
  updatedBy: string;
  inputs: SkillInput[];
  connectors: string[];
  slides: number;
  mode: SkillMode;
  output: SkillOutput;
  figures: number;
  code?: string;
}

export const emptySkill = (app: AppId = 'powerpoint'): SkillContent => ({
  app,
  context: 'any',
  output: 'answer',
  mode: 'free',
  name: '',
  description: '',
  instructions: '',
  references: [],
  inputs: [],
  connectors: [],
  connectorsOff: [],
  web: 'user',
  outline: { agenda: true, closing: true, extra: true, sections: [] },
  figures: [],
});
