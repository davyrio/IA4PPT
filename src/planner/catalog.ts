import { RoleId, TemplateProfile } from '../template/profile';

/** Modèles de diapositives de contenu que l'IA peut choisir dans un plan. */
export type PatternId =
  | 'bullets'
  | 'columns'
  | 'imageText'
  | 'gallery'
  | 'quote'
  | 'cards'
  | 'kpis'
  | 'process'
  | 'timeline'
  | 'comparison'
  | 'table'
  | 'rows'
  | 'swot'
  | 'pyramid'
  | 'funnel';

export interface Pattern {
  id: PatternId;
  label: string;
  /** Quand l'utiliser (texte donné au modèle et affiché en info-bulle) */
  when: string;
  /** Rôles du masque nécessaires ; absent : composé sur le cadre, toujours disponible */
  needs?: RoleId[];
}

export const PATTERNS: Pattern[] = [
  { id: 'cards', label: 'Cartes', when: '3 à 5 éléments de même nature : enjeux, chantiers, recommandations, constats' },
  { id: 'kpis', label: 'Chiffres clés', when: '2 à 4 chiffres marquants, chacun avec une courte légende' },
  { id: 'process', label: 'Étapes', when: 'démarche, méthode ou parcours en 3 à 5 étapes successives' },
  { id: 'timeline', label: 'Frise', when: 'calendrier, jalons, feuille de route par années ou trimestres' },
  { id: 'comparison', label: 'Comparaison', when: 'avant / après, options, forces / faiblesses, en 2 ou 3 colonnes' },
  { id: 'table', label: 'Tableau', when: 'données détaillées : budget, répartition, matrice de critères' },
  { id: 'rows', label: 'Lignes', when: 'synthèse ou constats en 3 à 5 lignes « libellé | explication » ; idéal pour la synthèse d\'ouverture' },
  { id: 'swot', label: 'Matrice SWOT', when: 'forces, faiblesses, opportunités et menaces d\'une organisation ou d\'un projet (exactement 4 cases)' },
  { id: 'pyramid', label: 'Pyramide', when: '4 niveaux hiérarchisés, du sommet (le plus stratégique ou le plus rare) à la base (le socle)' },
  { id: 'funnel', label: 'Entonnoir', when: '5 étapes successives qui filtrent ou convertissent : parcours client, sélection, recrutement' },
  { id: 'columns', label: 'Colonnes', when: '2 ou 3 thèmes parallèles, chacun titré avec 2 à 4 points' },
  { id: 'imageText', label: 'Texte et image', when: 'idée portée par une illustration : contexte, vision, terrain, humain', needs: ['imageLeft', 'imageRight'] },
  { id: 'gallery', label: 'Images légendées', when: '3 exemples, sites ou cas illustrés chacun par une image', needs: ['gallery'] },
  { id: 'quote', label: 'Verbatim', when: 'citation marquante ou témoignage, avec un chiffre fort', needs: ['quote'] },
  { id: 'bullets', label: 'Liste à puces', when: 'explication courte en 3 à 5 points, quand aucun autre modèle ne convient' },
];

export const patternLabel = (id: PatternId) => PATTERNS.find((p) => p.id === id)?.label ?? id;

/** Modèles utilisables avec ce masque (tous les modèles composés, et ceux dont le masque a la disposition). */
export function availablePatterns(profile?: TemplateProfile): Pattern[] {
  return PATTERNS.filter((p) => !p.needs || !profile || p.needs.some((r) => profile.layouts.some((l) => l.role === r)));
}
