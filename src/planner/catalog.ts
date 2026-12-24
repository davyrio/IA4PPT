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
  | 'funnel'
  | 'chart'
  | 'gantt'
  | 'gap'
  | 'tiles'
  | 'balance';

export interface Pattern {
  id: PatternId;
  label: string;
  /** Quand l'utiliser (texte donné au modèle et affiché en info-bulle) */
  when: string;
  /** Rôles du masque nécessaires ; absent : composé sur le cadre, toujours disponible */
  needs?: RoleId[];
  /** Désactivé par l'administrateur (bibliothèque du serveur) */
  enabled?: boolean;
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
  { id: 'chart', label: 'Graphique', when: 'évolution ou comparaison chiffrée sur 3 à 12 périodes ou catégories (chiffre d\'affaires, effectifs, trésorerie, parts) avec les chiffres à retenir' },
  { id: 'gantt', label: 'Gantt', when: 'planning de projet : 4 à 12 actions réparties sur des mois ou des trimestres, avec priorités ou charges' },
  { id: 'gap', label: 'Écart entre deux périodes', when: 'un indicateur comparé à la période précédente : valeurs, écart, poids dans l\'activité et historique sur 2 à 5 périodes' },
  { id: 'tiles', label: 'Tuiles', when: '5 à 8 indicateurs sur une seule diapositive : tableau de bord, avec un anneau pour les parts en %' },
  { id: 'balance', label: 'Bilan empilé', when: 'bilan comptable en colonnes empilées, actif et passif à la même échelle, sur 1 ou 2 exercices' },
  { id: 'columns', label: 'Colonnes', when: '2 ou 3 thèmes parallèles, chacun titré avec 2 à 4 points' },
  { id: 'imageText', label: 'Texte et image', when: 'idée portée par une illustration : contexte, vision, terrain, humain', needs: ['imageLeft', 'imageRight'] },
  { id: 'gallery', label: 'Images légendées', when: '3 exemples, sites ou cas illustrés chacun par une image', needs: ['gallery'] },
  { id: 'quote', label: 'Verbatim', when: 'citation marquante ou témoignage, avec un chiffre fort', needs: ['quote'] },
  { id: 'bullets', label: 'Liste à puces', when: 'explication courte en 3 à 5 points, quand aucun autre modèle ne convient' },
];

export const patternLabel = (id: PatternId) => PATTERNS.find((p) => p.id === id)?.label ?? id;

/**
 * Catalogue publié par le serveur (libellés, consignes, actifs, ordre) appliqué aux modèles du code.
 * Un identifiant inconnu du code est ignoré ; « Liste à puces » reste toujours disponible (repli).
 */
export function applyCatalog(entries: { id: string; label?: string; when?: string; enabled?: boolean }[]) {
  const order = new Map(entries.map((e, i) => [e.id, i]));
  for (const p of PATTERNS) {
    const e = entries.find((x) => x.id === p.id);
    if (e?.label) p.label = e.label;
    if (e?.when) p.when = e.when;
    p.enabled = p.id === 'bullets' || (e ? e.enabled !== false : true);
  }
  PATTERNS.sort((a, b) => (order.get(a.id) ?? 99) - (order.get(b.id) ?? 99));
}

/** Modèles utilisables avec ce masque (tous les modèles composés, et ceux dont le masque a la disposition). */
export function availablePatterns(profile?: TemplateProfile): Pattern[] {
  return PATTERNS.filter((p) => p.enabled !== false && (!p.needs || !profile || p.needs.some((r) => profile.layouts.some((l) => l.role === r))));
}
