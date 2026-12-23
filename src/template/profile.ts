/**
 * Profil de charte : description abstraite du masque, indépendante des noms de dispositions.
 * Toutes les dimensions sont en centimètres.
 */

export type RoleId =
  | 'cover'
  | 'agenda'
  | 'section'
  | 'subsection'
  | 'content'
  | 'imageLeft'
  | 'imageRight'
  | 'columns'
  | 'gallery'
  | 'quote'
  | 'titleOnly'
  | 'closing'
  | 'blank'
  | 'other';

/** Ordre d'affichage et libellés français des rôles. */
export const ROLES: { id: RoleId; label: string; hint: string }[] = [
  { id: 'cover', label: 'Couverture', hint: 'Titre de la présentation, date et auteur' },
  { id: 'agenda', label: 'Sommaire', hint: 'Liste numérotée des parties' },
  { id: 'section', label: 'Intercalaire de partie', hint: 'Titre et numéro de partie, plein cadre' },
  { id: 'subsection', label: 'Intercalaire de sous-partie', hint: 'Titre et numéro de sous-partie' },
  { id: 'content', label: 'Contenu pleine largeur', hint: 'Titre, sous-titre, texte' },
  { id: 'imageLeft', label: 'Image à gauche', hint: 'Image à gauche, texte à droite' },
  { id: 'imageRight', label: 'Image à droite', hint: 'Texte à gauche, image à droite' },
  { id: 'columns', label: 'Colonnes', hint: '2 à 4 colonnes de texte titrées' },
  { id: 'gallery', label: 'Images légendées', hint: 'Plusieurs images avec légende' },
  { id: 'quote', label: 'Verbatim / chiffre clé', hint: 'Citation, chiffre clé, liste' },
  { id: 'titleOnly', label: 'Titre seul', hint: 'Cadre libre pour les mises en page composées' },
  { id: 'closing', label: 'Fin', hint: 'Dernière diapositive' },
  { id: 'blank', label: 'Vierge', hint: 'Aucune zone' },
  { id: 'other', label: 'Non utilisée', hint: "L'application ne s'en sert pas" },
];

export const roleLabel = (id: RoleId) => ROLES.find((r) => r.id === id)?.label ?? id;

export interface Rect {
  x: number;
  y: number;
  w: number;
  h: number;
}

/** Zone du masque, brute (telle que lue dans la disposition). */
export interface RawZone {
  idx: number;
  type: string;
  /** Nom dans le masque : indicatif, souvent trompeur ou dupliqué */
  name: string;
  box: Rect;
  sample: string;
}

/** Zone interprétée : clé sémantique stable utilisée par le moteur de rendu. */
export interface Zone extends RawZone {
  /** title, subtitle, body, image, number, items, numbers, heading1, body1, image1, caption1, quote, figure, list, footer, slideNumber, dateFooter */
  key: string;
  kind: 'text' | 'picture';
}

/** Forme décorative (non remplaçable), pour la miniature et l'analyse. */
export interface Decoration {
  kind: 'fill' | 'picture' | 'line' | 'text' | 'other';
  box: Rect;
  /** Couleur résolue « #RRGGBB » */
  color?: string;
}

export type RoleSource = 'auto' | 'ia' | 'user';

export interface LayoutInfo {
  /** Position dans le masque : sert à retrouver la disposition dans PowerPoint */
  index: number;
  name: string;
  /** Type OOXML (indice seulement ; « cust » pour les dispositions personnalisées) */
  ooxmlType: string;
  role: RoleId;
  roleSource: RoleSource;
  /** Rôle déduit de la structure, avant corrections */
  autoRole: RoleId;
  autoReason: string;
  /** Pourquoi ce rôle (heuristique, IA ou utilisateur) */
  reason: string;
  zones: Zone[];
  rawZones: RawZone[];
  decorations: Decoration[];
  /** Fond propre à la disposition, résolu */
  background?: string;
  /** Couleur dominante (aplat) : sert de couleur de partie */
  accent?: string;
  /** Illustration figée (image décorative) */
  illustrated: boolean;
  /** Identifiant PowerPoint (renseigné dans Office) */
  layoutId?: string;
}

export interface Swatch {
  hex: string;
  /** D'où vient la couleur : accent1…6, dk2, lt2… */
  source: string;
  /** Nombre de dispositions qui l'utilisent comme aplat */
  usage: number;
  /** Lisible en texte sur fond blanc (contraste ≥ 4,5) */
  readableOnWhite: boolean;
  /** Couleur de texte à poser dessus */
  textOn: '#FFFFFF' | '#000000';
}

export interface Palette {
  text: string;
  background: string;
  /** Couleurs d'accent, celles des intercalaires d'abord */
  accents: Swatch[];
  /** Couleurs du thème, telles quelles (dk1, lt1, dk2, lt2, accent1…) */
  theme: Record<string, string>;
}

/**
 * Point d'attention sur le masque. `auto` : l'application le contourne, rien à faire ;
 * `report` : défaut du masque à signaler à son responsable.
 */
export interface Warning {
  action: 'auto' | 'report';
  text: string;
}

export interface TemplateReview {
  status: 'pending' | 'done' | 'error' | 'skipped';
  /** Version des consignes de relecture : une relecture plus ancienne est refaite */
  version?: number;
  model?: string;
  at?: string;
  remarks: Warning[];
  corrections: { index: number; role: RoleId; reason: string }[];
  error?: string;
}

export interface TemplateProfile {
  version: 1;
  fingerprint: string;
  builtAt: string;
  master: { index: number; name: string; id?: string };
  themeName: string;
  slide: { width: number; height: number };
  fonts: { heading: string; body: string };
  palette: Palette;
  /** Disposition servant de cadre aux mises en page composées (titre en haut, pied de page) */
  frameLayout?: number;
  /** Zone libre pour le corps des diapositives composées */
  contentArea: Rect;
  /** Bande sous le titre pour la ligne « message » */
  messageArea: Rect;
  layouts: LayoutInfo[];
  warnings: Warning[];
  review: TemplateReview;
  /** Rôles corrigés à la main : index de disposition → rôle */
  overrides: Record<number, RoleId>;
  ms: number;
}

/** Dispositions regroupées par rôle (variantes), dans l'ordre d'affichage des rôles. */
export function groupByRole(profile: TemplateProfile): { role: RoleId; layouts: LayoutInfo[] }[] {
  return ROLES.map((r) => ({ role: r.id, layouts: profile.layouts.filter((l) => l.role === r.id) })).filter((g) => g.layouts.length);
}

// ---------- couleurs ----------

export function luminance(hex: string): number {
  const v = hex.replace('#', '');
  const ch = [0, 2, 4].map((i) => parseInt(v.slice(i, i + 2), 16) / 255).map((c) => (c <= 0.03928 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4));
  return 0.2126 * ch[0] + 0.7152 * ch[1] + 0.0722 * ch[2];
}

export function contrast(a: string, b: string): number {
  const [l1, l2] = [luminance(a), luminance(b)].sort((x, y) => y - x);
  return (l1 + 0.05) / (l2 + 0.05);
}

export function saturation(hex: string): number {
  const v = hex.replace('#', '');
  const [r, g, b] = [0, 2, 4].map((i) => parseInt(v.slice(i, i + 2), 16) / 255);
  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  const l = (max + min) / 2;
  if (max === min) return 0;
  return l > 0.5 ? (max - min) / (2 - max - min) : (max - min) / (max + min);
}

/** Libellé français d'une clé de zone (« heading2 » → « Intertitre 2 »). */
export function zoneLabel(key: string): string {
  const m = key.match(/^([a-zA-Z]+?)(\d*)$/);
  const base = m?.[1] ?? key;
  const n = m?.[2] ? ` ${m[2]}` : '';
  const labels: Record<string, string> = {
    title: 'Titre', subtitle: 'Sous-titre', body: m?.[2] ? 'Colonne' : 'Texte', image: 'Image', number: 'Numéro',
    numbers: 'Numéros', items: 'Parties', heading: 'Intertitre', caption: 'Légende', quote: 'Verbatim',
    figure: 'Chiffre clé', list: 'Liste', footer: 'Pied de page', slideNumber: 'N° de page', dateFooter: 'Date',
    header: 'En-tête', text: 'Texte',
  };
  return (labels[base] ?? key) + n;
}

/** Couleurs du thème In Extenso : le masque est reconnu à elles, son nom varie d'un fichier à l'autre. */
const BRAND = ['EF483E', 'F58220', 'FFCB05', '8981B5', 'E33E80', '00AADB', '6BB989'];
export const isBrandTheme = (colors: string[]) => {
  const theme = new Set(colors.map((c) => c.replace('#', '').toUpperCase()));
  return BRAND.filter((c) => theme.has(c)).length >= 4;
};
