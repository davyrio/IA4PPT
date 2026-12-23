import { TemplateProfile } from '../template/profile';
import { checkPresentation } from './check';
import { DocSlide, readStructure } from './structure';

/** Ouverture du volet : état de la présentation (diapositives d'InexIA, conformité), sans IA. */

export interface DeckScan {
  /** Nom du fichier sans extension ; vide s'il n'est pas enregistré */
  name: string;
  slides: number;
  /** Diapositives de contenu */
  content: number;
  /** dont créées par InexIA */
  made: number;
  /** Diapositives avec une police, une couleur ou un masque hors charte */
  off: number;
  /** Diapositives de contenu à reprendre */
  todo: number;
  /** Le document utilise le masque In Extenso */
  charter: boolean;
}

/** Couleurs du thème In Extenso : le masque est reconnu à elles, son nom varie d'un fichier à l'autre. */
const BRAND = ['#EF483E', '#F58220', '#FFCB05', '#8981B5', '#E33E80', '#00AADB', '#6BB989'];
export const usesCharter = (p: TemplateProfile) => {
  const theme = new Set(Object.values(p.palette.theme).map((c) => c.toUpperCase()));
  return BRAND.filter((c) => theme.has(c)).length >= 4;
};

const STRUCTURAL = ['cover', 'agenda', 'section', 'subsection', 'closing'];

/** Rôle d'une diapositive faite hors d'InexIA, d'après sa disposition (absent : contenu, ou autre masque). */
export const structuralRole = (s: { layoutId?: string }, p: TemplateProfile) => {
  const role = p.layouts.find((l) => l.layoutId && l.layoutId === s.layoutId)?.role;
  return role && STRUCTURAL.includes(role) ? role : undefined;
};

/** Diapositive de contenu qu'InexIA peut reprendre dans ses modèles. */
export const convertible = (s: DocSlide, p: TemplateProfile) => !s.ignored && ((!s.kind && s.filled) || s.kind === 'added') && !structuralRole(s, p);

export async function scanDeck(profile: TemplateProfile): Promise<DeckScan> {
  const slides = await readStructure();
  const { issues } = await checkPresentation(profile, { layout: false });
  const url = Office.context.document.url ?? '';
  const file = url.split(/[\\/]/).pop() ?? '';
  let name = file.replace(/\.[a-z]+$/i, '');
  try {
    name = decodeURIComponent(name);
  } catch {
    // nom avec un « % » : gardé tel quel
  }
  const made = slides.filter((s) => s.kind === 'content').length;
  const todo = slides.filter((s) => convertible(s, profile)).length;
  return {
    name,
    slides: slides.filter((s) => s.kind || s.filled).length,
    content: made + todo,
    made,
    off: new Set(issues.filter((i) => ['font', 'color', 'layout'].includes(i.kind)).map((i) => i.slideId)).size,
    todo,
    charter: usesCharter(profile),
  };
}

const n = (k: number, one: string, many = `${one}s`) => `${k} ${k > 1 ? many : one}`;

/** Message d'accueil ; `offer` : la reprise du document est proposée. `undefined` : rien à dire. */
export function greeting(s: DeckScan): { text: string; offer: boolean } | undefined {
  if (!s.slides) return undefined;
  const head = `Bonjour, je vois que vous avez ouvert ${s.name ? `« ${s.name} »` : 'une présentation'} (${n(s.slides, 'diapositive')}).`;
  if (!s.charter)
    return {
      text: `${head} Elle n'utilise pas le masque In Extenso : je ne peux pas la mettre à la charte sur place. Créez une présentation à partir du modèle In Extenso, copiez-y ces diapositives, puis ouvrez-moi dans ce nouveau document : je m'occuperai de la suite.`,
      offer: false,
    };
  if (!s.todo) {
    if (s.made && !s.off) return { text: `${head} Tout est à la charte. Que souhaitez-vous faire ?`, offer: false };
    return undefined;
  }
  const state = !s.off
    ? 'Les polices, les couleurs et le masque respectent la charte'
    : s.off >= s.slides
      ? "Elle n'est pas à la charte (polices, couleurs ou masque)"
      : `Elle est partiellement à la charte : ${n(s.off, 'diapositive')} s'en ${s.off > 1 ? 'écartent' : 'écarte'} (polices, couleurs ou masque)`;
  const made = s.made
    ? `${n(s.made, 'diapositive')} de contenu ${s.made > 1 ? 'viennent' : 'vient'} déjà d'InexIA, ${s.todo > 1 ? `${s.todo} autres non` : 'une autre non'}`
    : `${s.off ? '' : 'mais '}${s.todo > 1 ? `ses ${s.todo} diapositives de contenu n'utilisent` : "sa diapositive de contenu n'utilise"} pas encore les modèles et visuels InexIA`;
  return {
    text: `${head}\n\n${state}${s.off || s.made ? '. ' : ', '}${s.off || s.made ? made.charAt(0).toUpperCase() + made.slice(1) : made}.\n\nSouhaitez-vous que je scanne le document et que je le mette à la charte ? Je prépare le plan, puis je reprends le contenu diapositive par diapositive, sans rien perdre. Tout reste annulable tant que ce volet est ouvert.`,
    offer: true,
  };
}
