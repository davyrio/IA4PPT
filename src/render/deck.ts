import { PlanDoc, PlanSlide, sectionNumbers } from '../planner/plan';
import { PatternId } from '../planner/catalog';
import { LayoutInfo, TemplateProfile } from '../template/profile';

/**
 * Déroulé complet de la présentation : ce que le code ajoute autour des diapositives de contenu
 * (couverture, sommaire, intercalaires numérotés, fin) et la disposition retenue pour chacune.
 */
export type DeckItem =
  | { kind: 'cover'; layout?: LayoutInfo; title: string; subtitle: string }
  | { kind: 'agenda'; layout?: LayoutInfo; entries: { num: string; title: string }[] }
  | { kind: 'section'; layout?: LayoutInfo; num: string; title: string; accent: string }
  | { kind: 'content'; layout?: LayoutInfo; slide: PlanSlide; title: string; accent: string; composed: boolean }
  | { kind: 'closing'; layout?: LayoutInfo };

export interface Deck {
  items: DeckItem[];
  /** Texte du pied de page */
  footer: string;
  frame?: LayoutInfo;
}

const usable = (p: TemplateProfile, inDocument: boolean) => p.layouts.filter((l) => !inDocument || l.layoutId);

/** Choix des dispositions du masque par usage. */
export function pickLayouts(p: TemplateProfile, inDocument = true) {
  const ls = usable(p, inDocument);
  const first = (role: string) => ls.find((l) => l.role === role);
  const cover = first('cover');
  // Intercalaires : on tourne sur les couleurs ; celle de la couverture passe en dernier
  let sections = ls.filter((l) => l.role === 'section');
  if (sections.length > 1 && cover?.accent && sections[0].accent === cover.accent) sections = [...sections.slice(1), sections[0]];
  const frame = ls.find((l) => l.index === p.frameLayout) ?? first('titleOnly') ?? first('content');
  return {
    cover,
    agenda: first('agenda'),
    sections,
    content: first('content'),
    imageLeft: first('imageLeft'),
    imageRight: first('imageRight'),
    gallery: first('gallery'),
    quote: first('quote'),
    closing: first('closing'),
    frame,
  };
}

export type Layouts = ReturnType<typeof pickLayouts>;

/** Couleur d'accent de repli : première couleur saturée de la palette. */
function fallbackAccents(p: TemplateProfile): string[] {
  const list = p.palette.accents.filter((a) => a.usage > 0).map((a) => a.hex);
  return list.length ? list : p.palette.accents.map((a) => a.hex).concat('#C00000');
}

/** Disposition « à zones » utilisée par un modèle ; absente : composé sur le cadre. */
export function zonedLayout(pattern: PatternId, L: Layouts, imageCount: number): LayoutInfo | undefined {
  switch (pattern) {
    case 'bullets':
      return L.content;
    case 'imageText':
      return imageCount % 2 === 0 ? (L.imageRight ?? L.imageLeft) : (L.imageLeft ?? L.imageRight);
    case 'gallery':
      return L.gallery;
    case 'quote':
      return L.quote;
    default:
      return undefined;
  }
}

/** Élément de déroulé pour une seule diapositive de contenu (refaite depuis le volet). */
export function contentItem(profile: TemplateProfile, slide: PlanSlide, heading: string, accent: string, footer = '', imageTurn = 0): { item: Extract<DeckItem, { kind: 'content' }>; deck: Deck } {
  const L = pickLayouts(profile, true);
  const zoned = zonedLayout(slide.pattern, L, imageTurn);
  const item = { kind: 'content' as const, layout: zoned ?? L.frame, slide, title: heading, accent, composed: !zoned };
  return { item, deck: { items: [item], footer, frame: L.frame } };
}

export function buildDeck(plan: PlanDoc, profile: TemplateProfile, inDocument = true): Deck {
  const L = pickLayouts(profile, inDocument);
  const nums = sectionNumbers(plan);
  const accents = L.sections.map((l) => l.accent).filter((a): a is string => !!a);
  const rotation = accents.length ? accents : fallbackAccents(profile);
  const items: DeckItem[] = [];

  items.push({ kind: 'cover', layout: L.cover, title: plan.title, subtitle: plan.subtitle || today() });
  const numbered = plan.sections.filter((s) => nums.has(s.id));
  if (plan.agenda && numbered.length) items.push({ kind: 'agenda', layout: L.agenda, entries: numbered.map((s) => ({ num: nums.get(s.id)!, title: s.title })) });

  let dividers = 0;
  let images = 0;
  for (const s of plan.sections) {
    const num = nums.get(s.id);
    // Chaque partie avec intercalaire prend la couleur suivante ; les autres gardent la première
    const k = num ? dividers++ : 0;
    const accent = rotation[k % rotation.length];
    if (num) items.push({ kind: 'section', layout: L.sections.length ? L.sections[k % L.sections.length] : undefined, num, title: s.title, accent });
    for (const slide of s.slides) {
      const zoned = zonedLayout(slide.pattern, L, slide.pattern === 'imageText' ? images++ : 0);
      items.push({ kind: 'content', layout: zoned ?? L.frame, slide, title: num ? `${num} — ${slide.title}` : slide.title, accent, composed: !zoned });
    }
  }
  if (plan.closing && L.closing) items.push({ kind: 'closing', layout: L.closing });
  return { items, footer: plan.title, frame: L.frame };
}

function today(): string {
  const s = new Date().toLocaleDateString('fr-FR', { month: 'long', year: 'numeric' });
  return s.charAt(0).toUpperCase() + s.slice(1);
}
