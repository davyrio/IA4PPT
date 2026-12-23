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

/** Mélange reproductible : le même plan garde les mêmes couleurs. */
function shuffled<T>(list: T[], seed: number): T[] {
  const out = [...list];
  let s = seed >>> 0;
  for (let i = out.length - 1; i > 0; i--) {
    s = (s + 0x6d2b79f5) >>> 0;
    let t = Math.imul(s ^ (s >>> 15), 1 | s);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    const j = ((t ^ (t >>> 14)) >>> 0) % (i + 1);
    [out[i], out[j]] = [out[j], out[i]];
  }
  return out;
}

/** Couleurs que peuvent prendre les parties : celles des intercalaires, sinon la palette. */
export function partAccents(p: TemplateProfile): string[] {
  const list = pickLayouts(p, true).sections.map((l) => l.accent).filter((a): a is string => !!a);
  return [...new Set(list.length ? list : fallbackAccents(p))];
}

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
  // Ordre des couleurs tiré au sort pour chaque plan ; aucune ne revient avant un tour complet
  const mixed = plan.palette !== undefined;
  let sections = mixed ? shuffled(L.sections, plan.palette!) : L.sections;
  if (mixed && sections.length > 1 && L.cover?.accent && sections[0].accent === L.cover.accent) sections = [...sections.slice(1), sections[0]];
  const accents = sections.map((l) => l.accent).filter((a): a is string => !!a);
  const rotation = accents.length ? accents : mixed ? shuffled(fallbackAccents(profile), plan.palette!) : fallbackAccents(profile);
  const items: DeckItem[] = [];

  items.push({ kind: 'cover', layout: L.cover, title: plan.title, subtitle: plan.subtitle || today() });
  const numbered = plan.sections.filter((s) => nums.has(s.id));
  if (plan.agenda && numbered.length) items.push({ kind: 'agenda', layout: L.agenda, entries: numbered.map((s) => ({ num: nums.get(s.id)!, title: s.title })) });

  let dividers = 0;
  let images = 0;
  for (const s of plan.sections) {
    const num = nums.get(s.id);
    // Chaque partie prend la couleur suivante (anciens plans : seulement celles avec intercalaire)
    const k = num || mixed ? dividers++ : 0;
    const accent = rotation[k % rotation.length];
    if (num) items.push({ kind: 'section', layout: sections.length ? sections[k % sections.length] : undefined, num, title: s.title, accent });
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
