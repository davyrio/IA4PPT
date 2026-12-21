import { z } from 'zod';
import { PatternId } from '../planner/catalog';

/**
 * Contenu détaillé de chaque modèle de diapositive, rédigé par l'IA.
 * Tous les champs sont obligatoires (schémas stricts) ; une valeur vide « » signifie « aucun ».
 * Les nombres d'éléments sont donnés dans les consignes et ramenés aux bornes par le code.
 */
const labelled = z.object({ label: z.string(), text: z.string() });

export const SPEC_SCHEMAS = {
  bullets: z.object({ points: z.array(labelled) }),
  rows: z.object({ rows: z.array(labelled), takeaway: z.string() }),
  columns: z.object({ columns: z.array(z.object({ heading: z.string(), points: z.array(z.string()) })), takeaway: z.string() }),
  imageText: z.object({ points: z.array(labelled), imageQuery: z.string() }),
  gallery: z.object({ items: z.array(z.object({ caption: z.string(), imageQuery: z.string() })) }),
  quote: z.object({ quote: z.string(), author: z.string(), figure: z.string(), figureLabel: z.string(), points: z.array(z.string()) }),
  cards: z.object({ cards: z.array(z.object({ title: z.string(), text: z.string() })), takeaway: z.string() }),
  kpis: z.object({ kpis: z.array(z.object({ value: z.string(), label: z.string(), detail: z.string() })), takeaway: z.string() }),
  process: z.object({ steps: z.array(z.object({ title: z.string(), points: z.array(z.string()) })), takeaway: z.string() }),
  timeline: z.object({ milestones: z.array(z.object({ when: z.string(), title: z.string(), text: z.string() })), takeaway: z.string() }),
  comparison: z.object({ options: z.array(z.string()), rows: z.array(z.object({ label: z.string(), cells: z.array(z.string()) })), takeaway: z.string() }),
  table: z.object({ headers: z.array(z.string()), rows: z.array(z.array(z.string())), takeaway: z.string() }),
  swot: z.object({ items: z.array(z.object({ title: z.string(), text: z.string() })), takeaway: z.string() }),
  pyramid: z.object({ items: z.array(z.object({ title: z.string(), text: z.string() })), takeaway: z.string() }),
  funnel: z.object({ items: z.array(z.object({ title: z.string(), text: z.string() })), takeaway: z.string() }),
} satisfies Record<PatternId, z.ZodTypeAny>;

export type SpecOf<P extends PatternId> = z.infer<(typeof SPEC_SCHEMAS)[P]>;
export type AnySpec = { [P in PatternId]: { pattern: P; spec: SpecOf<P> } }[PatternId];

/** Consignes de rédaction par modèle : nombre d'éléments et budgets de mots (tirés de la place disponible). */
export const SPEC_GUIDES: Record<PatternId, string> = {
  bullets: '3 à 5 points. label : 1 à 4 mots (ou « » si inutile) ; text : 25 mots au plus.',
  rows: '3 à 5 lignes. label : 2 à 4 mots ; text : 30 mots au plus, une ou deux phrases. takeaway : « » (pas de bandeau).',
  columns: '2 ou 3 colonnes. heading : 2 à 4 mots ; points : 2 à 4 par colonne, 14 mots au plus chacun. takeaway : une phrase de 20 mots au plus, ou « ».',
  imageText: '2 à 4 points. label : 1 à 4 mots ; text : 22 mots au plus. imageQuery : 2 à 4 mots-clés EN ANGLAIS pour une photo libre de droits (scène concrète, sans texte).',
  gallery: 'Exactement 3 éléments. caption : 12 mots au plus ; imageQuery : 2 à 4 mots-clés EN ANGLAIS pour une photo.',
  quote: 'quote : 30 mots au plus, sans guillemets ; author : fonction ou nom, 8 mots au plus ; figure : un chiffre court (« 72 % », « x3 », « 1 200 ») ; figureLabel : 10 mots au plus ; points : 2 à 4, 12 mots au plus chacun.',
  cards: '3 à 6 cartes (4 de préférence). title : 1 à 3 mots ; text : 20 mots au plus (15 si 5 cartes, 10 si 6). takeaway : une phrase de 20 mots au plus qui conclut, ou « ».',
  kpis: '2 à 4 chiffres. value : 7 caractères au plus (« 80 % », « +300 % », « 3,9 M€ ») ; label : 1 à 3 mots ; detail : 10 mots au plus, ou « ». takeaway : une phrase de 20 mots au plus, ou « ».',
  process: '3 à 5 étapes. title : 1 à 3 mots ; points : 2 ou 3 par étape, 8 mots au plus chacun. takeaway : une phrase de 20 mots au plus, ou « ».',
  timeline: '3 à 7 jalons dans l\'ordre chronologique. when : 12 caractères au plus (« T1 2027 », « 2028 », « Mois 3 ») ; title : 1 à 3 mots ; text : 12 mots au plus. takeaway : une phrase, ou « ».',
  comparison: 'options : 2 ou 3 intitulés de colonnes (« Aujourd\'hui », « Demain »…) ; rows : 3 à 5 critères ; label : 1 à 3 mots ; cells : exactement une cellule par option, 15 mots au plus. takeaway : une phrase, ou « ».',
  swot: 'Exactement 4 éléments dans l\'ordre forces, faiblesses, opportunités, menaces. title : « Forces », « Faiblesses », « Opportunités », « Menaces » ; text : 8 à 10 mots, pas davantage (le visuel de la trame a de petites cases). takeaway : une phrase, ou « ».',
  pyramid: 'Exactement 4 niveaux, du sommet à la base. title : 1 à 3 mots ; text : 18 mots au plus. takeaway : une phrase, ou « ».',
  funnel: 'Exactement 5 étapes, de la plus large à la plus étroite. title : 1 à 3 mots ; text : 10 mots au plus. takeaway : une phrase, ou « ».',
  table: 'headers : 2 à 5 colonnes, 1 à 3 mots ; rows : 2 à 8 lignes, autant de cellules que de colonnes, 8 mots au plus par cellule. takeaway : une phrase (total, source, hypothèse), ou « ».',
};

const clip = <T,>(a: T[], min: number, max: number, filler: () => T): T[] => {
  const out = a.slice(0, max);
  while (out.length < min) out.push(filler());
  return out;
};
const TODO = '[à compléter]';

/** Ramène le contenu aux bornes du modèle (l'IA peut en donner trop ou trop peu). */
export function normalise(s: AnySpec): AnySpec {
  const l = () => ({ label: '', text: TODO });
  switch (s.pattern) {
    case 'bullets':
      return { ...s, spec: { points: clip(s.spec.points, 1, 6, l) } };
    case 'rows':
      return { ...s, spec: { ...s.spec, rows: clip(s.spec.rows, 2, 5, l) } };
    case 'columns':
      return { ...s, spec: { ...s.spec, columns: clip(s.spec.columns, 2, 3, () => ({ heading: TODO, points: [] })).map((c) => ({ ...c, points: c.points.slice(0, 5) })) } };
    case 'imageText':
      return { ...s, spec: { ...s.spec, points: clip(s.spec.points, 1, 5, l) } };
    case 'gallery':
      return { ...s, spec: { items: clip(s.spec.items, 3, 3, () => ({ caption: TODO, imageQuery: '' })) } };
    case 'quote':
      return { ...s, spec: { ...s.spec, points: s.spec.points.slice(0, 4) } };
    case 'cards':
      return { ...s, spec: { ...s.spec, cards: clip(s.spec.cards, 2, 6, () => ({ title: TODO, text: '' })) } };
    case 'kpis':
      return { ...s, spec: { ...s.spec, kpis: clip(s.spec.kpis, 2, 4, () => ({ value: 'XX', label: TODO, detail: '' })) } };
    case 'process':
      return { ...s, spec: { ...s.spec, steps: clip(s.spec.steps, 2, 5, () => ({ title: TODO, points: [] })).map((x) => ({ ...x, points: x.points.slice(0, 4) })) } };
    case 'timeline':
      return { ...s, spec: { ...s.spec, milestones: clip(s.spec.milestones, 2, 7, () => ({ when: '…', title: TODO, text: '' })) } };
    case 'comparison': {
      const options = clip(s.spec.options, 2, 3, () => TODO);
      const rows = clip(s.spec.rows, 1, 6, () => ({ label: TODO, cells: [] })).map((r) => ({ ...r, cells: clip(r.cells, options.length, options.length, () => '') }));
      return { ...s, spec: { ...s.spec, options, rows } };
    }
    case 'swot':
      return { ...s, spec: { ...s.spec, items: clip(s.spec.items, 4, 4, () => ({ title: TODO, text: '' })) } };
    case 'pyramid':
      return { ...s, spec: { ...s.spec, items: clip(s.spec.items, 4, 4, () => ({ title: TODO, text: '' })) } };
    case 'funnel':
      return { ...s, spec: { ...s.spec, items: clip(s.spec.items, 5, 5, () => ({ title: TODO, text: '' })) } };
    case 'table': {
      const headers = clip(s.spec.headers, 1, 6, () => '');
      const rows = clip(s.spec.rows, 1, 10, () => []).map((r) => clip(r, headers.length, headers.length, () => ''));
      return { ...s, spec: { ...s.spec, headers, rows } };
    }
  }
}
