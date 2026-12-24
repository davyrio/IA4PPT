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
  comparison: z.object({ options: z.array(z.string()), rows: z.array(z.object({ label: z.string(), cells: z.array(z.string()) })), highlight: z.number(), takeaway: z.string() }),
  table: z.object({ headers: z.array(z.string()), rows: z.array(z.array(z.string())), highlight: z.number(), takeaway: z.string() }),
  swot: z.object({ items: z.array(z.object({ title: z.string(), text: z.string() })), takeaway: z.string() }),
  pyramid: z.object({ items: z.array(z.object({ title: z.string(), text: z.string() })), takeaway: z.string() }),
  funnel: z.object({ items: z.array(z.object({ title: z.string(), text: z.string() })), takeaway: z.string() }),
  chart: z.object({
    kind: z.enum(['line', 'column', 'bar']),
    categories: z.array(z.string()),
    series: z.array(z.object({ name: z.string(), values: z.array(z.number()) })),
    unit: z.string(),
    highlights: z.array(z.object({ value: z.string(), label: z.string() })),
    source: z.string(),
    takeaway: z.string(),
  }),
  gantt: z.object({
    periods: z.array(z.string()),
    tasks: z.array(z.object({ group: z.string(), label: z.string(), start: z.number(), end: z.number(), tag: z.string(), load: z.string() })),
    legend: z.array(z.object({ tag: z.string(), label: z.string() })),
    takeaway: z.string(),
  }),
  gap: z.object({
    periods: z.array(z.string()),
    rows: z.array(z.object({ label: z.string(), current: z.string(), previous: z.string(), gap: z.string(), change: z.string() })),
    history: z.array(z.object({ label: z.string(), value: z.number() })),
    unit: z.string(),
    reminders: z.array(z.object({ value: z.string(), label: z.string() })),
    takeaway: z.string(),
  }),
  tiles: z.object({ tiles: z.array(z.object({ value: z.string(), label: z.string(), detail: z.string(), ring: z.number() })), lead: z.number(), takeaway: z.string() }),
  balance: z.object({
    years: z.array(z.object({ label: z.string(), assets: z.array(z.object({ label: z.string(), value: z.number() })), liabilities: z.array(z.object({ label: z.string(), value: z.number() })) })),
    unit: z.string(),
    reminders: z.array(z.object({ value: z.string(), label: z.string() })),
    takeaway: z.string(),
  }),
} satisfies Record<PatternId, z.ZodTypeAny>;

/** Tableau posé par le code : totaux, groupes de lignes et en-têtes en bandeau. */
export interface TableExtras {
  /** Lignes mises en valeur */
  strong?: number[];
  /** Séparation (et titre éventuel) avant la ligne indiquée */
  breaks?: { at: number; title: string }[];
  band?: boolean;
}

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
  comparison: 'options : 2 ou 3 intitulés de colonnes (« Aujourd\'hui », « Demain »…) ; rows : 3 à 5 critères ; label : 1 à 3 mots ; cells : exactement une cellule par option, 15 mots au plus. highlight : numéro de l\'option à mettre en avant (la recommandée, la cible, « nous »), à partir de 1, ou 0. takeaway : une phrase, ou « ».',
  swot: 'Exactement 4 éléments dans l\'ordre forces, faiblesses, opportunités, menaces. title : « Forces », « Faiblesses », « Opportunités », « Menaces » ; text : 8 à 10 mots, pas davantage (le visuel de la trame a de petites cases). takeaway : une phrase, ou « ».',
  pyramid: 'Exactement 4 niveaux, du sommet à la base. title : 1 à 3 mots ; text : 18 mots au plus. takeaway : une phrase, ou « ».',
  funnel: 'Exactement 5 étapes, de la plus large à la plus étroite. title : 1 à 3 mots ; text : 10 mots au plus. takeaway : une phrase, ou « ».',
  chart:
    "kind : « line » pour une évolution dans le temps, « column » pour comparer des périodes ou des catégories, « bar » pour un classement (libellés longs). categories : 3 à 12, courtes (« Janv. », « 2025 », « Nord ») ; series : 1 à 3 séries, la première est la principale ; name : 1 à 3 mots ; values : un nombre par catégorie, sans unité (point décimal), réels ou fournis par l'utilisateur, sinon des ordres de grandeur plausibles signalés dans takeaway. unit : « k€ », « % », « ETP »… ou « ». highlights : 0 à 3 chiffres à retenir ; value : 9 caractères au plus (« −21,9 k€ », « +12 % ») ; label : 15 mots au plus. source : origine des données, 15 mots au plus, ou « ». takeaway : une phrase, ou « ».",
  gantt:
    "periods : 3 à 12 colonnes de temps dans l'ordre (« Janv. », « Févr. »… ou « T1 2027 »). tasks : 3 à 12 actions dans l'ordre du planning ; group : thème de 1 à 3 mots, identique pour les actions d'un même thème (consécutives), ou « » ; label : 8 mots au plus ; start et end : numéros des périodes de début et de fin, à partir de 1 (end ≥ start) ; tag : priorité ou statut court (« P0 », « P1 », « Fait », « En cours »), ou « » ; load : charge courte (« 15 j », « 2 ETP »), ou « ». legend : une entrée par tag utilisé, label de 1 à 3 mots, ou [] sans tag. takeaway : une phrase, ou « ».",
  gap:
    "periods : les deux périodes, la plus récente d'abord (« 2025 », « 2024 »). rows : 1 à 3 lignes, la première est l'indicateur principal (montants), les suivantes le situent (poids dans l'activité, moyenne du secteur) ; label : 1 à 4 mots ; current et previous : valeurs avec leur unité ; gap : écart signé (« +12 400 € », « -1,2 pt »), ou « » ; change : évolution signée en %, ou « ». history : 2 à 5 périodes dans l'ordre du temps, valeurs de l'indicateur principal sans unité, ou [] ; unit : unité de history. reminders : 0 à 2 rappels (« -2,5 % », « Chiffre d'affaires »). takeaway : une phrase, ou « ».",
  tiles: "tiles : 5 à 8 indicateurs. value : 12 caractères au plus, avec l'unité ; label : 1 à 4 mots ; detail : 8 mots au plus, ou « » ; ring : part de 0 à 100 quand l'indicateur est un pourcentage d'un tout, sinon -1. lead : numéro de l'indicateur principal, à partir de 1, ou 0. takeaway : une phrase, ou « ».",
  balance: "years : 1 ou 2 exercices, le plus récent d'abord ; assets : 2 à 6 postes d'actif ; liabilities : 2 à 6 postes de passif ; value : nombre positif, sans unité ; les deux totaux sont égaux. unit : « € » ou « k€ ». reminders : 0 à 3 repères (« 45 200 € », « Fonds de roulement »). takeaway : une phrase, ou « ».",
  table: 'headers : 2 à 5 colonnes, 1 à 3 mots ; rows : 2 à 8 lignes, autant de cellules que de colonnes, 8 mots au plus par cellule. highlight : numéro de la colonne de valeurs à mettre en avant (sans compter la première colonne de libellés), à partir de 1, ou 0. takeaway : une phrase (total, source, hypothèse), ou « ».',
};

const clip = <T,>(a: T[], min: number, max: number, filler: () => T): T[] => {
  const out = a.slice(0, max);
  while (out.length < min) out.push(filler());
  return out;
};
const TODO = '[à compléter]';
/** Lignes qu'un tableau peut porter (les longs tableaux collés sont repris en entier). */
export const LONG_TABLE_ROWS = 20;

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
      const highlight = Math.min(options.length, Math.max(0, Math.round(Number(s.spec.highlight) || 0)));
      return { ...s, spec: { ...s.spec, options, rows, highlight } };
    }
    case 'swot':
      return { ...s, spec: { ...s.spec, items: clip(s.spec.items, 4, 4, () => ({ title: TODO, text: '' })) } };
    case 'pyramid':
      return { ...s, spec: { ...s.spec, items: clip(s.spec.items, 4, 4, () => ({ title: TODO, text: '' })) } };
    case 'funnel':
      return { ...s, spec: { ...s.spec, items: clip(s.spec.items, 5, 5, () => ({ title: TODO, text: '' })) } };
    case 'chart': {
      const categories = clip(s.spec.categories, 2, 12, () => '…');
      const series = clip(s.spec.series, 1, 3, () => ({ name: TODO, values: [] })).map((x) => ({ ...x, values: clip(x.values.map((v) => (Number.isFinite(v) ? v : 0)), categories.length, categories.length, () => 0) }));
      // Unité inconnue : répétée sur chaque étiquette, la mention rendrait le graphique illisible
      const unit = /compl[ée]ter/i.test(s.spec.unit) ? '' : s.spec.unit;
      return { ...s, spec: { ...s.spec, unit, categories, series, highlights: s.spec.highlights.slice(0, 3) } };
    }
    case 'gantt': {
      const periods = clip(s.spec.periods, 2, 12, () => '…');
      const n = periods.length;
      const bound = (v: number) => Math.min(n, Math.max(1, Math.round(Number.isFinite(v) ? v : 1)));
      const tasks = clip(s.spec.tasks, 1, 12, () => ({ group: '', label: TODO, start: 1, end: 1, tag: '', load: '' })).map((t) => {
        const start = bound(t.start);
        // Charge inconnue : colonne étroite, laissée vide plutôt qu'une mention « à compléter » illisible
        return { ...t, load: /compléter/i.test(t.load) ? '' : t.load, start, end: Math.max(start, bound(t.end)) };
      });
      return { ...s, spec: { ...s.spec, periods, tasks, legend: s.spec.legend.slice(0, 6) } };
    }
    case 'gap': {
      const periods = clip(s.spec.periods, 2, 2, () => '…');
      const rows = clip(s.spec.rows, 1, 4, () => ({ label: TODO, current: 'XX', previous: 'XX', gap: '', change: '' }));
      return { ...s, spec: { ...s.spec, periods, rows, history: s.spec.history.filter((h) => Number.isFinite(h.value)).slice(-5), reminders: s.spec.reminders.slice(0, 2) } };
    }
    case 'tiles': {
      const tiles = clip(s.spec.tiles, 2, 9, () => ({ value: 'XX', label: TODO, detail: '', ring: -1 })).map((x) => ({ ...x, ring: Number.isFinite(x.ring) && x.ring >= 0 ? Math.min(100, x.ring) : -1 }));
      return { ...s, spec: { ...s.spec, tiles, lead: Math.min(tiles.length, Math.max(0, Math.round(Number(s.spec.lead) || 0))) } };
    }
    case 'balance': {
      const posts = (l: { label: string; value: number }[]) => l.filter((x) => Number.isFinite(x.value) && x.value > 0).slice(0, 7);
      const years = clip(s.spec.years, 1, 2, () => ({ label: TODO, assets: [], liabilities: [] })).map((y) => ({ ...y, assets: posts(y.assets), liabilities: posts(y.liabilities) }));
      return { ...s, spec: { ...s.spec, years, reminders: s.spec.reminders.slice(0, 3) } };
    }
    case 'table': {
      const headers = clip(s.spec.headers, 1, 6, () => '');
      const rows = clip(s.spec.rows, 1, LONG_TABLE_ROWS, () => []).map((r) => clip(r, headers.length, headers.length, () => ''));
      const highlight = Math.min(Math.max(0, headers.length - 1), Math.max(0, Math.round(Number(s.spec.highlight) || 0)));
      return { ...s, spec: { ...s.spec, headers, rows, highlight } };
    }
  }
}
