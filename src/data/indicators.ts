import type { Indicator, SectorValue } from './formula';

/** Lecture des réponses de connecteur : indicateurs sociaux par mois, moyennes d'un secteur. */

function json(text: string): unknown {
  try {
    const d = JSON.parse(text) as unknown;
    const inner = Array.isArray(d) ? (d[0] as { text?: unknown })?.text : undefined;
    return typeof inner === 'string' ? JSON.parse(inner) : d;
  } catch {
    return undefined;
  }
}
const num = (v: unknown) => (typeof v === 'number' && Number.isFinite(v) ? v : null);

/** Séries mensuelles d'indicateurs ; une série annuelle est écartée (année incomplète indétectable). */
export function readIndicators(text: string, source: string): Indicator[] {
  const d = json(text) as { data?: { valuesByDataType?: unknown } } | undefined;
  const list = d?.data?.valuesByDataType;
  if (!Array.isArray(list)) return [];
  return list.flatMap((x: { atomDefinition?: { name?: string; computationType?: string }; values?: { x?: string; y?: unknown }[] }) => {
    const name = x.atomDefinition?.name;
    if (!name || !Array.isArray(x.values)) return [];
    const points = x.values.flatMap((p) => {
      const m = /^(\d{4})-(\d{2})/.exec(p.x ?? '');
      return m ? [{ year: Number(m[1]), month: Number(m[2]), value: num(p.y) }] : [];
    });
    if (new Set(points.map((p) => p.month)).size < 2) return [];
    return [{ name, total: x.atomDefinition?.computationType === 'SUM', points, source }];
  });
}

/** Moyennes d'un échantillon ; un échantillon jugé insuffisant n'est pas gardé. */
export function readSector(text: string, source: string): { list: SectorValue[]; text: string } | undefined {
  type Item = { name?: string; values?: { date?: string; benchmarkValue?: unknown; benchmarkRatio?: unknown }[] };
  type Block = { info?: { sampleSize?: unknown; sampleQuality?: string }; items?: Item[] } | null;
  const d = json(text) as { data?: { multiSourcesBenchmark?: Record<string, Block> } } | undefined;
  const all = d?.data?.multiSourcesBenchmark;
  if (!all) return undefined;
  const size = num(all.accounting?.info?.sampleSize);
  const quality = all.accounting?.info?.sampleQuality ?? '';
  if (!size || /insufficient/i.test(quality)) return { list: [], text: `Échantillon insuffisant (${size ?? 0} entreprises) : aucune moyenne du secteur n'est utilisable. Élargis les critères une fois, sinon n'en parle pas.` };
  const from = `${source}, moyenne de ${Math.round(size)} entreprises`;
  const list: SectorValue[] = [];
  for (const b of [all.accounting, all.social])
    for (const i of b?.items ?? []) {
      const v = i.values?.[i.values.length - 1];
      const year = Number(/^\d{4}/.exec(v?.date ?? '')?.[0]);
      const [ratio, value] = [num(v?.benchmarkRatio), num(v?.benchmarkValue)];
      if (i.name && year && (ratio !== null || value !== null)) list.push({ name: i.name, year, ratio, value, source: from });
    }
  const year = list[0]?.year;
  if (year) list.push({ name: 'Échantillon', year, ratio: null, value: Math.round(size), source: from });
  return { list, text: `Moyennes du secteur gardées par l'application pour les calculs (${Math.round(size)} entreprises) :\nindicateur;part du CA;montant moyen\n${list.map((x) => `${x.name};${x.ratio ?? ''};${x.value ?? ''}`).join('\n')}` };
}
