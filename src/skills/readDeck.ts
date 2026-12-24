import type JSZip from 'jszip';

/**
 * Présentation d'exemple lue avec sa structure : titres, textes, tableaux, graphiques et images de
 * chaque diapositive. Sert à proposer une trame, jamais à recopier le contenu.
 */
const decode = (s: string) =>
  s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&#(\d+);/g, (_, n) => String.fromCodePoint(Number(n))).replace(/&amp;/g, '&');
const paras = (xml: string) =>
  [...xml.matchAll(/<a:p>([\s\S]*?)<\/a:p>|<a:p [^>]*>([\s\S]*?)<\/a:p>/g)]
    .map((m) => decode([...(m[1] ?? m[2]).matchAll(/<a:t>([^<]*)<\/a:t>|<a:br\/?>/g)].map((t) => t[1] ?? ' ').join('')).replace(/\s+/g, ' ').trim())
    .filter(Boolean);
const cut = (s: string, n: number) => (s.length > n ? `${s.slice(0, n - 1)}…` : s);

function tableText(xml: string): string {
  const rows = [...xml.matchAll(/<a:tr[ >][\s\S]*?<\/a:tr>/g)].map((r) => [...r[0].matchAll(/<a:tc[ >][\s\S]*?<\/a:tc>/g)].map((c) => cut(paras(c[0]).join(' '), 60)).join(' | '));
  return `[Tableau, ${rows.length} lignes]\n${rows.slice(0, 26).join('\n')}${rows.length > 26 ? '\n…' : ''}`;
}

const KIND: [string, string][] = [
  ['lineChart', 'courbes'],
  ['pieChart', 'secteurs'],
  ['doughnutChart', 'anneau'],
  ['areaChart', 'aires'],
  ['scatterChart', 'nuage de points'],
];
function chartText(xml: string): string {
  const kinds = KIND.filter(([k]) => xml.includes(`<c:${k}>`)).map(([, l]) => l);
  if (xml.includes('<c:barChart>')) kinds.unshift(/<c:barDir val="bar"/.test(xml) ? 'barres horizontales' : 'histogramme');
  const points = (part: string) => [...part.matchAll(/<c:pt [^>]*>\s*<c:v>([^<]*)<\/c:v>/g)].map((m) => decode(m[1]));
  const series = [...xml.matchAll(/<c:ser>([\s\S]*?)<\/c:ser>/g)].slice(0, 6).map((m) => {
    const name = points(/<c:tx>([\s\S]*?)<\/c:tx>/.exec(m[1])?.[1] ?? '')[0] ?? 'série';
    const cats = points(/<c:cat>([\s\S]*?)<\/c:cat>/.exec(m[1])?.[1] ?? '');
    const vals = points(/<c:val>([\s\S]*?)<\/c:val>/.exec(m[1])?.[1] ?? '');
    return `${name} : ${vals.slice(0, 15).map((v, i) => `${cats[i] ?? i + 1} = ${Number.isFinite(Number(v)) ? Number(Number(v).toFixed(2)) : v}`).join(' ; ')}`;
  });
  return `[Graphique : ${kinds.join(' et ') || 'autre'}]\n${series.join('\n')}`;
}

export async function readDeck(zip: JSZip): Promise<string> {
  const text = async (p: string) => (await zip.file(p)?.async('string')) ?? '';
  const pres = await text('ppt/presentation.xml');
  const rels = async (part: string) => {
    const xml = await text(part.replace(/([^/]+)$/, '_rels/$1.rels'));
    const base = part.split('/').slice(0, -1);
    return new Map(
      [...xml.matchAll(/<Relationship [^>]*>/g)].map((m) => {
        const target = /Target="([^"]*)"/.exec(m[0])?.[1] ?? '';
        const path = target.startsWith('/') ? target.slice(1) : target.split('/').reduce((a, x) => (x === '..' ? a.slice(0, -1) : [...a, x]), base).join('/');
        return [/ Id="([^"]*)"/.exec(m[0])?.[1] ?? '', path] as const;
      })
    );
  };
  const presRels = await rels('ppt/presentation.xml');
  // Ordre de la présentation, pas celui des noms de fichiers
  const order = [...pres.matchAll(/<p:sldId [^>]*r:id="([^"]*)"/g)].map((m) => presRels.get(m[1]) ?? '').filter(Boolean);
  const out: string[] = [];
  for (const [i, part] of order.entries()) {
    const xml = await text(part);
    if (/<p:sld [^>]*show="0"/.test(xml)) continue;
    const links = await rels(part);
    let title = '';
    const body: string[] = [];
    let pictures = 0;
    for (const m of xml.matchAll(/<p:(sp|pic|graphicFrame)>([\s\S]*?)<\/p:\1>/g)) {
      const [, tag, inner] = m;
      if (tag === 'pic') pictures++;
      else if (tag === 'graphicFrame') {
        if (inner.includes('<a:tbl>')) body.push(tableText(inner));
        else {
          const id = /<c:chart [^>]*r:id="([^"]*)"/.exec(inner)?.[1];
          if (id) body.push(chartText(await text(links.get(id) ?? '')));
          else body.push('[Objet : schéma ou image]');
        }
      } else {
        const t = paras(inner);
        if (!t.length || /<p:ph [^>]*type="(sldNum|ftr|dt)"/.test(inner)) continue;
        if (!title && /<p:ph [^>]*type="(title|ctrTitle)"/.test(inner)) title = t.join(' ');
        else body.push(cut(t.join('\n'), 600));
      }
    }
    out.push(`--- Diapositive ${i + 1}${title ? ` : ${title}` : ''} ---${pictures ? `\n[${pictures} image${pictures > 1 ? 's' : ''}]` : ''}\n${cut(body.join('\n'), 3500)}`);
  }
  return out.join('\n\n');
}
