/**
 * Graphique collé (Excel) mis à la charte : couleurs des séries, polices, quadrillage et fonds.
 * Données, type de graphique, formats de nombre et légende sont conservés. Seul le XML du
 * graphique change ; l'ordre des éléments suit le schéma DrawingML (PowerPoint refuse sinon).
 */

const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';

export interface ChartCharter {
  /** Couleurs des séries, dans l'ordre (« #RRGGBB ») ; la première est l'accent de la partie */
  colors: string[];
  text: string;
  title: string;
  grid: string;
  heading: string;
  body: string;
}

const children = (el: Element, ns: string, ...names: string[]) => Array.from(el.children).filter((c) => c.namespaceURI === ns && names.includes(c.localName));
const child = (el: Element, name: string, ns = C) => children(el, ns, name)[0];
const all = (el: Element | Document, name: string, ns = C) => Array.from(el.getElementsByTagNameNS(ns, name));
const hex = (c: string) => c.replace('#', '').toUpperCase();

/** Élément « a:x » ou « c:x » avec ses attributs et enfants. */
function make(doc: Document, qname: string, attrs: Record<string, string | number> = {}, kids: Element[] = []): Element {
  const el = doc.createElementNS(qname.startsWith('a:') ? A : C, qname);
  for (const [k, v] of Object.entries(attrs)) el.setAttribute(k, String(v));
  for (const k of kids) el.appendChild(k);
  return el;
}

const solid = (doc: Document, color: string) => make(doc, 'a:solidFill', {}, [make(doc, 'a:srgbClr', { val: hex(color) })]);
const noFill = (doc: Document) => make(doc, 'a:noFill');
const line = (doc: Document, color: string | null, width = 9525) => make(doc, 'a:ln', { w: width }, [color ? solid(doc, color) : noFill(doc)]);

/** Insère `el` avant le premier des éléments nommés, sinon à la fin. */
function insertBefore(parent: Element, el: Element, ...names: string[]) {
  parent.insertBefore(el, children(parent, C, ...names)[0] ?? null);
}

/** Remplace le `c:spPr` de `parent` (placé avant `next`). */
function setShape(parent: Element, parts: Element[], ...next: string[]) {
  const sp = make(parent.ownerDocument, 'c:spPr', {}, parts);
  const old = child(parent, 'spPr');
  if (old) parent.replaceChild(sp, old);
  else insertBefore(parent, sp, ...next, 'extLst');
}

/** Couleur et police d'une propriété de texte, tailles et graisses conservées. */
function paintRun(rpr: Element, color: string, font: string) {
  const doc = rpr.ownerDocument;
  for (const c of children(rpr, A, 'noFill', 'solidFill', 'gradFill', 'pattFill', 'effectLst', 'latin', 'ea', 'cs', 'sym')) rpr.removeChild(c);
  const ln = child(rpr, 'ln', A);
  rpr.insertBefore(solid(doc, color), ln ? ln.nextSibling : rpr.firstChild);
  rpr.insertBefore(make(doc, 'a:latin', { typeface: font }), children(rpr, A, 'hlinkClick', 'hlinkMouseOver', 'extLst')[0] ?? null);
}

const textProps = (doc: Document, color: string, font: string, size?: number) => {
  const def = make(doc, 'a:defRPr', size ? { sz: size } : {});
  paintRun(def, color, font);
  return make(doc, 'c:txPr', {}, [make(doc, 'a:bodyPr'), make(doc, 'a:lstStyle'), make(doc, 'a:p', {}, [make(doc, 'a:pPr', {}, [def]), make(doc, 'a:endParaRPr', { lang: 'fr-FR' })])]);
};

/** Texte lisible sur un aplat de cette couleur. */
function onFill(color: string) {
  const n = parseInt(hex(color), 16);
  return 0.299 * (n >> 16) + 0.587 * ((n >> 8) & 255) + 0.114 * (n & 255) > 150 ? '#1A1A1A' : '#FFFFFF';
}

/** Élément volontairement invisible (cascade, repères) : on le laisse ainsi. */
const invisible = (el: Element) => {
  const sp = child(el, 'spPr');
  return !!sp && !!child(sp, 'noFill', A);
};

export interface ChartData {
  title: string;
  categories: string[];
  series: { name: string; values: string[] }[];
}

/** Données d'un graphique, lues dans les caches de son XML. */
export function chartData(xml: string): ChartData {
  const doc = new DOMParser().parseFromString(xml, 'application/xml');
  const points = (el: Element | undefined) => (el ? all(el, 'pt').map((p) => child(p, 'v')?.textContent ?? '') : []);
  const series = all(doc, 'ser');
  const title = all(doc, 'title')[0];
  return {
    title: title ? all(title, 't', A).map((t) => t.textContent).join('') : '',
    categories: points(series[0] && (child(series[0], 'cat') ?? child(series[0], 'xVal'))),
    series: series.map((s) => ({ name: points(child(s, 'tx')).join(' '), values: points(child(s, 'val') ?? child(s, 'yVal')) })),
  };
}

export function charterChartXml(xml: string, st: ChartCharter): string {
  const doc = new DOMParser().parseFromString(xml, 'application/xml');
  const space = doc.documentElement;
  if (space.localName !== 'chartSpace' || doc.getElementsByTagName('parsererror').length) throw new Error('graphique illisible');
  const chart = child(space, 'chart');
  const plot = chart && child(chart, 'plotArea');
  if (!chart || !plot) throw new Error('graphique illisible');

  // Style et palette d'origine (Excel)
  for (const el of Array.from(space.children)) if (['style', 'clrMapOvr', 'AlternateContent'].includes(el.localName)) space.removeChild(el);

  // Fonds et cadres
  setShape(space, [noFill(doc), line(doc, null)], 'txPr', 'externalData', 'printSettings', 'userShapes');
  setShape(plot, [noFill(doc), line(doc, null)]);
  const legend = child(chart, 'legend');
  if (legend) setShape(legend, [noFill(doc), line(doc, null)], 'txPr');
  const title = child(chart, 'title');
  if (title) setShape(title, [noFill(doc), line(doc, null)], 'txPr');

  // Quadrillage et axes
  for (const g of [...all(plot, 'majorGridlines'), ...all(plot, 'minorGridlines')]) setShape(g, [line(doc, st.grid)]);
  for (const ax of ['catAx', 'valAx', 'dateAx', 'serAx'].flatMap((n) => all(plot, n))) {
    const sp = child(ax, 'spPr');
    const ln = sp && child(sp, 'ln', A);
    const hidden = !!ln && !!child(ln, 'noFill', A);
    setShape(ax, [noFill(doc), line(doc, hidden ? null : '#BFBFBF')], 'txPr', 'crossAx');
  }

  // Textes : tous à la police et à la couleur de la charte, titre à la police des titres
  for (const name of ['defRPr', 'rPr', 'endParaRPr']) for (const r of all(doc, name, A)) paintRun(r, st.text, st.body);
  if (title) {
    for (const name of ['defRPr', 'rPr'])
      for (const r of all(title, name, A)) {
        paintRun(r, st.title, st.heading);
        if (!r.getAttribute('sz')) r.setAttribute('sz', '1600');
        r.setAttribute('b', '1');
      }
  }
  const base = textProps(doc, st.text, st.body, 1100);
  const oldBase = child(space, 'txPr');
  if (oldBase) space.replaceChild(base, oldBase);
  else insertBefore(space, base, 'externalData', 'printSettings', 'userShapes', 'extLst');

  // Séries
  let index = 0;
  for (const group of Array.from(plot.children).filter((g) => g.localName.endsWith('Chart'))) {
    const kind = group.localName;
    const round = /pie|doughnut/i.test(kind);
    const stroked = kind === 'lineChart' || kind === 'scatterChart' || (kind === 'radarChart' && child(group, 'radarStyle')?.getAttribute('val') !== 'filled');
    const stacked = /stacked/i.test(child(group, 'grouping')?.getAttribute('val') ?? '');
    // Secteurs : teintes claires à moyennes, lisibles sous un texte sombre
    const slices = [st.colors[0], '#BFBFBF', st.colors[4] ?? st.colors[0], '#D9D9D9', '#8C8C8C'];
    const series = children(group, C, 'ser');
    if (!round) child(group, 'varyColors')?.setAttribute('val', '0');
    for (const ser of series) {
      const color = st.colors[index % st.colors.length];
      index++;
      const after = child(ser, 'tx') ?? child(ser, 'order') ?? child(ser, 'idx');
      const place = (parts: Element[]) => {
        const sp = make(doc, 'c:spPr', {}, parts);
        const old = child(ser, 'spPr');
        if (old) ser.replaceChild(sp, old);
        else ser.insertBefore(sp, after?.nextSibling ?? null);
      };
      const points = children(ser, C, 'dPt');
      if (round) {
        const count = Number(all(child(ser, 'val') ?? ser, 'ptCount')[0]?.getAttribute('val') ?? points.length);
        points.forEach((p) => ser.removeChild(p));
        const next = children(ser, C, 'dLbls', 'trendline', 'errBars', 'cat', 'val', 'shape', 'extLst')[0] ?? null;
        for (let i = 0; i < count; i++)
          ser.insertBefore(
            make(doc, 'c:dPt', {}, [make(doc, 'c:idx', { val: i }), make(doc, 'c:bubble3D', { val: 0 }), make(doc, 'c:spPr', {}, [solid(doc, slices[i % slices.length]), line(doc, '#FFFFFF', 19050)])]),
            next
          );
        place([solid(doc, slices[0])]);
        continue;
      }
      // Un point peint à part perd sa couleur d'origine ; un point masqué le reste
      for (const p of points) if (!invisible(p)) ser.removeChild(p);
      if (stroked) {
        const ln = child(child(ser, 'spPr') ?? ser, 'ln', A);
        const noLine = !!ln && !!child(ln, 'noFill', A);
        place([noLine ? line(doc, null) : line(doc, color, 28575)]);
        // Points : aussi quand Excel les laisse automatiques (sans élément propre à la série)
        let marker = child(ser, 'marker');
        const marked = child(group, 'marker')?.getAttribute('val') === '1' || /marker/i.test(child(group, 'scatterStyle')?.getAttribute('val') ?? '');
        if (!marker && marked) {
          marker = make(doc, 'c:marker');
          ser.insertBefore(marker, child(ser, 'spPr')!.nextSibling);
        }
        if (marker && child(marker, 'symbol')?.getAttribute('val') !== 'none') setShape(marker, [solid(doc, color), line(doc, color)]);
      } else if (!invisible(ser)) place([solid(doc, color), line(doc, null)]);

      // Barres empilées : étiquettes posées sur l'aplat
      const labels = child(ser, 'dLbls');
      if (labels && stacked && !child(labels, 'delete')) {
        const tx = textProps(doc, onFill(color), st.body);
        const old = child(labels, 'txPr');
        if (old) labels.replaceChild(tx, old);
        else insertBefore(labels, tx, 'dLblPos', 'showLegendKey');
      }
    }
    // Camembert : étiquettes hors des secteurs
    if (kind === 'pieChart' || kind === 'pie3DChart')
      for (const labels of all(group, 'dLbls'))
        for (const el of [labels, ...children(labels, C, 'dLbl')]) {
          if (child(el, 'delete') || !child(el, 'showLegendKey')) continue;
          const pos = child(el, 'dLblPos');
          if (pos) pos.setAttribute('val', 'outEnd');
          else insertBefore(el, make(doc, 'c:dLblPos', { val: 'outEnd' }), 'showLegendKey');
        }
  }

  const out = new XMLSerializer().serializeToString(doc);
  return out.startsWith('<?xml') ? out : `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>${out}`;
}
