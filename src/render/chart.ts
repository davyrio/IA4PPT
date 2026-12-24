import JSZip from 'jszip';
import { Rect } from '../template/profile';
import { SpecOf } from './specs';
import { patchSlide } from './visuals';

/**
 * Graphique natif PowerPoint (courbes, colonnes, barres) : partie « chart » écrite en XML, avec son
 * classeur Excel incorporé (les données restent modifiables dans PowerPoint), ajoutée à la
 * diapositive exportée puis réinsérée, comme les visuels de la trame.
 */
type ChartSpec = SpecOf<'chart'>;

export interface ChartStyle {
  /** Couleurs des séries, la première est la principale */
  colors: string[];
  /** Texte des axes et étiquettes */
  text: string;
  /** Étiquettes de la série principale (accent lisible sur fond blanc) */
  accentText: string;
  /** Quadrillage et axe */
  grid: string;
  font: string;
  /** Une couleur par catégorie (série unique) */
  pointColors?: string[];
}

const EMU_PER_CM = 360000;
const NS = {
  c: 'http://schemas.openxmlformats.org/drawingml/2006/chart',
  a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
  r: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
  p: 'http://schemas.openxmlformats.org/presentationml/2006/main',
};
const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const hex = (c: string) => c.replace('#', '').toUpperCase();
const col = (i: number) => String.fromCharCode(66 + i); // B, C, D

/** Format des nombres : décimale si nécessaire, unité en suffixe (« 12,5 k€ »). */
export function numberFormat(spec: ChartSpec): string {
  const values = spec.series.flatMap((s) => s.values);
  const decimals = values.some((v) => Math.abs(v) < 100 && Math.round(v * 10) !== v * 10) ? '0.00' : values.some((v) => Math.abs(v) < 1000 && !Number.isInteger(v)) ? '0.0' : '0';
  const base = decimals === '0' ? '#,##0' : `#,##${decimals}`;
  const unit = spec.unit.trim();
  return unit ? `${base}" ${unit.replace(/"/g, '')}"` : base;
}

const rich = (st: ChartStyle, size: number, bold = false, color = st.text) =>
  `<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="${size}" b="${bold ? 1 : 0}"><a:solidFill><a:srgbClr val="${hex(color)}"/></a:solidFill><a:latin typeface="${esc(st.font)}"/></a:defRPr></a:pPr><a:endParaRPr lang="fr-FR"/></a:p></c:txPr>`;

const noLabels = '<c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/>';

/** Partie XML du graphique. */
export function chartXml(spec: ChartSpec, st: ChartStyle): string {
  const n = spec.categories.length;
  const fmt = numberFormat(spec);
  const line = spec.kind === 'line';
  const fewBars = !line && n * spec.series.length <= 16;
  const cats = `<c:cat><c:strRef><c:f>Feuil1!$A$2:$A$${n + 1}</c:f><c:strCache><c:ptCount val="${n}"/>${spec.categories.map((c, i) => `<c:pt idx="${i}"><c:v>${esc(c)}</c:v></c:pt>`).join('')}</c:strCache></c:strRef></c:cat>`;

  const series = spec.series
    .map((s, i) => {
      const color = hex(st.colors[i % st.colors.length]);
      const tx = `<c:tx><c:strRef><c:f>Feuil1!$${col(i)}$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>${esc(s.name)}</c:v></c:pt></c:strCache></c:strRef></c:tx>`;
      const val = `<c:val><c:numRef><c:f>Feuil1!$${col(i)}$2:$${col(i)}$${n + 1}</c:f><c:numCache><c:formatCode>${esc(fmt)}</c:formatCode><c:ptCount val="${n}"/>${s.values.map((v, j) => `<c:pt idx="${j}"><c:v>${v}</c:v></c:pt>`).join('')}</c:numCache></c:numRef></c:val>`;
      // Étiquettes : dernière valeur de chaque courbe ; toutes les valeurs des colonnes si elles sont peu nombreuses
      const labelText = rich(st, i === 0 ? 1200 : 1050, i === 0, i === 0 ? st.accentText : st.text);
      if (line) {
        const last = n - 1;
        const dLbls = `<c:dLbls><c:dLbl><c:idx val="${last}"/><c:numFmt formatCode="${esc(fmt)}" sourceLinked="0"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>${labelText}<c:dLblPos val="r"/><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbl>${noLabels}</c:dLbls>`;
        const marker = `<c:marker><c:symbol val="circle"/><c:size val="${i === 0 ? 6 : 5}"/><c:spPr><a:solidFill><a:srgbClr val="${color}"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr></c:marker>`;
        return `<c:ser><c:idx val="${i}"/><c:order val="${i}"/>${tx}<c:spPr><a:ln w="${i === 0 ? 31750 : 22225}" cap="rnd"><a:solidFill><a:srgbClr val="${color}"/></a:solidFill><a:round/></a:ln></c:spPr>${marker}${dLbls}${cats}${val}<c:smooth val="0"/></c:ser>`;
      }
      const dLbls = fewBars
        ? `<c:dLbls><c:numFmt formatCode="${esc(fmt)}" sourceLinked="0"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>${labelText}<c:dLblPos val="outEnd"/><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>`
        : '';
      const points = i === 0 && st.pointColors ? s.values.map((_, j) => `<c:dPt><c:idx val="${j}"/><c:invertIfNegative val="0"/><c:bubble3D val="0"/><c:spPr><a:solidFill><a:srgbClr val="${hex(st.pointColors![j % st.pointColors!.length])}"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr></c:dPt>`).join('') : '';
      return `<c:ser><c:idx val="${i}"/><c:order val="${i}"/>${tx}<c:spPr><a:solidFill><a:srgbClr val="${color}"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr><c:invertIfNegative val="0"/>${points}${dLbls}${cats}${val}</c:ser>`;
    })
    .join('');

  const bar = spec.kind === 'bar';
  const plot = line
    ? `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${series}<c:marker val="1"/><c:axId val="5101"/><c:axId val="5102"/></c:lineChart>`
    : `<c:barChart><c:barDir val="${bar ? 'bar' : 'col'}"/><c:grouping val="clustered"/><c:varyColors val="0"/>${series}<c:gapWidth val="${spec.series.length > 1 ? 60 : 80}"/><c:overlap val="${spec.series.length > 1 ? -10 : 0}"/><c:axId val="5101"/><c:axId val="5102"/></c:barChart>`;

  const axisLine = `<c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="${hex(st.grid)}"/></a:solidFill></a:ln></c:spPr>`;
  // Barres horizontales : première catégorie en haut, valeurs portées par les étiquettes
  const catAx = `<c:catAx><c:axId val="5101"/><c:scaling><c:orientation val="${bar ? 'maxMin' : 'minMax'}"/></c:scaling><c:delete val="0"/><c:axPos val="${bar ? 'l' : 'b'}"/><c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="low"/>${axisLine}${rich(st, 1100)}<c:crossAx val="5102"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>`;
  const hideValues = !line && fewBars;
  // Barres et histogrammes partent de zéro : un axe coupé exagère les écarts
  const values = spec.series.flatMap((x) => x.values);
  // Barres horizontales étiquetées : place gardée au bout de la plus longue
  const top = spec.kind === 'bar' && fewBars && Math.max(...values) > 0 ? `<c:max val="${Number((Math.max(...values) * 1.15).toPrecision(3))}"/>` : '';
  const floor = spec.kind === 'line' ? '' : values.every((v) => v >= 0) ? '<c:min val="0"/>' : values.every((v) => v <= 0) ? '<c:max val="0"/>' : '';
  const valAx = `<c:valAx><c:axId val="5102"/><c:scaling><c:orientation val="minMax"/>${top}${floor}</c:scaling><c:delete val="${hideValues ? 1 : 0}"/><c:axPos val="${bar ? 't' : 'l'}"/>${hideValues ? '' : `<c:majorGridlines><c:spPr><a:ln w="6350"><a:solidFill><a:srgbClr val="${hex(st.grid)}"/></a:solidFill><a:prstDash val="dash"/></a:ln></c:spPr></c:majorGridlines>`}<c:numFmt formatCode="${esc(fmt)}" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>${rich(st, 1000)}<c:crossAx val="5101"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>`;
  const legend = spec.series.length > 1 ? `<c:legend><c:legendPos val="t"/><c:overlay val="0"/>${rich(st, 1100)}</c:legend>` : '';

  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<c:chartSpace xmlns:c="${NS.c}" xmlns:a="${NS.a}" xmlns:r="${NS.r}"><c:date1904 val="0"/><c:lang val="fr-FR"/><c:roundedCorners val="0"/>` +
    `<c:chart><c:autoTitleDeleted val="1"/><c:plotArea><c:layout/>${plot}${catAx}${valAx}<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr></c:plotArea>${legend}<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>` +
    `<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>${rich(st, 1100)}` +
    `<c:externalData r:id="rId1"><c:autoUpdate val="0"/></c:externalData></c:chartSpace>`
  );
}

/** Classeur Excel minimal portant les données (une feuille, chaînes en ligne). */
export async function chartWorkbook(spec: ChartSpec): Promise<Uint8Array> {
  const cell = (ref: string, v: string | number) => (typeof v === 'number' ? `<c r="${ref}"><v>${v}</v></c>` : `<c r="${ref}" t="inlineStr"><is><t>${esc(v)}</t></is></c>`);
  const rows = [
    `<row r="1">${cell('A1', '')}${spec.series.map((s, i) => cell(`${col(i)}1`, s.name)).join('')}</row>`,
    ...spec.categories.map((c, j) => `<row r="${j + 2}">${cell(`A${j + 2}`, c)}${spec.series.map((s, i) => cell(`${col(i)}${j + 2}`, s.values[j] ?? 0)).join('')}</row>`),
  ];
  // Sans entrées de dossiers : paquet au plus près de ce qu'écrit Excel
  const zip = new JSZip();
  const put = (name: string, data: string) => zip.file(name, data, { createFolders: false });
  put(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>'
  );
  put('_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>');
  put('xl/workbook.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${NS.r}"><sheets><sheet name="Feuil1" sheetId="1" r:id="rId1"/></sheets></workbook>`);
  put('xl/_rels/workbook.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>');
  put('xl/worksheets/sheet1.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>${rows.join('')}</sheetData></worksheet>`);
  return zip.generateAsync({ type: 'uint8array' });
}

/** Cadre du graphique dans la diapositive (cm). */
export function chartFrame(box: Rect, rId: string): string {
  const e = (v: number) => Math.round(v * EMU_PER_CM);
  return `<p:graphicFrame xmlns:p="${NS.p}" xmlns:a="${NS.a}" xmlns:r="${NS.r}"><p:nvGraphicFramePr><p:cNvPr id="4990" name="inexia-chart"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="${e(box.x)}" y="${e(box.y)}"/><a:ext cx="${e(box.w)}" cy="${e(box.h)}"/></p:xfrm><a:graphic><a:graphicData uri="${NS.c}"><c:chart xmlns:c="${NS.c}" r:id="${rId}"/></a:graphicData></a:graphic></p:graphicFrame>`;
}

/** Pose le graphique sur une diapositive existante ; renvoie l'identifiant de la nouvelle diapositive. */
export async function placeChart(slideId: string, spec: ChartSpec, box: Rect, st: ChartStyle): Promise<string> {
  const xml = chartXml(spec, st);
  const book = await chartWorkbook(spec);
  return patchSlide(slideId, async (zip, slidePath, slideXml) => {
    const name = 'chart9001';
    const rId = 'rIdInexiaChart';
    zip.file(`ppt/charts/${name}.xml`, xml);
    zip.file(`ppt/embeddings/Microsoft_Excel_Worksheet9001.xlsx`, book);
    zip.file(
      `ppt/charts/_rels/${name}.xml.rels`,
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/package" Target="../embeddings/Microsoft_Excel_Worksheet9001.xlsx"/></Relationships>'
    );
    // Relation de la diapositive vers le graphique
    const relsPath = slidePath.replace(/slides\/(slide\d+\.xml)$/, 'slides/_rels/$1.rels');
    const rels = (await zip.file(relsPath)?.async('string')) ?? '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';
    zip.file(relsPath, rels.replace('</Relationships>', `<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/${name}.xml"/></Relationships>`));
    // Types de contenu
    let types = await zip.file('[Content_Types].xml')!.async('string');
    if (!/Extension="xlsx"/i.test(types)) types = types.replace('</Types>', '<Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/></Types>');
    types = types.replace('</Types>', `<Override PartName="/ppt/charts/${name}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/></Types>`);
    zip.file('[Content_Types].xml', types);
    const at = slideXml.lastIndexOf('</p:spTree>');
    return slideXml.slice(0, at) + chartFrame(box, rId) + slideXml.slice(at);
  });
}
