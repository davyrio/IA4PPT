import { Rect } from '../template/profile';
import { AnySpec, SpecOf } from './specs';
import { addBox, addFill, fitSize, para, Para, pt, PT_PER_CM } from './office';

/**
 * Mises en page composées de formes dans la zone de contenu du cadre (grammaire de la
 * Roadmap DSI : numéros italiques à la couleur de la partie, aplats clairs, filets fins).
 */
export interface Style {
  heading: string;
  body: string;
  text: string;
  /** Couleur de la partie */
  accent: string;
  /** Texte posé sur la couleur de la partie */
  onAccent: string;
  /** Couleur de la partie très éclaircie (fonds) */
  tint: string;
  /** Gris clair des cartes */
  panel: string;
  /** Filets */
  rule: string;
  muted: string;
  dark: string;
  /** Couleurs des intercalaires, pour les lignes de synthèse */
  rotation: string[];
  /** Dessin des cartes, pour varier (0 à 3) */
  look?: number;
}

export function mix(hex: string, withHex: string, t: number): string {
  const p = (h: string) => [1, 3, 5].map((i) => parseInt(h.slice(i, i + 2), 16));
  const a = p(hex);
  const b = p(withHex);
  return '#' + a.map((v, i) => Math.round(v * (1 - t) + b[i] * t).toString(16).padStart(2, '0')).join('').toUpperCase();
}

const GAP = 0.5;

/** Hauteur estimée (cm) d'un texte dans une largeur donnée. */
function textHeight(paras: string[], wCm: number, size: number, charEm = 0.52): number {
  const perLine = Math.max(1, Math.floor(pt(wCm) / (size * charEm)));
  const lines = paras.reduce((n, p) => n + Math.max(1, Math.ceil(p.length / perLine)), 0);
  return (lines * size * 1.2) / PT_PER_CM;
}
const longest = (a: string[]) => [...a].sort((x, y) => y.length - x.length).slice(0, 1);
const TAKEAWAY_H = 1.25;
const caps = (s: string) => s.toLocaleUpperCase('fr-FR');
const TODO = /\[à compléter[^\]]*\]/i;

/** Place réservée au bandeau de conclusion : renvoie la zone restante au-dessus. */
export function reserve(area: Rect, text: string): Rect {
  return text.trim() ? { ...area, h: area.h - TAKEAWAY_H - GAP } : area;
}

/** Bandeau de conclusion, juste sous le contenu (sans dépasser le bas de la zone). */
export function takeaway(shapes: PowerPoint.ShapeCollection, area: Rect, contentBottom: number, text: string, st: Style) {
  const y = Math.min(area.y + area.h - TAKEAWAY_H, contentBottom + 0.9);
  const r = { x: area.x, y, w: area.w, h: TAKEAWAY_H };
  const size = fitSize([text], r.w - 1, r.h - 0.3, 12, 9.5);
  addBox(shapes, r, [para([{ t: text, bold: true }])], { fill: st.tint, font: st.body, size, color: st.text, valign: 'Middle', margin: [12, 4, 12, 4], name: 'inexia-takeaway' });
}

function columnsOf(area: Rect, n: number, gap = GAP): Rect[] {
  const w = (area.w - gap * (n - 1)) / n;
  return Array.from({ length: n }, (_, i) => ({ x: area.x + i * (w + gap), y: area.y, w, h: area.h }));
}

// ---------- modèles ----------

/** Grille de cartes : sur deux rangées à partir de `two` éléments, la dernière rangée occupe toute la largeur. */
function gridOf(area: Rect, n: number, two: number, perRow = Math.ceil(n / 2)): Rect[] {
  if (n < two) return columnsOf(area, n);
  const rowsN = Math.ceil(n / perRow);
  const h = (area.h - GAP * (rowsN - 1)) / rowsN;
  return Array.from({ length: rowsN }, (_, k) => columnsOf({ ...area, y: area.y + k * (h + GAP), h }, Math.min(perRow, n - k * perRow))).flat();
}

/** Autres dessins des cartes : en-tête plein (1), liste numérotée (2), fond clair et pastille (3). */
function cardsAlt(shapes: PowerPoint.ShapeCollection, area: Rect, s: SpecOf<'cards'>, st: Style, look: number): number {
  const rest = reserve(area, s.takeaway);
  const n = s.cards.length;
  const num = (i: number) => String(i + 1).padStart(2, '0');
  const list = look === 2;
  const badge = list ? 1.3 : 1.1;
  // Largeur la plus étroite et hauteur qu'une carte peut prendre
  const slots = list ? gridOf(rest, n, 4, 2) : gridOf(rest, n, 5);
  const narrow = Math.min(...slots.map((c) => c.w));
  const inner = list ? narrow - badge - 1.1 : narrow - 0.9;
  const headW = look === 1 ? inner - 1.2 : inner;
  const titles = s.cards.map((c) => c.title);
  const texts = s.cards.map((c) => c.text);
  const slotH = slots[0].h;
  const titleSize = fitSize(longest(titles), headW, 1.3, 14, 10.5, 0.56);
  const titleH = Math.max(...titles.map((t) => textHeight([t], headW, titleSize, 0.56)));
  const top = look === 1 ? titleH + 0.6 : look === 3 ? badge + 0.6 + titleH : titleH;
  const size = fitSize(longest(texts), inner, slotH - top - 0.9, 14, 9.5);
  const need = top + 0.9 + Math.max(...texts.map((t) => textHeight([t], inner, size)));
  const h = Math.min(slotH, Math.max(list ? 1.9 : 4.2, need + 0.2));
  const per = slots.filter((c) => c.y === slots[0].y).length;
  slots.forEach((c, i) => {
    const y = rest.y + Math.floor(i / per) * (h + GAP);
    const card = s.cards[i];
    if (look === 1) {
      addBox(shapes, { x: c.x, y, w: c.w, h: top }, [para([{ t: `${num(i)}  `, font: st.heading, italic: true, bold: true, color: st.onAccent }, { t: card.title, bold: true, font: st.heading, color: st.onAccent }])], { fill: st.accent, font: st.heading, size: titleSize, color: st.onAccent, valign: 'Middle', margin: [11, 4, 11, 4], name: `inexia-card-head-${i + 1}` });
      addBox(shapes, { x: c.x, y: y + top, w: c.w, h: h - top }, [para(card.text)], { fill: st.panel, font: st.body, size, color: st.text, margin: [11, 9, 11, 8], name: `inexia-card-${i + 1}` });
      return;
    }
    if (list) {
      addBox(shapes, { x: c.x, y: y + 0.1, w: badge, h: badge }, [para(num(i))], { fill: st.accent, shape: 'Ellipse', font: st.heading, size: 13, bold: true, color: st.onAccent, align: 'Center', valign: 'Middle', margin: [0, 0, 0, 0], name: `inexia-card-num-${i + 1}` });
      addBox(shapes, { x: c.x + badge + 0.35, y, w: c.w - badge - 0.35, h: h }, [para([{ t: card.title, bold: true, size: titleSize, font: st.heading }]), para(card.text)], { font: st.body, size, color: st.text, margin: [4, 3, 4, 3], name: `inexia-card-${i + 1}` });
      return;
    }
    addFill(shapes, { x: c.x, y, w: c.w, h }, st.tint, 'Rectangle', `inexia-card-back-${i + 1}`);
    addBox(shapes, { x: c.x + 0.4, y: y + 0.35, w: badge, h: badge }, [para(num(i))], { fill: st.accent, shape: 'Ellipse', font: st.heading, size: 11.5, bold: true, color: st.onAccent, align: 'Center', valign: 'Middle', margin: [0, 0, 0, 0], name: `inexia-card-num-${i + 1}` });
    addBox(shapes, { x: c.x, y: y + badge + 0.45, w: c.w, h: h - badge - 0.45 }, [para([{ t: card.title, bold: true, size: titleSize, font: st.heading }]), para(card.text)], { font: st.body, size, color: st.text, margin: [11, 3, 11, 6], name: `inexia-card-${i + 1}` });
  });
  return rest.y + Math.ceil(n / per) * (h + GAP) - GAP;
}

function cards(shapes: PowerPoint.ShapeCollection, area: Rect, s: SpecOf<'cards'>, st: Style) {
  if (st.look) return cardsAlt(shapes, area, s, st, st.look);
  const rest = reserve(area, s.takeaway);
  const n = s.cards.length;
  const gap = n >= 5 ? 0.4 : GAP;
  const w = (rest.w - gap * (n - 1)) / n;
  const inner = w - 0.8;
  const size = fitSize(longest(s.cards.map((c) => c.text)), inner, rest.h - 3.5, n >= 5 ? 12 : 13, 9.5);
  const titleSize = size + 1;
  const need = Math.max(...s.cards.map((c) => 0.7 + 0.95 + textHeight([c.title], inner, titleSize, 0.5) + 0.15 + textHeight([c.text], inner, size) + 0.4));
  const h = Math.min(rest.h, Math.max(4.8, need + 0.25));
  const cols = columnsOf({ ...rest, h }, n, gap);
  cols.forEach((c, i) => {
    const card = s.cards[i];
    addFill(shapes, { x: c.x, y: c.y, w: c.w, h: 0.15 }, st.accent, 'Rectangle', `inexia-card-bar-${i + 1}`);
    const body = { x: c.x, y: c.y + 0.25, w: c.w, h: c.h - 0.25 };
    const paras: Para[] = [
      para([{ t: String(i + 1).padStart(2, '0'), font: st.heading, size: 22, bold: true, italic: true, color: st.accent }]),
      para([{ t: card.title, bold: true, size: titleSize, font: st.heading }]),
      para([{ t: card.text }]),
    ];
    addBox(shapes, body, paras, { fill: st.panel, font: st.body, size, color: st.text, margin: [11, 10, 11, 8], name: `inexia-card-${i + 1}` });
  });
  return rest.y + h;
}

function kpis(shapes: PowerPoint.ShapeCollection, area: Rect, s: SpecOf<'kpis'>, st: Style) {
  const rest = reserve(area, s.takeaway);
  const n = s.kpis.length;
  const cols = columnsOf(rest, n);
  const tileH = 4;
  const hasDetail = s.kpis.some((k) => k.detail.trim());
  let bottom = rest.y + tileH;
  cols.forEach((c, i) => {
    const k = s.kpis[i];
    const valueSize = k.value.length > 6 ? 30 : 38;
    addBox(
      shapes,
      { x: c.x, y: c.y, w: c.w, h: tileH },
      [para([{ t: k.value, font: st.heading, size: valueSize, bold: true, color: st.accent }]), para([{ t: k.label }])],
      { fill: st.tint, font: st.body, size: fitSize([k.label], c.w - 0.8, 1.4, 13.5, 10), color: st.text, valign: 'Middle', margin: [12, 6, 12, 6], name: `inexia-kpi-${i + 1}` }
    );
    if (hasDetail && k.detail.trim()) {
      const r = { x: c.x, y: c.y + tileH + 0.5, w: c.w, h: Math.max(1, Math.min(rest.h - tileH - 0.5, 4.5)) };
      addFill(shapes, { x: r.x, y: r.y, w: r.w, h: 0.05 }, st.accent);
      const size = fitSize([k.detail], r.w, r.h - 0.3, 13, 9.5);
      addBox(shapes, { ...r, y: r.y + 0.25, h: r.h - 0.25 }, [para(k.detail)], { font: st.body, size, color: st.text, name: `inexia-kpi-detail-${i + 1}` });
      bottom = Math.max(bottom, r.y + 0.25 + textHeight([k.detail], r.w, size));
    }
  });
  return bottom;
}

function process(shapes: PowerPoint.ShapeCollection, area: Rect, s: SpecOf<'process'>, st: Style) {
  const rest = reserve(area, s.takeaway);
  const n = s.steps.length;
  const overlap = 0.3;
  const w = (rest.w + overlap * (n - 1)) / n;
  const headH = 1.4;
  let bottom = rest.y + headH;
  s.steps.forEach((step, i) => {
    const x = rest.x + i * (w - overlap);
    const last = i === n - 1;
    addBox(shapes, { x, y: rest.y, w, h: headH }, [para(caps(step.title))], {
      shape: i === 0 ? 'HomePlate' : 'Chevron',
      fill: last ? st.dark : st.accent,
      font: st.heading,
      size: fitSize([step.title], w - 1.6, headH - 0.2, 13, 9.5, 0.5),
      bold: true,
      color: last ? '#FFFFFF' : st.onAccent,
      valign: 'Middle',
      margin: [i === 0 ? 10 : 22, 2, 14, 2],
      name: `inexia-step-${i + 1}`,
    });
    const body = { x: x + 0.1, y: rest.y + headH + 0.4, w: w - overlap - 0.4, h: rest.h - headH - 0.4 };
    if (!step.points.length) return;
    const size = fitSize(step.points, body.w - 0.5, body.h, 13, 9.5);
    addBox(shapes, body, step.points.map((p) => para(p, { bullet: true })), { font: st.body, size, color: st.text, name: `inexia-step-points-${i + 1}` });
    bottom = Math.max(bottom, body.y + textHeight(step.points, body.w - 0.5, size));
  });
  return bottom;
}

function timeline(shapes: PowerPoint.ShapeCollection, area: Rect, s: SpecOf<'timeline'>, st: Style) {
  const rest = reserve(area, s.takeaway);
  const n = s.milestones.length;
  const cols = columnsOf(rest, n, 0.4);
  const lineY = rest.y + 1.6;
  addFill(shapes, { x: rest.x, y: lineY, w: rest.w, h: 0.06 }, st.accent, 'Rectangle', 'inexia-timeline-line');
  let bottom = lineY;
  cols.forEach((c, i) => {
    const m = s.milestones[i];
    addBox(shapes, { x: c.x, y: rest.y, w: c.w, h: 1.2 }, [para(m.when)], { font: st.heading, size: fitSize([m.when], c.w, 1.1, 20, 11, 0.5), bold: true, italic: true, color: st.accent, valign: 'Bottom', name: `inexia-when-${i + 1}` });
    addFill(shapes, { x: c.x, y: lineY - 0.17, w: 0.4, h: 0.4 }, st.accent, 'Ellipse', `inexia-dot-${i + 1}`);
    const body = { x: c.x, y: lineY + 0.6, w: c.w - 0.2, h: rest.y + rest.h - lineY - 0.6 };
    const size = fitSize([m.title, m.text], body.w, Math.min(body.h, 5), 13, 9.5);
    addBox(shapes, body, [para([{ t: m.title, bold: true, font: st.heading, size: size + 1 }]), para(m.text)], { font: st.body, size, color: st.text, name: `inexia-milestone-${i + 1}` });
    bottom = Math.max(bottom, body.y + textHeight([m.title, m.text], body.w, size));
  });
  return bottom;
}

function comparison(shapes: PowerPoint.ShapeCollection, area: Rect, s: SpecOf<'comparison'>, st: Style) {
  const rest = reserve(area, s.takeaway);
  const labelW = 6;
  const n = s.options.length;
  const colW = (rest.w - labelW - 0.3 * n) / n;
  const headH = 1.0;
  const rowH = Math.min(2.4, (rest.h - headH - 0.2) / s.rows.length);
  const xOf = (j: number) => rest.x + labelW + 0.3 + j * (colW + 0.3);
  s.options.forEach((o, j) => {
    const fill = j === n - 1 && n > 1 ? st.dark : st.accent;
    addBox(shapes, { x: xOf(j), y: rest.y, w: colW, h: headH }, [para(caps(o))], { fill, font: st.heading, size: 12, bold: true, color: j === n - 1 && n > 1 ? '#FFFFFF' : st.onAccent, valign: 'Middle', margin: [10, 2, 10, 2], name: `inexia-option-${j + 1}` });
  });
  const cellSize = fitSize(longest(s.rows.flatMap((r) => r.cells)), colW - 0.6, rowH - 0.3, 13, 9.5);
  s.rows.forEach((r, i) => {
    const y = rest.y + headH + 0.2 + i * rowH;
    addBox(shapes, { x: rest.x, y, w: labelW, h: rowH - 0.1 }, [para(caps(r.label))], { font: st.heading, size: 11, bold: true, color: st.text, valign: 'Middle', margin: [2, 2, 6, 2], name: `inexia-criterion-${i + 1}` });
    r.cells.forEach((c, j) => {
      addBox(shapes, { x: xOf(j), y, w: colW, h: rowH - 0.1 }, [para(c)], { fill: st.panel, font: st.body, size: cellSize, color: st.text, valign: 'Middle', margin: [10, 3, 10, 3], name: `inexia-cell-${i + 1}-${j + 1}` });
    });
    if (i < s.rows.length - 1) addFill(shapes, { x: rest.x, y: y + rowH - 0.07, w: labelW, h: 0.03 }, st.rule);
  });
  return rest.y + headH + 0.2 + s.rows.length * rowH;
}

/** Valeur chiffrée d'un tableau : « 1 234 € », « +12,5 % », « 45 jours », « n.d. » */
const FIGURE = /^[-+−]?\d[\d\s\u00a0\u202f.,]*(%|€|k€|M€|pts?|jours?|j|h)?$|^n\.d\.$/i;

function table(shapes: PowerPoint.ShapeCollection, area: Rect, s: SpecOf<'table'> & { strong?: number[] }, st: Style) {
  const rest = reserve(area, s.takeaway);
  const rows = [s.headers, ...s.rows];
  const n = s.headers.length;
  const rowH = Math.min(1.2, rest.h / rows.length);
  const widest = Math.max(...rows.flat().map((c) => c.length), 1);
  const size = widest > 60 || rows.length > 13 ? 10 : widest > 35 || rows.length > 9 ? 11 : 12;
  const border = { color: st.rule, weight: 0.75 };
  // Colonnes de chiffres : alignées à droite, titre compris
  const right = s.headers.map((_, j) => {
    const filled = s.rows.map((r) => r[j]?.trim()).filter(Boolean);
    return j > 0 && filled.length > 0 && filled.filter((c) => FIGURE.test(c)).length >= filled.length * 0.7;
  });
  const weight = s.headers.map((_, j) => Math.sqrt(Math.max(6, ...rows.map((r) => r[j].length))));
  const sum = weight.reduce((x, y) => x + y, 0);
  // Largeur du tableau = somme exacte des colonnes : PowerPoint refuse le moindre écart d'arrondi
  const columns = weight.map((w) => ({ columnWidth: pt((rest.w * w) / sum) }));
  const t = shapes.addTable(rows.length, n, {
    style: 'NoStyleNoGrid',
    columns,
    left: rest.x * (72 / 2.54),
    top: rest.y * (72 / 2.54),
    width: columns.reduce((a, c) => a + c.columnWidth, 0),
    height: rowH * rows.length * (72 / 2.54),
    values: rows.map((r, i) => r.map((c) => (i === 0 ? caps(c) : c))),
    uniformCellProperties: {
      fill: { color: '#FFFFFF' },
      font: { name: st.body, size, color: st.text },
      borders: { bottom: border },
      horizontalAlignment: 'Left',
    },
    specificCellProperties: rows.map((r, i) =>
      r.map((_, j) => ({
        ...(right[j] ? { horizontalAlignment: 'Right' as const } : {}),
        ...(i === 0
          ? { font: { name: st.heading, size: 11, bold: true, color: st.accent }, borders: { bottom: { color: st.accent, weight: 1.5 } } }
          : j === 0 || s.strong?.includes(i - 1)
            ? { font: { name: st.body, size, bold: j === 0 ? !s.strong?.length || s.strong.includes(i - 1) : true, color: st.text }, ...(s.strong?.includes(i - 1) ? { fill: { color: st.panel } } : {}) }
            : {}),
      }))
    ),
  });
  t.name = 'inexia-table';
  return rest.y + rowH * rows.length;
}

function rows(shapes: PowerPoint.ShapeCollection, area: Rect, s: SpecOf<'rows'>, st: Style) {
  const rest = reserve(area, s.takeaway);
  const n = s.rows.length;
  const rowH = Math.min(3, (rest.h + 0.2) / n);
  const labelW = 8.2;
  const size = fitSize(longest(s.rows.map((r) => r.text)), rest.w - labelW - 1, rowH - 0.4, 13, 9.5);
  s.rows.forEach((r, i) => {
    const y = rest.y + i * rowH;
    const color = st.rotation.length ? st.rotation[i % st.rotation.length] : st.accent;
    addFill(shapes, { x: rest.x, y: y + 0.15, w: 0.2, h: rowH - 0.4 }, color, 'Rectangle', `inexia-row-bar-${i + 1}`);
    addBox(shapes, { x: rest.x + 0.6, y: y + 0.15, w: labelW - 0.8, h: rowH - 0.4 }, [para(caps(r.label))], { font: st.heading, size: 13, bold: true, color: st.text, valign: 'Middle', name: `inexia-row-label-${i + 1}` });
    addBox(shapes, { x: rest.x + labelW, y: y + 0.15, w: rest.w - labelW, h: rowH - 0.4 }, [para(r.text)], { font: st.body, size, color: st.text, valign: 'Middle', name: `inexia-row-text-${i + 1}` });
    if (i < n - 1) addFill(shapes, { x: rest.x, y: y + rowH - 0.12, w: rest.w, h: 0.03 }, st.rule);
  });
  return rest.y + n * rowH;
}

function columns(shapes: PowerPoint.ShapeCollection, area: Rect, s: SpecOf<'columns'>, st: Style) {
  const rest = reserve(area, s.takeaway);
  const cols = columnsOf(rest, s.columns.length, 0.8);
  const fullest = [...s.columns].sort((x, y) => y.points.join('').length - x.points.join('').length)[0].points;
  const size = fitSize(fullest, cols[0].w - 0.5, rest.h - 1.6, 13, 9.5);
  let bottom = rest.y + 1.4;
  cols.forEach((c, i) => {
    const col = s.columns[i];
    addBox(shapes, { x: c.x, y: c.y, w: c.w, h: 0.9 }, [para(caps(col.heading))], { font: st.heading, size: 13, bold: true, color: st.text, valign: 'Bottom', name: `inexia-col-heading-${i + 1}` });
    addFill(shapes, { x: c.x, y: c.y + 1.0, w: c.w, h: 0.08 }, st.accent, 'Rectangle', `inexia-col-rule-${i + 1}`);
    addBox(shapes, { x: c.x, y: c.y + 1.4, w: c.w, h: c.h - 1.4 }, col.points.map((p) => para(p, { bullet: true })), { font: st.body, size, color: st.text, name: `inexia-col-points-${i + 1}` });
    bottom = Math.max(bottom, c.y + 1.4 + textHeight(col.points, c.w - 0.5, size));
  });
  return bottom;
}

/** Liste à puces composée (quand le masque n'a pas de disposition de texte). */
function bullets(shapes: PowerPoint.ShapeCollection, area: Rect, s: SpecOf<'bullets'>, st: Style) {
  const lines = s.points.map((p) => (p.label ? `${p.label} : ${p.text}` : p.text));
  const size = fitSize(lines, area.w - 0.6, area.h, 16, 10);
  addBox(shapes, area, labelledParas(s.points), { font: st.body, size, color: st.text, name: 'inexia-bullets' });
  return area.y + area.h;
}

/** Place du graphique, de la colonne de chiffres à retenir et de la source (cm). */
export function chartBoxes(area: Rect, s: SpecOf<'chart'>) {
  const rest = reserve(area, s.takeaway);
  const sourceH = s.source.trim() ? 0.6 : 0;
  const sideW = s.highlights.length ? Math.min(8.5, rest.w * 0.3) : 0;
  const h = Math.min(12, rest.h - sourceH - (sourceH ? 0.15 : 0));
  const chart = { x: rest.x, y: rest.y, w: rest.w - (sideW ? sideW + GAP * 1.5 : 0), h };
  const side = sideW ? { x: rest.x + rest.w - sideW, y: rest.y, w: sideW, h } : undefined;
  const source = sourceH ? { x: rest.x, y: rest.y + h + 0.15, w: rest.w, h: sourceH } : undefined;
  return { chart, side, source };
}

/** Graphique : chiffres à retenir et source (le graphique lui-même est posé ensuite, en XML). */
function chartFrame(shapes: PowerPoint.ShapeCollection, area: Rect, s: SpecOf<'chart'>, st: Style) {
  const { chart, side, source } = chartBoxes(area, s);
  if (side) {
    const n = s.highlights.length;
    const each = Math.min(4, side.h / n);
    s.highlights.forEach((k, i) => {
      const y = side.y + i * each;
      if (i) addFill(shapes, { x: side.x, y: y - 0.02, w: side.w, h: 0.03 }, st.rule);
      const size = fitSize([k.label], side.w - 0.2, each - 1.9, 13, 10);
      addBox(
        shapes,
        { x: side.x, y: y + 0.25, w: side.w, h: each - 0.4 },
        [para([{ t: k.value, font: st.heading, size: k.value.length > 7 ? 24 : 28, bold: true, color: readableAccent(st.accent) }]), para([{ t: k.label }])],
        { font: st.body, size, color: st.text, valign: 'Top', margin: [0, 0, 0, 0], name: `inexia-highlight-${i + 1}` }
      );
    });
  }
  if (source) addBox(shapes, source, [para(`Source : ${s.source.replace(/^source\s*:\s*/i, '')}`)], { font: st.body, size: 9.5, italic: true, color: st.muted, margin: [0, 0, 0, 0], name: 'inexia-source' });
  return (source ? source.y + source.h : chart.y + chart.h) - 0.6;
}

/** Valeurs du graphique en tableau (si le graphique n'a pas pu être posé). */
export function chartAsTable(shapes: PowerPoint.ShapeCollection, area: Rect, s: SpecOf<'chart'>, st: Style) {
  const unit = s.unit.trim() ? ` (${s.unit.trim()})` : '';
  const fmt = (v: number) => v.toLocaleString('fr-FR', { maximumFractionDigits: 2 });
  const t: SpecOf<'table'> =
    s.categories.length <= 6
      ? { headers: ['', ...s.categories], rows: s.series.map((x) => [x.name + unit, ...x.values.map(fmt)]), highlight: 0, takeaway: '' }
      : { headers: ['', ...s.series.map((x) => x.name + unit)], rows: s.categories.map((c, j) => [c, ...s.series.map((x) => fmt(x.values[j] ?? 0))]), highlight: 0, takeaway: '' };
  table(shapes, chartBoxes(area, s).chart, t, st);
}

const GANTT_COLORS = ['#F58220', '#FFCB05', '#8981B5', '#7F7F7F', '#00A3AD'];
const darkText = (hex: string) => {
  const [r, g, b] = [1, 3, 5].map((i) => parseInt(hex.slice(i, i + 2), 16) / 255);
  return 0.299 * r + 0.587 * g + 0.114 * b > 0.62;
};
/** Couleur d'accent lisible en texte sur fond blanc (un jaune est foncé). */
export const readableAccent = (hex: string) => (darkText(hex) ? mix(hex, '#000000', 0.35) : hex);

/** Diagramme de Gantt en formes : thèmes, actions, charge, périodes en bandes, barres par priorité. */
function gantt(shapes: PowerPoint.ShapeCollection, area: Rect, s: SpecOf<'gantt'>, st: Style) {
  const rest = reserve(area, s.takeaway);
  const tags = [...new Set([...s.legend.map((l) => l.tag.trim()), ...s.tasks.map((t) => t.tag.trim())].filter(Boolean))];
  const palette = [...new Set([st.accent, ...st.rotation, ...GANTT_COLORS].map((c) => c.toUpperCase()))];
  const colorOf = (tag: string) => (tag.trim() ? palette[tags.indexOf(tag.trim()) % palette.length] : st.accent);

  const hasGroup = s.tasks.some((t) => t.group.trim());
  const hasLoad = s.tasks.some((t) => t.load.trim());
  const legendH = tags.length ? 0.7 : 0;
  const headH = 0.75;
  const groupW = hasGroup ? Math.max(3.2, rest.w * 0.15) : 0;
  const labelW = Math.max(5, rest.w * (hasGroup ? 0.25 : 0.32));
  const loadW = hasLoad ? 1.6 : 0;
  const x0 = rest.x + groupW + labelW + loadW + 0.3;
  const tw = rest.x + rest.w - x0;
  const n = s.periods.length;
  const pw = tw / n;
  const top = rest.y + legendH + headH;
  const rowH = Math.min(1.1, (rest.h - legendH - headH) / s.tasks.length);
  const bodyH = rowH * s.tasks.length;
  const size = rowH < 0.65 ? 9.5 : rowH < 0.95 ? 10.5 : 12;

  // Légende
  let lx = rest.x;
  s.legend
    .filter((l) => l.tag.trim())
    .forEach((l, i) => {
      addFill(shapes, { x: lx, y: rest.y + 0.18, w: 0.6, h: 0.3 }, colorOf(l.tag), 'RoundRectangle', `inexia-gantt-legend-${i + 1}`);
      const text = l.label.trim() && l.label.trim() !== l.tag.trim() ? `${l.tag.trim()} ${l.label.trim()}` : l.tag.trim();
      const w = Math.min(5, 0.35 + text.length * 0.19);
      addBox(shapes, { x: lx + 0.7, y: rest.y + 0.05, w, h: 0.55 }, [para(text)], { font: st.body, size: 9.5, color: st.text, valign: 'Middle', margin: [0, 0, 0, 0] });
      lx += 0.7 + w + 0.4;
    });

  // Périodes : bandes alternées et en-têtes
  s.periods.forEach((p, i) => {
    if (i % 2 === 1) addFill(shapes, { x: x0 + i * pw, y: top, w: pw, h: bodyH }, st.panel, 'Rectangle', `inexia-gantt-band-${i + 1}`);
    addBox(shapes, { x: x0 + i * pw, y: top - headH, w: pw, h: headH }, [para(p, { align: 'Center' })], {
      font: st.body,
      size: fitSize([p], pw - 0.1, headH - 0.1, 10.5, 8, 0.55),
      bold: true,
      color: st.text,
      valign: 'Middle',
      margin: [0, 0, 0, 0],
      name: `inexia-gantt-period-${i + 1}`,
    });
  });
  if (hasLoad) addBox(shapes, { x: x0 - loadW - 0.3, y: top - headH, w: loadW, h: headH }, [para('Charge', { align: 'Right' })], { font: st.body, size: 9.5, color: st.muted, valign: 'Middle', margin: [0, 0, 4, 0] });
  addFill(shapes, { x: rest.x, y: top - 0.02, w: rest.w, h: 0.04 }, st.dark);

  // Thèmes (actions consécutives d'un même thème regroupées)
  if (hasGroup) {
    let i = 0;
    while (i < s.tasks.length) {
      let j = i;
      while (j + 1 < s.tasks.length && s.tasks[j + 1].group.trim() === s.tasks[i].group.trim()) j++;
      const y = top + i * rowH;
      if (i) addFill(shapes, { x: rest.x, y: y - 0.01, w: rest.w, h: 0.02 }, st.rule);
      const g = s.tasks[i].group.trim();
      if (g) addBox(shapes, { x: rest.x, y, w: groupW - 0.2, h: (j - i + 1) * rowH }, [para(g)], { font: st.body, size, bold: true, color: st.text, valign: 'Top', margin: [0, 4, 0, 0], name: `inexia-gantt-group-${i + 1}` });
      i = j + 1;
    }
  }

  // Actions, charges et barres
  s.tasks.forEach((t, i) => {
    const y = top + i * rowH;
    if (!hasGroup && i) addFill(shapes, { x: rest.x, y: y - 0.01, w: rest.w, h: 0.02 }, st.rule);
    addBox(shapes, { x: rest.x + groupW, y, w: labelW, h: rowH }, [para(t.label)], { font: st.body, size: fitSize([t.label], labelW - 0.1, rowH, size, 8.5, 0.5), color: st.text, valign: 'Middle', margin: [0, 0, 0, 0], name: `inexia-gantt-task-${i + 1}` });
    if (hasLoad && t.load.trim()) addBox(shapes, { x: rest.x + groupW + labelW, y, w: loadW, h: rowH }, [para(t.load, { align: 'Right' })], { font: st.body, size, color: st.muted, valign: 'Middle', margin: [0, 0, 4, 0] });
    const color = colorOf(t.tag);
    const bx = x0 + (t.start - 1) * pw + 0.08;
    const bw = (t.end - t.start + 1) * pw - 0.16;
    const bh = Math.min(0.45, rowH * 0.6);
    const tag = t.tag.trim();
    const inside = tag && bw >= 0.25 * tag.length + 0.4;
    addBox(shapes, { x: bx, y: y + (rowH - bh) / 2, w: bw, h: bh }, [para(inside ? tag : '', { align: 'Center' })], {
      shape: 'RoundRectangle',
      fill: color,
      font: st.body,
      size: 8.5,
      bold: true,
      color: darkText(color) ? st.dark : '#FFFFFF',
      valign: 'Middle',
      margin: [0, 0, 0, 0],
      name: `inexia-gantt-bar-${i + 1}`,
    });
    if (tag && !inside && bx + bw + 1.4 <= rest.x + rest.w)
      addBox(shapes, { x: bx + bw + 0.1, y, w: 1.4, h: rowH }, [para(tag)], { font: st.body, size: 8.5, bold: true, color: st.muted, valign: 'Middle', margin: [0, 0, 0, 0] });
  });
  addFill(shapes, { x: rest.x, y: top + bodyH - 0.01, w: rest.w, h: 0.02 }, st.rule);
  return top + bodyH;
}

export function labelledParas(points: { label: string; text: string }[], bullet = true): Para[] {
  return points.map((p) => para(p.label.trim() ? [{ t: `${p.label.trim()} : `, bold: true }, { t: p.text }] : [{ t: p.text }], { bullet }));
}

/** Dessine un modèle composé dans la zone de contenu, puis son bandeau de conclusion. */
export function compose(shapes: PowerPoint.ShapeCollection, area: Rect, s: AnySpec, st: Style) {
  const draw = (): [number, string] => {
    switch (s.pattern) {
      case 'cards':
        return [cards(shapes, area, s.spec, st), s.spec.takeaway];
      case 'kpis':
        return [kpis(shapes, area, s.spec, st), s.spec.takeaway];
      case 'process':
        return [process(shapes, area, s.spec, st), s.spec.takeaway];
      case 'timeline':
        return [timeline(shapes, area, s.spec, st), s.spec.takeaway];
      case 'comparison':
        return [comparison(shapes, area, s.spec, st), s.spec.takeaway];
      case 'table':
        return [table(shapes, area, s.spec, st), s.spec.takeaway];
      case 'rows':
        return [rows(shapes, area, s.spec, st), s.spec.takeaway];
      case 'columns':
        return [columns(shapes, area, s.spec, st), s.spec.takeaway];
      case 'bullets':
        return [bullets(shapes, area, s.spec, st), ''];
      case 'chart':
        return [chartFrame(shapes, area, s.spec, st), s.spec.takeaway];
      case 'gantt':
        return [gantt(shapes, area, s.spec, st), s.spec.takeaway];
      // Modèles de la trame graphique, quand le visuel n'est pas disponible : cartes
      case 'swot':
      case 'pyramid':
      case 'funnel':
        return [cards(shapes, area, { cards: s.spec.items, takeaway: '' }, st), s.spec.takeaway];
      // Modèles à images sans disposition dédiée : texte seul en attendant l'étape des visuels
      case 'imageText':
        return [bullets(shapes, area, { points: s.spec.points }, st), ''];
      case 'gallery':
        return [cards(shapes, area, { cards: s.spec.items.map((x) => ({ title: x.caption, text: '' })), takeaway: '' }, st), ''];
      case 'quote': {
        const t = `« ${s.spec.quote} » — ${s.spec.author}`;
        return [kpis(shapes, area, { kpis: [{ value: s.spec.figure, label: s.spec.figureLabel, detail: '' }], takeaway: t }, st), t];
      }
    }
  };
  const [bottom, text] = draw();
  if (text.trim()) takeaway(shapes, area, bottom, text, st);
}

/** Le contenu contient-il des éléments à compléter ? (signalé dans le récapitulatif) */
export const hasTodo = (s: AnySpec) => TODO.test(JSON.stringify(s.spec));
