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

function cards(shapes: PowerPoint.ShapeCollection, area: Rect, s: SpecOf<'cards'>, st: Style) {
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

function table(shapes: PowerPoint.ShapeCollection, area: Rect, s: SpecOf<'table'>, st: Style) {
  const rest = reserve(area, s.takeaway);
  const rows = [s.headers, ...s.rows];
  const n = s.headers.length;
  const rowH = Math.min(1.2, rest.h / rows.length);
  const widest = Math.max(...rows.flat().map((c) => c.length), 1);
  const size = widest > 60 ? 10 : widest > 35 ? 11 : 12;
  const border = { color: st.rule, weight: 0.75 };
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
      r.map((_, j) =>
        i === 0
          ? { font: { name: st.heading, size: 11, bold: true, color: st.accent }, borders: { bottom: { color: st.accent, weight: 1.5 } } }
          : j === 0
            ? { font: { name: st.body, size, bold: true, color: st.text } }
            : {}
      )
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
