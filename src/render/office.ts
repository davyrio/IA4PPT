import { LayoutInfo, Rect, Zone } from '../template/profile';

/** Conversion centimètres → points (unité d'Office.js). */
export const PT_PER_CM = 72 / 2.54;
export const pt = (cm: number) => cm * PT_PER_CM;
export const rectPt = (r: Rect) => ({ left: pt(r.x), top: pt(r.y), width: pt(r.w), height: pt(r.h) });

export type Align = 'Left' | 'Center' | 'Right';

/** Morceau de texte avec sa mise en forme propre (le reste vient de la forme). */
export interface Run {
  t: string;
  bold?: boolean;
  italic?: boolean;
  color?: string;
  size?: number;
  font?: string;
}

export interface Para {
  runs: Run[];
  bullet?: boolean;
  align?: Align;
}

export const para = (t: string | Run[], o: Omit<Para, 'runs'> = {}): Para => ({ runs: typeof t === 'string' ? [{ t }] : t, ...o });

export interface BoxStyle {
  shape?: 'Rectangle' | 'RoundRectangle' | 'Chevron' | 'HomePlate' | 'Ellipse';
  fill?: string;
  line?: string;
  lineWeight?: number;
  font: string;
  size: number;
  color: string;
  bold?: boolean;
  italic?: boolean;
  align?: Align;
  valign?: 'Top' | 'Middle' | 'Bottom';
  /** Marges intérieures en points : [gauche, haut, droite, bas] */
  margin?: [number, number, number, number];
  name?: string;
}

/**
 * Forme (rectangle, chevron…) ou zone de texte, positionnée en centimètres, avec un texte
 * à mise en forme mixte. Rien n'est synchronisé ici : l'appelant fait un `sync` par diapositive.
 */
export function addBox(shapes: PowerPoint.ShapeCollection, r: Rect, paras: Para[], s: BoxStyle): PowerPoint.Shape {
  const geo = { left: pt(r.x), top: pt(r.y), width: pt(r.w), height: pt(r.h) };
  const text = paras.map((p) => p.runs.map((x) => x.t).join('')).join('\n');
  const shape =
    s.fill || s.line || (s.shape && s.shape !== 'Rectangle')
      ? shapes.addGeometricShape((s.shape ?? 'Rectangle') as PowerPoint.GeometricShapeType, geo)
      : shapes.addTextBox(text, geo);
  if (s.name) shape.name = s.name;
  if (s.fill) shape.fill.setSolidColor(s.fill);
  else shape.fill.clear();
  if (s.line) {
    shape.lineFormat.visible = true;
    shape.lineFormat.color = s.line;
    shape.lineFormat.weight = s.lineWeight ?? 0.75;
  } else shape.lineFormat.visible = false;

  const tf = shape.textFrame;
  tf.wordWrap = true;
  tf.autoSizeSetting = PowerPoint.ShapeAutoSize.autoSizeNone;
  tf.verticalAlignment = (s.valign ?? 'Top') as PowerPoint.TextVerticalAlignment;
  const [ml, mt, mr, mb] = s.margin ?? [0, 0, 0, 0];
  tf.leftMargin = ml;
  tf.topMargin = mt;
  tf.rightMargin = mr;
  tf.bottomMargin = mb;
  if (!text) return shape;

  const range = tf.textRange;
  range.text = text;
  const f = range.font;
  f.name = s.font;
  f.size = s.size;
  f.color = s.color;
  f.bold = !!s.bold;
  f.italic = !!s.italic;
  range.paragraphFormat.horizontalAlignment = (s.align ?? 'Left') as PowerPoint.ParagraphHorizontalAlignment;
  range.paragraphFormat.bulletFormat.visible = false;

  // Mises en forme particulières, paragraphe par paragraphe puis morceau par morceau
  let at = 0;
  for (const p of paras) {
    const len = p.runs.reduce((n, x) => n + x.t.length, 0);
    if (len && (p.bullet || p.align)) {
      const pr = range.getSubstring(at, len).paragraphFormat;
      if (p.bullet) pr.bulletFormat.visible = true;
      if (p.align) pr.horizontalAlignment = p.align as PowerPoint.ParagraphHorizontalAlignment;
    }
    let k = at;
    for (const x of p.runs) {
      if (x.t.length && (x.bold !== undefined || x.italic !== undefined || x.color || x.size || x.font)) {
        const rf = range.getSubstring(k, x.t.length).font;
        if (x.bold !== undefined) rf.bold = x.bold;
        if (x.italic !== undefined) rf.italic = x.italic;
        if (x.color) rf.color = x.color;
        if (x.size) rf.size = x.size;
        if (x.font) rf.name = x.font;
      }
      k += x.t.length;
    }
    at += len + 1;
  }
  return shape;
}

/** Aplat sans texte (barre, filet, pastille). */
export function addFill(shapes: PowerPoint.ShapeCollection, r: Rect, color: string, shape: BoxStyle['shape'] = 'Rectangle', name?: string) {
  const s = shapes.addGeometricShape(shape as PowerPoint.GeometricShapeType, rectPt(r));
  s.fill.setSolidColor(color);
  s.lineFormat.visible = false;
  if (name) s.name = name;
  return s;
}

/**
 * Taille de police qui fait tenir le texte dans la boîte (estimation : largeur moyenne d'un
 * caractère ≈ 0,5 em pour Arial, interligne 1,2). Renvoie `min` si rien ne tient.
 */
export function fitSize(paras: string[], wCm: number, hCm: number, max: number, min: number, charEm = 0.52): number {
  const w = pt(wCm);
  const h = pt(hCm);
  for (let size = max; size >= min; size -= 0.5) {
    const perLine = Math.max(1, Math.floor(w / (size * charEm)));
    const lines = paras.reduce((n, p) => n + Math.max(1, Math.ceil(p.length / perLine)), 0);
    if (lines * size * 1.2 <= h) return size;
  }
  return min;
}

// ---------- diapositives et zones ----------

const API_KIND: Record<string, string> = {
  Title: 'title',
  CenterTitle: 'title',
  Subtitle: 'body',
  Body: 'body',
  Content: 'body',
  VerticalBody: 'body',
  Picture: 'pic',
  Footer: 'ftr',
  SlideNumber: 'sldNum',
  Date: 'dt',
  Header: 'hdr',
};
const XML_KIND = (t: string) => (t === 'ctrTitle' || t === 'title' ? 'title' : t === 'obj' || t === 'subTitle' || t === 'body' ? 'body' : t);

/** Ajoute une diapositive (en fin de présentation) sur une disposition du masque. */
export async function addSlide(ctx: PowerPoint.RequestContext, masterId: string | undefined, layout: LayoutInfo): Promise<PowerPoint.Slide> {
  ctx.presentation.slides.add({ layoutId: layout.layoutId, ...(masterId ? { slideMasterId: masterId } : {}) });
  await ctx.sync();
  const slides = ctx.presentation.slides.load('items/id');
  await ctx.sync();
  return slides.items[slides.items.length - 1];
}

/**
 * Retrouve sur la diapositive la forme de chaque zone de la disposition (par nature puis par
 * position : les noms sur la diapositive ne sont pas ceux du masque).
 */
export async function mapZones(ctx: PowerPoint.RequestContext, slide: PowerPoint.Slide, layout: LayoutInfo): Promise<Map<string, PowerPoint.Shape>> {
  const shapes = slide.shapes.load('items/id,items/type,items/left,items/top');
  await ctx.sync();
  const phs = shapes.items.filter((s) => s.type === PowerPoint.ShapeType.placeholder);
  const formats = phs.map((s) => s.placeholderFormat.load('type'));
  await ctx.sync();
  const cands = phs.map((s, i) => ({ s, kind: API_KIND[formats[i].type] ?? 'other' }));
  const pairs: { z: Zone; c: (typeof cands)[number]; d: number }[] = [];
  for (const z of layout.zones)
    for (const c of cands) {
      const d = Math.hypot(c.s.left - pt(z.box.x), c.s.top - pt(z.box.y)) + (XML_KIND(z.type) === c.kind ? 0 : 1000);
      pairs.push({ z, c, d });
    }
  pairs.sort((a, b) => a.d - b.d);
  const out = new Map<string, PowerPoint.Shape>();
  const used = new Set<PowerPoint.Shape>();
  for (const p of pairs) {
    if (out.has(p.z.key) || used.has(p.c.s) || p.d >= 1000) continue;
    out.set(p.z.key, p.c.s);
    used.add(p.c.s);
  }
  // Zones de la diapositive sans équivalent dans le profil : à supprimer si vides
  cands.filter((c) => !used.has(c.s)).forEach((c, i) => out.set(`__extra${i}`, c.s));
  return out;
}

/** Zones conservées même vides : pied de page, numéro, date ; images (remplies à l'étape suivante). */
export const KEEP_ZONES = /^(footer|slideNumber|dateFooter|header|image\d*)$/;

/** Remplit une zone : un paragraphe par ligne, avec mises en forme facultatives. */
export function setZone(shape: PowerPoint.Shape, paras: Para[]) {
  const range = shape.textFrame.textRange;
  range.text = paras.map((p) => p.runs.map((x) => x.t).join('')).join('\n');
  let at = 0;
  for (const p of paras) {
    let k = at;
    for (const x of p.runs) {
      if (x.t.length && (x.bold !== undefined || x.italic !== undefined || x.color || x.size)) {
        const f = range.getSubstring(k, x.t.length).font;
        if (x.bold !== undefined) f.bold = x.bold;
        if (x.italic !== undefined) f.italic = x.italic;
        if (x.color) f.color = x.color;
        if (x.size) f.size = x.size;
      }
      k += x.t.length;
    }
    at += p.runs.reduce((n, x) => n + x.t.length, 0) + 1;
  }
}
