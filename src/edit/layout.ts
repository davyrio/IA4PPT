import type { TemplateProfile } from '../template/profile';

/**
 * Relecture « physique » d'une diapositive par mesures, sans IA : textes qui se chevauchent, qui
 * sortent de leur cadre ou de la diapositive, trop petits ou presque invisibles.
 *
 * Les cadres ne suffisent pas (une zone vide aux deux tiers peut en recouvrir une autre sans que cela
 * se voie) : chaque texte est mesuré avec sa police, et c'est la place qu'il occupe qui est comparée.
 */

/** `visual` et `finish` : remarques de l'IA d'après l'image (review.ts) ; les autres sont mesurés */
export type LayoutKind = 'overlap' | 'overflow' | 'outside' | 'small' | 'contrast' | 'visual' | 'finish';

export interface LayoutIssue {
  kind: LayoutKind;
  detail: string;
  /** Geste conseillé par l'IA */
  hint?: string;
  shapeIds: string[];
  /** Forme qui sert de cadre au texte (débordement) */
  frame?: string;
  /** Couleur du fond (contraste) */
  back?: string;
}

export interface Box {
  x: number;
  y: number;
  w: number;
  h: number;
}

export interface TableShape {
  /** Taille de texte de chaque cellule ; absente pour une cellule fusionnée */
  sizes: (number | undefined)[][];
  /** Hauteur demandée et hauteur réelle (le texte peut l'agrandir) de chaque ligne */
  rows: { min: number; now: number }[];
  cols: number[];
}

/** Forme lue sur la diapositive (points) ; celles des groupes sont mises à plat, dans l'ordre d'empilement. */
export interface LayoutShape {
  id: string;
  name: string;
  type: string;
  box: Box;
  rotation: number;
  /** Type d'emplacement du masque (titre, pied de page…) */
  placeholder?: string;
  grouped: boolean;
  /** Couleur de fond unie ; absente si transparent, image ou dégradé */
  fill?: string;
  outlined: boolean;
  /** Détail d'un tableau, lu seulement pour le corriger */
  table?: TableShape;
  /** Retirée par une correction */
  gone?: boolean;
  text?: {
    lines: { text: string; size: number }[];
    /** Taille connue pour chaque ligne (sinon elle ne se modifie pas) */
    exact: boolean;
    font: string;
    bold: boolean;
    color: string;
    margins: { l: number; r: number; t: number; b: number };
    vertical: 'Top' | 'Middle' | 'Bottom';
    horizontal: 'Left' | 'Center' | 'Right';
    wrap: boolean;
    autoSize: string;
  };
}

const FOOTER = /footer|slideNumber|date/i;
const TITLE = /^(title|centerTitle)$/i;
export const isFooter = (s: LayoutShape) => FOOTER.test(s.placeholder ?? '');
export const isTitle = (s: LayoutShape) => TITLE.test(s.placeholder ?? '');
const OBJECT = /^(Table|Chart|Image|Media|SmartArt|Graphic)$/;
const LINE = 1.2;
/** En dessous, un texte projeté ne se lit plus */
const MIN_SIZE = 9;
/** L'accent jaune de la charte sur blanc est à 1,5 : seul ce qui est moins lisible encore est signalé */
const MIN_CONTRAST = 1.35;

let canvas: CanvasRenderingContext2D | null | undefined;
function textWidth(text: string, font: string, size: number, bold: boolean): number {
  canvas ??= document.createElement('canvas').getContext('2d');
  if (!canvas) return text.length * size * 0.52;
  canvas.font = `${bold ? 'bold ' : ''}${size}px "${font}", Arial, sans-serif`;
  return canvas.measureText(text).width;
}

/** Place réellement occupée par le texte dans sa forme, et largeur de son plus long mot. */
export function measureText(s: LayoutShape): { box: Box; word: number; inner: Box } | undefined {
  const t = s.text;
  if (!t) return undefined;
  const inner = { x: s.box.x + t.margins.l, y: s.box.y + t.margins.t, w: Math.max(1, s.box.w - t.margins.l - t.margins.r), h: Math.max(1, s.box.h - t.margins.t - t.margins.b) };
  // Les titres du masque s'affichent en capitales
  const shown = (x: string) => (TITLE.test(s.placeholder ?? '') ? x.toUpperCase() : x);
  let h = 0;
  let w = 0;
  let word = 0;
  for (const l of t.lines) {
    let count = 1;
    let used = 0;
    const space = textWidth(' ', t.font, l.size, t.bold);
    for (const m of shown(l.text).split(/\s+/).filter(Boolean)) {
      const mw = textWidth(m, t.font, l.size, t.bold);
      word = Math.max(word, mw);
      if (t.wrap && used && used + space + mw > inner.w + 1) {
        w = Math.max(w, used);
        count++;
        used = mw;
      } else used += (used ? space : 0) + mw;
    }
    w = Math.max(w, used);
    h += count * l.size * LINE;
  }
  const y = t.vertical === 'Middle' ? inner.y + (inner.h - h) / 2 : t.vertical === 'Bottom' ? inner.y + inner.h - h : inner.y;
  const x = t.horizontal === 'Center' ? inner.x + (inner.w - w) / 2 : t.horizontal === 'Right' ? inner.x + inner.w - w : inner.x;
  return { box: { x, y, w, h }, word, inner };
}

const inter = (a: Box, b: Box) => ({ w: Math.min(a.x + a.w, b.x + b.w) - Math.max(a.x, b.x), h: Math.min(a.y + a.h, b.y + b.h) - Math.max(a.y, b.y) });
const area = (b: { w: number; h: number }) => Math.max(0, b.w) * Math.max(0, b.h);
/** Part de `a` recouverte par `b` ; les effleurements de quelques points ne comptent pas. */
export function covered(a: Box, b: Box, slack = 3): number {
  const i = inter(a, b);
  return i.w <= slack || i.h <= slack ? 0 : area(i) / Math.max(1, area(a));
}

function luminance(hex: string): number | undefined {
  const m = /^#?([0-9a-f]{6})$/i.exec(hex);
  if (!m) return undefined;
  const n = parseInt(m[1], 16);
  const c = [n >> 16, (n >> 8) & 255, n & 255].map((v) => (v / 255 <= 0.03928 ? v / 255 / 12.92 : ((v / 255 + 0.055) / 1.055) ** 2.4));
  return 0.2126 * c[0] + 0.7152 * c[1] + 0.0722 * c[2];
}

const OBJECT_NAME: Record<string, string> = { Table: 'le tableau', Chart: 'le graphique', Image: 'une image', Media: 'une vidéo', SmartArt: 'un SmartArt', Graphic: 'une icône' };

/** Emprise à l'écran : largeur et hauteur s'échangent quand la forme est tournée d'un quart de tour. */
function seenBox(s: LayoutShape): LayoutShape['box'] {
  if (Math.abs((s.rotation % 180) - 90) > 1) return s.box;
  const { x, y, w, h } = s.box;
  return { x: x + (w - h) / 2, y: y + (h - w) / 2, w: h, h: w };
}

/** Défauts de mise en page d'une diapositive. `plain` : fond blanc (ni couverture ni intercalaire). */
export function analyseLayout(shapes: LayoutShape[], slide: { w: number; h: number }, plain: boolean): LayoutIssue[] {
  const issues: LayoutIssue[] = [];
  const quote = (s: LayoutShape) => {
    const t = s.text!.lines.map((l) => l.text).join(' ').replace(/\s+/g, ' ').trim();
    return `« ${t.length > 40 ? `${t.slice(0, 40).trim()}…` : t} »`;
  };
  const add = (kind: LayoutKind, detail: string, ...on: LayoutShape[]) => issues.push({ kind, detail, shapeIds: on.map((s) => s.id) });
  const texts = shapes
    .map((s, z) => ({ s, z, m: s.rotation % 360 === 0 ? measureText(s) : undefined }))
    .filter((x): x is { s: LayoutShape; z: number; m: NonNullable<ReturnType<typeof measureText>> } => !!x.m);
  /** Forme visible, sans texte et assez grande pour servir de cadre */
  const frames = shapes.map((s, z) => ({ s, z })).filter(({ s }) => !s.text && !OBJECT.test(s.type) && (s.fill || s.outlined) && s.box.w > 30 && s.box.h > 18 && s.rotation % 360 === 0);

  for (const { s, z, m } of texts) {
    if (isFooter(s)) continue;
    const own = s.text!;
    // Cadre du texte : sa propre forme si elle se voit, sinon la plus petite forme visible derrière lui
    const under = frames
      .filter((f) => f.z < z && m.box.x + m.box.w / 2 > f.s.box.x && m.box.x + m.box.w / 2 < f.s.box.x + f.s.box.w && m.box.y + 4 > f.s.box.y && m.box.y + 4 < f.s.box.y + f.s.box.h)
      .sort((a, b) => area(a.s.box) - area(b.s.box))[0]?.s;
    const frame = s.fill || s.outlined ? s : under;
    const below = frame ? Math.max(m.box.y + m.box.h - (frame.box.y + frame.box.h), frame.box.y - m.box.y) : 0;
    const fits = /TextToFitShape/i.test(own.autoSize);
    if (frame && !fits && below > Math.max(4, own.lines[0].size * 0.4)) issues.push({ kind: 'overflow', detail: `${quote(s)} dépasse de son cadre`, shapeIds: [s.id], frame: frame.id });
    else if (!fits && own.wrap && m.word > m.inner.w + 2) add('overflow', `${quote(s)} : un mot est coupé, le cadre est trop étroit`, s);

    // Hors de la diapositive (zones du masque exclues : un grand numéro coupé au bord est voulu)
    if (!s.placeholder && (m.box.y + m.box.h > slide.h + 3 || m.box.x + m.box.w > slide.w + 3 || m.box.x < -3 || m.box.y < -3)) add('outside', `${quote(s)} sort de la diapositive`, s);

    const small = Math.min(...own.lines.map((l) => l.size));
    if (!s.placeholder && small < MIN_SIZE && !fits) add('small', `${quote(s)} est écrit en ${String(Math.round(small * 10) / 10).replace('.', ',')} points`, s);

    // Fond du texte : la dernière forme pleine posée dessous, si elle passe sous son centre ; à cheval, on ne sait pas
    const [cx, cy] = [m.box.x + m.box.w / 2, m.box.y + m.box.h / 2];
    const behind = shapes
      .slice(0, z)
      .filter((o) => o.fill && !o.text && covered(m.box, seenBox(o)) > 0)
      .pop();
    const b0 = behind && seenBox(behind);
    const ground = b0 && cx > b0.x && cx < b0.x + b0.w && cy > b0.y && cy < b0.y + b0.h ? behind.fill : undefined;
    const back = s.fill ?? (behind ? ground : under?.fill) ?? (plain && !under && !behind && !shapes.some((o) => OBJECT.test(o.type) && covered(m.box, o.box) > 0) ? '#FFFFFF' : undefined);
    const a = back && luminance(back);
    const b = luminance(own.color);
    if (typeof a === 'number' && b !== undefined && (Math.max(a, b) + 0.05) / (Math.min(a, b) + 0.05) < MIN_CONTRAST) issues.push({ kind: 'contrast', detail: `${quote(s)} se confond avec son fond`, shapeIds: [s.id], back });
  }

  // Textes entre eux
  for (let i = 0; i < texts.length; i++)
    for (let j = i + 1; j < texts.length; j++) {
      const [a, b] = [texts[i], texts[j]];
      if (isFooter(a.s) && isFooter(b.s)) continue;
      if (Math.max(covered(a.m.box, b.m.box), covered(b.m.box, a.m.box)) > 0.08) add('overlap', isFooter(b.s) || isFooter(a.s) ? `${quote(isFooter(a.s) ? b.s : a.s)} recouvre le pied de page` : `${quote(a.s)} et ${quote(b.s)} se chevauchent`, a.s, b.s);
    }

  const objects = shapes.map((s, z) => ({ s, z })).filter(({ s }) => OBJECT.test(s.type) && s.rotation % 360 === 0);
  for (const { s: o, z } of objects) {
    const name = OBJECT_NAME[o.type];
    // Pictogrammes et images des visuels : leur place est voulue
    if (o.grouped) continue;
    const seen = area(inter(o.box, { x: 0, y: 0, ...slide })) / Math.max(1, area(o.box));
    if (/Table|Chart/.test(o.type) ? seen < 0.99 : seen < 0.8) add('outside', `${name[0].toUpperCase()}${name.slice(1)} sort de la diapositive`, o);
    for (const t of texts) {
      const part = covered(t.m.box, o.box);
      // Légende posée sur une photo : voulue si elle y est tout entière
      if (part < 0.08 || (o.type === 'Image' && t.z > z && part > 0.95)) continue;
      add('overlap', isFooter(t.s) ? `${name[0].toUpperCase()}${name.slice(1)} recouvre le pied de page` : `${quote(t.s)} et ${name} se chevauchent`, t.s, o);
    }
    for (const { s: other } of objects.filter((x) => x.z > z && !x.s.grouped)) if (Math.max(covered(o.box, other.box), covered(other.box, o.box)) > 0.08) add('overlap', `${name[0].toUpperCase()}${name.slice(1)} et ${OBJECT_NAME[other.type]} se chevauchent`, o, other);
  }
  return issues;
}

// Valeurs de PowerPoint.ShapeType, écrites en clair : le module se charge aussi hors de PowerPoint
const TEXTUAL = new Set(['GeometricShape', 'TextBox', 'Placeholder', 'Freeform', 'Callout']);

/** PowerPoint Windows renvoie le numéro (0 gauche, 1 centre, 2 droite) au lieu du nom documenté. */
const alignment = (v: unknown): 'Left' | 'Center' | 'Right' => (/^(1|center)$/i.test(String(v)) ? 'Center' : /^(2|right)$/i.test(String(v)) ? 'Right' : 'Left');

/** Lit les formes d'une diapositive, groupes mis à plat. */
export async function readLayout(slideId: string): Promise<{ shapes: LayoutShape[]; layoutId: string }> {
  return PowerPoint.run(async (ctx) => {
    const slide = ctx.presentation.slides.getItem(slideId);
    const layout = slide.layout.load('id');
    const flat: { shape: PowerPoint.Shape; grouped: boolean }[] = [];
    const walk = async (col: PowerPoint.ShapeCollection | PowerPoint.ShapeScopedCollection, depth: number) => {
      col.load('items/id,items/name,items/type,items/left,items/top,items/width,items/height,items/rotation');
      await ctx.sync();
      for (const shape of col.items) {
        if (shape.type === 'Group' && depth < 4) await walk(shape.group.shapes, depth + 1);
        else flat.push({ shape, grouped: depth > 0 });
      }
    };
    await walk(slide.shapes, 0);
    const phs = flat.map(({ shape }) => (shape.type === 'Placeholder' ? shape.placeholderFormat.load('type,containedType') : undefined));
    await ctx.sync();
    const typeOf = (i: number) => String(phs[i]?.containedType || flat[i].shape.type);
    const frames = flat.map(({ shape }, i) => (TEXTUAL.has(shape.type) && !phs[i]?.containedType ? shape.textFrame.load('hasText,autoSizeSetting,leftMargin,rightMargin,topMargin,bottomMargin,verticalAlignment,wordWrap') : undefined));
    const fills = flat.map(({ shape }) => (TEXTUAL.has(shape.type) ? shape.fill.load('type,foregroundColor,transparency') : undefined));
    const borders = flat.map(({ shape }) => (TEXTUAL.has(shape.type) ? shape.lineFormat.load('visible') : undefined));
    await ctx.sync();
    const ranges = flat.map(({ shape }, i) => {
      if (!frames[i]?.hasText) return undefined;
      const r = shape.textFrame.textRange;
      r.load('text');
      r.font.load('name,size,bold,color');
      r.paragraphFormat.load('horizontalAlignment');
      return r;
    });
    await ctx.sync();
    // Tailles mélangées : lues ligne par ligne
    const parts = ranges.map((r) => {
      if (!r) return [];
      let at = 0;
      return r.text.split(/(?<=[\r\n\v])/).slice(0, 40).map((raw) => {
        const text = raw.replace(/[\r\n\v]+$/, '');
        const font = !r.font.size && text ? r.getSubstring(at, text.length).font.load('size') : undefined;
        at += raw.length;
        return { text, font };
      });
    });
    if (parts.some((p) => p.some((x) => x.font))) await ctx.sync();

    const shapes = flat.map(({ shape, grouped }, i): LayoutShape => {
      const tf = frames[i];
      const r = ranges[i];
      const fill = fills[i];
      return {
        id: shape.id,
        name: shape.name,
        type: typeOf(i),
        box: { x: shape.left, y: shape.top, w: shape.width, h: shape.height },
        rotation: shape.rotation ?? 0,
        placeholder: phs[i] ? String(phs[i]!.type) : undefined,
        grouped,
        fill: fill && String(fill.type) === 'Solid' && (fill.transparency ?? 0) < 0.6 ? fill.foregroundColor : undefined,
        outlined: !!borders[i]?.visible,
        text:
          r && tf && r.text.trim()
            ? {
                lines: parts[i].map((p) => ({ text: p.text, size: p.font?.size || r.font.size || 14 })),
                exact: !!r.font.size || parts[i].every((p) => !p.text || !!p.font?.size),
                font: r.font.name || 'Arial',
                bold: !!r.font.bold,
                color: r.font.color ?? '',
                margins: { l: tf.leftMargin ?? 7.2, r: tf.rightMargin ?? 7.2, t: tf.topMargin ?? 3.6, b: tf.bottomMargin ?? 3.6 },
                vertical: (/^(Top|Middle|Bottom)/.exec(String(tf.verticalAlignment))?.[1] ?? 'Top') as 'Top' | 'Middle' | 'Bottom',
                horizontal: /Centered$/.test(String(tf.verticalAlignment)) ? 'Center' : alignment(r.paragraphFormat.horizontalAlignment),
                wrap: tf.wordWrap !== false,
                autoSize: String(tf.autoSizeSetting ?? ''),
              }
            : undefined,
      };
    });
    return { shapes, layoutId: layout.id };
  });
}

/** Formes d'une diapositive par identifiant, groupes compris. */
export async function shapesById(ctx: PowerPoint.RequestContext, slideId: string): Promise<Map<string, PowerPoint.Shape>> {
  const out = new Map<string, PowerPoint.Shape>();
  const walk = async (col: PowerPoint.ShapeCollection | PowerPoint.ShapeScopedCollection, depth: number) => {
    col.load('items/id,items/type');
    await ctx.sync();
    for (const shape of col.items) {
      if (shape.type === 'Group' && depth < 4) await walk(shape.group.shapes, depth + 1);
      else out.set(shape.id, shape);
    }
  };
  await walk(ctx.presentation.slides.getItem(slideId).shapes, 0);
  return out;
}

/** Signature de ce qui se voit : change si un texte, une taille, une couleur ou une position change. */
export const layoutSignature = (shapes: LayoutShape[]): string =>
  JSON.stringify(shapes.filter((s) => !FOOTER.test(s.placeholder ?? '')).map((s) => [s.type, ...Object.values(s.box).map(Math.round), s.fill, s.text?.lines, s.text?.color, s.text?.font, s.text?.vertical]));

const FULL_BLEED = ['cover', 'agenda', 'section', 'subsection', 'closing'];

/** Complète les tableaux d'une diapositive : tailles de texte, lignes et colonnes. */
export async function readTables(slideId: string, shapes: LayoutShape[]): Promise<LayoutShape[]> {
  if (!shapes.some((s) => s.type === 'Table')) return shapes;
  return PowerPoint.run(async (ctx) => {
    const byId = await shapesById(ctx, slideId);
    const out = [...shapes];
    for (const [i, s] of shapes.entries()) {
      const shape = s.type === 'Table' && byId.get(s.id);
      if (!shape) continue;
      const table = shape.getTable().load('rowCount,columnCount');
      const rows = table.rows.load('items/height,items/currentHeight');
      const cols = table.columns.load('items/width');
      await ctx.sync();
      const cells = rows.items.map((_, r) => cols.items.map((_c, k) => table.getCellOrNullObject(r, k).load('rowIndex')));
      await ctx.sync();
      const fonts = cells.map((row) => row.map((c) => (c.isNullObject ? undefined : c.font.load('size'))));
      await ctx.sync();
      // Tailles mélangées dans une cellule : le tableau garde les siennes
      if (fonts.flat().some((f) => f && !f.size)) continue;
      out[i] = { ...s, table: { sizes: fonts.map((row) => row.map((f) => f?.size ?? undefined)), rows: rows.items.map((r) => ({ min: r.height, now: r.currentHeight })), cols: cols.items.map((c) => c.width) } };
    }
    return out;
  });
}

/** Diapositive lue pour être mesurée ou corrigée. */
export interface SlideLayout {
  shapes: LayoutShape[];
  slide: { w: number; h: number };
  plain: boolean;
  /** Bas de la zone utile, au-dessus du pied de page */
  bottom: number;
}

export async function readSlideLayout(slideId: string, profile: TemplateProfile): Promise<SlideLayout> {
  const { shapes, layoutId } = await readLayout(slideId);
  const role = profile.layouts.find((l) => l.layoutId === layoutId)?.role;
  const pt = 72 / 2.54;
  const slide = { w: profile.slide.width * pt, h: profile.slide.height * pt };
  const footer = Math.min(...shapes.filter((s) => isFooter(s) && s.box.y > slide.h / 2).map((s) => s.box.y), slide.h * 0.92);
  return { shapes, slide, plain: !!role && !FULL_BLEED.includes(role), bottom: footer - 6 };
}

/** Mesure une diapositive : ses défauts, et sa signature pour ne pas la relire sans changement. */
export async function checkLayout(slideId: string, profile: TemplateProfile): Promise<{ issues: LayoutIssue[]; signature: string }> {
  const { shapes, slide, plain } = await readSlideLayout(slideId, profile);
  return { issues: analyseLayout(shapes, slide, plain), signature: layoutSignature(shapes) };
}
