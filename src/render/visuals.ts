import JSZip from 'jszip';
import { Rect } from '../template/profile';
import { AnySpec } from './specs';

/**
 * Visuels de la trame graphique In Extenso (frises, pyramide, SWOT, cartes à pictogrammes…).
 *
 * La bibliothèque (server/seed/library/visuels.json, produite par scripts/build_library.py) contient,
 * pour chaque visuel, ses formes regroupées en un seul groupe, avec des jetons « {{i.champ}} » à la
 * place des textes d'exemple. Pour poser un visuel, on exporte la diapositive déjà créée (titre,
 * message, disposition du masque du document), on y ajoute le groupe rempli, puis on la réinsère :
 * PowerPoint reconnaît alors sa propre disposition et n'ajoute aucun masque étranger.
 */

export interface VisualBox {
  /** Paragraphes de la forme, chacun fait d'un ou plusieurs champs (« 0.title ») */
  fields: string[][];
  /** Taille de la forme (EMU) et corps de texte (centièmes de point), dans la trame */
  w: number;
  h: number;
  sz: number;
  paras: number;
}

/**
 * Visuel en tableau (Tableau, Comparaison) : jetons « {{0.cJ}} » (en-tête de la colonne J),
 * « {{0.lab}} » (coin), « {{I.lab}} » (libellé de la ligne I), « {{I.cJ}} » (cellule).
 * Les lignes et colonnes en trop sont retirées au rendu, fonds compris, et le reste resserré.
 */
export interface VisualGrid {
  /** Lignes de données et colonnes de valeurs du visuel */
  rows: number;
  cols: number;
  /** Bandes occupées par chaque ligne et chaque colonne (EMU, repère de la trame) */
  rowBands: [number, number][];
  colBands: [number, number][];
  /** Colonne mise en avant (1..cols), 0 : aucune */
  highlight: number;
  /** Colonne de libellés de lignes */
  label: boolean;
}

export interface Visual {
  id: string;
  label: string;
  /** Diapositive de la trame d'origine (numéro) ou fichier importé */
  source: number | string;
  grid?: VisualGrid;
  /** Modèles et nombres d'éléments que le visuel sait présenter */
  fits: Record<string, number[]>;
  count: number;
  /** Place que les zones de texte peuvent prendre en s'agrandissant (1,05 : presque aucune) */
  grow: number;
  w: number;
  h: number;
  boxes: VisualBox[];
  xml: string;
}

export interface VisualItem {
  value?: string;
  title: string;
  text: string;
}

const EMU_PER_CM = 360000;
/** Réduction de texte admise avant de renoncer au visuel */
const MIN_SHRINK = 0.72;

let library: Promise<Visual[]> | undefined;

export function loadVisuals(): Promise<Visual[]> {
  library ??= fetch(`${import.meta.env.BASE_URL}api/library/visuals`, { cache: 'no-store' })
    .then((r) => {
      if (!r.ok) throw new Error(`bibliothèque de visuels introuvable (${r.status})`);
      return r.json();
    })
    .then((j: { visuals: Visual[] }) => j.visuals)
    .catch((e) => {
      library = undefined;
      throw e;
    });
  return library;
}

/** Éléments d'un contenu, sous la forme commune aux visuels ; absent si le modèle n'en a pas. */
export function visualItems(s: AnySpec): VisualItem[] | undefined {
  switch (s.pattern) {
    case 'cards':
      return s.spec.cards.map((c) => ({ title: c.title, text: c.text }));
    case 'kpis':
      return s.spec.kpis.map((k) => ({ value: k.value, title: k.label, text: k.detail }));
    case 'process':
      return s.spec.steps.map((x) => ({ title: x.title, text: x.points.join('\n') }));
    case 'timeline':
      return s.spec.milestones.map((m) => ({ value: m.when, title: m.title, text: m.text }));
    case 'rows':
      return s.spec.rows.map((r) => ({ title: r.label, text: r.text }));
    case 'columns':
      return s.spec.columns.map((c) => ({ title: c.heading, text: c.points.join('\n') }));
    case 'swot':
    case 'pyramid':
    case 'funnel':
      return s.spec.items.map((x) => ({ title: x.title, text: x.text }));
    default:
      return undefined;
  }
}

/** Contenu en tableau, sous la forme commune aux visuels en tableau. */
export interface GridData {
  corner: string;
  heads: string[];
  rows: { label: string; cells: string[] }[];
  highlight: number;
}

export function gridData(s: AnySpec): GridData | undefined {
  if (s.pattern === 'comparison') return { corner: '', heads: s.spec.options, rows: s.spec.rows.map((r) => ({ label: r.label, cells: r.cells })), highlight: s.spec.highlight ?? 0 };
  if (s.pattern === 'table') return { corner: s.spec.headers[0] ?? '', heads: s.spec.headers.slice(1), rows: s.spec.rows.map((r) => ({ label: r[0] ?? '', cells: r.slice(1) })), highlight: s.spec.highlight ?? 0 };
  return undefined;
}

interface GridPlan {
  /** Colonne du visuel → colonne des données */
  colMap: Map<number, number>;
  removedRows: number[];
  removedCols: number[];
  rowPitch: number;
  colPitch: number;
}

const pitch = (bands: [number, number][]) => (bands.length > 1 ? (bands[bands.length - 1][0] - bands[0][0]) / (bands.length - 1) : bands[0][1] - bands[0][0]);

/** Colonnes et lignes gardées ; undefined si le tableau ne tient pas dans le visuel. */
function gridPlan(g: VisualGrid, d: GridData): GridPlan | undefined {
  const R = d.rows.length;
  const C = d.heads.length;
  if (R < 1 || C < 1 || R > g.rows || C > g.cols) return undefined;
  if (!g.label && d.rows.some((r) => r.label.trim())) return undefined;
  let kept: number[];
  if (g.highlight) {
    // L'option mise en avant tombe dans la colonne mise en avant du visuel
    const k = d.highlight;
    if (!(k >= 1 && k <= C)) return undefined;
    const before = Array.from({ length: g.highlight - 1 }, (_, i) => i + 1);
    const after = Array.from({ length: g.cols - g.highlight }, (_, i) => g.highlight + 1 + i);
    if (k - 1 > before.length || C - k > after.length) return undefined;
    kept = [...before.slice(before.length - (k - 1)), g.highlight, ...after.slice(0, C - k)];
  } else kept = Array.from({ length: C }, (_, i) => i + 1);
  return {
    colMap: new Map(kept.map((c, i) => [c, i])),
    removedCols: Array.from({ length: g.cols }, (_, i) => i + 1).filter((c) => !kept.includes(c)),
    removedRows: Array.from({ length: g.rows - R }, (_, i) => R + 1 + i),
    rowPitch: pitch(g.rowBands),
    colPitch: pitch(g.colBands),
  };
}

/** Contenu d'un visuel : lecture des champs, rôle (taille commune), plan du tableau et taille utile. */
interface Resolved {
  get: (key: string) => string | undefined;
  role: (key: string) => string;
  plan?: GridPlan;
  w: number;
  h: number;
}

function resolve(v: Visual, s: AnySpec): Resolved | undefined {
  if (!v.fits[s.pattern]) return undefined;
  if (v.grid) {
    const d = gridData(s);
    const plan = d && gridPlan(v.grid, d);
    if (!d || !plan) return undefined;
    const get = (key: string) => {
      const [r, f] = key.split('.');
      const row = Number(r);
      const col = f.startsWith('c') ? plan.colMap.get(Number(f.slice(1))) : undefined;
      if (f.startsWith('c') && col === undefined) return undefined;
      if (row === 0) return f === 'lab' ? d.corner : d.heads[col!];
      const line = d.rows[row - 1];
      if (!line) return undefined;
      return f === 'lab' ? line.label : (line.cells[col!] ?? '');
    };
    const role = (key: string) => {
      const [r, f] = key.split('.');
      return r === '0' ? (f === 'lab' ? 'corner' : 'head') : f === 'lab' ? 'label' : 'cell';
    };
    return { get, role, plan, w: v.w - plan.removedCols.length * plan.colPitch, h: v.h - plan.removedRows.length * plan.rowPitch };
  }
  const items = visualItems(s);
  if (!items || !v.fits[s.pattern].includes(items.length)) return undefined;
  return { get: (k) => fieldValue(items, k), role: (k) => k.replace(/^\d+\./, ''), w: v.w, h: v.h };
}

export const takeawayOf = (s: AnySpec): string => ('takeaway' in s.spec ? (s.spec.takeaway as string) : '').trim();

function fieldValue(items: VisualItem[], key: string): string {
  const [i, f] = key.split('.');
  const it = items[Number(i)];
  if (!it) return '';
  const value = it.value?.trim() || String(Number(i) + 1).padStart(2, '0');
  switch (f) {
    case 'value':
      return value;
    case 'title':
      return it.title;
    case 'text':
      return it.text;
    case 'heading':
      return it.value?.trim() ? `${it.value.trim()} · ${it.title}` : it.title;
    default:
      return '';
  }
}

/** Paragraphe à faire tenir : texte et chasse moyenne (em) selon le champ. */
export interface FitPara {
  text: string;
  em: number;
}

/** Chasse moyenne d'Arial : chiffres et titres (souvent en gras) plus larges que le texte courant. */
const emOf = (keys: string[]) => (keys.some((k) => k.endsWith('.value') || k.endsWith('.heading')) ? 0.62 : keys.every((k) => k.endsWith('.title')) ? 0.6 : 0.54);

/** Nombre de lignes d'un texte coupé aux espaces ; Infinity si un mot dépasse la ligne. */
function wrapLines(text: string, perLine: number): number {
  let lines = 0;
  for (const l of text.split('\n')) {
    let n = 1;
    let used = 0;
    for (const w of l.split(/\s+/).filter(Boolean)) {
      if (w.length > perLine) return Infinity;
      if (used && used + 1 + w.length > perLine) {
        n++;
        used = w.length;
      } else used += (used ? 1 : 0) + w.length;
    }
    lines += n;
  }
  return lines;
}

/**
 * Réduction de corps nécessaire pour que des paragraphes tiennent dans une forme (1 : rien à faire).
 * Estimation : coupure aux espaces, interligne 1,2, marges intérieures standard, petite tolérance
 * pour les zones de texte qui s'agrandissent ; un mot ne doit jamais être coupé.
 */
export function shrinkNeeded(paras: FitPara[], wEmu: number, hEmu: number, sz: number, grow = 1.05): number {
  const wPt = Math.max(20, wEmu / 12700 - 15);
  const hPt = (hEmu / 12700) * grow;
  for (let f = 1; f >= 0.5; f -= 0.04) {
    const size = (sz / 100) * f;
    const lines = paras.reduce((n, p) => n + wrapLines(p.text, Math.max(1, Math.floor(wPt / (size * p.em)))), 0);
    if (lines * size * 1.2 <= Math.max(hPt, size * 1.3)) return Math.round(f * 100) / 100;
  }
  return 0.5;
}

const boxParas = (fields: string[][], get: (k: string) => string | undefined): FitPara[] =>
  fields.map((keys) => ({ text: keys.map((k) => get(k) ?? '').filter(Boolean).join(' '), em: emOf(keys) }));

/** Échelle du visuel posé dans une zone (cm). */
export const visualScale = (v: { w: number; h: number }, area?: Rect) => (area ? Math.min(1.08, (area.w * EMU_PER_CM) / v.w, (area.h * EMU_PER_CM) / v.h) : 1);

/** Corps minimal lisible après réduction (centièmes de point) */
const MIN_SIZE = 880;

/** Le visuel peut-il présenter ces éléments (nombre exact, textes qui tiennent et restent lisibles) ? */
export function visualFits(v: Visual, s: AnySpec, area?: Rect): boolean {
  const c = resolve(v, s);
  if (!c) return false;
  const scale = Math.min(1, visualScale(c, area));
  return v.boxes.every((b) => {
    // Zones des lignes et colonnes retirées : sans objet
    if (b.fields.some((keys) => keys.some((k) => c.get(k) === undefined))) return true;
    const f = shrinkNeeded(boxParas(b.fields, c.get), b.w, b.h, b.sz, v.grow);
    return f >= MIN_SHRINK && b.sz * scale * f >= MIN_SIZE;
  });
}

/** Visuel retenu pour un contenu ; `turn` fait tourner les visuels possibles au fil de la présentation. */
export function pickVisual(lib: Visual[], s: AnySpec, area: Rect, turn = 0, exclude?: string): Visual | undefined {
  const ok = lib.filter((v) => v.id !== exclude && visualFits(v, s, area));
  return ok.length ? ok[turn % ok.length] : undefined;
}

/** Visuels qui savent présenter un contenu (pour « changer de visuel »). */
export function visualsFor(lib: Visual[], s: AnySpec, area: Rect): Visual[] {
  return lib.filter((v) => visualFits(v, s, area));
}

const TOKEN = /\{\{\d+\.\w+\}\}/;

/** Rectangle d'une forme de premier niveau du visuel (EMU) et son xfrm. */
function shapeXfrm(el: Element) {
  const pr = Array.from(el.children).find((c) => c.localName === 'spPr' || c.localName === 'grpSpPr');
  const xf = pr && Array.from(pr.children).find((c) => c.localName === 'xfrm');
  const off = xf && Array.from(xf.children).find((c) => c.localName === 'off');
  const ext = xf && Array.from(xf.children).find((c) => c.localName === 'ext');
  if (!off || !ext) return undefined;
  return { off, ext, x: Number(off.getAttribute('x')), y: Number(off.getAttribute('y')), w: Number(ext.getAttribute('cx')), h: Number(ext.getAttribute('cy')) };
}

/**
 * Retire les lignes et colonnes en trop d'un visuel en tableau : formes d'une ligne ou d'une colonne
 * retirée supprimées, formes suivantes rapprochées, formes qui les traversent (fonds) raccourcies.
 */
function applyGridPlan(root: Element, g: VisualGrid, plan: GridPlan) {
  const axes = [
    { bands: plan.removedRows.map((r) => g.rowBands[r - 1]), p: plan.rowPitch, pos: 'y' as const, size: 'h' as const, a: 'y', e: 'cy' },
    { bands: plan.removedCols.map((c) => g.colBands[c - 1]), p: plan.colPitch, pos: 'x' as const, size: 'w' as const, a: 'x', e: 'cx' },
  ];
  for (const el of Array.from(root.children)) {
    if (!['sp', 'grpSp', 'cxnSp', 'pic'].includes(el.localName)) continue;
    const r = shapeXfrm(el);
    if (!r) continue;
    let gone = false;
    const moves: { attr: 'off' | 'ext'; a: string; by: number }[] = [];
    for (const ax of axes) {
      const start = r[ax.pos];
      const end = start + r[ax.size];
      const mid = (start + end) / 2;
      for (const [b0, b1] of ax.bands) {
        const tol = Math.max(0, (ax.p - (b1 - b0)) / 2) + 20000;
        if (mid >= b0 - tol && mid <= b1 + tol && r[ax.size] <= ax.p * 1.3) gone = true;
        else if (start >= b1 - tol) moves.push({ attr: 'off', a: ax.a, by: -ax.p });
        else if (start <= b0 + tol && end >= b1 - tol) moves.push({ attr: 'ext', a: ax.e, by: -ax.p });
      }
    }
    if (gone) {
      el.remove();
      continue;
    }
    for (const m of moves) {
      const node = m.attr === 'off' ? r.off : r.ext;
      node.setAttribute(m.a, String(Math.max(0, Math.round(Number(node.getAttribute(m.a)) + m.by))));
    }
  }
}
const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const NS_P = 'http://schemas.openxmlformats.org/presentationml/2006/main';

/** Groupe du visuel rempli, placé dans la zone donnée (cm). */
export function fillVisual(v: Visual, s: AnySpec, area: Rect): { xml: string; box: Rect } {
  const c = resolve(v, s);
  if (!c) throw new Error(`visuel ${v.id} inadapté à ce contenu`);
  const doc = new DOMParser().parseFromString(v.xml, 'application/xml');
  const root = doc.documentElement;
  if (v.grid && c.plan) applyGridPlan(root, v.grid, c.plan);
  const scale = visualScale(c, area);
  const w = Math.round(c.w * scale);
  const h = Math.round(c.h * scale);
  const xfrm = root.getElementsByTagNameNS(NS_A, 'xfrm')[0];
  const off = xfrm.getElementsByTagNameNS(NS_A, 'off')[0];
  const ext = xfrm.getElementsByTagNameNS(NS_A, 'ext')[0];
  const chExt = xfrm.getElementsByTagNameNS(NS_A, 'chExt')[0];
  chExt.setAttribute('cx', String(Math.round(c.w)));
  chExt.setAttribute('cy', String(Math.round(c.h)));
  const x = Math.round(area.x * EMU_PER_CM + (area.w * EMU_PER_CM - w) / 2);
  const y = Math.round(area.y * EMU_PER_CM + (area.h * EMU_PER_CM - h) / 2);
  off.setAttribute('x', String(x));
  off.setAttribute('y', String(y));
  ext.setAttribute('cx', String(w));
  ext.setAttribute('cy', String(h));

  // Le groupe réduit les formes mais pas les corps de texte : on les réduit d'autant
  for (const el of Array.from(root.getElementsByTagName('*'))) {
    const sz = el.getAttribute('sz');
    if (sz && el.namespaceURI === NS_A && /^(rPr|defRPr|endParaRPr)$/.test(el.localName)) el.setAttribute('sz', String(Math.max(700, Math.round(Number(sz) * Math.min(1, scale)))));
  }

  // Jetons remplacés, forme par forme ; réduction du corps si le texte est long, la même pour
  // toutes les formes de même rôle (tous les textes d'éléments, tous les titres…)
  const shapes: { sp: Element; f: number; role: string }[] = [];
  for (const sp of Array.from(root.getElementsByTagNameNS(NS_P, 'sp'))) {
    const ts = Array.from(sp.getElementsByTagNameNS(NS_A, 't')).filter((t) => TOKEN.test(t.textContent ?? ''));
    if (!ts.length) continue;
    const paras = new Map<Element, string[]>();
    for (const t of ts) {
      const keys = [...(t.textContent ?? '').matchAll(/\{\{(\d+\.\w+)\}\}/g)].map((m) => m[1]);
      const p = t.parentElement?.parentElement ?? t;
      paras.set(p, [...(paras.get(p) ?? []), ...keys]);
      setRunText(doc, t, (t.textContent ?? '').replace(/\{\{(\d+\.\w+)\}\}/g, (_, k: string) => c.get(k) ?? ''));
    }
    const fields = [...paras.values()];
    const size = trameSize(sp, root);
    const runSz = Number(ts[0].parentElement?.getElementsByTagNameNS(NS_A, 'rPr')[0]?.getAttribute('sz') ?? 1400) / Math.min(1, scale);
    const f = size ? shrinkNeeded(boxParas(fields, c.get), size.w, size.h, runSz, v.grow) : 1;
    shapes.push({ sp, f, role: fields.map((k) => k.map(c.role).join('+')).join('|') });
  }
  const byRole = new Map<string, number>();
  for (const x of shapes) byRole.set(x.role, Math.min(byRole.get(x.role) ?? 1, x.f));
  for (const x of shapes) {
    const f = byRole.get(x.role)!;
    if (f < 1)
      for (const r of Array.from(x.sp.getElementsByTagNameNS(NS_A, 'rPr'))) {
        const sz = Number(r.getAttribute('sz') ?? 0);
        if (sz) r.setAttribute('sz', String(Math.max(700, Math.round(sz * f))));
      }
  }
  return { xml: new XMLSerializer().serializeToString(root), box: { x: x / EMU_PER_CM, y: y / EMU_PER_CM, w: w / EMU_PER_CM, h: h / EMU_PER_CM } };
}

/** Taille d'une forme dans la trame (EMU), groupes intermédiaires compris (sans le groupe du visuel). */
function trameSize(sp: Element, root: Element): { w: number; h: number } | undefined {
  const xf = sp.getElementsByTagNameNS(NS_P, 'spPr')[0]?.getElementsByTagNameNS(NS_A, 'xfrm')[0];
  const ext = xf?.getElementsByTagNameNS(NS_A, 'ext')[0];
  if (!ext) return undefined;
  let w = Number(ext.getAttribute('cx'));
  let h = Number(ext.getAttribute('cy'));
  for (let g = sp.parentElement; g && g !== root; g = g.parentElement) {
    if (g.localName !== 'grpSp') continue;
    const gx = g.getElementsByTagNameNS(NS_P, 'grpSpPr')[0]?.getElementsByTagNameNS(NS_A, 'xfrm')[0];
    const e = gx?.getElementsByTagNameNS(NS_A, 'ext')[0];
    const c = gx?.getElementsByTagNameNS(NS_A, 'chExt')[0];
    if (e && c) {
      w *= Number(e.getAttribute('cx')) / Math.max(1, Number(c.getAttribute('cx')));
      h *= Number(e.getAttribute('cy')) / Math.max(1, Number(c.getAttribute('cy')));
    }
  }
  return { w, h };
}

/** Texte d'une course ; les retours à la ligne deviennent des sauts de ligne (a:br). */
function setRunText(doc: Document, t: Element, text: string) {
  // Espace insécable entre un nombre et son unité : « 46 % » ne se coupe pas en fin de ligne
  const lines = text.replace(/(\d) (%|€|[kM]€|pts?\b)/g, '$1\u00a0$2').split('\n');
  t.textContent = lines[0];
  const run = t.parentElement;
  if (!run || lines.length === 1) return;
  const rPr = run.getElementsByTagNameNS(NS_A, 'rPr')[0];
  let after: Element = run;
  for (const line of lines.slice(1)) {
    const br = doc.createElementNS(NS_A, 'a:br');
    if (rPr) br.appendChild(rPr.cloneNode(true));
    const r = run.cloneNode(true) as Element;
    r.getElementsByTagNameNS(NS_A, 't')[0].textContent = line;
    after.after(br, r);
    after = r;
  }
}

/**
 * Modifie une diapositive par son XML : exportée, modifiée (`patch` renvoie le nouveau XML de la
 * diapositive et peut ajouter des parties au paquet), réinsérée à sa place.
 * Renvoie l'identifiant de la nouvelle diapositive (l'ancienne est supprimée).
 */
export async function patchSlide(slideId: string, patch: (zip: JSZip, slidePath: string, slideXml: string) => Promise<string> | string): Promise<string> {
  const exported = await PowerPoint.run(async (ctx) => {
    const r = ctx.presentation.slides.getItem(slideId).exportAsBase64();
    await ctx.sync();
    return r.value;
  });
  const zip = await JSZip.loadAsync(exported, { base64: true });
  const path = Object.keys(zip.files).find((n) => /^ppt\/slides\/slide\d+\.xml$/.test(n));
  if (!path) throw new Error('diapositive exportée illisible');
  const xml = await zip.file(path)!.async('string');
  if (xml.lastIndexOf('</p:spTree>') < 0) throw new Error('diapositive exportée illisible');
  zip.file(path, await patch(zip, path, xml));
  const b64 = await zip.generateAsync({ type: 'base64' });
  return PowerPoint.run(async (ctx) => {
    const slides = ctx.presentation.slides.load('items/id');
    await ctx.sync();
    const index = slides.items.findIndex((s) => s.id === slideId);
    ctx.presentation.insertSlidesFromBase64(b64, { formatting: PowerPoint.InsertSlideFormatting.useDestinationTheme, targetSlideId: slideId });
    await ctx.sync();
    const after = ctx.presentation.slides.load('items/id');
    await ctx.sync();
    const created = after.items[index + 1]?.id;
    if (!created || created === slideId) throw new Error('diapositive non réinsérée');
    ctx.presentation.slides.getItem(slideId).delete();
    await ctx.sync();
    return created;
  });
}

/** Pose le groupe rempli d'un visuel sur une diapositive existante ; renvoie la nouvelle diapositive. */
export function placeVisual(slideId: string, groupXml: string): Promise<string> {
  return patchSlide(slideId, (_zip, _path, xml) => {
    const at = xml.lastIndexOf('</p:spTree>');
    return xml.slice(0, at) + groupXml + xml.slice(at);
  });
}
