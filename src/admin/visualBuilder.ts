import JSZip from 'jszip';
import type { VisualGrid } from '../render/visuals';

/**
 * Construction d'un visuel de la trame à partir d'une diapositive d'un PPTX (administration).
 * Portage de scripts/build_library.py : les formes de la diapositive (sans titre, espaces réservés
 * ni images) sont regroupées en un groupe unique ; les textes d'exemple deviennent des jetons
 * « {{i.champ}} » que l'application remplit. Tout est fait par le code : l'IA ne fait que proposer
 * le rôle des zones de texte.
 */
const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const NS_P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const EMU_PER_CM = 360000;
const SHAPES = new Set(['sp', 'grpSp', 'cxnSp', 'pic', 'graphicFrame']);

/** Rôle d'un paragraphe d'une zone de texte rattachée à un élément. */
export type Role = 'value' | 'title' | 'text' | 'lead' | 'heading' | 'keep' | 'drop' | GridRole;
/** Rôles d'un visuel en tableau : la ligne et la colonne sont déduites de la position des zones. */
export type GridRole = 'head' | 'label' | 'cell' | 'corner';
export const GRID_ROLES: { id: Role; label: string }[] = [
  { id: 'head', label: 'En-tête de colonne' },
  { id: 'label', label: 'Libellé de ligne' },
  { id: 'cell', label: 'Cellule' },
  { id: 'corner', label: 'Coin (titre des libellés)' },
  { id: 'keep', label: 'Garder ce texte' },
  { id: 'drop', label: 'Effacer' },
];
export const isGridRole = (r: string): r is GridRole => ['head', 'label', 'cell', 'corner'].includes(r);
/** Modèles présentés par un visuel en tableau */
export const GRID_PATTERNS = ['table', 'comparison'];
export const ROLES: { id: Role; label: string }[] = [
  { id: 'title', label: 'Titre' },
  { id: 'text', label: 'Texte' },
  { id: 'value', label: 'Chiffre / numéro / date' },
  { id: 'lead', label: 'Titre gras + texte' },
  { id: 'heading', label: 'Date · titre' },
  { id: 'keep', label: 'Garder ce texte' },
  { id: 'drop', label: 'Effacer' },
];
/** Champs remplis par un rôle */
export const FIELDS: Record<Role, string[]> = { value: ['value'], title: ['title'], text: ['text'], lead: ['title', 'text'], heading: ['value', 'title'], keep: [], drop: [], head: [], label: [], cell: [], corner: [] };

/** Zone rattachée à un élément : un rôle par paragraphe. */
export interface ItemShape {
  id: number;
  paras: Role[];
}

export interface TextShape {
  id: number;
  name: string;
  /** Position et taille réelles sur la diapositive (cm) */
  x: number;
  y: number;
  w: number;
  h: number;
  paras: string[];
  size?: number;
  placeholder: boolean;
}

export interface SlideInfo {
  index: number;
  /** Taille de la diapositive (EMU) */
  cx: number;
  cy: number;
  shapes: TextShape[];
}

export interface Mapping {
  id: string;
  label: string;
  /** Modèles et nombres d'éléments présentés */
  fits: Record<string, number[]>;
  /** Éléments : zones de texte et rôle de leurs paragraphes */
  items: ItemShape[][];
  /** Visuel en tableau : zones (rôles en-tête, libellé, cellule, coin) et colonne mise en avant */
  grid?: { shapes: ItemShape[]; highlight: number };
  remove: number[];
  grow: number;
  /** Fichier et page d'origine */
  source: string;
}

export interface BuiltVisual {
  visual: {
    id: string;
    label: string;
    source: string;
    fits: Record<string, number[]>;
    count: number;
    grow: number;
    w: number;
    h: number;
    boxes: { fields: string[][]; w: number; h: number; sz: number; paras: number }[];
    xml: string;
    grid?: VisualGrid;
  };
  /** Rectangle du visuel sur la diapositive (EMU), pour recadrer la vignette */
  bbox: { x: number; y: number; w: number; h: number };
  warnings: string[];
}

const kids = (el: Element, name: string, ns = NS_P) => Array.from(el.children).filter((c) => c.localName === name && c.namespaceURI === ns);
const kid = (el: Element | undefined | null, name: string, ns = NS_A) => (el ? kids(el, name, ns)[0] : undefined);
const parse = (xml: string) => new DOMParser().parseFromString(xml, 'application/xml');

/** Chemins des diapositives dans l'ordre de la présentation. */
async function slidePaths(zip: JSZip): Promise<string[]> {
  const pres = await zip.file('ppt/presentation.xml')!.async('string');
  const rels = await zip.file('ppt/_rels/presentation.xml.rels')!.async('string');
  const target = new Map<string, string>();
  for (const m of rels.matchAll(/<Relationship [^>]*>/g)) {
    const id = /Id="([^"]+)"/.exec(m[0])?.[1];
    const t = /Target="(?:\/ppt\/)?(slides\/slide\d+\.xml)"/.exec(m[0])?.[1];
    if (id && t) target.set(id, `ppt/${t}`);
  }
  return [...pres.matchAll(/<p:sldId [^>]*r:id="([^"]+)"/g)].map((m) => target.get(m[1])!).filter(Boolean);
}

async function slideSize(zip: JSZip) {
  const pres = await zip.file('ppt/presentation.xml')!.async('string');
  const m = /<p:sldSz cx="(\d+)" cy="(\d+)"/.exec(pres);
  return { cx: Number(m?.[1] ?? 12192000), cy: Number(m?.[2] ?? 6858000) };
}

function spPr(el: Element) {
  return kid(el, 'spPr', NS_P) ?? kid(el, 'grpSpPr', NS_P);
}
function xfrmOf(el: Element): [number, number, number, number] | undefined {
  const pr = spPr(el);
  const x = pr ? kid(pr, 'xfrm') : kid(el, 'xfrm', NS_P);
  const off = kid(x, 'off');
  const ext = kid(x, 'ext');
  if (!off || !ext) return undefined;
  return [Number(off.getAttribute('x')), Number(off.getAttribute('y')), Number(ext.getAttribute('cx')), Number(ext.getAttribute('cy'))];
}

/** Position et taille réelles (EMU) à travers les groupes parents. */
function absRect(el: Element): [number, number, number, number] | undefined {
  const r = xfrmOf(el);
  if (!r) return undefined;
  let [x, y, w, h] = r;
  for (let g = el.parentElement; g && g.localName === 'grpSp'; g = g.parentElement) {
    const xf = kid(kid(g, 'grpSpPr', NS_P), 'xfrm');
    const [off, ext, cho, che] = ['off', 'ext', 'chOff', 'chExt'].map((t) => kid(xf, t));
    if (!off || !ext || !cho || !che) continue;
    const sx = Number(ext.getAttribute('cx')) / Math.max(1, Number(che.getAttribute('cx')));
    const sy = Number(ext.getAttribute('cy')) / Math.max(1, Number(che.getAttribute('cy')));
    x = Number(off.getAttribute('x')) + (x - Number(cho.getAttribute('x'))) * sx;
    y = Number(off.getAttribute('y')) + (y - Number(cho.getAttribute('y'))) * sy;
    w *= sx;
    h *= sy;
  }
  return [x, y, w, h];
}

/** Rectangle occupé à l'écran (quart de tour : largeur et hauteur échangées). */
function visualBox(el: Element): [number, number, number, number] | undefined {
  const r = xfrmOf(el);
  if (!r) return undefined;
  const rot = Number(kid(spPr(el), 'xfrm')?.getAttribute('rot') ?? 0);
  if (Math.round(rot / 5400000) % 2 === 1) {
    const cx = r[0] + r[2] / 2;
    const cy = r[1] + r[3] / 2;
    return [Math.round(cx - r[3] / 2), Math.round(cy - r[2] / 2), r[3], r[2]];
  }
  return r;
}

const shapeId = (el: Element) => Number(el.getElementsByTagNameNS(NS_P, 'cNvPr')[0]?.getAttribute('id'));
const isPlaceholder = (el: Element) => el.getElementsByTagNameNS(NS_P, 'ph').length > 0;
const paraText = (p: Element) => Array.from(p.getElementsByTagNameNS(NS_A, 't')).map((t) => t.textContent ?? '').join('');

function findShape(tree: Element, id: number): Element {
  for (const nv of Array.from(tree.getElementsByTagNameNS(NS_P, 'cNvPr'))) if (Number(nv.getAttribute('id')) === id) return nv.parentElement!.parentElement!;
  throw new Error(`zone ${id} introuvable`);
}

export interface Deck {
  zip: JSZip;
  paths: string[];
  cx: number;
  cy: number;
}

export async function openDeck(data: ArrayBuffer): Promise<Deck> {
  const zip = await JSZip.loadAsync(data);
  return { zip, paths: await slidePaths(zip), ...(await slideSize(zip)) };
}

/** Zones de texte d'une diapositive (pour l'analyse et l'édition des rôles). */
export async function slideInfo(deck: Deck, index: number): Promise<SlideInfo> {
  const doc = parse(await deck.zip.file(deck.paths[index - 1])!.async('string'));
  const shapes: TextShape[] = [];
  for (const sp of Array.from(doc.getElementsByTagNameNS(NS_P, 'sp'))) {
    const body = kid(sp, 'txBody', NS_P);
    if (!body) continue;
    const paras = kids(body, 'p', NS_A).map(paraText);
    if (!paras.some((t) => t.trim())) continue;
    const r = absRect(sp);
    if (!r) continue;
    const sz = Array.from(body.getElementsByTagNameNS(NS_A, 'rPr')).map((x) => Number(x.getAttribute('sz'))).find((v) => v > 0);
    shapes.push({
      id: shapeId(sp),
      name: sp.getElementsByTagNameNS(NS_P, 'cNvPr')[0]?.getAttribute('name') ?? '',
      x: r[0] / EMU_PER_CM,
      y: r[1] / EMU_PER_CM,
      w: r[2] / EMU_PER_CM,
      h: r[3] / EMU_PER_CM,
      paras,
      size: sz ? sz / 100 : undefined,
      placeholder: isPlaceholder(sp),
    });
  }
  return { index, cx: deck.cx, cy: deck.cy, shapes };
}

/** Rôles par défaut des paragraphes d'une zone : titre en premier, texte en dernier, le reste gardé. */
export function defaultRoles(paras: string[]): Role[] {
  const filled = paras.map((t, i) => (t.trim() ? i : -1)).filter((i) => i >= 0);
  return paras.map((t, i) => {
    if (!t.trim()) return 'drop';
    if (filled.length === 1) return 'text';
    if (i === filled[0]) return 'title';
    if (i === filled[filled.length - 1]) return 'text';
    return 'keep';
  });
}

function makePara(doc: Document, src: Element, texts: [string, boolean | null][]): Element {
  const p = doc.createElementNS(NS_A, 'a:p');
  const ppr = kid(src, 'pPr');
  if (ppr) p.appendChild(ppr.cloneNode(true));
  const runs = kids(src, 'r', NS_A);
  // Course la plus longue : la première est parfois une tabulation d'une autre couleur
  const base = runs.length ? kid(runs.reduce((a, b) => (paraText(b).length > paraText(a).length ? b : a)), 'rPr') : undefined;
  for (const [text, bold] of texts) {
    const r = doc.createElementNS(NS_A, 'a:r');
    const rpr = base ? (base.cloneNode(true) as Element) : doc.createElementNS(NS_A, 'a:rPr');
    if (bold !== null) rpr.setAttribute('b', bold ? '1' : '0');
    r.appendChild(rpr);
    const t = doc.createElementNS(NS_A, 'a:t');
    t.textContent = text;
    r.appendChild(t);
    p.appendChild(r);
  }
  return p;
}

/** Gris clairs de la trame (texte d'exemple pâle) → gris foncé lisible. */
function darken(rpr: Element, strong = false) {
  // Cellules de tableau : fond assombri (« bg1 » à 85 %) = valeur grisée de l'exemple → gris foncé du texte
  const sc = kid(kid(rpr, 'solidFill'), 'schemeClr');
  if (strong && sc && ['bg1', 'lt1'].includes(sc.getAttribute('val') ?? '') && Number(kid(sc, 'lumMod')?.getAttribute('val') ?? 100000) < 97000) {
    sc.setAttribute('val', 'tx1');
    while (sc.firstChild) sc.removeChild(sc.firstChild);
    const mod = sc.ownerDocument.createElementNS(NS_A, 'a:lumMod');
    mod.setAttribute('val', '65000');
    const off = sc.ownerDocument.createElementNS(NS_A, 'a:lumOff');
    off.setAttribute('val', '35000');
    sc.append(mod, off);
    return;
  }
  const c = kid(kid(rpr, 'solidFill'), 'srgbClr');
  if (!c) return;
  const v = c.getAttribute('val') ?? '000000';
  const [r, g, b] = [0, 2, 4].map((i) => parseInt(v.slice(i, i + 2), 16));
  // Cellules de tableau : les gris très pâles de l'exemple (valeurs nulles grisées) aussi
  if (Math.max(r, g, b) - Math.min(r, g, b) < 24 && 110 < (r + g + b) / 3 && (r + g + b) / 3 < (strong ? 245 : 220)) {
    c.setAttribute('val', '595959');
    while (c.firstChild) c.removeChild(c.firstChild);
  }
}

/** Hauteur (EMU) qu'occupe un paragraphe d'exemple : coupure aux espaces, interligne 1,2 (même estimation que le moteur). */
function paraHeight(text: string, sz: number, wEmu: number, em: number): number {
  const size = sz / 100;
  const perLine = Math.max(1, Math.floor(Math.max(20, wEmu / 12700 - 15) / (size * em)));
  let lines = 0;
  for (const l of text.split('\n')) {
    let n = 1;
    let used = 0;
    for (const w of l.split(/\s+/).filter(Boolean)) {
      if (used && used + 1 + w.length > perLine) {
        n++;
        used = w.length;
      } else used += (used ? 1 : 0) + w.length;
    }
    lines += n;
  }
  return lines * size * 1.2 * 12700;
}

/** Remplace les paragraphes à champ par des jetons, garde ou efface les autres ; rend les champs et tailles. */
function fillShape(doc: Document, sp: Element, keyOf: (role: Role) => string, roles: Role[], wEmu: number): { fields: string[][]; sizes: number[]; keptH: number; sampleH: number } {
  const body = kid(sp, 'txBody', NS_P)!;
  const paras = kids(body, 'p', NS_A);
  const out: Element[] = [];
  const filled: Element[] = [];
  const fields: string[][] = [];
  const sizes: number[] = [];
  let keptH = 0;
  let sampleH = 0;
  paras.forEach((src, i) => {
    const role = roles[i] ?? 'drop';
    const srcSize = Number(src.getElementsByTagNameNS(NS_A, 'rPr')[0]?.getAttribute('sz') ?? 1800);
    const h = paraText(src).trim() ? paraHeight(paraText(src), srcSize, wEmu, role === 'text' ? 0.54 : 0.6) : 0;
    // Paragraphes effacés : leur place revient aux champs
    sampleH += h;
    if (role === 'drop') return;
    if (role === 'keep') {
      out.push(src.cloneNode(true) as Element);
      keptH += h;
      return;
    }
    const texts: [string, boolean | null][] = role === 'lead' ? [[`{{${keyOf('title')}}} `, true], [`{{${keyOf('text')}}}`, false]] : [[`{{${keyOf(role)}}}`, null]];
    const np = makePara(doc, src, texts);
    out.push(np);
    filled.push(np);
    fields.push(role === 'lead' ? [keyOf('title'), keyOf('text')] : [keyOf(role)]);
    sizes.push(Number(np.getElementsByTagNameNS(NS_A, 'rPr')[0]?.getAttribute('sz') ?? 1800));
  });
  paras.forEach((p) => body.removeChild(p));
  const centered = filled.some((p) => kid(p, 'pPr')?.getAttribute('algn') === 'ctr');
  for (const p of out) {
    if (!filled.includes(p)) {
      body.appendChild(p);
      continue;
    }
    const ppr = kid(p, 'pPr');
    // Texte justifié de la trame : grands blancs avec des textes courts
    if (ppr && ['just', 'dist'].includes(ppr.getAttribute('algn') ?? '')) ppr.setAttribute('algn', centered ? 'ctr' : 'l');
    Array.from(p.getElementsByTagNameNS(NS_A, 'rPr')).forEach((r) => darken(r, roles.some((x) => x === 'cell')));
    body.appendChild(p);
  }
  if (!out.length) body.appendChild(doc.createElementNS(NS_A, 'a:p'));
  return { fields, sizes, keptH, sampleH };
}

/** Titres et valeurs étroits au-dessus d'un texte plus large de la même colonne : élargis (même centre). */
function widen(shapes: [Element, string[]][]) {
  const rects = new Map(shapes.map(([sp]) => [sp, absRect(sp)!]));
  for (const [sp, fields] of shapes) {
    if (!fields.some((f) => ['title', 'value', 'heading'].includes(f))) continue;
    const [x, , w] = rects.get(sp)!;
    const cx = x + w / 2;
    const wider = shapes.map(([o]) => rects.get(o)!).filter((r, i) => shapes[i][0] !== sp && Math.abs(r[0] + r[2] / 2 - cx) < 360000 && r[2] > w / 0.75).map((r) => r[2]);
    if (!wider.length) continue;
    const xf = kid(kid(sp, 'spPr', NS_P), 'xfrm');
    const off = kid(xf, 'off');
    const ext = kid(xf, 'ext');
    if (!off || !ext) continue;
    const old = Number(ext.getAttribute('cx'));
    const now = Math.round((old * Math.max(...wider)) / w);
    ext.setAttribute('cx', String(now));
    off.setAttribute('x', String(Number(off.getAttribute('x')) - Math.floor((now - old) / 2)));
  }
}

/** Polices de la trame → police du thème ; balises inutiles retirées. */
function clean(el: Element) {
  for (const bad of Array.from(el.getElementsByTagName('*')).filter((e) => ['custDataLst', 'extLst'].includes(e.localName))) bad.parentNode?.removeChild(bad);
  for (const f of Array.from(el.getElementsByTagNameNS(NS_A, 'latin'))) {
    if (!(f.getAttribute('typeface') ?? '').startsWith('+')) {
      f.setAttribute('typeface', '+mn-lt');
      ['panose', 'pitchFamily', 'charset'].forEach((k) => f.removeAttribute(k));
    }
  }
  for (const tag of ['ea', 'cs']) for (const f of Array.from(el.getElementsByTagNameNS(NS_A, tag))) f.parentNode?.removeChild(f);
  for (const tag of ['rPr', 'endParaRPr', 'defRPr'])
    for (const r of Array.from(el.getElementsByTagNameNS(NS_A, tag))) {
      ['err', 'dirty', 'altLang', 'kumimoji', 'noProof'].forEach((k) => r.removeAttribute(k));
      r.setAttribute('lang', 'fr-FR');
    }
}

/**
 * Dégroupe les groupes de la diapositive (formes ramenées en coordonnées de la diapositive) : dans un
 * visuel en tableau, chaque fond, trait ou cellule doit pouvoir être retiré ou déplacé seul.
 */
function flatten(tree: Element) {
  for (const g of kids(tree, 'grpSp')) {
    if (isPlaceholder(g)) continue;
    const leaves: [Element, [number, number, number, number] | undefined][] = [];
    const walk = (el: Element) => {
      for (const c of Array.from(el.children)) {
        if (c.localName === 'grpSp') walk(c);
        else if (SHAPES.has(c.localName)) leaves.push([c, absRect(c)]);
      }
    };
    walk(g);
    for (const [leaf, r] of leaves) {
      const xf = kid(spPr(leaf), 'xfrm') ?? kid(leaf, 'xfrm', NS_P);
      if (r && xf) {
        kid(xf, 'off')!.setAttribute('x', String(Math.round(r[0])));
        kid(xf, 'off')!.setAttribute('y', String(Math.round(r[1])));
        kid(xf, 'ext')!.setAttribute('cx', String(Math.round(r[2])));
        kid(xf, 'ext')!.setAttribute('cy', String(Math.round(r[3])));
      }
      tree.insertBefore(leaf, g);
    }
    tree.removeChild(g);
  }
}

/** Regroupe des centres proches (tolérance) ; rend l'indice de groupe (1..n, croissant) de chaque valeur. */
function clusters(values: number[], tol: number): { index: number[]; count: number } {
  const order = values.map((v, i) => [v, i] as const).sort((a, b) => a[0] - b[0]);
  const index = new Array<number>(values.length);
  let n = 0;
  let last = -Infinity;
  for (const [v, i] of order) {
    if (v - last > tol) n++;
    index[i] = n;
    last = v;
  }
  return { index, count: n };
}

/** Lignes et colonnes d'un visuel en tableau, d'après la position des zones ; jetons posés. */
function buildGrid(tree: Element, g: NonNullable<Mapping['grid']>, warnings: string[], pushBox: (sp: Element, roles: Role[], keyOf: (role: Role) => string) => void): VisualGrid | undefined {
  const zones = g.shapes.map((z) => {
    const sp = findShape(tree, z.id);
    const kind = z.paras.find(isGridRole);
    return { z, sp, kind, r: absRect(sp)! };
  });
  const colZ = zones.filter((x) => x.kind === 'head' || x.kind === 'cell');
  const rowZ = zones.filter((x) => x.kind === 'label' || x.kind === 'cell');
  if (!colZ.length || !rowZ.length) {
    warnings.push('Tableau incomplet : il faut des en-têtes ou des cellules (colonnes) et des libellés ou des cellules (lignes).');
    return undefined;
  }
  const cols = clusters(
    colZ.map((x) => x.r[0] + x.r[2] / 2),
    0.35 * Math.min(...colZ.map((x) => x.r[2]))
  );
  const rows = clusters(
    rowZ.map((x) => x.r[1] + x.r[3] / 2),
    0.35 * Math.min(...rowZ.map((x) => x.r[3]))
  );
  const colOf = new Map(colZ.map((x, i) => [x.z.id, cols.index[i]]));
  const rowOf = new Map(rowZ.map((x, i) => [x.z.id, rows.index[i]]));
  const band = (list: typeof zones, of: Map<number, number>, n: number, pos: 0 | 1, size: 2 | 3) =>
    Array.from({ length: n }, (_, k) => {
      const inBand = list.filter((x) => of.get(x.z.id) === k + 1);
      return [Math.min(...inBand.map((x) => x.r[pos])), Math.max(...inBand.map((x) => x.r[pos] + x.r[size]))] as [number, number];
    });
  const seen = new Set<string>();
  for (const x of zones) {
    if (!x.kind) continue;
    const row = x.kind === 'head' || x.kind === 'corner' ? 0 : rowOf.get(x.z.id)!;
    const key = x.kind === 'corner' || x.kind === 'label' ? `${row}.lab` : `${row}.c${colOf.get(x.z.id)}`;
    if (seen.has(key)) warnings.push(`Deux zones à la même place du tableau (${key}) : vérifiez les rôles.`);
    seen.add(key);
    pushBox(x.sp, x.z.paras, () => key);
  }
  for (let c = 1; c <= cols.count; c++) if (!seen.has(`0.c${c}`)) warnings.push(`Colonne ${c} sans en-tête.`);
  if (g.highlight > cols.count) warnings.push('Colonne mise en avant hors du tableau.');
  return {
    rows: rows.count,
    cols: cols.count,
    rowBands: band(rowZ, rowOf, rows.count, 1, 3),
    colBands: band(colZ, colOf, cols.count, 0, 2),
    highlight: g.highlight <= cols.count ? g.highlight : 0,
    label: zones.some((x) => x.kind === 'label'),
  };
}

/** Construit le visuel (groupe XML avec jetons) d'après la correspondance validée par l'admin. */
export async function buildVisual(deck: Deck, index: number, m: Mapping): Promise<BuiltVisual> {
  const doc = parse(await deck.zip.file(deck.paths[index - 1])!.async('string'));
  const tree = doc.getElementsByTagNameNS(NS_P, 'spTree')[0];
  const warnings: string[] = [];
  const boxes: BuiltVisual['visual']['boxes'] = [];

  const topOf = (el: Element) => {
    let t = el;
    while (t.parentElement && t.parentElement !== tree) t = t.parentElement;
    return t;
  };
  const pushBox = (sp: Element, roles: Role[], keyOf: (role: Role) => string) => {
    const r = absRect(sp)!;
    const { fields, sizes, keptH, sampleH } = fillShape(doc, sp, keyOf, roles, r[2]);
    if (!fields.length) return;
    // Place des champs : la forme, ou le texte d'exemple s'il déborde de la forme (fréquent dans les trames),
    // moins les paragraphes gardés
    const h = Math.max(r[3] * 0.3, Math.max(r[3], sampleH) - keptH);
    boxes.push({ fields, w: Math.round(r[2]), h: Math.round(h), sz: Math.max(...sizes), paras: fields.length });
  };

  let grid: VisualGrid | undefined;
  if (m.grid) {
    flatten(tree);
    grid = buildGrid(tree, m.grid, warnings, pushBox);
  }

  m.items.forEach((item, i) => {
    const shapes = item.map((z) => [findShape(tree, z.id), z.paras] as const);
    for (const [sp] of shapes) if (isPlaceholder(topOf(sp))) warnings.push(`Zone ${shapeId(sp)} : espace réservé du masque, il ne fait pas partie du visuel (élément ${i + 1} incomplet).`);
    widen(shapes.map(([sp, roles]) => [sp, roles.flatMap((r) => (r === 'lead' ? ['title'] : [r]))]));
    for (const [sp, roles] of shapes) pushBox(sp, roles, (role) => `${i}.${role}`);
  });

  // Formes retirées (titre, consignes, textes hors visuel), à toute profondeur
  for (const id of m.remove) {
    try {
      const el = findShape(tree, id);
      el.parentNode?.removeChild(el);
    } catch {
      warnings.push(`Zone ${id} à retirer introuvable.`);
    }
  }

  const children = Array.from(tree.children).filter((el) => SHAPES.has(el.localName) && el.namespaceURI === NS_P && el.localName !== 'pic' && el.localName !== 'graphicFrame' && !isPlaceholder(el));
  // Images (pictogrammes en image, photos) : liées à des fichiers de la trame, retirées
  let pics = 0;
  for (const el of children) for (const pic of Array.from(el.getElementsByTagNameNS(NS_P, 'pic'))) {
    pic.parentNode?.removeChild(pic);
    pics++;
  }
  // Formes remplies d'une image : remplissage retiré
  for (const el of children)
    for (const blip of Array.from(el.getElementsByTagNameNS(NS_A, 'blipFill'))) {
      const fill = doc.createElementNS(NS_A, 'a:noFill');
      blip.parentNode?.replaceChild(fill, blip);
      pics++;
    }
  if (pics) warnings.push(`${pics} image${pics > 1 ? 's' : ''} retirée${pics > 1 ? 's' : ''} (pictogrammes ou photos en image) : vérifiez la vignette.`);
  if (!children.length) throw new Error('Aucune forme à garder sur cette diapositive.');

  // Restes de texte d'exemple (hors jetons) : signalés
  for (const el of children)
    for (const t of Array.from(el.getElementsByTagNameNS(NS_A, 't'))) {
      const v = t.textContent ?? '';
      if (!/\{\{/.test(v) && /lorem|ipsum|dolor|votre titre|title here|infographic|sit amet/i.test(v)) warnings.push(`Texte d'exemple restant : « ${v.slice(0, 40)} » (zone à rattacher ou à retirer).`);
    }

  const rects = children.map(visualBox).filter((r): r is [number, number, number, number] => !!r);
  const x0 = Math.min(...rects.map((r) => r[0]));
  const y0 = Math.min(...rects.map((r) => r[1]));
  const x1 = Math.max(...rects.map((r) => r[0] + r[2]));
  const y1 = Math.max(...rects.map((r) => r[1] + r[3]));

  // Identifiants renumérotés (uniques dans la diapositive d'accueil)
  const ids = new Map<string, string>();
  let n = 5000;
  for (const el of children)
    for (const nv of Array.from(el.getElementsByTagNameNS(NS_P, 'cNvPr'))) {
      ids.set(nv.getAttribute('id') ?? '', String(n));
      nv.setAttribute('id', String(n++));
    }
  for (const el of children)
    for (const tag of ['stCxn', 'endCxn'])
      for (const c of Array.from(el.getElementsByTagNameNS(NS_A, tag))) {
        const to = ids.get(c.getAttribute('id') ?? '');
        if (to) c.setAttribute('id', to);
        else c.parentNode?.removeChild(c);
      }

  const out = parse(`<p:grpSp xmlns:a="${NS_A}" xmlns:p="${NS_P}" xmlns:r="${NS_R}"><p:nvGrpSpPr><p:cNvPr id="4999" name="InexIA visuel ${m.id}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${x1 - x0}" cy="${y1 - y0}"/><a:chOff x="${x0}" y="${y0}"/><a:chExt cx="${x1 - x0}" cy="${y1 - y0}"/></a:xfrm></p:grpSpPr></p:grpSp>`);
  const grp = out.documentElement;
  for (const el of children) {
    clean(el);
    grp.appendChild(out.importNode(el, true));
  }
  // Relations de la trame (r:embed, r:link…) : sans objet hors de la diapositive d'origine
  for (const el of Array.from(grp.getElementsByTagName('*'))) for (const a of Array.from(el.attributes)) if (a.namespaceURI === NS_R) el.removeAttributeNode(a);

  const xml = new XMLSerializer().serializeToString(grp);
  const fits = grid ? Object.fromEntries(Object.keys(m.fits).map((k) => [k, [grid.cols]])) : Object.fromEntries(Object.entries(m.fits).filter(([, v]) => v.length));
  return {
    visual: { id: m.id, label: m.label, source: m.source, fits, count: grid ? grid.rows : m.items.length, grow: m.grow, w: x1 - x0, h: y1 - y0, boxes, xml, ...(grid ? { grid } : {}) },
    bbox: { x: x0, y: y0, w: x1 - x0, h: y1 - y0 },
    warnings,
  };
}

/** Vignette : aperçu de la diapositive recadré sur le visuel (PNG, data URL). */
export async function cropThumb(previewUrl: string, bbox: BuiltVisual['bbox'], slide: { cx: number; cy: number }): Promise<string> {
  const img = await new Promise<HTMLImageElement>((ok, ko) => {
    const i = new Image();
    i.onload = () => ok(i);
    i.onerror = () => ko(new Error('aperçu illisible'));
    i.src = previewUrl;
  });
  const k = img.naturalWidth / slide.cx;
  const pad = 0.02 * slide.cx;
  const sx = Math.max(0, (bbox.x - pad) * k);
  const sy = Math.max(0, (bbox.y - pad) * k);
  const sw = Math.min(img.naturalWidth - sx, (bbox.w + 2 * pad) * k);
  const sh = Math.min(img.naturalHeight - sy, (bbox.h + 2 * pad) * k);
  const scale = Math.min(1, 480 / sw);
  const c = document.createElement('canvas');
  c.width = Math.round(sw * scale);
  c.height = Math.round(sh * scale);
  c.getContext('2d')!.drawImage(img, sx, sy, sw, sh, 0, 0, c.width, c.height);
  return c.toDataURL('image/png');
}
