import JSZip from 'jszip';

/** 1 point = 12 700 EMU ; 1 cm = 360 000 EMU */
export const EMU_PER_POINT = 12700;
export const EMU_PER_CM = 360000;

export interface Box {
  x: number; // EMU
  y: number;
  w: number;
  h: number;
}

export interface OoxmlPlaceholder {
  idx: number;
  /** Type OOXML (title, ctrTitle, subTitle, body, obj, pic, tbl, chart, dt, ftr, sldNum…) */
  type: string;
  name: string;
  box?: Box;
  /** true si la position vient du masque (la disposition ne la redéfinit pas) */
  inherited: boolean;
  sampleText: string;
}

export interface OoxmlDecoration {
  kind: 'sp' | 'pic' | 'grpSp' | 'cxnSp' | 'graphicFrame';
  name: string;
  box?: Box;
  /** Remplissage uni : « #RRGGBB » ou « scheme:accent1 » */
  fill?: string;
  text: string;
}

export interface OoxmlLayout {
  /** Position dans le masque (ordre de sldLayoutIdLst) */
  index: number;
  file: string;
  name: string;
  /** Type OOXML de la disposition (title, obj, secHead, titleOnly, blank, cust…) */
  type: string;
  placeholders: OoxmlPlaceholder[];
  decorations: OoxmlDecoration[];
  /** Fond propre à la disposition : « #RRGGBB » ou « scheme:… » */
  background?: string;
}

export interface OoxmlMaster {
  index: number;
  file: string;
  name: string;
  layouts: OoxmlLayout[];
  theme?: OoxmlTheme;
  /** Correspondance des couleurs logiques (bg1, tx1, bg2, tx2…) vers celles du thème (lt1, dk1…) */
  clrMap: Record<string, string>;
}

export interface OoxmlTheme {
  name: string;
  colors: Record<string, string>;
  headingFont: string;
  bodyFont: string;
}

export interface OoxmlPackage {
  /** Empreinte SHA-256 des dispositions et du thème : change si le masque change */
  fingerprint: string;
  slideSize: { cx: number; cy: number };
  masters: OoxmlMaster[];
  slideCount: number;
}

// ---------- utilitaires XML ----------

const parse = (xml: string) => new DOMParser().parseFromString(xml, 'application/xml');

/** Enfants directs ayant ce nom local. */
function kids(el: Element | Document, local: string): Element[] {
  const out: Element[] = [];
  const children = (el as Element).children ?? (el as Document).documentElement?.children;
  if (!children) return out;
  for (const c of Array.from(children)) if (c.localName === local) out.push(c);
  return out;
}

/** Premier descendant suivant un chemin de noms locaux (enfants directs). */
function path(el: Element | undefined | null, ...locals: string[]): Element | undefined {
  let cur: Element | undefined | null = el;
  for (const l of locals) {
    if (!cur) return undefined;
    cur = kids(cur, l)[0];
  }
  return cur ?? undefined;
}

/** Premier descendant (à n'importe quelle profondeur) ayant ce nom local. */
function find(el: Element | Document, local: string): Element | undefined {
  const all = (el as Element).getElementsByTagName('*');
  for (const e of Array.from(all)) if (e.localName === local) return e;
  return undefined;
}

function relTarget(relsXml: string | undefined, rId: string, baseDir: string): string | undefined {
  if (!relsXml) return undefined;
  const doc = parse(relsXml);
  for (const r of Array.from(doc.getElementsByTagName('*'))) {
    if (r.localName === 'Relationship' && r.getAttribute('Id') === rId) {
      return resolvePath(baseDir, r.getAttribute('Target') ?? '');
    }
  }
  return undefined;
}

function relsByType(relsXml: string | undefined, typeSuffix: string, baseDir: string): string[] {
  if (!relsXml) return [];
  const doc = parse(relsXml);
  return Array.from(doc.getElementsByTagName('*'))
    .filter((r) => r.localName === 'Relationship' && (r.getAttribute('Type') ?? '').endsWith(typeSuffix))
    .map((r) => resolvePath(baseDir, r.getAttribute('Target') ?? ''));
}

function resolvePath(baseDir: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  const parts = (baseDir ? baseDir.split('/') : []).concat(target.split('/'));
  const out: string[] = [];
  for (const p of parts) {
    if (p === '..') out.pop();
    else if (p && p !== '.') out.push(p);
  }
  return out.join('/');
}

const dirOf = (file: string) => file.split('/').slice(0, -1).join('/');
const relsOf = (file: string) => `${dirOf(file)}/_rels/${file.split('/').pop()}.rels`;

function readBox(spPr: Element | undefined): Box | undefined {
  const xfrm = path(spPr, 'xfrm');
  const off = path(xfrm, 'off');
  const ext = path(xfrm, 'ext');
  if (!off || !ext) return undefined;
  return {
    x: Number(off.getAttribute('x')),
    y: Number(off.getAttribute('y')),
    w: Number(ext.getAttribute('cx')),
    h: Number(ext.getAttribute('cy')),
  };
}

/** Couleur d'un remplissage uni (srgbClr ou schemeClr). */
function readSolidFill(container: Element | undefined): string | undefined {
  const solid = path(container, 'solidFill');
  const c = solid?.children[0];
  if (!c) return undefined;
  if (c.localName === 'srgbClr') return `#${(c.getAttribute('val') ?? '').toUpperCase()}`;
  if (c.localName === 'schemeClr') return `scheme:${c.getAttribute('val')}`;
  if (c.localName === 'sysClr') return `#${(c.getAttribute('lastClr') ?? '').toUpperCase()}`;
  return undefined;
}

function shapeText(el: Element): string {
  return Array.from(el.getElementsByTagName('*'))
    .filter((e) => e.localName === 't')
    .map((e) => e.textContent ?? '')
    .join(' ')
    .trim()
    .slice(0, 80);
}

interface RawShape {
  kind: OoxmlDecoration['kind'];
  name: string;
  box?: Box;
  fill?: string;
  ph?: { type: string; idx: number };
  text: string;
}

function readShapes(doc: Document): RawShape[] {
  const spTree = find(doc, 'spTree');
  if (!spTree) return [];
  const out: RawShape[] = [];
  for (const el of Array.from(spTree.children)) {
    const kind = el.localName as RawShape['kind'];
    if (!['sp', 'pic', 'grpSp', 'cxnSp', 'graphicFrame'].includes(kind)) continue;
    const nv = Array.from(el.children).find((c) => c.localName.startsWith('nv'));
    const cNvPr = nv ? path(nv, 'cNvPr') : undefined;
    const ph = nv ? path(nv, 'nvPr', 'ph') : undefined;
    const spPr = kids(el, kind === 'grpSp' ? 'grpSpPr' : 'spPr')[0];
    // graphicFrame porte son <p:xfrm> directement, les autres formes dans spPr/grpSpPr
    const box = kind === 'graphicFrame' ? readBox(el) : readBox(spPr);
    out.push({
      kind,
      name: cNvPr?.getAttribute('name') ?? '',
      box,
      fill: kind === 'sp' ? readSolidFill(spPr) : undefined,
      ph: ph ? { type: ph.getAttribute('type') ?? 'obj', idx: Number(ph.getAttribute('idx') ?? 0) } : undefined,
      text: shapeText(el),
    });
  }
  return out;
}

// Types de zones équivalents pour l'héritage de position depuis le masque
const MASTER_TYPE: Record<string, string> = {
  ctrTitle: 'title', title: 'title', subTitle: 'body', body: 'body', obj: 'body', pic: 'body',
  tbl: 'body', chart: 'body', dgm: 'body', media: 'body', clipArt: 'body',
  dt: 'dt', ftr: 'ftr', sldNum: 'sldNum',
};

function readTheme(xml: string): OoxmlTheme {
  const doc = parse(xml);
  const scheme = find(doc, 'clrScheme');
  const colors: Record<string, string> = {};
  if (scheme) {
    for (const c of Array.from(scheme.children)) {
      const v = c.children[0];
      colors[c.localName] = v?.getAttribute('lastClr') ?? v?.getAttribute('val') ?? '';
    }
  }
  const major = find(doc, 'majorFont');
  const minor = find(doc, 'minorFont');
  return {
    name: scheme?.getAttribute('name') ?? '',
    colors,
    headingFont: (major && path(major, 'latin')?.getAttribute('typeface')) || '',
    bodyFont: (minor && path(minor, 'latin')?.getAttribute('typeface')) || '',
  };
}

/** Lit la structure (masques, dispositions, zones, thème) d'un fichier .pptx/.potx. */
export async function readPackage(bytes: Uint8Array | ArrayBuffer): Promise<OoxmlPackage> {
  const zip = await JSZip.loadAsync(bytes);
  const text = async (p: string) => zip.file(p)?.async('string');

  const presXml = await text('ppt/presentation.xml');
  if (!presXml) throw new Error('ppt/presentation.xml introuvable');
  const pres = parse(presXml);
  const sz = find(pres, 'sldSz');
  const presRels = await text('ppt/_rels/presentation.xml.rels');

  const masters: OoxmlMaster[] = [];
  const hashParts: string[] = [];
  const masterIds = find(pres, 'sldMasterIdLst');
  const masterRefs = masterIds ? kids(masterIds, 'sldMasterId') : [];

  for (let mi = 0; mi < masterRefs.length; mi++) {
    const rId = masterRefs[mi].getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id')
      ?? masterRefs[mi].getAttribute('r:id') ?? '';
    const masterFile = relTarget(presRels, rId, 'ppt');
    if (!masterFile) continue;
    const masterDoc = parse((await text(masterFile)) ?? '');
    const masterRels = await text(relsOf(masterFile));

    // Positions des zones du masque, pour l'héritage
    const masterShapes = readShapes(masterDoc);
    const masterBoxByType: Record<string, Box | undefined> = {};
    for (const s of masterShapes) if (s.ph && s.box) masterBoxByType[s.ph.type] ??= s.box;

    const themeFile = relsByType(masterRels, '/theme', dirOf(masterFile))[0];
    const themeXml = themeFile ? await text(themeFile) : undefined;
    hashParts.push(themeXml ?? '');

    const layouts: OoxmlLayout[] = [];
    const layoutList = find(masterDoc, 'sldLayoutIdLst');
    const layoutRefs = layoutList ? kids(layoutList, 'sldLayoutId') : [];
    for (let li = 0; li < layoutRefs.length; li++) {
      const lrId = layoutRefs[li].getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id')
        ?? layoutRefs[li].getAttribute('r:id') ?? '';
      const layoutFile = relTarget(masterRels, lrId, dirOf(masterFile));
      if (!layoutFile) continue;
      const layoutDoc = parse((await text(layoutFile)) ?? '');
      const cSld = find(layoutDoc, 'cSld');
      const shapes = readShapes(layoutDoc);

      layouts.push({
        index: li,
        file: layoutFile,
        name: cSld?.getAttribute('name') ?? '',
        type: layoutDoc.documentElement.getAttribute('type') ?? 'cust',
        placeholders: shapes
          .filter((s) => s.ph)
          .map((s) => {
            const inheritedBox = masterBoxByType[MASTER_TYPE[s.ph!.type] ?? s.ph!.type];
            return {
              idx: s.ph!.idx,
              type: s.ph!.type,
              name: s.name,
              box: s.box ?? inheritedBox,
              inherited: !s.box,
              sampleText: s.text,
            };
          }),
        decorations: shapes.filter((s) => !s.ph).map((s) => ({ kind: s.kind, name: s.name, box: s.box, fill: s.fill, text: s.text })),
        background: readBackground(layoutDoc),
      });
      hashParts.push(await text(layoutFile) ?? '');
    }

    masters.push({
      index: mi,
      file: masterFile,
      name: find(masterDoc, 'cSld')?.getAttribute('name') ?? '',
      layouts,
      theme: themeXml ? readTheme(themeXml) : undefined,
      clrMap: readClrMap(masterDoc),
    });
  }

  const slideIds = find(pres, 'sldIdLst');
  return {
    fingerprint: await sha256(hashParts.join('\u0000')),
    slideSize: { cx: Number(sz?.getAttribute('cx') ?? 0), cy: Number(sz?.getAttribute('cy') ?? 0) },
    masters,
    slideCount: slideIds ? kids(slideIds, 'sldId').length : 0,
  };
}

function readBackground(doc: Document): string | undefined {
  const bg = find(doc, 'bg');
  if (!bg) return undefined;
  const bgPr = path(bg, 'bgPr');
  if (bgPr) return readSolidFill(bgPr);
  const ref = path(bg, 'bgRef');
  const c = ref?.children[0];
  if (c?.localName === 'schemeClr') return `scheme:${c.getAttribute('val')}`;
  if (c?.localName === 'srgbClr') return `#${c.getAttribute('val')}`;
  return undefined;
}

async function sha256(text: string): Promise<string> {
  const data = new TextEncoder().encode(text);
  const digest = await crypto.subtle.digest('SHA-256', data);
  return Array.from(new Uint8Array(digest), (b) => b.toString(16).padStart(2, '0')).join('').slice(0, 32);
}

function readClrMap(doc: Document): Record<string, string> {
  const el = find(doc, 'clrMap');
  const out: Record<string, string> = { bg1: 'lt1', tx1: 'dk1', bg2: 'lt2', tx2: 'dk2' };
  if (el) for (const a of Array.from(el.attributes)) out[a.localName] = a.value;
  return out;
}
