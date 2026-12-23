import fs from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { DATA_DIR } from './store.ts';
import { importSource, listImports, readImport } from './imports.ts';

/**
 * Masque In Extenso du serveur : une présentation d'une diapositive vide, qui embarque le masque et
 * toutes ses dispositions. Le volet l'insère dans un document d'un autre masque pour y faire entrer
 * la charte. Tiré d'un PPTX importé dans l'administration ; aucun contenu de ce fichier n'est gardé.
 */
const FILE = path.join(DATA_DIR, 'library', 'charte.pptx');
const INFO = path.join(DATA_DIR, 'library', 'charte.json');
const BRAND = ['EF483E', 'F58220', 'FFCB05', '8981B5', 'E33E80', '00AADB', '6BB989'];

const EMPTY = (attrs: string) =>
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<p:sld ${attrs}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;
const NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG = 'http://schemas.openxmlformats.org/package/2006';
const CT = 'application/vnd.openxmlformats-officedocument.presentationml';

const resolve = (from: string, target: string) => (target.startsWith('/') ? target.slice(1) : path.posix.normalize(path.posix.join(path.posix.dirname(from), target)));
const relsOf = (f: string) => path.posix.join(path.posix.dirname(f), '_rels', `${path.posix.basename(f)}.rels`);

/** Masque seul d'un PPTX ; erreur lisible si ce n'est pas celui de la charte. */
export async function extractCharter(data: Buffer): Promise<Buffer> {
  const src = await JSZip.loadAsync(data);
  const read = async (f: string) => (await src.file(f)?.async('string')) ?? '';
  const targets = async (f: string) =>
    [...(await read(relsOf(f))).matchAll(/<Relationship\b[^>]*>/g)]
      .map(([r]) => ({ type: /\bType="([^"]*)"/.exec(r)?.[1] ?? '', target: /\bTarget="([^"]*)"/.exec(r)?.[1] ?? '', external: /TargetMode="External"/.test(r) }))
      .filter((r) => !r.external && r.target)
      .map((r) => ({ ...r, file: resolve(f, r.target) }));

  // Le masque aux couleurs d'In Extenso qui a le plus de dispositions
  let best: { file: string; layouts: string[] } | undefined;
  for (const m of (await targets('ppt/presentation.xml')).filter((r) => r.type.endsWith('/slideMaster'))) {
    const rels = await targets(m.file);
    const theme = (await read(rels.find((r) => r.type.endsWith('/theme'))?.file ?? '')).toUpperCase();
    const layouts = rels.filter((r) => r.type.endsWith('/slideLayout')).map((r) => r.file);
    if (BRAND.filter((c) => theme.includes(`"${c}"`)).length >= 4 && layouts.length > (best?.layouts.length ?? 0)) best = { file: m.file, layouts };
  }
  if (!best) throw new Error("Ce fichier n'utilise pas le masque In Extenso (couleurs du thème).");

  // Masque, dispositions, thème et leurs images
  const keep = new Set<string>();
  const walk = async (f: string) => {
    if (keep.has(f) || !src.file(f)) return;
    keep.add(f);
    for (const r of await targets(f)) if (!/\/(slide|notesSlide|notesMaster|customXml|tags)$/.test(r.type)) await walk(r.file);
  };
  await walk(best.file);

  const out = new JSZip();
  for (const f of keep) {
    out.file(f, await src.file(f)!.async('nodebuffer'));
    const rels = await read(relsOf(f));
    if (rels) out.file(relsOf(f), rels.replace(/<Relationship\b[^>]*\/(tags|customXml)"[^>]*\/>/g, ''));
  }
  for (const f of [...keep].filter((x) => x.endsWith('.xml'))) {
    const x = await out.file(f)!.async('string');
    if (/<p:custDataLst>/.test(x)) out.file(f, x.replace(/<p:custDataLst>[\s\S]*?<\/p:custDataLst>/g, ''));
  }

  const types = await read('[Content_Types].xml');
  const overrides = [...types.matchAll(/<Override\b[^>]*PartName="\/([^"]+)"[^>]*\/>/g)].filter((m) => keep.has(m[1])).map((m) => m[0]);
  const defaults = [...types.matchAll(/<Default\b[^>]*\/>/g)].map((m) => m[0]);
  const pres = await read('ppt/presentation.xml');
  const size = /<p:sldSz\b[^>]*\/>/.exec(pres)?.[0] ?? '<p:sldSz cx="12192000" cy="6858000"/>';
  const notes = /<p:notesSz\b[^>]*\/>/.exec(pres)?.[0] ?? '<p:notesSz cx="6858000" cy="9144000"/>';
  const text = /<p:defaultTextStyle>[\s\S]*?<\/p:defaultTextStyle>/.exec(pres)?.[0] ?? '';
  const head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
  out.file('[Content_Types].xml', `${head}<Types xmlns="${PKG}/content-types">${defaults.join('')}${overrides.join('')}<Override PartName="/ppt/presentation.xml" ContentType="${CT}.presentation.main+xml"/><Override PartName="/ppt/slides/slide1.xml" ContentType="${CT}.slide+xml"/></Types>`);
  out.file('_rels/.rels', `${head}<Relationships xmlns="${PKG}/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="ppt/presentation.xml"/></Relationships>`);
  const themeFile = (await targets(best.file)).find((r) => r.type.endsWith('/theme'))!.file;
  out.file('ppt/_rels/presentation.xml.rels', `${head}<Relationships xmlns="${PKG}/relationships"><Relationship Id="rId1" Type="${REL}/slideMaster" Target="/${best.file}"/><Relationship Id="rId2" Type="${REL}/slide" Target="slides/slide1.xml"/><Relationship Id="rId3" Type="${REL}/theme" Target="/${themeFile}"/></Relationships>`);
  // Identifiant du masque : au-dessus de ceux de ses dispositions, qui partagent la même numérotation
  const ids = [...(await read(best.file)).matchAll(/<p:sldLayoutId\b[^>]*\sid="(\d+)"/g)].map((m) => Number(m[1]));
  const masterId = Math.max(2147483648, ...ids) + 1;
  out.file('ppt/presentation.xml', `${head}<p:presentation ${NS}><p:sldMasterIdLst><p:sldMasterId id="${masterId}" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst>${size}${notes}${text}</p:presentation>`);
  out.file('ppt/slides/slide1.xml', EMPTY(NS));
  out.file('ppt/slides/_rels/slide1.xml.rels', `${head}<Relationships xmlns="${PKG}/relationships"><Relationship Id="rId1" Type="${REL}/slideLayout" Target="/${best.layouts[0]}"/></Relationships>`);
  return out.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}

export async function setCharter(importId: string) {
  const f = importSource(importId);
  if (!f || !fs.existsSync(f)) throw new Error('Import introuvable');
  const data = await extractCharter(fs.readFileSync(f));
  fs.writeFileSync(FILE, data);
  fs.writeFileSync(INFO, JSON.stringify({ importId, name: readImport(importId)?.name ?? '', at: new Date().toISOString() }));
  return charterInfo();
}

export function charterInfo(): { importId: string; name: string; at: string } | null {
  try {
    return fs.existsSync(FILE) ? JSON.parse(fs.readFileSync(INFO, 'utf8')) : null;
  } catch {
    return { importId: '', name: '', at: '' };
  }
}

/** Masque du serveur ; au premier besoin, tiré du plus récent import qui le contient. */
export async function charterFile(): Promise<Buffer | undefined> {
  if (fs.existsSync(FILE)) return fs.readFileSync(FILE);
  for (const m of listImports()) {
    try {
      await setCharter(m.id);
      return fs.readFileSync(FILE);
    } catch {
      // autre masque : import suivant
    }
  }
  return undefined;
}
