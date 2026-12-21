import JSZip from 'jszip';

/**
 * Fichier joint à un message.
 * - pdf, image : envoyés tels quels au modèle (dataUrl)
 * - text : texte extrait dans le volet (Word, Excel, PowerPoint, texte, CSV…)
 */
export interface Attachment {
  id: string;
  name: string;
  kind: 'pdf' | 'image' | 'text';
  size: number;
  dataUrl?: string;
  text?: string;
  /** Texte tronqué (fichier trop long) */
  truncated?: boolean;
}

/** Limites : au-delà, le fichier est refusé (PDF, image) ou son texte tronqué. */
export const MAX_FILE_BYTES = 15 * 1024 * 1024;
export const MAX_TOTAL_BYTES = 25 * 1024 * 1024;
export const MAX_TEXT_CHARS = 150_000;
export const ACCEPT = '.pdf,.png,.jpg,.jpeg,.gif,.webp,.docx,.pptx,.xlsx,.txt,.md,.csv,.json';

const newId = () => Math.random().toString(36).slice(2, 10);

const readDataUrl = (blob: Blob) =>
  new Promise<string>((resolve, reject) => {
    const r = new FileReader();
    r.onload = () => resolve(String(r.result));
    r.onerror = () => reject(r.error);
    r.readAsDataURL(blob);
  });

/** Image réduite à 2000 px de côté au plus (JPEG), pour alléger l'envoi. */
async function imageDataUrl(file: File): Promise<string> {
  if (file.type === 'image/gif') return readDataUrl(file);
  const bmp = await createImageBitmap(file);
  const scale = Math.min(1, 2000 / Math.max(bmp.width, bmp.height));
  if (scale === 1 && file.size < 3 * 1024 * 1024) {
    bmp.close();
    return readDataUrl(file);
  }
  const canvas = document.createElement('canvas');
  canvas.width = Math.round(bmp.width * scale);
  canvas.height = Math.round(bmp.height * scale);
  canvas.getContext('2d')!.drawImage(bmp, 0, 0, canvas.width, canvas.height);
  bmp.close();
  return canvas.toDataURL('image/jpeg', 0.85);
}

const decode = (s: string) =>
  s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&#(\d+);/g, (_, n) => String.fromCharCode(Number(n))).replace(/&amp;/g, '&');

/** Texte d'un document Word : paragraphes, cellules de tableau séparées par « | ». */
async function docxText(zip: JSZip): Promise<string> {
  const xml = (await zip.file('word/document.xml')?.async('string')) ?? '';
  return decode(
    xml
      .replace(/<w:tab\/>/g, '\t')
      .replace(/<\/w:tc>/g, ' | ')
      .replace(/<\/w:p>/g, '\n')
      .replace(/<\/w:tr>/g, '\n')
      .replace(/<[^>]+>/g, '')
  )
    .replace(/\n \| /g, ' | ')
    .replace(/ \| *\n/g, '\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

/** Texte d'une présentation : diapositive par diapositive, notes comprises. */
async function pptxText(zip: JSZip): Promise<string> {
  const num = (n: string) => Number(n.match(/(\d+)\.xml$/)?.[1] ?? 0);
  const slides = Object.keys(zip.files).filter((n) => /^ppt\/slides\/slide\d+\.xml$/.test(n)).sort((a, b) => num(a) - num(b));
  const out: string[] = [];
  for (const name of slides) {
    const xml = await zip.file(name)!.async('string');
    const text = decode(xml.replace(/<\/a:p>/g, '\n').replace(/<[^>]+>/g, '')).replace(/\n{2,}/g, '\n').trim();
    const notesXml = await zip.file(`ppt/notesSlides/notesSlide${num(name)}.xml`)?.async('string');
    const notes = notesXml ? decode(notesXml.replace(/<\/a:p>/g, '\n').replace(/<[^>]+>/g, '')).replace(/\n{2,}/g, '\n').trim() : '';
    out.push(`--- Diapositive ${num(name)} ---\n${text}${notes ? `\n[Notes] ${notes}` : ''}`);
  }
  return out.join('\n\n');
}

/** Texte d'un classeur : chaque feuille en lignes « a ; b ; c » (500 lignes au plus par feuille). */
async function xlsxText(zip: JSZip): Promise<string> {
  const shared: string[] = [];
  const ss = await zip.file('xl/sharedStrings.xml')?.async('string');
  if (ss) for (const m of ss.matchAll(/<si>([\s\S]*?)<\/si>/g)) shared.push(decode(m[1].replace(/<[^>]+>/g, '')));
  const wb = (await zip.file('xl/workbook.xml')?.async('string')) ?? '';
  const names = [...wb.matchAll(/<sheet [^>]*name="([^"]*)"/g)].map((m) => decode(m[1]));
  const sheets = Object.keys(zip.files)
    .filter((n) => /^xl\/worksheets\/sheet\d+\.xml$/.test(n))
    .sort((a, b) => Number(a.match(/(\d+)\.xml/)![1]) - Number(b.match(/(\d+)\.xml/)![1]));
  const out: string[] = [];
  for (const [i, name] of sheets.entries()) {
    const xml = await zip.file(name)!.async('string');
    const rows: string[] = [];
    for (const r of xml.matchAll(/<row[^>]*>([\s\S]*?)<\/row>/g)) {
      if (rows.length >= 500) break;
      const cells: string[] = [];
      for (const c of r[1].matchAll(/<c ([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
        const attrs = c[1];
        const inner = c[2] ?? '';
        const v = inner.match(/<v>([\s\S]*?)<\/v>/)?.[1];
        const inline = inner.match(/<is>([\s\S]*?)<\/is>/)?.[1];
        let val = '';
        if (/t="s"/.test(attrs) && v !== undefined) val = shared[Number(v)] ?? '';
        else if (inline) val = decode(inline.replace(/<[^>]+>/g, ''));
        else if (v !== undefined) val = decode(v);
        cells.push(val);
      }
      if (cells.some((x) => x.trim())) rows.push(cells.join(' ; '));
    }
    out.push(`--- Feuille « ${names[i] ?? i + 1} » ---\n${rows.join('\n')}`);
  }
  return out.join('\n\n');
}

/** Lit un fichier choisi par l'utilisateur ; erreur explicite si le format n'est pas pris en charge. */
export async function readAttachment(file: File): Promise<Attachment> {
  const ext = file.name.toLowerCase().split('.').pop() ?? '';
  const base = { id: newId(), name: file.name, size: file.size };
  if (file.size > MAX_FILE_BYTES) throw new Error(`« ${file.name} » dépasse ${MAX_FILE_BYTES / 1024 / 1024} Mo`);
  if (ext === 'pdf') return { ...base, kind: 'pdf', dataUrl: await readDataUrl(new Blob([file], { type: 'application/pdf' })) };
  if (['png', 'jpg', 'jpeg', 'gif', 'webp'].includes(ext)) return { ...base, kind: 'image', dataUrl: await imageDataUrl(file) };
  let text: string;
  if (['docx', 'pptx', 'xlsx'].includes(ext)) {
    const zip = await JSZip.loadAsync(file);
    text = ext === 'docx' ? await docxText(zip) : ext === 'pptx' ? await pptxText(zip) : await xlsxText(zip);
  } else if (['txt', 'md', 'csv', 'json'].includes(ext)) text = await file.text();
  else throw new Error(`Format non pris en charge : « ${file.name} » (PDF, images, Word, Excel, PowerPoint, texte)`);
  if (!text.trim()) throw new Error(`« ${file.name} » ne contient pas de texte lisible`);
  const truncated = text.length > MAX_TEXT_CHARS;
  return { ...base, kind: 'text', text: truncated ? `${text.slice(0, MAX_TEXT_CHARS)}\n[… texte tronqué]` : text, truncated };
}

/**
 * Contenu des fichiers joints, gardé en mémoire le temps de la session : le document n'enregistre
 * que leur nom (trop lourds pour ses réglages).
 */
const memory = new Map<string, Attachment>();
export const rememberAttachment = (a: Attachment) => memory.set(a.id, a);
/** Fichier complet s'il est encore en mémoire, sinon undefined (volet rechargé). */
export const recallAttachment = (id: string) => memory.get(id);

export const formatSize = (n: number) => (n < 1024 * 1024 ? `${Math.max(1, Math.round(n / 1024))} Ko` : `${(n / 1024 / 1024).toFixed(1)} Mo`);

/** Version allégée pour l'enregistrement dans le document : nom et taille, sans le contenu. */
export const attachmentStub = (a: Attachment): Attachment => ({ id: a.id, name: a.name, kind: a.kind, size: a.size, truncated: a.truncated });
