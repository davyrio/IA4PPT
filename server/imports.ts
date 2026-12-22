import fs from 'node:fs';
import path from 'node:path';
import crypto from 'node:crypto';
import { spawn } from 'node:child_process';
import { DATA_DIR } from './store.ts';

/**
 * PPTX importés dans l'administration, pour en tirer de nouveaux visuels :
 * server-data/library/imports/<id>/source.pptx, meta.json et slides/sNNN.png (aperçus).
 * Les aperçus sont rendus par PowerPoint (automatisation, poste Windows) ; ailleurs, l'import
 * reste possible sans aperçus.
 */
const ROOT = path.join(DATA_DIR, 'library', 'imports');
const SCRIPT = path.resolve(process.cwd(), 'server', 'render-slides.ps1');

export interface ImportMeta {
  id: string;
  name: string;
  uploadedAt: string;
  size: number;
  status: 'rendering' | 'ready' | 'no-preview' | 'error';
  total?: number;
  rendered: number;
  error?: string;
}

const dir = (id: string) => path.join(ROOT, id);
const validId = (id: string) => /^[a-f0-9]{12}$/.test(id);
const metaFile = (id: string) => path.join(dir(id), 'meta.json');
const writeMeta = (m: ImportMeta) => fs.writeFileSync(metaFile(m.id), JSON.stringify(m, null, 2));

export function readImport(id: string): ImportMeta | undefined {
  if (!validId(id)) return undefined;
  try {
    return JSON.parse(fs.readFileSync(metaFile(id), 'utf8')) as ImportMeta;
  } catch {
    return undefined;
  }
}

export function listImports(): ImportMeta[] {
  if (!fs.existsSync(ROOT)) return [];
  return fs
    .readdirSync(ROOT)
    .map((id) => readImport(id))
    .filter((m): m is ImportMeta => !!m)
    .sort((a, b) => b.uploadedAt.localeCompare(a.uploadedAt));
}

export const importSource = (id: string) => (validId(id) ? path.join(dir(id), 'source.pptx') : undefined);

export function slidePreview(id: string, n: number): string | undefined {
  if (!validId(id) || !Number.isInteger(n) || n < 1) return undefined;
  const f = path.join(dir(id), 'slides', `s${String(n).padStart(3, '0')}.png`);
  return fs.existsSync(f) ? f : undefined;
}

export function removeImport(id: string) {
  if (validId(id)) fs.rmSync(dir(id), { recursive: true, force: true });
}

/** Enregistre un PPTX et lance le rendu des aperçus en arrière-plan. */
export function createImport(name: string, data: Buffer): ImportMeta {
  if (data.subarray(0, 2).toString() !== 'PK') throw new Error("Ce fichier n'est pas un PPTX.");
  const id = crypto.randomBytes(6).toString('hex');
  fs.mkdirSync(path.join(dir(id), 'slides'), { recursive: true });
  fs.writeFileSync(path.join(dir(id), 'source.pptx'), data);
  const meta: ImportMeta = { id, name: path.basename(name).replace(/[^\w .()'-]/g, '_') || 'import.pptx', uploadedAt: new Date().toISOString(), size: data.length, status: 'rendering', rendered: 0 };
  writeMeta(meta);
  render(meta);
  return meta;
}

function render(meta: ImportMeta) {
  if (process.platform !== 'win32' || !fs.existsSync(SCRIPT)) {
    writeMeta({ ...meta, status: 'no-preview' });
    return;
  }
  const child = spawn('powershell.exe', ['-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', SCRIPT, path.join(dir(meta.id), 'source.pptx'), path.join(dir(meta.id), 'slides'), '960'], { windowsHide: true });
  let err = '';
  child.stdout.on('data', (b: Buffer) => {
    for (const line of b.toString().split(/\r?\n/)) {
      const total = /^total (\d+)/.exec(line);
      const done = /^done (\d+)/.exec(line);
      if (total) meta.total = Number(total[1]);
      if (done) meta.rendered = Number(done[1]);
    }
    writeMeta(meta);
  });
  child.stderr.on('data', (b: Buffer) => (err += b.toString()));
  child.on('close', (code) => {
    writeMeta({ ...meta, status: code === 0 ? 'ready' : 'error', error: code === 0 ? undefined : err.trim().split(/\r?\n/).slice(0, 3).join(' ') || `PowerPoint a échoué (${code})` });
  });
  child.on('error', (e) => writeMeta({ ...meta, status: 'no-preview', error: e.message }));
}
