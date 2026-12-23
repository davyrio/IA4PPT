import JSZip from 'jszip';
import { parse } from 'yaml';
import { emptySkill, SkillContent } from './types';

/** Skill lu dans un fichier : contenu repris, et ce qui a été laissé de côté. */
export interface ImportedSkill {
  skill: SkillContent;
  /** Scripts et autres fichiers non repris (un Skill n'exécute jamais de code) */
  ignored: string[];
  /** Autres Skills présents dans l'archive, non importés */
  others: string[];
}

const TEXT = /\.(md|txt)$/i;
const MAX_ZIP = 10 * 1024 * 1024;
const MAX_TEXT = 60_000;

/** « presentation-de-bilan » → « Présentation de bilan » n'est pas devinable : tirets retirés, majuscule. */
const readable = (s: string) => {
  const t = s.replace(/[-_]+/g, ' ').trim();
  return t.charAt(0).toUpperCase() + t.slice(1);
};

/** Fichier SKILL.md : en-tête YAML (name, description) puis consignes. */
export function parseSkillMd(raw: string): { name: string; description: string; body: string } {
  const text = raw.replace(/^\uFEFF/, '').replace(/\r\n/g, '\n');
  const m = /^---\n([\s\S]*?)\n---\n?([\s\S]*)$/.exec(text);
  let head: Record<string, unknown> = {};
  if (m) {
    try {
      head = (parse(m[1]) as Record<string, unknown>) ?? {};
    } catch {
      // En-tête non conforme (deux-points dans la description…) : lecture ligne à ligne
      for (const l of m[1].split('\n')) {
        const kv = /^(\w[\w-]*)\s*:\s*(.*)$/.exec(l);
        if (kv) head[kv[1]] = kv[2].replace(/^["']|["']$/g, '');
      }
    }
  }
  const body = (m ? m[2] : text).trim();
  // Le titre de premier niveau est plus lisible que l'identifiant technique
  const h1 = /^#\s+(.+)$/m.exec(body)?.[1].trim();
  return { name: (h1 || readable(String(head.name ?? ''))).slice(0, 80), description: String(head.description ?? '').trim(), body };
}

/** Skill au format standard : archive .zip ou .skill contenant SKILL.md et ses références, ou SKILL.md seul. */
export async function importSkillFile(file: File): Promise<ImportedSkill> {
  if (file.size > MAX_ZIP) throw new Error('Fichier trop volumineux (10 Mo au plus).');
  if (TEXT.test(file.name)) {
    const md = parseSkillMd(await file.text());
    return { skill: { ...emptySkill(), name: md.name || readable(file.name.replace(TEXT, '')), description: md.description, instructions: md.body }, ignored: [], others: [] };
  }
  const zip = await JSZip.loadAsync(file).catch(() => {
    throw new Error('Archive illisible : choisissez un fichier .zip, .skill ou SKILL.md.');
  });
  const files = Object.values(zip.files).filter((f) => !f.dir && !/(^|\/)(__MACOSX|\.git)\//.test(f.name));
  const roots = files.filter((f) => /(^|\/)SKILL\.md$/i.test(f.name)).sort((a, b) => a.name.split('/').length - b.name.split('/').length || a.name.localeCompare(b.name));
  if (!roots.length) throw new Error("Cette archive ne contient pas de fichier SKILL.md.");
  const main = roots[0];
  const root = main.name.slice(0, main.name.length - 'SKILL.md'.length);
  const md = parseSkillMd(await main.async('string'));
  const skill: SkillContent = { ...emptySkill(), name: md.name || readable(root.split('/').filter(Boolean).pop() ?? 'Skill'), description: md.description, instructions: md.body.slice(0, MAX_TEXT) };
  const ignored: string[] = [];
  for (const f of files) {
    if (roots.includes(f)) continue;
    const rel = f.name.startsWith(root) ? f.name.slice(root.length) : f.name;
    if (f.name.startsWith(root) && TEXT.test(f.name)) {
      const text = (await f.async('string')).replace(/\r\n/g, '\n').trim();
      if (text) skill.references.push({ name: rel, text: text.slice(0, MAX_TEXT) });
    } else if (!/plugin\.json$/.test(rel)) ignored.push(rel);
  }
  return { skill, ignored, others: roots.slice(1).map((f) => f.name) };
}
