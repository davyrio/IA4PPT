import type { SkillDef, SkillInput, SkillSummary } from './types';

/** Skills proposés par le serveur, côté volet. */

async function api<T>(path: string): Promise<T> {
  const res = await fetch(`${import.meta.env.BASE_URL}api/skills${path}`, { cache: 'no-store' });
  const body = await res.json().catch(() => ({}));
  if (!res.ok) throw new Error((body as { error?: string }).error || `Erreur ${res.status}`);
  return body as T;
}

export const fetchSkills = () => api<{ skills: SkillSummary[] }>('').then((r) => r.skills);
export const fetchSkill = (id: string, code?: string) => api<{ skill: SkillDef }>(`/${encodeURIComponent(id)}${code ? `?code=${encodeURIComponent(code)}` : ''}`).then((r) => r.skill);
/** Brouillon portant ce code d'essai (« essai-ab12cd », donné par l'administration) */
export const fetchTrial = (code: string) => api<{ skill: SkillSummary }>(`/essai/${encodeURIComponent(code)}`).then((r) => r.skill);
export const TRIAL = /^essai-[\w-]{4,}$/i;

const plain = (s: string) =>
  s
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase();

/** Recherche sans accents, tous les mots présents ; le nom passe avant la description. */
export function searchSkills(skills: SkillSummary[], q: string): SkillSummary[] {
  const words = plain(q).split(/[\s-]+/).filter(Boolean);
  if (!words.length) return skills;
  const score = (s: SkillSummary) => (words.every((w) => plain(s.name).includes(w)) ? 2 : words.every((w) => plain(`${s.name} ${s.description}`).includes(w)) ? 1 : 0);
  return skills
    .map((s) => ({ s, n: score(s) }))
    .filter((x) => x.n)
    .sort((a, b) => b.n - a.n)
    .map((x) => x.s);
}

/** Fichiers attendus et ceux déjà joints : un même fichier ne sert qu'à une attente. */
export function matchInputs(inputs: SkillInput[], files: string[]): { input: SkillInput; file?: string }[] {
  const left = [...files];
  const exts = (i: SkillInput) => i.accept.toLowerCase().split(/[\s,;]+/).map((x) => x.replace(/^\./, '')).filter(Boolean);
  // Les attentes les plus précises choisissent d'abord
  const order = inputs.filter((i) => i.kind === 'file').sort((a, b) => (exts(a).length || 99) - (exts(b).length || 99));
  const got = new Map<string, string>();
  for (const i of order) {
    const e = exts(i);
    const ok = left.filter((f) => !e.length || e.includes(f.toLowerCase().split('.').pop() ?? ''));
    // Nom de fichier proche du libellé préféré quand plusieurs conviennent
    const words = plain(i.label).split(/\W+/).filter((w) => w.length > 3);
    const best = ok.sort((a, b) => words.filter((w) => plain(b).includes(w)).length - words.filter((w) => plain(a).includes(w)).length)[0];
    if (best) {
      got.set(i.id, best);
      left.splice(left.indexOf(best), 1);
    }
  }
  return inputs.map((input) => ({ input, file: got.get(input.id) }));
}
