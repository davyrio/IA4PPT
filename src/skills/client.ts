import { sessionId } from '../connectors/client';
import { currentApp } from '../apps/current';
import type { SkillDef, SkillInput, SkillSummary } from './types';

/** Skills proposés par le serveur, côté volet. */

/** `denied` : Skill retiré ou non ouvert à l'utilisateur ; sinon, serveur momentanément en défaut. */
export class SkillAccessError extends Error {
  denied: boolean;
  constructor(message: string, denied: boolean) {
    super(message);
    this.denied = denied;
  }
}

async function api<T>(path: string): Promise<T> {
  const res = await fetch(`${import.meta.env.BASE_URL}api/skills${path}`, { cache: 'no-store', headers: { 'X-Inexia-Session': sessionId(), 'X-Inexia-App': currentApp } });
  const body = await res.json().catch(() => ({}));
  if (!res.ok) throw new SkillAccessError((body as { error?: string }).error || `Erreur ${res.status}`, res.status === 403 || res.status === 404);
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

export type SlashStart = { code: string; rest: string } | { skill: SkillSummary; rest: string } | { unknown: string };

/** Message commençant par « / » : code d'essai ou nom complet d'un Skill, suivi de la demande. */
export function parseSlash(text: string, skills: SkillSummary[]): SlashStart | null {
  const t = text.trim();
  if (!/^\/\S/.test(t)) return null;
  const [, first, after] = t.slice(1).match(/^(\S+)([\s\S]*)$/)!;
  const code = first.replace(/[:,;.]+$/, '');
  if (TRIAL.test(code)) return { code: code.toLowerCase(), rest: after.replace(/^[\s:,;.]+/, '').trimEnd() };
  // Le nom le plus long d'abord : « Suivi des coûts » ne masque pas « Suivi des coûts mensuels »
  const body = t.slice(1);
  for (const s of [...skills].sort((a, b) => b.name.length - a.name.length)) {
    const n = s.name.trim().length;
    if (n && plain(body.slice(0, n)) === plain(s.name.trim()) && !/[\p{L}\p{N}]/u.test(body[n] ?? '')) return { skill: s, rest: body.slice(n).replace(/^[\s:,;.]+/, '') };
  }
  return { unknown: first };
}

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
