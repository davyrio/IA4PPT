import { useEffect, useMemo, useState } from 'react';
import { useStore } from '../state/store';
import { fetchTrial, searchSkills, TRIAL } from '../skills/client';
import type { SkillSummary } from '../skills/types';

/** Skills correspondant à la recherche ; un code d'essai (« essai-… ») donne accès au brouillon. */
export function useSkillSearch(query: string | null) {
  const { skills, refreshSkills } = useStore();
  const [trial, setTrial] = useState<{ code: string; skill?: SkillSummary; error?: string } | null>(null);
  const open = query !== null;
  // Le code peut être suivi de la demande : « /essai-ab12cd prépare le point d'août »
  const first = query?.trim().split(/\s/)[0] ?? '';
  const code = TRIAL.test(first) ? first.toLowerCase() : undefined;
  useEffect(() => {
    if (open) void refreshSkills();
  }, [open, refreshSkills]);
  useEffect(() => {
    if (!code) return setTrial(null);
    let live = true;
    const t = window.setTimeout(() => {
      fetchTrial(code).then(
        (skill) => live && setTrial({ code, skill }),
        (e) => live && setTrial({ code, error: e instanceof Error ? e.message : String(e) })
      );
    }, 250);
    return () => {
      live = false;
      window.clearTimeout(t);
    };
  }, [code]);
  const list = useMemo(() => (code ? (trial?.code === code && trial.skill ? [trial.skill] : []) : searchSkills(skills ?? [], query ?? '')), [code, trial, skills, query]);
  const empty = code
    ? trial?.error ?? "Recherche du code d'essai…"
    : skills === undefined
      ? 'Lecture des Skills…'
      : skills === null
        ? 'Serveur InexIA injoignable.'
        : skills.length
          ? 'Aucun Skill ne correspond.'
          : "Aucun Skill publié pour l'instant.";
  return { list, empty };
}
