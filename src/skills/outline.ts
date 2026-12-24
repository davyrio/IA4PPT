import type { PlanDoc, PlanSection, PlanSlide } from '../planner/plan';
import type { Pattern, PatternId } from '../planner/catalog';
import { newId } from '../state/conversation';
import type { SkillOutline, SkillSlide } from './types';

/**
 * Trame d'un Skill : l'IA remplit et choisit les diapositives facultatives, le code garantit la
 * présence, l'ordre, les titres et les modèles de celles qui sont obligatoires.
 */

export const hasOutline = (o?: SkillOutline) => !!o?.sections.some((s) => s.slides.length);

/** Titre à compléter par l'IA (« Bilan {année} », « […] ») : seulement un modèle, pas un texte imposé. */
const open = (t: string) => !t.trim() || /[{[…]|\.\.\./.test(t);

export function outlinePrompt(o: SkillOutline): string {
  const lines = o.sections.map((s) => {
    const head = `Partie « ${s.title} » (divider : ${s.divider})`;
    const slides = s.slides.map(
      (x) =>
        `- trame "${x.id}" : « ${x.title} », modèle ${x.pattern}, ${x.required ? 'OBLIGATOIRE' : `facultative${x.condition ? `, à garder si : ${x.condition}` : ''}`}${x.message ? `\n  message imposé : ${x.message}` : ''}${x.content ? `\n  attendu : ${x.content}` : ''}${x.data ? '\n  données posées par l\'application : laisse « content » vide, et tire le message de ces chiffres sans en ajouter' : ''}`
    );
    return [head, ...slides].join('\n');
  });
  return `

TRAME OBLIGATOIRE du Skill. Reprends ces parties et ces diapositives dans cet ordre, avec leur identifiant dans « trame » :
${lines.join('\n')}

- « trame » : l'identifiant donné ci-dessus ; chaîne vide pour une diapositive hors trame.
- Une diapositive obligatoire est toujours présente ; s'il manque des données, écris « [à compléter : …] » dans « content ».
- Une diapositive facultative dont la condition n'est pas remplie est omise, et citée dans « notes » avec la raison.
- Les titres et les parties de la trame sont repris tels quels ; ce qui est entre accolades est à remplacer par la vraie valeur.
- ${o.extra ? "Tu peux ajouter une diapositive hors trame seulement si l'utilisateur la demande, ou si une information importante n'a aucune place." : "N'ajoute aucune diapositive hors trame."}`;
}

/** Diapositive de la trame absente du plan rédigé. */
const placeholder = (x: SkillSlide, pattern: PatternId): PlanSlide => ({
  id: newId(),
  title: open(x.title) ? x.title.replace(/[{}]/g, '') || 'À compléter' : x.title,
  message: x.message || '[à compléter : message à retenir]',
  pattern,
  content: x.data && !/\[à compléter/.test(x.content) ? x.content : [x.content, '[à compléter : données non fournies]'].filter(Boolean).join('\n'),
  trame: x.id,
});

/**
 * Remet le plan rédigé dans la trame. `previous` : plan que l'utilisateur a pu retoucher ; ce qu'il
 * a retiré ou renommé n'est pas rétabli.
 */
export function applyOutline(plan: PlanDoc, o: SkillOutline, patterns: Pattern[], previous?: PlanDoc): PlanDoc {
  if (!hasOutline(o)) return plan;
  const known = new Map(o.sections.flatMap((s) => s.slides.map((x) => [x.id, { x, section: s.id }] as const)));
  const before = previous?.sections.flatMap((s) => s.slides) ?? [];
  const followed = before.some((x) => x.trame && known.has(x.trame));
  const usable = (p: string): p is PatternId => patterns.some((q) => q.id === p);

  const found = new Map<string, PlanSlide>();
  const titles = new Map<string, string>();
  /** Diapositives hors trame, rangées après la diapositive de la trame qui les précède */
  const after = new Map<string, PlanSlide[]>();
  /** Parties entièrement hors trame, rangées après une partie de la trame */
  const extraSections = new Map<string, PlanSection[]>();
  let anchor = '';
  let lastSection = '';
  for (const s of plan.sections) {
    const own = s.slides.filter((x) => x.trame && known.has(x.trame) && !found.has(x.trame));
    if (!own.length && s.slides.length) {
      if (o.extra || s.slides.some((x) => x.locked)) extraSections.set(lastSection, [...(extraSections.get(lastSection) ?? []), { ...s, slides: s.slides.map((x) => ({ ...x, trame: undefined })) }]);
      continue;
    }
    for (const x of s.slides) {
      const t = x.trame ? known.get(x.trame) : undefined;
      if (t && !found.has(t.x.id)) {
        found.set(t.x.id, x);
        if (!titles.has(t.section)) titles.set(t.section, s.title);
        anchor = t.x.id;
        lastSection = t.section;
      } else if (o.extra || x.locked) after.set(anchor, [...(after.get(anchor) ?? []), { ...x, trame: undefined }]);
    }
  }

  const missing: string[] = [];
  const omitted: string[] = [];
  const sections: PlanSection[] = [...(extraSections.get('') ?? [])];
  for (const [si, s] of o.sections.entries()) {
    const slides: PlanSlide[] = si === 0 ? [...(after.get('') ?? [])] : [];
    for (const x of s.slides) {
      const got = found.get(x.id);
      if (got) {
        const old = before.find((b) => b.id === got.id);
        const renamed = !!old && old.title !== x.title;
        slides.push(
          got.locked
            ? got
            : {
                ...got,
                title: open(x.title) || renamed ? got.title : x.title,
                message: x.message && !open(x.message) && !(old && old.message !== x.message) ? x.message : got.message,
                ...(x.data ? { content: x.content } : {}),
                pattern: usable(x.pattern) && !(old && old.pattern !== x.pattern) ? x.pattern : got.pattern,
              }
        );
      } else if (followed && !before.some((b) => b.trame === x.id)) {
        // Retirée par l'utilisateur dans le plan précédent
      } else if (x.required) {
        slides.push(placeholder(x, usable(x.pattern) ? x.pattern : 'cards'));
        missing.push(x.title);
      } else if (!plan.notes.includes(x.title)) omitted.push(x.title);
      slides.push(...(after.get(x.id) ?? []));
    }
    if (slides.length) sections.push({ id: newId(), title: open(s.title) ? (titles.get(s.id) ?? s.title.replace(/[{}]/g, '')) : s.title, divider: s.divider, slides });
    sections.push(...(extraSections.get(s.id) ?? []));
  }
  const quoted = (l: string[]) => l.map((t) => `« ${t} »`).join(', ');
  const notes = [plan.notes, missing.length && `Diapositives obligatoires à compléter, faute de données : ${quoted(missing)}.`, omitted.length && `Diapositives facultatives non retenues : ${quoted(omitted)}.`].filter(Boolean).join(' ');
  return { ...plan, agenda: o.agenda, closing: o.closing, sections, notes };
}
