import { numbersIn } from '../data/verify';
import { norm } from '../data/workbook';
import type { SkillContent } from './types';

/** Données de client repérées dans un Skill, avant sa publication. */
export interface Leak {
  where: string;
  text: string;
  why: string;
}

const PATTERNS: [RegExp, string][] = [
  [/[\w.+-]+@[\w-]+(\.[\w-]+)+/g, 'adresse e-mail'],
  [/(?<!\d)\d{3}[ \u00a0]?\d{3}[ \u00a0]?\d{3}([ \u00a0]?\d{5})?(?!\d)/g, 'numéro SIREN ou SIRET possible'],
  [/(?<!\d)0[1-9]([ .]?\d{2}){4}(?!\d)/g, 'numéro de téléphone'],
  [/FR\d{2}([ ]?[\dA-Z]{4}){5}[ ]?[\dA-Z]{3}/g, 'IBAN'],
  [/(?<![\d.,])\d{1,3}([ \u00a0\u202f]\d{3})+(,\d+)?[ \u00a0]?(€|euros)/g, 'montant précis'],
  [/\b(?:SARL|SAS|SASU|EURL|SCI|SELARL)\s+[A-ZÀ-Ý][\wÀ-ÿ'-]+|\b[A-ZÀ-Ý][A-ZÀ-Ý'-]{2,}\s+(?:SARL|SAS|SASU|EURL|SCI|SELARL)\b/g, 'nom de société'],
];

/** Textes du Skill lus par l'IA ou par l'utilisateur, avec leur emplacement. */
function texts(s: SkillContent): [string, string][] {
  return [
    ['Nom', s.name],
    ['Description', s.description],
    ['Consignes', s.instructions],
    ...s.references.map((r) => [`Annexe « ${r.name} »`, r.text] as [string, string]),
    ...s.inputs.map((i) => [`Donnée « ${i.label} »`, `${i.label} ${i.hint}`] as [string, string]),
    ...s.outline.sections.flatMap((p) => [[`Partie « ${p.title} »`, p.title] as [string, string], ...p.slides.map((x) => [`Diapositive « ${x.title} »`, [x.title, x.message, x.content, x.condition, x.data].join('\n')] as [string, string])]),
    ...s.figures.map((f) => [`Calcul « ${f.id} »`, `${f.label} ${f.formula}`] as [string, string]),
  ];
}

/** `examples` et `names` : textes des exemples et identités qu'ils contiennent, quand on les a encore. */
export function findLeaks(s: SkillContent, examples = '', names: string[] = []): Leak[] {
  const out: Leak[] = [];
  const known = new Set(numbersIn(examples).filter((n) => n.value >= 1000 && !(n.value >= 1900 && n.value <= 2100 && n.step === 1)).map((n) => n.value));
  const ids = names.map((n) => n.trim()).filter((n) => n.length >= 3);
  for (const [where, text] of texts(s)) {
    const add = (t: string, why: string) => {
      const same = norm(t);
      if (!out.some((x) => x.where === where && norm(x.text).includes(same))) out.push({ where, text: t.trim(), why });
    };
    // Les numéros de compte des formules ne sont pas des chiffres du client
    const plain = /^(Calcul|Diapositive) /.test(where) ? text.replace(/"[^"]*"/g, '""') : text;
    for (const [re, why] of PATTERNS) for (const m of plain.matchAll(re)) add(m[0], why);
    if (known.size) for (const n of numbersIn(plain)) if (known.has(n.value)) add(n.raw, "chiffre venant d'un exemple");
    const flat = ` ${norm(text)} `;
    for (const n of ids) if (new RegExp(`[^\\p{L}\\p{N}]${norm(n).replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}[^\\p{L}\\p{N}]`, 'u').test(flat)) add(n, "nom venant d'un exemple");
  }
  return out.slice(0, 40);
}
