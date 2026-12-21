import { roleLabel, RoleId, TemplateProfile } from './profile';

/**
 * État de la charte vu par l'utilisateur, en une couleur :
 * - ok : tout est couvert, ou l'application s'en accommode (les défauts du masque n'y changent rien) ;
 * - partial : certaines diapositives seront construites sur un cadre générique ;
 * - blocking : impossible de créer des diapositives conformes.
 */
export type HealthLevel = 'ok' | 'partial' | 'blocking';

export interface CharterHealth {
  level: HealthLevel;
  /** Message court affiché dans la pastille quand c'est bloquant */
  short?: string;
  /** Explications (info-bulle et écran Charte) */
  details: string[];
}

const ESSENTIAL: { role: RoleId; consequence: string }[] = [
  { role: 'cover', consequence: 'la couverture sera construite sur un cadre générique' },
  { role: 'section', consequence: 'les intercalaires seront construits sur un cadre générique' },
  { role: 'content', consequence: 'les listes à puces seront construites sur un cadre générique' },
];

export function charterHealth(p: TemplateProfile, inDocument: boolean): CharterHealth {
  const linked = p.layouts.filter((l) => l.layoutId).length;
  if (inDocument && linked === 0)
    return { level: 'blocking', short: 'dispositions introuvables', details: ["Les dispositions du masque n'ont pas été retrouvées dans PowerPoint : aucune diapositive ne peut être créée. Relisez le masque ou rouvrez le document."] };

  const hasTitled = p.layouts.some((l) => l.zones.some((z) => z.key === 'title') && !['other', 'blank'].includes(l.role));
  if (!hasTitled)
    return { level: 'blocking', short: 'masque inutilisable', details: ["Aucune disposition du masque n'a de zone de titre utilisable : impossible de créer des diapositives conformes."] };

  const details: string[] = [];
  for (const e of ESSENTIAL)
    if (!p.layouts.some((l) => l.role === e.role)) details.push(`Pas de disposition « ${roleLabel(e.role)} » : ${e.consequence}.`);
  if (p.frameLayout === undefined) details.push('Pas de cadre pour les mises en page composées (cartes, chiffres clés, frises) : elles seront placées sur une grille générique.');
  if (inDocument && linked < p.layouts.length) details.push(`${p.layouts.length - linked} dispositions n'ont pas été retrouvées dans PowerPoint et ne seront pas utilisées.`);

  return details.length ? { level: 'partial', details } : { level: 'ok', details: ['Charte reconnue : les diapositives créées respecteront le masque.'] };
}
