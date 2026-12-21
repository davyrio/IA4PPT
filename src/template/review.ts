import { z } from 'zod';
import { LLMClient } from '../llm/client';
import { LLMSettings } from '../state/settings';
import { ROLES, RoleId, TemplateProfile, TemplateReview } from './profile';

/** À incrémenter à chaque changement des consignes : les relectures en cache sont refaites. */
export const REVIEW_VERSION = 3;

const ROLE_IDS = ROLES.map((r) => r.id) as [RoleId, ...RoleId[]];

const ReviewSchema = z.object({
  corrections: z.array(
    z.object({
      index: z.number().int(),
      role: z.enum(ROLE_IDS),
      reason: z.string(),
    })
  ),
  remarks: z.array(
    z.object({
      text: z.string(),
      /** true : défaut du masque que son responsable devrait corriger ; false : simple précaution d'usage */
      report: z.boolean(),
    })
  ),
});

/** Description compacte du masque pour le modèle (dimensions en cm). */
export function describeForReview(p: TemplateProfile): string {
  const r = (v: number) => Math.round(v * 10) / 10;
  const lines = p.layouts.map((l) => {
    const zones = l.rawZones
      .map((z) => `${z.idx}:${z.type}@${r(z.box.x)},${r(z.box.y)} ${r(z.box.w)}x${r(z.box.h)}${z.sample ? ` « ${z.sample.slice(0, 24)} »` : ''}`)
      .join(' ; ');
    const decor = l.decorations
      .filter((d) => d.kind !== 'other')
      .map((d) => `${d.kind}${d.color ? ` ${d.color}` : ''} ${r(d.box.w)}x${r(d.box.h)}`)
      .join(', ');
    return `#${l.index} « ${l.name} » → ${l.role} (${l.reason})\n   zones: ${zones || 'aucune'}\n   décor: ${decor || 'aucun'}`;
  });
  const known = p.warnings.map((w) => `- ${w.text}`).join('\n');
  return `Diapositive ${p.slide.width} x ${p.slide.height} cm. ${p.layouts.length} dispositions.\n\n${lines.join('\n')}\n\nAlertes déjà signalées à l'utilisateur (ne les répète pas) :\n${known || 'aucune'}`;
}

const SYSTEM = `Tu contrôles l'analyse automatique d'un masque PowerPoint d'entreprise.
Chaque disposition a reçu un rôle à partir de sa structure (zones, positions, aplats). Rôles possibles :
${ROLES.map((r) => `- ${r.id} : ${r.label} — ${r.hint}`).join('\n')}

Règles :
- Les noms de dispositions et de zones sont souvent trompeurs (copiés, numérotés, génériques) : fie-toi à la structure.
- Ne corrige un rôle que si la structure le contredit clairement ; en cas de doute, ne corrige pas.
- Les variantes d'un même rôle (même structure, couleur ou illustration différente) gardent le même rôle.
- Dans « remarks », signale en français, en une phrase chacune, au plus 5 points utiles que l'analyse n'a pas déjà relevés (zones qui débordent ou se chevauchent, dispositions inutilisables, pièges). Ne répète ni les alertes déjà signalées ni les rôles retenus. Liste vide si rien de nouveau.
- Pour chaque remarque, « report » vaut true si c'est un défaut du masque que son responsable devrait corriger (zone qui déborde, chevauchement, incohérence), false si c'est une simple précaution d'usage que l'application peut respecter seule.`;

export async function reviewProfile(profile: TemplateProfile, settings: LLMSettings): Promise<TemplateReview> {
  const client = new LLMClient(settings);
  try {
    const res = await client.structured(
      [
        { role: 'system', content: SYSTEM },
        { role: 'user', content: describeForReview(profile) },
      ],
      ReviewSchema,
      'revue_masque'
    );
    const known = new Set(profile.layouts.map((l) => l.index));
    return {
      status: 'done',
      version: REVIEW_VERSION,
      model: settings.model,
      at: new Date().toISOString(),
      remarks: res.remarks.slice(0, 5).map((r) => ({ action: r.report ? 'report' : 'auto', text: r.text })),
      // On ne garde que les vraies corrections, sur des dispositions qui existent
      corrections: res.corrections.filter((c) => known.has(c.index) && profile.layouts.find((l) => l.index === c.index)?.autoRole !== c.role),
    };
  } catch (e) {
    return { status: 'error', model: settings.model, at: new Date().toISOString(), remarks: [], corrections: [], error: e instanceof Error ? e.message : String(e) };
  }
}
