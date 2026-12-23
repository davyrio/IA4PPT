import { z } from 'zod';
import type { Attachment } from '../llm/attachments';
import { LLMClient, LLMProgress } from '../llm/client';
import { availablePatterns, PatternId } from '../planner/catalog';
import { PlanDoc, PlanSlide } from '../planner/plan';
import { renderItem } from '../render/build';
import { reserve } from '../render/compose';
import { contentItem } from '../render/deck';
import { AnySpec } from '../render/specs';
import { freshAccent, freshLook, freshVisual, readUses, SlideUse } from '../render/variety';
import { loadVisuals, takeawayOf, visualsFor } from '../render/visuals';
import { newId } from '../state/conversation';
import type { LLMSettings } from '../state/settings';
import { TemplateProfile } from '../template/profile';
import { fillPhotos } from './slides';

/**
 * Ajout de quelques diapositives demandé dans la conversation : elles sont rédigées et posées à leur
 * place, sans plan. Le plan reste réservé à une présentation complète.
 */

/** Au-delà, un plan est plus sûr : il se relit avant de créer. */
export const MAX_ADDED = 5;

export interface DeckLine {
  index: number;
  title: string;
  kind?: string;
  pattern?: PatternId;
  text?: string;
}

/** Ce qu'il faut ajouter et où : `after` = position de la diapositive qui précède (0 : au début). */
export async function outlineAdditions(opts: { settings: LLMSettings; profile: TemplateProfile; transcript: string; deck: DeckLine[]; selected?: number; attachments?: Attachment[]; signal?: AbortSignal; onProgress?: (p: LLMProgress) => void }): Promise<{ after: number; slides: PlanSlide[] }> {
  const patterns = availablePatterns(opts.profile);
  const ids = patterns.map((p) => p.id) as [PatternId, ...PatternId[]];
  const schema = z.object({
    after: z.number(),
    slides: z.array(z.object({ title: z.string(), message: z.string(), pattern: z.enum(ids), content: z.string() })),
  });
  const last = opts.deck.length;
  const out = await new LLMClient({ ...opts.settings, webSearch: false }).structured(
    [
      {
        role: 'system',
        content: `Tu prépares l'ajout de diapositives dans une présentation In Extenso déjà ouverte, en français. Tu traites seulement la DERNIÈRE demande de l'utilisateur ; ce qui a déjà été ajouté ou créé ne se refait pas.
slides : exactement les diapositives demandées, une seule s'il n'en demande qu'une, ${MAX_ADDED} au plus. Jamais de couverture, de sommaire, d'intercalaire ni de conclusion qu'il n'a pas demandés.
title : 2 à 6 mots, sans numéro. message : la phrase à retenir, 20 mots au plus. content : tout ce que la diapositive doit dire (faits, chiffres et noms donnés par l'utilisateur ou lus dans la présentation, recopiés exactement) ; n'invente aucun chiffre.
pattern : si l'utilisateur en demande un, celui-là ; sinon le plus adapté ; à qualité égale, un autre que ceux des diapositives voisines (notés entre accolades) et des autres ajouts, parmi :
${patterns.map((p) => `- ${p.id} : ${p.label} — ${p.when}`).join('\n')}
after : numéro de la diapositive après laquelle insérer. Suis la demande (« après la 3 » : 3 ; « au début » : 1 s'il y a une couverture, sinon 0 ; « à la fin » : ${last}, ou juste avant une diapositive de clôture). Sans indication : ${opts.selected ? `${opts.selected} (la diapositive affichée), sauf si c'est une diapositive de clôture` : last}.`,
      },
      {
        role: 'user',
        content: `Présentation ouverte :\n${opts.deck.map((d) => `${d.index}. ${d.title || '(sans titre)'}${d.kind ? ` [${d.kind}]` : ''}${d.pattern ? ` {${d.pattern}}` : ''}${d.text ? `\n   ${d.text}` : ''}`).join('\n') || '(vide)'}\n\nConversation :\n${opts.transcript}`,
        attachments: opts.attachments,
      },
    ],
    schema,
    'ajout_diapositives',
    { signal: opts.signal, onProgress: opts.onProgress }
  );
  if (!out.slides.length) throw new Error('aucune diapositive à ajouter dans cette demande');
  return {
    after: Math.min(last, Math.max(0, Math.round(out.after))),
    slides: out.slides.slice(0, MAX_ADDED).map((s) => ({ ...s, id: newId(), title: s.title.trim(), message: s.message.trim() })),
  };
}

/** Contexte de rédaction d'une diapositive ajoutée hors plan : ses voisines de la même demande. */
export const additionPlan = (title: string, slides: PlanSlide[]): PlanDoc => ({ title, subtitle: '', agenda: false, closing: false, notes: '', revision: 1, createdAt: new Date().toISOString(), sections: [{ id: 's', title: '', divider: false, slides }] });

/** Pose une diapositive rédigée à la position voulue (0 = première). */
export async function insertAddition(o: { slide: PlanSlide; spec: AnySpec; heading: string; accent?: string; footer: string; buildId?: string; at: number; turn: number; profile: TemplateProfile; settings: LLMSettings }): Promise<string> {
  const uses = await readUses().catch(() => [] as SlideUse[]);
  const { item, deck } = contentItem(o.profile, o.slide, o.heading, o.accent ?? freshAccent(o.profile, uses, o.at), o.footer, o.turn);
  const library = o.settings.visuals !== false ? await loadVisuals().catch(() => undefined) : undefined;
  const visual = library && freshVisual(visualsFor(library, o.spec, reserve(o.profile.contentArea, takeawayOf(o.spec))), uses, o.spec.pattern, o.at);
  const r = await renderItem(item, deck, o.profile, o.spec, undefined, o.buildId, visual, freshLook(uses));
  await PowerPoint.run(async (ctx) => {
    ctx.presentation.slides.getItem(r.slideId).moveTo(o.at);
    await ctx.sync();
  });
  await fillPhotos(r, o.spec, o.slide.title, o.settings);
  return r.slideId;
}
