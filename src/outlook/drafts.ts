import { ewsId, getMessage } from './api';
import type { Card } from './cards';
import { draftHtml } from './html';
import { openNew, openReply, readItem } from './mailbox';

export type DraftCard = Extract<Card, { kind: 'draft' }>;

/** Outlook ne répond qu'au mail affiché : vérifié au moment d'ouvrir, l'utilisateur a pu en changer. */
export async function openDraft(card: DraftCard, subject = card.subjects[0] ?? '', apart = false): Promise<string> {
  const html = draftHtml(card.body);
  if ((card.mode === 'reply' || card.mode === 'replyAll') && !apart) {
    const item = await readItem();
    if (item.kind !== 'read' || !item.id || (await getMessage(item.id)).id !== card.mail!.id) throw new Error("Outlook ne répond qu'au mail affiché : sélectionnez-le dans votre liste, puis cliquez de nouveau.");
    await openReply(html, card.mode === 'replyAll');
    return 'Réponse ouverte dans Outlook : relisez, puis envoyez.';
  }
  if (apart) {
    const m = card.mail!;
    openNew({ to: card.mode === 'replyAll' ? card.reached : [m.from.address], cc: [], subject: /^re\s?:/i.test(m.subject) ? m.subject : `RE: ${m.subject}`, html });
    return "Nouveau mail ouvert : l'historique du fil n'y figure pas.";
  }
  const attach = card.mode === 'forward' ? { ewsId: await ewsId(card.mail!.id), name: card.mail!.subject } : undefined;
  openNew({ to: card.to, cc: card.cc, subject, html, attach });
  return 'Mail ouvert dans Outlook : relisez, puis envoyez.';
}

/**
 * Brouillon ouvert dès qu'il est prêt. Pas pendant une rédaction (le texte s'y insère au clic), ni
 * quand il reste un objet à choisir. Ouvrir n'envoie rien.
 */
export const opensAlone = (card: Card, composing: boolean): card is DraftCard => card.kind === 'draft' && card.mode !== 'edit' && !composing && card.subjects.length < (card.mode === 'new' ? 2 : 9);
