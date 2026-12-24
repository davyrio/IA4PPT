/** Faux modèle : choisit un scénario d'après la demande, appelle les outils du volet, puis répond. */
const SCENARIOS = [
  { when: /autre créneau/i, calls: [['lire_fil', {}], ['trouver_creneaux', { duree: 45, participants: ['paul@cabinet.test'] }], ['proposer_brouillon', { type: 'repondre_a_tous', corps: 'Bonjour Paul,\n\nCe créneau ne me convient pas.' }]], text: 'Votre réponse est prête.' },
  { when: /texte seul/i, calls: [], text: 'Bonjour Nadia,\n\nMerci.' },
  { when: /résume|resume/i, calls: [['lire_fil', {}]], text: "**En bref** : le prix du four a changé.\n\n- Décidé : le relevé de décembre est transmis [m2].\n- Contradiction : 18 400 € [m2], puis 19 400 € [m3].\n- Reste à faire : Nadia doit envoyer la facture [m2].\n\n![pisteur](https://pisteur.test/p.gif)" },
  { when: /répond|repond/i, calls: [['lire_fil', {}], ['proposer_brouillon', { type: 'repondre', ref: 'm3', objets: ['RE: Clôture 2025'], corps: 'Bonjour Nadia,\n\nMerci pour cette précision. Pouvez-vous me transmettre la **facture du four** (19 400 € HT) ?\n\nJe vous propose de nous voir le [à compléter : date].', points: ['Le montant a changé entre deux mails'] }]], text: 'Votre réponse est prête : il reste la date à compléter.' },
  { when: /tri/i, calls: [['lister_non_lus', {}], ['presenter_tri', { mails: [{ ref: 'm1', groupe: 'vous', raison: 'Avis attendu avant midi' }, { ref: 'm2', groupe: 'assistant', raison: 'Réponse à préparer' }, { ref: 'm3', groupe: 'bruit', raison: "Lettre d'information" }], criteres: 'Une question directe passe en premier.' }]], text: 'Trois mails non lus sont triés.' },
  { when: /cherche|introuvable/i, calls: [['chercher_mails', { texte: 'introuvable-xyz', depuis: '2025-01-01' }]], text: "Je n'ai rien trouvé." },
  { when: /archive/i, calls: [['chercher_mails', { texte: 'hebdomadaire' }], ['proposer_action', { action: 'archiver', refs: ['m1'], raison: "Lettre d'information" }]], text: 'La liste est prête : à vous de confirmer.' },
  { when: /créneau|rendez-vous|invit/i, calls: [['trouver_creneaux', { duree: 45, participants: ['paul@cabinet.test'] }], ['proposer_rendez_vous', { objet: 'Point clôture', debut: '2027-01-12T10:00', fin: '2027-01-12T10:45', participants: ['nadia@boulangerie.test'], corps: 'Ordre du jour :\n- facture du four' }]], text: 'Je propose ce créneau.' },
  { when: /style/i, calls: [['lire_mails_envoyes', {}], ['proposer_style', { guide: 'Commence par « Bonjour » et le prénom. Phrases courtes. Termine par le prénom.', constats: ['Tutoiement entre collègues'] }]], text: 'Voici votre style.' },
];

export function scripted() {
  return (body, res, path) => {
    if (!/chat\/completions$/.test(path)) {
      res.writeHead(404, { 'Content-Type': 'application/json', 'Access-Control-Allow-Origin': '*' });
      return res.end('{"error":{"message":"not found"}}');
    }
    const textOf = (m) => (typeof m.content === 'string' ? m.content : (m.content ?? []).map((p) => p.text ?? '').join(' '));
    const users = body.messages.filter((m) => m.role === 'user');
    const s = SCENARIOS.find((x) => x.when.test(textOf(users[users.length - 1] ?? {})));
    const done = body.messages.filter((m) => m.role === 'tool').length;
    const call = body.tools?.length && s?.calls[done];
    const text = s?.text ?? 'Réponse du modèle d\'essai.';
    if (!body.stream) {
      res.writeHead(200, { 'Content-Type': 'application/json', 'Access-Control-Allow-Origin': '*' });
      return res.end(JSON.stringify({ choices: [{ message: { role: 'assistant', content: text }, finish_reason: 'stop' }] }));
    }
    res.writeHead(200, { 'Content-Type': 'text/event-stream', 'Access-Control-Allow-Origin': '*' });
    const chunk = (delta, finish_reason = null) => res.write(`data: ${JSON.stringify({ choices: [{ index: 0, delta, finish_reason }] })}\n\n`);
    if (call) {
      chunk({ role: 'assistant', tool_calls: [{ index: 0, id: `appel-${done}`, type: 'function', function: { name: call[0], arguments: JSON.stringify(call[1]) } }] });
      chunk({}, 'tool_calls');
    } else {
      for (const w of text.match(/.{1,40}|\n/gs) ?? []) chunk({ content: w });
      chunk({}, 'stop');
    }
    res.end('data: [DONE]\n\n');
  };
}
