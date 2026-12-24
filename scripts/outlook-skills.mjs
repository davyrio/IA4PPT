/**
 * Écrit les cinq Skills Outlook fournis (skills/outlook/*.json), au format d'import de l'administration :
 *   node scripts/outlook-skills.mjs
 */
import fs from 'node:fs';

const input = (id, label, hint, missing = 'ask', kind = 'text') => ({ id, label, kind, accept: '', hint, connector: '', skill: '', check: '', missing });
const SKILLS = [
  {
    uid: 'b0f3a6c1-5d2e-4c7a-9e11-0a51f0c3d001', file: 'demande-de-pieces-comptables', name: 'Demande de pièces comptables', context: 'any', output: 'draft',
    description: "Prépare un mail au client qui liste les pièces manquantes, avec une date de réponse. À utiliser avant une clôture, une déclaration ou un contrôle.",
    inputs: [input('pieces', 'Pièces attendues', 'Liste, fichier de suivi joint, ou « à trouver dans le fil »'), input('echeance', 'Date limite de réponse', 'Sinon : [à compléter : date limite]', 'skip')],
    instructions: `Objectif : obtenir les pièces en un seul échange. Le client doit comprendre en trente secondes ce qu'il doit envoyer, pourquoi et pour quand.

Démarche
1. Si un mail est ouvert, lis tout le fil et ses pièces jointes utiles. Sinon, cherche les derniers échanges avec ce client.
2. Dresse la liste des pièces demandées. Retire celles déjà reçues, en citant le mail qui le prouve. En cas de doute, ne retire pas la pièce : mets-la dans les points à vérifier.
3. Pour chaque pièce : nom clair pour un non-comptable, période ou référence, et précision utile (« toutes les pages »).

Forme du mail
- Objet : « Pièces à nous transmettre », la mission ou l'exercice, la date limite.
- Une phrase de contexte, puis une liste numérotée, classée par urgence.
- Ce que le retard entraîne, seulement s'il est établi, sans menace.
- La façon d'envoyer les pièces, si elle est connue ; jamais de mot de passe ni de donnée bancaire par mail.

À ne jamais faire : inventer une pièce, une échéance légale ou un montant ; citer un autre client.`,
  },
  {
    uid: 'b0f3a6c1-5d2e-4c7a-9e11-0a51f0c3d002', file: 'relance-honoraires', name: "Relance d'honoraires", context: 'any', output: 'draft',
    description: "Prépare une relance de facture impayée, au ton adapté au rang de la relance. S'arrête si le client conteste ou a déjà payé.",
    inputs: [input('factures', 'Factures concernées', 'Numéro, date, montant TTC, échéance'), input('rang', 'Rang de la relance', '1re, 2e ou dernière avant procédure ; sinon déduit des mails envoyés', 'skip')],
    instructions: `Objectif : être payé sans abîmer la relation.

Démarche
1. Cherche dans la boîte les échanges récents avec ce client sur ces factures : relances déjà envoyées, réponse, promesse de paiement, contestation.
2. Arrête-toi et préviens l'utilisateur, sans rédiger de relance, si le client annonce un paiement récent, conteste la facture ou signale une difficulté : propose plutôt un appel ou une réponse à ce point.
3. Détermine le rang de la relance et cite les mails sur lesquels tu t'appuies.

Ton selon le rang
- Première : cordiale, l'oubli est supposé.
- Deuxième : ferme et courtoise, rappelle la première avec sa date, demande une date de paiement.
- Dernière : factuelle, annonce la suite seulement si l'utilisateur l'a précisée.

Forme du mail : factures avec numéro, date, échéance et montant TTC ; total ; demande unique et datée ; proposition d'échange en cas de difficulté.

À ne jamais faire : écrire des coordonnées bancaires (renvoyer à la facture), calculer des pénalités ou citer un article de loi non fourni, inventer un numéro ou un montant.`,
  },
  {
    uid: 'b0f3a6c1-5d2e-4c7a-9e11-0a51f0c3d003', file: 'qualification-mail-client', name: "Qualification d'un mail client", context: 'mail', output: 'answer',
    description: "Analyse un mail client : demande, urgence, domaine, personne à saisir, éléments manquants et suite proposée.",
    inputs: [],
    instructions: `Objectif : savoir en une lecture quoi faire de ce mail et qui doit le faire.

Lis tout le fil et les pièces jointes utiles, puis réponds avec ces rubriques, une ligne chacune sauf nécessité :
- **Demande** : ce que le client veut vraiment, reformulé. S'il y a plusieurs demandes, numérote-les.
- **Domaine** : comptabilité, fiscalité, social et paie, juridique, conseil, administratif ou autre.
- **Urgence** : haute, normale ou basse, avec la raison et la date qui la justifie. L'insistance du client ne suffit pas.
- **Qui doit agir** : la fonction ou la personne déjà citée dans le fil. Ne désigne personne au hasard.
- **Il manque** : informations ou pièces nécessaires pour répondre.
- **Risques** : délai légal évoqué, désaccord, changement de coordonnées bancaires, demande inhabituelle.
- **Suite proposée** : une action, et la proposition de préparer la réponse.

Sépare ce que dit le client de ce que tu en déduis. Ne donne pas de conseil fiscal, social ou juridique définitif : signale le point à faire valider.`,
  },
  {
    uid: 'b0f3a6c1-5d2e-4c7a-9e11-0a51f0c3d004', file: 'controle-avant-envoi', name: 'Contrôle avant envoi', context: 'draft', output: 'answer',
    description: "Relit le brouillon ouvert et dit s'il peut partir : destinataires, pièces jointes, montants, dates, questions sans réponse, ton.",
    inputs: [],
    instructions: `Objectif : éviter l'erreur qui se voit une fois le mail parti. Lis le brouillon et l'historique qu'il cite.

Contrôle, dans cet ordre :
1. Destinataires : adresse externe inattendue, homonyme, copie inutile, personne citée mais absente.
2. Confidentialité : information d'un autre client, échange interne resté dans l'historique cité, donnée personnelle ou bancaire.
3. Pièces jointes : annoncées et absentes, ou nom incohérent avec le texte.
4. Faits : montants, dates, noms et références comparés au fil. Donne les deux valeurs en cas d'écart.
5. Réponse : chaque question du dernier mail reçu a-t-elle sa réponse ?
6. Passages [à compléter], fautes, ton.

Réponds ainsi :
- Première ligne : **Peut partir**, **À corriger avant l'envoi** ou **Ne pas envoyer en l'état**.
- Puis seulement les problèmes, du plus grave au plus léger, avec la correction proposée.
- Termine par ce que tu n'as pas pu vérifier.

Ne réécris pas le mail sans qu'on te le demande. Ne signale pas de simples préférences de style.`,
  },
  {
    uid: 'b0f3a6c1-5d2e-4c7a-9e11-0a51f0c3d005', file: 'compte-rendu-de-rendez-vous', name: 'Compte rendu de rendez-vous', context: 'any', output: 'draft',
    description: "Transforme vos notes en compte rendu à envoyer aux participants : décisions, actions avec responsable et date, points ouverts.",
    inputs: [input('notes', 'Notes du rendez-vous', 'Texte collé ou fichier joint')],
    instructions: `Objectif : un compte rendu que chacun peut relire en une minute et qui fait foi.

Démarche
1. Appuie-toi sur les notes de l'utilisateur. Si un rendez-vous est ouvert, lis-le pour l'objet, la date et les participants. Un mail du fil peut préciser une référence, pas ajouter une décision.
2. Distingue ce qui a été décidé, ce qui a été proposé et ce qui reste ouvert. Une idée évoquée n'est pas une décision.

Forme du mail
- Objet : « Compte rendu », le sujet, la date du rendez-vous.
- Une phrase de remerciement ou de contexte.
- **Décisions** : une ligne chacune.
- **Actions** : quoi, qui, pour quand. Responsable ou date absents : [à compléter : responsable] ou [à compléter : date].
- **Points ouverts**, puis le prochain rendez-vous s'il est fixé.
- Dernière phrase : demande de correction sous quelques jours si un point est inexact.

Participants externes : n'inclus aucune remarque interne, appréciation sur une personne ou information sur les honoraires. Signale-les dans les points à vérifier.`,
  },
];
for (const { uid: dashed, file, ...s } of SKILLS) {
  const uid = dashed.replace(/-/g, '');
  fs.writeFileSync(
    `skills/outlook/${file}.json`,
    `${JSON.stringify({ format: 'inexia-skill', formatVersion: 2, exportedAt: '2026-12-24T00:00:00.000Z', uid, version: 1, requires: { connectors: [], skills: [] }, skill: { app: 'outlook', mode: 'free', references: [], connectors: [], connectorsOff: [], web: 'off', outline: { title: '', subtitle: '', agenda: false, closing: false, extra: false, sections: [] }, figures: [], ...s } }, null, 2)}\n`
  );
}
console.log(`${SKILLS.length} Skills écrits dans skills/outlook`);
