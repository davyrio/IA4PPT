/**
 * Plan et contenus d'essai couvrant tous les modèles (développement uniquement) :
 * vérification du rendu dans PowerPoint sans appel à l'IA.
 */
import { PlanDoc } from '../planner/plan';
import { AnySpec } from '../render/specs';

const s = (id: string, title: string, message: string, pattern: PlanDoc['sections'][number]['slides'][number]['pattern']) => ({ id, title, message, pattern, content: '' });

export const plan: PlanDoc = {
  title: 'Baromètre social 2027',
  subtitle: 'Comité de direction · Janvier 2027',
  agenda: true,
  closing: true,
  notes: '',
  revision: 1,
  createdAt: new Date().toISOString(),
  sections: [
    { id: 'S0', title: 'Synthèse', divider: false, slides: [s('rows', 'Messages clés', 'Un baromètre annuel pour piloter l\'engagement des 4 000 collaborateurs, pour 60 k€', 'rows')] },
    {
      id: 'S1', title: 'Pourquoi un baromètre', divider: true, slides: [
        s('cards', 'Quatre signaux faibles', 'Les indicateurs RH actuels ne disent pas pourquoi les talents partent', 'cards'),
        s('kpis', 'Ce que disent les chiffres', 'Le turnover a progressé de trois points en deux ans', 'kpis'),
        s('comparison', 'Ce que change le baromètre', 'On passe d\'une écoute ponctuelle à un pilotage annuel mesuré', 'comparison'),
      ] },
    {
      id: 'S2', title: 'Comment le mener', divider: true, slides: [
        s('process', 'Une démarche en quatre temps', 'Huit semaines de la conception à la restitution', 'process'),
        s('columns', 'Trois garanties', 'Confidentialité, transparence et suites concrètes conditionnent la participation', 'columns'),
        s('bullets', 'Les conditions de réussite', 'Le soutien visible du CODIR est le premier levier de participation', 'bullets'),
        s('imageText', 'Une écoute au plus près du terrain', 'Les managers de proximité relaient la démarche dans chaque agence', 'imageText'),
      ] },
    {
      id: 'S3', title: 'Calendrier et budget', divider: true, slides: [
        s('timeline', 'Une première vague en 2027', 'Les premiers résultats sont restitués en juin si le CODIR valide aujourd\'hui', 'timeline'),
        s('table', 'Un budget de 60 k€', 'L\'outil et l\'analyse représentent les deux tiers du budget', 'table'),
        s('quote', 'Ce qu\'en disent les managers', 'Les managers attendent un outil pour objectiver le climat social', 'quote'),
      ] },
  ],
};

export const specs: Record<string, AnySpec> = {
  rows: { pattern: 'rows', spec: { takeaway: '', rows: [
    { label: 'D\'où nous partons', text: 'Des indicateurs RH factuels (turnover, absentéisme) mais aucune mesure de l\'engagement ni du climat social, agence par agence.' },
    { label: 'Ce que nous proposons', text: 'Un baromètre annuel en ligne auprès des 4 000 collaborateurs, anonyme, avec restitution par direction et plans d\'action locaux.' },
    { label: 'Ce que cela coûte', text: 'Un budget estimé à 60 k€ la première année (outil, analyse, communication), 40 k€ les années suivantes.' },
    { label: 'Ce que nous demandons', text: 'La validation du principe, du budget et d\'un sponsor au CODIR pour lancer la première vague en mars 2027.' },
  ] } },
  cards: { pattern: 'cards', spec: { takeaway: 'Sans mesure régulière, ces signaux restent anecdotiques et les réponses arrivent trop tard.', cards: [
    { title: 'Départs précoces', text: 'Un tiers des démissions intervient dans les 18 premiers mois, sans explication documentée.' },
    { title: 'Managers isolés', text: 'Les managers de proximité manquent d\'éléments objectifs pour traiter les tensions d\'équipe.' },
    { title: 'Attentes nouvelles', text: 'Télétravail, sens et perspectives : les attentes évoluent plus vite que nos dispositifs.' },
    { title: 'Marque employeur', text: 'Les avis en ligne pèsent sur le recrutement, sans données internes pour y répondre.' },
  ] } },
  kpis: { pattern: 'kpis', spec: { takeaway: 'Chaque point de turnover évité représente environ [à compléter : coût moyen d\'un départ].', kpis: [
    { value: '14 %', label: 'de turnover en 2026', detail: 'Contre 11 % en 2024, avec de fortes écarts entre agences.' },
    { value: '+3 pts', label: 'en deux ans', detail: 'Hausse concentrée sur les profils de 2 à 5 ans d\'ancienneté.' },
    { value: 'XX %', label: 'd\'absentéisme [à compléter]', detail: '' },
  ] } },
  comparison: { pattern: 'comparison', spec: { takeaway: '', highlight: 2, options: ['Aujourd\'hui', 'Avec le baromètre'], rows: [
    { label: 'Fréquence', cells: ['Enquêtes ponctuelles, à l\'initiative de chaque direction', 'Une vague annuelle, comparable d\'une année sur l\'autre'] },
    { label: 'Périmètre', cells: ['Quelques équipes volontaires', 'Les 4 000 collaborateurs, toutes agences'] },
    { label: 'Restitution', cells: ['Rapport global, peu partagé', 'Résultats par direction et plans d\'action locaux'] },
    { label: 'Pilotage', cells: ['Pas d\'indicateur suivi au CODIR', 'Indice d\'engagement suivi chaque année'] },
  ] } },
  process: { pattern: 'process', spec: { takeaway: 'Huit semaines au total, dont trois de collecte.', steps: [
    { title: 'Concevoir', points: ['Questionnaire de 30 questions', 'Validation par le CODIR et les IRP'] },
    { title: 'Informer', points: ['Annonce par la direction générale', 'Kit de communication managers'] },
    { title: 'Collecter', points: ['Trois semaines en ligne', 'Relances ciblées par agence'] },
    { title: 'Restituer', points: ['Résultats par direction', 'Plans d\'action locaux en 6 semaines'] },
  ] } },
  columns: { pattern: 'columns', spec: { takeaway: '', columns: [
    { heading: 'Confidentialité', points: ['Questionnaire anonyme, géré par un prestataire externe', 'Aucun résultat publié sous 10 répondants'] },
    { heading: 'Transparence', points: ['Résultats partagés à tous les collaborateurs', 'Calendrier et méthode annoncés dès le lancement'] },
    { heading: 'Suites concrètes', points: ['Un plan d\'action par direction', 'Bilan des actions présenté avant la vague suivante'] },
  ] } },
  bullets: { pattern: 'bullets', spec: { points: [
    { label: 'Sponsor', text: 'Un membre du CODIR porte la démarche et signe l\'annonce.' },
    { label: 'Managers', text: 'Ils sont informés avant les équipes et disposent d\'un kit.' },
    { label: 'Participation', text: 'Un objectif de 60 % de réponses, suivi chaque semaine.' },
    { label: 'Suites', text: 'Les premières actions sont annoncées dans les deux mois.' },
  ] } },
  imageText: { pattern: 'imageText', spec: { imageQuery: 'team meeting office', points: [
    { label: 'Relais', text: 'Un référent par agence anime la participation.' },
    { label: 'Proximité', text: 'Les résultats sont présentés en réunion d\'équipe.' },
    { label: 'Dialogue', text: 'Les plans d\'action sont construits avec les équipes.' },
  ] } },
  timeline: { pattern: 'timeline', spec: { takeaway: '', milestones: [
    { when: 'Janv. 2027', title: 'Décision', text: 'Validation du principe et du budget par le CODIR.' },
    { when: 'Févr. 2027', title: 'Conception', text: 'Questionnaire, choix du prestataire, information des IRP.' },
    { when: 'Mars 2027', title: 'Collecte', text: 'Trois semaines de réponses en ligne.' },
    { when: 'Mai 2027', title: 'Analyse', text: 'Résultats par direction et par agence.' },
    { when: 'Juin 2027', title: 'Restitution', text: 'Présentation au CODIR puis aux équipes.' },
  ] } },
  table: { pattern: 'table', spec: { highlight: 0, takeaway: 'Estimation à confirmer après consultation de trois prestataires.', headers: ['Poste', 'Contenu', 'Année 1', 'Années suivantes'], rows: [
    ['Outil d\'enquête', 'Licence, hébergement, anonymisation', '25 k€', '20 k€'],
    ['Analyse', 'Traitements statistiques, rapports par direction', '15 k€', '10 k€'],
    ['Communication', 'Kit managers, supports, relances', '10 k€', '5 k€'],
    ['Accompagnement', 'Ateliers de restitution', '10 k€', '5 k€'],
    ['Total', '', '60 k€', '40 k€'],
  ] } },
  quote: { pattern: 'quote', spec: { quote: 'Je sens que l\'ambiance change dans mon équipe, mais je n\'ai rien d\'objectif pour en parler avec ma direction.', author: 'Responsable d\'agence, Grand Ouest', figure: '7 sur 10', figureLabel: 'managers demandent un outil de mesure', points: ['Objectiver le climat social', 'Comparer les équipes', 'Suivre les effets des actions'] } },
};
