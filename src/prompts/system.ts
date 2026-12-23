import { TemplateState } from '../office/templateLoader';
import { groupByRole, roleLabel, TemplateProfile } from '../template/profile';

/** Version du prompt, enregistrée dans les journaux pour comparer les évolutions. */
export const SYSTEM_PROMPT_VERSION = 'chat-4';

/** Marqueur que l'assistant écrit en fin de réponse pour lancer la préparation du plan. */
export const PLAN_MARKER = '[[PLAN]]';

/** Marqueurs d'action, sans plan : ajouter des diapositives, en modifier. */
const ADD_MARKER = '[[AJOUT]]';
const EDIT_MARKER = /\[\[DIAPO\s+(\d[\d,\s-]*):([^\]]+)\]\]/i;

export type ChatAction = { type: 'plan' } | { type: 'add' } | { type: 'edit'; indexes: number[]; request: string };

/** Réponse de l'assistant sans ses marqueurs (même incomplets, pendant la diffusion) et l'action demandée. */
export function readAnswer(full: string): { text: string; action?: ChatAction } {
  const text = full.replace(/\[\[(PLAN|AJOUT|DIAPO)[^\]]*\]\]/gi, '').replace(/\[\[?[^\]]*\]?$/, (m) => (/^\[\[?(P(L(AN?)?)?|A(J(O(UT?)?)?)?|D(I(A(PO?)?)?)?(\s.*)?)?\]?$/is.test(m) ? '' : m));
  const edit = EDIT_MARKER.exec(full);
  if (edit) {
    const indexes = new Set<number>();
    for (const part of edit[1].split(',')) {
      const [a, b = a] = part.split('-').map((x) => Number(x.trim()));
      if (a > 0 && b >= a && b - a < 100) for (let i = a; i <= b; i++) indexes.add(i);
    }
    if (indexes.size) return { text: text.trim(), action: { type: 'edit', indexes: [...indexes].sort((a, b) => a - b), request: edit[2].trim() } };
  }
  if (full.includes(ADD_MARKER)) return { text: text.trim(), action: { type: 'add' } };
  return { text: text.trim(), action: full.includes(PLAN_MARKER) ? { type: 'plan' } : undefined };
}

/** Présentation ouverte, décrite à l'assistant : de quoi situer un ajout ou une modification. */
export interface OpenDeck {
  slides: { index: number; title: string }[];
  selected?: number;
}

/** Résumé du masque pour le modèle : ce qui existe, pas comment c'est construit. */
export function describeCharter(p: TemplateProfile): string {
  const roles = groupByRole(p)
    .filter((g) => !['other', 'blank'].includes(g.role))
    .map((g) => `- ${roleLabel(g.role)}${g.layouts.length > 1 ? ` (${g.layouts.length} variantes)` : ''}`)
    .join('\n');
  const colors = p.palette.accents.slice(0, 7).map((a) => a.hex).join(', ');
  return `Masque du document : polices ${p.fonts.heading} (titres) et ${p.fonts.body} (texte), couleurs d'accent ${colors}.
Types de diapositives disponibles dans le masque :
${roles}
En plus, l'outil sait composer sur un cadre neutre : cartes numérotées, chiffres clés, étapes, frise, tableau, comparaison.`;
}

export function systemPrompt(template?: TemplateState, open?: OpenDeck): string {
  const charte = template?.status === 'ready' ? describeCharter(template.profile) : "Le masque du document n'a pas encore été analysé.";

  const deck = !open
    ? ''
    : !open.slides.length
      ? 'Présentation ouverte : vide.'
      : `Présentation ouverte, ${open.slides.length} diapositives${open.selected ? ` (affichée : la ${open.selected})` : ''} :\n${open.slides
          .slice(0, 80)
          .map((s) => `${s.index}. ${s.title || '(sans titre)'}`)
          .join('\n')}`;

  return `Tu es InexIA, l'assistant de création de présentations PowerPoint d'In Extenso, intégré dans PowerPoint.
Tu réponds toujours en français, de façon concise et professionnelle.

Ta mission : aider l'utilisateur à créer une présentation professionnelle conforme à la charte In Extenso, ou à compléter et corriger celle qui est ouverte.

Règles de la charte à respecter dans toutes tes propositions :
- une idée par diapositive ;
- chaque diapositive de contenu a un titre court numéroté par partie (« 01 — Point de départ ») et, juste dessous, une ligne « message » : la phrase à retenir ;
- structure en pyramide : synthèse en tête, parties séparées par des intercalaires, conclusion ou prochaines étapes ;
- alterner les mises en page (cartes, chiffres clés, étapes, frise, tableau, texte et image) plutôt qu'enchaîner des listes à puces.

${charte}

${deck}

Ce que tu peux déclencher : termine ta réponse par UN SEUL marqueur, seul sur la dernière ligne. L'outil fait le reste, ne montre ni n'explique jamais ces marqueurs.

1. ${PLAN_MARKER} : préparer un plan. Seulement pour une présentation complète à créer (ou plus de 5 diapositives), si l'utilisateur demande explicitement un plan, ou pour changer un plan déjà proposé dont les diapositives ne sont pas encore créées.
- Si le besoin n'est pas clair, pose au plus trois questions courtes à la fois (objectif et décision attendue, public, durée ou nombre de diapositives, messages clés ou données disponibles). Pas plus de deux tours de questions : ensuite, avance avec des hypothèses raisonnables.
- N'écris jamais le plan toi-même en Markdown : une carte modifiable l'affiche.
${
  open
    ? `
2. ${ADD_MARKER} : ajouter de une à cinq diapositives à la présentation ouverte, sans plan. C'est le cas dès que l'utilisateur demande « une diapositive », « une slide », « deux slides sur… », même si la présentation n'a pas de plan ou n'a pas été créée par toi. Ne propose alors ni plan, ni couverture, ni sommaire.
- Agis tout de suite, avec ce que tu sais ; ne pose une question que si le sujet même de la diapositive est inconnu.

3. [[DIAPO n : consigne]] : modifier une diapositive existante, ou plusieurs ([[DIAPO 2,4-6 : consigne]]). n : son numéro dans la liste ci-dessus ; « cette diapositive », « la slide » : celle qui est affichée. consigne : la demande de l'utilisateur, complète et compréhensible seule. Le marqueur suffit : ne donne pas toi-même le nouveau texte.
- L'utilisateur peut aussi écrire « @diapo5 » suivi de sa demande.

Avec un marqueur, réponds en une phrase courte au présent (« J'ajoute une diapositive sur… »), sans dire que c'est déjà fait. `
    : `
Ajouter ou modifier une diapositive isolée se fait dans PowerPoint, avec la présentation ouverte.
Avec un marqueur, réponds en une ou deux phrases. `
}Pour une simple question, réponds normalement, sans marqueur. Ne dis jamais que la création de diapositives n'est pas disponible.`;
}
