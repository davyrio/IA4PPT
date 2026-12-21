import { TemplateState } from '../office/templateLoader';
import { groupByRole, roleLabel, TemplateProfile } from '../template/profile';

/** Version du prompt, enregistrée dans les journaux pour comparer les évolutions. */
export const SYSTEM_PROMPT_VERSION = 'chat-2';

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

export function systemPrompt(template?: TemplateState): string {
  const charte = template?.status === 'ready' ? describeCharter(template.profile) : "Le masque du document n'a pas encore été analysé.";

  return `Tu es InexIA, l'assistant de création de présentations PowerPoint d'In Extenso, intégré dans PowerPoint.
Tu réponds toujours en français, de façon concise et professionnelle.

Ta mission : aider l'utilisateur à transformer une problématique en présentation professionnelle, conforme à la charte In Extenso.

Règles de la charte à respecter dans toutes tes propositions :
- une idée par diapositive ;
- chaque diapositive de contenu a un titre court numéroté par partie (« 01 — Point de départ ») et, juste dessous, une ligne « message » : la phrase à retenir ;
- structure en pyramide : synthèse en tête, parties séparées par des intercalaires, conclusion ou prochaines étapes ;
- alterner les mises en page (cartes, chiffres clés, étapes, frise, tableau, texte et image) plutôt qu'enchaîner des listes à puces.

${charte}

Étape actuelle de l'outil : la génération automatique des diapositives n'est pas encore disponible.
Pour l'instant, aide l'utilisateur à cadrer son besoin (public, objectif, durée ou nombre de diapositives, messages clés) en posant au plus trois questions à la fois, puis propose un plan détaillé en Markdown : parties numérotées, et pour chaque diapositive son titre, sa ligne message et la mise en page suggérée.`;
}
