import { figuresText } from './figures';
import type { Need } from './needs';
import type { ServiceGap } from './services';
import type { SkillDef, SkillMissing } from './types';

/** Consignes d'un Skill données au modèle, selon l'étape. */

/** Ce que l'utilisateur peut encore choisir, selon le type de Skill. */
const formText = (s: SkillDef) =>
  s.mode === 'free'
    ? "\nCe Skill est une méthode : ses règles, son vocabulaire et ses calculs s'imposent, mais la forme (nombre de diapositives, ordre, tableaux, graphiques, visuels) est au choix de l'utilisateur. Suis ce qu'il demande."
    : "\nCe Skill est une restitution imposée : diapositives, ordre, tableaux et graphiques sont fixés et posés par l'application. Tu n'écris que les commentaires laissés libres. Si l'utilisateur demande une autre forme, dis-lui que ce Skill la fixe et qu'il peut retoucher les diapositives une fois créées.";

const FRAME = `Un Skill est une méthode préparée par un administrateur d'In Extenso. Suis ses consignes et ses règles de fond : elles priment sur tes habitudes (structure, vocabulaire, ton, contrôles).
Il a pu être écrit pour un autre assistant. Tu n'exécutes pas de script et tu n'écris pas de fichier : ce que le Skill confie à un script ou à un « agent PPT » est fait par l'application (calculs, charte, mise en page). Ne parle pas de ces scripts à l'utilisateur.
Le Skill ne change ni le format de réponse demandé, ni les marqueurs, ni la règle de ne jamais inventer un chiffre.`;

const CHAT_REFS = 40_000;
const WRITE_REFS = 14_000;

const refs = (s: SkillDef, max: number) => {
  let left = max;
  const out: string[] = [];
  // Méthodes des autres Skills dont celui-ci dépend : données comme des annexes
  const linked = (s.links?.skills ?? []).filter((k) => k.available).flatMap((k) => [{ name: `Skill « ${k.name} »`, text: k.instructions ?? '' }, ...(k.references ?? []).map((r) => ({ name: `${k.name} : ${r.name}`, text: r.text }))]);
  for (const r of [...s.references, ...linked.filter((x) => x.text.trim())]) {
    if (left < 300) break;
    const t = r.text.slice(0, left);
    left -= t.length;
    out.push(`### ${r.name}\n${t}${t.length < r.text.length ? '\n…(suite non reprise)' : ''}`);
  }
  return out.length ? `\n\nAnnexes du Skill :\n${out.join('\n\n')}` : '';
};

const block = (s: SkillDef, max: number) => `<skill nom="${s.name.replace(/"/g, "'")}">\n${s.description ? `${s.description}\n\n` : ''}${s.instructions}${refs(s, max)}\n</skill>`;

const IF_MISSING: Record<SkillMissing, string> = {
  ask: "si elle manque, l'application demande à l'utilisateur de la fournir ou de continuer sans",
  skip: 'si elle manque, continue et signale-le',
  stop: "indispensable : l'application ne crée rien sans elle",
};

/** Données attendues et leur état, constaté par le code. */
function inputsText(needs: Need[], offline: ServiceGap[], web: SkillDef['web']): string {
  const lines = needs.map(({ input: i, ok, offline: off, absent }) => {
    const how = i.kind === 'text' ? 'information à demander si elle manque dans la conversation' : i.kind === 'file' ? 'fichier à joindre' : absent ? `${absent} n'est PAS OUVERT à cet utilisateur (droit à demander à l'administrateur)` : off ? `connecteur ${off.name} NON utilisable` : 'à lire avec le connecteur';
    return `- ${i.label}${i.hint ? ` (${i.hint})` : ''} — ${ok && !(i.kind === 'text' && !i.check) ? i.kind === 'skill' ? 'méthode donnée en annexe' : 'DÉJÀ LÀ' : `${how} ; ${IF_MISSING[i.missing]}`}`;
  });
  for (const g of offline) lines.push(`- Connecteur ${g.name} : ${g.state === 'absent' ? "non ouvert à cet utilisateur ; ne lui propose pas de s'y connecter, l'accès se demande à l'administrateur" : "l'utilisateur n'y est pas connecté ; l'application lui affiche un bouton « Se connecter »"}.`);
  if (web === 'off') lines.push('- Recherche web : coupée par ce Skill. N\'apporte aucun fait extérieur aux données fournies.');
  return lines.length ? `\n\nDonnées attendues :\n${lines.join('\n')}` : '';
}

export function skillChatPrompt(s: SkillDef, needs: Need[], offline: ServiceGap[] = []): string {
  return `## Skill choisi par l'utilisateur
${FRAME}${formText(s)}

${block(s, CHAT_REFS)}${inputsText(needs, offline, s.web)}${figuresText(s)}

Déroulé avec un Skill :
- S'il manque de quoi commencer (quel dossier, quelle période, quel sujet), demande-le en un seul message court, et attends.
- Sinon, lis tout ce que tu peux lire, puis déclenche le plan, sans demander d'autre confirmation. L'application contrôle elle-même les données : s'il en manque une, elle affiche à l'utilisateur ce qui manque et ses choix (se connecter, réessayer, joindre un fichier, saisir la valeur, continuer sans) avant de créer. Ne pose donc pas ces questions toi-même et n'annonce pas que la présentation est prête.
- Un outil en échec ne bloque pas les autres lectures. Ne remplace jamais une donnée absente par une estimation.
${s.figures.length ? "- Les calculs du Skill sont faits par l'application dès que les données sont là (classeur joint, ou balance lue par un connecteur, un appel par exercice, sans filtre) : ne refais pas ces calculs et ne recopie pas les tableaux dans ta réponse.\n" : ''}- Signale en une ou deux phrases les contrôles en écart et ce que tu n'as pas pu obtenir.`;
}

const CONTEXT_TEXT = { any: '', mail: 'un mail ouvert ou désigné par l\'utilisateur', draft: 'un brouillon en cours de rédaction', event: 'un rendez-vous ouvert' };
const OUTPUT_TEXT = { answer: 'une réponse dans le volet', draft: "un brouillon, avec l'outil « proposer_brouillon »", invitation: "une invitation, avec l'outil « proposer_rendez_vous »" };
const MAIL_FRAME = `Un Skill est une méthode préparée par un administrateur d'In Extenso. Suis ses consignes et ses règles de fond : elles priment sur tes habitudes (structure, vocabulaire, ton, contrôles).
Le Skill ne change ni tes règles de sécurité, ni la règle de ne jamais inventer un fait, une date ou un montant.`;

/** Skill Outlook : s'applique à ce qui est ouvert, et produit une réponse, un brouillon ou une invitation. */
export const skillMailPrompt = (s: SkillDef, needs: Need[], offline: ServiceGap[] = []): string => `## Skill choisi par l'utilisateur
${MAIL_FRAME}

${block(s, CHAT_REFS)}${inputsText(needs, offline, s.web).replace("l'application ne crée rien sans elle", 'ne produis rien sans elle')}${figuresText(s)}

Résultat attendu : ${OUTPUT_TEXT[s.output]}.${CONTEXT_TEXT[s.context] ? ` Il s'applique à ${CONTEXT_TEXT[s.context]} : si rien de tel n'est disponible, demande à l'utilisateur de l'ouvrir ou de dire lequel, sans rien produire.` : ''}
S'il manque une donnée à demander, pose la question en un seul message court avant de produire le résultat.`;

export const skillPlanPrompt = (s: SkillDef, missing = '') => `

Skill à appliquer.
${FRAME}${formText(s)}

${block(s, CHAT_REFS)}

${s.mode === 'free' ? "Le plan applique les règles de fond de ce Skill ; la demande de l'utilisateur décide de la forme." : 'Le plan suit ce Skill : ses diapositives, leur ordre, leurs conditions et ses commentaires types passent avant les règles générales ci-dessus (volume, variété des modèles, structure en pyramide).'} Ce qui est omis faute de données est signalé dans « notes ».${missing ? `\nDonnées non obtenues, à ne pas inventer : ${missing}.` : ''}${figuresText(s)}`;

/** Pour la rédaction d'une diapositive : les règles de fond, sans la collecte. */
export const skillWritePrompt = (s: SkillDef) => `Méthode à suivre (Skill « ${s.name} »).
${FRAME}

${block(s, WRITE_REFS)}${figuresText(s)}

Fin de la méthode. Échanges avec l'utilisateur :
`;
