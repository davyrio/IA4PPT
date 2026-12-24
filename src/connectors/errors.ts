/** Causes d'échec d'un appel à un connecteur : ce que l'on dit à l'utilisateur et ce que doit faire l'IA. */
export type FailCause = 'login' | 'rights' | 'params' | 'busy' | 'down' | 'none';

export function failCause(text: string, status = 0): FailCause {
  const http = status || Number(/\b(?:HTTP|r[ée]pondu|status)\D{0,3}([45]\d\d)\b/i.exec(text)?.[1] ?? 0);
  if (http === 429 || /too many requests|rate.?limit|limite de d[ée]bit/i.test(text)) return 'busy';
  if (http === 401) return 'login';
  if (http === 403 || /sufficient rights|not authorized|forbidden|non autoris[ée]|droits insuffisants|doesn't have access|does not have access/i.test(text)) return 'rights';
  if (http === 404) return 'none';
  if (http >= 500 || /timeout|timed out|aborted due|fetch failed|failed to fetch|econn|injoignable|r[ée]ponse vide|network/i.test(text)) return 'down';
  return 'params';
}

/** Pour l'utilisateur, à la suite du nom du connecteur. */
export const CAUSE_TEXT: Record<FailCause, string> = {
  login: 'connexion expirée',
  rights: 'accès refusé à ces données (droits ou abonnement)',
  params: 'demande mal formulée par l\'IA',
  busy: 'trop de demandes à la fois',
  down: 'service indisponible',
  none: 'donnée introuvable',
};

/** Pour l'IA : corriger, passer à autre chose ou s'arrêter, au lieu de réessayer au hasard. */
export const CAUSE_ADVICE: Record<FailCause, string> = {
  login: "Ne rappelle pas ce connecteur : invite l'utilisateur à se reconnecter depuis le menu « + » › Connecteurs.",
  rights: "Ne refais pas cet appel. Utilise une autre source si elle donne la même donnée, sinon continue sans elle : l'application la signale à l'utilisateur.",
  params: 'Relis le message, corrige les paramètres (valeurs admises, formats) et refais cet appel une seule fois.',
  busy: "Le connecteur est saturé malgré un nouvel essai. Continue avec ce qui est lu.",
  down: "Le service ne répond pas malgré un nouvel essai. Ne rappelle pas cet outil dans cette réponse ; continue avec ce qui est lu, l'application propose à l'utilisateur de réessayer.",
  none: "La donnée n'existe pas à cette adresse. Vérifie l'identifiant et la période une seule fois, sinon continue sans elle.",
};
