/**
 * Ce que l'utilisateur d'un volet peut employer. Point unique : quand des connecteurs ou des Skills
 * seront réservés à des personnes ou à des groupes, la règle se posera ici. La liste, l'appel des
 * outils et les Skills passent tous par ces deux fonctions ; le volet sait déjà traiter un refus.
 */

export const mayUseConnector = (c: { enabled: boolean }, sid: string | undefined): boolean => {
  void sid;
  return c.enabled;
};

export const mayUseSkill = (s: { enabled: boolean }, sid: string | undefined): boolean => {
  void sid;
  return s.enabled;
};
