import type { AppId } from '../src/apps/app.ts';

/**
 * Ce que l'utilisateur d'un volet peut employer. Point unique : quand des connecteurs ou des Skills
 * seront réservés à des personnes ou à des groupes, la règle se posera ici. L'application du volet
 * (PowerPoint, Outlook) en fait déjà partie. La liste, l'appel des
 * outils et les Skills passent tous par ces deux fonctions ; le volet sait déjà traiter un refus.
 */

export const mayUseConnector = (c: { enabled: boolean; apps?: AppId[] }, sid: string | undefined, app: AppId): boolean => {
  void sid;
  return c.enabled && (!c.apps || c.apps.includes(app));
};

export const mayUseSkill = (s: { enabled: boolean; app: AppId }, sid: string | undefined, app: AppId): boolean => {
  void sid;
  return s.enabled && s.app === app;
};
