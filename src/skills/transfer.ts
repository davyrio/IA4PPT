import type { SkillContent } from './types';

/**
 * Skill InexIA transporté d'un environnement à l'autre (poste, dev, production) : un fichier JSON.
 * Ni code d'essai, ni nom d'administrateur, ni adresse de connecteur ; toujours relu et nettoyé à l'arrivée.
 */
export const PACKAGE_FORMAT = 'inexia-skill';
/** À augmenter quand un fichier ne peut plus être compris par une version antérieure de l'application. */
export const PACKAGE_VERSION = 2;
/** Un Skill PowerPoint reste lisible par une version qui ne connaît que PowerPoint. */
export const packageVersionOf = (s: Pick<SkillContent, 'app'>) => (s.app === 'powerpoint' ? 1 : PACKAGE_VERSION);

/** Élément dont le Skill dépend, à retrouver dans l'environnement d'arrivée. */
export interface PackageRef {
  id: string;
  name: string;
  uid?: string;
}

export interface SkillPackage {
  format: typeof PACKAGE_FORMAT;
  formatVersion: number;
  exportedAt: string;
  /** Identité du Skill, la même dans tous les environnements */
  uid: string;
  /** Version dans l'environnement de départ */
  version: number;
  requires: { connectors: PackageRef[]; skills: PackageRef[] };
  skill: SkillContent;
}

/** Correspondances choisies à l'import : identifiant de départ → identifiant d'ici. */
export interface ImportMap {
  connectors: Record<string, string>;
  skills: Record<string, string>;
}

export interface ImportPreview {
  skill: SkillContent;
  version: number;
  exportedAt: string;
  /** Même Skill déjà présent ici */
  existing?: { id: string; name: string; version: number; enabled: boolean; /** Version de départ du dernier import */ source?: number; /** Modifié ici depuis cet import, ou jamais importé */ edited: boolean };
  connectors: (PackageRef & { match: string })[];
  skills: (PackageRef & { match: string })[];
  /** Choix possibles ici */
  here: { connectors: PackageRef[]; skills: PackageRef[] };
}

const fold = (s: string) => s.normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().trim();

/** Correspondance proposée : même identité, sinon même identifiant et même nom, sinon nom seul s'il est unique. */
export function matchRef(ref: PackageRef, here: PackageRef[], trustId: boolean): string {
  const byUid = ref.uid && here.find((x) => x.uid === ref.uid);
  if (byUid) return byUid.id;
  const named = here.filter((x) => fold(x.name) === fold(ref.name));
  return (named.find((x) => x.id === ref.id) ?? (named.length === 1 ? named[0] : undefined) ?? (trustId ? here.find((x) => x.id === ref.id) : undefined))?.id ?? '';
}

/** Identifiants de départ remplacés par ceux d'ici ; sans correspondance, gardés tels quels (signalés à l'usage). */
export function remap(s: SkillContent, map: ImportMap): SkillContent {
  const c = (id: string) => map.connectors[id] || id;
  return {
    ...s,
    connectors: [...new Set(s.connectors.map(c))],
    connectorsOff: [...new Set(s.connectorsOff.map(c))],
    inputs: s.inputs.map((i) => (i.kind === 'connector' ? { ...i, connector: c(i.connector) } : i.kind === 'skill' ? { ...i, skill: map.skills[i.skill] || i.skill } : i)),
  };
}

export const packageName = (id: string, version: number) => `${id}-v${version}.inexia-skill.json`;
