import { matchRef, PACKAGE_FORMAT, PACKAGE_VERSION, packageVersionOf, remap } from '../src/skills/transfer.ts';
import type { ImportMap, ImportPreview, PackageRef, SkillPackage } from '../src/skills/transfer.ts';
import { wantedConnectors } from '../src/skills/services.ts';
import type { SkillDef } from '../src/skills/types.ts';
import { allSkills, cleanSkill, getSkill, importSkill, SkillError } from './skills.ts';
import { readConnectors } from './store.ts';

/** Export et import d'un Skill entre environnements. */

const connectorsHere = (): PackageRef[] => readConnectors().connectors.map((c) => ({ id: c.id, name: c.name }));

export function exportSkill(id: string): SkillPackage {
  const s = getSkill(id);
  const known = connectorsHere();
  const ids = [...new Set([...wantedConnectors(s), ...s.connectorsOff.filter((c) => c !== '*')])];
  const skills = [...new Set(s.inputs.filter((i) => i.kind === 'skill' && i.skill).map((i) => i.skill))];
  const all = allSkills();
  return {
    format: PACKAGE_FORMAT,
    formatVersion: packageVersionOf(s),
    exportedAt: new Date().toISOString(),
    uid: s.uid!,
    version: s.version,
    requires: {
      connectors: ids.map((c) => ({ id: c, name: known.find((k) => k.id === c)?.name ?? c })),
      skills: skills.map((k) => {
        const x = all.find((y) => y.id === k);
        return { id: k, name: x?.name ?? k, ...(x ? { uid: x.uid } : {}) };
      }),
    },
    skill: cleanSkill(s),
  };
}

/** Fichier reçu : jamais cru sur parole, chaque champ est contrôlé. */
export function readPackage(v: unknown): SkillPackage {
  const p = (v && typeof v === 'object' ? v : {}) as Partial<SkillPackage>;
  if (p.format !== PACKAGE_FORMAT || !p.skill || typeof p.skill !== 'object') throw new SkillError(400, "Ce fichier n'est pas un Skill exporté d'InexIA.");
  if (typeof p.formatVersion !== 'number' || p.formatVersion > PACKAGE_VERSION) throw new SkillError(400, "Ce Skill vient d'une version plus récente d'InexIA : mettez d'abord cette application à jour.");
  const refs = (l: unknown): PackageRef[] =>
    (Array.isArray(l) ? l : []).slice(0, 50).flatMap((r) => {
      const id = String(r?.id ?? '').slice(0, 60);
      return /^[\w-]+$/.test(id) ? [{ id, name: String(r.name ?? id).slice(0, 120), ...(typeof r.uid === 'string' ? { uid: r.uid.slice(0, 40) } : {}) }] : [];
    });
  return {
    format: PACKAGE_FORMAT,
    formatVersion: p.formatVersion,
    exportedAt: String(p.exportedAt ?? '').slice(0, 30),
    uid: typeof p.uid === 'string' && /^[a-f0-9]{16,40}$/.test(p.uid) ? p.uid : '',
    version: Number.isInteger(p.version) && p.version! > 0 ? p.version! : 1,
    requires: { connectors: refs(p.requires?.connectors), skills: refs(p.requires?.skills) },
    skill: cleanSkill(p.skill),
  };
}

export function previewImport(v: unknown): ImportPreview {
  const p = readPackage(v);
  const all = allSkills();
  const old = p.uid ? all.find((s) => s.uid === p.uid) : undefined;
  const here = { connectors: connectorsHere(), skills: all.filter((s) => s !== old).map((s) => ({ id: s.id, name: s.name, uid: s.uid })) };
  return {
    skill: p.skill,
    version: p.version,
    exportedAt: p.exportedAt,
    ...(old ? { existing: { id: old.id, name: old.name, version: old.version, enabled: old.enabled, source: old.source?.version, edited: !old.source } } : {}),
    connectors: p.requires.connectors.map((r) => ({ ...r, match: matchRef(r, here.connectors, true) })),
    // L'identifiant d'un Skill vient de son nom de départ : seul, il ne prouve rien
    skills: p.requires.skills.map((r) => ({ ...r, match: matchRef(r, here.skills, false) })),
    here,
  };
}

/** `expected` : version d'ici vue par l'administrateur, pour mettre à jour ; absente : nouveau Skill. */
export function runImport(v: unknown, map: Partial<ImportMap>, user: string, expected?: number): SkillDef {
  const p = readPackage(v);
  const here = { connectors: new Set(connectorsHere().map((c) => c.id)), skills: new Set(allSkills().map((s) => s.id)) };
  const only = (m: unknown, ok: Set<string>) => Object.fromEntries(Object.entries((m ?? {}) as Record<string, string>).filter(([, to]) => ok.has(to)));
  const content = remap(p.skill, { connectors: only(map.connectors, here.connectors), skills: only(map.skills, here.skills) });
  return importSkill(content, { uid: p.uid, source: { version: p.version, exportedAt: p.exportedAt } }, user, expected);
}
