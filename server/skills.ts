import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import type { SkillContent, SkillDef, SkillMissing, SkillSummary } from '../src/skills/types.ts';
import { wantedConnectors } from '../src/skills/services.ts';
import { mayUseConnector, mayUseSkill } from './access.ts';
import { DATA_DIR, readConnectors, readYaml, writeYaml } from './store.ts';
import { APPS, isApp } from '../src/apps/app.ts';
import type { AppId } from '../src/apps/app.ts';

/**
 * Bibliothèque de Skills : skills/<id>/skill.yaml (version en cours) et v0001.yaml… (toutes les
 * versions enregistrées). Un Skill supprimé est mis de côté dans skills-removed/, pas effacé.
 */
const ROOT = 'skills';
const ID = /^[a-z0-9][a-z0-9-]{0,59}$/;
const dir = (id: string) => path.join(DATA_DIR, ROOT, id);

export class SkillError extends Error {
  status: number;
  constructor(status: number, message: string) {
    super(message);
    this.status = status;
  }
}

const str = (v: unknown, max: number) => (typeof v === 'string' ? v.replace(/\r\n/g, '\n').slice(0, max) : '');
const line = (v: unknown, max: number) => str(v, max).replace(/\s+/g, ' ').trim();
const list = (v: unknown, max: number): Record<string, unknown>[] => (Array.isArray(v) ? v.filter((x) => x && typeof x === 'object').slice(0, max) : []);
const slug = (s: string) =>
  s
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, '-')
    .replace(/^-+|-+$/g, '')
    .slice(0, 50)
    .replace(/-+$/, '');
const ids = (v: unknown, all = false): string[] => (Array.isArray(v) ? [...new Set(v.filter((c): c is string => typeof c === 'string' && (/^[\w-]{1,60}$/.test(c) || (all && c === '*'))))].slice(0, 20) : []);
const shortId = () => crypto.randomBytes(4).toString('hex');

/** Identifiants gardés, complétés s'ils manquent, sans doublon. */
function uniqueIds() {
  const seen = new Set<string>();
  return (v: unknown) => {
    let id = line(v, 40).replace(/[^\w-]/g, '');
    if (!id || seen.has(id)) id = shortId();
    seen.add(id);
    return id;
  };
}

/** Contenu reçu de l'administration, ramené aux champs connus et à des tailles raisonnables. */
export function cleanSkill(v: Partial<SkillContent>): SkillContent {
  const name = line(v.name, 80);
  if (!name) throw new SkillError(400, 'Donnez un nom au Skill.');
  const inputId = uniqueIds();
  const sectionId = uniqueIds();
  const slideId = uniqueIds();
  const o = (v.outline ?? {}) as Partial<SkillContent['outline']>;
  const names = new Set<string>();
  const figures = list(v.figures, 400).flatMap((f) => {
    const id = line(f.id, 40);
    if (!id && !line(f.label, 10) && !line(f.formula, 10)) return [];
    if (!/^[a-z_]\w*$/i.test(id)) throw new SkillError(400, `Calcul « ${id || line(f.label, 40)} » : nom invalide (lettres sans accent, chiffres et « _ », sans commencer par un chiffre).`);
    if (names.has(id.toLowerCase())) throw new SkillError(400, `Deux calculs portent le nom « ${id} ».`);
    names.add(id.toLowerCase());
    return [{ id, label: line(f.label, 120) || id, formula: line(f.formula, 1000), format: line(f.format, 20) }];
  });
  // Skills antérieurs à Outlook : PowerPoint
  const app = isApp(v.app) ? v.app : 'powerpoint';
  const slides = app === 'powerpoint';
  return {
    app,
    context: !slides && (v.context === 'mail' || v.context === 'draft' || v.context === 'event') ? v.context : 'any',
    output: !slides && (v.output === 'draft' || v.output === 'invitation') ? v.output : 'answer',
    // Skills antérieurs aux deux types : une trame était déjà imposée
    mode: !slides ? 'free' : v.mode === 'fixed' || v.mode === 'free' ? v.mode : list(o.sections, 1).length ? 'fixed' : 'free',
    name,
    description: line(v.description, 500),
    instructions: str(v.instructions, 60_000).trim(),
    references: list(v.references, 20)
      .map((r) => ({ name: line(r.name, 80) || 'Annexe', text: str(r.text, 60_000).trim() }))
      .filter((r) => r.text),
    inputs: list(v.inputs, 20)
      .map((i) => ({
        id: inputId(i.id),
        label: line(i.label, 120),
        kind: i.kind === 'text' || i.kind === 'connector' || i.kind === 'skill' ? (i.kind as 'text' | 'connector' | 'skill') : ('file' as const),
        accept: line(i.accept, 80),
        hint: line(i.hint, 300),
        connector: i.kind === 'connector' ? line(i.connector, 60) : '',
        skill: i.kind === 'skill' && ID.test(line(i.skill, 60)) ? line(i.skill, 60) : '',
        check: line(i.check, 300),
        // Skills antérieurs : une donnée était seulement obligatoire ou facultative
        missing: i.missing === 'ask' || i.missing === 'skip' || i.missing === 'stop' ? (i.missing as SkillMissing) : i.required === false ? ('skip' as const) : ('ask' as const),
      }))
      .filter((i) => i.label),
    connectors: ids(v.connectors),
    // Activé et coupé à la fois : activé
    connectorsOff: ids(v.connectorsOff, true).filter((c) => !ids(v.connectors).includes(c)),
    web: v.web === 'on' || v.web === 'off' ? v.web : 'user',
    outline: {
      title: line(o.title, 200),
      subtitle: line(o.subtitle, 200),
      agenda: o.agenda !== false,
      closing: o.closing !== false,
      extra: o.extra !== false,
      sections: list(slides ? o.sections : [], 30).map((s) => ({
        id: sectionId(s.id),
        title: line(s.title, 120),
        divider: s.divider !== false,
        slides: list(s.slides, 60).map((x) => ({
          id: slideId(x.id),
          title: line(x.title, 120),
          message: line(x.message, 2000),
          // « balance » : premier nom de l'analyse comparative empilée
          pattern: line(x.pattern, 30).replace(/^balance$/, 'stack') || 'cards',
          content: str(x.content, 3000).trim(),
          required: x.required !== false,
          condition: line(x.condition, 300),
          data: str(x.data, 8000).trim(),
        })),
      })),
    },
    figures,
  };
}

const newUid = () => crypto.randomBytes(16).toString('hex');
/** Skill créé avant les exports : identité tirée de sa première version, toujours la même. */
const uidOf = (id: string, s: SkillDef): string => {
  if (s.uid) return s.uid;
  const first = readYaml<SkillDef | null>(path.join(ROOT, id, 'v0001.yaml'), null);
  return crypto.createHash('sha256').update(`${id} ${first?.updatedAt ?? s.updatedAt} ${first?.name ?? ''}`).digest('hex').slice(0, 32);
};

const read = (id: string): SkillDef | undefined => {
  if (!ID.test(id)) return undefined;
  const s = readYaml<SkillDef | null>(path.join(ROOT, id, 'skill.yaml'), null);
  if (!s?.name) return undefined;
  // Ancien fichier ou fichier retouché à la main : champs manquants complétés
  try {
    return { ...cleanSkill(s), id, enabled: !!s.enabled, code: s.code || '', version: s.version || 1, updatedAt: s.updatedAt || '', updatedBy: s.updatedBy || '', uid: uidOf(id, s), ...(s.source ? { source: s.source } : {}) };
  } catch (e) {
    console.error(`Skill « ${id} » illisible :`, e);
    return undefined;
  }
};

export const summary = (s: SkillDef, admin = false): SkillSummary => ({
  id: s.id,
  app: s.app,
  name: s.name,
  description: s.description,
  enabled: s.enabled,
  version: s.version,
  updatedAt: s.updatedAt,
  updatedBy: s.updatedBy,
  inputs: s.inputs,
  connectors: s.connectors,
  slides: s.outline.sections.reduce((n, x) => n + x.slides.length, 0),
  mode: s.mode,
  output: s.output,
  figures: s.figures.length,
  ...(admin ? { code: s.code } : {}),
});

export function allSkills(): SkillDef[] {
  const root = path.join(DATA_DIR, ROOT);
  if (!fs.existsSync(root)) return [];
  return fs
    .readdirSync(root)
    .flatMap((id) => read(id) ?? [])
    .sort((a, b) => a.name.localeCompare(b.name, 'fr'));
}

export function getSkill(id: string): SkillDef {
  const s = read(id);
  if (!s) throw new SkillError(404, 'Skill introuvable.');
  return s;
}

/**
 * Skill utilisable dans le volet : ouvert à cet utilisateur, ou brouillon dont le code d'essai est
 * donné. Accompagné de ce dont il dépend, avec ce qui n'est pas ouvert à l'utilisateur.
 */
export function usableSkill(id: string, code: string | undefined, sid: string | undefined, app: AppId): SkillDef {
  const s = read(id);
  if (!s || (!mayUseSkill(s, sid, app) && (!s.code || s.code !== code))) throw new SkillError(404, "Ce Skill n'est plus proposé, ou ne vous est pas ouvert.");
  if (s.app !== app) throw new SkillError(404, `Ce Skill est fait pour ${APPS[s.app].name}.`);
  const known = readConnectors().connectors;
  const connectors = wantedConnectors(s).map((c) => {
    const x = known.find((k) => k.id === c);
    return { id: c, name: x?.name ?? c, available: !!x && mayUseConnector(x, sid, app) };
  });
  const skills = [...new Set(s.inputs.filter((i) => i.kind === 'skill' && i.skill && i.skill !== id).map((i) => i.skill))].map((k) => {
    const x = read(k);
    return x && mayUseSkill(x, sid, x.app) ? { id: k, name: x.name, available: true, instructions: x.instructions, references: x.references } : { id: k, name: x?.name ?? k, available: false };
  });
  return { ...s, links: { connectors, skills } };
}

function write(id: string, content: SkillContent, o: { enabled: boolean; code: string; version: number; user: string; uid: string; source?: SkillDef['source'] }): SkillDef {
  const s: SkillDef = { id, ...content, enabled: o.enabled, code: o.code, version: o.version, updatedAt: new Date().toISOString(), updatedBy: o.user, uid: o.uid, ...(o.source ? { source: o.source } : {}) };
  writeYaml(path.join(ROOT, id, `v${String(o.version).padStart(4, '0')}.yaml`), s);
  writeYaml(path.join(ROOT, id, 'skill.yaml'), s);
  return s;
}

type Origin = { uid?: string; source?: SkillDef['source'] };

export function createSkill(v: Partial<SkillContent>, user: string, from: Origin = {}): SkillDef {
  const content = cleanSkill(v);
  const base = slug(content.name) || 'skill';
  let id = base;
  for (let n = 2; fs.existsSync(dir(id)); n++) id = `${base}-${n}`;
  return write(id, content, { enabled: false, code: `essai-${shortId().slice(0, 6)}`, version: 1, user, uid: from.uid || newUid(), source: from.source });
}

/** Enregistre une nouvelle version ; `expected` : version lue par l'administrateur. */
export function updateSkill(id: string, v: Partial<SkillContent> & { enabled?: boolean }, user: string, expected?: number, source?: SkillDef['source']): SkillDef {
  const prev = getSkill(id);
  if (expected !== undefined && expected !== prev.version) throw new SkillError(409, `Ce Skill a été modifié entre-temps (version ${prev.version}, par ${prev.updatedBy}). Rechargez la page.`);
  // L'application se choisit à la création
  return write(id, cleanSkill({ ...v, app: prev.app }), { enabled: v.enabled ?? prev.enabled, code: prev.code || `essai-${shortId().slice(0, 6)}`, version: prev.version + 1, user, uid: prev.uid!, source });
}

/**
 * Skill venu d'un autre environnement. `expected` donné : nouvelle version du même Skill, publié ou
 * brouillon comme avant ; sinon, nouveau Skill en brouillon (avec sa propre identité si elle est déjà prise).
 */
export function importSkill(v: SkillContent, from: Origin, user: string, expected?: number): SkillDef {
  const same = from.uid ? allSkills().find((s) => s.uid === from.uid) : undefined;
  if (expected !== undefined) {
    if (!same) throw new SkillError(404, "Ce Skill n'existe plus ici. Relancez l'import.");
    return updateSkill(same.id, v, user, expected, from.source);
  }
  return createSkill(v, user, same ? { source: from.source } : from);
}

/** Publie ou retire, sans créer de version. */
export function publishSkill(id: string, enabled: boolean): SkillDef {
  const s = { ...getSkill(id), enabled };
  writeYaml(path.join(ROOT, id, 'skill.yaml'), s);
  return s;
}

export function skillVersions(id: string) {
  getSkill(id);
  return fs
    .readdirSync(dir(id))
    .filter((f) => /^v\d+\.yaml$/.test(f))
    .sort()
    .reverse()
    .map((f) => readYaml<SkillDef | null>(path.join(ROOT, id, f), null))
    .filter((s): s is SkillDef => !!s?.name)
    .map((s) => ({ version: s.version, name: s.name, updatedAt: s.updatedAt, updatedBy: s.updatedBy }));
}

/** Reprend une version passée : elle devient une nouvelle version. */
export function restoreSkill(id: string, version: number, user: string): SkillDef {
  const old = readYaml<SkillDef | null>(path.join(ROOT, id, `v${String(version).padStart(4, '0')}.yaml`), null);
  if (!old) throw new SkillError(404, 'Version introuvable.');
  return updateSkill(id, { ...cleanSkill(old), enabled: undefined }, user);
}

export function removeSkill(id: string) {
  getSkill(id);
  const to = path.join(DATA_DIR, 'skills-removed', `${id}-${new Date().toISOString().replace(/[:.]/g, '-')}`);
  fs.mkdirSync(path.dirname(to), { recursive: true });
  fs.renameSync(dir(id), to);
}
