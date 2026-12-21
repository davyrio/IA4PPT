import { readOpenDocument } from './file';
import { readPackage } from '../template/ooxml';
import { buildProfile, finalize } from '../template/classify';
import { getCachedProfile, saveProfile } from '../template/cache';
import { REVIEW_VERSION } from '../template/review';
import { TemplateProfile } from '../template/profile';

export type TemplateState =
  | { status: 'loading' }
  | { status: 'unavailable'; reason: string }
  | { status: 'error'; error: string }
  | { status: 'ready'; profile: TemplateProfile; source: 'document' | 'sample'; fromCache: boolean; readMs: number };

const inPowerPoint = () => typeof Office !== 'undefined' && Office.context?.host === Office.HostType.PowerPoint;

/** En développement, hors de PowerPoint : « ?sample=template.potx » charge un fichier d'exemple. */
function devSample(): string | null {
  if (!import.meta.env.DEV) return null;
  return new URLSearchParams(location.search).get('sample');
}

async function readBytes(): Promise<{ bytes: Uint8Array | ArrayBuffer; source: 'document' | 'sample' } | { reason: string }> {
  if (inPowerPoint()) {
    try {
      return { bytes: (await readOpenDocument()).bytes, source: 'document' };
    } catch (e) {
      // Lecture du fichier refusée par PowerPoint (erreur interne, fichier déjà ouvert par une
      // lecture précédente…) : le masque est relu depuis l'export d'une diapositive, qui l'embarque
      const bytes = await masterFromSlideExport().catch(() => undefined);
      if (bytes) return { bytes, source: 'document' };
      throw e;
    }
  }
  const sample = devSample();
  if (sample) {
    const res = await fetch(`/__diag/sample?file=${encodeURIComponent(sample)}`);
    if (!res.ok) throw new Error(`Échantillon « ${sample} » introuvable`);
    return { bytes: await res.arrayBuffer(), source: 'sample' };
  }
  return { reason: 'Hors de PowerPoint' };
}

/** Paquet d'une diapositive exportée : il contient son masque, ses dispositions et le thème. */
async function masterFromSlideExport(): Promise<Uint8Array | undefined> {
  const b64 = await PowerPoint.run(async (ctx) => {
    const slides = ctx.presentation.slides.load('items/id');
    await ctx.sync();
    if (!slides.items.length) return undefined;
    const r = slides.items[0].exportAsBase64();
    await ctx.sync();
    return r.value;
  });
  if (!b64) return undefined;
  const bin = atob(b64);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
  return out;
}

/**
 * Rattache chaque disposition à son identifiant PowerPoint : même masque, même position,
 * et on vérifie que le nom concorde (sinon on cherche par nom).
 */
async function attachLayoutIds(profile: TemplateProfile): Promise<TemplateProfile> {
  return PowerPoint.run(async (ctx) => {
    const masters = ctx.presentation.slideMasters;
    masters.load('items/id,items/name');
    await ctx.sync();
    const master = masters.items[profile.master.index] ?? masters.items[0];
    if (!master) return profile;
    master.layouts.load('items/id,items/name');
    await ctx.sync();
    const api = master.layouts.items;
    let mismatches = 0;
    const layouts = profile.layouts.map((l) => {
      const byIndex = api[l.index];
      const match = byIndex?.name === l.name ? byIndex : api.find((a) => a.name === l.name);
      if (!match) mismatches++;
      return { ...l, layoutId: match?.id };
    });
    const warnings = mismatches
      ? [...profile.warnings, { action: 'report' as const, text: `${mismatches} dispositions n'ont pas été retrouvées dans PowerPoint : elles ne seront pas utilisées.` }]
      : profile.warnings;
    return { ...profile, master: { ...profile.master, id: master.id }, layouts, warnings };
  });
}

/** Une relecture IA faite avec d'anciennes consignes est oubliée : elle sera refaite. */
function withCurrentReview(p: TemplateProfile): TemplateProfile {
  if (p.review.status === 'pending' || p.review.version === REVIEW_VERSION) return p;
  return { ...p, review: { status: 'pending', remarks: [], corrections: [] } };
}

/**
 * Lit le masque du document ouvert et en tire le profil de charte (depuis le cache si le
 * masque n'a pas changé). `reanalyse` recalcule tout, en conservant les corrections manuelles.
 */
export async function loadTemplate({ reanalyse = false } = {}): Promise<TemplateState> {
  const t = performance.now();
  try {
    const read = await readBytes();
    if ('reason' in read) return { status: 'unavailable', reason: read.reason };
    const pkg = await readPackage(read.bytes);
    const cached = getCachedProfile(pkg.fingerprint);
    // Profil en cache : on recalcule quand même zones, cadre et alertes (règles à jour, coût nul)
    let profile = cached && !reanalyse ? finalize(withCurrentReview(cached)) : buildProfile(pkg, { overrides: cached?.overrides });
    if (!cached || reanalyse) saveProfile(profile);
    if (read.source === 'document') profile = await attachLayoutIds(profile);
    return { status: 'ready', profile, source: read.source, fromCache: !!cached && !reanalyse, readMs: Math.round(performance.now() - t) };
  } catch (e) {
    return { status: 'error', error: e instanceof Error ? e.message : String(e) };
  }
}
