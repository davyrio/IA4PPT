/**
 * Du XML du masque au profil de charte.
 *
 * Principe : la structure décide, jamais le nom. Les noms de dispositions et de zones sont
 * trompeurs dans les masques réels (« Illustration gauche » sans image, « Disposition
 * personnalisée » qui est un intercalaire…). Le type OOXML standard (title, secHead…) sert
 * seulement d'indice quand il est renseigné.
 */
import { EMU_PER_CM, OoxmlLayout, OoxmlMaster, OoxmlPackage } from './ooxml';
import {
  contrast,
  isBrandTheme,
  Decoration,
  LayoutInfo,
  luminance,
  Palette,
  RawZone,
  Rect,
  roleLabel,
  RoleId,
  saturation,
  Swatch,
  TemplateProfile,
  TemplateReview,
  zoneLabel,
  Warning,
  Zone,
} from './profile';

const FOOTER = new Set(['dt', 'ftr', 'sldNum', 'hdr']);
const TITLE = new Set(['title', 'ctrTitle']);
const PICTURE = new Set(['pic', 'clipArt', 'media']);
const FOOTER_KEY: Record<string, string> = { ftr: 'footer', sldNum: 'slideNumber', dt: 'dateFooter', hdr: 'header' };

const cm = (emu: number) => Math.round((emu / EMU_PER_CM) * 100) / 100;
const isDigits = (s: string) => /^\s*\d{1,3}\s*$/.test(s);
const bottom = (r: Rect) => r.y + r.h;
const right = (r: Rect) => r.x + r.w;
const overlapX = (a: Rect, b: Rect) => Math.max(0, Math.min(right(a), right(b)) - Math.max(a.x, b.x));

interface Geometry {
  W: number;
  H: number;
}

const areaOf = (r: Rect, g: Geometry) => (r.w * r.h) / (g.W * g.H);

// ---------- couleurs du thème ----------

function makeResolver(master: OoxmlMaster) {
  const theme = master.theme?.colors ?? {};
  return (value?: string): string | undefined => {
    if (!value) return undefined;
    if (value.startsWith('#')) return value.length === 7 ? value : undefined;
    const key = value.replace('scheme:', '');
    const mapped = master.clrMap[key] ?? key;
    const hex = theme[mapped];
    return hex ? `#${hex.toUpperCase()}` : undefined;
  };
}

// ---------- lecture d'une disposition ----------

interface Analysed {
  layout: OoxmlLayout;
  raw: RawZone[];
  decorations: Decoration[];
  background?: string;
  /** Plus grand aplat (part de la surface) et sa couleur */
  fillCover: number;
  fillColor?: string;
  /** Plus grande image décorative (part de la surface) */
  pictureCover: number;
  textDecorations: number;
}

function analyse(layout: OoxmlLayout, g: Geometry, resolve: (v?: string) => string | undefined): Analysed {
  const raw: RawZone[] = layout.placeholders
    .filter((p) => p.box)
    .map((p) => ({
      idx: p.idx,
      type: p.type,
      name: p.name,
      box: { x: cm(p.box!.x), y: cm(p.box!.y), w: cm(p.box!.w), h: cm(p.box!.h) },
      sample: p.sampleText,
    }));

  const decorations: Decoration[] = [];
  let textDecorations = 0;
  for (const d of layout.decorations) {
    if (!d.box) continue;
    const box = { x: cm(d.box.x), y: cm(d.box.y), w: cm(d.box.w), h: cm(d.box.h) };
    // Formes posées hors de la diapositive (notes de conception du masque) : ignorées
    if (box.x >= g.W || right(box) <= 0 || box.y >= g.H || bottom(box) <= 0) continue;
    const color = resolve(d.fill);
    const kind: Decoration['kind'] =
      d.kind === 'pic' ? 'picture' : d.kind === 'cxnSp' ? 'line' : d.kind === 'sp' && color ? 'fill' : d.kind === 'sp' && d.text ? 'text' : 'other';
    if (kind === 'text') textDecorations++;
    decorations.push({ kind, box, color });
  }

  // Surface visible d'une forme, rognée aux bords de la diapositive
  const visible = (r: Rect) => {
    const w = Math.max(0, Math.min(right(r), g.W) - Math.max(r.x, 0));
    const h = Math.max(0, Math.min(bottom(r), g.H) - Math.max(r.y, 0));
    return (w * h) / (g.W * g.H);
  };
  let fillCover = 0;
  let fillColor: string | undefined;
  let pictureCover = 0;
  for (const d of decorations) {
    const a = visible(d.box);
    if (d.kind === 'fill' && a > fillCover) {
      fillCover = a;
      fillColor = d.color;
    }
    if (d.kind === 'picture') pictureCover = Math.max(pictureCover, a);
  }
  return { layout, raw, decorations, background: resolve(layout.background), fillCover, fillColor, pictureCover, textDecorations };
}

// ---------- rôle ----------

function classify(a: Analysed, g: Geometry): { role: RoleId; reason: string } {
  const std = a.layout.type;
  const zones = a.raw.filter((z) => !FOOTER.has(z.type));
  const title = zones.find((z) => TITLE.has(z.type));
  const pictures = zones.filter((z) => PICTURE.has(z.type) && areaOf(z.box, g) >= 0.03);
  const texts = zones.filter((z) => z !== title && !PICTURE.has(z.type));
  const digit = texts.find((z) => isDigits(z.sample));
  const main = texts.filter((z) => z !== digit && areaOf(z.box, g) >= 0.06);
  const hasFooter = a.raw.some((z) => FOOTER.has(z.type));

  if (std === 'vertTx' || std === 'vertTitleAndTx') return { role: 'other', reason: 'Texte vertical' };

  if (!title && !texts.length && !pictures.length) {
    if (a.fillCover >= 0.5 || a.pictureCover >= 0.1 || a.textDecorations)
      return { role: 'closing', reason: 'Aucune zone à remplir, décor plein cadre' };
    return { role: 'blank', reason: 'Aucune zone, aucun décor' };
  }
  if (!title) {
    if (texts.some((z) => z.box.h >= 0.5 * g.H)) return { role: 'quote', reason: 'Pas de titre, colonnes de texte sur toute la hauteur' };
    return { role: 'other', reason: 'Pas de zone de titre' };
  }
  if (std === 'title' || title.type === 'ctrTitle') return { role: 'cover', reason: 'Titre centré de diapositive de titre' };
  if (pictures.length >= 2) return { role: 'gallery', reason: `${pictures.length} zones d'image` };
  if (pictures.length === 1 && areaOf(pictures[0].box, g) >= 0.12) {
    const left = pictures[0].box.x + pictures[0].box.w / 2 < g.W / 2;
    return { role: left ? 'imageLeft' : 'imageRight', reason: `Grande zone d'image à ${left ? 'gauche' : 'droite'}` };
  }
  if (digit) {
    if (digit.box.w < 0.1 * g.W) return { role: 'agenda', reason: 'Colonne étroite de numéros à côté d’une liste' };
    if (a.fillCover >= 0.6 || std === 'secHead') return { role: 'section', reason: 'Numéro de partie sur aplat plein cadre' };
    if (a.fillCover >= 0.1) return { role: 'subsection', reason: 'Numéro de partie sur un bandeau partiel' };
    return { role: 'section', reason: 'Titre et numéro de partie' };
  }
  if (std === 'secHead') return { role: 'section', reason: 'En-tête de section (type standard)' };
  if (!hasFooter && !main.length && (a.fillCover >= 0.5 || a.pictureCover >= 0.3))
    return { role: 'cover', reason: 'Sans pied de page, grand aplat ou illustration, titre et zone courte' };
  if (main.length >= 2) {
    const cols = [...main].sort((p, q) => p.box.x - q.box.x);
    const widths = cols.map((z) => z.box.w);
    const sameWidth = Math.max(...widths) / Math.min(...widths) <= 1.25;
    const sameTop = Math.max(...cols.map((z) => z.box.y)) - Math.min(...cols.map((z) => z.box.y)) <= 1.5;
    const sideBySide = cols.every((z, i) => i === 0 || z.box.x >= right(cols[i - 1].box) - 0.2);
    if (sameWidth && sameTop && sideBySide) return { role: 'columns', reason: `${cols.length} colonnes de même largeur` };
    return { role: 'other', reason: 'Plusieurs zones de texte de tailles différentes' };
  }
  if (main.length === 1) {
    if (main[0].box.w >= 0.6 * g.W) return { role: 'content', reason: 'Une grande zone de texte pleine largeur' };
    return { role: 'other', reason: 'Zone de texte étroite' };
  }
  return { role: 'titleOnly', reason: 'Titre sans zone de contenu' };
}

// ---------- zones sémantiques ----------

function assignZones(raw: RawZone[], role: RoleId, g: Geometry): Zone[] {
  const out: Zone[] = [];
  const used = new Set<RawZone>();
  const put = (z: RawZone | undefined, key: string) => {
    if (!z || used.has(z)) return;
    used.add(z);
    out.push({ ...z, key, kind: PICTURE.has(z.type) ? 'picture' : 'text' });
  };

  for (const z of raw) if (FOOTER.has(z.type)) put(z, FOOTER_KEY[z.type] ?? z.type);
  const free = () => raw.filter((z) => !used.has(z));
  put(raw.find((z) => TITLE.has(z.type)), 'title');
  const texts = () => free().filter((z) => !PICTURE.has(z.type)).sort((p, q) => p.box.y - q.box.y || p.box.x - q.box.x);
  const pics = () => free().filter((z) => PICTURE.has(z.type)).sort((p, q) => p.box.x - q.box.x || p.box.y - q.box.y);
  const largest = (zs: RawZone[]) => [...zs].sort((p, q) => q.box.w * q.box.h - p.box.w * p.box.h)[0];
  /** Zone courte au-dessus d'une autre (sous-titre) */
  const shortAbove = (ref: Rect | undefined, minWidth = 0) =>
    texts().find((z) => z.box.h <= 2.5 && z.box.w >= minWidth && (!ref || bottom(z.box) <= ref.y + 0.3));

  switch (role) {
    case 'cover':
      put(texts()[0], 'subtitle');
      break;
    case 'section':
    case 'subsection':
      put(texts().find((z) => isDigits(z.sample)), 'number');
      put(texts()[0], 'subtitle');
      break;
    case 'agenda':
      put(texts().find((z) => isDigits(z.sample)), 'numbers');
      put(largest(texts()), 'items');
      break;
    case 'content': {
      const body = largest(texts());
      put(shortAbove(body?.box), 'subtitle');
      put(body, 'body');
      break;
    }
    case 'imageLeft':
    case 'imageRight': {
      put(pics()[0], 'image');
      const body = largest(texts());
      put(shortAbove(body?.box), 'subtitle');
      put(body, 'body');
      break;
    }
    case 'columns': {
      const bodies = texts()
        .filter((z) => areaOf(z.box, g) >= 0.06)
        .sort((p, q) => p.box.x - q.box.x);
      bodies.forEach((b, i) => {
        const heading = texts().find((z) => !bodies.includes(z) && z.box.h <= 2.5 && bottom(z.box) <= b.box.y + 0.3 && overlapX(z.box, b.box) >= 0.5 * b.box.w);
        put(heading, `heading${i + 1}`);
        put(b, `body${i + 1}`);
      });
      put(shortAbove(bodies[0]?.box, 0.6 * g.W), 'subtitle');
      break;
    }
    case 'gallery': {
      const images = pics();
      images.forEach((p, i) => {
        put(p, `image${i + 1}`);
        put(texts().find((z) => z.box.y >= bottom(p.box) - 0.3 && overlapX(z.box, p.box) >= 0.5 * p.box.w), `caption${i + 1}`);
      });
      put(shortAbove(images[0]?.box, 0.6 * g.W), 'subtitle');
      break;
    }
    case 'quote':
      for (const z of texts().sort((p, q) => p.box.x - q.box.x)) {
        const s = z.sample;
        const key = /\bLI\b|liste|puce/i.test(s) ? 'list' : /chiffre|kpi|nombre/i.test(s) ? 'figure' : /verbatim|citation|quote/i.test(s) ? 'quote' : '';
        if (key && !out.some((o) => o.key === key)) put(z, key);
      }
      break;
  }
  texts().forEach((z, i) => put(z, `text${i + 1}`));
  pics().forEach((z, i) => put(z, `image${i + 1}`));
  return out;
}

// ---------- palette ----------

function buildPalette(theme: Record<string, string>, layouts: LayoutInfo[]): Palette {
  const text = theme.dk1 && contrast(theme.dk1, theme.lt1 ?? '#FFFFFF') >= 4.5 ? theme.dk1 : '#000000';
  const background = theme.lt1 ?? '#FFFFFF';

  const order: string[] = [];
  const push = (hex?: string) => hex && !order.includes(hex) && hex !== text && hex !== background && order.push(hex);
  // Les couleurs des intercalaires d'abord : c'est la palette réellement utilisée par la charte
  for (const role of ['section', 'subsection', 'cover'] as RoleId[]) for (const l of layouts) if (l.role === role) push(l.accent);
  for (let i = 1; i <= 6; i++) push(theme[`accent${i}`]);

  const accents: Swatch[] = order.map((hex) => ({
    hex,
    source: Object.keys(theme).filter((k) => theme[k] === hex).sort((a, b) => Number(b.startsWith('accent')) - Number(a.startsWith('accent')))[0] ?? 'masque',
    usage: layouts.filter((l) => l.accent === hex).length,
    readableOnWhite: contrast(hex, '#FFFFFF') >= 3,
    textOn: contrast(hex, '#FFFFFF') >= 3 ? '#FFFFFF' : '#000000',
  }));
  return { text, background, accents, theme };
}

// ---------- cadre des diapositives composées ----------

function findFrame(layouts: LayoutInfo[], g: Geometry): LayoutInfo | undefined {
  const titleOnly = layouts.find((l) => l.role === 'titleOnly');
  if (titleOnly) return titleOnly;
  const candidates = layouts.filter((l) => {
    if (!['content', 'columns'].includes(l.role)) return false;
    const t = l.zones.find((z) => z.key === 'title');
    return t && t.box.y < 0.25 * g.H && t.box.w >= 0.75 * g.W && !l.zones.some((z) => z.kind === 'picture');
  });
  const width = (l: LayoutInfo) => l.zones.find((z) => z.key === 'title')!.box.w;
  return candidates.sort((a, b) => width(b) - width(a) || a.index - b.index)[0];
}

function contentAreas(frame: LayoutInfo | undefined, g: Geometry): { content: Rect; message: Rect } {
  const round = (r: Rect): Rect => ({ x: +r.x.toFixed(2), y: +r.y.toFixed(2), w: +r.w.toFixed(2), h: +r.h.toFixed(2) });
  const title = frame?.zones.find((z) => z.key === 'title')?.box;
  if (!frame || !title) {
    const m = 0.05 * g.W;
    return { content: round({ x: m, y: 0.27 * g.H, w: g.W - 2 * m, h: 0.62 * g.H }), message: round({ x: m, y: 0.17 * g.H, w: g.W - 2 * m, h: 0.08 * g.H }) };
  }
  const mains = frame.rawZones.filter((z) => !FOOTER.has(z.type) && !TITLE.has(z.type) && areaOf(z.box, g) >= 0.06 && z.box.y >= bottom(title));
  const top = mains.length ? Math.min(...mains.map((z) => z.box.y)) : bottom(title) + 1.6;
  const lowItems = [
    ...frame.rawZones.filter((z) => FOOTER.has(z.type)).map((z) => z.box.y),
    ...frame.decorations.filter((d) => d.box.y > 0.8 * g.H).map((d) => d.box.y),
  ];
  const bottomLimit = lowItems.length ? Math.min(...lowItems) - 0.4 : g.H - 1.5;
  return {
    content: round({ x: title.x, y: top, w: title.w, h: bottomLimit - top }),
    message: round({ x: title.x, y: bottom(title) + 0.15, w: title.w, h: Math.max(0.8, top - bottom(title) - 0.3) }),
  };
}

// ---------- alertes (faux amis) ----------

function buildWarnings(p: TemplateProfile): Warning[] {
  const w: Warning[] = [];
  const t = p.palette.theme;
  if (t.dk2 && contrast(t.dk2, '#FFFFFF') < 4.5)
    w.push({ action: 'auto', text: `La couleur « Texte 2 » du thème (dk2) vaut ${t.dk2} : ce n'est pas une couleur de texte foncée. Elle n'est jamais utilisée pour le texte.` });
  if (t.lt2 && saturation(t.lt2) > 0.4 && luminance(t.lt2) < 0.85)
    w.push({ action: 'auto', text: `La couleur « Arrière-plan 2 » du thème (lt2) vaut ${t.lt2} : ce n'est pas un fond clair neutre. Elle n'est jamais utilisée comme fond.` });

  const hasPicture = (l: LayoutInfo) => l.zones.some((z) => z.kind === 'picture');
  for (const l of p.layouts) {
    if (/illustration|image|photo|picture/i.test(l.name) && !hasPicture(l) && !['cover', 'closing'].includes(l.role))
      w.push({ action: 'auto', text: `Nom trompeur : « ${l.name} » n'a aucune zone d'image. Rôle retenu : ${roleLabel(l.role)}.` });
    if (/partie|section/i.test(l.name) && l.role === 'subsection')
      w.push({ action: 'auto', text: `Nom trompeur : « ${l.name} » est un intercalaire de sous-partie (bandeau partiel), pas de partie.` });
  }
  // Zones qui dépassent du cadre de la diapositive : leur contenu risque d'être rogné
  const overflow = new Map<string, LayoutInfo[]>();
  for (const l of p.layouts)
    for (const z of l.zones) {
      if (['footer', 'slideNumber', 'dateFooter', 'header'].includes(z.key)) continue;
      const out = Math.max(-z.box.x, -z.box.y, right(z.box) - p.slide.width, bottom(z.box) - p.slide.height);
      if (out > 0.3) overflow.set(`${l.role}|${z.key}`, [...(overflow.get(`${l.role}|${z.key}`) ?? []), l]);
    }
  for (const [k, ls] of overflow) {
    const [role, key] = k.split('|');
    w.push({ action: 'report', text: `La zone « ${zoneLabel(key)} » dépasse du cadre de la diapositive dans ${ls.length > 1 ? `${ls.length} dispositions « ${roleLabel(role as RoleId)} »` : `« ${ls[0].name} »`} : son contenu peut être rogné. Est-ce voulu ?` });
  }

  const generic = p.layouts.filter((l) => /personnalis|custom/i.test(l.name) && l.role !== 'other');
  if (generic.length) w.push({ action: 'auto', text: `${generic.length} dispositions au nom générique (« ${generic[0].name} »…) identifiées par leur structure : ${[...new Set(generic.map((l) => roleLabel(l.role)))].join(', ')}.` });

  const frozen = p.layouts.filter((l) => l.role === 'cover' && l.illustrated && !hasPicture(l));
  if (frozen.length) w.push({ action: 'auto', text: `${frozen.length} couvertures ont une illustration figée : elle fait partie du masque et ne peut pas être remplacée. Le titre de couverture est une petite zone.` });

  const objSubtitle = p.layouts.filter((l) => l.role === 'cover' && l.zones.some((z) => z.key === 'subtitle' && z.type === 'obj'));
  if (objSubtitle.length) {
    const z = objSubtitle[0].zones.find((x) => x.key === 'subtitle')!;
    w.push({ action: 'auto', text: `Sur la couverture, la zone « ${z.sample || 'sous-titre'} » est de type contenu : elle est traitée comme sous-titre (date, auteur).` });
  }
  const duplicates = p.layouts.filter((l) => new Set(l.rawZones.map((z) => z.name)).size < l.rawZones.length).length;
  if (duplicates) w.push({ action: 'auto', text: `Dans ${duplicates} dispositions, plusieurs zones portent le même nom : elles sont distinguées par leur numéro (idx) et leur position.` });

  if (!p.layouts.some((l) => l.role === 'titleOnly')) {
    const frame = p.layouts.find((l) => l.index === p.frameLayout);
    w.push({
      action: 'auto',
      text: frame
        ? `Pas de disposition « titre seul » : les mises en page composées utiliseront « ${frame.name} » en retirant ses zones de contenu.`
        : 'Pas de disposition « titre seul » ni de cadre utilisable : les mises en page composées seront limitées.',
    });
  }
  for (const role of ['cover', 'section', 'content'] as RoleId[])
    if (!p.layouts.some((l) => l.role === role)) w.push({ action: 'report', text: `Aucune disposition « ${roleLabel(role)} » : ce type de diapositive sera construit sur un cadre générique.` });
  const unused = p.layouts.filter((l) => l.role === 'other');
  if (unused.length) w.push({ action: 'auto', text: `${unused.length} disposition${unused.length > 1 ? 's' : ''} non utilisée${unused.length > 1 ? 's' : ''} : ${unused.map((l) => `« ${l.name} »`).join(', ')}.` });
  return w;
}

// ---------- assemblage ----------

/** Choisit le masque principal : celui d'In Extenso s'il est là, sinon celui qui a le plus de dispositions. */
export function mainMaster(pkg: OoxmlPackage): OoxmlMaster {
  const brand = (m: OoxmlMaster) => Number(isBrandTheme(Object.values(m.theme?.colors ?? {})));
  return [...pkg.masters].sort((a, b) => brand(b) - brand(a) || b.layouts.length - a.layouts.length || a.index - b.index)[0];
}

export interface BuildOptions {
  masterIndex?: number;
  overrides?: Record<number, RoleId>;
  review?: TemplateReview;
}

export function buildProfile(pkg: OoxmlPackage, opts: BuildOptions = {}): TemplateProfile {
  const t0 = performance.now();
  const master = opts.masterIndex !== undefined ? pkg.masters[opts.masterIndex] : mainMaster(pkg);
  if (!master) throw new Error('Aucun masque de diapositives dans le fichier');
  const g: Geometry = { W: cm(pkg.slideSize.cx), H: cm(pkg.slideSize.cy) };
  const resolve = makeResolver(master);
  const theme = Object.fromEntries(Object.entries(master.theme?.colors ?? {}).map(([k, v]) => [k, `#${v.toUpperCase()}`]));

  const layouts: LayoutInfo[] = master.layouts.map((layout) => {
    const a = analyse(layout, g, resolve);
    const auto = classify(a, g);
    return {
      index: layout.index,
      name: layout.name,
      ooxmlType: layout.type,
      role: auto.role,
      roleSource: 'auto',
      autoRole: auto.role,
      autoReason: auto.reason,
      reason: auto.reason,
      zones: [],
      rawZones: a.raw,
      decorations: a.decorations,
      background: a.background,
      // Un aplat blanc, noir ou gris n'est pas une couleur de partie
      accent: a.fillCover >= 0.1 && a.fillColor && saturation(a.fillColor) >= 0.15 ? a.fillColor : undefined,
      illustrated: a.pictureCover >= 0.3,
    };
  });

  const profile = finalize({
    version: 1,
    fingerprint: pkg.fingerprint,
    builtAt: new Date().toISOString(),
    master: { index: master.index, name: master.name },
    themeName: master.theme?.name ?? '',
    slide: { width: g.W, height: g.H },
    fonts: { heading: master.theme?.headingFont ?? '', body: master.theme?.bodyFont ?? '' },
    palette: { text: '', background: '', accents: [], theme },
    contentArea: { x: 0, y: 0, w: 0, h: 0 },
    messageArea: { x: 0, y: 0, w: 0, h: 0 },
    layouts,
    warnings: [],
    review: opts.review ?? { status: 'pending', remarks: [], corrections: [] },
    overrides: opts.overrides ?? {},
    ms: 0,
  });
  profile.ms = Math.round(performance.now() - t0);
  return profile;
}

/**
 * Applique les corrections (IA puis utilisateur, l'utilisateur a le dernier mot) et recalcule
 * tout ce qui dépend des rôles : zones, cadre, palette, alertes. Ne relit pas le fichier.
 */
export function finalize(input: TemplateProfile): TemplateProfile {
  const g: Geometry = { W: input.slide.width, H: input.slide.height };
  const layouts = input.layouts.map((l): LayoutInfo => {
    const ia = input.review.corrections.find((c) => c.index === l.index);
    const user = input.overrides[l.index];
    const role = user ?? ia?.role ?? l.autoRole;
    return {
      ...l,
      role,
      roleSource: user ? 'user' : ia ? 'ia' : 'auto',
      reason: user ? 'Corrigé à la main' : ia ? `Relecture IA : ${ia.reason}` : l.autoReason,
      zones: assignZones(l.rawZones, role, g),
    };
  });
  const frame = findFrame(layouts, g);
  const areas = contentAreas(frame, g);
  const profile: TemplateProfile = {
    ...input,
    layouts,
    palette: buildPalette(input.palette.theme, layouts),
    frameLayout: frame?.index,
    contentArea: areas.content,
    messageArea: areas.message,
  };
  profile.warnings = buildWarnings(profile);
  return profile;
}
