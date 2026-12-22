import { TemplateProfile } from '../template/profile';

/**
 * Vérification de conformité de la présentation ouverte : polices et couleurs hors charte,
 * diapositives hors masque, mentions « [à compléter] », textes qui débordent, zones vides.
 * Chaque point dit quoi faire ; seules les polices se corrigent automatiquement.
 */

export type IssueKind = 'layout' | 'font' | 'color' | 'todo' | 'overflow' | 'empty';

export interface CheckIssue {
  kind: IssueKind;
  slideId: string;
  /** Position de la diapositive (1 = première) */
  index: number;
  detail: string;
  shapeIds?: string[];
}

export interface CheckReport {
  at: string;
  slides: number;
  ms: number;
  issues: CheckIssue[];
  /** Polices de la charte (pour la correction) */
  fonts: { heading: string; body: string };
}

export const ISSUE_INFO: Record<IssueKind, { label: string; hint: string }> = {
  todo: { label: 'À compléter', hint: 'Remplacez les mentions « [à compléter] » par les informations attendues.' },
  overflow: { label: 'Texte trop long', hint: 'Raccourcissez le texte (bouton « Raccourcir » quand la diapositive est sélectionnée) ou agrandissez la zone.' },
  font: { label: 'Police hors charte', hint: 'Bouton « Appliquer la police de la charte », ou Accueil > Police.' },
  color: { label: 'Couleur hors charte', hint: 'Choisissez une couleur du thème (Accueil > Couleur de police > Couleurs du thème).' },
  layout: { label: 'Hors masque', hint: 'Accueil > Disposition : choisissez une disposition du masque In Extenso, puis vérifiez le contenu.' },
  empty: { label: 'Zone vide', hint: 'Remplissez la zone ou supprimez-la (elle affiche « Cliquez pour ajouter… » en modification).' },
};

/** Ordre d'affichage : ce qui se voit le plus en présentation d'abord. */
export const ISSUE_ORDER: IssueKind[] = ['todo', 'overflow', 'layout', 'font', 'color', 'empty'];

const SYMBOL_FONTS = /^(wingdings|webdings|symbol|segoe ui (emoji|symbol)|marlett)/i;
const norm = (f: string) => f.trim().toLowerCase();
const PT_PER_CM = 72 / 2.54;

function rgb(hex: string): [number, number, number] | undefined {
  const m = /^#?([0-9a-f]{6})$/i.exec(hex.trim());
  if (!m) return undefined;
  const v = parseInt(m[1], 16);
  return [(v >> 16) & 255, (v >> 8) & 255, v & 255];
}

/** Teinte (degrés) et saturation (0-1) ; les gris n'ont pas de teinte. */
function hueSat(c: [number, number, number]): { h: number; s: number } {
  const [r, g, b] = c.map((x) => x / 255);
  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  const d = max - min;
  const s = max === 0 ? 0 : d / max;
  if (d === 0) return { h: 0, s: 0 };
  const h = max === r ? ((g - b) / d) % 6 : max === g ? (b - r) / d + 2 : (r - g) / d + 4;
  return { h: (h * 60 + 360) % 360, s };
}

/**
 * Couleur de texte conforme : gris (noir et blanc compris), ou même teinte qu'une couleur de la
 * charte (les nuances plus claires ou plus foncées d'une couleur du thème restent conformes).
 */
export function colorAllowed(hex: string, palette: string[]): boolean {
  const c = rgb(hex);
  if (!c) return true;
  const { h, s } = hueSat(c);
  if (s < 0.18 || Math.max(...c) < 40) return true;
  return palette.some((p) => {
    const pc = rgb(p);
    if (!pc) return false;
    const q = hueSat(pc);
    if (q.s < 0.18) return false;
    const dh = Math.min(Math.abs(h - q.h), 360 - Math.abs(h - q.h));
    return dh <= 14;
  });
}

/** Lignes estimées d'un texte dans une largeur (points), coupure aux espaces. */
function lines(text: string, wPt: number, size: number): number {
  const per = Math.max(1, Math.floor(wPt / (size * 0.52)));
  return text.split(/\r\n|\r|\n|\v/).reduce((n, l) => {
    let k = 1;
    let used = 0;
    for (const w of l.split(/\s+/).filter(Boolean)) {
      if (used && used + 1 + w.length > per) {
        k++;
        used = w.length;
      } else used += (used ? 1 : 0) + w.length;
    }
    return n + k;
  }, 0);
}

// Valeurs de PowerPoint.ShapeType, écrites en clair : le module se charge aussi hors de PowerPoint
const TEXT_TYPES = new Set<string>(['GeometricShape', 'TextBox', 'Placeholder']);
const FOOTERISH = /footer|slideNumber|date|header/i;

export async function checkPresentation(profile: TemplateProfile, onProgress?: (done: number, total: number) => void): Promise<CheckReport> {
  const t0 = performance.now();
  const allowedFonts = new Set([profile.fonts.heading, profile.fonts.body].filter(Boolean).map(norm));
  if (!allowedFonts.size) allowedFonts.add('arial');
  // Couleurs des liens hypertexte exclues : elles ne sont pas des couleurs de texte de la charte
  const palette = [...Object.entries(profile.palette.theme).filter(([k]) => !/hlink/i.test(k)).map(([, v]) => v), ...profile.palette.accents.map((a) => a.hex), profile.palette.text].filter(Boolean);
  const slideH = profile.slide.height * PT_PER_CM;
  const issues: CheckIssue[] = [];

  const slides = await PowerPoint.run(async (ctx) => {
    const s = ctx.presentation.slides.load('items/id');
    await ctx.sync();
    return s.items.map((x) => x.id);
  });

  // Par paquets de diapositives : peu d'allers-retours, sans charger toute la présentation d'un coup
  const BATCH = 8;
  for (let b = 0; b < slides.length; b += BATCH) {
    const ids = slides.slice(b, b + BATCH);
    await PowerPoint.run(async (ctx) => {
      const ss = ids.map((id) => ctx.presentation.slides.getItem(id));
      const masters = ss.map((s) => s.slideMaster.load('id'));
      const layouts = ss.map((s) => s.layout.load('name'));
      const shapes = ss.map((s) => s.shapes.load('items/id,items/type,items/name,items/top,items/height,items/width'));
      await ctx.sync();
      type Row = { slide: number; shape: PowerPoint.Shape; ph?: PowerPoint.PlaceholderFormat; tf?: PowerPoint.TextFrame };
      const rows: Row[] = [];
      shapes.forEach((col, i) =>
        col.items.forEach((shape) => {
          if (!TEXT_TYPES.has(shape.type)) return;
          const ph = shape.type === PowerPoint.ShapeType.placeholder ? shape.placeholderFormat.load('type,containedType') : undefined;
          rows.push({ slide: i, shape, ph });
        })
      );
      await ctx.sync();
      // Une zone remplie (image, graphique, tableau) n'a pas de cadre de texte
      for (const r of rows) if (!r.ph?.containedType) r.tf = r.shape.textFrame.load('hasText,autoSizeSetting,leftMargin,rightMargin,topMargin,bottomMargin');
      await ctx.sync();
      const texts = rows.map((r) => (r.tf?.hasText ? r.shape.textFrame.textRange.load('text') : undefined));
      const fonts = rows.map((r) => (r.tf?.hasText ? r.shape.textFrame.textRange.font.load('name,color,size') : undefined));
      await ctx.sync();

      // Polices mélangées dans une forme : examinées paragraphe par paragraphe
      const parts: { row: number; font: PowerPoint.ShapeFont }[] = [];
      rows.forEach((r, k) => {
        const f = fonts[k];
        const t = texts[k]?.text ?? '';
        if (!f || (f.name && f.color)) return;
        let at = 0;
        for (const p of t.split(/(?<=[\r\n\v])/).slice(0, 30)) {
          const len = p.replace(/[\r\n\v]$/, '').length;
          if (len) parts.push({ row: k, font: r.shape.textFrame.textRange.getSubstring(at, len).font.load('name,color') });
          at += p.length;
        }
      });
      if (parts.length) await ctx.sync();

      ss.forEach((s, i) => {
        const index = b + i + 1;
        const add = (kind: IssueKind, detail: string, shapeIds?: string[]) => issues.push({ kind, slideId: s.id, index, detail, shapeIds });
        if (profile.master.id && masters[i].id !== profile.master.id) add('layout', `disposition « ${layouts[i].name} » d'un autre masque`);

        const badFonts = new Map<string, string[]>();
        const badColors = new Map<string, string[]>();
        const note = (map: Map<string, string[]>, key: string, id: string) => map.set(key, [...new Set([...(map.get(key) ?? []), id])]);
        rows.forEach((r, k) => {
          if (r.slide !== i) return;
          const phType = String(r.ph?.type ?? '');
          if (FOOTERISH.test(phType)) return;
          const text = texts[k]?.text ?? '';
          // Zone vide (affiche « Cliquez pour ajouter » en modification)
          if (!r.tf) return;
          if (r.ph && !r.tf.hasText && !r.ph.containedType && !/picture|chart|table|media|smartArt|content/i.test(phType)) add('empty', `zone « ${r.shape.name} » vide`, [r.shape.id]);
          if (!text.trim()) return;
          if (/\[\s*à compléter/i.test(text)) add('todo', `« ${text.match(/\[\s*à compléter[^\]]*\]?/i)?.[0].slice(0, 60)} »`, [r.shape.id]);

          const f = fonts[k];
          const samples = [f, ...parts.filter((p) => p.row === k).map((p) => p.font)].filter((x): x is PowerPoint.ShapeFont => !!x);
          for (const x of samples) {
            if (x.name && !allowedFonts.has(norm(x.name)) && !SYMBOL_FONTS.test(x.name)) note(badFonts, x.name.trim(), r.shape.id);
            if (x.color && !colorAllowed(x.color, palette)) note(badColors, x.color.toUpperCase(), r.shape.id);
          }

          // Débordement : texte plus haut que sa zone (zone fixe) ou zone qui sort de la diapositive
          const size = f?.size || 14;
          const tf = r.tf!;
          const w = r.shape.width - (tf.leftMargin ?? 7) - (tf.rightMargin ?? 7);
          const need = lines(text, w, size) * size * 1.2 + (tf.topMargin ?? 3.6) + (tf.bottomMargin ?? 3.6);
          if (tf.autoSizeSetting === PowerPoint.ShapeAutoSize.autoSizeNone && need > r.shape.height * 1.2 + 6) add('overflow', `« ${text.slice(0, 40).trim()}… » dépasse sa zone`, [r.shape.id]);
          // (zones du masque exclues : un grand numéro coupé par le bord est un effet voulu)
          else if (!r.ph && text.trim().length > 4 && r.shape.top + r.shape.height > slideH + 2) add('overflow', `« ${text.slice(0, 40).trim()}… » sort du bas de la diapositive`, [r.shape.id]);
        });
        for (const [font, ids2] of badFonts) add('font', `police « ${font} »`, ids2);
        for (const [color, ids2] of badColors) add('color', `couleur de texte ${color}`, ids2);
      });
    });
    onProgress?.(Math.min(slides.length, b + BATCH), slides.length);
  }

  return { at: new Date().toISOString(), slides: slides.length, ms: Math.round(performance.now() - t0), issues: issues.slice(0, 300), fonts: { heading: profile.fonts.heading || 'Arial', body: profile.fonts.body || 'Arial' } };
}

/** Applique la police de la charte aux formes signalées (titres : police des titres). */
export async function fixFonts(report: CheckReport): Promise<number> {
  const targets = report.issues.filter((i) => i.kind === 'font');
  let n = 0;
  await PowerPoint.run(async (ctx) => {
    for (const issue of targets) {
      const shapes = ctx.presentation.slides.getItem(issue.slideId).shapes;
      for (const id of issue.shapeIds ?? []) {
        const s = shapes.getItemOrNullObject(id).load('type');
        await ctx.sync();
        if (s.isNullObject) continue;
        const ph = s.type === PowerPoint.ShapeType.placeholder ? s.placeholderFormat.load('type') : undefined;
        await ctx.sync();
        s.textFrame.textRange.font.name = /title/i.test(String(ph?.type ?? '')) ? report.fonts.heading : report.fonts.body;
        n++;
      }
    }
    await ctx.sync();
  });
  return n;
}
