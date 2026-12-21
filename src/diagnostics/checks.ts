import { readOpenDocument } from '../office/file';
import { readPackage, OoxmlPackage, OoxmlLayout, EMU_PER_POINT } from '../template/ooxml';

export type CheckStatus = 'ok' | 'warn' | 'ko' | 'skip';

export interface CheckResult {
  id: string;
  label: string;
  status: CheckStatus;
  summary: string;
  ms: number;
  data?: unknown;
}

export interface DiagnosticsReport {
  startedAt: string;
  durationMs: number;
  environment: Record<string, unknown>;
  results: CheckResult[];
}

interface Ctx {
  pkg?: OoxmlPackage;
  officeLayouts?: { masterId: string; masterIndex: number; id: string; name: string; index: number }[];
  pictureLayout?: { xml: OoxmlLayout; officeId: string; masterId: string };
  frameLayout?: { xml: OoxmlLayout; officeId: string; masterId: string };
  createdSlideIds: string[];
}

const supported = (v: string) => Office.context.requirements.isSetSupported('PowerPointApi', v);
const msg = (e: unknown) => (e instanceof Error ? e.message : String(e));
const pt = (emu: number) => Math.round((emu / EMU_PER_POINT) * 10) / 10;

/** Petite image PNG générée localement (pas de réseau) pour les tests d'insertion. */
function testImageBase64(label: string): string {
  const c = document.createElement('canvas');
  c.width = 800;
  c.height = 600;
  const g = c.getContext('2d')!;
  const grad = g.createLinearGradient(0, 0, 800, 600);
  grad.addColorStop(0, '#EF483E');
  grad.addColorStop(1, '#8981B5');
  g.fillStyle = grad;
  g.fillRect(0, 0, 800, 600);
  g.fillStyle = '#FFFFFF';
  g.font = 'bold 56px Arial';
  g.fillText('InexIA', 60, 300);
  g.font = '28px Arial';
  g.fillText(label, 60, 360);
  return c.toDataURL('image/png').split(',')[1];
}

/** Rapproche les zones d'une diapositive (API) de celles de la disposition (XML) par type et position. */
function matchPlaceholders(
  xml: OoxmlLayout,
  shapes: { name: string; type: string; phType?: string; left: number; top: number; width: number; height: number }[]
) {
  return xml.placeholders
    .filter((p) => !['dt', 'ftr', 'sldNum'].includes(p.type))
    .map((p) => {
      if (!p.box) return { idx: p.idx, type: p.type, name: p.name, match: null, distancePt: null };
      const px = pt(p.box.x), py = pt(p.box.y);
      let best: (typeof shapes)[number] | null = null;
      let bestD = Infinity;
      for (const s of shapes) {
        const d = Math.hypot(s.left - px, s.top - py);
        if (d < bestD) {
          bestD = d;
          best = s;
        }
      }
      return {
        idx: p.idx,
        type: p.type,
        name: p.name,
        xmlPosPt: [px, py],
        match: best ? `${best.name} (${best.phType ?? best.type})` : null,
        distancePt: Math.round(bestD * 10) / 10,
      };
    });
}

async function run(id: string, label: string, fn: () => Promise<Omit<CheckResult, 'id' | 'label' | 'ms'>>): Promise<CheckResult> {
  const t = performance.now();
  try {
    const r = await fn();
    return { id, label, ms: Math.round(performance.now() - t), ...r };
  } catch (e) {
    return { id, label, status: 'ko', summary: msg(e), ms: Math.round(performance.now() - t) };
  }
}

/** Ajoute une diapositive sur une disposition et renvoie son identifiant. */
async function addSlide(context: PowerPoint.RequestContext, masterId: string, layoutId: string): Promise<PowerPoint.Slide> {
  context.presentation.slides.add({ slideMasterId: masterId, layoutId });
  await context.sync();
  const slides = context.presentation.slides.load('items/id');
  await context.sync();
  return slides.items[slides.items.length - 1];
}

export async function runDiagnostics(
  options: { cleanup: boolean },
  onProgress: (r: CheckResult) => void
): Promise<DiagnosticsReport> {
  const started = performance.now();
  const ctx: Ctx = { createdSlideIds: [] };
  const results: CheckResult[] = [];
  const push = (r: CheckResult) => {
    results.push(r);
    onProgress(r);
  };

  const environment: Record<string, unknown> = {
    host: Office.context.host,
    platform: Office.context.platform,
    officeVersion: Office.context.diagnostics?.version,
    ui: Office.context.displayLanguage,
    userAgent: navigator.userAgent,
  };

  // 1. Versions d'API
  push(await run('api', "Versions d'API PowerPoint", async () => {
    const sets: Record<string, boolean> = {};
    for (let i = 1; i <= 12; i++) sets[`PowerPointApi 1.${i}`] = supported(`1.${i}`);
    sets['ImageCoercion 1.1'] = Office.context.requirements.isSetSupported('ImageCoercion', '1.1');
    sets['File 1.1'] = Office.context.requirements.isSetSupported('File', '1.1');
    const max = Object.entries(sets).filter(([k, v]) => k.startsWith('PowerPointApi') && v).map(([k]) => k).pop();
    environment.requirementSets = sets;
    return {
      status: supported('1.8') ? 'ok' : supported('1.4') ? 'warn' : 'ko',
      summary: `Plus haute version : ${max ?? 'aucune'}${supported('1.8') ? '' : ' — la 1.8 manque (zones typées, tableaux, image de remplissage)'}`,
      data: sets,
    };
  }));

  // 2. Lecture du fichier ouvert
  let bytes: Uint8Array | undefined;
  push(await run('file', 'Lecture du fichier ouvert', async () => {
    const t = performance.now();
    const r = await readOpenDocument();
    bytes = r.bytes;
    const s = Math.round(performance.now() - t);
    return {
      status: s < 8000 ? 'ok' : 'warn',
      summary: `${(r.bytes.length / 1024 / 1024).toFixed(1)} Mo en ${r.slices} segment(s), ${(s / 1000).toFixed(1)} s`,
      data: { bytes: r.bytes.length, slices: r.slices, ms: s },
    };
  }));

  // 3. Analyse du masque (XML)
  push(await run('ooxml', 'Analyse du masque (XML)', async () => {
    if (!bytes) return { status: 'skip', summary: 'Fichier non lu' };
    const pkg = await readPackage(bytes);
    ctx.pkg = pkg;
    const layouts = pkg.masters.flatMap((m) => m.layouts);
    const withPic = layouts.filter((l) => l.placeholders.some((p) => p.type === 'pic'));
    const theme = pkg.masters[0]?.theme;
    return {
      status: layouts.length ? 'ok' : 'ko',
      summary: `${pkg.masters.length} masque(s), ${layouts.length} dispositions, ${withPic.length} avec zone d'image ; polices ${theme?.headingFont} / ${theme?.bodyFont}`,
      data: {
        slideSizeCm: [pkg.slideSize.cx / 360000, pkg.slideSize.cy / 360000].map((v) => Math.round(v * 100) / 100),
        slideCount: pkg.slideCount,
        theme,
        layouts: pkg.masters.map((m) => ({
          master: m.index,
          layouts: m.layouts.map((l) => ({
            i: l.index,
            name: l.name,
            ph: l.placeholders.map((p) => `${p.idx}:${p.type}${p.inherited ? '*' : ''}`).join(' '),
            deco: l.decorations.length,
          })),
        })),
      },
    };
  }));

  // 4. Dispositions vues par l'API et rapprochement avec le XML
  push(await run('layouts', "Dispositions vues par l'API", async () => {
    let list: NonNullable<Ctx['officeLayouts']> = [];
    await PowerPoint.run(async (context) => {
      const masters = context.presentation.slideMasters.load('items/id,items/name,items/layouts/items/id,items/layouts/items/name');
      await context.sync();
      list = masters.items.flatMap((m, mi) =>
        m.layouts.items.map((l, li) => ({ masterId: m.id, masterIndex: mi, id: l.id, name: l.name, index: li }))
      );
    });
    ctx.officeLayouts = list;
    if (!ctx.pkg) return { status: 'warn', summary: `${list.length} dispositions (pas de XML pour comparer)` };

    const mismatches: string[] = [];
    for (const o of list) {
      const x = ctx.pkg.masters[o.masterIndex]?.layouts[o.index];
      if (!x || x.name !== o.name) mismatches.push(`#${o.masterIndex}.${o.index} API="${o.name}" XML="${x?.name ?? '∅'}"`);
    }

    // Choix des dispositions de test : une avec zone d'image, une « cadre » (titre + peu de zones)
    const pick = (pred: (l: OoxmlLayout) => boolean, score: (l: OoxmlLayout) => number) => {
      const cands = list
        .map((o) => ({ o, x: ctx.pkg!.masters[o.masterIndex]?.layouts[o.index] }))
        .filter((c) => c.x && pred(c.x))
        .sort((a, b) => score(b.x!) - score(a.x!));
      return cands[0] ? { xml: cands[0].x!, officeId: cands[0].o.id, masterId: cands[0].o.masterId } : undefined;
    };
    const has = (l: OoxmlLayout, t: string[]) => l.placeholders.some((p) => t.includes(p.type));
    ctx.pictureLayout = pick(
      (l) => has(l, ['pic']),
      (l) => (has(l, ['title']) ? 2 : 0) + (has(l, ['body', 'obj']) ? 1 : 0)
    );
    ctx.frameLayout = pick(
      (l) => has(l, ['title', 'ctrTitle']) && !has(l, ['pic']),
      (l) => (has(l, ['ftr']) ? 2 : 0) + (has(l, ['sldNum']) ? 1 : 0) + l.placeholders.filter((p) => ['body', 'obj'].includes(p.type)).length / 10
    );

    return {
      status: mismatches.length ? 'warn' : 'ok',
      summary: `${list.length} dispositions, ${mismatches.length ? `${mismatches.length} écart(s) de nom avec le XML` : 'ordre et noms identiques au XML'} ; test image : « ${ctx.pictureLayout?.xml.name ?? 'aucune'} », test formes : « ${ctx.frameLayout?.xml.name ?? 'aucune'} »`,
      data: { mismatches, sampleIds: list.slice(0, 5) },
    };
  }));

  // 5. Diapositive avec zones : types renvoyés par l'API et rapprochement par position
  let picSlideId: string | undefined;
  push(await run('placeholders', 'Zones typées (placeholderFormat)', async () => {
    if (!ctx.pictureLayout) return { status: 'skip', summary: "Aucune disposition avec zone d'image" };
    if (!supported('1.8')) return { status: 'skip', summary: 'PowerPointApi 1.8 absente' };
    let data: unknown;
    let ok = false;
    await PowerPoint.run(async (context) => {
      const slide = await addSlide(context, ctx.pictureLayout!.masterId, ctx.pictureLayout!.officeId);
      picSlideId = slide.id;
      ctx.createdSlideIds.push(slide.id);
      const shapes = slide.shapes.load('items/id,items/name,items/type,items/left,items/top,items/width,items/height');
      await context.sync();
      const phs = shapes.items.map((s) => (s.type === 'Placeholder' ? s.placeholderFormat.load('type,containedType') : null));
      await context.sync();
      const view = shapes.items.map((s, i) => ({
        name: s.name, type: s.type, phType: phs[i]?.type, contained: phs[i]?.containedType,
        left: Math.round(s.left * 10) / 10, top: Math.round(s.top * 10) / 10,
        width: Math.round(s.width * 10) / 10, height: Math.round(s.height * 10) / 10,
      }));
      const matching = matchPlaceholders(ctx.pictureLayout!.xml, view);
      ok = matching.every((m) => m.distancePt !== null && m.distancePt < 2);
      data = { layout: ctx.pictureLayout!.xml.name, shapes: view, matching };
    });
    return {
      status: ok ? 'ok' : 'warn',
      summary: ok ? 'Chaque zone du masque est retrouvée sur la diapositive par son type et sa position' : 'Certaines zones ne se retrouvent pas par la position (voir détails)',
      data,
    };
  }));

  // 6a. Image dans la zone d'image : fill.setImage
  push(await run('imageFill', "Image dans la zone d'image (fill.setImage)", async () => {
    if (!picSlideId) return { status: 'skip', summary: 'Pas de diapositive de test' };
    let data: unknown;
    let status = 'ko' as CheckStatus;
    await PowerPoint.run(async (context) => {
      const slide = context.presentation.slides.getItem(picSlideId!);
      const shapes = slide.shapes.load('items/id,items/name,items/type');
      await context.sync();
      const phs = shapes.items.map((s) => (s.type === 'Placeholder' ? s.placeholderFormat.load('type') : null));
      await context.sync();
      const pic = shapes.items.find((_, i) => phs[i]?.type === 'Picture');
      if (!pic) {
        data = { error: "Zone d'image introuvable via l'API" };
        return;
      }
      pic.fill.setImage(testImageBase64('fill.setImage'));
      await context.sync();
      const after = slide.shapes.load('items/name,items/type');
      await context.sync();
      const fill = pic.fill.load('type');
      await context.sync();
      data = { target: pic.name, fillType: fill.type, shapesAfter: after.items.map((s) => `${s.name} (${s.type})`) };
      status = 'ok';
    });
    return { status, summary: status === 'ok' ? "Image posée dans la zone (à vérifier visuellement : recadrage et proportions)" : "Échec de l'insertion", data };
  }));

  // 6b. Image par sélection de la diapositive + setSelectedDataAsync (sans position)
  push(await run('imageSelect', 'Image par sélection + insertion', async () => {
    if (!ctx.pictureLayout) return { status: 'skip', summary: "Aucune disposition avec zone d'image" };
    let slideId = '';
    let before = 0;
    await PowerPoint.run(async (context) => {
      const slide = await addSlide(context, ctx.pictureLayout!.masterId, ctx.pictureLayout!.officeId);
      slideId = slide.id;
      ctx.createdSlideIds.push(slide.id);
      const s = slide.shapes.load('items');
      await context.sync();
      before = s.items.length;
      context.presentation.setSelectedSlides([slide.id]);
      await context.sync();
    });
    await new Promise<void>((resolve, reject) =>
      Office.context.document.setSelectedDataAsync(testImageBase64('setSelectedDataAsync'), { coercionType: Office.CoercionType.Image }, (r) =>
        r.status === Office.AsyncResultStatus.Succeeded ? resolve() : reject(new Error(r.error.message))
      )
    );
    let data: unknown;
    let replaced = false;
    await PowerPoint.run(async (context) => {
      const s = context.presentation.slides.getItem(slideId).shapes.load('items/name,items/type');
      await context.sync();
      replaced = s.items.length === before;
      data = { before, after: s.items.length, shapes: s.items.map((x) => `${x.name} (${x.type})`) };
    });
    return {
      status: replaced ? 'ok' : 'warn',
      summary: replaced ? "L'image a pris la place de la zone d'image" : "L'image a été ajoutée par-dessus (la zone n'est pas remplacée)",
      data,
    };
  }));

  // 7. Texte dans les zones + suppression d'une zone vide
  push(await run('text', 'Texte dans les zones, suppression de zone vide', async () => {
    if (!ctx.frameLayout) return { status: 'skip', summary: 'Aucune disposition avec titre' };
    let data: unknown;
    await PowerPoint.run(async (context) => {
      const slide = await addSlide(context, ctx.frameLayout!.masterId, ctx.frameLayout!.officeId);
      ctx.createdSlideIds.push(slide.id);
      const shapes = slide.shapes.load('items/id,items/name,items/type');
      await context.sync();
      const phs = supported('1.8') ? shapes.items.map((s) => (s.type === 'Placeholder' ? s.placeholderFormat.load('type') : null)) : [];
      await context.sync();
      const title = shapes.items.find((_, i) => ['Title', 'CenterTitle'].includes(phs[i]?.type ?? '')) ?? shapes.items[0];
      title.textFrame.textRange.text = '01 — Titre de test InexIA';
      const bodies = shapes.items.filter((_, i) => ['Body', 'Content'].includes(phs[i]?.type ?? ''));
      const deleted = bodies.map((b) => b.name);
      bodies.forEach((b) => b.delete());
      await context.sync();
      const after = slide.shapes.load('items/name');
      await context.sync();
      data = { layout: ctx.frameLayout!.xml.name, title: title.name, deleted, remaining: after.items.map((s) => s.name) };
    });
    return { status: 'ok', summary: 'Titre écrit, zones de contenu vides supprimées', data };
  }));

  // 8. Formes composées
  push(await run('shapes', 'Formes composées (cartes, chevrons, lignes, texte)', async () => {
    const slideId = ctx.createdSlideIds[ctx.createdSlideIds.length - 1];
    if (!slideId) return { status: 'skip', summary: 'Pas de diapositive de test' };
    let data: unknown;
    await PowerPoint.run(async (context) => {
      const shapes = context.presentation.slides.getItem(slideId).shapes;
      const colors = ['EF483E', 'F58220', '8981B5'];
      const created: PowerPoint.Shape[] = [];
      for (let i = 0; i < 3; i++) {
        const card = shapes.addGeometricShape(PowerPoint.GeometricShapeType.roundRectangle, { left: 50 + i * 200, top: 150, width: 180, height: 120 });
        card.name = `inexia-card-${i + 1}`;
        card.fill.setSolidColor('#F5F5F5');
        card.lineFormat.visible = false;
        card.textFrame.textRange.text = `0${i + 1}\nCarte de test`;
        card.textFrame.textRange.font.color = '#000000';
        card.textFrame.textRange.font.name = 'Arial';
        card.textFrame.textRange.font.size = 14;
        card.textFrame.verticalAlignment = PowerPoint.TextVerticalAlignment.top;
        const chevron = shapes.addGeometricShape(PowerPoint.GeometricShapeType.chevron, { left: 50 + i * 200, top: 300, width: 180, height: 40 });
        chevron.name = `inexia-step-${i + 1}`;
        chevron.fill.setSolidColor(`#${colors[i]}`);
        chevron.lineFormat.visible = false;
        chevron.textFrame.textRange.text = `ÉTAPE ${i + 1}`;
        chevron.textFrame.textRange.font.color = '#FFFFFF';
        chevron.textFrame.textRange.font.bold = true;
        chevron.textFrame.textRange.font.italic = true;
        chevron.textFrame.textRange.font.name = 'Arial Narrow';
        created.push(card, chevron);
      }
      const line = shapes.addLine(PowerPoint.ConnectorType.straight, { left: 50, top: 360, width: 580, height: 0 });
      line.lineFormat.color = '#EF483E';
      line.lineFormat.weight = 1.5;
      const msgBox = shapes.addTextBox('Ligne message : la phrase à retenir de la diapositive', { left: 50, top: 100, width: 580, height: 30 });
      msgBox.textFrame.textRange.font.bold = true;
      msgBox.textFrame.textRange.font.name = 'Arial';
      await context.sync();
      created.forEach((s) => s.load('name,type,width'));
      const f = created[1].textFrame.textRange.font.load('name,bold,italic,color');
      await context.sync();
      data = { created: created.map((s) => `${s.name} (${s.type})`), chevronFont: f.toJSON() };
    });
    return { status: 'ok', summary: '3 cartes, 3 chevrons colorés, 1 ligne et 1 zone de texte créés et relus', data };
  }));

  // 9. Tableau
  push(await run('table', 'Tableau (addTable)', async () => {
    const slideId = ctx.createdSlideIds[ctx.createdSlideIds.length - 1];
    if (!slideId) return { status: 'skip', summary: 'Pas de diapositive de test' };
    if (!supported('1.8')) return { status: 'skip', summary: 'PowerPointApi 1.8 absente' };
    let data: unknown;
    await PowerPoint.run(async (context) => {
      const shapes = context.presentation.slides.getItem(slideId).shapes;
      const t = shapes.addTable(3, 3, {
        left: 650, top: 150, width: 280, height: 120,
        values: [['Chantier', 'Horizon', 'Budget'], ['Réseau', '2027', '200 k€'], ['Cyber', '2028', '300 k€']],
      });
      t.name = 'inexia-table';
      await context.sync();
      t.load('type,name');
      await context.sync();
      data = { type: t.type, name: t.name };
    });
    return { status: 'ok', summary: 'Tableau 3×3 créé avec ses valeurs', data };
  }));

  // 10. Tags
  push(await run('tags', 'Tags sur diapositive et forme', async () => {
    const slideId = ctx.createdSlideIds[ctx.createdSlideIds.length - 1];
    if (!slideId) return { status: 'skip', summary: 'Pas de diapositive de test' };
    if (!supported('1.3')) return { status: 'skip', summary: 'PowerPointApi 1.3 absente' };
    let data: unknown;
    await PowerPoint.run(async (context) => {
      const slide = context.presentation.slides.getItem(slideId);
      const spec = JSON.stringify({ pattern: 'cards', items: 3 });
      slide.tags.add('INEXIA_PATTERN', 'cards');
      slide.tags.add('INEXIA_SPEC', spec);
      const shapes = slide.shapes.load('items/name');
      await context.sync();
      const card = shapes.items.find((s) => s.name === 'inexia-card-1');
      card?.tags.add('INEXIA_ROLE', 'card');
      await context.sync();
      const tags = slide.tags.load('items/key,items/value');
      const ctags = card?.tags.load('items/key,items/value');
      await context.sync();
      data = { slide: tags.items.map((t) => [t.key, t.value]), shape: ctags?.items.map((t) => [t.key, t.value]) };
    });
    return { status: 'ok', summary: 'Tags écrits et relus (clés passées en majuscules par PowerPoint)', data };
  }));

  // 11. Export d'une diapositive (utile au lot 2 et aux aperçus)
  push(await run('export', "Export d'une diapositive (exportAsBase64)", async () => {
    const slideId = ctx.createdSlideIds[ctx.createdSlideIds.length - 1];
    if (!slideId || !supported('1.8')) return { status: 'skip', summary: supported('1.8') ? 'Pas de diapositive' : 'PowerPointApi 1.8 absente' };
    let size = 0;
    await PowerPoint.run(async (context) => {
      const r = context.presentation.slides.getItem(slideId).exportAsBase64();
      await context.sync();
      size = r.value.length;
    });
    return { status: 'ok', summary: `Diapositive exportée (${Math.round((size * 0.75) / 1024)} Ko)` };
  }));

  // 12. Nettoyage
  push(await run('cleanup', 'Nettoyage des diapositives de test', async () => {
    if (!options.cleanup) return { status: 'skip', summary: `Conservées pour inspection : ${ctx.createdSlideIds.length} diapositive(s) en fin de présentation` };
    await PowerPoint.run(async (context) => {
      ctx.createdSlideIds.forEach((id) => context.presentation.slides.getItem(id).delete());
      await context.sync();
    });
    return { status: 'ok', summary: `${ctx.createdSlideIds.length} diapositive(s) supprimée(s)` };
  }));

  return {
    startedAt: new Date().toISOString(),
    durationMs: Math.round(performance.now() - started),
    environment,
    results,
  };
}
