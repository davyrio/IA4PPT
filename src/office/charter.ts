/**
 * Masque In Extenso dans un document qui en utilise un autre : une diapositive vide venue du serveur
 * est insérée avec sa mise en forme d'origine, ce qui fait entrer le masque et ses dispositions.
 * Elle est retirée une fois le document repris (PowerPoint garde le masque tant qu'il sert).
 */
const STARTER = 'INEXIA_STARTER';

async function charterFile(): Promise<string> {
  const res = await fetch(`${import.meta.env.BASE_URL}api/library/charter.pptx`, { cache: 'no-store' }).catch(() => undefined);
  if (!res) throw new Error('le serveur InexIA ne répond pas, le masque In Extenso ne peut pas être ajouté');
  if (!res.ok) throw new Error(res.status === 404 ? "le serveur n'a pas encore le masque In Extenso. Un administrateur doit importer un PPTX de la trame (Administration, Imports PPTX)" : `masque In Extenso illisible (erreur ${res.status})`);
  const bytes = new Uint8Array(await res.arrayBuffer());
  let bin = '';
  for (let i = 0; i < bytes.length; i += 32768) bin += String.fromCharCode(...bytes.subarray(i, i + 32768));
  return btoa(bin);
}

/** Retire la diapositive qui a apporté le masque (et celle d'une reprise interrompue). */
export async function removeStarter(): Promise<void> {
  await PowerPoint.run(async (ctx) => {
    const slides = ctx.presentation.slides.load('items/id');
    await ctx.sync();
    const tags = slides.items.map((s) => s.tags.load('items/key'));
    await ctx.sync();
    slides.items.forEach((s, i) => tags[i].items.some((t) => t.key === STARTER) && s.delete());
    await ctx.sync();
  });
}

/** Ajoute le masque In Extenso au document, en fin de présentation. */
export async function installCharter(): Promise<void> {
  const base64 = await charterFile();
  await removeStarter();
  await PowerPoint.run(async (ctx) => {
    const slides = ctx.presentation.slides.load('items/id');
    await ctx.sync();
    const known = new Set(slides.items.map((s) => s.id));
    const last = slides.items[slides.items.length - 1]?.id;
    ctx.presentation.insertSlidesFromBase64(base64, { formatting: PowerPoint.InsertSlideFormatting.keepSourceFormatting, ...(last ? { targetSlideId: last } : {}) });
    await ctx.sync();
    const after = ctx.presentation.slides.load('items/id');
    await ctx.sync();
    const added = after.items.find((s) => !known.has(s.id));
    if (!added) throw new Error('PowerPoint a refusé le masque In Extenso');
    // Ignorée par le plan, le suivi des diapositives et le mode Auto
    added.tags.add(STARTER, '1');
    added.tags.add('INEXIA_IGNORED', '1');
    await ctx.sync();
  });
}

/** Le masque existe encore dans le document (il part avec la dernière diapositive qui l'utilise). */
export async function hasMaster(id: string): Promise<boolean> {
  return PowerPoint.run(async (ctx) => {
    const masters = ctx.presentation.slideMasters.load('items/id');
    await ctx.sync();
    return masters.items.some((m) => m.id === id);
  });
}

/**
 * Passe une diapositive sur le masque de la charte sans toucher à ses objets : couleurs et polices du
 * thème suivent (tableaux, graphiques, SmartArt). Rend le nouvel identifiant.
 */
export async function adoptMaster(slideId: string, masterId: string): Promise<string> {
  return PowerPoint.run(async (ctx) => {
    const slides = ctx.presentation.slides.load('items/id');
    const file = ctx.presentation.slides.getItem(slideId).exportAsBase64();
    await ctx.sync();
    const masters = slides.items.map((s) => s.slideMaster.load('id'));
    await ctx.sync();
    const near = slides.items.find((_, i) => masters[i].id === masterId);
    if (!near) throw new Error('aucune diapositive sur le masque In Extenso');
    const known = new Set(slides.items.map((s) => s.id));
    // « Thème de destination » : celui de la diapositive après laquelle on insère
    ctx.presentation.insertSlidesFromBase64(file.value, { formatting: PowerPoint.InsertSlideFormatting.useDestinationTheme, targetSlideId: near.id });
    await ctx.sync();
    const after = ctx.presentation.slides.load('items/id');
    await ctx.sync();
    const copy = after.items.find((s) => !known.has(s.id));
    if (!copy) throw new Error('diapositive non reprise');
    return copy.id;
  });
}
