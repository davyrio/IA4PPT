import { creditOf, Photo } from './search';

/** Photo posée dans une zone d'image : de quoi la retrouver et la remplacer. */
export interface PlacedPhoto {
  slideId: string;
  /** Clé de la zone (image, image1…) */
  zone: string;
  /** Proportions de la zone (largeur / hauteur) */
  ratio: number;
  query: string;
  photo?: Pick<Photo, 'id' | 'source' | 'thumb' | 'author' | 'authorUrl' | 'pageUrl'>;
  /** Forme actuelle (zone vide ou image) */
  shapeId: string;
}

type Box = { left: number; top: number; width: number; height: number };

export const insertImage = (base64: string, box?: Box) =>
  new Promise<void>((resolve, reject) =>
    Office.context.document.setSelectedDataAsync(
      base64,
      box
        ? { coercionType: Office.CoercionType.Image, imageLeft: box.left, imageTop: box.top, imageWidth: box.width, imageHeight: box.height }
        : { coercionType: Office.CoercionType.Image },
      (r) => (r.status === Office.AsyncResultStatus.Succeeded ? resolve() : reject(new Error(r.error.message)))
    )
  );

/**
 * Place l'image dans la zone.
 * - Zone d'image vide : sélection de la zone puis insertion, qui la remplace par l'image (la
 *   diapositive garde le lien avec la disposition).
 * - Zone déjà remplie (remplacement) : supprimer l'image supprime aussi la zone ; la nouvelle
 *   image est donc posée exactement au même emplacement et aux mêmes dimensions.
 * Renvoie l'identifiant de la forme qui porte l'image.
 */
export async function placePhoto(target: PlacedPhoto, base64: string, photo: Photo): Promise<string> {
  const state = await PowerPoint.run(async (ctx) => {
    const slide = ctx.presentation.slides.getItem(target.slideId);
    const shape = slide.shapes.getItem(target.shapeId).load('type,left,top,width,height');
    await ctx.sync();
    const ph = shape.type === PowerPoint.ShapeType.placeholder ? shape.placeholderFormat.load('containedType') : null;
    await ctx.sync();
    const empty = !!ph && !ph.containedType;
    const box: Box = { left: shape.left, top: shape.top, width: shape.width, height: shape.height };
    if (!empty) shape.delete();
    ctx.presentation.setSelectedSlides([target.slideId]);
    if (empty) slide.setSelectedShapes([target.shapeId]);
    const ids = slide.shapes.load('items/id');
    await ctx.sync();
    return { empty, box, before: new Set(ids.items.map((s) => s.id)) };
  });

  await insertImage(base64, state.empty ? undefined : state.box);

  const placedId = await PowerPoint.run(async (ctx) => {
    const shapes = ctx.presentation.slides.getItem(target.slideId).shapes.load('items/id');
    await ctx.sync();
    // Nouvelle forme, ou la zone elle-même si PowerPoint garde son identifiant
    return shapes.items.find((s) => !state.before.has(s.id))?.id ?? (state.empty && shapes.items.some((s) => s.id === target.shapeId) ? target.shapeId : '');
  });
  if (!placedId) throw new Error("L'image n'a pas pu être posée");

  // Crédit dans le texte de remplacement et dans un tag (pour le lot 2)
  await PowerPoint.run(async (ctx) => {
    const shape = ctx.presentation.slides.getItem(target.slideId).shapes.getItem(placedId);
    shape.altTextDescription = `${photo.alt} — ${creditOf(photo)}`;
    shape.tags.add('INEXIA_PHOTO', JSON.stringify({ source: photo.source, id: photo.id, author: photo.author, url: photo.pageUrl, query: target.query, zone: target.zone }));
    await ctx.sync();
  }).catch(() => undefined);
  return placedId;
}
