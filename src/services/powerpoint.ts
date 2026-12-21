import { Slide } from './llm';

export interface SlideOperationLog {
  operation: string;
  timestamp: string;
  slideIndex?: number;
  success: boolean;
  error?: string;
  details?: any; // eslint-disable-line @typescript-eslint/no-explicit-any
}

interface SlideShapes {
  title?: PowerPoint.Shape;
  body?: PowerPoint.Shape;
  image?: PowerPoint.Shape;
  all: PowerPoint.Shape[];
}

const norm = (s: string) => s.normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();
const errorMessage = (e: unknown) => (e instanceof Error ? e.message : String(e));

export class PowerPointService {
  private static logs: SlideOperationLog[] = [];

  // Modèle In Extenso : identifiants utilisés en priorité s'ils existent dans la présentation
  private static readonly INEXTENSO_MASTER_ID = '2147483660#2303863348';
  private static readonly INEXTENSO_TITLE_LAYOUT_ID = '2147483661#4093799263';
  private static readonly INEXTENSO_CONTENT_LAYOUT_ID = '2147483691#2388820607';

  static getLogs(): SlideOperationLog[] {
    return this.logs;
  }

  static clearLogs(): void {
    this.logs = [];
  }

  private static logOperation(operation: string, success: boolean, slideIndex?: number, error?: string, details?: unknown): void {
    this.logs.unshift({
      operation,
      timestamp: new Date().toISOString(),
      slideIndex,
      success,
      error,
      details
    });
  }

  /**
   * Crée les diapositives et renvoie, pour chaque diapositive demandée, l'identifiant
   * de la diapositive PowerPoint créée (undefined si sa création a échoué).
   */
  static async createSlides(slides: Slide[]): Promise<(string | undefined)[]> {
    if (!window.Office || !Office.context) {
      this.logOperation('OfficeAPICheck', false, undefined, "L'API Office.js n'est pas disponible");
      throw new Error("L'API Office.js n'est pas disponible");
    }
    this.logOperation('OfficeAPICheck', true, undefined, undefined, { host: Office.context.host });

    let apiError = '';
    if (typeof PowerPoint !== 'undefined') {
      try {
        this.logOperation('AttemptMethod', true, undefined, undefined, { method: 'PowerPointAPI' });
        const ids = await this.createSlidesViaPowerPointAPI(slides);
        this.logOperation('MethodSuccess', true, undefined, undefined, { method: 'PowerPointAPI' });
        return ids;
      } catch (error) {
        apiError = errorMessage(error);
        this.logOperation('MethodFailed', false, undefined, apiError, { method: 'PowerPointAPI' });
      }
    }

    // Méthode de dernier recours : texte formaté inséré dans la sélection
    try {
      this.logOperation('AttemptMethod', true, undefined, undefined, { method: 'TextFormat' });
      await this.createSlidesAsText(slides);
      this.logOperation('MethodSuccess', true, undefined, undefined, { method: 'TextFormat' });
    } catch (error) {
      this.logOperation('MethodFailed', false, undefined, errorMessage(error), { method: 'TextFormat' });
      throw new Error(`Échec de création des diapositives: ${apiError || errorMessage(error)}`);
    }
    throw new Error(`Diapositives non créées (${apiError || 'API PowerPoint indisponible'}). Le contenu a été inséré en texte brut à la place.`);
  }

  /** Choisit masque + mises en page « titre » et « titre et contenu » disponibles dans la présentation. */
  private static async resolveLayouts(context: PowerPoint.RequestContext): Promise<{
    title?: PowerPoint.AddSlideOptions;
    content?: PowerPoint.AddSlideOptions;
  }> {
    const masters = context.presentation.slideMasters.load('items/id,items/name,items/layouts/items/id,items/layouts/items/name');
    await context.sync();

    const catalog = masters.items.map((m) => ({
      id: m.id,
      name: m.name,
      layouts: m.layouts.items.map((l) => ({ id: l.id, name: l.name })),
    }));
    this.logOperation('LoadLayouts', true, undefined, undefined, catalog);

    if (catalog.length === 0) return {};

    const inex = catalog.find((m) => m.id === this.INEXTENSO_MASTER_ID);
    if (inex) {
      const has = (id: string) => inex.layouts.some((l) => l.id === id);
      if (has(this.INEXTENSO_TITLE_LAYOUT_ID) && has(this.INEXTENSO_CONTENT_LAYOUT_ID)) {
        return {
          title: { slideMasterId: inex.id, layoutId: this.INEXTENSO_TITLE_LAYOUT_ID },
          content: { slideMasterId: inex.id, layoutId: this.INEXTENSO_CONTENT_LAYOUT_ID },
        };
      }
    }

    const master = catalog[0];
    const find = (patterns: RegExp[]) => {
      for (const p of patterns) {
        const layout = master.layouts.find((l) => p.test(norm(l.name)));
        if (layout) return { slideMasterId: master.id, layoutId: layout.id };
      }
      return undefined;
    };

    return {
      title: find([/^title slide$/, /^diapositive de titre$/, /title slide/, /diapositive de titre/, /^titre$/]),
      content: find([/^title and content$/, /^titre et contenu$/, /title and content/, /titre et contenu/, /content|contenu/]),
    };
  }

  /** Repère la zone de titre, la zone de contenu et une éventuelle image (noms FR ou EN). */
  private static async analyzeShapes(context: PowerPoint.RequestContext, target: PowerPoint.Slide): Promise<SlideShapes> {
    const shapes = target.shapes.load('items/id,items/name,items/type,items/left,items/top,items/width,items/height');
    await context.sync();

    const result: SlideShapes = { all: shapes.items };
    const textShapes: PowerPoint.Shape[] = [];

    for (const shape of shapes.items) {
      const name = norm(shape.name);
      if (shape.type === 'Image' || /picture|image|img/.test(name)) {
        if (!result.image) result.image = shape;
        continue;
      }
      if (shape.type === 'Line' || shape.type === 'Table') continue;
      textShapes.push(shape);
      const isSub = /sub ?title|sous-titre|sous titre/.test(name);
      if (!result.title && !isSub && /title|titre/.test(name)) {
        result.title = shape;
      } else if (!result.body && (isSub || /content|contenu|text|texte|body|corps/.test(name))) {
        result.body = shape;
      }
    }

    // Repli : premières zones de texte dans l'ordre
    const remaining = textShapes.filter((s) => s !== result.title && s !== result.body);
    if (!result.title) result.title = remaining.shift();
    if (!result.body) result.body = remaining.shift();
    return result;
  }

  /** Remplit les zones de texte de la diapositive avec le titre et le contenu. */
  private static async fillSlide(
    context: PowerPoint.RequestContext,
    target: PowerPoint.Slide,
    slide: Slide,
    index: number
  ): Promise<void> {
    const { title, body, all } = await this.analyzeShapes(context, target);

    if (title) {
      title.textFrame.textRange.text = slide.title;
    } else {
      target.shapes.addTextBox(slide.title, { left: 40, top: 30, width: 640, height: 60 });
    }
    if (body) {
      body.textFrame.textRange.text = slide.content;
    } else {
      target.shapes.addTextBox(slide.content, { left: 40, top: 110, width: 640, height: 360 });
    }
    await context.sync();

    this.logOperation('FillSlide', true, index, undefined, {
      shapes: all.map((s) => `${s.name} (${s.type})`),
      title: title?.name ?? 'zone de texte ajoutée',
      body: body?.name ?? 'zone de texte ajoutée',
    });
  }

  private static async createSlidesViaPowerPointAPI(slides: Slide[]): Promise<(string | undefined)[]> {
    const ids: (string | undefined)[] = [];
    let lastError = '';

    await PowerPoint.run(async (context) => {
      const layouts = await this.resolveLayouts(context);
      this.logOperation('ResolveLayouts', true, undefined, undefined, layouts);

      for (let i = 0; i < slides.length; i++) {
        const slide = slides[i];
        try {
          const options = i === 0 ? layouts.title ?? layouts.content : layouts.content ?? layouts.title;
          context.presentation.slides.add(options);
          await context.sync();

          const all = context.presentation.slides.load('items/id');
          await context.sync();
          const target = all.items[all.items.length - 1];
          this.logOperation('AddSlide', true, i, undefined, { id: target.id, layout: options?.layoutId ?? 'défaut' });

          await this.fillSlide(context, target, slide, i);
          ids[i] = target.id;
        } catch (slideError) {
          lastError = errorMessage(slideError);
          ids[i] = undefined;
          this.logOperation('AddSlide', false, i, lastError, { title: slide.title.substring(0, 20) + '...' });
        }
      }
    });

    if (!ids.some(Boolean)) {
      throw new Error(`Aucune diapositive créée : ${lastError || 'erreur inconnue'}`);
    }
    return ids;
  }

  private static async createSlidesAsText(slides: Slide[]): Promise<void> {
    let allSlidesText = "⚠️ INSTRUCTIONS POUR CRÉER MANUELLEMENT LA PRÉSENTATION ⚠️\n\n";
    allSlidesText += "Cette présentation n'a pas pu être automatiquement créée.\n";
    allSlidesText += "Veuillez suivre ces étapes manuelles:\n";
    allSlidesText += "1. Pour chaque section 'DIAPOSITIVE X' ci-dessous, créez une nouvelle diapositive\n";
    allSlidesText += "2. Copiez le titre et le contenu dans la diapositive appropriée\n\n";

    slides.forEach((slide, index) => {
      allSlidesText += `==== DIAPOSITIVE ${index + 1} ====\n\n`;
      allSlidesText += `TITRE: ${slide.title}\n\n`;
      allSlidesText += `CONTENU:\n${slide.content}\n\n`;
      if (slide.imageUrl) {
        allSlidesText += `IMAGE: ${slide.imageUrl}\n\n`;
      }
      allSlidesText += `-----------------\n\n`;
    });

    await new Promise<void>((resolve, reject) => {
      Office.context.document.setSelectedDataAsync(
        allSlidesText,
        { coercionType: Office.CoercionType.Text },
        (result) => {
          if (result.status === Office.AsyncResultStatus.Succeeded) {
            this.logOperation('CreateSlidesAsText', true);
            resolve();
          } else {
            this.logOperation('CreateSlidesAsText', false, undefined, result.error.message);
            reject(new Error("Échec de l'insertion du texte"));
          }
        }
      );
    });
  }

  /**
   * Ajoute (ou remplace) l'image d'une diapositive générée.
   * La diapositive est retrouvée par son identifiant, sinon par sa position.
   */
  static async updateSlideImage(slideIndex: number, imageUrl: string, slideId?: string): Promise<void> {
    // Téléchargement de l'image avant de toucher à la présentation
    let base64Data: string;
    try {
      const imageBase64 = await this.getImageAsBase64(imageUrl);
      base64Data = imageBase64.split(',')[1];
      this.logOperation('ImageEncoded', true, slideIndex);
    } catch (imageError) {
      this.logOperation('ImageProcessing', false, slideIndex, errorMessage(imageError));
      throw imageError;
    }

    let frame = { left: 0, top: 0, width: 0, height: 0 };

    try {
      await PowerPoint.run(async (context) => {
        // Retrouver la diapositive
        let target: PowerPoint.Slide;
        if (slideId) {
          const byId = context.presentation.slides.getItemOrNullObject(slideId);
          byId.load('id');
          await context.sync();
          if (byId.isNullObject) {
            throw new Error(`La diapositive ${slideIndex + 1} a été supprimée de la présentation`);
          }
          target = byId;
        } else {
          const slides = context.presentation.slides.load('items/id');
          await context.sync();
          if (slideIndex >= slides.items.length) {
            throw new Error(`La diapositive ${slideIndex + 1} n'existe pas`);
          }
          target = slides.items[slideIndex];
          target.load('id');
          await context.sync();
        }
        this.logOperation('SelectSlide', true, slideIndex, undefined, { id: target.id, by: slideId ? 'id' : 'position' });

        const { body, image, all } = await this.analyzeShapes(context, target);

        if (image) {
          // Une image existe déjà : on reprend son emplacement, sans redimensionner le texte une 2e fois
          frame = { left: image.left, top: image.top, width: image.width, height: image.height };
          image.delete();
          await context.sync();
          this.logOperation('DeleteExistingImage', true, slideIndex, undefined, { name: image.name });
        } else if (body) {
          // L'image prend 40 % de la largeur à gauche de la zone de contenu, le texte est décalé à droite
          const imageWidth = body.width * 0.4;
          const imageHeight = body.height * 0.9;
          frame = {
            left: body.left,
            top: body.top + (body.height - imageHeight) / 2,
            width: imageWidth,
            height: imageHeight,
          };
          body.left = body.left + imageWidth + 10;
          body.width = body.width - imageWidth - 10;
          await context.sync();
          this.logOperation('ResizeContent', true, slideIndex, undefined, { body: body.name, newLeft: body.left, newWidth: body.width });
        } else {
          throw new Error(`Aucune zone de contenu trouvée (formes : ${all.map((s) => s.name).join(', ') || 'aucune'})`);
        }

        // L'insertion se fait dans la diapositive sélectionnée : on sélectionne la cible
        context.presentation.setSelectedSlides([target.id]);
        await context.sync();
      });
    } catch (error) {
      this.logOperation('UpdateSlideImage', false, slideIndex, errorMessage(error));
      throw error;
    }

    await new Promise<void>((resolve, reject) => {
      Office.context.document.setSelectedDataAsync(
        base64Data,
        {
          coercionType: Office.CoercionType.Image,
          imageLeft: frame.left,
          imageTop: frame.top,
          imageWidth: frame.width,
          imageHeight: frame.height,
        },
        (result) => {
          if (result.status === Office.AsyncResultStatus.Succeeded) {
            this.logOperation('InsertImage', true, slideIndex);
            resolve();
          } else {
            const msg = result.error?.message || "Échec de l'insertion d'image";
            this.logOperation('InsertImage', false, slideIndex, msg);
            reject(new Error(msg));
          }
        }
      );
    });
  }

  private static async getImageAsBase64(imageUrl: string): Promise<string> {
    try {
      const response = await fetch(imageUrl);
      if (!response.ok) {
        throw new Error(`Impossible de charger l'image: ${response.status} ${response.statusText}`);
      }
      const blob = await response.blob();
      return await new Promise((resolve, reject) => {
        const reader = new FileReader();
        reader.onloadend = () => {
          if (typeof reader.result === 'string') {
            resolve(reader.result);
          } else {
            reject(new Error('Échec de la conversion en base64'));
          }
        };
        reader.onerror = (error) => reject(error);
        reader.readAsDataURL(blob);
      });
    } catch (error) {
      console.error('Erreur lors du chargement de l\'image:', error);
      throw new Error(`Impossible de convertir l'image: ${errorMessage(error)}`);
    }
  }
}
