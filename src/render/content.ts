import { LLMClient, WebSource, LLMProgress } from '../llm/client';
import { ConnectorTools, toolOptions } from '../llm/client';
import { Attachment } from '../llm/attachments';
import { LLMSettings } from '../state/settings';
import { patternLabel, PATTERNS } from '../planner/catalog';
import { libraryVisual } from '../state/library';
import { activeSkillDef, trameSlide } from '../skills/active';
import { dataSpec } from '../skills/figures';
import { PlanDoc, PlanSlide, sectionNumbers } from '../planner/plan';
import { Rect } from '../template/profile';
import { reserve } from './compose';
import { loadVisuals, takeawayOf, Visual, VisualBudget, visualBudgets, visualFits, visualItems } from './visuals';
import { specText } from './build';
import { AnySpec, normalise, SPEC_GUIDES, SPEC_SCHEMAS } from './specs';

export const CONTENT_PROMPT_VERSION = 'content-5';

/** Au-delà, les fichiers ne sont pas renvoyés à chaque diapositive (le plan en a repris l'essentiel). */
const FILES_PER_SLIDE_MAX = 4 * 1024 * 1024;

const SYSTEM = `Tu rédiges le contenu d'UNE diapositive d'une présentation professionnelle d'In Extenso (expertise comptable et conseil), en français.

Règles :
- La diapositive a déjà un titre et une ligne « message » (la phrase à retenir) : ton contenu les étaye, sans les répéter.
- Style de consultant : phrases courtes et factuelles, verbes d'action, pas de jargon creux, pas de point d'exclamation, pas d'emoji.
- Respecte strictement le nombre d'éléments et les budgets de mots du modèle : le texte doit tenir dans la place prévue.
- N'invente jamais de chiffre, de date, de nom ni de source. Si une donnée manque, écris « [à compléter : ce qu'il faut] » ; pour un chiffre clé inconnu, mets « XX » dans la valeur et précise dans le libellé.
- Reprends fidèlement les informations données par l'utilisateur et celles des fichiers joints.
- Si la recherche web est disponible, utilise-la seulement pour un fait public précis (chiffre de marché, réglementation) et cite la source en fin de texte entre parenthèses (« source : … »).
- Pas de puce, de numéro ni de tiret en début de texte : la mise en forme est faite par l'application.
- Majuscule seulement en début de phrase et aux noms propres.`;

function outline(plan: PlanDoc, current: PlanSlide): string {
  const nums = sectionNumbers(plan);
  return plan.sections
    .map((s) => {
      const n = nums.get(s.id);
      const lines = s.slides.map((x) => `   ${x.id === current.id ? '→' : '-'} ${x.title} : ${x.message}`);
      return [`${n ? `${n} ` : ''}${s.title}`, ...lines].join('\n');
    })
    .join('\n');
}

const budgetText = (b: VisualBudget) => `${b.n} éléments : titre de ${b.title} caractères au plus${b.text ? `, texte de ${b.text} caractères au plus (espaces compris, tous les points d'un élément réunis)` : ''}`;

/** Ce que les visuels de la charte savent présenter, dit au rédacteur. */
export function visualGuide(lib: Visual[], pattern: AnySpec['pattern'], area: Rect, count?: number): string {
  const grids = lib.filter((v) => v.grid && v.fits[pattern]);
  if (grids.length) {
    const g = grids.map((v) => v.grid!).sort((a, b) => b.rows * b.cols - a.rows * a.cols)[0];
    return `Visuels de la charte pour ce modèle : ${g.rows} lignes et ${g.cols} colonnes de valeurs au plus, cellules très courtes${grids.every((v) => v.grid!.highlight) ? ' ; ils mettent une colonne en avant : renseigne highlight si une option ou une colonne se distingue vraiment, sinon 0' : ''}. Reste dans ces limites quand le contenu le permet.`;
  }
  // Le bandeau de conclusion prend de la place : longueurs calculées avec lui, sinon sans lui
  const withNote = visualBudgets(lib, pattern, reserve(area, '-'));
  const alone = visualBudgets(lib, pattern, area).filter((b) => !withNote.some((x) => x.n === b.n));
  const budgets = [...withNote.map((b) => ({ ...b, bare: false })), ...alone.map((b) => ({ ...b, bare: true }))].filter((b) => !count || b.n === count).sort((a, b) => a.n - b.n);
  if (!budgets.length) return '';
  return `Visuels de la charte pour ce modèle (sans eux, la diapositive est dessinée simplement) :\n${budgets.map((b) => `- ${budgetText(b)}${b.bare ? ' ; takeaway : « »' : ''}`).join('\n')}\n${count ? 'Respecte ces longueurs.' : "Prends un de ces nombres d'éléments quand le contenu s'y prête (points voisins réunis plutôt qu'une information retirée, jamais d'élément inventé), et respecte ses longueurs."}`;
}

const digits = (s: string) => new Set(s.match(/\d+(?:[.,]\d+)?/g) ?? []);

/** Textes trop longs pour tous les visuels de ce nombre d'éléments : resserrés une fois, chiffres gardés. */
export async function fitToVisuals(spec: AnySpec, opts: { settings: LLMSettings; area: Rect; signal?: AbortSignal }): Promise<AnySpec> {
  if (opts.settings.visuals === false) return spec;
  const lib = await loadVisuals().catch(() => [] as Visual[]);
  const n = visualItems(spec)?.length;
  const area = reserve(opts.area, takeawayOf(spec));
  if (!n || lib.some((v) => visualFits(v, spec, area))) return spec;
  const guide = visualGuide(lib, spec.pattern, opts.area, n);
  // Bien plus long que la place offerte : le resserrer perdrait du sens, il est dessiné simplement
  const room = visualBudgets(lib, spec.pattern, opts.area).find((b) => b.n === n)?.text ?? 0;
  if (!guide || Math.max(...visualItems(spec)!.map((x) => x.text.length)) > Math.max(40, room * 1.8)) return spec;
  try {
    const out = await new LLMClient({ ...opts.settings, webSearch: false }).structured(
      [
        { role: 'system', content: `Tu resserres les textes d'une diapositive In Extenso, en français, pour qu'ils tiennent dans son visuel. Même nombre d'éléments, même ordre, même sens. Garde tous les chiffres, dates, noms et mentions « [à compléter …] » ; coupe les mots de liaison et les redites. N'ajoute rien. Une phrase coupée reste compréhensible.\n${guide}` },
        { role: 'user', content: `Contenu actuel (JSON) :\n${JSON.stringify(spec.spec)}` },
      ],
      SPEC_SCHEMAS[spec.pattern],
      `resserre_${spec.pattern}`,
      { signal: opts.signal }
    );
    const next = normalise({ pattern: spec.pattern, spec: out } as AnySpec);
    const after = digits(specText(next));
    const kept = [...digits(specText(spec))].every((d) => after.has(d));
    const fits = lib.some((v) => visualFits(v, next, reserve(opts.area, takeawayOf(next))));
    return kept && fits && visualItems(next)?.length === n ? next : spec;
  } catch (e) {
    if (opts.signal?.aborted) throw e;
    return spec;
  }
}

/** Rédige le contenu détaillé d'une diapositive de contenu selon son modèle. */
export async function writeSlideContent(opts: {
  settings: LLMSettings;
  plan: PlanDoc;
  slide: PlanSlide;
  brief: string;
  attachments?: Attachment[];
  signal?: AbortSignal;
  onSources?: (s: WebSource[]) => void;
  /** Outils des connecteurs (données de l'utilisateur) et leurs consignes */
  tools?: ConnectorTools;
  /** Avancement de la rédaction (réflexion du modèle, texte produit) */
  onProgress?: (p: LLMProgress) => void;
  /** Zone de contenu du cadre : les textes sont calibrés pour les visuels de la charte */
  area?: Rect;
  /** Contenu à reprendre en entier : longueurs indicatives, aucun resserrage */
  whole?: boolean;
}): Promise<AnySpec> {
  const files = opts.attachments?.length && opts.attachments.reduce((n, a) => n + (a.dataUrl?.length ?? a.text?.length ?? 0), 0) <= FILES_PER_SLIDE_MAX ? opts.attachments : undefined;
  const { plan, slide } = opts;
  const pattern = slide.pattern;
  // Trame avec données : tableau, graphique ou chiffres posés par le code, sans rédaction
  const posed = opts.whole ? undefined : dataSpec(activeSkillDef(), trameSlide(slide.trame), pattern, slide.content);
  if (posed) return posed;
  const def = PATTERNS.find((p) => p.id === pattern);
  const chosen = libraryVisual(slide.visual);
  const expected = trameSlide(slide.trame)?.content;
  const lib = opts.area && opts.settings.visuals !== false && slide.visual !== 'none' ? await loadVisuals().catch(() => [] as Visual[]) : [];
  const guide = opts.area && lib.length ? visualGuide(chosen?.fits[pattern] ? lib.filter((v) => v.id === chosen.id) : lib, pattern, opts.area) : '';
  const user = [
    `Présentation : « ${plan.title} »${plan.subtitle ? ` — ${plan.subtitle}` : ''}`,
    opts.brief ? `Demande de l'utilisateur (extraits) :\n${opts.brief}` : '',
    `Plan (→ = diapositive à rédiger) :\n${outline(plan, slide)}`,
    `Diapositive à rédiger :\n- Titre : ${slide.title}\n- Message : ${slide.message}\n- Contenu prévu : ${slide.content || '(non précisé)'}${expected ? `\n- Attendu par la trame du Skill : ${expected}` : ''}`,
    `Modèle « ${patternLabel(pattern)} » (${def?.when ?? ''}).\nFormat : ${SPEC_GUIDES[pattern]}`,
    chosen?.grid && chosen.fits[pattern]
      ? `Visuel choisi par l'utilisateur : « ${chosen.label} », un tableau de ${chosen.grid.rows} lignes et ${chosen.grid.cols} colonnes de valeurs au plus${chosen.grid.highlight ? ', avec une colonne mise en avant : renseigne highlight (option recommandée)' : ''}. Textes très courts.`
      : chosen?.fits[pattern]?.length ? `Visuel choisi par l'utilisateur : « ${chosen.label} ». Produis exactement ${chosen.fits[pattern].join(' ou ')} éléments, aux textes courts.` : '',
    guide && opts.whole ? `${guide}\nReprendre toutes les informations passe avant ces longueurs.` : guide,
  ]
    .filter(Boolean)
    .join('\n\n');
  const client = new LLMClient(opts.settings);
  const spec = await client.structured(
    [
      { role: 'system', content: opts.tools?.prompt ? `${SYSTEM}\n\n${opts.tools.prompt}` : SYSTEM },
      { role: 'user', content: user, attachments: files },
    ],
    SPEC_SCHEMAS[pattern],
    `diapositive_${pattern}`,
    { signal: opts.signal, webSearch: opts.settings.webSearch, onSources: opts.onSources, onProgress: opts.onProgress, ...toolOptions(opts.tools) }
  );
  const written = normalise({ pattern, spec } as AnySpec);
  return opts.area && lib.length && !opts.whole ? fitToVisuals(written, { settings: opts.settings, area: opts.area, signal: opts.signal }) : written;
}
