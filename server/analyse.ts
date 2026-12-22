import { readModels, readSecrets } from './store.ts';

/**
 * Analyse d'une diapositive importée par l'IA (clé de l'application) : modèle de diapositive à
 * rattacher, nombre d'éléments, rôle de chaque zone de texte, formes à retirer, diagnostic.
 * L'IA ne produit que cette proposition ; le visuel est construit par le code.
 */
export interface Proposal {
  pattern: string;
  count: number;
  label: string;
  alsoFits: { pattern: string; count: number }[];
  items: { shapes: { id: number; paras: string[] }[] }[];
  remove: number[];
  diagnostic: string;
  suitable: boolean;
  highlight: number;
}

const FIELDS = `Rôles possibles de CHAQUE PARAGRAPHE d'une zone de texte rattachée à un élément :
- value : chiffre, numéro ou date mis en avant (« 450+ », « 01 », « 2027 ») ;
- title : titre court de l'élément ;
- text : texte descriptif de l'élément ;
- lead : titre en gras suivi du texte dans le même paragraphe ;
- heading : date et titre ensemble (« 2027 · Titre »), pour les frises ;
- keep : texte fixe du dessin, gardé tel quel (rare : libellé décoratif utile) ;
- drop : paragraphe effacé (sous-titre d'exemple comme « INFOGRAPHIC », paragraphe vide).
Chaque élément doit avoir un title (ou lead/heading) ; un même champ une seule fois par élément.
Champs attendus par modèle : cards (title, text) ; kpis (value, title, text) ; process (title, text) ;
timeline (value ou heading, title, text) ; rows (title, text ou lead) ; columns (title, text) ;
swot, pyramid (title, text ; 4 éléments) ; funnel (title, text ; 5 éléments).
TABLEAUX : si la diapositive est un tableau ou une matrice (en-têtes de colonnes, libellés de lignes, valeurs au croisement), choisis
pattern « comparison » (2 ou 3 options comparées sur des critères, textes) ou « table » (valeurs, chiffres, coches), mets TOUTES les zones
du tableau dans UN SEUL élément (items à une entrée) avec ces rôles de paragraphe : head (en-tête de colonne), label (libellé de ligne),
cell (cellule), corner (titre au-dessus des libellés), keep, drop ; la ligne et la colonne sont déduites des positions. Indique dans
highlight le numéro (à partir de 1, colonnes de valeurs seulement, de gauche à droite) de la colonne visuellement mise en avant
(couleur forte, plus large, « nous »), ou 0. count = nombre de lignes de valeurs.`;

const pickModel = () => {
  const m = readModels();
  return m.default || m.allowed[0]?.id || 'claude-sonnet-5-5';
};

export async function analyseSlide(input: { image?: Buffer; shapes: unknown[]; patterns: unknown[] }): Promise<{ proposal?: Proposal; model: string; error?: string }> {
  const model = pickModel();
  const { endpoint, appKey } = readSecrets().litellm ?? {};
  if (!endpoint || !appKey) return { model, error: "Renseignez d'abord la clé LiteLLM de l'application." };
  const system = `Tu aides l'administrateur d'InexIA PowerPoint à transformer une diapositive d'une trame graphique en visuel réutilisable.
Un visuel présente le contenu d'un modèle de diapositive : un nombre fixe d'éléments, chaque élément occupant une ou plusieurs zones de texte.
Les zones de texte d'exemple (Lorem ipsum, « Votre titre ici », textes en anglais) deviennent des champs ; le titre de la diapositive, les consignes et les textes hors du visuel sont à retirer ; les pictogrammes et formes décoratives restent.
${FIELDS}
Modèles disponibles (id : quand l'utiliser) :
${JSON.stringify(input.patterns)}
Réponds UNIQUEMENT par un objet JSON :
{"suitable": true|false, "pattern": "<id>", "count": <nombre d'éléments>, "label": "<nom court en français, 2 à 5 mots, ex. « Quatre chevrons »>",
 "alsoFits": [{"pattern": "<id>", "count": <n>}],
 "items": [{"shapes": [{"id": <id de zone>, "paras": ["<rôle du paragraphe 1>", "<rôle du paragraphe 2>", …]}]}],
 "remove": [<id de zones à retirer>],
 "highlight": <colonne mise en avant d'un tableau, ou 0>,
 "diagnostic": "<2 à 4 phrases : ce que montre la diapositive, points d'attention (texte dans une image, zones trop petites, éléments non modifiables, ordre de lecture)>"}
Le tableau paras a autant d'entrées que la zone a de paragraphes (vides compris).
Ordonne les éléments dans l'ordre de lecture (gauche à droite, haut en bas, ou ordre des numéros). Chaque zone de texte d'exemple doit être soit dans un élément, soit dans remove. suitable=false si la diapositive ne peut pas devenir un visuel (photo, graphique, texte libre).`;
  const content: unknown[] = [{ type: 'text', text: `Zones de texte de la diapositive (id, nom, position et taille en cm, paragraphes) :\n${JSON.stringify(input.shapes)}` }];
  if (input.image) content.unshift({ type: 'image_url', image_url: { url: `data:image/png;base64,${input.image.toString('base64')}` } });
  try {
    const res = await fetch(`${endpoint.trim().replace(/\/+$/, '').replace(/\/v1$/, '')}/v1/chat/completions`, {
      method: 'POST',
      headers: { Authorization: `Bearer ${appKey}`, 'Content-Type': 'application/json' },
      body: JSON.stringify({ model, max_tokens: 6000, messages: [{ role: 'system', content: system }, { role: 'user', content }] }),
    });
    if (!res.ok) return { model, error: `LiteLLM a répondu ${res.status} : ${(await res.text()).slice(0, 200)}` };
    const j = (await res.json()) as { choices?: { message?: { content?: string } }[] };
    const text = j.choices?.[0]?.message?.content ?? '';
    const json = text.slice(text.indexOf('{'), text.lastIndexOf('}') + 1);
    const p = JSON.parse(json) as Proposal;
    return {
      model,
      proposal: {
        suitable: p.suitable !== false,
        pattern: String(p.pattern ?? ''),
        count: Number(p.count) || (p.items?.length ?? 0),
        label: String(p.label ?? '').trim(),
        alsoFits: Array.isArray(p.alsoFits) ? p.alsoFits.filter((x) => x && x.pattern) : [],
        items: Array.isArray(p.items) ? p.items.map((it) => ({ shapes: (it.shapes ?? []).map((s) => ({ id: Number(s.id), paras: Array.isArray(s.paras) ? s.paras.map(String) : [] })) })) : [],
        remove: Array.isArray(p.remove) ? p.remove.map(Number).filter(Number.isFinite) : [],
        diagnostic: String(p.diagnostic ?? ''),
        highlight: Math.max(0, Math.round(Number(p.highlight) || 0)),
      },
    };
  } catch (e) {
    return { model, error: `Réponse de l'IA illisible : ${e instanceof Error ? e.message : String(e)}` };
  }
}
