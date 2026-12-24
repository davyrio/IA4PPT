import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { AlertCircle, Check, FileUp, Loader2, Sparkles, Trash2, Wand2, X } from 'lucide-react';
import { addLibraryVisual, AdminError, AdminLibrary, analyseSlide, CharterInfo, deleteImport, getCharter, getImport, ImportMeta, importSource, listImports, putCharter, slidePreviewUrl, uploadImport } from '../../admin/api';
import { buildVisual, BuiltVisual, cropThumb, Deck, defaultRoles, FIELDS, GRID_PATTERNS, GRID_ROLES, isGridRole, ItemShape, openDeck, Role, ROLES, slideInfo, SlideInfo } from '../../admin/visualBuilder';
import { thumbUrl } from '../../state/library';

/** Modèles que les visuels de la trame savent présenter (champs value, title, text). */
const VISUAL_PATTERNS = ['cards', 'kpis', 'process', 'timeline', 'rows', 'columns', 'swot', 'pyramid', 'funnel', 'table', 'comparison'];
const GRID_COLORS: Record<string, string> = { head: '#E4032E', label: '#0F7DC2', cell: '#2E9E5B', corner: '#F58220' };
const FIXED: Record<string, number> = { swot: 4 };
const COLORS = ['#E4032E', '#0F7DC2', '#2E9E5B', '#F58220', '#8981B5', '#00A3AD', '#B8860B', '#C2185B', '#5D4037', '#455A64', '#7CB342', '#3949AB'];

type Lib = AdminLibrary;
type Assign = { item: number; paras: Role[] } | 'keep' | 'remove';

const slug = (s: string) =>
  s
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, '-')
    .replace(/^-|-$/g, '')
    .slice(0, 40);

/** Import d'un PPTX → choix d'une diapositive → rattachement (IA puis admin) → visuel construit par le code. */
export function ImportVisuals({ lib, onLibrary, fail }: { lib: Lib; onLibrary: (l: Lib) => void; fail: (e: unknown) => string }) {
  const [imports, setImports] = useState<ImportMeta[] | null>(null);
  const [current, setCurrent] = useState<ImportMeta | null>(null);
  const [deck, setDeck] = useState<Deck | null>(null);
  const [slide, setSlide] = useState<number | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [uploading, setUploading] = useState(false);
  const [asking, setAsking] = useState<string | null>(null);
  const input = useRef<HTMLInputElement>(null);
  const [charter, setCharter] = useState<CharterInfo | null>(null);

  const refresh = useCallback(() => {
    listImports()
      .then((r) => setImports(r.imports))
      .catch((e) => setError(fail(e)));
    getCharter()
      .then((r) => setCharter(r.charter))
      .catch(() => undefined);
  }, [fail]);
  useEffect(refresh, [refresh]);

  // Aperçus en cours de rendu : état relu chaque seconde
  useEffect(() => {
    if (current?.status !== 'rendering') return;
    const t = setInterval(() => {
      getImport(current.id)
        .then((m) => {
          setCurrent(m);
          if (m.status !== 'rendering') refresh();
        })
        .catch(() => undefined);
    }, 1000);
    return () => clearInterval(t);
  }, [current, refresh]);

  const open = async (m: ImportMeta) => {
    setCurrent(m);
    setSlide(null);
    setDeck(null);
    setError(null);
    try {
      setDeck(await openDeck(await importSource(m.id)));
    } catch (e) {
      setError(`Lecture du PPTX impossible : ${fail(e)}`);
    }
  };

  const upload = async (f: File) => {
    setUploading(true);
    setError(null);
    try {
      const m = await uploadImport(f);
      refresh();
      await open(m);
    } catch (e) {
      setError(fail(e));
    } finally {
      setUploading(false);
      if (input.current) input.current.value = '';
    }
  };

  const chooseCharter = async (m: ImportMeta) => {
    setError(null);
    try {
      setCharter((await putCharter(m.id)).charter);
    } catch (e) {
      setError(fail(e));
    }
  };

  const remove = async (m: ImportMeta) => {
    setAsking(null);
    await deleteImport(m.id).catch((e) => setError(fail(e)));
    if (current?.id === m.id) {
      setCurrent(null);
      setDeck(null);
      setSlide(null);
    }
    refresh();
  };

  const count = deck?.paths.length ?? current?.total ?? 0;
  const previews = current && current.status !== 'no-preview' && current.status !== 'error';

  return (
    <div className="space-y-6">
      <section className="rounded-2xl border border-ink-200/80 bg-white shadow-[0_1px_2px_rgba(0,0,0,0.04)] dark:border-ink-800 dark:bg-ink-900">
        <header className="flex items-start gap-3 border-b border-ink-100 px-5 py-4 dark:border-ink-800">
          <div className="min-w-0 flex-1">
            <h2 className="text-[15px] font-semibold">Fichiers importés</h2>
            <p className="mt-0.5 text-[12.5px] text-ink-500">Les aperçus sont rendus par PowerPoint sur le serveur. Supprimer un import ne retire ni les visuels déjà ajoutés, ni le masque.</p>
            <p className="mt-0.5 text-[12.5px] text-ink-500">{charter ? `Masque ajouté aux présentations hors charte : ${charter.name ? `« ${charter.name} »` : 'enregistré'}.` : 'Aucun masque In Extenso : les présentations d\'un autre masque ne peuvent pas être mises à la charte.'}</p>
          </div>
          <input ref={input} type="file" accept=".pptx,application/vnd.openxmlformats-officedocument.presentationml.presentation" className="hidden" onChange={(e) => e.target.files?.[0] && upload(e.target.files[0])} />
          <button className="btn-primary px-3 py-1.5 text-[13px]" onClick={() => input.current?.click()} disabled={uploading}>
            {uploading ? <Loader2 className="h-3.5 w-3.5 animate-spin" /> : <FileUp className="h-3.5 w-3.5" />} Importer un PPTX
          </button>
        </header>
        {error && (
          <p className="mx-5 mt-4 flex items-start gap-2 rounded-lg bg-danger-50 px-3 py-2 text-[13px] text-danger-700 dark:bg-danger-700/10 dark:text-danger-100">
            <AlertCircle className="mt-0.5 h-4 w-4 shrink-0" /> {error}
          </p>
        )}
        {imports && imports.length === 0 && <p className="px-5 py-8 text-center text-[13px] text-ink-500">Aucun fichier importé. Importez un PPTX de la trame pour en tirer des visuels.</p>}
        {imports && imports.length > 0 && (
          <ul className="divide-y divide-ink-100 dark:divide-ink-800">
            {imports.map((m) => (
              <li key={m.id} className={`flex items-center gap-3 px-5 py-2.5 text-[13px] ${current?.id === m.id ? 'bg-ink-50 dark:bg-ink-800/60' : ''}`}>
                <FileUp className="h-4 w-4 shrink-0 text-ink-400" />
                <button className="min-w-0 flex-1 truncate text-left font-medium hover:underline" onClick={() => open(m)} title="Ouvrir">
                  {m.name}
                </button>
                <span className="shrink-0 text-[12.5px] text-ink-500">
                  {m.status === 'rendering' ? `aperçus ${m.rendered}/${m.total ?? '…'}` : m.status === 'no-preview' ? 'sans aperçus' : m.status === 'error' ? 'aperçus en échec' : `${m.total} diapositives`} · {new Date(m.uploadedAt).toLocaleDateString('fr-FR')}
                </span>
                {charter?.importId === m.id ? (
                  <span className="shrink-0 rounded-full bg-emerald-50 px-2 py-0.5 text-[11.5px] text-emerald-700 dark:bg-emerald-500/10 dark:text-emerald-300">Masque de la charte</span>
                ) : (
                  <button className="shrink-0 rounded-md px-2 py-0.5 text-[12.5px] text-ink-500 hover:bg-ink-100 dark:hover:bg-ink-800" onClick={() => chooseCharter(m)} title="Le masque de ce fichier sera ajouté aux présentations qui n'ont pas celui d'In Extenso">
                    Utiliser son masque
                  </button>
                )}
                {asking === m.id ? (
                  <span className="flex shrink-0 items-center gap-2">
                    <span className="text-[12.5px] text-ink-500">Supprimer l'import ?</span>
                    <button className="rounded-md bg-red-600 px-2 py-0.5 text-[12.5px] font-medium text-white hover:bg-red-700" onClick={() => remove(m)}>
                      Supprimer
                    </button>
                    <button className="rounded-md px-2 py-0.5 text-[12.5px] text-ink-500 hover:bg-ink-100 dark:hover:bg-ink-800" onClick={() => setAsking(null)}>
                      Annuler
                    </button>
                  </span>
                ) : (
                  <button className="icon-btn h-7 w-7" title="Supprimer l'import" onClick={() => setAsking(m.id)}>
                    <Trash2 className="h-3.5 w-3.5" />
                  </button>
                )}
              </li>
            ))}
          </ul>
        )}
      </section>

      {current && (
        <section className="rounded-2xl border border-ink-200/80 bg-white p-5 shadow-[0_1px_2px_rgba(0,0,0,0.04)] dark:border-ink-800 dark:bg-ink-900">
          <h2 className="mb-3 text-[15px] font-semibold">
            {current.name}
            {slide !== null && <span className="font-normal text-ink-500"> · diapositive {slide}</span>}
          </h2>
          {current.status === 'rendering' && (
            <p className="mb-2 flex items-center gap-2 text-[11px] text-ink-500">
              <Loader2 className="h-3 w-3 animate-spin" /> PowerPoint prépare les aperçus ({current.rendered}/{current.total ?? '…'})…
            </p>
          )}
          {current.status === 'error' && <p className="mb-2 text-[11px] text-amber-700">Aperçus indisponibles ({current.error}) : choisissez la diapositive par son numéro.</p>}
          {current.status === 'no-preview' && <p className="mb-2 text-[11px] text-ink-500">Pas d'aperçus sur ce serveur (PowerPoint absent) : choisissez la diapositive par son numéro.</p>}
          {!deck && !error && (
            <p className="flex items-center gap-2 text-[11px] text-ink-500">
              <Loader2 className="h-3 w-3 animate-spin" /> Lecture du PPTX…
            </p>
          )}
          {deck && slide === null && (
            <div className="grid max-h-[70vh] grid-cols-3 gap-3 overflow-y-auto pr-1 md:grid-cols-4 xl:grid-cols-6">
              {Array.from({ length: count }, (_, i) => i + 1).map((n) => (
                <button key={n} className="group rounded-lg border border-ink-200 p-1 text-left transition hover:border-brand-500 hover:shadow-md dark:border-ink-700" onClick={() => setSlide(n)}>
                  {previews && (current.status === 'ready' || n <= current.rendered) ? (
                    <img src={slidePreviewUrl(current.id, n)} alt={`Diapositive ${n}`} loading="lazy" className="aspect-video w-full bg-white object-contain" />
                  ) : (
                    <span className="flex aspect-video w-full items-center justify-center bg-ink-50 text-ink-400 dark:bg-ink-800">{n}</span>
                  )}
                  <span className="block px-1 pt-1 text-[11.5px] text-ink-500 group-hover:text-brand-600">Diapositive {n}</span>
                </button>
              ))}
            </div>
          )}
          {deck && slide !== null && (
            <SlideEditor
              key={`${current.id}-${slide}`}
              imp={current}
              deck={deck}
              slide={slide}
              lib={lib}
              preview={previews ? slidePreviewUrl(current.id, slide) : undefined}
              onBack={() => setSlide(null)}
              onLibrary={onLibrary}
              fail={fail}
            />
          )}
        </section>
      )}
    </div>
  );
}

function SlideEditor({ imp, deck, slide, lib, preview, onBack, onLibrary, fail }: { imp: ImportMeta; deck: Deck; slide: number; lib: Lib; preview?: string; onBack: () => void; onLibrary: (l: Lib) => void; fail: (e: unknown) => string }) {
  const [info, setInfo] = useState<SlideInfo | null>(null);
  const [assign, setAssign] = useState<Map<number, Assign>>(new Map());
  const [pattern, setPattern] = useState('cards');
  const [also, setAlso] = useState<string[]>([]);
  const [label, setLabel] = useState('');
  const [id, setId] = useState('');
  const [grow, setGrow] = useState(1.05);
  const [highlight, setHighlight] = useState(0);
  const gridMode = GRID_PATTERNS.includes(pattern);
  const [analysis, setAnalysis] = useState<{ busy: boolean; diagnostic?: string; model?: string; error?: string; unsuitable?: boolean }>({ busy: false });
  const [built, setBuilt] = useState<{ result: BuiltVisual; thumb?: string } | null>(null);
  const [state, setState] = useState<{ busy?: boolean; error?: string; added?: string; conflict?: boolean }>({});
  const [focus, setFocus] = useState<number | null>(null);

  useEffect(() => {
    slideInfo(deck, slide)
      .then((s) => {
        setInfo(s);
        setAssign(new Map(s.shapes.map((z) => [z.id, z.placeholder ? 'remove' : 'keep'])));
      })
      .catch((e) => setState({ error: String(e) }));
  }, [deck, slide]);

  // Éléments numérotés dans l'ordre de leur numéro (trous resserrés)
  const items = useMemo(() => {
    const byItem = new Map<number, ItemShape[]>();
    for (const [sid, a] of assign) if (typeof a === 'object') byItem.set(a.item, [...(byItem.get(a.item) ?? []), { id: sid, paras: a.paras }]);
    return [...byItem.entries()].sort((a, b) => a[0] - b[0]).map(([, z]) => z);
  }, [assign]);
  const itemNumbers = useMemo(() => [...new Set([...assign.values()].flatMap((a) => (typeof a === 'object' ? [a.item] : [])))].sort((a, b) => a - b), [assign]);
  const maxItem = Math.max(0, ...itemNumbers);

  const checks = useMemo(() => {
    const out: string[] = [];
    if (gridMode) {
      const roles = items.flat().flatMap((z) => z.paras);
      if (!roles.includes('head')) out.push('Tableau : indiquez les en-têtes de colonnes.');
      if (!roles.includes('cell')) out.push('Tableau : indiquez les cellules.');
      if (items.length > 1) out.push('Tableau : toutes les zones vont dans « Tableau ».');
      return out;
    }
    if (!items.length) return ['Rattachez au moins une zone de texte à un élément.'];
    const sets = items.map((z) => [...new Set(z.flatMap((s) => s.paras.flatMap((r) => FIELDS[r])))].sort().join('+'));
    const dup = items.findIndex((z) => {
      const f = z.flatMap((s) => s.paras.filter((r) => FIELDS[r].length));
      return new Set(f).size !== f.length;
    });
    if (dup >= 0) out.push(`Élément ${dup + 1} : un même rôle sur deux paragraphes.`);
    if (new Set(sets).size > 1) out.push(`Les éléments n'ont pas tous les mêmes champs (${[...new Set(sets)].join(' / ')}).`);
    if (sets.some((s) => !s.includes('title'))) out.push("Un élément n'a pas de titre : le titre est le champ principal de chaque modèle.");
    if (pattern === 'kpis' && sets.some((s) => !s.includes('value'))) out.push('Chiffres clés : chaque élément doit avoir un chiffre (rôle « Chiffre / numéro / date »).');
    if (FIXED[pattern] && items.length !== FIXED[pattern]) out.push(`Ce modèle a toujours ${FIXED[pattern]} éléments.`);
    if (items.length > 12) out.push('12 éléments au plus.');
    return out;
  }, [items, pattern, gridMode]);

  // Changement de nature (éléments ↔ tableau) : rattachements remis à zéro
  const choosePattern = (p: string) => {
    if (GRID_PATTERNS.includes(p) !== gridMode && info) setAssign(new Map(info.shapes.map((z) => [z.id, z.placeholder ? 'remove' : 'keep'])));
    setPattern(p);
    setAlso((a) => a.filter((x) => x !== p && GRID_PATTERNS.includes(x) === GRID_PATTERNS.includes(p)));
    setBuilt(null);
  };

  const set = (sid: number, a: Assign) => {
    setBuilt(null);
    setAssign((m) => new Map(m).set(sid, a));
  };

  const analyse = async () => {
    if (!info) return;
    setAnalysis({ busy: true });
    const shapes = info.shapes.map((z) => ({ id: z.id, name: z.name, x: +z.x.toFixed(1), y: +z.y.toFixed(1), w: +z.w.toFixed(1), h: +z.h.toFixed(1), size: z.size, placeholder: z.placeholder || undefined, paras: z.paras.slice(0, 4).map((t) => t.slice(0, 90)) }));
    const patterns = lib.patterns.filter((p) => VISUAL_PATTERNS.includes(p.id)).map((p) => ({ id: p.id, label: p.label, when: p.when }));
    try {
      const r = await analyseSlide({ importId: imp.id, slide, shapes, patterns });
      if (!r.proposal) return setAnalysis({ busy: false, error: r.error ?? 'Pas de proposition.', model: r.model });
      const p = r.proposal;
      const next = new Map<number, Assign>(info.shapes.map((z) => [z.id, z.placeholder ? 'remove' : 'keep']));
      const grid = GRID_PATTERNS.includes(p.pattern);
      const roles = new Set<string>((grid ? GRID_ROLES : ROLES).map((x) => x.id));
      const paraCount = new Map(info.shapes.map((z) => [z.id, z.paras]));
      p.items.forEach((it, i) =>
        it.shapes.forEach((s) => {
          const paras = paraCount.get(s.id);
          if (!paras) return;
          next.set(s.id, { item: grid ? 0 : i + 1, paras: paras.map((t, j) => (roles.has(s.paras[j]) ? (s.paras[j] as Role) : t.trim() ? 'keep' : 'drop')) });
        })
      );
      setHighlight(grid ? p.highlight : 0);
      p.remove.forEach((sid) => next.has(sid) && next.set(sid, 'remove'));
      setAssign(next);
      if (VISUAL_PATTERNS.includes(p.pattern)) setPattern(p.pattern);
      setAlso(p.alsoFits.filter((x) => VISUAL_PATTERNS.includes(x.pattern) && x.pattern !== p.pattern && GRID_PATTERNS.includes(x.pattern) === grid && (grid || Number(x.count) === p.items.length)).map((x) => x.pattern));
      if (p.label) {
        setLabel(p.label);
        setId(uniqueId(slug(p.label), lib));
      }
      setBuilt(null);
      setAnalysis({ busy: false, diagnostic: p.diagnostic, model: r.model, unsuitable: !p.suitable });
    } catch (e) {
      setAnalysis({ busy: false, error: fail(e) });
    }
  };

  const build = async () => {
    setState({ busy: true });
    try {
      const fits: Record<string, number[]> = { [pattern]: [items.length] };
      for (const a of also) fits[a] = [items.length];
      const result = await buildVisual(deck, slide, { id: id || uniqueId(slug(label || 'visuel'), lib), label: label || 'Visuel importé', fits, items: gridMode ? [] : items, grid: gridMode ? { shapes: items.flat(), highlight } : undefined, remove: [...assign].filter(([, a]) => a === 'remove').map(([k]) => k), grow, source: `${imp.name} p. ${slide}` });
      const thumb = preview ? await cropThumb(preview, result.bbox, deck).catch(() => undefined) : undefined;
      setBuilt({ result, thumb });
      setState({});
    } catch (e) {
      setState({ error: e instanceof Error ? e.message : String(e) });
    }
  };

  const add = async (replace = false) => {
    if (!built) return;
    setState({ busy: true });
    try {
      const l = await addLibraryVisual(built.result.visual, built.thumb, replace);
      onLibrary(l);
      setState({ added: built.result.visual.label });
    } catch (e) {
      setState({ error: fail(e), conflict: e instanceof AdminError && e.status === 409 });
    }
  };

  const colorOf = (a: Assign | undefined) => (typeof a !== 'object' ? undefined : a.item === 0 ? GRID_COLORS[a.paras.find(isGridRole) ?? ''] ?? '#999' : COLORS[(a.item - 1) % COLORS.length]);
  const wCm = deck.cx / 360000;
  const hCm = deck.cy / 360000;
  const sorted = info ? [...info.shapes].sort((a, b) => a.y - b.y || a.x - b.x) : [];

  return (
    <div className="space-y-3">
      <div className="flex items-center gap-2 text-[11px]">
        <button className="rounded-md px-1.5 py-0.5 text-ink-500 hover:bg-ink-100 dark:hover:bg-ink-800" onClick={onBack}>
          ← Diapositives
        </button>
        <span className="font-medium text-ink-700 dark:text-ink-200">
          {imp.name} · p. {slide}
        </span>
        <button className="btn-primary ml-auto px-2.5 py-1 text-[11px]" onClick={analyse} disabled={!info || analysis.busy}>
          {analysis.busy ? <Loader2 className="h-3 w-3 animate-spin" /> : <Sparkles className="h-3 w-3" />} Analyser avec l'IA
        </button>
      </div>

      {/* Aperçu de la diapositive, zones de texte colorées par élément */}
      <div className="relative w-full overflow-hidden rounded border border-ink-200 bg-white dark:border-ink-700" style={{ aspectRatio: `${deck.cx} / ${deck.cy}` }}>
        {preview && <img src={preview} alt="" className="absolute inset-0 h-full w-full" />}
        {sorted.map((z) => {
          const a = assign.get(z.id);
          const c = colorOf(a);
          return (
            <button
              key={z.id}
              title={`${z.name} : ${z.paras.join(' / ').slice(0, 120)}`}
              onClick={() => {
                setFocus(z.id);
                document.getElementById(`zone-${z.id}`)?.scrollIntoView({ block: 'nearest', behavior: 'smooth' });
              }}
              className="absolute rounded-sm text-[9px] font-bold leading-none"
              style={{
                left: `${(z.x / wCm) * 100}%`,
                top: `${(z.y / hCm) * 100}%`,
                width: `${(z.w / wCm) * 100}%`,
                height: `${(z.h / hCm) * 100}%`,
                border: c ? `2px solid ${c}` : a === 'remove' ? '1.5px dashed #c00' : '1px dotted #999',
                background: c ? `${c}22` : a === 'remove' ? 'rgba(200,0,0,.12)' : undefined,
                outline: focus === z.id ? '2px solid #000' : undefined,
              }}
            >
              {typeof a === 'object' && a.item > 0 && (
                <span className="absolute -left-0.5 -top-0.5 rounded-sm px-0.5 text-white" style={{ background: c }}>
                  {a.item}
                </span>
              )}
            </button>
          );
        })}
      </div>

      {analysis.error && <p className="text-[11px] text-danger-700">Analyse impossible : {analysis.error}</p>}
      {analysis.diagnostic && (
        <div className={`rounded-md border px-2.5 py-1.5 text-[11px] ${analysis.unsuitable ? 'border-amber-300 bg-amber-50 text-amber-900' : 'border-ink-200 bg-ink-50 text-ink-700 dark:border-ink-700 dark:bg-ink-800 dark:text-ink-200'}`}>
          <span className="font-semibold">Diagnostic de l'IA{analysis.model ? ` (${analysis.model})` : ''} : </span>
          {analysis.unsuitable && 'diapositive peu adaptée à un visuel. '}
          {analysis.diagnostic}
        </div>
      )}

      {/* Rattachement : modèle, nom, zones */}
      <div className="grid grid-cols-[auto_1fr] items-center gap-x-3 gap-y-1.5 text-[11px]">
        <label className="text-ink-500">Modèle</label>
        <div className="flex flex-wrap items-center gap-1.5">
          <select className="field w-auto py-0.5 text-[11px]" value={pattern} onChange={(e) => choosePattern(e.target.value)}>
            {lib.patterns
              .filter((p) => VISUAL_PATTERNS.includes(p.id))
              .map((p) => (
                <option key={p.id} value={p.id}>
                  {p.label}
                </option>
              ))}
          </select>
          <span className="text-ink-400">{gridMode ? 'tableau' : `${items.length} élément${items.length > 1 ? 's' : ''}`} · présente aussi :</span>
          {lib.patterns
            .filter((p) => VISUAL_PATTERNS.includes(p.id) && p.id !== pattern && GRID_PATTERNS.includes(p.id) === gridMode)
            .map((p) => (
              <label key={p.id} className="inline-flex items-center gap-0.5 text-ink-500">
                <input type="checkbox" checked={also.includes(p.id)} onChange={() => (setAlso((a) => (a.includes(p.id) ? a.filter((x) => x !== p.id) : [...a, p.id])), setBuilt(null))} />
                {p.label}
              </label>
            ))}
        </div>
        <label className="text-ink-500">Nom</label>
        <div className="flex items-center gap-1.5">
          <input
            className="field py-0.5 text-[11px]"
            value={label}
            placeholder="Ex. Quatre chevrons"
            onChange={(e) => {
              setLabel(e.target.value);
              setId(uniqueId(slug(e.target.value), lib));
              setBuilt(null);
            }}
          />
          <code className="shrink-0 text-[10px] text-ink-400">{id || '—'}</code>
        </div>
        {gridMode && (
          <>
            <label className="text-ink-500">Colonne mise en avant</label>
            <div className="flex items-center gap-1.5">
              <select className="field w-auto py-0.5 text-[11px]" value={highlight} onChange={(e) => (setHighlight(Number(e.target.value)), setBuilt(null))}>
                <option value={0}>Aucune</option>
                {Array.from({ length: 8 }, (_, i) => i + 1).map((n) => (
                  <option key={n} value={n}>
                    Colonne {n} {n === 1 ? '(à gauche)' : ''}
                  </option>
                ))}
              </select>
              <span className="text-ink-400">colonnes de valeurs, sans la colonne des libellés ; elle recevra l'option recommandée</span>
            </div>
          </>
        )}
        <label className="text-ink-500" title="Agrandissement permis du visuel pour loger des textes plus longs que l'exemple">
          Marge des textes
        </label>
        <div className="flex items-center gap-1.5">
          <input type="range" min={1} max={1.8} step={0.05} value={grow} onChange={(e) => (setGrow(Number(e.target.value)), setBuilt(null))} />
          <span className="text-ink-400">×{grow.toFixed(2)} (agrandissement permis pour loger des textes plus longs)</span>
        </div>
      </div>

      <table className="w-full text-[11px]">
        <thead className="text-left text-[10px] uppercase tracking-wide text-ink-400">
          <tr>
            <th className="py-1 font-medium">Zone de texte</th>
            <th className="w-28 font-medium">Élément</th>
            <th className="w-80 font-medium">Rôle des paragraphes</th>
          </tr>
        </thead>
        <tbody className="divide-y divide-ink-100 dark:divide-ink-800">
          {sorted.map((z) => {
            const a = assign.get(z.id);
            const c = colorOf(a);
            return (
              <tr key={z.id} id={`zone-${z.id}`} className={focus === z.id ? 'bg-brand-50 dark:bg-ink-800' : ''} onClick={() => setFocus(z.id)}>
                <td className="py-1 pr-2">
                  <span className="flex items-center gap-1.5">
                    <span className="h-2.5 w-2.5 shrink-0 rounded-sm" style={{ background: c ?? (a === 'remove' ? '#f3c4c4' : '#ddd') }} />
                    <span className={`min-w-0 truncate ${a === 'remove' ? 'text-ink-400 line-through' : ''}`} title={z.paras.join('\n')}>
                      {z.placeholder && <em className="not-italic text-ink-400">[masque] </em>}
                      {z.paras.find((t) => t.trim())?.slice(0, 70)}
                    </span>
                  </span>
                </td>
                <td>
                  <select
                    className="field py-0.5 text-[11px]"
                    value={typeof a === 'object' ? String(a.item) : (a ?? 'keep')}
                    onChange={(e) => {
                      const v = e.target.value;
                      set(z.id, v === 'keep' || v === 'remove' ? v : { item: Number(v), paras: typeof a === 'object' ? a.paras : gridMode ? z.paras.map((t) => (t.trim() ? 'cell' : 'drop')) : defaultRoles(z.paras) });
                    }}
                  >
                    <option value="keep">Garder tel quel</option>
                    <option value="remove">Retirer</option>
                    {gridMode && <option value="0">Tableau</option>}
                    {!gridMode && Array.from({ length: Math.min(12, maxItem + 1) }, (_, i) => i + 1).map((n) => (
                      <option key={n} value={n}>
                        Élément {n}
                      </option>
                    ))}
                  </select>
                </td>
                <td>
                  {typeof a === 'object' &&
                    z.paras.map((t, j) =>
                      t.trim() || a.paras[j] !== 'drop' ? (
                        <div key={j} className="flex items-center gap-1 py-px">
                          <span className="w-24 shrink-0 truncate text-[10px] text-ink-400" title={t}>
                            {t.trim() || '(vide)'}
                          </span>
                          <select className="field py-0 text-[11px]" value={a.paras[j] ?? 'drop'} onChange={(e) => set(z.id, { item: a.item, paras: z.paras.map((_, k) => (k === j ? (e.target.value as Role) : (a.paras[k] ?? 'drop'))) })}>
                            {(gridMode ? GRID_ROLES : ROLES).map((r) => (
                              <option key={r.id} value={r.id}>
                                {r.label}
                              </option>
                            ))}
                          </select>
                        </div>
                      ) : null
                    )}
                </td>
              </tr>
            );
          })}
        </tbody>
      </table>

      {checks.length > 0 && (
        <ul className="space-y-0.5 text-[11px] text-amber-700">
          {checks.map((c) => (
            <li key={c} className="flex items-start gap-1">
              <AlertCircle className="mt-0.5 h-3 w-3 shrink-0" /> {c}
            </li>
          ))}
        </ul>
      )}

      <div className="flex items-center gap-2">
        {state.error && <span className="text-[11px] text-danger-700">{state.error}</span>}
        <button className="btn-primary ml-auto px-3 py-1 text-xs" onClick={build} disabled={!info || state.busy || checks.length > 0 || !label.trim()} title={!label.trim() ? 'Donnez un nom au visuel' : undefined}>
          {state.busy && !built ? <Loader2 className="h-3 w-3 animate-spin" /> : <Wand2 className="h-3 w-3" />} Construire le visuel
        </button>
      </div>

      {built && (
        <div className="rounded-lg border border-ink-200 p-2.5 dark:border-ink-700">
          <div className="flex gap-3">
            <div className="flex h-28 w-48 shrink-0 items-center justify-center rounded border border-ink-100 bg-white">{built.thumb ? <img src={built.thumb} alt="" className="max-h-28 max-w-full object-contain" /> : <span className="text-[10px] text-ink-400">sans vignette</span>}</div>
            <div className="min-w-0 flex-1 space-y-1 text-[11px]">
              <p className="font-semibold text-ink-800 dark:text-ink-100">{built.result.visual.label}</p>
              <p className="text-ink-500">
                {Object.entries(built.result.visual.fits)
                  .map(([k, n]) => `${lib.patterns.find((p) => p.id === k)?.label ?? k} ${n.join(' ou ')}`)
                  .join(' · ')}{' '}
                · {built.result.visual.boxes.length} zones de texte · {(built.result.visual.w / 360000).toFixed(1)} × {(built.result.visual.h / 360000).toFixed(1)} cm · {Math.round(built.result.visual.xml.length / 1024)} Ko
              </p>
              {built.result.warnings.map((w) => (
                <p key={w} className="flex items-start gap-1 text-amber-700">
                  <AlertCircle className="mt-0.5 h-3 w-3 shrink-0" /> {w}
                </p>
              ))}
              <p className="text-ink-400">
                {built.result.visual.grid
                  ? `Tableau de ${built.result.visual.grid.rows} lignes × ${built.result.visual.grid.cols} colonnes${built.result.visual.grid.highlight ? `, colonne ${built.result.visual.grid.highlight} mise en avant` : ''} : il sert aussi aux tableaux plus petits (lignes et colonnes en trop retirées).`
                  : `Il sera actif dès l'ajout : le moteur le pose quand une diapositive de ce modèle a ${built.result.visual.count} éléments dont les textes tiennent dans les zones.`}
              </p>
            </div>
          </div>
          <div className="mt-2 flex items-center gap-2">
            {state.added && (
              <span className="inline-flex items-center gap-1 text-[11px] text-emerald-700">
                <Check className="h-3 w-3" /> « {state.added} » ajouté à la bibliothèque
              </span>
            )}
            {state.conflict && (
              <button className="ml-auto rounded-md border border-ink-300 px-3 py-1 text-xs hover:bg-ink-50 dark:border-ink-600 dark:hover:bg-ink-800" onClick={() => add(true)} disabled={state.busy}>
                Remplacer le visuel existant
              </button>
            )}
            <button className={`btn-primary px-3 py-1 text-xs ${state.conflict ? '' : 'ml-auto'}`} onClick={() => add()} disabled={state.busy || !!state.added}>
              {state.busy ? <Loader2 className="h-3 w-3 animate-spin" /> : <Check className="h-3 w-3" />} Ajouter à la bibliothèque
            </button>
          </div>
        </div>
      )}
    </div>
  );
}

function uniqueId(base: string, lib: Lib) {
  const taken = new Set([...lib.visuals.map((v) => v.id), ...(lib.removed ?? []).map((v) => v.id)]);
  const b = base.length >= 2 ? base : 'visuel';
  if (!taken.has(b)) return b;
  for (let i = 2; ; i++) if (!taken.has(`${b}-${i}`)) return `${b}-${i}`;
}

/** Suppression d'un visuel, avec aperçu et conséquences. */
export function DeleteVisualDialog({ visual, lib, onCancel, onConfirm, busy }: { visual: Lib['visuals'][number]; lib: Lib; onCancel: () => void; onConfirm: () => void; busy: boolean }) {
  useEffect(() => {
    const esc = (e: KeyboardEvent) => e.key === 'Escape' && onCancel();
    document.addEventListener('keydown', esc);
    return () => document.removeEventListener('keydown', esc);
  }, [onCancel]);
  const uses = Object.entries(visual.fits).map(([k, n]) => `${lib.patterns.find((p) => p.id === k)?.label ?? k} à ${n.join(' ou ')} éléments`);
  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/40 p-4" onMouseDown={(e) => e.target === e.currentTarget && onCancel()}>
      <div role="dialog" aria-modal="true" aria-label="Supprimer le visuel" className="w-full max-w-md rounded-xl bg-white p-4 shadow-xl dark:bg-ink-900">
        <div className="flex items-center gap-2">
          <h3 className="text-sm font-semibold">Supprimer « {visual.label} » ?</h3>
          <button className="icon-btn ml-auto h-6 w-6" onClick={onCancel} title="Fermer">
            <X className="h-3.5 w-3.5" />
          </button>
        </div>
        <div className="mt-3 flex h-44 items-center justify-center rounded border border-ink-100 bg-white">{visual.thumb && <img src={thumbUrl(visual.id)} alt="" className="max-h-44 max-w-full object-contain" />}</div>
        <ul className="mt-3 list-disc space-y-1 pl-4 text-[12px] text-ink-600 dark:text-ink-300">
          <li>Il ne sera plus proposé dans le plan ni posé automatiquement ({uses.join(', ')}) : le moteur prendra un autre visuel ou dessinera par le code.</li>
          <li>Les diapositives déjà créées avec ce visuel ne changent pas.</li>
          <li>{visual.added ? 'Visuel ajouté par import : il est effacé (réimportez la diapositive pour le recréer).' : "Visuel livré avec l'application : il est retiré, et restaurable (lien en bas de la liste)."}</li>
        </ul>
        <p className="mt-2 text-[11px] text-ink-400">Pour l'écarter sans le supprimer, il suffit de le décocher.</p>
        <div className="mt-4 flex justify-end gap-2">
          <button className="rounded-md px-3 py-1 text-xs text-ink-600 hover:bg-ink-100 dark:text-ink-300 dark:hover:bg-ink-800" onClick={onCancel}>
            Annuler
          </button>
          <button className="inline-flex items-center gap-1 rounded-md bg-red-600 px-3 py-1 text-xs font-medium text-white hover:bg-red-700 disabled:opacity-50" onClick={onConfirm} disabled={busy}>
            {busy ? <Loader2 className="h-3 w-3 animate-spin" /> : <Trash2 className="h-3 w-3" />} Supprimer
          </button>
        </div>
      </div>
    </div>
  );
}
