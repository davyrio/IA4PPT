import { useState } from 'react';
import { ArrowDown, ArrowUp, ChevronRight, ListTree, Plus } from 'lucide-react';
import { PatternId, PATTERNS, patternLabel } from '../../planner/catalog';
import type { SkillContent, SkillOutline, SkillSection, SkillSlide } from '../../skills/types';
import PatternThumb from '../../ui/PatternThumb';
import { Badge, Card, Empty, Field, Switch } from './kit';
import { Remove, SetDraft } from './SkillParts';
import SlideDataField from './SlideDataField';
import type { Trial } from '../../skills/trial';

const newId = () => Math.random().toString(36).slice(2, 10);
const newSlide = (): SkillSlide => ({ id: newId(), title: '', message: '', pattern: 'cards', content: '', required: true, condition: '', data: '' });

function moved<T>(a: T[], i: number, by: number): T[] {
  if (i + by < 0 || i + by >= a.length) return a;
  const out = [...a];
  [out[i], out[i + by]] = [out[i + by], out[i]];
  return out;
}

/** Trame : parties et diapositives que le plan doit respecter. */
export default function OutlineTab({ draft, setDraft, trial }: { draft: SkillContent; setDraft: SetDraft; trial: Trial }) {
  const [openId, setOpenId] = useState<string | null>(null);
  const o = draft.outline;
  const setOutline = (f: (o: SkillOutline) => SkillOutline) => setDraft((d) => ({ ...d, outline: f(d.outline) }));
  const setSections = (f: (s: SkillSection[]) => SkillSection[]) => setOutline((x) => ({ ...x, sections: f(x.sections) }));
  const setSection = (id: string, f: (s: SkillSection) => SkillSection) => setSections((l) => l.map((s) => (s.id === id ? f(s) : s)));
  const setSlide = (sid: string, id: string, v: Partial<SkillSlide>) => setSection(sid, (s) => ({ ...s, slides: s.slides.map((x) => (x.id === id ? { ...x, ...v } : x)) }));
  const addSection = () => setSections((l) => [...l, { id: newId(), title: 'Nouvelle partie', divider: true, slides: [] }]);
  /** Vers le haut ou le bas, en changeant de partie aux extrémités */
  const moveSlide = (si: number, i: number, by: number) =>
    setSections((l) => {
      const s = l[si];
      if (i + by >= 0 && i + by < s.slides.length) return l.map((x) => (x === s ? { ...x, slides: moved(x.slides, i, by) } : x));
      const to = l[si + by];
      if (!to) return l;
      const slide = s.slides[i];
      return l.map((x) => (x === s ? { ...x, slides: x.slides.filter((y) => y !== slide) } : x === to ? { ...x, slides: by > 0 ? [slide, ...x.slides] : [...x.slides, slide] } : x));
    });

  let n = 0;
  return (
    <>
      <Card title="Structure" description={draft.mode === 'fixed' ? "Restitution imposée : ces diapositives sont reprises à l'identique, sans choix de visuel." : "Méthode : cette trame n'est qu'un conseil, l'utilisateur choisit la forme."}>
        <div className="mb-4 grid gap-4 md:grid-cols-2">
          <Field label="Titre de couverture" hint="Vide : rédigé par l'IA. Entre accolades, une partie à remplacer : « {nom de la société} ».">
            <input className="field" value={o.title ?? ''} onChange={(e) => setOutline((x) => ({ ...x, title: e.target.value }))} />
          </Field>
          <Field label="Sous-titre de couverture">
            <input className="field" value={o.subtitle ?? ''} onChange={(e) => setOutline((x) => ({ ...x, subtitle: e.target.value }))} />
          </Field>
        </div>
        <div className="flex flex-wrap gap-x-8 gap-y-3 text-[13.5px]">
          {(
            [
              ['agenda', 'Sommaire'],
              ['closing', 'Diapositive de fin'],
              ['extra', "L'IA peut ajouter des diapositives"],
            ] as const
          ).map(([k, label]) => (
            <label key={k} className="flex items-center gap-2">
              <Switch checked={o[k]} onChange={(v) => setOutline((x) => ({ ...x, [k]: v }))} label={label} /> {label}
            </label>
          ))}
        </div>
      </Card>
      {!o.sections.length && (
        <Card>
          <Empty
            icon={<ListTree className="h-5 w-5" />}
            title="Pas de trame"
            action={
              <button className="btn-secondary px-3 py-1.5 text-[13px]" onClick={addSection}>
                <Plus className="h-3.5 w-3.5" /> Ajouter une partie
              </button>
            }
          >
            Une trame garantit les mêmes diapositives, dans le même ordre, à chaque présentation.
          </Empty>
        </Card>
      )}
      {o.sections.map((s, si) => (
        <Card
          key={s.id}
          padded={false}
          title={<input className="w-full bg-transparent text-[15px] font-semibold outline-none focus:underline" aria-label="Titre de la partie" value={s.title} onChange={(e) => setSection(s.id, (x) => ({ ...x, title: e.target.value }))} />}
          actions={
            <>
              <label className="mr-2 flex items-center gap-2 text-[12.5px] text-ink-500">
                <Switch checked={s.divider} onChange={(v) => setSection(s.id, (x) => ({ ...x, divider: v }))} label="Intercalaire" /> Intercalaire
              </label>
              <Move up={si > 0} down={si < o.sections.length - 1} onMove={(by) => setSections((l) => moved(l, si, by))} what="la partie" />
              <Remove label="Retirer la partie et ses diapositives" onClick={() => setSections((l) => l.filter((x) => x.id !== s.id))} />
            </>
          }
        >
          <ul className="divide-y divide-ink-100 dark:divide-ink-800">
            {s.slides.map((x, i) => {
              const isOpen = openId === x.id;
              n++;
              return (
                <li key={x.id}>
                  <div className="flex items-center gap-3 px-5 py-2.5">
                    <button className="flex min-w-0 flex-1 items-center gap-3 text-left" onClick={() => setOpenId(isOpen ? null : x.id)} aria-expanded={isOpen}>
                      <ChevronRight className={`h-4 w-4 shrink-0 text-ink-400 transition-transform ${isOpen ? 'rotate-90' : ''}`} />
                      <span className="w-5 shrink-0 text-right text-[12px] tabular-nums text-ink-400">{n}</span>
                      <PatternThumb id={x.pattern as PatternId} className="h-7 w-12 shrink-0" />
                      <span className="min-w-0 flex-1">
                        <span className="block truncate text-[13.5px]">{x.title || 'Sans titre'}</span>
                        <span className="block truncate text-[12px] text-ink-500">
                          {patternLabel(x.pattern as PatternId)}
                          {!x.required && x.condition ? ` · si ${x.condition}` : ''}
                        </span>
                      </span>
                    </button>
                    {x.data && <Badge tone="info">Données posées</Badge>}
                    {!x.required && <Badge>Facultative</Badge>}
                    <Move up={si > 0 || i > 0} down={si < o.sections.length - 1 || i < s.slides.length - 1} onMove={(by) => moveSlide(si, i, by)} what="la diapositive" />
                    <Remove label="Retirer la diapositive" onClick={() => setSection(s.id, (q) => ({ ...q, slides: q.slides.filter((y) => y.id !== x.id) }))} />
                  </div>
                  {isOpen && (
                    <div className="space-y-4 border-t border-ink-100 bg-ink-50/50 px-5 py-4 dark:border-ink-800 dark:bg-ink-950/30">
                      <div className="grid gap-4 md:grid-cols-[1fr_14rem]">
                        <Field label="Titre" hint="Repris tel quel. Entre accolades, une partie à remplacer : « Bilan au {date de clôture} ».">
                          <input className="field" value={x.title} onChange={(e) => setSlide(s.id, x.id, { title: e.target.value })} autoFocus={!x.title} />
                        </Field>
                        <Field label="Modèle">
                          <select className="field" value={x.pattern} onChange={(e) => setSlide(s.id, x.id, { pattern: e.target.value })}>
                            {PATTERNS.map((p) => (
                              <option key={p.id} value={p.id}>
                                {p.label}
                                {p.enabled === false ? ' (désactivé)' : ''}
                              </option>
                            ))}
                          </select>
                        </Field>
                      </div>
                      <Field label="Contenu attendu" hint="Ce que la diapositive doit montrer, et ce qu'il faut éviter.">
                        <textarea className="field min-h-20" value={x.content} onChange={(e) => setSlide(s.id, x.id, { content: e.target.value })} />
                      </Field>
                      <SlideDataField slide={x} figures={draft.figures} trial={trial} onChange={(data) => setSlide(s.id, x.id, { data })} />
                      <Field label="Message sous le titre" hint="Vide : rédigé par l'IA selon le contenu. Calculs entre accolades : « L'activité {TENDANCE(ca)} ».">
                        <input className="field" value={x.message} onChange={(e) => setSlide(s.id, x.id, { message: e.target.value })} />
                      </Field>
                      <div className="flex flex-wrap items-center gap-3 text-[13px]">
                        <label className="flex items-center gap-2">
                          <Switch checked={x.required} onChange={(v) => setSlide(s.id, x.id, { required: v })} label="Obligatoire" /> Obligatoire
                        </label>
                        {!x.required && <input className="field min-w-60 flex-1" aria-label="Condition" placeholder="À garder si… (en clair), ou une formule : =exercices >= 3" value={x.condition} onChange={(e) => setSlide(s.id, x.id, { condition: e.target.value })} />}
                      </div>
                    </div>
                  )}
                </li>
              );
            })}
          </ul>
          <div className="px-5 py-3">
            <button
              className="inline-flex items-center gap-1.5 text-[13px] text-ink-600 hover:text-ink-900 dark:text-ink-300"
              onClick={() => {
                const x = newSlide();
                setSection(s.id, (q) => ({ ...q, slides: [...q.slides, x] }));
                setOpenId(x.id);
              }}
            >
              <Plus className="h-3.5 w-3.5" /> Ajouter une diapositive
            </button>
          </div>
        </Card>
      ))}
      {o.sections.length > 0 && (
        <button className="btn-secondary px-3 py-1.5 text-[13px]" onClick={addSection}>
          <Plus className="h-3.5 w-3.5" /> Ajouter une partie
        </button>
      )}
    </>
  );
}

function Move({ up, down, onMove, what }: { up: boolean; down: boolean; onMove: (by: number) => void; what: string }) {
  const cls = 'rounded p-1 text-ink-400 hover:bg-ink-100 hover:text-ink-800 disabled:opacity-30 dark:hover:bg-ink-800';
  return (
    <span className="flex shrink-0">
      <button type="button" className={cls} disabled={!up} onClick={() => onMove(-1)} title={`Monter ${what}`} aria-label={`Monter ${what}`}>
        <ArrowUp className="h-3.5 w-3.5" />
      </button>
      <button type="button" className={cls} disabled={!down} onClick={() => onMove(1)} title={`Descendre ${what}`} aria-label={`Descendre ${what}`}>
        <ArrowDown className="h-3.5 w-3.5" />
      </button>
    </span>
  );
}
