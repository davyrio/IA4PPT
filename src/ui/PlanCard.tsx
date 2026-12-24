import { useEffect, useLayoutEffect, useRef, useState } from 'react';
import {
  AlertCircle,
  ArrowDown,
  ArrowUp,
  ChevronDown,
  ChevronRight,
  Bookmark,
  Check,
  CheckCircle2,
  Copy,
  Image as ImageIcon,
  Info,
  ListTree,
  Loader2,
  Lock,
  Unlock,
  PenLine,
  Play,
  Plus,
  RotateCcw,
  Trash2,
  Undo2,
} from 'lucide-react';
import { BuildSummary, Message } from '../state/conversation';
import { BuildProgress } from '../render/build';
import PhotoPicker from './PhotoPicker';
import Sources from './Sources';
import { hasImageKeys } from '../state/settings';
import { latestPlanId, useStore } from '../state/store';
import { availablePatterns, patternLabel } from '../planner/catalog';
import PatternThumb from './PatternThumb';
import LayoutPicker from './LayoutPicker';
import { countSlides, emptySection, emptySlide, lockedSlides, partialOutline, PlanDoc, planToText, sectionNumbers } from '../planner/plan';
import type { LLMProgress } from '../llm/client';

/** Zone de texte qui s'ajuste à son contenu, éditable sur place. */
function AutoText({ value, onChange, className = '', placeholder, readOnly, label }: { value: string; onChange: (v: string) => void; className?: string; placeholder?: string; readOnly?: boolean; label: string }) {
  const ref = useRef<HTMLTextAreaElement>(null);
  useLayoutEffect(() => {
    const el = ref.current;
    if (!el) return;
    const fit = () => {
      el.style.height = '0px';
      el.style.height = `${el.scrollHeight}px`;
    };
    fit();
    // La largeur du volet change : la hauteur nécessaire aussi
    let width = el.clientWidth;
    const ro = new ResizeObserver(() => {
      if (el.clientWidth !== width) {
        width = el.clientWidth;
        fit();
      }
    });
    ro.observe(el);
    return () => ro.disconnect();
  }, [value]);
  return (
    <textarea
      ref={ref}
      rows={1}
      value={value}
      readOnly={readOnly}
      aria-label={label}
      placeholder={placeholder}
      onChange={(e) => onChange(e.target.value.replace(/\n/g, ' '))}
      className={`-mx-1 block w-[calc(100%+0.5rem)] resize-none overflow-hidden rounded bg-transparent px-1 leading-snug placeholder:text-ink-300 focus:outline-none ${
        readOnly ? '' : 'hover:bg-ink-50 focus:bg-white focus:ring-1 focus:ring-brand-500 dark:hover:bg-ink-800/60 dark:focus:bg-ink-900'
      } ${className}`}
    />
  );
}

function MiniButton({ title, onClick, children, disabled }: { title: string; onClick: () => void; children: React.ReactNode; disabled?: boolean }) {
  return (
    <button type="button" title={title} aria-label={title} onClick={onClick} disabled={disabled} className="rounded p-0.5 text-ink-400 hover:bg-ink-100 hover:text-ink-700 disabled:opacity-30 dark:hover:bg-ink-800 dark:hover:text-ink-200">
      {children}
    </button>
  );
}

/** Avancement de la création : rédaction en parallèle, puis création dans l'ordre. */
function BuildProgressView({ progress: p, onStop }: { progress: BuildProgress; onStop: () => void }) {
  const img = p.toPlace ? (p.images ?? 0) / p.toPlace : 0;
  const ratio = p.total ? (p.written / Math.max(1, p.toWrite)) * 0.4 + (p.built / p.total) * 0.4 + img * 0.2 : 0;
  return (
    <div className="border-t border-ink-100 px-3 py-2.5 dark:border-ink-800">
      <div className="flex items-center gap-2 text-xs">
        <Loader2 className="h-3.5 w-3.5 animate-spin text-brand-500" />
        <span className="font-medium">{p.phase === 'images' ? 'Choix des images' : p.built ? 'Création des diapositives' : 'Rédaction du contenu'}</span>
        <button className="ml-auto text-[11px] text-ink-500 hover:underline" onClick={onStop}>
          Arrêter
        </button>
      </div>
      <div className="mt-2 h-1.5 overflow-hidden rounded-full bg-ink-100 dark:bg-ink-800">
        <div className="h-full rounded-full bg-brand-500 transition-all" style={{ width: `${Math.round(ratio * 100)}%` }} />
      </div>
      <p className="mt-1.5 truncate text-[11px] text-ink-500">
        Contenus rédigés {p.written}/{p.toWrite} · diapositives créées {p.built}/{p.total}
        {p.toPlace ? ` · images ${p.images ?? 0}/${p.toPlace}` : ''}
        {p.current ? ` · ${p.current}` : ''}
      </p>
      {p.thought && p.phase === 'writing' && <p className="mt-0.5 truncate text-[11px] italic text-ink-400" title={p.thought}>{p.thought}</p>}
    </div>
  );
}

function SlideLink({ title, onClick, gone }: { title: string; onClick?: () => void; gone?: boolean }) {
  if (!onClick) return <span>{title}</span>;
  return (
    <>
      <button className="text-left text-ink-700 underline decoration-ink-300 underline-offset-2 hover:decoration-ink-700 dark:text-ink-200" onClick={onClick} title="Afficher la diapositive">
        {title}
      </button>
      {gone && <span className="text-ink-400"> (supprimée)</span>}
    </>
  );
}

function BuildSummaryView({ messageId, summary: b, current }: { messageId: string; summary: BuildSummary; current: number }) {
  const { replacePhoto, settings, setView, goToSlide, deleteBuilt, busy } = useStore();
  const [missing, setMissing] = useState<string | null>(null);
  const [deleting, setDeleting] = useState(false);
  const go = async (id?: string) => {
    if (!id) return;
    setMissing((await goToSlide(id)) ? null : id);
  };
  const todo = b.todo.map((t) => (typeof t === 'string' ? { title: t, slideId: '' } : t));
  const [open, setOpen] = useState<number | null>(null);
  const ok = b.created > 0;
  const images = b.images ?? [];
  return (
    <div className="space-y-1 border-t border-ink-100 px-3 py-2.5 text-[11px] dark:border-ink-800">
      {b.interrupted ? (
        <div className="space-y-1.5">
          <p className="flex items-center gap-1.5 font-medium text-amber-700 dark:text-amber-400">
            <AlertCircle className="h-3.5 w-3.5" /> {b.stopped ? 'Création arrêtée' : 'Création interrompue'} après {b.created} diapositive{b.created > 1 ? 's' : ''}
          </p>
          {b.created > 0 && (
            <p className="text-ink-500">
              Elles sont gardées à la fin de la présentation. « Recréer » les remplacera, ou{' '}
              <button
                className="underline disabled:opacity-50"
                disabled={busy || deleting}
                onClick={async () => {
                  setDeleting(true);
                  await deleteBuilt(messageId).finally(() => setDeleting(false));
                }}
              >
                {deleting ? 'suppression…' : 'supprimez-les'}
              </button>
              .
            </p>
          )}
        </div>
      ) : ok ? (
        <p className="flex items-center gap-1.5 font-medium text-emerald-700 dark:text-emerald-400">
          <CheckCircle2 className="h-3.5 w-3.5" /> {b.created} diapositives créées en {Math.round(b.ms / 1000)} s
          {!!b.kept && <span className="font-normal text-ink-500">· {b.kept} protégée{b.kept > 1 ? 's' : ''} reprise{b.kept > 1 ? 's' : ''} telle{b.kept > 1 ? 's' : ''} quelle{b.kept > 1 ? 's' : ''}</span>}
          {b.revision !== current && <span className="font-normal text-ink-400">(plan v{b.revision})</span>}
        </p>
      ) : (
        <p className="flex items-center gap-1.5 text-ink-500">
          <AlertCircle className="h-3.5 w-3.5" /> {b.stopped ? 'Création arrêtée.' : 'Création impossible.'}
        </p>
      )}
      {todo.length > 0 && (
        <div>
          <p className="text-amber-700 dark:text-amber-400">
            À compléter ({todo.length}) <span className="text-ink-400">· données absentes du brief, marquées « [à compléter] »</span>
          </p>
          <ul className="mt-0.5 space-y-0.5">
            {todo.map((t, i) => (
              <li key={i}>
                <SlideLink title={t.title} onClick={t.slideId ? () => go(t.slideId) : undefined} gone={missing === t.slideId} />
              </li>
            ))}
          </ul>
        </div>
      )}
      {!!b.unsourced?.length && (
        <div>
          <p className="text-amber-700 dark:text-amber-400">
            Chiffres à vérifier <span className="text-ink-400">· introuvables dans vos données et dans la conversation</span>
          </p>
          <ul className="mt-0.5 space-y-0.5">
            {b.unsourced.map((t, i) => (
              <li key={i}>
                <SlideLink title={t.title} onClick={() => go(t.slideId)} gone={missing === t.slideId} /> : {t.numbers.join(' ; ')}
              </li>
            ))}
          </ul>
        </div>
      )}
      {b.failed.map((f, i) => (
        <p key={i} className="text-danger-700 dark:text-danger-100">
          {f.slideId ? <SlideLink title={f.title} onClick={() => go(f.slideId)} gone={missing === f.slideId} /> : f.title} : {f.error}
        </p>
      ))}
      <Sources sources={b.sources} label="Sources de la rédaction" />
      {images.length > 0 && (
        <div className="pt-1">
          <p className="mb-1 flex items-center gap-1.5 font-medium text-ink-600 dark:text-ink-300">
            <ImageIcon className="h-3.5 w-3.5" /> Images ({images.length})
            <span className="font-normal text-ink-400">· cliquez pour en changer</span>
          </p>
          {!hasImageKeys(settings) && (
            <p className="mb-1 text-ink-500">
              Zones laissées vides : ajoutez une clé Unsplash ou Pexels dans les{' '}
              <button className="underline" onClick={() => setView('settings')}>
                Réglages
              </button>
              .
            </p>
          )}
          <div className="flex flex-wrap gap-1.5">
            {images.map((im, i) => (
              <button
                key={im.slideId + im.zone}
                onClick={() => {
                  setOpen(open === i ? null : i);
                  if (open !== i) go(im.slideId);
                }}
                title={`${im.slideTitle}${im.photo ? `\nPhoto : ${im.photo.author} sur ${im.photo.source === 'unsplash' ? 'Unsplash' : 'Pexels'}` : '\nZone vide'}`}
                className={`h-11 w-14 overflow-hidden rounded-md bg-ink-100 ring-offset-1 hover:ring-2 hover:ring-brand-500 dark:bg-ink-800 ${open === i ? 'ring-2 ring-brand-500' : ''}`}
              >
                {im.photo ? <img src={im.photo.thumb} alt="" className="h-full w-full object-cover" /> : <ImageIcon className="mx-auto h-4 w-4 text-ink-300" />}
              </button>
            ))}
          </div>
          {open !== null && images[open] && hasImageKeys(settings) && (
            <>
              <p className="mt-1.5 truncate text-ink-500">{images[open].slideTitle}</p>
              <PhotoPicker target={images[open]} onPick={(p) => replacePhoto(messageId, open, p)} />
              {images[open].photo && (
                <p className="mt-1 text-[10.5px] text-ink-400">
                  Photo actuelle :{' '}
                  <a href={images[open].photo!.authorUrl} target="_blank" rel="noreferrer" className="underline">
                    {images[open].photo!.author}
                  </a>{' '}
                  sur {images[open].photo!.source === 'unsplash' ? 'Unsplash' : 'Pexels'}
                </p>
              )}
            </>
          )}
        </div>
      )}
    </div>
  );
}

/**
 * Préparation en cours : réflexion du modèle (s'il en fournit un résumé), puis parties et
 * diapositives au fur et à mesure qu'elles sont écrites.
 */
export function PendingPlan({ progress }: { progress?: LLMProgress }) {
  const [seconds, setSeconds] = useState(0);
  useEffect(() => {
    const t = setInterval(() => setSeconds((s) => s + 1), 1000);
    return () => clearInterval(t);
  }, []);
  const outline = progress?.text ? partialOutline(progress.text) : undefined;
  const step = outline?.items.length
    ? `Écriture du plan · ${outline.slides} diapositive${outline.slides > 1 ? 's' : ''}`
    : progress?.text
      ? 'Écriture du plan…'
      : progress?.thinking
        ? 'Réflexion du modèle…'
        : seconds < 10 ? 'Envoi de la demande au modèle…' : 'Le modèle prépare sa réponse…';
  const recent = outline?.items.slice(-4) ?? [];
  return (
    <div className="rounded-xl border border-ink-100 p-3 dark:border-ink-800">
      <div className="flex items-center gap-2 text-xs font-medium">
        <Loader2 className="h-3.5 w-3.5 animate-spin text-brand-500" /> Préparation du plan
        <span className="ml-auto font-normal text-ink-400">{seconds} s</span>
      </div>
      <p className="mt-1 text-[11px] text-ink-500">{step}</p>
      {outline?.title && <p className="mt-2 truncate text-[13px] font-semibold text-ink-800 dark:text-ink-100">{outline.title}</p>}
      {recent.length > 0 ? (
        <ul className="mt-1 space-y-0.5 text-[11px]">
          {recent.map((it, i) => (
            <li key={`${outline!.items.length}-${i}`} className={`truncate ${it.kind === 'section' ? 'font-semibold uppercase tracking-wide text-ink-600 dark:text-ink-300' : 'pl-3 text-ink-500'} ${i === recent.length - 1 ? 'animate-pulse' : ''}`}>
              {it.title}
            </li>
          ))}
        </ul>
      ) : (
        <div className="mt-3 space-y-2">
          {[80, 60, 70, 50].map((w, i) => (
            <div key={i} className="h-2.5 animate-pulse rounded bg-ink-100 dark:bg-ink-800" style={{ width: `${w}%`, animationDelay: `${i * 120}ms` }} />
          ))}
        </div>
      )}
    </div>
  );
}

export default function PlanCard({ message, isLast }: { message: Message; isLast: boolean }) {
  const { updatePlan, retry, busy, conversation, template, building, buildBlocker, createSlides, builtSlides, stop, settings, library, planProgress } = useStore();
  // Plan replié : par défaut en création directe (les diapositives sont créées sans attendre)
  const [folded, setFolded] = useState(() => !!settings.directBuild || !!message.built?.created);
  const [confirm, setConfirm] = useState<number | null>(null);
  const [undo, setUndo] = useState<{ plan: PlanDoc; label: string } | null>(null);
  const [details, setDetails] = useState<Record<string, boolean>>({});
  const [expanded, setExpanded] = useState(false);
  const [copied, setCopied] = useState(false);

  if (message.status === 'streaming') return <PendingPlan progress={planProgress?.id === message.id ? planProgress.p : undefined} />;
  if (!message.plan) {
    return (
      <div className="rounded-xl border border-danger-100 bg-danger-50 px-3 py-2 text-xs text-danger-700 dark:border-danger-700/40 dark:bg-danger-700/10 dark:text-danger-100">
        <p className="flex items-start gap-2">
          <AlertCircle className="mt-0.5 h-3.5 w-3.5 shrink-0" />
          <span className="flex-1">{message.status === 'stopped' ? 'Préparation du plan interrompue.' : `Le plan n'a pas pu être préparé : ${message.error ?? 'erreur inconnue'}`}</span>
        </p>
        {isLast && (
          <button className="btn-secondary mt-2 px-2 py-1 text-[11px]" onClick={retry} disabled={busy}>
            <RotateCcw className="h-3 w-3" /> Réessayer
          </button>
        )}
      </div>
    );
  }

  const plan = message.plan;
  const editable = latestPlanId(conversation.messages) === message.id;
  const profile = template.status === 'ready' ? template.profile : undefined;
  const patterns = availablePatterns(profile);
  const nums = sectionNumbers(plan);
  const { total, content } = countSlides(plan);
  const built = building?.messageId === message.id ? undefined : message.built;
  const todoCount = built?.todo.length ?? 0;
  const protectedCount = lockedSlides(plan).length;

  // Toute modification part d'une copie du plan ; les suppressions peuvent être annulées
  const edit = (fn: (p: PlanDoc) => void, undoLabel?: string) => {
    const next: PlanDoc = structuredClone(plan);
    fn(next);
    if (undoLabel) setUndo({ plan, label: undoLabel });
    updatePlan(message.id, next);
  };

  const moveSlide = (si: number, xi: number, dir: -1 | 1) =>
    edit((p) => {
      const [slide] = p.sections[si].slides.splice(xi, 1);
      const target = xi + dir;
      if (target >= 0 && target <= p.sections[si].slides.length) p.sections[si].slides.splice(target, 0, slide);
      else if (dir < 0) p.sections[si - 1].slides.push(slide);
      else p.sections[si + 1].slides.unshift(slide);
    });
  const moveSection = (si: number, dir: -1 | 1) =>
    edit((p) => {
      const [s] = p.sections.splice(si, 1);
      p.sections.splice(si + dir, 0, s);
    });

  const actions = (
          <div className="ml-auto flex shrink-0 items-center gap-1">
            <button
              className="icon-btn h-7 w-7"
              title="Copier le plan"
              onClick={() => {
                navigator.clipboard.writeText(planToText(plan));
                setCopied(true);
                setTimeout(() => setCopied(false), 1200);
              }}
            >
              {copied ? <Check className="h-3.5 w-3.5" /> : <Copy className="h-3.5 w-3.5" />}
            </button>
            {isLast && (
              <button className="icon-btn h-7 w-7" title="Proposer un autre plan" onClick={retry} disabled={busy}>
                <RotateCcw className="h-3.5 w-3.5" />
              </button>
            )}
            <button
              className="btn-primary px-2.5 py-1 text-xs"
              disabled={busy || !!buildBlocker}
              title={buildBlocker ?? `Rédige le contenu de chaque diapositive puis crée les ${total} diapositives à la fin de la présentation`}
              onClick={async () => {
                // Série précédente encore là : demander s'il faut la remplacer
                const prev = await builtSlides(message.id);
                if (prev.length) setConfirm(prev.length);
                else createSlides(message.id, 'append');
              }}
            >
              <Play className="h-3 w-3" /> {message.built?.created ? 'Recréer' : 'Créer'} les diapositives
            </button>
          </div>
  );

  if (!editable && !expanded) {
    return (
      <button className="flex w-full items-center gap-2 rounded-xl border border-dashed border-ink-200 px-3 py-2 text-left text-xs text-ink-500 hover:bg-ink-50 dark:border-ink-700 dark:hover:bg-ink-900" onClick={() => setExpanded(true)}>
        <ListTree className="h-3.5 w-3.5" /> Plan v{plan.revision} · {total} diapositives · remplacé par une version plus récente
      </button>
    );
  }

  return (
    <div className="overflow-hidden rounded-xl border border-ink-200 dark:border-ink-700">
      <div className={`flex flex-wrap items-center gap-x-2 gap-y-1 bg-ink-50 px-3 py-2 dark:bg-ink-900 ${folded ? '' : 'border-b border-ink-100 dark:border-ink-800'}`}>
        <button className="-ml-1 flex min-w-0 items-center gap-1.5 rounded text-left hover:text-brand-600" onClick={() => setFolded(!folded)} aria-expanded={!folded} title={folded ? `${plan.title} : afficher le plan` : 'Replier le plan'}>
          {folded ? <ChevronRight className="h-3.5 w-3.5 shrink-0 text-ink-400" /> : <ChevronDown className="h-3.5 w-3.5 shrink-0 text-ink-400" />}
          <ListTree className="h-3.5 w-3.5 shrink-0 text-brand-500" />
          <span className="text-xs font-semibold">Plan proposé</span>
        </button>
        <span className="text-[11px] text-ink-400">v{plan.revision}</span>
        <span className="ml-auto flex min-w-0 flex-wrap items-center justify-end gap-x-2.5 gap-y-0.5 whitespace-nowrap text-[11px] text-ink-500" title={`${content} diapositives de contenu, plus couverture, sommaire, intercalaires et fin`}>
          {built && built.created > 0 && !built.interrupted ? (
            <>
              <span className="flex items-center gap-1 text-emerald-700 dark:text-emerald-400" title="Diapositives créées">
                <CheckCircle2 className="h-3 w-3 shrink-0" /> {built.created} diapositives ({Math.round(built.ms / 1000)} s)
              </span>
              {todoCount > 0 && (
                <span className="flex items-center gap-0.5 text-amber-700 dark:text-amber-400" title="Données à fournir, marquées « [à compléter] »">
                  <PenLine className="h-3 w-3 shrink-0" /> À compléter {todoCount}
                </span>
              )}
              {built.failed.length > 0 && <span className="text-danger-700 dark:text-danger-100">{built.failed.length} en échec</span>}
            </>
          ) : (
            <>{total} diapositives</>
          )}
          {protectedCount > 0 && (
            <span className="flex items-center gap-0.5 text-amber-700 dark:text-amber-400" title="Diapositives protégées : ni un nouveau plan ni « Recréer » ne les écrasent">
              <Lock className="h-3 w-3 shrink-0" /> Protégée(s) {protectedCount}
            </span>
          )}
        </span>
        {!editable && (
          <button className="text-[11px] text-ink-500 hover:underline" onClick={() => setExpanded(false)}>
            Réduire
          </button>
        )}
      </div>

      {!folded && (
      <div className="space-y-3 px-3 py-3">
        <div>
          <AutoText label="Titre de la présentation" value={plan.title} readOnly={!editable} onChange={(v) => edit((p) => void (p.title = v))} className="text-sm font-semibold" />
          <AutoText label="Sous-titre" value={plan.subtitle} readOnly={!editable} onChange={(v) => edit((p) => void (p.subtitle = v))} className="text-[11px] text-ink-500 dark:text-ink-400" placeholder="Contexte, date" />
        </div>

        <div className="flex flex-wrap items-center gap-x-3 gap-y-1 text-[11px] text-ink-500 dark:text-ink-400">
          <span className="rounded bg-ink-100 px-1.5 py-0.5 dark:bg-ink-800">Couverture</span>
          <label className="flex items-center gap-1">
            <input type="checkbox" checked={plan.agenda} disabled={!editable} onChange={(e) => edit((p) => void (p.agenda = e.target.checked))} /> Sommaire
          </label>
          <label className="flex items-center gap-1">
            <input type="checkbox" checked={plan.closing} disabled={!editable} onChange={(e) => edit((p) => void (p.closing = e.target.checked))} /> Diapositive de fin
          </label>
        </div>

        <ol className="space-y-3">
          {plan.sections.map((s, si) => {
            const num = nums.get(s.id);
            return (
              <li key={s.id} className="group/section">
                <div className="flex items-start gap-1.5">
                  <span
                    className={`mt-0.5 inline-flex h-5 min-w-[1.5rem] shrink-0 items-center justify-center rounded px-1 text-[10px] font-bold ${num ? 'bg-ink-900 text-white dark:bg-ink-100 dark:text-ink-900' : 'border border-ink-300 text-ink-500'}`}
                    title={s.divider ? 'Partie avec intercalaire' : 'Partie sans intercalaire (synthèse)'}
                  >
                    {num ?? '—'}
                  </span>
                  <AutoText label="Titre de la partie" value={s.title} readOnly={!editable} onChange={(v) => edit((p) => void (p.sections[si].title = v))} className="text-xs font-semibold uppercase tracking-wide" />
                  {editable && (
                    <span className="flex shrink-0 opacity-0 transition group-focus-within/section:opacity-100 group-hover/section:opacity-100">
                      <MiniButton title={s.divider ? "Retirer l'intercalaire" : 'Ajouter un intercalaire'} onClick={() => edit((p) => void (p.sections[si].divider = !s.divider))}>
                        <Bookmark className={`h-3 w-3 ${s.divider ? 'fill-current' : ''}`} />
                      </MiniButton>
                      <MiniButton title="Monter la partie" disabled={si === 0} onClick={() => moveSection(si, -1)}>
                        <ArrowUp className="h-3 w-3" />
                      </MiniButton>
                      <MiniButton title="Descendre la partie" disabled={si === plan.sections.length - 1} onClick={() => moveSection(si, 1)}>
                        <ArrowDown className="h-3 w-3" />
                      </MiniButton>
                      <MiniButton title="Supprimer la partie" onClick={() => edit((p) => void p.sections.splice(si, 1), `Partie « ${s.title} » supprimée`)}>
                        <Trash2 className="h-3 w-3" />
                      </MiniButton>
                    </span>
                  )}
                </div>

                <ul className="ml-2.5 mt-1.5 space-y-2 border-l border-ink-100 pl-3 dark:border-ink-800">
                  {s.slides.map((x, xi) => {
                    const first = si === 0 && xi === 0;
                    const last = si === plan.sections.length - 1 && xi === s.slides.length - 1;
                    const missing = /\[à compléter/i.test(x.content);
                    // Protégée : textes et modèle figés tant que le cadenas est là
                    const frozen = !editable || !!x.locked;
                    const toggleLock = () => edit((p) => void (p.sections[si].slides[xi].locked = x.locked ? undefined : true));
                    return (
                      <li key={x.id} className="group/slide">
                        <div className="flex items-start gap-1">
                          {num && <span className="mt-px shrink-0 text-xs font-semibold text-ink-400">{num} —</span>}
                          <AutoText label="Titre de la diapositive" value={x.title} readOnly={frozen} onChange={(v) => edit((p) => void (p.sections[si].slides[xi].title = v))} className="text-xs font-semibold" />
                          {x.locked && (
                            <button
                              className="shrink-0 rounded p-0.5 text-amber-600 hover:bg-amber-50 disabled:hover:bg-transparent dark:hover:bg-amber-900/30"
                              title="Protégée : ni un nouveau plan ni « Recréer » ne l'écrasent. Cliquez pour retirer la protection."
                              aria-label="Retirer la protection"
                              disabled={!editable}
                              onClick={toggleLock}
                            >
                              <Lock className="h-3 w-3" />
                            </button>
                          )}
                          {editable && (
                            <span className="flex shrink-0 opacity-0 transition group-focus-within/slide:opacity-100 group-hover/slide:opacity-100">
                              {!x.locked && (
                                <MiniButton title="Protéger" onClick={toggleLock}>
                                  <Unlock className="h-3 w-3" />
                                </MiniButton>
                              )}
                              <MiniButton title="Monter" disabled={first} onClick={() => moveSlide(si, xi, -1)}>
                                <ArrowUp className="h-3 w-3" />
                              </MiniButton>
                              <MiniButton title="Descendre" disabled={last} onClick={() => moveSlide(si, xi, 1)}>
                                <ArrowDown className="h-3 w-3" />
                              </MiniButton>
                              <MiniButton title="Supprimer" onClick={() => edit((p) => void p.sections[si].slides.splice(xi, 1), `Diapositive « ${x.title} » supprimée`)}>
                                <Trash2 className="h-3 w-3" />
                              </MiniButton>
                            </span>
                          )}
                        </div>
                        <AutoText label="Message" value={x.message} readOnly={frozen} placeholder="Phrase à retenir" onChange={(v) => edit((p) => void (p.sections[si].slides[xi].message = v))} className="text-xs text-ink-600 dark:text-ink-300" />
                        <div className="mt-1 flex items-center gap-2">
                          {plan.imposed && x.trame ? (
                            <span className="flex items-center gap-1.5 text-[10.5px] text-ink-500" title="Le Skill impose la forme de cette diapositive">
                              <PatternThumb id={x.pattern} className="h-5 w-9" /> {patternLabel(x.pattern)} · imposé
                            </span>
                          ) : (
                          <LayoutPicker
                            pattern={x.pattern}
                            visual={x.visual}
                            patterns={patterns}
                            library={library}
                            visualsOn={settings.visuals !== false}
                            disabled={frozen}
                            onChange={(pattern, visual) =>
                              edit((p) => {
                                const s = p.sections[si].slides[xi];
                                s.pattern = pattern;
                                if (visual) s.visual = visual;
                                else delete s.visual;
                              })
                            }
                          />
                          )}
                          <button className="text-[10.5px] text-ink-400 hover:text-ink-600 hover:underline" onClick={() => setDetails((d) => ({ ...d, [x.id]: !d[x.id] }))}>
                            {details[x.id] ? 'Masquer le contenu' : 'Contenu prévu'}
                          </button>
                          {missing && <span className="text-[10px] text-amber-600" title="Des informations sont à fournir">à compléter</span>}
                        </div>
                        {details[x.id] && (
                          <AutoText label="Contenu prévu" value={x.content} readOnly={frozen} onChange={(v) => edit((p) => void (p.sections[si].slides[xi].content = v))} className="mt-1 rounded bg-ink-50 text-[11px] text-ink-600 dark:bg-ink-900 dark:text-ink-300" />
                        )}
                      </li>
                    );
                  })}
                  {editable && (
                    <li>
                      <button className="flex items-center gap-1 text-[11px] text-ink-400 hover:text-ink-700 dark:hover:text-ink-200" onClick={() => edit((p) => void p.sections[si].slides.push(emptySlide(patterns[0]?.id)))}>
                        <Plus className="h-3 w-3" /> Diapositive
                      </button>
                    </li>
                  )}
                </ul>
              </li>
            );
          })}
        </ol>
        {editable && (
          <button className="flex items-center gap-1 text-[11px] text-ink-500 hover:text-ink-800 dark:hover:text-ink-200" onClick={() => edit((p) => void p.sections.push(emptySection()))}>
            <Plus className="h-3 w-3" /> Partie
          </button>
        )}

        {plan.notes && (
          <p className="flex gap-2 rounded-lg bg-ink-50 px-2.5 py-2 text-[11px] text-ink-600 dark:bg-ink-900 dark:text-ink-300">
            <Info className="mt-0.5 h-3.5 w-3.5 shrink-0 text-ink-400" />
            <span>{plan.notes}</span>
          </p>
        )}
      </div>
      )}

      {editable && !folded && (
        <div className="flex flex-wrap items-center gap-2 border-t border-ink-100 px-3 py-2 dark:border-ink-800">
          {undo ? (
            <button className="flex min-w-0 items-center gap-1 text-[11px] text-ink-500 hover:underline" onClick={() => (updatePlan(message.id, undo.plan), setUndo(null))}>
              <Undo2 className="h-3 w-3 shrink-0" /> <span className="truncate">{undo.label} · Annuler</span>
            </button>
          ) : (
            <span className="text-[10.5px] text-ink-400">Modifiez directement, ou demandez un changement dans la conversation.</span>
          )}
          {actions}
        </div>
      )}
            {confirm !== null && !building && (
        <div className="space-y-2 border-t border-ink-100 bg-ink-50 px-3 py-2.5 text-[11px] dark:border-ink-800 dark:bg-ink-900">
          <p className="text-ink-700 dark:text-ink-200">
            <span className="font-medium">Remplacer les {confirm} diapositives créées précédemment ?</span> Les modifications faites à la main sur
            ces diapositives seront perdues, sauf sur les diapositives protégées. L'ancienne série n'est supprimée que si la nouvelle va au bout.
          </p>
          <div className="flex flex-wrap gap-1.5">
            <button className="btn-primary px-2.5 py-1 text-xs" onClick={() => { setConfirm(null); createSlides(message.id, 'replace'); }}>
              Remplacer
            </button>
            <button className="btn-secondary px-2.5 py-1 text-xs" onClick={() => { setConfirm(null); createSlides(message.id, 'append'); }}>
              Ajouter à la suite
            </button>
            <button className="px-2 py-1 text-xs text-ink-500 hover:underline" onClick={() => setConfirm(null)}>
              Annuler
            </button>
          </div>
        </div>
      )}
      {!folded && message.sources?.length ? (
        <div className="border-t border-ink-100 px-3 pb-1.5 dark:border-ink-800">
          <Sources sources={message.sources} label="Sources du plan" />
        </div>
      ) : null}
      {building?.messageId === message.id && <BuildProgressView progress={building.progress} onStop={stop} />}
      {!building && message.built && (!folded || message.built.interrupted) && <BuildSummaryView messageId={message.id} summary={message.built} current={plan.revision} />}
    </div>
  );
}
