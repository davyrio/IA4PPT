import { useEffect, useRef, useState } from 'react';
import { AlertCircle, Check, ScanEye, History, ListTree, Loader2, Lock, Unlock, MessageSquarePlus, Minimize2, PenLine, RotateCcw, Shapes, Sparkles, Square, Undo2, X } from 'lucide-react';
import { visualChoices } from '../edit/slides';
import { thumbUrl } from '../state/library';
import { useStore } from '../state/store';
import { availablePatterns, patternLabel, PatternId } from '../planner/catalog';
import PatternThumb from './PatternThumb';
import ManualEdits from './ManualEdits';
import MultiBar from './MultiBar';

/**
 * Barre au-dessus de la zone de saisie : actions sur la diapositive sélectionnée dans PowerPoint
 * (refaire, changer de modèle ou de visuel, raccourcir, reformuler), avec dans la même carte le
 * résultat, l'annulation et les avis sur le plan ; ceux-ci se ferment au premier clic ailleurs.
 */
/** Action en cours : secondes écoulées et dernière étape connue (consultation, réflexion du modèle). */
function RunningLine({ since, thought }: { since?: number; thought?: string }) {
  const [now, setNow] = useState(() => Date.now());
  useEffect(() => {
    const t = setInterval(() => setNow(Date.now()), 1000);
    return () => clearInterval(t);
  }, []);
  const secs = since ? Math.max(0, Math.round((now - since) / 1000)) : undefined;
  if (secs === undefined && !thought) return null;
  return (
    <p className="truncate text-[11px] text-ink-500" title={thought}>
      {secs !== undefined && <span className="tabular-nums">{secs} s</span>}
      {thought && <span className="italic text-ink-400">{secs !== undefined ? ' · ' : ''}{thought}</span>}
    </p>
  );
}

export default function SlideBar() {
  const { settings, selected, multi, slideTask, slideAction, undoSlideAction, dismissSlideTask, busy, stop, configured, template, goToSlide, syncSlideToPlan, isLocked, setSlideLock, proposal, proposeFor, applyProposal, dismissProposal, manualEdits, structureNotice, layoutNotice, closed, closeMessages, reopenMessages, autoAsk, requestAutoApply, reviewSelected } = useStore();
  const [picking, setPicking] = useState<false | 'pattern' | 'visual'>(false);
  const [choices, setChoices] = useState<{ id: string; label: string }[] | null>(null);
  const box = useRef<HTMLDivElement>(null);
  // Visuels qui conviennent au contenu : lus à l'ouverture du choix
  useEffect(() => {
    if (picking !== 'visual' || !selected || template.status !== 'ready') return;
    setChoices(null);
    visualChoices(selected, template.profile)
      .then(setChoices)
      .catch(() => setChoices([]));
  }, [picking, selected, template]);
  // Menu des modèles : fermé au clic en dehors et par Échap
  useEffect(() => {
    if (!picking) return;
    const close = (e: MouseEvent) => !box.current?.contains(e.target as Node) && setPicking(false);
    const esc = (e: KeyboardEvent) => e.key === 'Escape' && setPicking(false);
    document.addEventListener('mousedown', close);
    document.addEventListener('keydown', esc);
    return () => {
      document.removeEventListener('mousedown', close);
      document.removeEventListener('keydown', esc);
    };
  }, [picking]);
  // Résultats et avis ignorés : fermés au clic ailleurs, dans le volet ou dans PowerPoint
  const close = useRef<(keep?: string) => void>(() => {});
  // Pendant la confirmation, le clic dans la fenêtre ne referme rien
  close.current = (keep) => !autoAsk && closeMessages(keep);
  useEffect(() => {
    const outside = (e: MouseEvent) => !box.current?.contains(e.target as Node) && close.current();
    // Clic sur la diapositive : le volet n'en sait que la perte du focus
    const blur = () => close.current();
    document.addEventListener('mousedown', outside);
    window.addEventListener('blur', blur);
    return () => {
      document.removeEventListener('mousedown', outside);
      window.removeEventListener('blur', blur);
    };
  }, []);
  // Changer de diapositive referme aussi les messages : le volet ne voit pas les clics dans PowerPoint
  const shown = useRef<string>();
  useEffect(() => {
    if (!selected) return;
    const left = shown.current;
    shown.current = selected.id;
    if (left && left !== selected.id) close.current(selected.id);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [selected?.id]);
  if (!configured || template.status !== 'ready' || template.source !== 'document') return null;

  const running = slideTask?.running;
  const result = slideTask && (
    <div className="my-1 flex items-start gap-2 rounded-lg bg-ink-50 px-2 py-1.5 dark:bg-ink-900">
      {running ? <Loader2 className="mt-0.5 h-3.5 w-3.5 shrink-0 animate-spin text-brand-500" /> : slideTask.error ? <AlertCircle className="mt-0.5 h-3.5 w-3.5 shrink-0 text-brand-600" /> : <Check className="mt-0.5 h-3.5 w-3.5 shrink-0 text-emerald-600" />}
      <div className="min-w-0 flex-1">
        <p className="text-ink-800 dark:text-ink-100">
          {slideTask.label}
          {!running && slideTask.slideId && !slideTask.error && slideTask.slideId !== selected?.id && (
            <>
              {' · '}
              <button className="underline decoration-ink-300 underline-offset-2" onClick={() => goToSlide(slideTask.slideId!)}>
                afficher
              </button>
            </>
          )}
        </p>
        {running && <RunningLine since={slideTask.since} thought={slideTask.thought} />}
        {slideTask.error && <p className="text-brand-700 dark:text-brand-100">{slideTask.error}</p>}
        {!running && selected?.planSlideId && selected.id === slideTask.slideId && isLocked(selected.planSlideId) && (
          <button className="underline underline-offset-2" onClick={() => setSlideLock(selected.planSlideId!, false)}>
            Retirer la protection
          </button>
        )}
        {slideTask.note && <p className="text-ink-500">{slideTask.note}</p>}
      </div>
      {running ? (
        <button className="icon-btn h-6 w-6" title="Arrêter" onClick={stop}>
          <Square className="h-3 w-3" />
        </button>
      ) : (
        <>
          {(slideTask.undo || slideTask.revert) && (
            <button className="inline-flex items-center gap-1 rounded-md px-1.5 py-0.5 text-[11px] text-ink-600 hover:bg-ink-200 dark:text-ink-300 dark:hover:bg-ink-800" onClick={undoSlideAction} disabled={busy} title={slideTask.revert ? 'Remettre les éléments à leur place' : "Remettre la diapositive d'avant"}>
              <Undo2 className="h-3 w-3" /> Annuler
            </button>
          )}
          <button className="icon-btn h-6 w-6" title="Fermer" onClick={dismissSlideTask}>
            <X className="h-3 w-3" />
          </button>
        </>
      )}
    </div>
  );
  const notices = <ManualEdits />;
  const reopen = closed && !slideTask && !structureNotice && !layoutNotice && (
    <button className="ml-auto inline-flex items-center gap-1 rounded-md px-1.5 py-1 text-[11px] text-ink-400 hover:bg-ink-100 hover:text-ink-600 dark:hover:bg-ink-800" onClick={reopenMessages} title="Rouvrir le dernier message refermé">
      <History className="h-3 w-3" /> Dernier message
    </button>
  );

  if (multi)
    return (
      <div ref={box} className="relative mx-3 mb-1 rounded-xl border border-ink-200 px-2.5 py-1.5 text-[12px] dark:border-ink-700">
        <MultiBar slides={multi} reopen={reopen}>
          {notices}
          {result}
        </MultiBar>
      </div>
    );

  // Aucune diapositive sélectionnée : les messages gardent leur carte
  if (!selected)
    return slideTask || structureNotice || layoutNotice || manualEdits.length || closed ? (
      <div ref={box} className="mx-3 mb-1 rounded-xl border border-ink-200 px-2.5 py-0.5 text-[12px] dark:border-ink-700">
        {notices}
        {result}
        <div className="flex">{reopen}</div>
      </div>
    ) : null;
  const s = selected;
  const locked = isLocked(s.planSlideId);
  // Protégée : les actions qui réécrivent la diapositive attendent la déprotection
  const off = busy || locked;
  // Toute diapositive de contenu sans modèle InexIA, qu'un plan la suive ou non
  const role = template.status === 'ready' ? template.profile.layouts.find((l) => l.layoutId === s.layoutId)?.role : undefined;
  const proposable = s.free && !['cover', 'agenda', 'section', 'subsection', 'closing'].includes(role ?? '');
  const patterns = template.status === 'ready' ? availablePatterns(template.profile).filter((p) => p.id !== s.pattern) : [];
  const btn = 'inline-flex items-center gap-1 rounded-md px-1.5 py-1 text-[11px] text-ink-600 hover:bg-ink-100 disabled:opacity-40 dark:text-ink-300 dark:hover:bg-ink-800';

  const offer = proposal?.slideId === s.id ? proposal : null;
  return (
    <div ref={box} className="relative mx-3 mb-1 rounded-xl border border-ink-200 px-2.5 py-1.5 text-[12px] dark:border-ink-700">
      <p className="truncate text-ink-500" title={s.title}>
        Diapositive {s.index}/{s.count}
        {s.title ? ` · ${s.title}` : ''}
        {s.inexia && s.pattern ? <span className="text-ink-400"> · {patternLabel(s.pattern)}</span> : null}
      </p>
      {notices}
      {result}
      {offer && (
        <div className="my-1 rounded-lg bg-amber-50 px-2 py-1.5 text-[11.5px] dark:bg-amber-900/20">
          {offer.loading ? (
            <p className="flex items-center gap-1.5 text-ink-600 dark:text-ink-300">
              <Loader2 className="h-3 w-3 animate-spin" /> Analyse de la diapositive…
            </p>
          ) : (
            <>
              <p className="text-ink-800 dark:text-ink-100">
                {offer.error ? `Aucune proposition : ${offer.error}` : offer.pattern ? `Proposition : modèle « ${patternLabel(offer.pattern)} » et visuel adapté` : 'Proposition : mise à la charte'}
              </p>
              {offer.reason && <p className="text-ink-500">{offer.reason}</p>}
              {offer.pattern && <p className="text-ink-400">{offer.charter ? 'Les données sont reprises, à vérifier ensuite.' : offer.objects ? 'Le texte est repris, pas les images ni les schémas.' : 'Le texte est repris.'}{offer.objects && settings.autoApply ? ' C\'est pourquoi je vous demande votre accord, même en Auto.' : ''} « Annuler » retrouve l'original.</p>}
              <p className="mt-0.5 flex gap-3">
                {!offer.error && (
                  <button className="font-medium underline underline-offset-2 disabled:opacity-50" disabled={off} onClick={() => applyProposal()}>
                    Appliquer
                  </button>
                )}
                {!offer.error && offer.charter && offer.pattern && (
                  <button className="underline underline-offset-2 disabled:opacity-50" disabled={off} onClick={() => applyProposal(true)} title="Garder le tableau ou le graphique tel quel, aux couleurs et polices de la charte">
                    Seulement la charte
                  </button>
                )}
                {!offer.error && !settings.autoApply && (
                  <button className="underline underline-offset-2 disabled:opacity-50" disabled={off} onClick={() => requestAutoApply(() => applyProposal())}>
                    Toujours appliquer…
                  </button>
                )}
                <button className="text-ink-500 underline underline-offset-2" onClick={dismissProposal}>
                  {offer.error ? 'Fermer' : 'Non merci'}
                </button>
              </p>
            </>
          )}
        </div>
      )}
      <div className="mt-0.5 flex flex-wrap items-center gap-0.5">
        {proposable && (
          <button className={btn} disabled={off || offer?.loading} onClick={() => proposeFor(s.id)} title={settings.autoApply ? "L'IA choisit et applique une mise en forme adaptée au contenu (mode Auto) ; « Annuler » retrouve l'original" : "L'IA propose une mise en forme adaptée au contenu ; rien n'est modifié sans votre accord"}>
            <Sparkles className="h-3 w-3" /> {settings.autoApply ? 'Mettre en forme' : 'Proposer une mise en forme'}
          </button>
        )}
        {s.added && (
          <button className={btn} disabled={off} onClick={() => setPicking(picking === 'pattern' ? false : 'pattern')} title="Mettre cette diapositive à la charte avec un modèle (son texte est repris)" aria-expanded={picking === 'pattern'}>
            <Shapes className="h-3 w-3" /> Appliquer un modèle
          </button>
        )}
        {s.inexia && (
          <>
            <button className={btn} disabled={off} onClick={() => slideAction({ type: 'regenerate' })} title="Rédiger à nouveau le contenu de cette diapositive">
              <RotateCcw className="h-3 w-3" /> Refaire
            </button>
            <button className={btn} disabled={off} onClick={() => setPicking(picking === 'pattern' ? false : 'pattern')} title="Présenter ce contenu avec un autre modèle" aria-expanded={picking === 'pattern'}>
              <Shapes className="h-3 w-3" /> Modèle
            </button>
            {s.spec && (
              <button className={btn} disabled={off} onClick={() => setPicking(picking === 'visual' ? false : 'visual')} title="Choisir le visuel de la trame graphique pour le même contenu" aria-expanded={picking === 'visual'}>
                <Shapes className="h-3 w-3" /> Visuel
              </button>
            )}
          </>
        )}
        {(s.inexia || s.added) && s.planSlideId && (
          <button className={btn} disabled={busy} onClick={() => syncSlideToPlan(s.id)} title="Relire cette diapositive et reporter son contenu dans le plan">
            <ListTree className="h-3 w-3" /> Vers le plan
          </button>
        )}
        {(s.inexia || s.added) && s.planSlideId && (
          <button
            className={`${btn} ${locked ? 'text-amber-700 dark:text-amber-400' : ''}`}
            disabled={busy}
            onClick={() => setSlideLock(s.planSlideId!, !locked)}
            aria-pressed={locked}
            title={locked ? 'Retirer la protection pour la modifier avec InexIA' : "Protéger : ni un nouveau plan ni « Recréer » ne l'écraseront"}
          >
            {locked ? <Lock className="h-3 w-3" /> : <Unlock className="h-3 w-3" />} {locked ? 'Protégée' : 'Protéger'}
          </button>
        )}
        <button className={btn} disabled={off || (s.inexia && !s.spec)} onClick={() => slideAction({ type: 'shorten' })} title="Raccourcir les textes d'environ un tiers">
          <Minimize2 className="h-3 w-3" /> Raccourcir
        </button>
        <button className={btn} disabled={off || (s.inexia && !s.spec)} onClick={() => slideAction({ type: 'reword' })} title="Reformuler les textes, plus clairs et plus percutants">
          <PenLine className="h-3 w-3" /> Reformuler
        </button>
        <button className={btn} disabled={busy} onClick={reviewSelected} title="L'IA regarde l'image de cette diapositive et signale ce qui gêne la lecture ; rien n'est modifié">
          <ScanEye className="h-3 w-3" /> Relire
        </button>
        <button
          className={btn}
          disabled={off || (s.inexia && !s.spec)}
          onClick={() => window.dispatchEvent(new CustomEvent('inexia:compose', { detail: `@diapo${s.index} ` }))}
          title="Écrire une demande de modification de cette diapositive (« @diapo… » dans la zone de saisie)"
        >
          <MessageSquarePlus className="h-3 w-3" /> Modifier…
        </button>
        {reopen}
      </div>
      {picking === 'visual' && (
        <div className="absolute bottom-full left-0 z-20 mb-1 max-h-80 w-[19rem] max-w-full overflow-y-auto rounded-xl border border-ink-200 bg-white p-2 shadow-lg dark:border-ink-700 dark:bg-ink-900">
          <p className="px-1 pb-1 text-[10px] font-semibold uppercase tracking-wide text-ink-400">Visuel de cette diapositive</p>
          {!choices && (
            <p className="flex items-center gap-1.5 px-1 py-2 text-[11px] text-ink-500">
              <Loader2 className="h-3 w-3 animate-spin" /> Recherche des visuels qui conviennent…
            </p>
          )}
          {choices && (
            <div className="grid grid-cols-2 gap-1.5">
              {[{ id: 'none', label: 'Sans visuel (mise en page InexIA)' }, ...choices].map((v) => {
                const current = v.id === 'none' ? !s.visual : s.visual === v.id;
                return (
                  <button
                    key={v.id}
                    title={v.label}
                    disabled={current}
                    className={`flex flex-col items-center gap-0.5 rounded-lg border p-1 text-[10px] leading-tight text-ink-600 hover:bg-ink-50 dark:text-ink-300 dark:hover:bg-ink-800 ${current ? 'border-brand-500' : 'border-ink-100 dark:border-ink-800'}`}
                    onClick={() => {
                      setPicking(false);
                      slideAction({ type: 'visual', visual: v.id });
                    }}
                  >
                    <span className="flex h-14 w-full items-center justify-center rounded bg-white">
                      {v.id === 'none' ? <PatternThumb id={s.pattern as PatternId} className="h-10 w-20" /> : <img src={thumbUrl(v.id)} alt="" className="max-h-14 max-w-full object-contain" />}
                    </span>
                    <span className="w-full truncate text-center">{current ? `${v.label} (actuel)` : v.label}</span>
                  </button>
                );
              })}
            </div>
          )}
          {choices?.length === 0 && <p className="px-1 pt-1.5 text-[10.5px] text-ink-500">Aucun visuel de la trame ne convient à ce contenu (nombre d'éléments, longueur des textes). « Raccourcir » ou « Modèle » peuvent en ouvrir.</p>}
        </div>
      )}
      {picking === 'pattern' && (
        <div className="absolute bottom-full left-0 z-20 mb-1 max-h-72 w-[17.5rem] max-w-full overflow-y-auto rounded-xl border border-ink-200 bg-white p-2 shadow-lg dark:border-ink-700 dark:bg-ink-900">
          <p className="px-1 pb-1 text-[10px] font-semibold uppercase tracking-wide text-ink-400">Présenter ce contenu en</p>
          <div className="grid grid-cols-3 gap-1">
            {patterns.map((p) => (
              <button
                key={p.id}
                title={p.when}
                className="flex flex-col items-center gap-0.5 rounded-lg border border-transparent p-1 text-[10px] leading-tight text-ink-600 hover:bg-ink-50 dark:text-ink-300 dark:hover:bg-ink-800"
                onClick={() => {
                  setPicking(false);
                  slideAction({ type: 'pattern', pattern: p.id as PatternId });
                }}
              >
                <PatternThumb id={p.id as PatternId} className="h-8 w-14" />
                <span className="w-full truncate text-center">{p.label}</span>
              </button>
            ))}
          </div>
        </div>
      )}
    </div>
  );
}
