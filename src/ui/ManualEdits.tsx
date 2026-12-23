import { ListTree, Loader2, PenLine, X } from 'lucide-react';
import { ManualEdit, StructureNotice, useStore } from '../state/store';

const LABEL = { cosmetique: 'retouche de forme', ajout: 'ajout', changement: 'changement de sens' };
const LINK = 'text-[11.5px] font-medium text-amber-800 underline underline-offset-2 hover:text-amber-950 disabled:opacity-50 dark:text-amber-300';

/**
 * Diapositives retouchées à la main : ce que l'IA en a compris et reporté dans le plan ; annulable.
 * L'impact sur les autres diapositives reste au choix de l'utilisateur. Affiché dans la carte de la
 * diapositive (SlideBar).
 */
export default function ManualEdits() {
  const { manualEdits, structureNotice } = useStore();
  if (!manualEdits.length && !structureNotice) return null;
  return (
    <div className="my-1 max-h-48 space-y-1 overflow-y-auto">
      {structureNotice && <Structure notice={structureNotice} />}
      {manualEdits.slice(-3).map((e) => (
        <Notice key={e.slideId} edit={e} />
      ))}
    </div>
  );
}

/** Ajouts, déplacements et suppressions reportés dans le plan. */
function Structure({ notice: n }: { notice: StructureNotice }) {
  const { dismissStructure, undoStructure, applyStructure, requestAutoApply, goToSlide, proposeFor, busy } = useStore();
  const names = (list: string[]) => list.slice(0, 3).join(', ') + (list.length > 3 ? '…' : '');
  return (
    <div className="flex items-start gap-2 rounded-xl border border-amber-200 bg-amber-50 px-3 py-2 text-[12px] dark:border-amber-700/50 dark:bg-amber-900/20">
      <ListTree className="mt-0.5 h-3.5 w-3.5 shrink-0 text-amber-600" />
      <div className="min-w-0 flex-1">
        <p className="text-ink-800 dark:text-ink-100">{n.pending ? 'La présentation a changé. Reporter dans le plan ?' : "Plan mis à jour d'après la présentation."}</p>
        {n.added.map((a) => (
          <p key={a.slideId} className="text-ink-500">
            {n.pending ? 'À ajouter' : 'Ajouté'} :{' '}
            <button className="underline decoration-ink-300 underline-offset-2" onClick={() => goToSlide(a.slideId)}>
              {a.divider ? 'intercalaire' : 'diapositive'} {a.index}
            </button>{' '}
            « {a.title} »
            {a.plain && (
              <>
                {' · '}
                <button className="font-medium text-amber-800 underline underline-offset-2 disabled:opacity-50 dark:text-amber-300" disabled={busy} onClick={() => proposeFor(a.slideId)}>
                  Proposer une mise en forme
                </button>
              </>
            )}
          </p>
        ))}
        {n.moved.length > 0 && <p className="text-ink-500">{n.pending ? 'À déplacer' : 'Déplacé'} : {names(n.moved)}</p>}
        {n.removed.length > 0 && <p className="text-ink-500">{n.pending ? 'À retirer' : 'Retiré'} : {names(n.removed)}</p>}
        {n.pending ? (
          <p className="mt-0.5 flex flex-wrap gap-x-3">
            <button className={LINK} disabled={busy} onClick={applyStructure}>
              Appliquer au plan
            </button>
            <button className={LINK} disabled={busy} onClick={() => requestAutoApply(applyStructure)}>
              Toujours appliquer…
            </button>
          </p>
        ) : (
          <button className={`mt-0.5 ${LINK}`} onClick={undoStructure} title="Remet le plan d'avant (la présentation n'est pas modifiée)">
            Annuler dans le plan
          </button>
        )}
      </div>
      <button className="icon-btn h-6 w-6" title="Fermer" onClick={dismissStructure}>
        <X className="h-3 w-3" />
      </button>
    </div>
  );
}

function Notice({ edit: e }: { edit: ManualEdit }) {
  const { checkManualImpact, dismissManualEdit, applyManualEdit, undoManualEdit, requestAutoApply, busy, goToSlide, isLocked, setSlideLock } = useStore();
  const locked = !e.pending && isLocked(e.update.planSlideId);
  const link = LINK;
  const meaning = !e.pending && !e.awaiting && e.level !== 'cosmetique' && !e.error;
  return (
    <div className="flex items-start gap-2 rounded-xl border border-amber-200 bg-amber-50 px-3 py-2 text-[12px] dark:border-amber-700/50 dark:bg-amber-900/20">
      {e.pending ? <Loader2 className="mt-0.5 h-3.5 w-3.5 shrink-0 animate-spin text-amber-600" /> : <PenLine className="mt-0.5 h-3.5 w-3.5 shrink-0 text-amber-600" />}
      <div className="min-w-0 flex-1">
        <p className="text-ink-800 dark:text-ink-100">
          <button className="underline decoration-ink-300 underline-offset-2" onClick={() => goToSlide(e.slideId)} title="Afficher la diapositive">
            Diapositive {e.index}
          </button>{' '}
          {e.pending ? 'retouchée : analyse…' : e.level ? `: ${LABEL[e.level]}${e.awaiting ? ', à reporter dans le plan ?' : e.planChanged ? ', plan mis à jour' : ', plan inchangé'}.` : `retouchée${e.planChanged ? ', titre reporté dans le plan' : ''}.`}
        </p>
        {e.summary && !e.pending && <p className="text-ink-500">{e.summary}</p>}
        {locked && <p className="text-ink-500">Diapositive protégée : ni un nouveau plan ni « Recréer » ne l'écraseront.</p>}
        {e.error && <p className="text-brand-700 dark:text-brand-100">Analyse impossible : {e.error}</p>}
        {!e.pending && (
          <p className="mt-0.5 flex flex-wrap gap-x-3">
            {meaning && (
              <button className={link} onClick={() => checkManualImpact(e.slideId)} disabled={busy} title="Cherche les autres diapositives du plan concernées et les met à jour une à une">
                Vérifier l'impact sur les autres diapositives
              </button>
            )}
            {e.awaiting && e.review && (
              <>
                <button className={link} onClick={() => applyManualEdit(e.slideId)}>
                  Appliquer au plan
                </button>
                <button className={link} onClick={() => requestAutoApply(() => applyManualEdit(e.slideId))}>
                  Toujours appliquer…
                </button>
              </>
            )}
            {!e.awaiting && e.level === 'cosmetique' && e.review && (
              <button className={link} onClick={() => applyManualEdit(e.slideId)} title="Met aussi à jour le contenu prévu dans le plan">
                Reporter quand même dans le plan
              </button>
            )}
            {e.planChanged && !e.awaiting && (
              <button className={link} onClick={() => undoManualEdit(e.slideId)} title="Remet le plan d'avant (la diapositive n'est pas modifiée)">
                Annuler dans le plan
              </button>
            )}
            {locked && (
              <button className={link} onClick={() => setSlideLock(e.update.planSlideId, false)}>
                Retirer la protection
              </button>
            )}
          </p>
        )}
      </div>
      <button className="icon-btn h-6 w-6" title="Ignorer" onClick={() => dismissManualEdit(e.slideId)}>
        <X className="h-3 w-3" />
      </button>
    </div>
  );
}
