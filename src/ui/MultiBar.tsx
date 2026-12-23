import { ReactNode } from 'react';
import { ListTree, Lock, MessageSquarePlus, Minimize2, PenLine, RotateCcw, ScanEye, Shapes, Sparkles, Unlock } from 'lucide-react';
import type { SelectedSlide } from '../edit/slides';
import { batchable, BatchType, useStore } from '../state/store';

/** « 2, 4-6 » */
function ranges(list: number[], sep = ', '): string {
  const out: string[] = [];
  for (let i = 0; i < list.length; ) {
    let j = i;
    while (list[j + 1] === list[j] + 1) j++;
    out.push(j - i > 1 ? `${list[i]}-${list[j]}` : list.slice(i, j + 1).join(sep));
    i = j + 1;
  }
  return out.join(sep);
}

/**
 * Carte de la diapositive quand plusieurs sont sélectionnées : mêmes actions, appliquées à celles
 * qu'elles concernent (nombre entre parenthèses si ce n'est pas toutes) ; les autres sont grisées.
 */
export default function MultiBar({ slides, children, reopen }: { slides: SelectedSlide[]; children: ReactNode; reopen: ReactNode }) {
  const { busy, template, batchAction, isLocked, inPlan, setSlideLock, checkDeck } = useStore();
  if (template.status !== 'ready') return null;
  const free = slides.filter((s) => !isLocked(s.planSlideId));
  const planned = slides.filter((s) => (s.inexia || s.added) && inPlan(s.planSlideId));
  const locked = planned.length > 0 && planned.every((s) => isLocked(s.planSlideId));
  const btn = 'inline-flex items-center gap-1 rounded-md px-1.5 py-1 text-[11px] text-ink-600 hover:bg-ink-100 disabled:opacity-40 disabled:hover:bg-transparent dark:text-ink-300 dark:hover:bg-ink-800';
  const count = (n: number) => (n && n < slides.length ? ` (${n})` : '');
  const batch = (type: BatchType, icon: ReactNode, label: string, title: string, none: string) => {
    const n = free.filter((s) => batchable(type, s, template.profile)).length;
    return (
      <button className={btn} disabled={busy || !n} onClick={() => void batchAction(type, slides)} title={n ? title : none}>
        {icon} {label}
        {count(n)}
      </button>
    );
  };
  const single = 'Une diapositive à la fois : le choix dépend de son contenu';
  return (
    <>
      <p className="truncate text-ink-500" title={slides.map((s) => `${s.index}. ${s.title || 'sans titre'}`).join('\n')}>
        <span className="font-medium text-ink-700 dark:text-ink-200">{slides.length} diapositives sélectionnées</span> · {ranges(slides.map((s) => s.index))}
      </p>
      {children}
      <div className="mt-0.5 flex flex-wrap items-center gap-0.5">
        {batch('convert', <Sparkles className="h-3 w-3" />, 'Mettre à la charte', 'Reprendre leur contenu dans les modèles et visuels InexIA, sans rien perdre', "Toutes viennent déjà d'InexIA, sont protégées ou servent de structure (couverture, intercalaires)")}
        {batch('regenerate', <RotateCcw className="h-3 w-3" />, 'Refaire', 'Rédiger à nouveau leur contenu', 'Seulement pour les diapositives créées par InexIA et non protégées')}
        <button className={btn} disabled title={single}>
          <Shapes className="h-3 w-3" /> Modèle
        </button>
        <button className={btn} disabled title={single}>
          <Shapes className="h-3 w-3" /> Visuel
        </button>
        {planned.length > 0 && (
        <button className={btn} disabled title="Une diapositive à la fois">
          <ListTree className="h-3 w-3" /> Vers le plan
        </button>
        )}
        {planned.length > 0 && (
        <button className={`${btn} ${locked ? 'text-amber-700 dark:text-amber-400' : ''}`} disabled={busy} onClick={() => planned.forEach((s) => setSlideLock(s.planSlideId!, !locked))} aria-pressed={locked} title={locked ? 'Retirer leur protection' : "Protéger : ni un nouveau plan ni « Recréer » ne les écraseront"}>
          {locked ? <Lock className="h-3 w-3" /> : <Unlock className="h-3 w-3" />} {locked ? 'Protégées' : 'Protéger'}
          {count(planned.length)}
        </button>
        )}
        {batch('shorten', <Minimize2 className="h-3 w-3" />, 'Raccourcir', "Raccourcir leurs textes d'environ un tiers", 'Diapositives protégées')}
        {batch('reword', <PenLine className="h-3 w-3" />, 'Reformuler', 'Reformuler leurs textes, plus clairs et plus percutants', 'Diapositives protégées')}
        <button className={btn} disabled={busy} onClick={() => void checkDeck(slides.map((s) => s.id))} title="L'IA regarde l'image de ces diapositives et signale ce qui gêne la lecture ; rien n'est modifié">
          <ScanEye className="h-3 w-3" /> Relire
        </button>
        <button className={btn} disabled={busy || !free.length} onClick={() => window.dispatchEvent(new CustomEvent('inexia:compose', { detail: `@diapo${ranges(slides.map((s) => s.index), ',')} ` }))} title="Écrire une même demande pour ces diapositives">
          <MessageSquarePlus className="h-3 w-3" /> Modifier…
        </button>
        {reopen}
      </div>
    </>
  );
}
