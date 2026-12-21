import { useStore } from '../state/store';
import { charterHealth } from '../template/health';

const DOT = { ok: 'bg-emerald-500', partial: 'bg-amber-500', blocking: 'bg-red-600' };

/** Pastille d'état de la charte : vert, orange ou rouge. Ouvre l'écran « Charte ». */
export default function TemplateChip() {
  const { template, setView } = useStore();

  const [dot, label, title] = (() => {
    switch (template.status) {
      case 'loading':
        return ['bg-ink-300 animate-pulse', 'Charte…', 'Lecture du masque du document'];
      case 'ready': {
        const h = charterHealth(template.profile, template.source === 'document');
        return [DOT[h.level], h.level === 'blocking' ? `Charte · ${h.short}` : 'Charte', `${h.details.join('\n')}\nCliquer pour le détail.`];
      }
      case 'unavailable':
        return ['bg-ink-300', 'Hors PowerPoint', template.reason];
      case 'error':
        return [DOT.blocking, 'Charte · masque illisible', `${template.error}\nCliquer pour le détail.`];
    }
  })();

  return (
    <button
      onClick={() => setView('charter')}
      title={title}
      className="ml-1 inline-flex min-w-0 items-center gap-1.5 truncate rounded-full border border-ink-200 px-2 py-0.5 text-[11px] text-ink-600 hover:bg-ink-50 dark:border-ink-700 dark:text-ink-300 dark:hover:bg-ink-800"
    >
      <span className={`h-2 w-2 shrink-0 rounded-full ${dot}`} />
      <span className="truncate">{label}</span>
    </button>
  );
}
