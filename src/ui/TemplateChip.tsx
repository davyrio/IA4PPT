import { useStore } from '../state/store';
import { groupByRole } from '../template/profile';

/** Pastille d'état du masque du document : ouvre l'écran « Charte ». */
export default function TemplateChip() {
  const { template, setView } = useStore();

  const [dot, label, title] = (() => {
    switch (template.status) {
      case 'loading':
        return ['bg-ink-300 animate-pulse', 'Lecture du masque…', 'Analyse du masque du document'];
      case 'ready': {
        const p = template.profile;
        const types = groupByRole(p).filter((g) => !['other', 'blank'].includes(g.role)).length;
        const warn = [...p.warnings, ...p.review.remarks].some((w) => w.action === 'report');
        return [
          warn ? 'bg-amber-500' : 'bg-emerald-500',
          `Charte · ${types} types`,
          `${p.layouts.length} dispositions, ${types} types de diapositives, polices ${p.fonts.heading} / ${p.fonts.body}. Cliquer pour voir le détail.`,
        ];
      }
      case 'unavailable':
        return ['bg-ink-300', 'Hors PowerPoint', template.reason];
      case 'error':
        return ['bg-brand-500', 'Masque illisible', `${template.error}. Cliquer pour le détail.`];
    }
  })();

  return (
    <button
      onClick={() => setView('charter')}
      title={title}
      className="ml-1 inline-flex min-w-0 items-center gap-1.5 truncate rounded-full border border-ink-200 px-2 py-0.5 text-[11px] text-ink-600 hover:bg-ink-50 dark:border-ink-700 dark:text-ink-300 dark:hover:bg-ink-800"
    >
      <span className={`h-1.5 w-1.5 shrink-0 rounded-full ${dot}`} />
      <span className="truncate">{label}</span>
    </button>
  );
}
