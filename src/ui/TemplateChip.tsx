import { useStore } from '../state/store';

/** Pastille d'état du masque du document. */
export default function TemplateChip() {
  const { template, refreshTemplate } = useStore();

  const [dot, label, title] = (() => {
    switch (template.status) {
      case 'loading':
        return ['bg-ink-300 animate-pulse', 'Lecture du masque…', 'Analyse du masque du document'];
      case 'ready':
        return [
          'bg-emerald-500',
          `Charte · ${template.layoutCount} dispositions`,
          `${template.layoutCount} dispositions, polices ${template.headingFont} / ${template.bodyFont} (lu en ${template.ms} ms). Cliquer pour relire.`,
        ];
      case 'unavailable':
        return ['bg-ink-300', 'Hors PowerPoint', template.reason];
      case 'error':
        return ['bg-brand-500', 'Masque illisible', `${template.error}. Cliquer pour réessayer.`];
    }
  })();

  return (
    <button
      onClick={refreshTemplate}
      title={title}
      className="ml-1 inline-flex min-w-0 items-center gap-1.5 truncate rounded-full border border-ink-200 px-2 py-0.5 text-[11px] text-ink-600 hover:bg-ink-50 dark:border-ink-700 dark:text-ink-300 dark:hover:bg-ink-800"
    >
      <span className={`h-1.5 w-1.5 shrink-0 rounded-full ${dot}`} />
      <span className="truncate">{label}</span>
    </button>
  );
}
