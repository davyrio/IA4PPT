import { FileImage, FileSpreadsheet, FileText, Loader2, Presentation, X } from 'lucide-react';
import { Attachment, formatSize } from '../llm/attachments';

function iconFor(name: string, kind?: Attachment['kind']) {
  const ext = name.toLowerCase().split('.').pop();
  if (kind === 'image') return FileImage;
  if (ext === 'xlsx' || ext === 'csv') return FileSpreadsheet;
  if (ext === 'pptx') return Presentation;
  return FileText;
}

/** Pastille d'un fichier joint (en cours de lecture, prêt, ou en erreur). */
export default function AttachmentChip({
  name,
  attachment,
  loading,
  error,
  onRemove,
}: {
  name: string;
  attachment?: Attachment;
  loading?: boolean;
  error?: string;
  onRemove?: () => void;
}) {
  const Icon = iconFor(name, attachment?.kind);
  return (
    <span
      className={`inline-flex max-w-full items-center gap-1.5 rounded-lg border px-2 py-1 text-[11px] ${
        error ? 'border-danger-200 bg-danger-50 text-danger-700 dark:border-danger-700/40 dark:bg-danger-700/10 dark:text-danger-100' : 'border-ink-200 bg-ink-50 text-ink-700 dark:border-ink-700 dark:bg-ink-800 dark:text-ink-200'
      }`}
      title={error ?? (attachment?.truncated ? 'Texte tronqué : fichier très long' : name)}
    >
      {loading ? <Loader2 className="h-3.5 w-3.5 shrink-0 animate-spin" /> : <Icon className="h-3.5 w-3.5 shrink-0" />}
      <span className="truncate">{name}</span>
      {attachment && <span className="shrink-0 text-ink-400">{formatSize(attachment.size)}</span>}
      {onRemove && (
        <button className="-mr-0.5 shrink-0 rounded p-0.5 hover:bg-ink-200 dark:hover:bg-ink-700" onClick={onRemove} title="Retirer">
          <X className="h-3 w-3" />
        </button>
      )}
    </span>
  );
}
