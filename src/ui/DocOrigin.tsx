import { useState } from 'react';
import { Check, Copy, ExternalLink, FileText, X } from 'lucide-react';
import { useStore } from '../state/store';
import { canOpenDocument, openDocument } from '../state/history';

/**
 * Bandeau d'une conversation reprise depuis un autre document : proposer de rouvrir ce document
 * (fichier en ligne), ou d'en copier le chemin (fichier local, à ouvrir par Fichier › Ouvrir).
 */
export default function DocOrigin() {
  const { origin, dismissOrigin } = useStore();
  const [copied, setCopied] = useState(false);
  if (!origin) return null;
  const url = origin.docUrl;
  const name = origin.docName ?? 'un autre document';

  return (
    <div className="mx-3 mt-2 flex items-start gap-2 rounded-xl border border-sky-100 bg-sky-50 px-3 py-2 text-[12px] text-sky-900 dark:border-sky-500/20 dark:bg-sky-500/10 dark:text-sky-100">
      <FileText className="mt-0.5 h-3.5 w-3.5 shrink-0" />
      <div className="min-w-0 flex-1">
        <p>
          Cette conversation vient de <span className="font-medium">{url ? `« ${name} »` : 'un autre document'}</span>
          .
        </p>
        {!url && (
          <p className="mt-0.5 text-[11px] text-sky-700 dark:text-sky-300">
            Son emplacement n'est pas connu (le fichier a été enregistré après la conversation, ou jamais). Ouvrez-le depuis PowerPoint : sa conversation y reviendra d'elle-même. Vous pouvez aussi continuer ici.
          </p>
        )}
        {url && (
          <div className="mt-1 flex flex-wrap gap-1.5">
            {canOpenDocument(url) ? (
              <button className="inline-flex items-center gap-1 rounded-md bg-white px-2 py-0.5 text-[11px] font-medium text-sky-800 shadow-sm hover:bg-sky-100 dark:bg-ink-900 dark:text-sky-200" onClick={() => openDocument(url)} title="S'ouvre dans le navigateur, qui propose ensuite « Ouvrir dans l'application de bureau »">
                <ExternalLink className="h-3 w-3" /> Rouvrir le document
              </button>
            ) : (
              <button
                className="inline-flex items-center gap-1 rounded-md bg-white px-2 py-0.5 text-[11px] font-medium text-sky-800 shadow-sm hover:bg-sky-100 dark:bg-ink-900 dark:text-sky-200"
                onClick={() => {
                  navigator.clipboard.writeText(url);
                  setCopied(true);
                  setTimeout(() => setCopied(false), 1500);
                }}
                title={url}
              >
                {copied ? <Check className="h-3 w-3" /> : <Copy className="h-3 w-3" />} Copier le chemin
              </button>
            )}
            {!canOpenDocument(url) && <span className="self-center text-[11px] text-sky-700 dark:text-sky-300">puis Fichier › Ouvrir dans PowerPoint</span>}
          </div>
        )}
      </div>
      <button className="icon-btn h-6 w-6" title="Continuer ici" onClick={dismissOrigin}>
        <X className="h-3 w-3" />
      </button>
    </div>
  );
}
