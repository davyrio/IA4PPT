import { useMemo } from 'react';
import ReactMarkdown, { Components } from 'react-markdown';
import remarkGfm from 'remark-gfm';
import { useOutlook } from '../store';
import { longDate } from '../slots';

/**
 * Réponse mise en forme. « [m2] » devient un lien vers le mail. Les images sont remplacées par
 * leur nom : une adresse d'image suffirait à faire sortir le contenu d'un mail.
 */
export default function Markdown({ text, refs, onError }: { text: string; refs?: Record<string, string>; onError: (m: string) => void }) {
  const { mailOf, show } = useOutlook();
  const linked = useMemo(() => text.replace(/\[((?:m\d+)(?:\s*[,;]\s*m\d+)*)\]/g, (_, l: string) => l.split(/[,;]/).map((r) => `[${r.trim().slice(1)}](#${r.trim()})`).join(' ')), [text]);
  const components = useMemo<Components>(
    () => ({
      img: ({ alt }) => <span className="text-ink-400">[image non affichée{alt ? ` : ${alt}` : ''}]</span>,
      a: ({ href, children }) => {
        const ref = /^#(m\d+)$/.exec(href ?? '')?.[1];
        if (ref) {
          const mail = mailOf(ref);
          const id = mail?.id ?? refs?.[ref];
          if (!id) return <span className="text-ink-400">[{ref}]</span>;
          const about = mail?.at ? `${mail.from.name || mail.from.address}, ${longDate(mail.at)} : ${mail.subject}` : 'Ouvrir le mail cité';
          return (
            <button className="mx-0.5 inline-flex h-4 min-w-4 items-center justify-center rounded bg-brand-50 px-1 align-text-top text-[10px] font-semibold text-brand-700 hover:bg-brand-100 dark:bg-brand-500/20 dark:text-brand-200" title={about} aria-label={`Ouvrir le mail : ${about}`} onClick={() => show(id, mail?.webLink).catch((e) => onError(e.message))}>
              {children}
            </button>
          );
        }
        if (!/^(https?|mailto):/i.test(href ?? '')) return <>{children}</>;
        let host = '';
        try {
          host = new URL(href!).hostname;
        } catch {
          /* adresse illisible */
        }
        const said = String(children);
        return (
          <>
            <a href={href} title={href} target="_blank" rel="noopener noreferrer">
              {children}
            </a>
            {/* Le lien dit où il mène, même si son texte prétend autre chose */}
            {host && !said.includes(host) && <span className="text-[11px] text-ink-400"> ({host})</span>}
          </>
        );
      },
    }),
    [mailOf, refs, show, onError]
  );
  return (
    <ReactMarkdown remarkPlugins={[remarkGfm]} components={components}>
      {linked}
    </ReactMarkdown>
  );
}
