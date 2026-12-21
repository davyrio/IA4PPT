import { useState } from 'react';
import { ChevronDown, Globe } from 'lucide-react';
import { WebSource } from '../llm/client';

const domain = (url: string) => {
  try {
    return new URL(url).hostname.replace(/^www\./, '');
  } catch {
    return url;
  }
};

/** Liste repliable des sources web consultées. */
export default function Sources({ sources, label = 'Sources' }: { sources?: WebSource[]; label?: string }) {
  const [open, setOpen] = useState(false);
  if (!sources?.length) return null;
  return (
    <div className="mt-1.5 text-[11px]">
      <button className="inline-flex items-center gap-1 rounded-md px-1 py-0.5 text-ink-500 hover:bg-ink-100 dark:hover:bg-ink-800" onClick={() => setOpen(!open)}>
        <Globe className="h-3 w-3" /> {label} ({sources.length})
        <ChevronDown className={`h-3 w-3 transition-transform ${open ? 'rotate-180' : ''}`} />
      </button>
      {open && (
        <ul className="mt-1 space-y-0.5 pl-1">
          {sources.map((s) => (
            <li key={s.url} className="truncate">
              <a href={s.url} target="_blank" rel="noreferrer" className="text-ink-600 underline decoration-ink-300 underline-offset-2 hover:decoration-ink-600 dark:text-ink-300" title={s.url}>
                {s.title || domain(s.url)}
              </a>
              {s.title && <span className="text-ink-400"> · {domain(s.url)}</span>}
            </li>
          ))}
        </ul>
      )}
    </div>
  );
}
