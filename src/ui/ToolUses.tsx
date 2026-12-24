import { useState } from 'react';
import { AlertCircle, ChevronDown, Loader2, Plug } from 'lucide-react';
import type { ToolUse } from '../connectors/tools';
import { CAUSE_TEXT } from '../connectors/errors';
import { lastingErrors } from '../skills/needs';

const argText = (a: Record<string, unknown>) =>
  Object.entries(a)
    .map(([k, v]) => `${k} : ${typeof v === 'string' ? v : JSON.stringify(v)}`)
    .join(' · ');

/** Outils des connecteurs consultés pour une réponse : en cours, puis liste repliable. */
export default function ToolUses({ uses, streaming }: { uses?: ToolUse[]; streaming: boolean }) {
  const [open, setOpen] = useState(false);
  if (!uses?.length) return null;
  const running = uses.find((u) => u.status === 'running');
  if (streaming && running)
    return (
      <p className="mb-1 inline-flex max-w-full items-center gap-1.5 text-[11px] text-emerald-700 dark:text-emerald-300">
        <Loader2 className="h-3 w-3 shrink-0 animate-spin" />
        <span className="truncate">
          {running.connectorName} : {running.title || running.tool}…
        </span>
      </p>
    );
  const names = [...new Set(uses.map((u) => u.connectorName))].join(', ');
  // Échec rattrapé ensuite (paramètre corrigé, nouvel essai) : signalé sans alarmer
  const lasting = new Set(lastingErrors(uses));
  const errors = lasting.size;
  const fixed = uses.filter((u) => u.status === 'error').length - errors;
  return (
    <div className="mt-1.5 text-[11px]">
      <button className="inline-flex items-center gap-1 rounded-md px-1 py-0.5 text-ink-500 hover:bg-ink-100 dark:hover:bg-ink-800" onClick={() => setOpen(!open)}>
        <Plug className="h-3 w-3" /> {names} : {uses.length} consultation{uses.length > 1 ? 's' : ''}
        {errors > 0 && <span className="text-danger-600"> · {errors} sans réponse</span>}
        {fixed > 0 && <span> · {fixed} reprise{fixed > 1 ? 's' : ''} après correction</span>}
        <ChevronDown className={`h-3 w-3 transition-transform ${open ? 'rotate-180' : ''}`} />
      </button>
      {open && (
        <ul className="mt-1 space-y-1 pl-1">
          {uses.map((u) => (
            <li key={u.id} className="text-ink-600 dark:text-ink-300">
              <span className="inline-flex items-center gap-1">
                {u.status === 'error' && <AlertCircle className={`h-3 w-3 ${lasting.has(u) ? 'text-danger-600' : 'text-ink-400'}`} />}
                <span className="font-medium">{u.title || u.tool}</span>
                {u.ms !== undefined && <span className="text-ink-400">· {u.ms < 1000 ? `${u.ms} ms` : `${(u.ms / 1000).toFixed(1)} s`}</span>}
                {u.truncated && <span className="text-ink-400">· tronqué</span>}
              </span>
              {Object.keys(u.args).length > 0 && <span className="block truncate text-ink-400" title={argText(u.args)}>{argText(u.args)}</span>}
              {u.error && (
                <span className={`block truncate ${lasting.has(u) ? 'text-danger-600' : 'text-ink-400'}`} title={u.error}>
                  {u.cause ? `${CAUSE_TEXT[u.cause]}${lasting.has(u) ? '' : ', corrigé ensuite'}` : u.error}
                </span>
              )}
            </li>
          ))}
        </ul>
      )}
    </div>
  );
}
