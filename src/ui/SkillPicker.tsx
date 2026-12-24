import { AlertTriangle, BookOpenCheck, Check, Circle, Loader2, Paperclip, X } from 'lucide-react';
import { needsOf, useStore } from '../state/store';
import { useDataVersion } from '../data/session';
import { matchInputs } from '../skills/client';
import type { SkillSummary } from '../skills/types';
import FiguresPanel from './FiguresPanel';

export function SkillList({ list, empty, active, onPick }: { list: SkillSummary[]; empty: string; active?: number; onPick: (s: SkillSummary) => void }) {
  if (!list.length) return <p className="px-2 py-1.5 text-[12px] text-ink-500">{empty}</p>;
  return (
    <ul role="listbox" aria-label="Skills">
      {list.map((s, i) => (
        <li key={s.id} role="option" aria-selected={i === active}>
          <button
            ref={i === active ? (el) => el?.scrollIntoView({ block: 'nearest' }) : undefined}
            className={`flex w-full items-start gap-2 rounded-lg px-2 py-1.5 text-left ${i === active ? 'bg-ink-100 dark:bg-ink-800' : 'hover:bg-ink-50 dark:hover:bg-ink-800/60'}`}
            onMouseDown={(e) => {
              e.preventDefault();
              onPick(s);
            }}
          >
            <BookOpenCheck className="mt-0.5 h-3.5 w-3.5 shrink-0 text-brand-500" />
            <span className="min-w-0 flex-1">
              <span className="block truncate text-[12.5px] text-ink-800 dark:text-ink-100">
                {s.name}
                {!s.enabled && <span className="ml-1.5 rounded bg-amber-100 px-1 text-[10px] text-amber-800 dark:bg-amber-500/20 dark:text-amber-200">Brouillon</span>}
              </span>
              {s.description && <span className="line-clamp-2 block text-[10.5px] leading-snug text-ink-500">{s.description}</span>}
            </span>
          </button>
        </li>
      ))}
    </ul>
  );
}

/** Skill de la conversation, au-dessus de la zone de saisie : ce qu'il attend et ce qui est déjà fourni. */
export function SkillChip({ files, onAttach }: { files: string[]; onAttach: () => void }) {
  const { skill, pickSkill, connectors, settings, conversation, busy } = useStore();
  useDataVersion();
  if (!skill) return null;
  const { ref, def, error } = skill;
  const sent = conversation.messages.flatMap((m) => m.attachments?.map((a) => a.name) ?? []);
  const inputs = def ? matchInputs(def.inputs, [...sent, ...files]) : [];
  const there = new Set(needsOf(def, conversation.messages, connectors, settings.connectorsOff).filter((n) => n.ok && (n.input.kind === 'connector' || n.input.check)).map((n) => n.input.id));
  const started = conversation.messages.some((m) => m.plan);
  const offline = (def?.connectors ?? [])
    .map((id) => connectors?.find((c) => c.id === id))
    .filter((c) => !!c && (!c.connected || settings.connectorsOff.includes(c.id)));
  return (
    <div className="mx-2 mt-2 rounded-xl bg-brand-50 px-2.5 py-1.5 text-[11.5px] dark:bg-brand-700/15">
      <div className="flex items-center gap-1.5">
        {!def && !error ? <Loader2 className="h-3.5 w-3.5 shrink-0 animate-spin text-brand-500" /> : <BookOpenCheck className="h-3.5 w-3.5 shrink-0 text-brand-500" />}
        <span className="min-w-0 flex-1 truncate font-medium text-ink-800 dark:text-ink-100" title={def?.description}>
          {def?.name ?? ref.name}
        </span>
        {ref.code && <span className="shrink-0 rounded bg-amber-100 px-1 text-[10px] text-amber-800 dark:bg-amber-500/20 dark:text-amber-200">Brouillon</span>}
        <button className="shrink-0 rounded p-0.5 text-ink-400 hover:text-ink-700 disabled:opacity-40 dark:hover:text-ink-100" onClick={() => pickSkill(null)} disabled={busy} title="Ne plus utiliser ce Skill" aria-label="Ne plus utiliser ce Skill">
          <X className="h-3.5 w-3.5" />
        </button>
      </div>
      {error && !def && <p className="mt-0.5 text-red-700 dark:text-red-300">{error} La conversation continue sans ses consignes.</p>}
      {!started && inputs.length > 0 && (
        <ul className="mt-1 space-y-0.5">
          {inputs.map(({ input, file }) => (
            <li key={input.id} className="flex items-start gap-1.5 text-ink-600 dark:text-ink-300">
              {input.kind === 'file' || there.has(input.id) ? (
                file || there.has(input.id) ? (
                  <Check className="mt-0.5 h-3 w-3 shrink-0 text-emerald-600" />
                ) : (
                  <Paperclip className="mt-0.5 h-3 w-3 shrink-0 text-ink-400" />
                )
              ) : (
                <Circle className="mt-1 h-2 w-2 shrink-0 text-ink-400" />
              )}
              <span className="min-w-0">
                {input.kind === 'file' && !file ? (
                  <button className="text-left underline decoration-ink-300 underline-offset-2 hover:text-ink-900 dark:hover:text-white" onClick={onAttach}>
                    {input.label}
                  </button>
                ) : (
                  input.label
                )}
                {input.missing === 'skip' && !there.has(input.id) && <span className="text-ink-400"> (facultatif)</span>}
                {file ? <span className="text-ink-400"> : {file}</span> : input.hint && !there.has(input.id) && <span className="text-ink-400">, {input.hint}</span>}
              </span>
            </li>
          ))}
        </ul>
      )}
      {def && <FiguresPanel def={def} />}
      {offline.map((c) => (
        <p key={c!.id} className="mt-1 flex items-start gap-1.5 text-amber-800 dark:text-amber-200">
          <AlertTriangle className="mt-0.5 h-3 w-3 shrink-0" /> {c!.connected ? `Le connecteur ${c!.name} est désactivé` : `Connectez-vous à ${c!.name}`} dans « + », Connecteurs.
        </p>
      ))}
    </div>
  );
}
