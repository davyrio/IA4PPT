import { useState } from 'react';
import { AlertCircle, CheckCircle2, ChevronDown, ChevronRight, Loader2, RotateCcw, ShieldCheck, Type, X } from 'lucide-react';
import { Message } from '../state/conversation';
import { useStore } from '../state/store';
import type { LayoutKind } from '../edit/layout';
import { formatDollars } from '../llm/usage';
import { CheckIssue, ISSUE_INFO, ISSUE_ORDER, IssueKind, FIXABLE } from '../edit/check';

/**
 * Résultat de la vérification de conformité : vert si rien à revoir, orange sinon (tout ce qui est
 * signalé est corrigeable par l'utilisateur, avec la marche à suivre).
 */
export default function CheckCard({ message }: { message: Message }) {
  const { goToSlide, fixCheckFonts, checkDeck, fixLayout, removeCheck, busy } = useStore();
  const [open, setOpen] = useState<IssueKind | null>(null);
  const r = message.check;

  if (message.status === 'streaming')
    return (
      <div className="flex items-center gap-2 rounded-xl border border-ink-200 px-3 py-2.5 text-xs text-ink-600 dark:border-ink-700 dark:text-ink-300">
        <Loader2 className="h-3.5 w-3.5 animate-spin text-brand-500" /> {message.content || 'Vérification de la présentation…'}
      </div>
    );
  if (message.status === 'error' || !r)
    return (
      <div className="flex items-start gap-2 rounded-xl border border-danger-100 bg-danger-50 px-3 py-2 text-xs text-danger-700 dark:border-danger-700/40 dark:bg-danger-700/10 dark:text-danger-100">
        <AlertCircle className="mt-0.5 h-3.5 w-3.5 shrink-0" /> <span className="min-w-0 flex-1">Vérification impossible : {message.error ?? 'erreur inconnue'}</span>
        <button className="icon-btn h-6 w-6" title="Fermer" onClick={() => removeCheck(message.id)}>
          <X className="h-3 w-3" />
        </button>
      </div>
    );

  const groups = ISSUE_ORDER.map((k) => ({ kind: k, items: r.issues.filter((i) => i.kind === k) })).filter((g) => g.items.length);
  const slidesWith = new Set(r.issues.map((i) => i.slideId)).size;
  const ok = !r.issues.length;

  return (
    <div className="rounded-xl border border-ink-200 text-xs dark:border-ink-700">
      <div className="flex items-start gap-2 px-3 py-2.5">
        {ok ? <CheckCircle2 className="mt-0.5 h-4 w-4 shrink-0 text-emerald-600" /> : <ShieldCheck className="mt-0.5 h-4 w-4 shrink-0 text-amber-500" />}
        <div className="flex-1">
          <p className="font-medium text-ink-900 dark:text-ink-50">{ok ? (r.ai?.failed || r.ai?.stopped ? 'Rien à revoir dans ce qui a été contrôlé' : r.ai ? 'Rien à revoir' : 'Présentation conforme à la charte') : `${r.issues.length} point${r.issues.length > 1 ? 's' : ''} à revoir sur ${slidesWith} diapositive${slidesWith > 1 ? 's' : ''}`}</p>
          <p className="text-[11px] text-ink-500">
            {r.slides} diapositives vérifiées{r.ai ? `, ${r.ai.read} relues par l'IA` : ''} · {new Date(r.at).toLocaleTimeString('fr-FR', { hour: '2-digit', minute: '2-digit' })}
            {!!r.ai?.cost && ` · ${formatDollars(r.ai.cost)}`}
          </p>
          {r.ai?.stopped && <p className="text-[11px] text-amber-700 dark:text-amber-300">Relecture arrêtée avant la fin.</p>}
          {!!r.ai?.failed && (
            <p className="text-[11px] text-amber-700 dark:text-amber-300" title={r.ai.error}>
              {r.ai.read ? `${r.ai.failed} diapositive${r.ai.failed > 1 ? 's' : ''} non relue${r.ai.failed > 1 ? 's' : ''} par l'IA` : "L'IA n'a pas répondu ; contrôles sans IA seulement"} : {r.ai.error}
            </p>
          )}
        </div>
        <button className="icon-btn h-7 w-7" title="Relire à nouveau (les diapositives inchangées ne sont pas renvoyées à l'IA)" onClick={() => checkDeck(r.only)} disabled={busy}>
          <RotateCcw className="h-3.5 w-3.5" />
        </button>
        <button className="icon-btn h-7 w-7" title="Fermer" onClick={() => removeCheck(message.id)}>
          <X className="h-3.5 w-3.5" />
        </button>
      </div>
      {groups.map((g) => {
        const info = ISSUE_INFO[g.kind];
        const expanded = open === g.kind;
        return (
          <div key={g.kind} className="border-t border-ink-100 dark:border-ink-800">
            <button className="flex w-full items-center gap-1.5 px-3 py-1.5 text-left hover:bg-ink-50 dark:hover:bg-ink-900" onClick={() => setOpen(expanded ? null : g.kind)} aria-expanded={expanded}>
              {expanded ? <ChevronDown className="h-3 w-3 text-ink-400" /> : <ChevronRight className="h-3 w-3 text-ink-400" />}
              <span className="font-medium text-ink-800 dark:text-ink-100">{info.label}</span>
              <span className="ml-auto rounded-full bg-amber-50 px-1.5 text-[10.5px] text-amber-700 dark:bg-amber-500/10 dark:text-amber-300">{g.items.length}</span>
            </button>
            {expanded && (
              <div className="space-y-1 px-3 pb-2">
                <p className="text-[11px] text-ink-500">{info.hint}</p>
                {g.kind === 'font' && (
                  <button className="inline-flex items-center gap-1 rounded-md border border-ink-200 px-2 py-0.5 text-[11px] text-ink-700 hover:bg-ink-50 disabled:opacity-50 dark:border-ink-700 dark:text-ink-200 dark:hover:bg-ink-800" onClick={() => fixCheckFonts(message.id)} disabled={busy}>
                    <Type className="h-3 w-3" /> Appliquer la police de la charte ({r.fonts.body})
                  </button>
                )}
                <ul className="space-y-0.5">
                  {bySlide(g.items).map(([slideId, items]) => (
                    <li key={slideId} className="text-[11.5px] text-ink-700 dark:text-ink-200">
                      <button className="underline decoration-ink-300 underline-offset-2 hover:decoration-ink-700" onClick={() => goToSlide(slideId)} title="Afficher la diapositive">
                        Diapositive {items[0].index}
                      </button>
                      <span className="text-ink-500"> : {items.map((i) => (i.hint ? `${i.detail}. Conseil : ${i.hint}` : i.detail)).join(' ; ')}</span>
                      {FIXABLE.includes(g.kind) && (
                        <button
                          className="ml-1.5 font-medium text-sky-700 underline underline-offset-2 disabled:opacity-50 dark:text-sky-300"
                          disabled={busy}
                          onClick={async () => {
                            await goToSlide(slideId);
                            // Tous les défauts de la diapositive ensemble, pas seulement ceux de cette rubrique
                            await fixLayout(slideId, r.issues.filter((i) => i.slideId === slideId && FIXABLE.includes(i.kind)).map((i) => ({ kind: i.kind as LayoutKind, detail: i.detail, hint: i.hint, shapeIds: i.shapeIds ?? [] })), message.id);
                          }}
                          title="Corriger la mise en page de cette diapositive (annulable)"
                        >
                          Corriger
                        </button>
                      )}
                    </li>
                  ))}
                </ul>
              </div>
            )}
          </div>
        );
      })}
    </div>
  );
}

function bySlide(items: CheckIssue[]): [string, CheckIssue[]][] {
  const m = new Map<string, CheckIssue[]>();
  for (const i of items) m.set(i.slideId, [...(m.get(i.slideId) ?? []), i]);
  return [...m.entries()];
}
