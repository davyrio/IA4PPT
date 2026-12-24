import { Dispatch, SetStateAction, useEffect, useMemo, useRef, useState } from 'react';
import { AlertTriangle, ArrowUp, Check, FileText, Loader2, Paperclip, Sparkles, Square, Undo2, X } from 'lucide-react';
import type { SkillContent } from '../../skills/types';
import { findLeaks } from '../../skills/sensitive';
import type { Trial } from '../../skills/trial';
import { listConnectors, listSkills } from '../api';
import { assist, AssistConnector, AssistMessage, Example, readExample } from '../assist';
import { Card, Notice } from './kit';
import { useAdmin } from './hooks';
import type { SetDraft } from './SkillParts';

const newId = () => Math.random().toString(36).slice(2, 10);

/** Conversation qui prépare le Skill à partir d'une description et d'exemples. Rien n'est enregistré sans « Enregistrer ». */
export default function SkillAssistant({ draft, setDraft, trial, setTrial, onLeaks }: { draft: SkillContent; setDraft: SetDraft; trial: Trial; setTrial: Dispatch<SetStateAction<Trial>>; onLeaks: (v: { text: string; names: string[] }) => void }) {
  const { notify, fail } = useAdmin();
  const [messages, setMessages] = useState<AssistMessage[]>([]);
  const [examples, setExamples] = useState<Example[]>([]);
  const [names, setNames] = useState<string[]>([]);
  const [text, setText] = useState('');
  const [step, setStep] = useState<string | null>(null);
  const [since, setSince] = useState(0);
  const [reading, setReading] = useState(false);
  const draftName = useRef(draft.name);
  const app = draft.app;
  // Connecteurs actifs : l'IA sait lesquels proposer et prévoit leur absence
  const connectors = useRef<AssistConnector[]>([]);
  useEffect(() => {
    listConnectors()
      .then((r) => (connectors.current = r.connectors.filter((c) => c.enabled && (!c.apps || c.apps.includes(app))).map((c) => ({ id: c.id, name: c.name, description: c.description, tools: (c.allowedTools ?? []).slice(0, 60) }))))
      .catch(() => undefined);
  }, [app]);
  const skills = useRef<{ id: string; name: string; description: string }[]>([]);
  useEffect(() => {
    listSkills()
      .then((l) => (skills.current = l.filter((s) => s.enabled && s.app === app && s.name !== draftName.current).map(({ id, name, description }) => ({ id, name, description }))))
      .catch(() => undefined);
  }, [app]);
  const input = useRef<HTMLInputElement>(null);
  const end = useRef<HTMLDivElement>(null);
  const abort = useRef<AbortController | null>(null);

  useEffect(() => {
    if (messages.length) void end.current?.scrollIntoView({ block: 'nearest' });
  }, [messages, step]);
  useEffect(() => {
    if (!step) return;
    const t = setInterval(() => setSince((s) => s + 1), 1000);
    return () => clearInterval(t);
  }, [step]);
  // Appel arrêté si l'on quitte la page
  useEffect(() => () => abort.current?.abort(), []);

  const texts = useMemo(() => examples.map((e) => e.text).join('\n'), [examples]);
  const leaks = useMemo(() => (examples.length || names.length ? findLeaks(draft, texts, names) : []), [draft, texts, names, examples.length]);
  useEffect(() => onLeaks({ text: texts, names }), [texts, names, onLeaks]);

  const add = async (files: File[]) => {
    setReading(true);
    for (const f of files) {
      try {
        const e = await readExample(f);
        setExamples((l) => [...l.filter((x) => x.name !== e.name), e]);
        if (e.book) setTrial((t) => ({ ...t, book: e.book! }));
      } catch (err) {
        notify(err instanceof Error ? err.message : `« ${f.name} » illisible.`, 'error');
      }
    }
    setReading(false);
  };

  const send = async () => {
    const t = text.trim() || (examples.length && !messages.length ? 'Prépare un Skill à partir de ces exemples.' : '');
    if (!t || step) return;
    const history: AssistMessage[] = [...messages, { id: newId(), role: 'user', text: t }];
    setMessages(history);
    setText('');
    setSince(0);
    setStep('Réflexion sur le Skill');
    const c = new AbortController();
    abort.current = c;
    try {
      const r = await assist({ skill: draft, history, examples, given: trial.given, connectors: connectors.current, skills: skills.current, signal: c.signal, onStep: setStep });
      if (r.changed.length) setDraft(() => r.skill);
      setTrial((t) => ({ ...t, given: r.given }));
      setNames((l) => [...new Set([...l, ...r.names])]);
      setMessages((m) => [...m, { id: newId(), role: 'assistant', text: r.reply, ...(r.changed.length ? { changes: r.changed, checks: r.check.notes, before: draft } : {}) }]);
    } catch (e) {
      if (c.signal.aborted) setMessages((m) => [...m, { id: newId(), role: 'assistant', text: 'Arrêté : le Skill n\'a pas changé.', error: true }]);
      else setMessages((m) => [...m, { id: newId(), role: 'assistant', text: fail(e), error: true }]);
    } finally {
      abort.current = null;
      setStep(null);
    }
  };
  const undo = (m: AssistMessage) => {
    const before = m.before!;
    setDraft(() => before);
    setMessages((l) => l.map((x) => (x.id === m.id ? { ...x, before: undefined, changes: undefined, checks: ['Changements annulés.'] } : x)));
  };
  const last = [...messages].reverse().find((m) => m.before)?.id;

  return (
    <>
      <Card title="Exemples" description={`Un fichier source (Excel, CSV, PDF, Word) et ${draft.app === 'outlook' ? 'un mail type anonymisé' : 'la présentation attendue (PowerPoint)'}. Ils sont transmis à l'IA pour cette conversation, puis oubliés : rien n'est enregistré sur le serveur.`}
        actions={
          <button className="btn-secondary px-3 py-1.5 text-[13px]" disabled={reading} onClick={() => input.current?.click()}>
            {reading ? <Loader2 className="h-3.5 w-3.5 animate-spin" /> : <Paperclip className="h-3.5 w-3.5" />} Joindre
          </button>
        }
      >
        <input ref={input} type="file" multiple accept=".xlsx,.xlsm,.csv,.pdf,.docx,.pptx,.txt,.md,.png,.jpg,.jpeg" className="hidden" onChange={(e) => { void add([...(e.target.files ?? [])]); e.target.value = ''; }} />
        {!examples.length ? (
          <p className="text-[13px] text-ink-500">Aucun exemple. Vous pouvez aussi décrire seulement ce que le Skill doit produire.</p>
        ) : (
          <ul className="space-y-2">
            {examples.map((e) => (
              <li key={e.id} className="flex items-center gap-3 text-[13.5px]">
                <FileText className="h-4 w-4 shrink-0 text-ink-400" />
                <span className="min-w-0 flex-1 truncate">{e.name}</span>
                <select className="field w-48 py-1 text-[12.5px]" aria-label={`Rôle de ${e.name}`} value={e.role} onChange={(x) => setExamples((l) => l.map((y) => (y.id === e.id ? { ...y, role: x.target.value as Example['role'] } : y)))}>
                  <option value="source">Source de données</option>
                  <option value="cible">Présentation attendue</option>
                </select>
                <button className="rounded p-1 text-ink-400 hover:text-ink-800 dark:hover:text-ink-100" aria-label={`Retirer ${e.name}`} title="Retirer" onClick={() => setExamples((l) => l.filter((x) => x.id !== e.id))}>
                  <X className="h-4 w-4" />
                </button>
              </li>
            ))}
          </ul>
        )}
      </Card>
      {leaks.length > 0 && (
        <Notice tone="warning" title="Données d'exemple présentes dans le Skill">
          {leaks.slice(0, 6).map((l) => `${l.where} : ${l.text} (${l.why})`).join(' ; ')}
          {leaks.length > 6 ? `, et ${leaks.length - 6} autres.` : '.'} À retirer avant de publier.
        </Notice>
      )}
      <Card padded={false}>
        <div className="max-h-[52vh] min-h-40 space-y-4 overflow-y-auto px-5 py-5" aria-live="polite">
          {!messages.length && !step && (
            <div className="mx-auto max-w-md py-6 text-center">
              <Sparkles className="mx-auto h-5 w-5 text-brand-500" />
              <p className="mt-2 text-[14px] font-medium">{draft.app === 'outlook' ? 'Décrivez le travail sur les mails à automatiser' : 'Décrivez la présentation à automatiser'}</p>
              <p className="mt-1 text-[13px] text-ink-500">Pour qui, à partir de quelles données, avec quelles règles. L'IA prépare les consignes{draft.app === 'outlook' ? ' et les données attendues' : ', la trame et les calculs'} ; vous les ajustez ici ou dans les autres onglets.</p>
            </div>
          )}
          {messages.map((m) =>
            m.role === 'user' ? (
              <p key={m.id} className="ml-auto w-fit max-w-[80%] whitespace-pre-wrap rounded-2xl bg-ink-100 px-4 py-2.5 text-[13.5px] dark:bg-ink-800">
                {m.text}
              </p>
            ) : (
              <div key={m.id} className="max-w-[85%] text-[13.5px]">
                <p className={`whitespace-pre-wrap leading-relaxed ${m.error ? 'text-danger-700 dark:text-danger-100' : ''}`}>{m.text}</p>
                {(m.changes || m.checks) && (
                  <div className="mt-2 space-y-1 text-[12.5px] text-ink-500">
                    {m.changes && (
                      <p className="flex flex-wrap items-center gap-x-2">
                        <Check className="h-3.5 w-3.5 text-emerald-600" /> Mis à jour : {m.changes.join(', ')}
                        {m.id === last && !step && (
                          <button className="inline-flex items-center gap-1 underline underline-offset-2 hover:text-ink-900 dark:hover:text-white" onClick={() => undo(m)}>
                            <Undo2 className="h-3 w-3" /> Annuler
                          </button>
                        )}
                      </p>
                    )}
                    {m.checks?.map((c) => (
                      <p key={c} className={`flex items-start gap-2 ${/à corriger/.test(c) ? 'text-amber-700 dark:text-amber-400' : ''}`}>
                        {/à corriger/.test(c) ? <AlertTriangle className="mt-0.5 h-3.5 w-3.5 shrink-0" /> : <Check className="mt-0.5 h-3.5 w-3.5 shrink-0 text-emerald-600" />} {c}
                      </p>
                    ))}
                  </div>
                )}
              </div>
            )
          )}
          {step && (
            <p className="flex items-center gap-2 text-[13px] text-ink-500">
              <Loader2 className="h-3.5 w-3.5 animate-spin" /> {step}… <span className="tabular-nums text-ink-400">{since} s</span>
            </p>
          )}
          <div ref={end} />
        </div>
        <div className="flex items-end gap-2 border-t border-ink-100 p-3 dark:border-ink-800">
          <textarea
            className="field max-h-40 min-h-11 flex-1 resize-none"
            rows={2}
            aria-label="Message à l'assistant"
            placeholder="Point mensuel des coûts Azure pour le comité, à partir de l'export…"
            value={text}
            onChange={(e) => setText(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter' && !e.shiftKey) {
                e.preventDefault();
                void send();
              }
            }}
          />
          {step ? (
            <button className="btn-secondary h-10 w-10 shrink-0 p-0" onClick={() => abort.current?.abort()} title="Arrêter" aria-label="Arrêter">
              <Square className="mx-auto h-3.5 w-3.5" />
            </button>
          ) : (
            <button className="btn-primary h-10 w-10 shrink-0 p-0" disabled={reading || (!text.trim() && !(examples.length && !messages.length))} onClick={() => void send()} title="Envoyer" aria-label="Envoyer">
              <ArrowUp className="mx-auto h-4 w-4" />
            </button>
          )}
        </div>
      </Card>
    </>
  );
}
