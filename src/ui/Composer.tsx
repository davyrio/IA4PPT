import { KeyboardEvent, useEffect, useRef, useState } from 'react';
import { ArrowUp, Square } from 'lucide-react';
import { useStore } from '../state/store';

export default function Composer({ draft, onDraftConsumed }: { draft?: string; onDraftConsumed?: () => void }) {
  const { send, stop, busy, settings, configured, setView } = useStore();
  const [text, setText] = useState('');
  const ref = useRef<HTMLTextAreaElement>(null);

  // Suggestion choisie dans l'écran d'accueil
  useEffect(() => {
    if (draft !== undefined) {
      setText(draft);
      onDraftConsumed?.();
      requestAnimationFrame(() => {
        ref.current?.focus();
        ref.current?.setSelectionRange(draft.length, draft.length);
      });
    }
  }, [draft, onDraftConsumed]);

  // Hauteur automatique (jusqu'à ~8 lignes)
  useEffect(() => {
    const el = ref.current;
    if (!el) return;
    el.style.height = 'auto';
    el.style.height = `${Math.min(el.scrollHeight, 180)}px`;
  }, [text]);

  const submit = () => {
    if (!text.trim() || busy) return;
    const t = text;
    setText('');
    send(t);
  };

  const onKey = (e: KeyboardEvent<HTMLTextAreaElement>) => {
    if (e.key === 'Enter' && !e.shiftKey && !e.nativeEvent.isComposing) {
      e.preventDefault();
      submit();
    }
  };

  return (
    <div className="shrink-0 px-3 pb-3 pt-1">
      <div className="rounded-2xl border border-ink-200 bg-white shadow-sm transition-shadow focus-within:border-ink-300 focus-within:shadow-md dark:border-ink-700 dark:bg-ink-900">
        <textarea
          ref={ref}
          value={text}
          onChange={(e) => setText(e.target.value)}
          onKeyDown={onKey}
          rows={1}
          placeholder="Décrivez la présentation à créer…"
          className="block w-full resize-none bg-transparent px-3.5 pt-3 text-sm leading-relaxed text-ink-900 placeholder:text-ink-400 focus:outline-none dark:text-ink-100"
        />
        <div className="flex items-center justify-between px-2 pb-2 pt-1">
          <button
            onClick={() => setView('settings')}
            className="max-w-[70%] truncate rounded-md px-1.5 py-1 text-[11px] text-ink-500 hover:bg-ink-100 dark:text-ink-400 dark:hover:bg-ink-800"
            title="Changer de modèle"
          >
            {configured ? settings.model : 'Configurer le modèle'}
          </button>
          {busy ? (
            <button onClick={stop} className="inline-flex h-8 w-8 items-center justify-center rounded-full bg-ink-900 text-white dark:bg-ink-100 dark:text-ink-900" title="Arrêter">
              <Square className="h-3 w-3 fill-current" />
            </button>
          ) : (
            <button
              onClick={submit}
              disabled={!text.trim()}
              className="inline-flex h-8 w-8 items-center justify-center rounded-full bg-brand-500 text-white transition-colors hover:bg-brand-600 disabled:bg-ink-200 disabled:text-ink-400 dark:disabled:bg-ink-800 dark:disabled:text-ink-600"
              title="Envoyer (Entrée)"
            >
              <ArrowUp className="h-4 w-4" />
            </button>
          )}
        </div>
      </div>
      <p className="mt-1.5 text-center text-[10px] text-ink-400">InexIA peut se tromper. Relisez les contenus avant diffusion.</p>
    </div>
  );
}
