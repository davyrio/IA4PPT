import { useEffect, useRef, useState } from 'react';
import { Check, ChevronDown, Loader2, Settings2 } from 'lucide-react';
import { useStore } from '../state/store';
import { LLMClient, LLMModel } from '../llm/client';

const cache = new Map<string, LLMModel[]>();

/** Choix rapide du modèle, depuis la zone de saisie (les réglages complets restent à part). */
export default function ModelPicker() {
  const { settings, configured, updateSettings, setView, busy } = useStore();
  const [open, setOpen] = useState(false);
  const [models, setModels] = useState<LLMModel[] | null>(() => cache.get(settings.endpoint) ?? null);
  const [error, setError] = useState<string | null>(null);
  const box = useRef<HTMLDivElement>(null);

  useEffect(() => {
    if (!open || models) return;
    LLMClient.listModels(settings.endpoint, settings.apiKey)
      .then((m) => {
        cache.set(settings.endpoint, m);
        setModels(m);
      })
      .catch((e) => setError(e instanceof Error ? e.message : String(e)));
  }, [open, models, settings.endpoint, settings.apiKey]);

  // Fermer au clic en dehors
  useEffect(() => {
    if (!open) return;
    const close = (e: MouseEvent) => !box.current?.contains(e.target as Node) && setOpen(false);
    document.addEventListener('mousedown', close);
    return () => document.removeEventListener('mousedown', close);
  }, [open]);

  if (!configured)
    return (
      <button onClick={() => setView('settings')} className="ml-auto truncate rounded-md px-1.5 py-1 text-[11px] text-ink-500 hover:bg-ink-100 dark:text-ink-400 dark:hover:bg-ink-800" title="Renseigner l'adresse du proxy et la clé">
        Configurer le modèle
      </button>
    );

  return (
    <div ref={box} className="relative ml-auto min-w-0 max-w-[45%]">
      <button
        onClick={() => setOpen(!open)}
        disabled={busy}
        aria-expanded={open}
        className="flex max-w-full items-center gap-0.5 rounded-md px-1.5 py-1 text-[11px] text-ink-500 hover:bg-ink-100 disabled:opacity-60 dark:text-ink-400 dark:hover:bg-ink-800"
        title="Changer de modèle"
      >
        <span className="truncate">{settings.model}</span>
        <ChevronDown className="h-3 w-3 shrink-0" />
      </button>
      {open && (
        <div className="absolute bottom-8 right-0 z-20 max-h-72 w-56 overflow-y-auto rounded-xl border border-ink-200 bg-white p-1 text-[12px] shadow-lg dark:border-ink-700 dark:bg-ink-900">
          {!models && !error && (
            <p className="flex items-center gap-2 px-2 py-1.5 text-ink-500">
              <Loader2 className="h-3 w-3 animate-spin" /> Chargement des modèles…
            </p>
          )}
          {error && <p className="px-2 py-1.5 text-brand-700">Liste indisponible : {error}</p>}
          {models?.map((m) => (
            <button
              key={m.id}
              className="flex w-full items-center gap-2 rounded-lg px-2 py-1.5 text-left text-ink-800 hover:bg-ink-100 dark:text-ink-100 dark:hover:bg-ink-800"
              onClick={() => {
                updateSettings({ ...settings, model: m.id });
                setOpen(false);
              }}
            >
              <span className="min-w-0 flex-1 truncate">{m.id}</span>
              {m.id === settings.model && <Check className="h-3.5 w-3.5 shrink-0 text-brand-500" />}
            </button>
          ))}
          <div className="mt-1 border-t border-ink-100 pt-1 dark:border-ink-800">
            <button
              className="flex w-full items-center gap-2 rounded-lg px-2 py-1.5 text-left text-[11px] text-ink-500 hover:bg-ink-100 dark:hover:bg-ink-800"
              onClick={() => {
                setOpen(false);
                setView('settings');
              }}
            >
              <Settings2 className="h-3 w-3" /> Réglages
            </button>
          </div>
        </div>
      )}
    </div>
  );
}
