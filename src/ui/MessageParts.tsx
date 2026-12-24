import { useState } from 'react';
import { Brain, Check, Copy } from 'lucide-react';

/** Morceaux de message communs aux applications. */

export function CopyButton({ text }: { text: string }) {
  const [done, setDone] = useState(false);
  return (
    <button
      className="icon-btn h-7 w-7"
      title="Copier"
      onClick={() => {
        navigator.clipboard.writeText(text);
        setDone(true);
        setTimeout(() => setDone(false), 1200);
      }}
    >
      {done ? <Check className="h-3.5 w-3.5" /> : <Copy className="h-3.5 w-3.5" />}
    </button>
  );
}

/** Réflexion du modèle en cours (résumé fourni par le modèle), en une ligne discrète. */
export function Thought({ text }: { text: string }) {
  return (
    <p className="mb-1.5 mt-1 flex items-start gap-1.5 text-[11px] italic text-ink-400" title={text}>
      <Brain className="mt-px h-3 w-3 shrink-0 animate-pulse not-italic" />
      <span className="line-clamp-2">{text}</span>
    </p>
  );
}

/** Réponse attendue, rien d'écrit encore. */
export function Waiting() {
  return (
    <div className="flex items-center gap-1 py-2" aria-label="Réponse en cours">
      {[0, 150, 300].map((d) => (
        <span key={d} className="h-1.5 w-1.5 animate-pulse rounded-full bg-ink-400" style={{ animationDelay: `${d}ms` }} />
      ))}
    </div>
  );
}
