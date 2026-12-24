import { useMemo, useState } from 'react';
import { AlertTriangle, Check, Loader2, Paperclip, Plug, RotateCcw } from 'lucide-react';
import { useDataVersion } from '../data/session';
import { CAUSE_TEXT } from '../connectors/errors';
import { blocking, lastingErrors } from '../skills/needs';
import { needsOf, useStore } from '../state/store';

/** Demande d'ouverture du choix de fichier de la zone de saisie. */
export const ATTACH_EVENT = 'inexia-attach';

const BTN = 'inline-flex items-center gap-1.5 rounded-lg border border-ink-200 bg-white px-2.5 py-1.5 text-xs font-medium text-ink-700 hover:bg-ink-50 disabled:opacity-50 dark:border-ink-700 dark:bg-ink-900 dark:text-ink-200 dark:hover:bg-ink-800';

/** Données du Skill encore absentes : ce que cela change, et les choix de l'utilisateur avant la création. */
export default function NeedsCard() {
  const { skill, conversation, connectors, live, busy, send, goWithout, giveValues, loginConnector, recheckAccess } = useStore();
  const version = useDataVersion();
  const [values, setValues] = useState<Record<string, string>>({});
  const [connecting, setConnecting] = useState<string | null>(null);
  const [error, setError] = useState('');
  const def = skill?.def;
  const view = useMemo(() => {
    void version;
    const needs = needsOf(def, conversation.messages, connectors, live.connectorsOff);
    const start = conversation.messages.map((m) => m.role).lastIndexOf('user');
    return { open: blocking(needs, conversation.waived), failed: lastingErrors(conversation.messages.slice(start).flatMap((m) => m.tools ?? [])).filter((u) => u.connector !== 'donnees') };
  }, [def, conversation, connectors, live.connectorsOff, version]);
  if (!def) return null;

  const { open } = view;
  if (!open.length)
    return (
      <div className="mt-2 rounded-xl border border-ink-200 px-3 py-2.5 text-xs dark:border-ink-700">
        <p className="flex items-center gap-1.5 font-medium">
          <Check className="h-3.5 w-3.5 text-emerald-600" /> Toutes les données attendues sont là.
        </p>
        <button className="btn-primary mt-2 px-3 py-1.5 text-xs" disabled={busy} onClick={() => void goWithout([])}>
          Préparer le plan
        </button>
      </div>
    );

  const offline = [...new Map(open.flatMap((n) => (n.offline ? [[n.offline.id, n.offline] as const] : []))).values()];
  const fields = [...new Set(open.flatMap((n) => n.ask))];
  const filled = fields.filter((f) => values[f]?.trim());
  const absent = [...new Set(open.flatMap((n) => n.absent ?? []))];
  const reread = open.filter((n) => n.input.kind === 'connector' && !n.offline && !n.absent);
  const stop = open.filter((n) => n.input.missing === 'stop');
  const failed = [...new Set(view.failed.map((u) => `${u.connectorName}${u.title ? `, ${u.title}` : ''} : ${CAUSE_TEXT[u.cause ?? 'params']}`))];

  const connect = async (id: string) => {
    setError('');
    setConnecting(id);
    const e = await loginConnector(id);
    setConnecting(null);
    if (e) return setError(e);
    // Dernière connexion attendue : la lecture reprend sans autre clic
    if (offline.every((c) => c.id === id)) void send(`Connexion faite. Lis maintenant ${open.filter((n) => n.offline).map((n) => `« ${n.input.label} »`).join(', ')}.`);
  };

  return (
    <div className="mt-2 rounded-xl border border-amber-300 bg-amber-50/60 px-3 py-2.5 text-xs dark:border-amber-500/40 dark:bg-amber-500/10" role="group" aria-label="Données manquantes">
      <p className="flex items-center gap-1.5 font-semibold text-ink-900 dark:text-ink-50">
        <AlertTriangle className="h-3.5 w-3.5 shrink-0 text-amber-600" /> Avant le plan : {open.length > 1 ? `${open.length} données manquent` : 'une donnée manque'}
      </p>
      {[...new Set(open.flatMap((n) => (n.offline ? `Votre compte n'est pas connecté à ${n.offline.name}.` : n.absent ? `${n.input.kind === 'skill' ? `Le Skill « ${n.absent} »` : n.absent} n'est pas ouvert à votre compte. Demandez l'accès à l'administrateur d'InexIA.` : [])))].map((t) => (
        <p key={t} className="mt-1 text-amber-800 dark:text-amber-200">
          {t}
        </p>
      ))}
      <ul className="mt-1.5 space-y-1.5">
        {open.map((n) => (
          <li key={n.input.id}>
            <p className="font-medium text-ink-800 dark:text-ink-100">
              {n.input.label}
              {n.input.missing === 'stop' && <span className="font-normal text-brand-700 dark:text-brand-100"> (indispensable)</span>}
            </p>
            {n.input.hint && <p className="text-ink-500">{n.input.hint}</p>}
            {n.slides.length > 0 && (
              <p className="text-ink-500" title={n.slides.join('\n')}>
                Sans elle : {n.slides.length > 3 ? `${n.slides.length} diapositives concernées` : n.slides.map((t) => `« ${t} »`).join(', ')}
              </p>
            )}
          </li>
        ))}
      </ul>
      {failed.map((f) => (
        <p key={f} className="mt-1.5 text-amber-800 dark:text-amber-200">
          {f}
        </p>
      ))}
      {fields.length > 0 && (
        <details className="mt-2" open={fields.length <= 3 && !reread.length}>
          <summary className="cursor-pointer font-medium text-ink-700 dark:text-ink-200">Saisir les valeurs</summary>
          <div className="mt-1.5 space-y-1.5">
            {fields.map((f) => (
              <label key={f} className="flex items-center gap-2">
                <span className="min-w-0 flex-1">{f}</span>
                <input className="field w-28 py-1 text-xs" value={values[f] ?? ''} disabled={busy} onChange={(e) => setValues((v) => ({ ...v, [f]: e.target.value }))} />
              </label>
            ))}
            <button className={BTN} disabled={busy || !filled.length} onClick={() => void giveValues(filled.map((label) => ({ label, value: values[label] })))}>
              <Check className="h-3.5 w-3.5" /> Utiliser ces valeurs
            </button>
          </div>
        </details>
      )}
      {error && <p className="mt-1.5 text-brand-700 dark:text-brand-100">{error}</p>}
      <div className="mt-2.5 flex flex-wrap gap-1.5">
        {offline.map((c) => (
          <button key={c.id} className={BTN} disabled={busy || !!connecting} onClick={() => void connect(c.id)}>
            {connecting === c.id ? <Loader2 className="h-3.5 w-3.5 animate-spin" /> : <Plug className="h-3.5 w-3.5" />} Se connecter à {c.name}
          </button>
        ))}
        {absent.length > 0 && (
          <button className={BTN} disabled={busy} onClick={() => void recheckAccess()}>
            <RotateCcw className="h-3.5 w-3.5" /> Vérifier mes accès
          </button>
        )}
        {reread.length > 0 && (
          <button className={BTN} disabled={busy} onClick={() => void send(`Réessaie de lire : ${reread.map((n) => n.input.label).join(' ; ')}.`)}>
            <RotateCcw className="h-3.5 w-3.5" /> Réessayer
          </button>
        )}
        {open.some((n) => n.input.kind !== 'skill') && (
          <button className={BTN} disabled={busy} onClick={() => window.dispatchEvent(new Event(ATTACH_EVENT))}>
            <Paperclip className="h-3.5 w-3.5" /> Joindre un fichier
          </button>
        )}
        {!stop.length && (
          <button className="btn-primary px-3 py-1.5 text-xs" disabled={busy} onClick={() => void goWithout(open.map((n) => n.input.id))}>
            Continuer sans
          </button>
        )}
      </div>
    </div>
  );
}
