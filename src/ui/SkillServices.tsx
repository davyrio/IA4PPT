import { useEffect, useRef, useState } from 'react';
import { AlertTriangle, Info, Loader2, LogIn, RefreshCw } from 'lucide-react';
import { WEB_NAME } from '../skills/services';
import { useStore } from '../state/store';

const names = (l: string[]) => (l.length > 1 ? `${l.slice(0, -1).join(', ')} et ${l[l.length - 1]}` : l[0]);
const changesText = (on: string[], off: string[]) => [on.length && `active ${names(on)}`, off.length && `désactive ${names(off)}`].filter(Boolean).join(' et ');

/** Sous le nom du Skill : ce que l'application active ou coupe pour lui, et ce qui ne peut pas l'être. */
export function SkillServices() {
  const { services, loginConnector, recheckAccess, busy } = useStore();
  const [pending, setPending] = useState<string | null>(null);
  const [error, setError] = useState('');
  const { on, off, gaps } = services;
  const act = async (id: string, f: () => Promise<string | null | void>) => {
    setPending(id);
    setError('');
    const e = await f();
    if (e && !/annulée/i.test(e)) setError(e);
    setPending(null);
  };
  const icon = (id: string, Icon: typeof LogIn) => (pending === id ? <Loader2 className="h-3 w-3 animate-spin" /> : <Icon className="h-3 w-3" />);
  const LINK = 'inline-flex items-center gap-1 font-medium underline underline-offset-2 disabled:opacity-50';
  return (
    <>
      {(on.length > 0 || off.length > 0) && (
        <p role="status" className="mt-1 flex items-start gap-1.5 text-ink-600 dark:text-ink-300">
          <Info className="mt-0.5 h-3 w-3 shrink-0 text-sky-600" />
          <span>Pour ce Skill, l'application {changesText(on, off)}. Vos réglages reviennent dès que vous ne l'utilisez plus.</span>
        </p>
      )}
      {gaps.map((g) => (
        <p key={g.id} className="mt-1 flex items-start gap-1.5 text-amber-800 dark:text-amber-200">
          <AlertTriangle className="mt-0.5 h-3 w-3 shrink-0" />
          {g.state === 'login' ? (
            <span>
              Ce Skill emploie {g.name}, mais votre compte n'y est pas connecté.{' '}
              <button className={LINK} disabled={!!pending || busy} onClick={() => void act(g.id, () => loginConnector(g.id))}>
                {icon(g.id, LogIn)} Se connecter
              </button>
            </span>
          ) : (
            <span>
              Ce Skill emploie {g.name}, qui n'est pas ouvert à votre compte. Demandez l'accès à l'administrateur d'InexIA.{' '}
              <button className={LINK} disabled={!!pending || busy} onClick={() => void act(g.id, recheckAccess)}>
                {icon(g.id, RefreshCw)} Vérifier à nouveau
              </button>
            </span>
          )}
        </p>
      ))}
      {error && <p className="mt-1 text-red-700 dark:text-red-300">{error}</p>}
    </>
  );
}

/** À la fin du Skill : dit que les réglages habituels sont de nouveau appliqués. */
export function ServicesRestored() {
  const { services, skill } = useStore();
  const last = useRef<{ on: string[]; off: string[] } | null>(null);
  const [text, setText] = useState('');
  const { on, off } = services;
  const active = !!skill;
  useEffect(() => {
    if (on.length || off.length) {
      last.current = { on, off };
      setText('');
    } else if (!active && last.current) {
      const was = last.current;
      last.current = null;
      const say = (l: string[], word: string) => l.map((n) => (n === WEB_NAME ? `recherche web ${word}e` : `${n} ${word}`));
      setText([...say(was.off, 'activé'), ...say(was.on, 'désactivé')].join(', '));
    }
  }, [on, off, active]);
  useEffect(() => {
    if (!text) return;
    const t = window.setTimeout(() => setText(''), 8000);
    return () => window.clearTimeout(t);
  }, [text]);
  if (!text) return null;
  return (
    <p role="status" className="mx-2 mt-2 flex items-start gap-1.5 rounded-xl bg-sky-50 px-2.5 py-1.5 text-[11.5px] text-sky-800 dark:bg-sky-500/10 dark:text-sky-200">
      <Info className="mt-0.5 h-3 w-3 shrink-0" /> <span>Vos réglages habituels sont rétablis : {text}.</span>
    </p>
  );
}
