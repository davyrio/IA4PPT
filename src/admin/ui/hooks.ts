import { createContext, useContext, useEffect, useState } from 'react';

/** Navigation, contexte des notifications et formats de l'application d'administration. */

// ——— Navigation (adresse #admin/<page>/<détail>) ———

export function useAdminRoute(): string[] {
  const read = () =>
    location.hash
      .replace(/^#admin\/?/i, '')
      .split('/')
      .filter(Boolean)
      .map(decodeURIComponent);
  const [route, setRoute] = useState(read);
  useEffect(() => {
    const on = () => setRoute(read());
    window.addEventListener('hashchange', on);
    return () => window.removeEventListener('hashchange', on);
  }, []);
  return route;
}

export const go = (...parts: string[]) => {
  location.hash = ['#admin', ...parts.map(encodeURIComponent)].join('/');
};

export type Tone = 'success' | 'error' | 'info';
export interface Toast {
  id: number;
  tone: Tone;
  text: string;
}

export interface Ctx {
  notify: (text: string, tone?: Tone) => void;
  /** Message d'une erreur ; session admin expirée : retour à l'écran de connexion */
  fail: (e: unknown) => string;
}
export const ToastCtx = createContext<Ctx | null>(null);

export function useAdmin(): Ctx {
  const c = useContext(ToastCtx);
  if (!c) throw new Error('useAdmin hors de AdminProvider');
  return c;
}

export const when = (iso?: string) => (iso ? new Date(iso).toLocaleString('fr-FR', { dateStyle: 'medium', timeStyle: 'short' }) : '—');
