import { ReactNode, useCallback, useMemo, useState } from 'react';
import { ToastCtx } from './hooks';
import type { Toast, Tone } from './hooks';
import { AlertCircle, AlertTriangle, CheckCircle2, Info, Loader2, X } from 'lucide-react';
import { AdminError } from '../api';
import { AppId, APPS } from '../../apps/app';

/**
 * Composants de l'application d'administration : page, cartes, badges, interrupteurs,
 * notifications. Tailwind uniquement, mêmes couleurs que le volet (ink, brand).
 */

// ——— Notifications ———

export function AdminProvider({ onExpired, children }: { onExpired: () => void; children: ReactNode }) {
  const [toasts, setToasts] = useState<Toast[]>([]);
  const notify = useCallback((text: string, tone: Tone = 'success') => {
    const id = Date.now() + Math.random();
    setToasts((t) => [...t.slice(-3), { id, tone, text }]);
    setTimeout(() => setToasts((t) => t.filter((x) => x.id !== id)), tone === 'error' ? 7000 : 3500);
  }, []);
  const fail = useCallback(
    (e: unknown) => {
      if (e instanceof AdminError && e.status === 401 && !e.needsLogin) onExpired();
      return e instanceof Error ? e.message : String(e);
    },
    [onExpired]
  );
  const value = useMemo(() => ({ notify, fail }), [notify, fail]);
  return (
    <ToastCtx.Provider value={value}>
      {children}
      <div className="pointer-events-none fixed bottom-5 right-5 z-50 flex w-80 flex-col gap-2" aria-live="polite">
        {toasts.map((t) => (
          <div key={t.id} className="pointer-events-auto flex animate-fadein items-start gap-2.5 rounded-xl border border-ink-200 bg-white px-3.5 py-3 text-[13px] shadow-lg dark:border-ink-700 dark:bg-ink-900">
            {t.tone === 'success' ? <CheckCircle2 className="mt-0.5 h-4 w-4 shrink-0 text-emerald-600" /> : t.tone === 'error' ? <AlertCircle className="mt-0.5 h-4 w-4 shrink-0 text-danger-600" /> : <Info className="mt-0.5 h-4 w-4 shrink-0 text-sky-600" />}
            <span className="flex-1 text-ink-800 dark:text-ink-100">{t.text}</span>
            <button className="text-ink-400 hover:text-ink-700" onClick={() => setToasts((x) => x.filter((y) => y.id !== t.id))} aria-label="Fermer">
              <X className="h-3.5 w-3.5" />
            </button>
          </div>
        ))}
      </div>
    </ToastCtx.Provider>
  );
}

// ——— Mise en page ———

export function Page({ title, description, actions, back, children }: { title: string; description?: ReactNode; actions?: ReactNode; back?: ReactNode; children: ReactNode }) {
  return (
    <div className="mx-auto w-full max-w-6xl px-8 pb-16 pt-7">
      {back && <div className="mb-3">{back}</div>}
      <div className="mb-6 flex flex-wrap items-end gap-4">
        <div className="min-w-0 flex-1">
          <h1 className="text-[22px] font-semibold tracking-tight text-ink-900 dark:text-ink-50">{title}</h1>
          {description && <p className="mt-1 max-w-3xl text-[13.5px] text-ink-500">{description}</p>}
        </div>
        {actions && <div className="flex items-center gap-2">{actions}</div>}
      </div>
      <div className="space-y-6">{children}</div>
    </div>
  );
}

export function Card({ title, description, actions, footer, children, className = '', padded = true }: { title?: ReactNode; description?: ReactNode; actions?: ReactNode; footer?: ReactNode; children?: ReactNode; className?: string; padded?: boolean }) {
  return (
    <section className={`rounded-2xl border border-ink-200/80 bg-white shadow-[0_1px_2px_rgba(0,0,0,0.04)] dark:border-ink-800 dark:bg-ink-900 ${className}`}>
      {(title || actions) && (
        <header className="flex items-start gap-3 border-b border-ink-100 px-5 py-4 dark:border-ink-800">
          <div className="min-w-0 flex-1">
            {title && <h2 className="text-[15px] font-semibold text-ink-900 dark:text-ink-50">{title}</h2>}
            {description && <p className="mt-0.5 text-[12.5px] text-ink-500">{description}</p>}
          </div>
          {actions && <div className="flex shrink-0 items-center gap-2">{actions}</div>}
        </header>
      )}
      {children !== undefined && <div className={padded ? 'px-5 py-4' : ''}>{children}</div>}
      {footer && <footer className="flex items-center gap-2 rounded-b-2xl border-t border-ink-100 bg-ink-50/60 px-5 py-3 dark:border-ink-800 dark:bg-ink-950/40">{footer}</footer>}
    </section>
  );
}

const TONES = {
  neutral: 'bg-ink-100 text-ink-700 ring-ink-200 dark:bg-ink-800 dark:text-ink-200 dark:ring-ink-700',
  success: 'bg-emerald-50 text-emerald-700 ring-emerald-200 dark:bg-emerald-900/30 dark:text-emerald-300 dark:ring-emerald-800',
  warning: 'bg-amber-50 text-amber-800 ring-amber-200 dark:bg-amber-900/30 dark:text-amber-300 dark:ring-amber-800',
  danger: 'bg-danger-50 text-danger-700 ring-danger-100 dark:bg-danger-700/20 dark:text-danger-100 dark:ring-danger-700/40',
  info: 'bg-sky-50 text-sky-700 ring-sky-200 dark:bg-sky-900/30 dark:text-sky-300 dark:ring-sky-800',
} as const;
export type BadgeTone = keyof typeof TONES;

export function Badge({ tone = 'neutral', dot, children, title }: { tone?: BadgeTone; dot?: boolean; children: ReactNode; title?: string }) {
  return (
    <span title={title} className={`inline-flex items-center gap-1.5 whitespace-nowrap rounded-full px-2 py-0.5 text-[11.5px] font-medium ring-1 ring-inset ${TONES[tone]}`}>
      {dot && <span className="h-1.5 w-1.5 rounded-full bg-current" />}
      {children}
    </span>
  );
}

/** Application concernée : rouge PowerPoint, bleu Outlook. */
const APP_TONES: Record<AppId, string> = {
  powerpoint: 'bg-[#FEF2F1] text-[#B42E26] ring-[#FDE3E1] dark:bg-[#B42E26]/20 dark:text-[#FDE3E1] dark:ring-[#B42E26]/40',
  outlook: 'bg-[#EBF3FC] text-[#0F548C] ring-[#CFE4FA] dark:bg-[#0F548C]/30 dark:text-[#CFE4FA] dark:ring-[#0F548C]/60',
};
export function AppBadge({ app }: { app: AppId }) {
  return <span className={`inline-flex items-center whitespace-nowrap rounded-full px-2 py-0.5 text-[11.5px] font-medium ring-1 ring-inset ${APP_TONES[app]}`}>{APPS[app].name}</span>;
}

export function Switch({ checked, onChange, disabled, label }: { checked: boolean; onChange: (v: boolean) => void; disabled?: boolean; label: string }) {
  return (
    <button
      type="button"
      role="switch"
      aria-checked={checked}
      aria-label={label}
      disabled={disabled}
      onClick={() => onChange(!checked)}
      className={`relative inline-flex h-5 w-9 shrink-0 items-center rounded-full transition-colors disabled:opacity-40 ${checked ? 'bg-emerald-600' : 'bg-ink-300 dark:bg-ink-700'}`}
    >
      <span className={`inline-block h-4 w-4 rounded-full bg-white shadow transition-transform ${checked ? 'translate-x-[18px]' : 'translate-x-0.5'}`} />
    </button>
  );
}

export function Spinner({ label }: { label?: string }) {
  return (
    <span className="inline-flex items-center gap-2 text-[13px] text-ink-500">
      <Loader2 className="h-4 w-4 animate-spin" /> {label}
    </span>
  );
}

export function Loading({ label = 'Chargement…' }: { label?: string }) {
  return (
    <div className="flex justify-center py-16">
      <Spinner label={label} />
    </div>
  );
}

export function Empty({ icon, title, children, action }: { icon?: ReactNode; title: string; children?: ReactNode; action?: ReactNode }) {
  return (
    <div className="flex flex-col items-center px-6 py-12 text-center">
      {icon && <div className="mb-3 flex h-11 w-11 items-center justify-center rounded-xl bg-ink-100 text-ink-500 dark:bg-ink-800">{icon}</div>}
      <p className="text-[14px] font-medium text-ink-800 dark:text-ink-100">{title}</p>
      {children && <p className="mt-1 max-w-md text-[13px] text-ink-500">{children}</p>}
      {action && <div className="mt-4">{action}</div>}
    </div>
  );
}

export function Notice({ tone = 'info', title, children, action }: { tone?: 'info' | 'warning' | 'danger'; title?: ReactNode; children?: ReactNode; action?: ReactNode }) {
  const Icon = tone === 'info' ? Info : tone === 'warning' ? AlertTriangle : AlertCircle;
  const cls = tone === 'info' ? 'border-sky-200 bg-sky-50 text-sky-900 dark:border-sky-800 dark:bg-sky-900/20 dark:text-sky-100' : tone === 'warning' ? 'border-amber-200 bg-amber-50 text-amber-900 dark:border-amber-800 dark:bg-amber-900/20 dark:text-amber-100' : 'border-danger-100 bg-danger-50 text-danger-700 dark:border-danger-700/40 dark:bg-danger-700/10 dark:text-danger-100';
  return (
    <div className={`flex items-start gap-3 rounded-xl border px-4 py-3 text-[13px] ${cls}`}>
      <Icon className="mt-0.5 h-4 w-4 shrink-0" />
      <div className="min-w-0 flex-1">
        {title && <p className="font-medium">{title}</p>}
        {children && <div className={title ? 'mt-0.5 opacity-90' : ''}>{children}</div>}
      </div>
      {action && <div className="shrink-0">{action}</div>}
    </div>
  );
}

export function Field({ label, hint, children }: { label: string; hint?: ReactNode; children: ReactNode }) {
  return (
    <label className="block">
      <span className="mb-1 block text-[12.5px] font-medium text-ink-700 dark:text-ink-200">{label}</span>
      {children}
      {hint && <span className="mt-1 block text-[12px] text-ink-500">{hint}</span>}
    </label>
  );
}

/** Ligne « libellé : valeur » des fiches. */
export function Row({ label, children }: { label: string; children: ReactNode }) {
  return (
    <div className="grid grid-cols-[minmax(6rem,38%)_1fr] gap-3 py-2 text-[13px]">
      <dt className="text-ink-500">{label}</dt>
      <dd className="min-w-0 break-words text-ink-900 dark:text-ink-100">{children}</dd>
    </div>
  );
}

