import { useState } from 'react';
import { Loader2, LogIn, RefreshCw } from 'lucide-react';
import { useOutlook } from '../store';

/** Connexion au compte Microsoft : rien n'est lu dans la boîte avant elle. */
export default function ConnectBanner() {
  const { account, connect, refreshAccount } = useOutlook();
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState('');
  if (account === undefined || account?.connected) return null;
  const run = async (f: () => Promise<void>) => {
    setBusy(true);
    setError('');
    await f().catch((e) => setError(e instanceof Error ? e.message : String(e)));
    setBusy(false);
  };
  const box = 'mx-3 mt-3 rounded-xl border border-brand-200 bg-brand-50 px-3 py-2.5 text-xs dark:border-brand-700/50 dark:bg-brand-500/10';
  if (account === null)
    return (
      <div className={box} role="alert">
        <p>Le serveur InexIA ne répond pas.</p>
        <button className="btn-secondary mt-2 px-3 py-1.5 text-xs" disabled={busy} onClick={() => void run(refreshAccount)}>
          <RefreshCw className="h-3.5 w-3.5" /> Réessayer
        </button>
      </div>
    );
  if (!account.ready) return <p className={box}>La connexion Microsoft n'est pas encore configurée. Demandez à l'administrateur d'InexIA de la renseigner.</p>;
  return (
    <div className={box}>
      <p className="font-semibold">Connectez votre compte Microsoft</p>
      <p className="mt-0.5 text-ink-600 dark:text-ink-300">InexIA lit alors vos fils, votre boîte et votre agenda, à votre demande seulement. Il n'envoie aucun mail.</p>
      <button className="btn-primary mt-2 px-3 py-1.5 text-xs" disabled={busy} onClick={() => void run(connect)}>
        {busy ? <Loader2 className="h-3.5 w-3.5 animate-spin" /> : <LogIn className="h-3.5 w-3.5" />} Se connecter
      </button>
      {error && (
        <p role="alert" className="mt-1.5 text-danger-700 dark:text-danger-100">
          {error}
        </p>
      )}
    </div>
  );
}
