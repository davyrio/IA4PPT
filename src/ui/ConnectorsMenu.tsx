import { useEffect, useState } from 'react';
import { Check, Loader2, LogIn, Plug, RefreshCw } from 'lucide-react';
import { useStore } from '../state/store';
import { connectorRule } from '../skills/services';

/**
 * Sous-menu « Connecteurs » du « + » : connecteurs proposés par l'administration, connexion de
 * l'utilisateur à chacun (fenêtre de l'éditeur) et choix de les utiliser dans la conversation.
 */
export default function ConnectorsMenu() {
  const { connectors, refreshConnectors, loginConnector, logoutConnector, toggleConnector, live, skill } = useStore();
  const [pending, setPending] = useState<string | null>(null);
  const [error, setError] = useState<{ id: string; text: string } | null>(null);

  // État de connexion relu à chaque ouverture (une connexion peut avoir expiré)
  useEffect(() => {
    refreshConnectors();
  }, [refreshConnectors]);

  const login = async (id: string) => {
    setPending(id);
    setError(null);
    const err = await loginConnector(id);
    if (err && !/annulée/i.test(err)) setError({ id, text: err });
    setPending(null);
  };

  if (connectors === undefined)
    return (
      <p className="flex items-center gap-2 px-2 py-1.5 text-[11px] text-ink-500">
        <Loader2 className="h-3 w-3 animate-spin" /> Lecture des connecteurs…
      </p>
    );
  if (connectors === null)
    return (
      <div className="px-2 py-1.5 text-[11px] text-ink-500">
        Serveur InexIA injoignable : les connecteurs ne sont pas disponibles.{' '}
        <button className="inline-flex items-center gap-0.5 underline" onClick={refreshConnectors}>
          <RefreshCw className="h-3 w-3" /> Réessayer
        </button>
      </div>
    );
  if (!connectors.length)
    return <p className="px-2 py-1.5 text-[11px] text-ink-500">Aucun connecteur n'est proposé pour l'instant. Ils sont ajoutés par l'administrateur d'InexIA (comptabilité, CRM, documentation…).</p>;

  return (
    <div className="space-y-0.5">
      <p className="px-2 pb-1 text-[10.5px] leading-snug text-ink-400">L'IA consulte les connecteurs utilisés quand votre demande porte sur vos données.</p>
      {connectors.map((c) => {
        const on = !live.connectorsOff.includes(c.id);
        // Fixé par le Skill le temps de son utilisation
        const fixed = connectorRule(skill?.def, c.id) !== 'user';
        return (
          <div key={c.id} className="rounded-lg px-2 py-1.5 hover:bg-ink-50 dark:hover:bg-ink-800/60">
            <div className="flex items-center gap-2.5">
              <Plug className={`h-4 w-4 shrink-0 ${c.connected && on ? 'text-emerald-600' : 'text-ink-400'}`} />
              <span className="min-w-0 flex-1">
                <span className="block truncate text-ink-800 dark:text-ink-100">{c.name}</span>
                <span className="block truncate text-[10.5px] text-ink-400">
                  {c.mode !== 'oauth' ? 'Accès partagé' : c.connected ? `Connecté${c.loginHost ? ` · ${c.loginHost}` : ''}` : 'Connexion avec votre compte'}
                  {fixed && ` · ${on ? 'activé' : 'désactivé'} par le Skill`}
                </span>
              </span>
              {c.connected ? (
                <button
                  role="switch"
                  aria-checked={on}
                  disabled={fixed}
                  title={fixed ? `${on ? 'Activé' : 'Désactivé'} par le Skill : votre réglage revient quand vous ne l'utilisez plus` : on ? 'Utilisé dans les conversations (cliquer pour ne plus l\'utiliser)' : 'Non utilisé (cliquer pour l\'utiliser)'}
                  onClick={() => toggleConnector(c.id)}
                  className={`relative h-4 w-7 shrink-0 rounded-full transition-colors disabled:opacity-60 ${on ? 'bg-emerald-600' : 'bg-ink-300 dark:bg-ink-600'}`}
                >
                  <span className={`absolute top-0.5 h-3 w-3 rounded-full bg-white transition-all ${on ? 'left-3.5' : 'left-0.5'}`} />
                </button>
              ) : (
                <button className="inline-flex shrink-0 items-center gap-1 rounded-md bg-ink-900 px-2 py-1 text-[11px] font-medium text-white hover:bg-ink-700 disabled:opacity-60 dark:bg-ink-100 dark:text-ink-900" onClick={() => login(c.id)} disabled={!!pending}>
                  {pending === c.id ? <Loader2 className="h-3 w-3 animate-spin" /> : <LogIn className="h-3 w-3" />} Se connecter
                </button>
              )}
            </div>
            {error?.id === c.id && <p className="mt-1 text-[10.5px] text-brand-600">{error.text}</p>}
            {c.connected && c.mode === 'oauth' && (
              <button className="ml-6 mt-0.5 text-[10.5px] text-ink-400 hover:text-ink-700 hover:underline" onClick={() => logoutConnector(c.id)}>
                Se déconnecter
              </button>
            )}
          </div>
        );
      })}
      {pending && <p className="flex items-center gap-1 px-2 py-1 text-[10.5px] text-ink-500"><Check className="h-3 w-3" /> Terminez la connexion dans la fenêtre ouverte.</p>}
    </div>
  );
}
