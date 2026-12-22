import { FormEvent, useCallback, useEffect, useState } from 'react';
import { AlertCircle, Check, Globe, Image as ImageIcon, FileText, KeyRound, Loader2, LogOut, RefreshCw, ShieldCheck } from 'lucide-react';
import { adminLogin, adminLogout, adminToken, AdminError, getLiteLLM, getModels, LiteLLMInfo, ModelsConfig, ProxyModel, putLiteLLM, putModels } from '../../admin/api';

/** Administration (hors PowerPoint) : connexion, clé de l'application, modèles autorisés. */
export default function AdminView() {
  const [logged, setLogged] = useState(!!adminToken());
  if (!logged) return <Login onDone={() => setLogged(true)} />;
  return (
    <div className="flex-1 overflow-y-auto">
      <div className="mx-auto max-w-3xl space-y-6 px-4 py-5">
        <div className="flex items-center gap-2">
          <ShieldCheck className="h-4 w-4 text-brand-500" />
          <h2 className="text-sm font-semibold">Administration InexIA PowerPoint</h2>
          <button
            className="ml-auto inline-flex items-center gap-1 rounded-md px-2 py-1 text-[11px] text-ink-500 hover:bg-ink-100 dark:hover:bg-ink-800"
            onClick={() => {
              adminLogout();
              setLogged(false);
            }}
          >
            <LogOut className="h-3 w-3" /> Se déconnecter
          </button>
        </div>
        <AppKey onExpired={() => setLogged(false)} />
        <Models onExpired={() => setLogged(false)} />
      </div>
    </div>
  );
}

function Login({ onDone }: { onDone: () => void }) {
  const [user, setUser] = useState('admin');
  const [password, setPassword] = useState('');
  const [error, setError] = useState<string | null>(null);
  const [busy, setBusy] = useState(false);
  const submit = async (e: FormEvent) => {
    e.preventDefault();
    setBusy(true);
    setError(null);
    try {
      await adminLogin(user, password);
      onDone();
    } catch (err) {
      setError(err instanceof Error ? err.message : String(err));
    } finally {
      setBusy(false);
    }
  };
  return (
    <form onSubmit={submit} className="mx-auto mt-10 w-72 space-y-3 px-4">
      <h2 className="flex items-center gap-2 text-sm font-semibold">
        <ShieldCheck className="h-4 w-4 text-brand-500" /> Administration
      </h2>
      <label className="block text-xs text-ink-600 dark:text-ink-300">
        Identifiant
        <input className="field mt-1" value={user} onChange={(e) => setUser(e.target.value)} autoComplete="username" />
      </label>
      <label className="block text-xs text-ink-600 dark:text-ink-300">
        Mot de passe
        <input className="field mt-1" type="password" value={password} onChange={(e) => setPassword(e.target.value)} autoComplete="current-password" autoFocus />
      </label>
      {error && <p className="text-xs text-brand-700 dark:text-brand-100">{error}</p>}
      <button className="btn-primary w-full justify-center py-1.5 text-xs" disabled={busy}>
        {busy && <Loader2 className="h-3 w-3 animate-spin" />} Se connecter
      </button>
    </form>
  );
}

function Section({ title, hint, children }: { title: string; hint?: string; children: React.ReactNode }) {
  return (
    <section className="rounded-xl border border-ink-200 dark:border-ink-700">
      <header className="border-b border-ink-100 px-4 py-2.5 dark:border-ink-800">
        <h3 className="text-xs font-semibold uppercase tracking-wide text-ink-500">{title}</h3>
        {hint && <p className="mt-0.5 text-[11px] text-ink-400">{hint}</p>}
      </header>
      <div className="px-4 py-3">{children}</div>
    </section>
  );
}

function useExpiry(onExpired: () => void) {
  return useCallback(
    (e: unknown) => {
      if (e instanceof AdminError && e.status === 401) onExpired();
      return e instanceof Error ? e.message : String(e);
    },
    [onExpired]
  );
}

function AppKey({ onExpired }: { onExpired: () => void }) {
  const [info, setInfo] = useState<LiteLLMInfo | null>(null);
  const [endpoint, setEndpoint] = useState('');
  const [key, setKey] = useState('');
  const [state, setState] = useState<'idle' | 'saving' | 'saved'>('idle');
  const [error, setError] = useState<string | null>(null);
  const fail = useExpiry(onExpired);

  useEffect(() => {
    getLiteLLM()
      .then((i) => {
        setInfo(i);
        setEndpoint(i.endpoint || 'https://litellm-preprod.inextenso.fr');
      })
      .catch((e) => setError(fail(e)));
  }, [fail]);

  const save = async () => {
    setState('saving');
    setError(null);
    try {
      const i = await putLiteLLM({ endpoint, ...(key.trim() ? { appKey: key } : {}) });
      setInfo(i);
      setKey('');
      setState('saved');
      window.dispatchEvent(new Event('inexia-admin-key'));
      setTimeout(() => setState('idle'), 1500);
    } catch (e) {
      setError(fail(e));
      setState('idle');
    }
  };

  return (
    <Section title="Clé LiteLLM de l'application" hint="Sert uniquement au serveur, pour lister les modèles du proxy. Elle n'est jamais envoyée aux utilisateurs.">
      <div className="grid gap-3 sm:grid-cols-2">
        <label className="block text-xs text-ink-600 dark:text-ink-300">
          Adresse du proxy
          <input className="field mt-1" value={endpoint} onChange={(e) => setEndpoint(e.target.value)} />
        </label>
        <label className="block text-xs text-ink-600 dark:text-ink-300">
          Clé de l'application
          <input className="field mt-1" type="password" value={key} onChange={(e) => setKey(e.target.value)} placeholder={info?.keySet ? `${info.keyMask} (laisser vide pour la garder)` : 'sk-…'} autoComplete="off" />
        </label>
      </div>
      <div className="mt-3 flex items-center gap-2">
        {info && (
          <span className={`inline-flex items-center gap-1 text-[11px] ${info.keySet ? 'text-emerald-700 dark:text-emerald-300' : 'text-amber-700 dark:text-amber-300'}`}>
            <KeyRound className="h-3 w-3" /> {info.keySet ? 'Clé enregistrée' : 'Aucune clé : renseignez celle de l’application'}
          </span>
        )}
        {error && <span className="text-[11px] text-brand-700">{error}</span>}
        <button className="btn-primary ml-auto px-3 py-1 text-xs" onClick={save} disabled={state === 'saving'}>
          {state === 'saving' ? <Loader2 className="h-3 w-3 animate-spin" /> : state === 'saved' ? <Check className="h-3 w-3" /> : null} Enregistrer
        </button>
      </div>
    </Section>
  );
}

const price = (v?: number) => (v === undefined ? '—' : `${v.toLocaleString('fr-FR', { maximumFractionDigits: 2 })} $`);

function Models({ onExpired }: { onExpired: () => void }) {
  const [data, setData] = useState<{ config: ModelsConfig; available: ProxyModel[]; error?: string } | null>(null);
  const [allowed, setAllowed] = useState<Map<string, string>>(new Map());
  const [def, setDef] = useState<string | undefined>();
  const [loading, setLoading] = useState(true);
  const [saving, setSaving] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [saved, setSaved] = useState(false);
  const fail = useExpiry(onExpired);

  const load = useCallback(() => {
    setLoading(true);
    getModels()
      .then((d) => {
        setData(d);
        setAllowed(new Map(d.config.allowed.map((a) => [a.id, a.label ?? ''])));
        setDef(d.config.default);
      })
      .catch((e) => setError(fail(e)))
      .finally(() => setLoading(false));
  }, [fail]);
  useEffect(() => {
    load();
    window.addEventListener('inexia-admin-key', load);
    return () => window.removeEventListener('inexia-admin-key', load);
  }, [load]);

  const toggle = (id: string) => {
    const next = new Map(allowed);
    if (next.has(id)) next.delete(id);
    else next.set(id, '');
    setAllowed(next);
    if (def === id && !next.has(id)) setDef(undefined);
    if (!def && next.has(id)) setDef(id);
  };

  const save = async () => {
    setSaving(true);
    setError(null);
    try {
      const r = await putModels({ allowed: [...allowed].map(([id, label]) => ({ id, label: label || undefined })), default: def });
      setData((d) => (d ? { ...d, config: r.config } : d));
      setDef(r.config.default);
      setSaved(true);
      setTimeout(() => setSaved(false), 1500);
    } catch (e) {
      setError(fail(e));
    } finally {
      setSaving(false);
    }
  };

  const available = data?.available ?? [];
  // Modèles autorisés que le proxy ne propose plus : à retirer
  const gone = [...allowed.keys()].filter((id) => available.length && !available.some((m) => m.id === id));
  const changed = data && JSON.stringify([...allowed].sort()) !== JSON.stringify(data.config.allowed.map((a) => [a.id, a.label ?? '']).sort()) ? true : def !== data?.config.default;

  return (
    <Section title="Modèles autorisés pour PowerPoint" hint="Chaque utilisateur voit les modèles de sa propre clé LiteLLM qui sont cochés ici. Aucun modèle coché : pas de filtre.">
      {loading && (
        <p className="flex items-center gap-2 text-xs text-ink-500">
          <Loader2 className="h-3 w-3 animate-spin" /> Lecture des modèles du proxy…
        </p>
      )}
      {!loading && data?.error && (
        <p className="flex items-start gap-1.5 text-xs text-amber-700 dark:text-amber-300">
          <AlertCircle className="mt-0.5 h-3.5 w-3.5 shrink-0" /> {data.error}
        </p>
      )}
      {!loading && available.length > 0 && (
        <div className="-mx-4 overflow-x-auto">
          <table className="w-full text-left text-xs">
            <thead className="text-[10.5px] uppercase tracking-wide text-ink-400">
              <tr>
                <th className="w-8 px-4 py-1.5" />
                <th className="py-1.5">Modèle</th>
                <th className="py-1.5">Nom affiché</th>
                <th className="py-1.5 text-right" title="Prix par million de jetons, entrée / sortie">
                  Prix / M jetons
                </th>
                <th className="py-1.5 pl-3">Capacités</th>
                <th className="px-4 py-1.5 text-center">Défaut</th>
              </tr>
            </thead>
            <tbody>
              {available.map((m) => {
                const on = allowed.has(m.id);
                return (
                  <tr key={m.id} className={`border-t border-ink-100 dark:border-ink-800 ${on ? '' : 'text-ink-400'}`}>
                    <td className="px-4 py-1.5">
                      <input type="checkbox" checked={on} onChange={() => toggle(m.id)} aria-label={`Autoriser ${m.id}`} />
                    </td>
                    <td className="py-1.5">
                      <span className={on ? 'font-medium text-ink-900 dark:text-ink-50' : ''}>{m.id}</span>
                      {m.provider && <span className="ml-1 text-[10.5px] text-ink-400">{m.provider}</span>}
                    </td>
                    <td className="py-1.5">
                      <input
                        className="w-36 rounded border border-transparent bg-transparent px-1 py-0.5 text-xs hover:border-ink-200 focus:border-brand-500 focus:outline-none disabled:opacity-0 dark:hover:border-ink-700"
                        value={allowed.get(m.id) ?? ''}
                        placeholder={on ? m.id : ''}
                        disabled={!on}
                        onChange={(e) => setAllowed(new Map(allowed).set(m.id, e.target.value))}
                      />
                    </td>
                    <td className="whitespace-nowrap py-1.5 text-right tabular-nums">
                      {price(m.inputPerM)} / {price(m.outputPerM)}
                    </td>
                    <td className="py-1.5 pl-3">
                      <span className="inline-flex gap-1 text-ink-400">
                        {m.webSearch && <Globe className="h-3 w-3" aria-label="Recherche web" />}
                        {m.vision && <ImageIcon className="h-3 w-3" aria-label="Images" />}
                        {m.pdf && <FileText className="h-3 w-3" aria-label="PDF" />}
                      </span>
                    </td>
                    <td className="px-4 py-1.5 text-center">
                      <input type="radio" name="default-model" checked={def === m.id} disabled={!on} onChange={() => setDef(m.id)} aria-label={`${m.id} par défaut`} />
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      )}
      {gone.length > 0 && (
        <p className="mt-2 text-[11px] text-amber-700 dark:text-amber-300">
          Plus proposés par le proxy :
          {gone.map((id) => (
            <button key={id} className="ml-1 underline" onClick={() => toggle(id)}>
              retirer {id}
            </button>
          ))}
        </p>
      )}
      <div className="mt-3 flex items-center gap-2 text-[11px] text-ink-500">
        {data && (
          <span>
            {data.config.version ? `Version ${data.config.version}${data.config.updatedAt ? `, ${new Date(data.config.updatedAt).toLocaleString('fr-FR', { dateStyle: 'short', timeStyle: 'short' })}` : ''}` : 'Jamais enregistré'} · {allowed.size} autorisé{allowed.size > 1 ? 's' : ''}
          </span>
        )}
        {error && <span className="text-brand-700">{error}</span>}
        <button className="icon-btn ml-auto h-7 w-7" title="Relire les modèles du proxy" onClick={load}>
          <RefreshCw className="h-3.5 w-3.5" />
        </button>
        <button className="btn-primary px-3 py-1 text-xs" onClick={save} disabled={saving || !changed}>
          {saving ? <Loader2 className="h-3 w-3 animate-spin" /> : saved ? <Check className="h-3 w-3" /> : null} Enregistrer
        </button>
      </div>
    </Section>
  );
}
