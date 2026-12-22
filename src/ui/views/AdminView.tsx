import { FormEvent, useCallback, useEffect, useState } from 'react';
import { AlertCircle, Check, Globe, Trash2, Image as ImageIcon, FileText, KeyRound, Loader2, LogOut, RefreshCw, ShieldCheck } from 'lucide-react';
import { adminLogin, adminLogout, adminToken, AdminError, AdminLibrary, deleteLibraryVisual, getLibrary, restoreLibraryVisual, getLiteLLM, getModels, LiteLLMInfo, ModelsConfig, ProxyModel, putLibrary, putLiteLLM, putModels } from '../../admin/api';
import { PatternId } from '../../planner/catalog';
import { thumbUrl } from '../../state/library';
import PatternThumb from '../PatternThumb';
import { DeleteVisualDialog, ImportVisuals } from './AdminImport';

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
        <Library onExpired={() => setLogged(false)} />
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

type Lib = AdminLibrary;

function Library({ onExpired }: { onExpired: () => void }) {
  const [saved, setSaved] = useState<Lib | null>(null);
  const [draft, setDraft] = useState<Lib | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [busy, setBusy] = useState(false);
  const [done, setDone] = useState(false);
  const [deleting, setDeleting] = useState<{ v: Lib['visuals'][number]; busy: boolean } | null>(null);
  const fail = useExpiry(onExpired);

  // Bibliothèque relue après un ajout ou une suppression : modifications en cours conservées
  const merge = (l: Lib) => {
    setDraft((d) => {
      if (!d) return structuredClone(l);
      const mine = new Map(d.visuals.map((v) => [v.id, v]));
      return { ...l, patterns: d.patterns, visuals: l.visuals.map((v) => (mine.has(v.id) ? { ...v, label: mine.get(v.id)!.label, enabled: mine.get(v.id)!.enabled } : v)) };
    });
    setSaved(l);
  };
  const confirmDelete = async () => {
    if (!deleting) return;
    setDeleting({ ...deleting, busy: true });
    try {
      merge(await deleteLibraryVisual(deleting.v.id));
      setDeleting(null);
    } catch (e) {
      setError(fail(e));
      setDeleting(null);
    }
  };
  const restore = async (id: string) => {
    try {
      merge(await restoreLibraryVisual(id));
    } catch (e) {
      setError(fail(e));
    }
  };

  useEffect(() => {
    getLibrary()
      .then((l) => {
        setSaved(l);
        setDraft(structuredClone(l));
      })
      .catch((e) => setError(fail(e)));
  }, [fail]);

  const changed = !!draft && JSON.stringify(draft) !== JSON.stringify(saved);
  const setPattern = (i: number, v: Partial<Lib['patterns'][number]>) => setDraft((d) => d && { ...d, patterns: d.patterns.map((p, j) => (j === i ? { ...p, ...v } : p)) });
  const setVisual = (i: number, v: Partial<Lib['visuals'][number]>) => setDraft((d) => d && { ...d, visuals: d.visuals.map((p, j) => (j === i ? { ...p, ...v } : p)) });
  const move = (i: number, by: number) =>
    setDraft((d) => {
      if (!d || i + by < 0 || i + by >= d.patterns.length) return d;
      const patterns = [...d.patterns];
      [patterns[i], patterns[i + by]] = [patterns[i + by], patterns[i]];
      return { ...d, patterns };
    });

  const save = async () => {
    if (!draft) return;
    setBusy(true);
    setError(null);
    try {
      const l = await putLibrary({
        patterns: draft.patterns.map((p) => ({ id: p.id, label: p.label, when: p.when, enabled: p.enabled !== false })),
        visuals: draft.visuals.map((v) => ({ id: v.id, label: v.label, enabled: v.enabled })),
      });
      setSaved(l);
      setDraft(structuredClone(l));
      setDone(true);
      setTimeout(() => setDone(false), 1500);
    } catch (e) {
      setError(fail(e));
    } finally {
      setBusy(false);
    }
  };

  return (
    <Section title="Bibliothèque" hint="Modèles que l'IA peut choisir dans un plan, et visuels de la trame. Les utilisateurs voient les changements à leur prochaine ouverture du volet (ou sous 5 minutes).">
      {!draft && !error && (
        <p className="flex items-center gap-2 text-xs text-ink-500">
          <Loader2 className="h-3 w-3 animate-spin" /> Lecture de la bibliothèque…
        </p>
      )}
      {draft && (
        <>
          <h4 className="mb-1 text-[11px] font-semibold text-ink-600 dark:text-ink-300">Modèles de diapositive</h4>
          <p className="mb-2 text-[11px] text-ink-400">La consigne dit à l'IA quand choisir le modèle. « Liste à puces » reste toujours actif : c'est le modèle de repli.</p>
          <ul className="divide-y divide-ink-100 dark:divide-ink-800">
            {draft.patterns.map((p, i) => {
              const on = p.enabled !== false;
              const locked = p.id === 'bullets';
              return (
                <li key={p.id} id={`modele-${p.id}`} className={`flex scroll-mt-16 items-start gap-3 py-2 ${on ? '' : 'opacity-50'}`}>
                  <input type="checkbox" className="mt-2" checked={on} disabled={locked} onChange={() => setPattern(i, { enabled: !on })} aria-label={`Activer ${p.label}`} />
                  <PatternThumb id={p.id as PatternId} className="mt-0.5 h-9 w-16 shrink-0 rounded border border-ink-100 bg-white dark:border-ink-800 dark:bg-ink-900" />
                  <div className="min-w-0 flex-1 space-y-1">
                    <div className="flex items-center gap-2">
                      <input className="field py-0.5 text-xs font-medium" value={p.label} onChange={(e) => setPattern(i, { label: e.target.value })} aria-label="Libellé" />
                      <code className="shrink-0 text-[10px] text-ink-400">{p.id}</code>
                      {p.needs && <span className="shrink-0 text-[10px] text-ink-400" title="Nécessite une disposition du masque">masque</span>}
                    </div>
                    <textarea className="field min-h-[2.2rem] py-1 text-[11px]" rows={2} value={p.when} onChange={(e) => setPattern(i, { when: e.target.value })} aria-label="Quand l'utiliser" />
                    <AttachedVisuals pattern={p.id} visuals={draft.visuals} />
                  </div>
                  <span className="flex shrink-0 flex-col">
                    <button className="icon-btn h-5 w-5 text-[10px]" title="Monter" disabled={i === 0} onClick={() => move(i, -1)}>
                      ↑
                    </button>
                    <button className="icon-btn h-5 w-5 text-[10px]" title="Descendre" disabled={i === draft.patterns.length - 1} onClick={() => move(i, 1)}>
                      ↓
                    </button>
                  </span>
                </li>
              );
            })}
          </ul>

          <h4 className="mb-1 mt-4 text-[11px] font-semibold text-ink-600 dark:text-ink-300">Visuels de la trame ({draft.visuals.filter((v) => v.enabled).length} actifs sur {draft.visuals.length})</h4>
          <p className="mb-2 text-[11px] text-ink-400">Un visuel inactif n'est plus proposé ni utilisé automatiquement.</p>
          <div className="grid grid-cols-2 gap-2 sm:grid-cols-3">
            {draft.visuals.map((v, i) => (
              <div key={v.id} className={`rounded-lg border p-1.5 ${v.enabled ? 'border-ink-200 dark:border-ink-700' : 'border-dashed border-ink-200 opacity-50 dark:border-ink-700'}`}>
                <div className="flex h-20 items-center justify-center rounded bg-white">{v.thumb && <img src={thumbUrl(v.id)} alt="" loading="lazy" className="max-h-20 max-w-full object-contain" />}</div>
                <div className="mt-1 flex items-center gap-1.5">
                  <input type="checkbox" checked={v.enabled} onChange={() => setVisual(i, { enabled: !v.enabled })} aria-label={`Activer ${v.label}`} />
                  <input className="min-w-0 flex-1 rounded border border-transparent bg-transparent px-1 text-[11px] hover:border-ink-200 focus:border-brand-500 focus:outline-none dark:hover:border-ink-700" value={v.label} onChange={(e) => setVisual(i, { label: e.target.value })} aria-label="Libellé" />
                  <button className="icon-btn h-5 w-5 shrink-0 text-ink-400 hover:text-red-600" title="Supprimer ce visuel…" onClick={() => setDeleting({ v, busy: false })}>
                    <Trash2 className="h-3 w-3" />
                  </button>
                </div>
                <p className="px-1 text-[10px] text-ink-400">
                  {Object.entries(v.fits).map(([k, n], j) => (
                    <span key={k}>
                      {j > 0 && ' · '}
                      <a
                        href={`#modele-${k}`}
                        className="text-ink-500 underline decoration-dotted underline-offset-2 hover:text-brand-600"
                        title="Voir le modèle de diapositive"
                        onClick={(e) => {
                          e.preventDefault();
                          document.getElementById(`modele-${k}`)?.scrollIntoView({ behavior: 'smooth', block: 'center' });
                        }}
                      >
                        {draft.patterns.find((p) => p.id === k)?.label ?? k}
                      </a>{' '}
                      {v.grid ? `≤ ${v.grid.rows} × ${v.grid.cols}` : n.join(' ou ')}
                    </span>
                  ))}{' '}
                  · {typeof v.source === 'number' ? `trame p. ${v.source}` : v.source}
                </p>
              </div>
            ))}
          </div>
          {!!saved?.removed?.length && (
            <p className="mt-2 text-[11px] text-ink-400">
              Visuels livrés retirés :{' '}
              {saved.removed.map((r, j) => (
                <span key={r.id}>
                  {j > 0 && ', '}
                  {r.label}{' '}
                  <button className="text-ink-500 underline hover:text-brand-600" onClick={() => restore(r.id)}>
                    restaurer
                  </button>
                </span>
              ))}
            </p>
          )}
          <ImportVisuals lib={draft} onLibrary={merge} fail={fail} />
          {deleting && <DeleteVisualDialog visual={deleting.v} lib={draft} busy={deleting.busy} onCancel={() => setDeleting(null)} onConfirm={confirmDelete} />}
        </>
      )}
      <div className="mt-3 flex items-center gap-2 text-[11px] text-ink-500">
        {saved && <span>{saved.version ? `Version ${saved.version}` : 'Valeurs livrées'}</span>}
        {error && <span className="text-brand-700">{error}</span>}
        {changed && (
          <button className="ml-auto text-[11px] text-ink-500 hover:underline" onClick={() => saved && setDraft(structuredClone(saved))}>
            Annuler les modifications
          </button>
        )}
        <button className={`btn-primary px-3 py-1 text-xs ${changed ? '' : 'ml-auto'}`} onClick={save} disabled={busy || !changed}>
          {busy ? <Loader2 className="h-3 w-3 animate-spin" /> : done ? <Check className="h-3 w-3" /> : null} Enregistrer
        </button>
      </div>
    </Section>
  );
}

/** Aperçu des visuels de la trame qui savent présenter ce modèle (et pour combien d'éléments). */
function AttachedVisuals({ pattern, visuals }: { pattern: string; visuals: Lib['visuals'] }) {
  const list = visuals.filter((v) => v.fits[pattern]?.length);
  if (!list.length) return <p className="text-[10.5px] text-ink-400">Aucun visuel de la trame : toujours dessiné par le code.</p>;
  return (
    <div className="flex flex-wrap items-end gap-1.5 pt-0.5">
      <span className="w-full text-[10.5px] text-ink-400">
        {(() => {
          const n = list.filter((v) => v.enabled).length;
          return `Visuels de la trame (${n} actif${n > 1 ? 's' : ''} sur ${list.length}) ; sinon dessiné par le code`;
        })()}
      </span>
      {list.map((v) => (
        <figure key={v.id} title={`${v.label}${v.enabled ? '' : ' (inactif)'}`} className={`w-20 ${v.enabled ? '' : 'opacity-40 grayscale'}`}>
          <span className="flex h-11 items-center justify-center rounded border border-ink-100 bg-white dark:border-ink-800">{v.thumb && <img src={thumbUrl(v.id)} alt="" loading="lazy" className="max-h-10 max-w-[4.6rem] object-contain" />}</span>
          <figcaption className="truncate text-center text-[9.5px] text-ink-500">{v.grid ? `≤ ${v.grid.rows} × ${v.grid.cols}` : `${v.fits[pattern].join(' ou ')} élém.`}</figcaption>
        </figure>
      ))}
    </div>
  );
}
