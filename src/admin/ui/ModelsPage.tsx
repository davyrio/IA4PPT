import { useCallback, useEffect, useMemo, useState } from 'react';
import { FileText, Globe, Image as ImageIcon, KeyRound, Loader2, RefreshCw, Search } from 'lucide-react';
import { getLiteLLM, getModels, LiteLLMInfo, ModelsConfig, ProxyModel, putLiteLLM, putModels } from '../api';
import { Badge, Card, Field, Notice, Page, Spinner } from './kit';
import { useAdmin, when } from './hooks';
import { APP_IDS, AppId, APPS } from '../../apps/app';

/** Modèle par défaut de chaque application ; sans choix propre : celui de PowerPoint. */
const defaultsOf = (c: ModelsConfig): Partial<Record<AppId, string>> => Object.fromEntries(APP_IDS.map((a) => [a, c.defaults?.[a] ?? c.default]));

export default function ModelsPage() {
  return (
    <Page title="Modèles IA" description="Proxy LiteLLM et modèles proposés aux utilisateurs. Chaque utilisateur voit les modèles de sa propre clé qui sont autorisés ici.">
      <AppKey />
      <Models />
    </Page>
  );
}

function AppKey() {
  const { notify, fail } = useAdmin();
  const [info, setInfo] = useState<LiteLLMInfo | null>(null);
  const [endpoint, setEndpoint] = useState('');
  const [key, setKey] = useState('');
  const [saving, setSaving] = useState(false);

  useEffect(() => {
    getLiteLLM()
      .then((i) => {
        setInfo(i);
        setEndpoint(i.endpoint || 'https://litellm-preprod.inextenso.fr');
      })
      .catch((e) => notify(fail(e), 'error'));
  }, [fail, notify]);

  const save = async () => {
    setSaving(true);
    try {
      const i = await putLiteLLM({ endpoint, ...(key.trim() ? { appKey: key } : {}) });
      setInfo(i);
      setKey('');
      notify('Proxy LiteLLM enregistré.');
      window.dispatchEvent(new Event('inexia-admin-key'));
    } catch (e) {
      notify(fail(e), 'error');
    } finally {
      setSaving(false);
    }
  };

  return (
    <Card
      title="Proxy LiteLLM"
      description="La clé de l'application sert uniquement au serveur (liste des modèles, analyse des imports). Elle n'est jamais envoyée aux utilisateurs."
      actions={info && <Badge tone={info.keySet ? 'success' : 'warning'} dot>{info.keySet ? `Clé ${info.keyMask}` : 'Aucune clé'}</Badge>}
      footer={
        <button className="btn-primary ml-auto px-3 py-1.5 text-[13px]" onClick={save} disabled={saving}>
          {saving && <Loader2 className="h-3.5 w-3.5 animate-spin" />} Enregistrer
        </button>
      }
    >
      <div className="grid gap-4 md:grid-cols-2">
        <Field label="Adresse du proxy">
          <input className="field" value={endpoint} onChange={(e) => setEndpoint(e.target.value)} />
        </Field>
        <Field label="Clé de l'application" hint={info?.keySet ? 'Laisser vide pour garder la clé actuelle.' : undefined}>
          <div className="relative">
            <KeyRound className="pointer-events-none absolute left-3 top-1/2 h-4 w-4 -translate-y-1/2 text-ink-400" />
            <input className="field pl-9" type="password" value={key} onChange={(e) => setKey(e.target.value)} placeholder={info?.keySet ? info.keyMask : 'sk-…'} autoComplete="off" />
          </div>
        </Field>
      </div>
    </Card>
  );
}

const price = (v?: number) => (v === undefined ? '—' : `${v.toLocaleString('fr-FR', { maximumFractionDigits: 2 })} $`);

function Models() {
  const { notify, fail } = useAdmin();
  const [data, setData] = useState<{ config: ModelsConfig; available: ProxyModel[]; error?: string } | null>(null);
  const [allowed, setAllowed] = useState<Map<string, string>>(new Map());
  const [defaults, setDefaults] = useState<Partial<Record<AppId, string>>>({});
  const [review, setReview] = useState('');
  const [loading, setLoading] = useState(true);
  const [saving, setSaving] = useState(false);
  const [q, setQ] = useState('');
  const [onlyAllowed, setOnlyAllowed] = useState(false);

  const load = useCallback(() => {
    setLoading(true);
    getModels()
      .then((d) => {
        setData(d);
        setAllowed(new Map(d.config.allowed.map((a) => [a.id, a.label ?? ''])));
        setDefaults(defaultsOf(d.config));
        setReview(d.config.review ?? '');
      })
      .catch((e) => notify(fail(e), 'error'))
      .finally(() => setLoading(false));
  }, [fail, notify]);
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
    // Modèle retiré : les applications qui l'avaient par défaut n'en ont plus ; premier modèle : par défaut partout
    setDefaults((d) => Object.fromEntries(APP_IDS.flatMap((a) => (next.has(id) ? [[a, d[a] ?? id]] : d[a] && d[a] !== id ? [[a, d[a]]] : []))));
    if (review === id && !next.has(id)) setReview('');
  };

  const save = async () => {
    setSaving(true);
    try {
      const r = await putModels({ allowed: [...allowed].map(([id, label]) => ({ id, label: label || undefined })), default: defaults.powerpoint, defaults, review: review || undefined });
      setData((d) => (d ? { ...d, config: r.config } : d));
      setDefaults(defaultsOf(r.config));
      notify(`Modèles enregistrés (version ${r.config.version}).`);
    } catch (e) {
      notify(fail(e), 'error');
    } finally {
      setSaving(false);
    }
  };

  const available = useMemo(() => data?.available ?? [], [data]);
  const shown = available.filter((m) => (!onlyAllowed || allowed.has(m.id)) && (!q.trim() || `${m.id} ${m.provider ?? ''}`.toLowerCase().includes(q.trim().toLowerCase())));
  // Relecture sur image : parmi les modèles autorisés, sauf ceux que le proxy déclare sans lecture d'image
  const readers = available.filter((m) => (!allowed.size || allowed.has(m.id)) && (m.vision !== false || m.id === review) && (!m.mode || /chat|responses/.test(m.mode)));
  const gone = [...allowed.keys()].filter((id) => available.length && !available.some((m) => m.id === id));
  const changed = data ? JSON.stringify([...allowed].sort()) !== JSON.stringify(data.config.allowed.map((a) => [a.id, a.label ?? '']).sort()) || APP_IDS.some((a) => defaults[a] !== defaultsOf(data.config)[a]) || review !== (data.config.review ?? '') : false;

  return (
    <Card
      title="Modèles autorisés"
      description="Liste commune à toutes les applications ; aucun modèle coché : pas de filtre. Le modèle par défaut, propre à chaque application, est proposé aux nouveaux utilisateurs."
      padded={false}
      actions={
        <button className="btn-secondary px-2.5 py-1 text-[12.5px]" onClick={load} title="Relire les modèles du proxy">
          <RefreshCw className="h-3.5 w-3.5" /> Actualiser
        </button>
      }
      footer={
        <>
          <span className="text-[12.5px] text-ink-500">
            {data?.config.version ? `Version ${data.config.version} du ${when(data.config.updatedAt)}` : 'Jamais enregistré'} · {allowed.size} autorisé{allowed.size > 1 ? 's' : ''}
          </span>
          {changed && (
            <button className="ml-auto text-[12.5px] text-ink-500 hover:underline" onClick={load}>
              Annuler
            </button>
          )}
          <button className={`btn-primary px-3 py-1.5 text-[13px] ${changed ? '' : 'ml-auto'}`} onClick={save} disabled={saving || !changed}>
            {saving && <Loader2 className="h-3.5 w-3.5 animate-spin" />} Enregistrer
          </button>
        </>
      }
    >
      <div className="flex flex-wrap items-center gap-3 border-b border-ink-100 px-5 py-3 dark:border-ink-800">
        <div className="relative w-72">
          <Search className="pointer-events-none absolute left-3 top-1/2 h-4 w-4 -translate-y-1/2 text-ink-400" />
          <input className="field py-1.5 pl-9 text-[13px]" placeholder="Rechercher un modèle" value={q} onChange={(e) => setQ(e.target.value)} />
        </div>
        <label className="flex items-center gap-2 text-[13px] text-ink-600">
          <input type="checkbox" checked={onlyAllowed} onChange={(e) => setOnlyAllowed(e.target.checked)} /> Autorisés seulement
        </label>
      </div>
      {loading && (
        <div className="px-5 py-8">
          <Spinner label="Lecture des modèles du proxy…" />
        </div>
      )}
      {!loading && data?.error && (
        <div className="p-5">
          <Notice tone="warning">{data.error}</Notice>
        </div>
      )}
      {gone.length > 0 && (
        <div className="px-5 pt-4">
          <Notice tone="warning" title="Modèles autorisés que le proxy ne propose plus">
            {gone.map((id) => (
              <button key={id} className="mr-2 underline" onClick={() => toggle(id)}>
                retirer {id}
              </button>
            ))}
          </Notice>
        </div>
      )}
      {!loading && available.length > 0 && (
        <div className="border-b border-ink-100 px-5 py-4 dark:border-ink-800">
          <Field label="Modèle de relecture des diapositives (PowerPoint)" hint="Regarde l'image des diapositives pour repérer les défauts de mise en page. Un modèle économique suffit souvent. Il sert aux utilisateurs dont la clé y a droit ; les autres gardent leur modèle.">
            <select className="field max-w-md" value={review} onChange={(e) => setReview(e.target.value)}>
              <option value="">Celui choisi par l'utilisateur</option>
              {readers.map((m) => (
                <option key={m.id} value={m.id}>
                  {allowed.get(m.id) || m.id} ({price(m.inputPerM)} / {price(m.outputPerM)} par M jetons)
                </option>
              ))}
            </select>
          </Field>
        </div>
      )}
      {!loading && available.length > 0 && (
        <div className="max-h-[60vh] overflow-auto">
          <table className="w-full text-left text-[13px]">
            <thead className="sticky top-0 z-10 bg-white text-[11.5px] uppercase tracking-wide text-ink-400 dark:bg-ink-900">
              <tr className="border-b border-ink-100 dark:border-ink-800">
                <th className="w-10 px-5 py-2" />
                <th className="py-2">Modèle</th>
                <th className="py-2">Nom affiché</th>
                <th className="py-2 text-right" title="Prix par million de jetons, entrée / sortie">
                  Prix / M jetons
                </th>
                <th className="py-2 pl-4">Capacités</th>
                {APP_IDS.map((a) => (
                  <th key={a} className="px-3 py-2 text-center" title={`Modèle par défaut dans ${APPS[a].name}`}>
                    Défaut {APPS[a].name}
                  </th>
                ))}
              </tr>
            </thead>
            <tbody>
              {shown.map((m) => {
                const on = allowed.has(m.id);
                return (
                  <tr key={m.id} className={`border-b border-ink-100 last:border-0 dark:border-ink-800 ${on ? 'bg-emerald-50/40 dark:bg-emerald-900/10' : ''}`}>
                    <td className="px-5 py-2">
                      <input type="checkbox" checked={on} onChange={() => toggle(m.id)} aria-label={`Autoriser ${m.id}`} />
                    </td>
                    <td className="py-2">
                      <span className={on ? 'font-medium' : 'text-ink-600 dark:text-ink-300'}>{m.id}</span>
                      {m.provider && <span className="ml-2 text-[11.5px] text-ink-400">{m.provider}</span>}
                    </td>
                    <td className="py-2">
                      <input
                        className="w-44 rounded-md border border-transparent bg-transparent px-2 py-1 text-[13px] hover:border-ink-200 focus:border-ink-400 focus:outline-none disabled:opacity-0 dark:hover:border-ink-700"
                        value={allowed.get(m.id) ?? ''}
                        placeholder={on ? m.id : ''}
                        disabled={!on}
                        onChange={(e) => setAllowed(new Map(allowed).set(m.id, e.target.value))}
                      />
                    </td>
                    <td className="whitespace-nowrap py-2 text-right tabular-nums text-ink-600 dark:text-ink-300">
                      {price(m.inputPerM)} / {price(m.outputPerM)}
                    </td>
                    <td className="py-2 pl-4">
                      <span className="inline-flex gap-1.5 text-ink-400">
                        {m.webSearch && <Globe className="h-3.5 w-3.5" aria-label="Recherche web" />}
                        {m.vision && <ImageIcon className="h-3.5 w-3.5" aria-label="Images" />}
                        {m.pdf && <FileText className="h-3.5 w-3.5" aria-label="PDF" />}
                      </span>
                    </td>
                    {APP_IDS.map((a) => (
                      <td key={a} className="px-3 py-2 text-center">
                        <input type="radio" name={`default-${a}`} checked={defaults[a] === m.id} disabled={!on} onChange={() => setDefaults((d) => ({ ...d, [a]: m.id }))} aria-label={`${m.id} par défaut dans ${APPS[a].name}`} />
                      </td>
                    ))}
                  </tr>
                );
              })}
            </tbody>
          </table>
          {!shown.length && <p className="px-5 py-6 text-[13px] text-ink-500">Aucun modèle ne correspond.</p>}
        </div>
      )}
    </Card>
  );
}
