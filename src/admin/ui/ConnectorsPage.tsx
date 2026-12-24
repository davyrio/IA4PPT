import { ReactNode, useCallback, useEffect, useMemo, useState } from 'react';
import { ArrowLeft, Check, ChevronDown, ChevronRight, ExternalLink, KeyRound, Loader2, LogIn, LogOut, Plug, Plus, RefreshCw, Search, ShieldAlert, Trash2, Wand2 } from 'lucide-react';
import {
  AdminConnector,
  AdminError,
  ConnectorMode,
  connectorLogin,
  connectorLogout,
  connectorMe,
  createConnector,
  deleteConnector,
  Discovery,
  discoverConnector,
  listConnectors,
  McpToolInfo,
  registerConnector,
  testConnectorApi,
  updateConnector,
} from '../api';
import { AppBadge, Badge, Card, Empty, Field, Loading, Notice, Page, Row, Spinner, Switch } from './kit';
import { APP_IDS, APPS } from '../../apps/app';
import { go, useAdmin, when } from './hooks';

/**
 * Connecteurs MCP : liste, création (découverte de l'authentification à partir de l'URL), fiche
 * (authentification, test avec le compte de l'admin, outils autorisés, consignes du serveur).
 */

const MODE: Record<ConnectorMode, { label: string; hint: string; tone: 'info' | 'neutral' | 'warning' }> = {
  oauth: { label: 'Connexion utilisateur', hint: "Chaque utilisateur se connecte avec son propre compte chez l'éditeur (OAuth).", tone: 'info' },
  header: { label: 'Clé du service', hint: "Une clé fixe, saisie ici, est envoyée pour tous les utilisateurs.", tone: 'warning' },
  none: { label: 'Sans authentification', hint: 'Le serveur répond sans connexion.', tone: 'neutral' },
};

const host = (u?: string) => {
  try {
    return u ? new URL(u).host : '';
  } catch {
    return u ?? '';
  }
};

export default function ConnectorsPage({ id }: { id?: string }) {
  if (id === 'nouveau') return <NewConnector />;
  if (id) return <ConnectorDetail id={id} />;
  return <ConnectorList />;
}

// ——— Liste ———

function ConnectorList() {
  const { notify, fail } = useAdmin();
  const [data, setData] = useState<Awaited<ReturnType<typeof listConnectors>> | null>(null);
  const load = useCallback(() => {
    listConnectors()
      .then(setData)
      .catch((e) => notify(fail(e), 'error'));
  }, [fail, notify]);
  useEffect(load, [load]);

  const toggle = async (c: AdminConnector, enabled: boolean) => {
    try {
      await updateConnector(c.id, { enabled });
      notify(enabled ? `${c.name} est proposé aux utilisateurs.` : `${c.name} n'est plus proposé aux utilisateurs.`);
      load();
    } catch (e) {
      notify(fail(e), 'error');
    }
  };

  return (
    <Page
      title="Connecteurs"
      description="Serveurs MCP que l'IA peut consulter pendant la conversation (données comptables, CRM, documents…). Un connecteur activé apparaît dans le menu « + » du volet ; s'il demande une connexion, chaque utilisateur se connecte avec son propre compte."
      actions={
        <button className="btn-primary px-3 py-1.5 text-[13px]" onClick={() => go('connecteurs', 'nouveau')}>
          <Plus className="h-4 w-4" /> Ajouter un connecteur
        </button>
      }
    >
      {!data ? (
        <Loading />
      ) : data.connectors.length === 0 ? (
        <Card>
          <Empty
            icon={<Plug className="h-5 w-5" />}
            title="Aucun connecteur"
            action={
              <button className="btn-primary px-3 py-1.5 text-[13px]" onClick={() => go('connecteurs', 'nouveau')}>
                <Plus className="h-4 w-4" /> Ajouter un connecteur
              </button>
            }
          >
            Donnez l'adresse d'un serveur MCP : InexIA découvre seul la façon de s'y connecter.
          </Empty>
        </Card>
      ) : (
        <Card padded={false}>
          <table className="w-full text-left text-[13px]">
            <thead className="text-[11.5px] uppercase tracking-wide text-ink-400">
              <tr className="border-b border-ink-100 dark:border-ink-800">
                <th className="px-5 py-2.5">Connecteur</th>
                <th className="py-2.5">Authentification</th>
                <th className="py-2.5">Applications</th>
                <th className="py-2.5">Outils</th>
                <th className="py-2.5">Utilisateurs</th>
                <th className="px-5 py-2.5 text-right">Proposé aux utilisateurs</th>
              </tr>
            </thead>
            <tbody>
              {data.connectors.map((c) => (
                <tr key={c.id} className="cursor-pointer border-b border-ink-100 last:border-0 hover:bg-ink-50 dark:border-ink-800 dark:hover:bg-ink-800/40" onClick={() => go('connecteurs', c.id)}>
                  <td className="px-5 py-3">
                    <div className="flex items-center gap-3">
                      <span className="flex h-9 w-9 items-center justify-center rounded-lg bg-ink-100 text-[12px] font-semibold uppercase text-ink-600 dark:bg-ink-800">{c.name.slice(0, 2)}</span>
                      <div className="min-w-0">
                        <p className="font-medium">{c.name}</p>
                        <p className="truncate font-mono text-[11.5px] text-ink-500">{c.url}</p>
                      </div>
                    </div>
                  </td>
                  <td className="py-3">
                    <Badge tone={MODE[c.auth.mode].tone}>{MODE[c.auth.mode].label}</Badge>
                  </td>
                  <td className="py-3">
                    <span className="flex gap-1">{(c.apps ?? APP_IDS).map((a) => <AppBadge key={a} app={a} />)}</span>
                  </td>
                  <td className="py-3 text-ink-600 dark:text-ink-300">{c.allowedTools ? `${c.allowedTools.length} choisis` : 'Lecture seule'}</td>
                  <td className="py-3 tabular-nums text-ink-600 dark:text-ink-300">{c.auth.mode === 'oauth' ? `${data.connected[c.id] ?? 0} connecté${(data.connected[c.id] ?? 0) > 1 ? 's' : ''}` : 'Tous'}</td>
                  <td className="px-5 py-3 text-right" onClick={(e) => e.stopPropagation()}>
                    <Switch checked={c.enabled} onChange={(v) => toggle(c, v)} label={`Proposer ${c.name}`} />
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </Card>
      )}
      {data && (
        <p className="text-[12.5px] text-ink-500">
          Adresse de retour des connexions OAuth : <code className="rounded bg-ink-100 px-1.5 py-0.5 font-mono text-[11.5px] dark:bg-ink-800">{data.redirectUri}</code>. Elle est déclarée automatiquement aux éditeurs qui proposent l'inscription automatique ; à fournir sinon.
        </p>
      )}
    </Page>
  );
}

// ——— Création ———

function DiscoveryResult({ d }: { d: Discovery }) {
  return (
    <div className="space-y-3">
      <div className="flex flex-wrap items-center gap-2">
        <Badge tone={MODE[d.auth.mode].tone}>{MODE[d.auth.mode].label}</Badge>
        {d.server?.name && (
          <Badge>
            {d.server.name}
            {d.server.version ? ` ${d.server.version.slice(0, 12)}` : ''}
          </Badge>
        )}
        {d.auth.resourceName && <Badge>{d.auth.resourceName}</Badge>}
      </div>
      <p className="text-[13px] text-ink-600 dark:text-ink-300">{MODE[d.auth.mode].hint}</p>
      <ol className="space-y-1.5">
        {d.steps.map((s) => (
          <li key={s} className="flex items-start gap-2 text-[12.5px] text-ink-600 dark:text-ink-300">
            <Check className="mt-0.5 h-3.5 w-3.5 shrink-0 text-emerald-600" />
            <span className="break-all">{s}</span>
          </li>
        ))}
      </ol>
      {d.warnings.map((w) => (
        <Notice key={w} tone="warning">
          {w}
        </Notice>
      ))}
      {d.auth.mode === 'oauth' && (
        <dl className="rounded-xl bg-ink-50 px-4 py-2 dark:bg-ink-950/40">
          <Row label="Page de connexion">{host(d.auth.authorizationEndpoint)}</Row>
          <Row label="Serveur de jetons">{host(d.auth.tokenEndpoint)}</Row>
          <Row label="Inscription automatique">{d.auth.registrationEndpoint ? 'Oui' : 'Non'}</Row>
          {!!d.auth.scopes?.length && <Row label="Autorisations demandées">{d.auth.scopes.join(', ')}</Row>}
        </dl>
      )}
    </div>
  );
}

function NewConnector() {
  const { notify, fail } = useAdmin();
  const [url, setUrl] = useState('');
  const [discovering, setDiscovering] = useState(false);
  const [d, setD] = useState<Discovery | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [name, setName] = useState('');
  const [description, setDescription] = useState('');
  const [headerName, setHeaderName] = useState('Authorization');
  const [headerValue, setHeaderValue] = useState('');
  const [clientId, setClientId] = useState('');
  const [clientSecret, setClientSecret] = useState('');
  const [creating, setCreating] = useState(false);

  const discover = async () => {
    setDiscovering(true);
    setError(null);
    setD(null);
    try {
      const r = await discoverConnector(url);
      setD(r);
      setUrl(r.url);
      setName((n) => n || r.auth.resourceName?.replace(/\s*MCP( Server)?$/i, '') || r.server?.name?.replace(/[-_]?mcp$/i, '') || host(r.url).split('.')[0]);
    } catch (e) {
      setError(fail(e));
    } finally {
      setDiscovering(false);
    }
  };

  const create = async () => {
    if (!d) return;
    setCreating(true);
    try {
      const c = await createConnector({
        name,
        url: d.url,
        description,
        enabled: false,
        auth: d.auth,
        server: d.server,
        discoveredAt: new Date().toISOString(),
        ...(d.auth.mode === 'header' ? { headerName, headerValue } : {}),
        ...(d.auth.mode === 'oauth' && !d.auth.registrationEndpoint ? { clientId, clientSecret } : {}),
      });
      if (d.auth.mode === 'oauth' && d.auth.registrationEndpoint) await registerConnector(c.id);
      notify(`Connecteur « ${c.name} » créé. Testez-le avant de le proposer aux utilisateurs.`);
      go('connecteurs', c.id);
    } catch (e) {
      notify(fail(e), 'error');
    } finally {
      setCreating(false);
    }
  };

  const ready = !!d && !!name.trim() && (d.auth.mode !== 'header' || !!headerValue.trim()) && (d.auth.mode !== 'oauth' || !!d.auth.registrationEndpoint || !!clientId.trim());

  return (
    <Page title="Ajouter un connecteur" description="Donnez l'adresse du serveur MCP : la façon de s'y connecter est découverte automatiquement." back={<BackLink />}>
      <div className="grid gap-6 lg:grid-cols-5">
        <div className="space-y-6 lg:col-span-3">
          <Card title="1. Adresse du serveur MCP" description="Elle se termine souvent par /mcp. HTTPS obligatoire.">
            <form
              className="flex gap-2"
              onSubmit={(e) => {
                e.preventDefault();
                discover();
              }}
            >
              <input className="field font-mono text-[13px]" placeholder="https://exemple.fr/mcp" value={url} onChange={(e) => setUrl(e.target.value)} autoFocus />
              <button className="btn-primary shrink-0 px-3 text-[13px]" disabled={discovering || !url.trim()}>
                {discovering ? <Loader2 className="h-4 w-4 animate-spin" /> : <Wand2 className="h-4 w-4" />} Découvrir
              </button>
            </form>
            {error && (
              <div className="mt-3">
                <Notice tone="danger">{error}</Notice>
              </div>
            )}
          </Card>

          {d && (
            <Card
              title="2. Réglages"
              footer={
                <>
                  <span className="text-[12.5px] text-ink-500">Le connecteur est créé désactivé : testez-le, choisissez les outils, puis proposez-le.</span>
                  <button className="btn-primary ml-auto px-3 py-1.5 text-[13px]" onClick={create} disabled={!ready || creating}>
                    {creating && <Loader2 className="h-3.5 w-3.5 animate-spin" />} Créer le connecteur
                  </button>
                </>
              }
            >
              <div className="space-y-4">
                <Field label="Nom affiché aux utilisateurs">
                  <input className="field" value={name} onChange={(e) => setName(e.target.value)} />
                </Field>
                <Field label="Description pour l'IA" hint="Dites quand l'utiliser : quelles données il donne, pour quels besoins. Les consignes propres au serveur sont ajoutées automatiquement.">
                  <textarea className="field text-[13px]" rows={3} value={description} onChange={(e) => setDescription(e.target.value)} placeholder="Ex. Données comptables et sociales des dossiers clients : chiffre d'affaires, comptes, paie…" />
                </Field>
                {d.auth.mode === 'header' && (
                  <div className="grid gap-4 sm:grid-cols-[12rem_1fr]">
                    <Field label="En-tête">
                      <input className="field font-mono text-[13px]" value={headerName} onChange={(e) => setHeaderName(e.target.value)} />
                    </Field>
                    <Field label="Valeur (clé du service)" hint="Exemple : « Bearer sk-… ». Enregistrée sur le serveur, jamais envoyée au volet.">
                      <input className="field font-mono text-[13px]" type="password" value={headerValue} onChange={(e) => setHeaderValue(e.target.value)} autoComplete="off" />
                    </Field>
                  </div>
                )}
                {d.auth.mode === 'oauth' && !d.auth.registrationEndpoint && (
                  <div className="grid gap-4 sm:grid-cols-2">
                    <Field label="Identifiant client" hint="Fourni par l'éditeur, pour l'adresse de retour de ce serveur.">
                      <input className="field font-mono text-[13px]" value={clientId} onChange={(e) => setClientId(e.target.value)} />
                    </Field>
                    <Field label="Secret client (facultatif)">
                      <input className="field font-mono text-[13px]" type="password" value={clientSecret} onChange={(e) => setClientSecret(e.target.value)} autoComplete="off" />
                    </Field>
                  </div>
                )}
              </div>
            </Card>
          )}
        </div>
        <div className="lg:col-span-2">
          <Card title="Découverte" description="Ce que le serveur a indiqué.">
            {discovering ? <Spinner label="Interrogation du serveur…" /> : d ? <DiscoveryResult d={d} /> : <p className="text-[13px] text-ink-500">Saisissez l'adresse puis « Découvrir ».</p>}
          </Card>
        </div>
      </div>
    </Page>
  );
}

const BackLink = () => (
  <button className="inline-flex items-center gap-1 text-[13px] text-ink-500 hover:text-ink-800" onClick={() => go('connecteurs')}>
    <ArrowLeft className="h-3.5 w-3.5" /> Connecteurs
  </button>
);

// ——— Fiche ———

function ConnectorDetail({ id }: { id: string }) {
  const { notify, fail } = useAdmin();
  const [c, setC] = useState<AdminConnector | null>(null);
  const [users, setUsers] = useState(0);
  const [missing, setMissing] = useState(false);
  const [name, setName] = useState('');
  const [description, setDescription] = useState('');
  const [saving, setSaving] = useState(false);
  const [me, setMe] = useState<{ connected: boolean; connectedAt?: string } | null>(null);
  const [test, setTest] = useState<{ state: 'idle' | 'running' | 'login' | 'error' | 'ok'; message?: string; tools?: McpToolInfo[]; server?: AdminConnector['server'] }>({ state: 'idle' });
  const [deleting, setDeleting] = useState(false);

  const load = useCallback(async () => {
    try {
      const l = await listConnectors();
      const x = l.connectors.find((y) => y.id === id);
      if (!x) return setMissing(true);
      setC(x);
      setUsers(l.connected[id] ?? 0);
      setName(x.name);
      setDescription(x.description);
      setMe(await connectorMe(id));
    } catch (e) {
      notify(fail(e), 'error');
    }
  }, [id, fail, notify]);
  useEffect(() => {
    load();
  }, [load]);

  const runTest = useCallback(async () => {
    setTest((t) => ({ ...t, state: 'running' }));
    try {
      const r = await testConnectorApi(id);
      setTest({ state: 'ok', tools: r.tools, server: r.server });
      // Nom, version et consignes du serveur gardés avec le connecteur (consignes transmises à l'IA)
      setC((cur) => {
        if (cur && JSON.stringify(cur.server ?? {}) !== JSON.stringify(r.server)) updateConnector(id, { server: r.server }).catch(() => undefined);
        return cur && { ...cur, server: r.server };
      });
    } catch (e) {
      if (e instanceof AdminError && e.needsLogin) setTest({ state: 'login', message: e.message });
      else setTest({ state: 'error', message: fail(e) });
    }
  }, [id, fail]);

  // Test lancé à l'ouverture quand l'admin est déjà connecté (ou sans connexion nécessaire)
  useEffect(() => {
    if (me?.connected && test.state === 'idle') runTest();
  }, [me, test.state, runTest]);

  // Fin de connexion dans la fenêtre ouverte : nouveau test
  useEffect(() => {
    const on = (e: MessageEvent) => {
      if (e.origin !== location.origin || (e.data as { type?: string })?.type !== 'inexia-oauth') return;
      const m = e.data as { status: string; message?: string };
      if (m.status === 'ok') {
        notify('Connecté avec votre compte.');
        connectorMe(id).then(setMe);
        runTest();
      } else notify(m.message || 'Connexion impossible.', 'error');
    };
    window.addEventListener('message', on);
    return () => window.removeEventListener('message', on);
  }, [id, notify, runTest]);

  const login = async () => {
    // Fenêtre ouverte tout de suite (sinon bloquée), adresse donnée ensuite
    const w = window.open('about:blank', 'inexia-oauth', 'width=540,height=760');
    try {
      const r = await connectorLogin(id);
      if (w) w.location.href = r.url;
      else location.href = r.url;
    } catch (e) {
      w?.close();
      notify(fail(e), 'error');
    }
  };
  const logout = async () => {
    await connectorLogout(id).catch((e) => notify(fail(e), 'error'));
    setMe(await connectorMe(id));
    setTest({ state: 'idle' });
    notify('Votre connexion a été retirée.');
  };

  const save = async (patch: Parameters<typeof updateConnector>[1], message: string) => {
    setSaving(true);
    try {
      const x = await updateConnector(id, patch);
      setC(x);
      setName(x.name);
      setDescription(x.description);
      notify(message);
      return true;
    } catch (e) {
      notify(fail(e), 'error');
      return false;
    } finally {
      setSaving(false);
    }
  };

  const rediscover = async () => {
    if (!c) return;
    try {
      const d = await discoverConnector(c.url);
      const same = JSON.stringify(d.auth) === JSON.stringify(c.auth);
      if (same) return notify("Rien n'a changé côté serveur.", 'info');
      await save({ auth: d.auth, server: { ...c.server, ...d.server }, discoveredAt: new Date().toISOString() }, "Authentification mise à jour d'après le serveur.");
      if (d.auth.mode === 'oauth' && d.auth.registrationEndpoint && d.auth.authorizationServer !== c.auth.authorizationServer) await registerConnector(id);
      load();
    } catch (e) {
      notify(fail(e), 'error');
    }
  };

  const reregister = async () => {
    try {
      setC(await registerConnector(id));
      notify("Application réinscrite. Les utilisateurs devront se reconnecter.");
      load();
    } catch (e) {
      notify(fail(e), 'error');
    }
  };

  const remove = async () => {
    try {
      await deleteConnector(id);
      notify(`Connecteur « ${c?.name} » supprimé.`);
      go('connecteurs');
    } catch (e) {
      notify(fail(e), 'error');
    }
  };

  if (missing)
    return (
      <Page title="Connecteur introuvable" back={<BackLink />}>
        <Card>
          <Empty title="Ce connecteur n'existe plus." />
        </Card>
      </Page>
    );
  if (!c) return <Loading />;
  const generalChanged = name !== c.name || description !== c.description;

  return (
    <Page
      title={c.name}
      back={<BackLink />}
      description={<span className="font-mono text-[12.5px]">{c.url}</span>}
      actions={
        <label className="flex items-center gap-2.5 rounded-xl border border-ink-200 bg-white px-3 py-2 text-[13px] dark:border-ink-700 dark:bg-ink-900">
          <span className={c.enabled ? 'font-medium text-emerald-700 dark:text-emerald-300' : 'text-ink-600'}>{c.enabled ? 'Proposé aux utilisateurs' : 'Non proposé aux utilisateurs'}</span>
          <Switch checked={c.enabled} onChange={(v) => save({ enabled: v }, v ? `${c.name} est proposé aux utilisateurs.` : `${c.name} n'est plus proposé aux utilisateurs.`)} label="Proposer aux utilisateurs" />
        </label>
      }
    >
      <div className="grid gap-6 lg:grid-cols-3">
        <div className="space-y-6 lg:col-span-2">
          <Card
            title="Général"
            footer={
              generalChanged ? (
                <>
                  <button className="ml-auto text-[13px] text-ink-500 hover:underline" onClick={() => (setName(c.name), setDescription(c.description))}>
                    Annuler
                  </button>
                  <button className="btn-primary px-3 py-1.5 text-[13px]" disabled={saving || !name.trim()} onClick={() => save({ name, description }, 'Connecteur enregistré.')}>
                    {saving && <Loader2 className="h-3.5 w-3.5 animate-spin" />} Enregistrer
                  </button>
                </>
              ) : undefined
            }
          >
            <div className="space-y-4">
              <Field label="Nom affiché aux utilisateurs">
                <input className="field" value={name} onChange={(e) => setName(e.target.value)} />
              </Field>
              <Field label="Description pour l'IA" hint="Quand utiliser ce connecteur : données disponibles, besoins couverts.">
                <textarea className="field text-[13px]" rows={3} value={description} onChange={(e) => setDescription(e.target.value)} />
              </Field>
            </div>
          </Card>

          <Tools connector={c} test={test} onTest={runTest} onLogin={login} onSave={(allowedTools) => save({ allowedTools }, allowedTools ? `${allowedTools.length} outil${allowedTools.length > 1 ? 's' : ''} autorisé${allowedTools.length > 1 ? 's' : ''}.` : 'Outils en lecture seule autorisés automatiquement.')} />

          {c.server?.instructions && (
            <Card title="Consignes du serveur pour l'IA" description="Fournies par le serveur MCP (vocabulaire, choix des outils, limites) et transmises à l'IA avec la description.">
              <pre className="max-h-72 overflow-auto whitespace-pre-wrap rounded-xl bg-ink-50 p-4 font-sans text-[12.5px] leading-relaxed text-ink-700 dark:bg-ink-950/40 dark:text-ink-200">{c.server.instructions.trim()}</pre>
            </Card>
          )}
        </div>

        <div className="space-y-6">
          <Card title="Authentification" description={MODE[c.auth.mode].hint}>
            <dl className="-my-2 divide-y divide-ink-100 dark:divide-ink-800">
              <Row label="Mode">
                <Badge tone={MODE[c.auth.mode].tone}>{MODE[c.auth.mode].label}</Badge>
              </Row>
              {c.auth.mode === 'oauth' && (
                <>
                  <Row label="Connexion">{host(c.auth.authorizationEndpoint)}</Row>
                  <Row label="Jetons">{host(c.auth.tokenEndpoint)}</Row>
                  {!!c.auth.scopes?.length && <Row label="Autorisations">{c.auth.scopes.join(', ')}</Row>}
                  <Row label="Client">
                    {c.client?.clientId ? (
                      <span className="flex flex-col items-start gap-1">
                        <code className="font-mono text-[12px]" title={c.client.clientId}>
                          {c.client.clientId.slice(0, 12)}…
                        </code>
                        <Badge tone="neutral">{c.client.registered === 'manual' ? 'saisi' : 'inscription automatique'}</Badge>
                      </span>
                    ) : (
                      <Badge tone="warning">non inscrit</Badge>
                    )}
                  </Row>
                  <Row label="Adresse de retour">
                    {c.client?.redirectOk ? <Badge tone="success" dot>conforme</Badge> : <Badge tone="warning" dot>{c.client?.redirectUri ? 'autre adresse' : 'à inscrire'}</Badge>}
                  </Row>
                </>
              )}
              {c.auth.mode === 'header' && (
                <>
                  <Row label="En-tête">
                    <code className="font-mono text-[12px]">{c.header?.name}</code>
                  </Row>
                  <Row label="Clé">{c.header?.set ? <span className="font-mono text-[12px]">{c.header.mask}</span> : <Badge tone="warning">absente</Badge>}</Row>
                </>
              )}
              <Row label="Découverte">{when(c.discoveredAt)}</Row>
            </dl>
            {c.auth.mode === 'header' && <HeaderKey connector={c} onSave={(headerValue, headerName) => save({ headerValue, headerName }, 'Clé du service enregistrée.')} />}
            {c.auth.mode === 'oauth' && !c.auth.registrationEndpoint && <ManualClient connector={c} onSave={(clientId, clientSecret) => save({ clientId, clientSecret }, 'Client OAuth enregistré.')} />}
            <div className="mt-4 flex flex-wrap gap-2">
              <button className="btn-secondary px-2.5 py-1 text-[12.5px]" onClick={rediscover}>
                <RefreshCw className="h-3.5 w-3.5" /> Redécouvrir
              </button>
              {c.auth.mode === 'oauth' && c.auth.registrationEndpoint && (
                <button className="btn-secondary px-2.5 py-1 text-[12.5px]" onClick={reregister} title="Nouvelle inscription de l'application auprès de l'éditeur (les utilisateurs devront se reconnecter)">
                  <KeyRound className="h-3.5 w-3.5" /> Réinscrire
                </button>
              )}
            </div>
          </Card>

          {c.auth.mode === 'oauth' && (
            <Card title="Mon compte" description="Votre propre connexion, pour tester le connecteur et lire ses outils.">
              {me?.connected ? (
                <div className="flex items-center gap-3">
                  <Badge tone="success" dot>
                    Connecté
                  </Badge>
                  <span className="text-[12.5px] text-ink-500">depuis le {when(me.connectedAt)}</span>
                  <button className="ml-auto inline-flex items-center gap-1 text-[12.5px] text-ink-500 hover:text-ink-800" onClick={logout}>
                    <LogOut className="h-3.5 w-3.5" /> Se déconnecter
                  </button>
                </div>
              ) : (
                <button className="btn-primary px-3 py-1.5 text-[13px]" onClick={login}>
                  <LogIn className="h-4 w-4" /> Se connecter à {host(c.auth.authorizationEndpoint)}
                </button>
              )}
            </Card>
          )}

          <Card title="Applications" description="Où ce connecteur est proposé.">
            <div className="space-y-2.5">
              {APP_IDS.map((a) => {
                const apps = c.apps ?? APP_IDS;
                return (
                  <label key={a} className="flex items-center gap-3 text-[13.5px]">
                    <Switch checked={apps.includes(a)} disabled={saving} onChange={(v) => save({ apps: APP_IDS.filter((x) => (x === a ? v : apps.includes(x))) }, `${c.name} ${v ? 'est proposé' : "n'est plus proposé"} dans ${APPS[a].name}.`)} label={`Proposer dans ${APPS[a].name}`} />
                    {APPS[a].name}
                  </label>
                );
              })}
            </div>
          </Card>

          <Card title="Utilisation">
            <dl className="-my-2 divide-y divide-ink-100 dark:divide-ink-800">
              <Row label="Utilisateurs connectés">{c.auth.mode === 'oauth' ? users : 'Sans objet'}</Row>
              <Row label="Serveur">{c.server?.name ? `${c.server.name}${c.server.version ? ` · ${c.server.version.slice(0, 12)}` : ''}` : '—'}</Row>
              <Row label="Protocole MCP">{c.server?.protocol ?? '—'}</Row>
            </dl>
          </Card>

          <Card title="Supprimer le connecteur" description="Retire le connecteur, son client OAuth et les connexions de tous les utilisateurs.">
            {deleting ? (
              <div className="flex items-center gap-2">
                <span className="flex-1 text-[13px] text-ink-700 dark:text-ink-200">Supprimer « {c.name} » ?</span>
                <button className="rounded-lg bg-red-600 px-3 py-1.5 text-[13px] font-medium text-white hover:bg-red-700" onClick={remove}>
                  Supprimer
                </button>
                <button className="rounded-lg px-3 py-1.5 text-[13px] text-ink-500 hover:bg-ink-100 dark:hover:bg-ink-800" onClick={() => setDeleting(false)}>
                  Annuler
                </button>
              </div>
            ) : (
              <button className="inline-flex items-center gap-1.5 rounded-lg border border-red-200 px-3 py-1.5 text-[13px] text-red-700 hover:bg-red-50 dark:border-red-900 dark:text-red-300 dark:hover:bg-red-900/20" onClick={() => setDeleting(true)}>
                <Trash2 className="h-3.5 w-3.5" /> Supprimer…
              </button>
            )}
          </Card>
        </div>
      </div>
    </Page>
  );
}

function HeaderKey({ connector: c, onSave }: { connector: AdminConnector; onSave: (value: string, name: string) => Promise<boolean> }) {
  const [value, setValue] = useState('');
  const [name, setName] = useState(c.header?.name ?? 'Authorization');
  return (
    <div className="mt-4 space-y-2">
      <input className="field font-mono text-[12.5px]" value={name} onChange={(e) => setName(e.target.value)} aria-label="En-tête" />
      <div className="flex gap-2">
        <input className="field font-mono text-[12.5px]" type="password" placeholder={c.header?.set ? 'Nouvelle valeur' : 'Bearer …'} value={value} onChange={(e) => setValue(e.target.value)} autoComplete="off" />
        <button className="btn-primary shrink-0 px-3 text-[13px]" disabled={!value.trim()} onClick={async () => (await onSave(value, name)) && setValue('')}>
          Enregistrer
        </button>
      </div>
    </div>
  );
}

function ManualClient({ connector: c, onSave }: { connector: AdminConnector; onSave: (id: string, secret: string) => Promise<boolean> }) {
  const [id, setId] = useState(c.client?.clientId ?? '');
  const [secret, setSecret] = useState('');
  return (
    <div className="mt-4 space-y-2">
      <input className="field font-mono text-[12.5px]" placeholder="Identifiant client" value={id} onChange={(e) => setId(e.target.value)} />
      <div className="flex gap-2">
        <input className="field font-mono text-[12.5px]" type="password" placeholder={c.client?.hasSecret ? 'Secret (inchangé)' : 'Secret (facultatif)'} value={secret} onChange={(e) => setSecret(e.target.value)} autoComplete="off" />
        <button className="btn-primary shrink-0 px-3 text-[13px]" disabled={!id.trim()} onClick={async () => (await onSave(id, secret)) && setSecret('')}>
          Enregistrer
        </button>
      </div>
    </div>
  );
}

// ——— Outils ———

function Tools({
  connector: c,
  test,
  onTest,
  onLogin,
  onSave,
}: {
  connector: AdminConnector;
  test: { state: string; message?: string; tools?: McpToolInfo[] };
  onTest: () => void;
  onLogin: () => void;
  onSave: (allowed: string[] | null) => Promise<boolean>;
}) {
  const tools = useMemo(() => test.tools ?? [], [test.tools]);
  const [manual, setManual] = useState(!!c.allowedTools);
  const [picked, setPicked] = useState<Set<string>>(new Set(c.allowedTools ?? []));
  const [q, setQ] = useState('');
  const [open, setOpen] = useState<string | null>(null);
  useEffect(() => {
    setManual(!!c.allowedTools);
    setPicked(new Set(c.allowedTools ?? tools.filter((t) => t.annotations?.readOnlyHint).map((t) => t.name)));
  }, [c.allowedTools, tools]);

  const isOn = (t: McpToolInfo) => (manual ? picked.has(t.name) : t.annotations?.readOnlyHint === true);
  const groups = useMemo(() => {
    const m = new Map<string, McpToolInfo[]>();
    for (const t of tools.filter((x) => !q.trim() || `${x.name} ${x.title ?? ''} ${x.description ?? ''}`.toLowerCase().includes(q.trim().toLowerCase()))) {
      const g = t.name.includes('--') ? t.name.split('--')[0] : t.name.includes('_') ? t.name.split('_')[0] : 'outils';
      m.set(g, [...(m.get(g) ?? []), t]);
    }
    return [...m];
  }, [tools, q]);
  const changed = manual !== !!c.allowedTools || (manual && JSON.stringify([...picked].sort()) !== JSON.stringify([...(c.allowedTools ?? [])].sort()));
  const writes = tools.filter((t) => !t.annotations?.readOnlyHint);
  const count = tools.filter(isOn).length;

  const set = (names: string[], on: boolean) =>
    setPicked((p) => {
      const n = new Set(p);
      for (const x of names) if (on) n.add(x);
      else n.delete(x);
      return n;
    });

  let body: ReactNode;
  if (test.state === 'running' || (test.state === 'idle' && !tools.length))
    body =
      test.state === 'running' ? (
        <div className="px-5 py-8">
          <Spinner label="Lecture des outils du serveur…" />
        </div>
      ) : (
        <div className="px-5 py-6">
          <button className="btn-secondary px-3 py-1.5 text-[13px]" onClick={onTest}>
            Lire les outils
          </button>
        </div>
      );
  else if (test.state === 'login')
    body = (
      <div className="p-5">
        <Notice
          tone="info"
          title="Connexion nécessaire"
          action={
            <button className="btn-primary px-3 py-1.5 text-[13px]" onClick={onLogin}>
              <LogIn className="h-4 w-4" /> Se connecter
            </button>
          }
        >
          Connectez-vous avec votre compte pour lire les outils du serveur.
        </Notice>
      </div>
    );
  else if (test.state === 'error')
    body = (
      <div className="p-5">
        <Notice
          tone="danger"
          title="Test en échec"
          action={
            <button className="btn-secondary px-2.5 py-1 text-[12.5px]" onClick={onTest}>
              Réessayer
            </button>
          }
        >
          {test.message}
        </Notice>
      </div>
    );
  else
    body = (
      <>
        <div className="flex flex-wrap items-center gap-3 border-b border-ink-100 px-5 py-3 dark:border-ink-800">
          <div className="flex rounded-lg border border-ink-200 p-0.5 text-[12.5px] dark:border-ink-700">
            <button onClick={() => setManual(false)} className={`rounded-md px-2.5 py-1 ${!manual ? 'bg-ink-900 text-white dark:bg-ink-100 dark:text-ink-900' : 'text-ink-600 hover:bg-ink-100 dark:text-ink-300 dark:hover:bg-ink-800'}`}>
              Lecture seule (automatique)
            </button>
            <button onClick={() => setManual(true)} className={`rounded-md px-2.5 py-1 ${manual ? 'bg-ink-900 text-white dark:bg-ink-100 dark:text-ink-900' : 'text-ink-600 hover:bg-ink-100 dark:text-ink-300 dark:hover:bg-ink-800'}`}>
              Sélection
            </button>
          </div>
          <div className="relative w-60">
            <Search className="pointer-events-none absolute left-3 top-1/2 h-4 w-4 -translate-y-1/2 text-ink-400" />
            <input className="field py-1.5 pl-9 text-[13px]" placeholder="Rechercher un outil" value={q} onChange={(e) => setQ(e.target.value)} />
          </div>
          <span className="ml-auto text-[12.5px] tabular-nums text-ink-500">
            {count} autorisé{count > 1 ? 's' : ''} sur {tools.length}
          </span>
        </div>
        {!manual && writes.length > 0 && (
          <div className="px-5 pt-4">
            <Notice tone="warning">
              {writes.length} outil{writes.length > 1 ? 's' : ''} ne se déclare{writes.length > 1 ? 'nt' : ''} pas en lecture seule et reste{writes.length > 1 ? 'nt' : ''} bloqué{writes.length > 1 ? 's' : ''}. Passez en « Sélection » pour l'autoriser.
            </Notice>
          </div>
        )}
        <div className="max-h-[32rem] overflow-y-auto">
          {groups.map(([g, list]) => (
            <div key={g}>
              <div className="sticky top-0 z-10 flex items-center gap-2 border-b border-ink-100 bg-ink-50/95 px-5 py-1.5 text-[11.5px] font-semibold uppercase tracking-wide text-ink-500 backdrop-blur dark:border-ink-800 dark:bg-ink-950/90">
                {g} <span className="font-normal normal-case tracking-normal text-ink-400">{list.length}</span>
                {manual && (
                  <span className="ml-auto flex gap-2 font-normal normal-case tracking-normal">
                    <button className="hover:underline" onClick={() => set(list.map((t) => t.name), true)}>
                      tout autoriser
                    </button>
                    <button className="hover:underline" onClick={() => set(list.map((t) => t.name), false)}>
                      tout bloquer
                    </button>
                  </span>
                )}
              </div>
              <ul className="divide-y divide-ink-100 dark:divide-ink-800">
                {list.map((t) => (
                  <li key={t.name} className="px-5 py-2">
                    <div className="flex items-center gap-3">
                      <Switch checked={isOn(t)} disabled={!manual} onChange={(v) => set([t.name], v)} label={`Autoriser ${t.name}`} />
                      <button className="flex min-w-0 flex-1 items-center gap-1.5 text-left" onClick={() => setOpen(open === t.name ? null : t.name)}>
                        {open === t.name ? <ChevronDown className="h-3.5 w-3.5 shrink-0 text-ink-400" /> : <ChevronRight className="h-3.5 w-3.5 shrink-0 text-ink-400" />}
                        <span className="truncate font-mono text-[12.5px]">{t.name}</span>
                        {(t.title || t.annotations?.title) && <span className="truncate text-[12.5px] text-ink-500">· {t.title || t.annotations?.title}</span>}
                      </button>
                      {t.annotations?.readOnlyHint ? (
                        <Badge tone="success">lecture</Badge>
                      ) : (
                        <Badge tone="warning" title="Le serveur ne déclare pas cet outil en lecture seule">
                          <ShieldAlert className="h-3 w-3" /> écriture possible
                        </Badge>
                      )}
                    </div>
                    {open === t.name && (
                      <div className="ml-12 mt-2 space-y-2">
                        {t.description && <p className="whitespace-pre-wrap text-[12.5px] text-ink-600 dark:text-ink-300">{t.description}</p>}
                        {t.inputSchema && (
                          <pre className="max-h-48 overflow-auto rounded-lg bg-ink-50 p-3 font-mono text-[11px] text-ink-600 dark:bg-ink-950/40 dark:text-ink-300">{JSON.stringify(t.inputSchema, null, 2)}</pre>
                        )}
                      </div>
                    )}
                  </li>
                ))}
              </ul>
            </div>
          ))}
        </div>
      </>
    );

  return (
    <Card
      title="Outils"
      description="Ce que l'IA peut appeler. Par défaut, seuls les outils que le serveur déclare en lecture seule sont autorisés."
      padded={false}
      actions={
        tools.length > 0 && (
          <button className="btn-secondary px-2.5 py-1 text-[12.5px]" onClick={onTest}>
            <RefreshCw className="h-3.5 w-3.5" /> Relire
          </button>
        )
      }
      footer={
        changed ? (
          <>
            <span className="text-[12.5px] text-ink-500">Modifications non enregistrées</span>
            <button
              className="ml-auto text-[13px] text-ink-500 hover:underline"
              onClick={() => {
                setManual(!!c.allowedTools);
                setPicked(new Set(c.allowedTools ?? []));
              }}
            >
              Annuler
            </button>
            <button className="btn-primary px-3 py-1.5 text-[13px]" onClick={() => onSave(manual ? [...picked] : null)}>
              Enregistrer
            </button>
          </>
        ) : undefined
      }
    >
      {body}
      {c.auth.mode === 'oauth' && c.auth.authorizationEndpoint && test.state === 'ok' && (
        <p className="flex items-center gap-1 border-t border-ink-100 px-5 py-2 text-[11.5px] text-ink-400 dark:border-ink-800">
          <ExternalLink className="h-3 w-3" /> Liste lue avec votre compte : un utilisateur ne voit que ce que son compte autorise.
        </p>
      )}
    </Card>
  );
}
