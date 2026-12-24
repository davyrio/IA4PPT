import { FormEvent, ReactNode, useEffect, useState } from 'react';
import { ArrowLeft, FileUp, LayoutDashboard, Library, Loader2, LogOut, Mail, Plug, ShieldCheck, Sparkles, BookOpenCheck, UserRound } from 'lucide-react';
import { adminLogin, adminLogout, adminToken, getOverview, Overview } from '../api';
import { APP_IDS, APPS } from '../../apps/app';
import { AdminProvider } from './kit';
import { go, useAdminRoute } from './hooks';
import DashboardPage from './DashboardPage';
import ModelsPage from './ModelsPage';
import LibraryPage from './LibraryPage';
import ImportsPage from './ImportsPage';
import ConnectorsPage from './ConnectorsPage';
import SecurityPage from './SecurityPage';
import SkillsPage from './SkillsPage';
import OutlookPage from './OutlookPage';
import MicrosoftPage from './MicrosoftPage';

/**
 * Application d'administration (navigateur, hors d'Office), commune à toutes les applications : menu latéral, une page par
 * domaine, adresse #admin/<page>.
 */

const NAV: { group: string; items: { id: string; label: string; icon: typeof LayoutDashboard }[] }[] = [
  { group: 'Pilotage', items: [{ id: '', label: 'Tableau de bord', icon: LayoutDashboard }] },
  { group: 'Intelligence artificielle', items: [{ id: 'modeles', label: 'Modèles IA', icon: Sparkles }] },
  {
    group: 'Contenus',
    items: [
      { id: 'skills', label: 'Skills', icon: BookOpenCheck },
    ],
  },
  {
    group: 'PowerPoint',
    items: [
      { id: 'bibliotheque', label: 'Bibliothèque', icon: Library },
      { id: 'imports', label: 'Imports PPTX', icon: FileUp },
    ],
  },
  { group: 'Outlook', items: [{ id: 'outlook', label: 'Règles des mails', icon: Mail }] },
  {
    group: 'Intégrations',
    items: [
      { id: 'connecteurs', label: 'Connecteurs', icon: Plug },
      { id: 'microsoft', label: 'Compte Microsoft', icon: UserRound },
    ],
  },
  { group: 'Système', items: [{ id: 'securite', label: 'Sécurité', icon: ShieldCheck }] },
];

export default function AdminApp() {
  const [logged, setLogged] = useState(!!adminToken());
  if (!logged) return <Login onDone={() => setLogged(true)} />;
  return (
    <AdminProvider onExpired={() => setLogged(false)}>
      <Shell
        onLogout={() => {
          adminLogout();
          setLogged(false);
        }}
      />
    </AdminProvider>
  );
}

function Shell({ onLogout }: { onLogout: () => void }) {
  const route = useAdminRoute();
  const page = route[0] ?? '';
  const [ov, setOv] = useState<Overview | null>(null);
  // Synthèse relue à chaque changement de page (badges du menu, alerte de sécurité)
  useEffect(() => {
    getOverview()
      .then(setOv)
      .catch(() => undefined);
  }, [page]);

  const badge = (id: string): ReactNode => {
    if (!ov) return null;
    if (id === 'connecteurs' && ov.connectors.length) return ov.connectors.filter((c) => c.enabled).length + '/' + ov.connectors.length;
    if (id === 'securite' && ov.security.provisional) return <span className="h-2 w-2 rounded-full bg-amber-500" title="Mot de passe provisoire" />;
    if (id === 'microsoft' && !ov.microsoft) return <span className="h-2 w-2 rounded-full bg-amber-500" title="Connexion Microsoft non configurée" />;
    if (id === 'modeles' && !ov.litellm.keySet) return <span className="h-2 w-2 rounded-full bg-amber-500" title="Clé de l'application absente" />;
    return null;
  };

  let content: ReactNode;
  if (page === 'modeles') content = <ModelsPage />;
  else if (page === 'bibliotheque') content = <LibraryPage />;
  else if (page === 'imports') content = <ImportsPage />;
  else if (page === 'connecteurs') content = <ConnectorsPage id={route[1]} />;
  else if (page === 'skills') content = <SkillsPage id={route[1]} assistant={route[2] === 'assistant'} />;
  else if (page === 'outlook') content = <OutlookPage />;
  else if (page === 'microsoft') content = <MicrosoftPage />;
  else if (page === 'securite') content = <SecurityPage onChanged={() => getOverview().then(setOv)} />;
  else content = <DashboardPage overview={ov} />;

  return (
    <div className="flex h-full bg-ink-50 text-ink-900 dark:bg-ink-950 dark:text-ink-100">
      <aside className="flex w-60 shrink-0 flex-col border-r border-ink-200/80 bg-white dark:border-ink-800 dark:bg-ink-900">
        <div className="flex h-14 items-center gap-2.5 px-5">
          <span className="flex h-7 w-7 items-center justify-center rounded-lg bg-brand-500 text-[11px] font-bold text-white">IA</span>
          <div className="leading-tight">
            <p className="text-[13.5px] font-semibold">InexIA</p>
            <p className="text-[11px] text-ink-500">Administration</p>
          </div>
        </div>
        <nav className="flex-1 overflow-y-auto px-3 pb-4">
          {NAV.map((g) => (
            <div key={g.group} className="mt-4">
              <p className="px-2 pb-1 text-[10.5px] font-semibold uppercase tracking-wider text-ink-400">{g.group}</p>
              {g.items.map((it) => {
                const active = page === it.id;
                const Icon = it.icon;
                return (
                  <a
                    key={it.id}
                    href={`#admin${it.id ? `/${it.id}` : ''}`}
                    className={`group flex items-center gap-2.5 rounded-lg px-2 py-1.5 text-[13.5px] transition-colors ${active ? 'bg-ink-100 font-medium text-ink-900 dark:bg-ink-800 dark:text-ink-50' : 'text-ink-600 hover:bg-ink-50 hover:text-ink-900 dark:text-ink-300 dark:hover:bg-ink-800/60'}`}
                    aria-current={active ? 'page' : undefined}
                  >
                    <Icon className={`h-4 w-4 ${active ? 'text-brand-500' : 'text-ink-400 group-hover:text-ink-600'}`} />
                    <span className="flex-1">{it.label}</span>
                    <span className="text-[11px] tabular-nums text-ink-400">{badge(it.id)}</span>
                  </a>
                );
              })}
            </div>
          ))}
        </nav>
        <div className="border-t border-ink-100 p-3 dark:border-ink-800">
          {APP_IDS.map((a) => (
            <a key={a} className="flex w-full items-center gap-2 rounded-lg px-2 py-1.5 text-[13px] text-ink-600 hover:bg-ink-50 dark:text-ink-300 dark:hover:bg-ink-800" href={APPS[a].path}>
              <ArrowLeft className="h-4 w-4 text-ink-400" /> Volet {APPS[a].name}
            </a>
          ))}
        </div>
      </aside>

      <div className="flex min-w-0 flex-1 flex-col">
        <header className="flex h-14 shrink-0 items-center gap-3 border-b border-ink-200/80 bg-white/80 px-8 backdrop-blur dark:border-ink-800 dark:bg-ink-900/80">
          <p className="text-[13px] text-ink-500">
            <button className="hover:text-ink-800" onClick={() => go()}>
              Administration
            </button>
            {page && (
              <>
                <span className="mx-1.5 text-ink-300">/</span>
                <span className="text-ink-800 dark:text-ink-100">{NAV.flatMap((g) => g.items).find((i) => i.id === page)?.label ?? page}</span>
              </>
            )}
          </p>
          <div className="ml-auto flex items-center gap-3">
            {ov && (
              <span className="hidden rounded-md bg-ink-100 px-2 py-0.5 font-mono text-[11px] text-ink-500 md:inline dark:bg-ink-800" title="Serveur InexIA">
                {new URL(ov.server.origin).host}
              </span>
            )}
            <span className="flex h-7 w-7 items-center justify-center rounded-full bg-ink-900 text-[11px] font-semibold uppercase text-white dark:bg-ink-100 dark:text-ink-900" title={ov?.security.user ?? 'admin'}>
              {(ov?.security.user ?? 'a').slice(0, 2)}
            </span>
            <button className="inline-flex items-center gap-1.5 rounded-lg px-2 py-1 text-[13px] text-ink-500 hover:bg-ink-100 hover:text-ink-800 dark:hover:bg-ink-800" onClick={onLogout}>
              <LogOut className="h-3.5 w-3.5" /> Déconnexion
            </button>
          </div>
        </header>
        <main className="min-h-0 flex-1 overflow-y-auto">{content}</main>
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
    <div className="flex h-full items-center justify-center bg-ink-50 px-4 dark:bg-ink-950">
      <form onSubmit={submit} className="w-full max-w-sm rounded-2xl border border-ink-200/80 bg-white p-8 shadow-sm dark:border-ink-800 dark:bg-ink-900">
        <span className="flex h-10 w-10 items-center justify-center rounded-xl bg-brand-500 text-sm font-bold text-white">IA</span>
        <h1 className="mt-4 text-[19px] font-semibold tracking-tight">Administration InexIA</h1>
        <p className="mt-1 text-[13px] text-ink-500">Modèles, bibliothèque, connecteurs et sécurité de l'application.</p>
        <div className="mt-6 space-y-3">
          <label className="block">
            <span className="label">Identifiant</span>
            <input className="field" value={user} onChange={(e) => setUser(e.target.value)} autoComplete="username" />
          </label>
          <label className="block">
            <span className="label">Mot de passe</span>
            <input className="field" type="password" value={password} onChange={(e) => setPassword(e.target.value)} autoComplete="current-password" autoFocus />
          </label>
        </div>
        {error && <p className="mt-3 text-[13px] text-danger-700 dark:text-danger-100">{error}</p>}
        <button className="btn-primary mt-5 w-full" disabled={busy}>
          {busy && <Loader2 className="h-4 w-4 animate-spin" />} Se connecter
        </button>
        <p className="mt-3 text-center text-[12.5px] text-ink-500">
          {APP_IDS.map((a) => (
            <a key={a} className="mx-2 hover:text-ink-800 dark:hover:text-ink-100" href={APPS[a].path}>
              Volet {APPS[a].name}
            </a>
          ))}
        </p>
      </form>
    </div>
  );
}
