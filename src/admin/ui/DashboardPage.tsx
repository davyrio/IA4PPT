import { ReactNode } from 'react';
import { ArrowRight, FileUp, KeyRound, Library, Plug, ShieldCheck, Sparkles } from 'lucide-react';
import type { Overview } from '../api';
import { Badge, Card, Loading, Notice, Page } from './kit';
import { go, when } from './hooks';

const MODES = { none: 'Sans authentification', oauth: 'Connexion utilisateur', header: 'Clé du service' } as const;

function Tile({ icon, title, value, sub, to, tone }: { icon: ReactNode; title: string; value: ReactNode; sub: ReactNode; to: string; tone?: 'warning' }) {
  return (
    <button onClick={() => go(to)} className="group flex flex-col rounded-2xl border border-ink-200/80 bg-white p-5 text-left shadow-[0_1px_2px_rgba(0,0,0,0.04)] transition hover:border-ink-300 hover:shadow-md dark:border-ink-800 dark:bg-ink-900">
      <div className="flex items-center gap-2.5">
        <span className={`flex h-8 w-8 items-center justify-center rounded-lg ${tone === 'warning' ? 'bg-amber-50 text-amber-600 dark:bg-amber-900/30' : 'bg-ink-100 text-ink-600 dark:bg-ink-800 dark:text-ink-300'}`}>{icon}</span>
        <span className="text-[13px] font-medium text-ink-600 dark:text-ink-300">{title}</span>
        <ArrowRight className="ml-auto h-4 w-4 text-ink-300 transition group-hover:translate-x-0.5 group-hover:text-ink-500" />
      </div>
      <p className="mt-4 text-[26px] font-semibold tabular-nums tracking-tight text-ink-900 dark:text-ink-50">{value}</p>
      <p className="mt-0.5 text-[12.5px] text-ink-500">{sub}</p>
    </button>
  );
}

export default function DashboardPage({ overview: o }: { overview: Overview | null }) {
  if (!o) return <Loading />;
  const enabled = o.connectors.filter((c) => c.enabled);
  const users = o.connectors.reduce((n, c) => n + c.users, 0);
  const todo: { text: string; to: string; action: string }[] = [];
  if (o.security.provisional) todo.push({ text: "Le mot de passe d'administration est encore le mot de passe provisoire.", to: 'securite', action: 'Le changer' });
  if (!o.litellm.keySet) todo.push({ text: "La clé LiteLLM de l'application n'est pas renseignée : la liste des modèles et l'analyse des imports sont indisponibles.", to: 'modeles', action: 'La renseigner' });
  if (!o.microsoft) todo.push({ text: "La connexion Microsoft n'est pas configurée : le volet Outlook ne peut pas lire les mails.", to: 'microsoft', action: 'Configurer' });
  if (!o.models.allowed) todo.push({ text: 'Aucun modèle autorisé : les utilisateurs voient tous les modèles de leur clé.', to: 'modeles', action: 'Choisir' });

  return (
    <Page title="Tableau de bord" description="État d'InexIA pour PowerPoint et Outlook : ce que voient les utilisateurs et ce qui reste à régler.">
      {todo.length > 0 && (
        <div className="space-y-2">
          {todo.map((t) => (
            <Notice
              key={t.to + t.text}
              tone="warning"
              action={
                <button className="btn-secondary px-2.5 py-1 text-[12.5px]" onClick={() => go(t.to)}>
                  {t.action}
                </button>
              }
            >
              {t.text}
            </Notice>
          ))}
        </div>
      )}

      <div className="grid gap-4 sm:grid-cols-2 xl:grid-cols-4">
        <Tile icon={<Sparkles className="h-4 w-4" />} title="Modèles IA" value={o.models.allowed || 'Tous'} sub={o.models.default ? `Par défaut : ${o.models.default}` : 'Aucun modèle par défaut'} to="modeles" tone={o.litellm.keySet ? undefined : 'warning'} />
        <Tile icon={<Library className="h-4 w-4" />} title="Bibliothèque" value={`${o.library.visualsOn}`} sub={`visuels actifs sur ${o.library.visuals} · ${o.library.patternsOn} modèles de diapositive`} to="bibliotheque" />
        <Tile icon={<Plug className="h-4 w-4" />} title="Connecteurs" value={`${enabled.length}`} sub={`activé${enabled.length > 1 ? 's' : ''} sur ${o.connectors.length} · ${users} connexion${users > 1 ? 's' : ''} d'utilisateurs`} to="connecteurs" />
        <Tile icon={<ShieldCheck className="h-4 w-4" />} title="Sécurité" value={o.security.provisional ? 'À faire' : 'OK'} sub={o.security.provisional ? 'Mot de passe provisoire' : `Mot de passe changé le ${when(o.security.changedAt)}`} to="securite" tone={o.security.provisional ? 'warning' : undefined} />
      </div>

      <div className="grid gap-6 lg:grid-cols-3">
        <Card title="Connecteurs" description="Outils externes que l'IA peut consulter pendant la conversation." className="lg:col-span-2" padded={false}
          actions={<button className="btn-secondary px-2.5 py-1 text-[12.5px]" onClick={() => go('connecteurs')}>Gérer</button>}>
          {o.connectors.length === 0 ? (
            <p className="px-5 py-6 text-[13px] text-ink-500">Aucun connecteur déclaré.</p>
          ) : (
            <ul className="divide-y divide-ink-100 dark:divide-ink-800">
              {o.connectors.map((c) => (
                <li key={c.id}>
                  <button className="flex w-full items-center gap-3 px-5 py-3 text-left hover:bg-ink-50 dark:hover:bg-ink-800/50" onClick={() => go('connecteurs', c.id)}>
                    <span className="flex h-8 w-8 items-center justify-center rounded-lg bg-ink-100 text-[12px] font-semibold uppercase text-ink-600 dark:bg-ink-800">{c.name.slice(0, 2)}</span>
                    <span className="min-w-0 flex-1">
                      <span className="block text-[13.5px] font-medium">{c.name}</span>
                      <span className="block text-[12px] text-ink-500">{MODES[c.mode]}{c.mode === 'oauth' ? ` · ${c.users} utilisateur${c.users > 1 ? 's' : ''} connecté${c.users > 1 ? 's' : ''}` : ''}</span>
                    </span>
                    <Badge tone={c.enabled ? 'success' : 'neutral'} dot>{c.enabled ? 'Activé' : 'Désactivé'}</Badge>
                  </button>
                </li>
              ))}
            </ul>
          )}
        </Card>

        <Card title="Serveur">
          <dl className="space-y-2.5 text-[13px]">
            <div>
              <dt className="text-ink-500">Adresse publique</dt>
              <dd className="font-mono text-[12px]">{o.server.origin}</dd>
            </div>
            <div>
              <dt className="text-ink-500">Proxy LiteLLM</dt>
              <dd className="flex items-center gap-1.5 break-all font-mono text-[12px]">
                {o.litellm.endpoint || '—'} {o.litellm.keySet ? <KeyRound className="h-3 w-3 shrink-0 text-emerald-600" aria-label="Clé enregistrée" /> : null}
              </dd>
            </div>
            <div>
              <dt className="text-ink-500">Imports PPTX</dt>
              <dd>
                <button className="inline-flex items-center gap-1 hover:underline" onClick={() => go('imports')}>
                  <FileUp className="h-3.5 w-3.5 text-ink-400" /> {o.imports.count} fichier{o.imports.count > 1 ? 's' : ''}{o.imports.last ? `, dernier le ${when(o.imports.last)}` : ''}
                </button>
              </dd>
            </div>
            <div>
              <dt className="text-ink-500">Données</dt>
              <dd className="break-all font-mono text-[12px]">{o.server.dataDir}</dd>
            </div>
          </dl>
        </Card>
      </div>
    </Page>
  );
}
