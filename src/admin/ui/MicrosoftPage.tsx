import { useEffect, useState } from 'react';
import { Loader2 } from 'lucide-react';
import { getMicrosoft, MicrosoftInfo, putMicrosoft, testMicrosoft } from '../api';
import { Badge, Card, Field, Loading, Notice, Page, Row } from './kit';
import { useAdmin } from './hooks';

const RIGHTS: [string, string][] = [
  ['User.Read', 'Reconnaître la personne connectée'],
  ['Mail.ReadWrite', 'Lire les mails ; archiver, déplacer et marquer ceux que la personne confirme'],
  ['Calendars.Read', "Lire l'agenda : créneaux, conflits, préparation de réunion"],
  ['offline_access', 'Rester connecté sans redemander le mot de passe'],
];

/** Application Entra ID qui connecte les utilisateurs d'Outlook. Le secret s'écrit, il ne se relit pas. */
export default function MicrosoftPage() {
  const { notify, fail } = useAdmin();
  const [info, setInfo] = useState<MicrosoftInfo | null>(null);
  const [tenantId, setTenant] = useState('');
  const [clientId, setClient] = useState('');
  const [clientSecret, setSecret] = useState('');
  const [busy, setBusy] = useState<'save' | 'test' | null>(null);
  const [test, setTest] = useState<{ ok: boolean; message: string } | null>(null);
  const take = (i: MicrosoftInfo) => {
    setInfo(i);
    setTenant(i.tenantId);
    setClient(i.clientId);
    setSecret('');
  };
  useEffect(() => {
    getMicrosoft()
      .then(take)
      .catch((e) => notify(fail(e), 'error'));
  }, [notify, fail]);
  if (!info) return <Loading />;
  const run = async (what: 'save' | 'test', f: () => Promise<void>) => {
    setBusy(what);
    try {
      await f();
    } catch (e) {
      notify(fail(e), 'error');
    } finally {
      setBusy(null);
    }
  };
  const changed = tenantId !== info.tenantId || clientId !== info.clientId || !!clientSecret;
  const other = !!info.clientId && (tenantId !== info.tenantId || clientId !== info.clientId);
  return (
    <Page title="Compte Microsoft" description="Application déclarée dans Microsoft Entra ID. Elle connecte chaque utilisateur d'Outlook, et le serveur lit sa boîte en son nom.">
      <div className="grid gap-6 lg:grid-cols-3">
        <div className="space-y-6 lg:col-span-2">
          <Card
            title="Application"
            actions={<Badge tone={info.secretSet ? 'success' : 'warning'} dot>{info.secretSet ? 'Configurée' : 'À compléter'}</Badge>}
            footer={
              <>
                <button className="btn-secondary px-3 py-1.5 text-[13px]" disabled={!!busy || changed || !info.secretSet} onClick={() => void run('test', async () => setTest(await testMicrosoft()))}>
                  {busy === 'test' && <Loader2 className="h-3.5 w-3.5 animate-spin" />} Tester
                </button>
                <button className="btn-primary ml-auto px-3 py-1.5 text-[13px]" disabled={!!busy || !changed} onClick={() => void run('save', async () => { take(await putMicrosoft({ tenantId, clientId, ...(clientSecret.trim() ? { clientSecret } : {}) })); setTest(null); notify('Connexion Microsoft enregistrée.'); })}>
                  {busy === 'save' && <Loader2 className="h-3.5 w-3.5 animate-spin" />} Enregistrer
                </button>
              </>
            }
          >
            <div className="space-y-4">
              <Field label="Identifiant de l'annuaire (locataire)">
                <input className="field font-mono text-[12.5px]" value={tenantId} onChange={(e) => setTenant(e.target.value.trim())} />
              </Field>
              <Field label="Identifiant de l'application (client)">
                <input className="field font-mono text-[12.5px]" value={clientId} onChange={(e) => setClient(e.target.value.trim())} />
              </Field>
              <Field label="Secret" hint={info.secretSet ? 'Enregistré sur le serveur, jamais affiché. Laisser vide pour le garder.' : undefined}>
                <input className="field" type="password" autoComplete="off" value={clientSecret} placeholder={info.secretSet ? '••••••••' : ''} onChange={(e) => setSecret(e.target.value)} />
              </Field>
              {other && <Notice tone="warning">Changer d'application déconnecte tous les utilisateurs d'Outlook.</Notice>}
              {test && <Notice tone={test.ok ? 'info' : 'danger'} title={test.ok ? 'Connexion à Microsoft réussie' : 'Microsoft a refusé'}>{test.message}</Notice>}
            </div>
          </Card>
        </div>
        <div className="space-y-6">
          <Card title="À déclarer dans Azure">
            <dl className="-my-2 divide-y divide-ink-100 dark:divide-ink-800">
              <Row label="Adresse de retour"><code className="break-all font-mono text-[11.5px]">{info.redirectUri}</code></Row>
              <Row label="Étendue exposée"><code className="font-mono text-[11.5px]">access_as_user</code></Row>
              <Row label="Personnes connectées">{info.users}</Row>
            </dl>
          </Card>
          <Card title="Droits délégués Microsoft Graph" description="Accordés par un administrateur Microsoft 365.">
            <ul className="space-y-2 text-[12.5px]">
              {RIGHTS.map(([r, why]) => (
                <li key={r}>
                  <code className="font-mono text-[12px]">{r}</code>
                  <span className="block text-ink-500">{why}</span>
                </li>
              ))}
            </ul>
            <p className="mt-3 text-[12.5px] text-ink-500">Mail.Send n'est pas nécessaire : InexIA n'envoie rien.</p>
          </Card>
        </div>
      </div>
    </Page>
  );
}
