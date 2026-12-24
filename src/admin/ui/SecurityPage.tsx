import { FormEvent, useEffect, useState } from 'react';
import { Loader2, Lock } from 'lucide-react';
import { changePassword, getOverview, Overview } from '../api';
import { Badge, Card, Field, Loading, Notice, Page, Row } from './kit';
import { useAdmin, when } from './hooks';

export default function SecurityPage({ onChanged }: { onChanged: () => void }) {
  const { notify, fail } = useAdmin();
  const [ov, setOv] = useState<Overview | null>(null);
  const [current, setCurrent] = useState('');
  const [next, setNext] = useState('');
  const [confirm, setConfirm] = useState('');
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string | null>(null);

  useEffect(() => {
    getOverview()
      .then(setOv)
      .catch((e) => notify(fail(e), 'error'));
  }, [fail, notify]);

  const submit = async (e: FormEvent) => {
    e.preventDefault();
    setError(null);
    if (next !== confirm) return setError('Les deux saisies du nouveau mot de passe diffèrent.');
    setBusy(true);
    try {
      await changePassword(current, next);
      setCurrent('');
      setNext('');
      setConfirm('');
      notify('Mot de passe changé. Les autres sessions d’administration sont fermées.');
      setOv(await getOverview());
      onChanged();
    } catch (err) {
      setError(fail(err));
    } finally {
      setBusy(false);
    }
  };

  if (!ov) return <Loading />;
  const strength = next.length >= 16 ? 'Fort' : next.length >= 12 ? 'Correct' : next.length >= 10 ? 'Minimal' : next ? 'Trop court' : '';

  return (
    <Page title="Sécurité" description="Accès à l'administration et protection des secrets du serveur.">
      {ov.security.provisional && (
        <Notice tone="warning" title="Mot de passe provisoire">
          L'administration est encore protégée par le mot de passe provisoire « admin ». Changez-le avant d'ouvrir le serveur à d'autres postes.
        </Notice>
      )}
      <div className="grid gap-6 lg:grid-cols-3">
        <Card title="Mot de passe d'administration" description="10 caractères au moins. Enregistré haché (scrypt) sur le serveur." className="lg:col-span-2">
          <form onSubmit={submit} className="max-w-md space-y-4">
            <Field label="Mot de passe actuel">
              <input className="field" type="password" value={current} onChange={(e) => setCurrent(e.target.value)} autoComplete="current-password" />
            </Field>
            <Field label="Nouveau mot de passe" hint={strength && <span className={next.length < 10 ? 'text-danger-600' : next.length >= 16 ? 'text-emerald-700' : ''}>{strength}</span>}>
              <input className="field" type="password" value={next} onChange={(e) => setNext(e.target.value)} autoComplete="new-password" />
            </Field>
            <Field label="Confirmation">
              <input className="field" type="password" value={confirm} onChange={(e) => setConfirm(e.target.value)} autoComplete="new-password" />
            </Field>
            {error && <Notice tone="danger">{error}</Notice>}
            <button className="btn-primary px-3 py-1.5 text-[13px]" disabled={busy || !current || next.length < 10 || !confirm}>
              {busy ? <Loader2 className="h-3.5 w-3.5 animate-spin" /> : <Lock className="h-3.5 w-3.5" />} Changer le mot de passe
            </button>
          </form>
        </Card>
        <div className="space-y-6">
          <Card title="Compte">
            <dl className="-my-2 divide-y divide-ink-100 dark:divide-ink-800">
              <Row label="Identifiant">{ov.security.user}</Row>
              <Row label="Mot de passe">{ov.security.provisional ? <Badge tone="warning" dot>provisoire</Badge> : <Badge tone="success" dot>changé le {when(ov.security.changedAt)}</Badge>}</Row>
              <Row label="Session">8 heures, dans cet onglet</Row>
            </dl>
          </Card>
          <Card title="Secrets du serveur">
            <ul className="list-disc space-y-1.5 pl-4 text-[12.5px] text-ink-600 dark:text-ink-300">
              <li>Clé LiteLLM de l'application, clients OAuth et clés des connecteurs : dans secrets.yaml, jamais envoyés au volet.</li>
              <li>Connexions des utilisateurs aux connecteurs : jetons chiffrés (AES-256-GCM) sur le serveur ; le volet ne garde qu'un identifiant opaque.</li>
              <li>Prévu à l'hébergement : connexion par le compte In Extenso (authentification d'entreprise) à la place de ce mot de passe.</li>
            </ul>
          </Card>
        </div>
      </div>
    </Page>
  );
}
