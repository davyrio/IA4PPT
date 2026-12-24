import { useEffect, useState } from 'react';
import { Loader2 } from 'lucide-react';
import type { OutlookRules } from '../../outlook/types';
import { getOutlookRules, putOutlookRules } from '../api';
import { Card, Field, Loading, Notice, Page, Switch } from './kit';
import { useAdmin } from './hooks';

/** Ce qu'InexIA peut faire dans la boîte des utilisateurs, et la charte rédactionnelle du cabinet. */
export default function OutlookPage() {
  const { notify, fail } = useAdmin();
  const [saved, setSaved] = useState<OutlookRules | null>(null);
  const [draft, setDraft] = useState<OutlookRules | null>(null);
  const [domains, setDomains] = useState('');
  const [busy, setBusy] = useState(false);
  const take = (r: OutlookRules) => {
    setSaved(r);
    setDraft(r);
    setDomains(r.internalDomains.join(', '));
  };
  useEffect(() => {
    getOutlookRules()
      .then(take)
      .catch((e) => notify(fail(e), 'error'));
  }, [notify, fail]);
  if (!saved || !draft) return <Loading />;
  const next = { ...draft, internalDomains: domains.split(/[\s,;]+/).filter(Boolean) };
  const changed = JSON.stringify(next) !== JSON.stringify(saved);
  const save = async () => {
    setBusy(true);
    try {
      take(await putOutlookRules(next));
      notify('Règles enregistrées. Elles s\'appliquent tout de suite.');
    } catch (e) {
      notify(fail(e), 'error');
    } finally {
      setBusy(false);
    }
  };
  return (
    <Page
      title="Règles des mails"
      description="Ce qu'InexIA peut faire dans la boîte des utilisateurs d'Outlook. Le serveur applique ces règles à chaque action."
      actions={
        <button className="btn-primary px-3 py-1.5 text-[13px]" onClick={save} disabled={busy || !changed}>
          {busy && <Loader2 className="h-3.5 w-3.5 animate-spin" />} Enregistrer
        </button>
      }
    >
      <Notice title="Toujours vrai, quels que soient ces réglages">InexIA n'envoie aucun mail. Archiver, déplacer ou marquer demande le clic de l'utilisateur sur une liste exacte, et s'annule pendant 30 jours.</Notice>
      <Card title="Actions sur la boîte">
        <div className="space-y-5">
          <label className="flex items-start gap-3 text-[13.5px]">
            <Switch checked={draft.allowDelete} onChange={(allowDelete) => setDraft({ ...draft, allowDelete })} label="Autoriser la suppression" />
            <span>
              Autoriser la suppression
              <span className="block text-[12.5px] text-ink-500">Les mails vont dans les éléments supprimés, jamais effacés pour de bon. Coupé : InexIA propose d'archiver.</span>
            </span>
          </label>
          <Field label="Mails par action" hint="Nombre de mails qu'un seul clic peut toucher, de 1 à 200.">
            <input className="field max-w-32" type="number" min={1} max={200} value={draft.maxBatch} onChange={(e) => setDraft({ ...draft, maxBatch: Number(e.target.value) })} />
          </Field>
        </div>
      </Card>
      <Card title="Destinataires internes" description="Le domaine de l'utilisateur est toujours interne. Les autres adresses sont signalées comme externes avant l'envoi.">
        <Field label="Autres domaines internes" hint="Séparés par des virgules.">
          <input className="field" value={domains} placeholder="exemple.fr, filiale.fr" onChange={(e) => setDomains(e.target.value)} />
        </Field>
      </Card>
      <Card title="Charte rédactionnelle" description="Règles communes à tous les mails rédigés par InexIA. Le style personnel de chacun s'y ajoute sans la contredire.">
        <textarea className="field min-h-48" aria-label="Charte rédactionnelle" maxLength={8000} value={draft.charter} placeholder={'Vouvoiement avec les clients.\nPas de jargon comptable sans explication.\nToujours une date précise pour une demande.'} onChange={(e) => setDraft({ ...draft, charter: e.target.value })} />
      </Card>
    </Page>
  );
}
