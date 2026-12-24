import { useEffect, useRef, useState } from 'react';
import { Check, LogOut, Sparkles } from 'lucide-react';
import { useCore } from '../../state/core';
import { Prefs, STYLE_MAX } from '../prefs';
import { useOutlook } from '../store';

const HOURS = Array.from({ length: 25 }, (_, h) => h);

/** Réglages propres à Outlook : compte, horaires, style, contrôle à l'envoi. */
export default function OutlookSettings() {
  const { account, connect, disconnect, prefs, setPrefs, sendSettings } = useOutlook();
  const { send, configured, busy } = useCore();
  const [draft, setDraft] = useState<Prefs>(prefs);
  const [message, setMessage] = useState<{ text: string; error?: boolean } | null>(null);
  const run = async (f: () => Promise<unknown>, done = '') => {
    setMessage(null);
    try {
      await f();
      if (done) setMessage({ text: done });
    } catch (e) {
      setMessage({ text: e instanceof Error ? e.message : String(e), error: true });
    }
  };
  const sending = useRef<HTMLElement>(null);
  useEffect(() => {
    if (sendSettings) sending.current?.scrollIntoView({ block: 'center' });
  }, [sendSettings]);
  /** Enregistré tout de suite, sans toucher au reste du formulaire */
  const toggle = (k: 'checkOnSend' | 'checkWritten', v: boolean) => {
    setDraft((d) => ({ ...d, [k]: v }));
    void run(() => setPrefs({ ...prefs, [k]: v }), 'Contrôle à l\'envoi enregistré.');
  };
  const title = 'text-xs font-semibold uppercase tracking-wide text-ink-500';
  const style = (k: keyof Prefs['style'], label: string) => (
    <label className="block">
      <span className="label">{label}</span>
      <textarea className="field min-h-16 text-xs" maxLength={STYLE_MAX} value={draft.style[k]} onChange={(e) => setDraft({ ...draft, style: { ...draft.style, [k]: e.target.value } })} />
    </label>
  );
  const changed = JSON.stringify(draft) !== JSON.stringify(prefs);
  return (
    <>
      <section className="mt-6 space-y-2">
        <h2 className={title}>Compte Microsoft</h2>
        {account?.connected ? (
          <div className="flex items-center gap-2 text-sm">
            <div className="min-w-0 flex-1">
              <p className="truncate font-medium">{account.name}</p>
              <p className="truncate text-xs text-ink-500">{account.email}</p>
            </div>
            <button className="btn-secondary px-3 py-1.5 text-xs" onClick={() => void run(disconnect, 'Compte déconnecté.')}>
              <LogOut className="h-3.5 w-3.5" /> Déconnecter
            </button>
          </div>
        ) : (
          <button className="btn-secondary px-3 py-1.5 text-xs" disabled={!account?.ready} onClick={() => void run(connect, 'Compte connecté.')}>
            {account && !account.ready ? "Connexion non configurée par l'administrateur" : 'Se connecter'}
          </button>
        )}
        {account?.connected && account.rights && (!account.rights.write || !account.rights.calendar || !account.rights.read) && (
          <p className="text-[11px] text-amber-700 dark:text-amber-300">
            Droits manquants : {[!account.rights.read && 'lecture des mails', !account.rights.write && 'actions sur la boîte', !account.rights.calendar && 'agenda'].filter(Boolean).join(', ')}. Voyez avec votre administrateur.
          </p>
        )}
        <p className="text-[11px] text-ink-500">Vos mails sont lus à votre demande et transmis au modèle pour répondre. Ce poste garde le texte de vos questions et des réponses, pas les mails, les pièces jointes ni les brouillons proposés.</p>
      </section>

      <section className="mt-6 space-y-3">
        <h2 className={title}>Votre style</h2>
        {style('general', 'En général')}
        {style('clients', 'Avec les clients')}
        {style('colleagues', 'Avec les collègues')}
        <button className="btn-secondary px-3 py-1.5 text-xs" disabled={busy || !configured || !account?.connected} onClick={() => void send("Apprends mon style à partir de mes mails envoyés, et propose-moi un guide.")}>
          <Sparkles className="h-3.5 w-3.5" /> Apprendre de mes mails envoyés
        </button>
      </section>

      <section className="mt-6 space-y-3">
        <h2 className={title}>Heures de travail</h2>
        <div className="flex items-center gap-2 text-sm">
          De
          <select className="field w-20" aria-label="Début de journée" value={draft.startHour} onChange={(e) => setDraft({ ...draft, startHour: Number(e.target.value) })}>
            {HOURS.slice(0, 24).map((h) => <option key={h} value={h}>{h} h</option>)}
          </select>
          à
          <select className="field w-20" aria-label="Fin de journée" value={draft.endHour} onChange={(e) => setDraft({ ...draft, endHour: Number(e.target.value) })}>
            {HOURS.filter((h) => h > draft.startHour).map((h) => <option key={h} value={h}>{h} h</option>)}
          </select>
        </div>
      </section>

      <section ref={sending} className={`mt-6 space-y-3 ${sendSettings ? 'rounded-xl p-3 ring-2 ring-brand-200' : ''}`}>
        <h2 className={title}>Contrôle à l'envoi</h2>
        <label className="flex cursor-pointer items-start gap-3 text-sm">
          <input type="checkbox" className="mt-0.5 accent-brand-500" checked={draft.checkOnSend} onChange={(e) => toggle('checkOnSend', e.target.checked)} />
          <span>
            Signaler les oublis
            <span className="block text-[11px] text-ink-500">Alerte si une pièce jointe annoncée manque ou s'il reste « [à compléter] ». Vérification faite par Outlook, sans IA ; vous pouvez toujours envoyer.</span>
          </span>
        </label>
        <label className="flex cursor-pointer items-start gap-3 text-sm">
          <input type="checkbox" className="mt-0.5 accent-brand-500" checked={draft.checkWritten} onChange={(e) => toggle('checkWritten', e.target.checked)} />
          <span>
            Me rappeler de relire les textes d'InexIA
            <span className="block text-[11px] text-ink-500">Alerte si un texte rédigé par InexIA part presque inchangé vers l'extérieur, ou avec un montant, une date ou une référence. InexIA garde 14 jours une empreinte de ses phrases, pas leur texte. Les autres IA ne sont pas reconnues.</span>
          </span>
        </label>
        <div className="flex items-center gap-2">
          <button className="btn-primary px-3 py-1.5 text-xs" disabled={!changed} onClick={() => void run(() => setPrefs({ ...draft, endHour: Math.max(draft.endHour, draft.startHour + 1) }), 'Préférences Outlook enregistrées.')}>
            <Check className="h-3.5 w-3.5" /> Enregistrer les préférences Outlook
          </button>
        </div>
        {message && (
          <p role="status" className={`text-xs ${message.error ? 'text-danger-700 dark:text-danger-100' : 'text-emerald-700 dark:text-emerald-300'}`}>
            {message.text}
          </p>
        )}
      </section>
    </>
  );
}
