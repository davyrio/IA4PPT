import { eligibleModels, fetchServerConfig } from '../../state/serverConfig';
import { useEffect, useState } from 'react';
import { z } from 'zod';
import { CheckCircle2, Eye, EyeOff, Loader2, RefreshCw, XCircle, Zap } from 'lucide-react';
import { useStore } from '../../state/store';
import { LLMSettings } from '../../state/settings';
import { LLMClient, LLMModel } from '../../llm/client';

type TestLine = { label: string; ok: boolean; detail: string };

/** Petit schéma pour vérifier que le modèle sait renvoyer du JSON conforme. */
const ProbeSchema = z.object({
  titre: z.string(),
  parties: z.array(z.string()).min(2).max(4),
});

export default function SettingsView() {
  const { settings, updateSettings, setView } = useStore();
  const [draft, setDraft] = useState<LLMSettings>(settings);
  const [showKey, setShowKey] = useState(false);
  const [models, setModels] = useState<LLMModel[]>([]);
  const [modelsError, setModelsError] = useState('');
  const [loadingModels, setLoadingModels] = useState(false);
  const [testing, setTesting] = useState(false);
  const [tests, setTests] = useState<TestLine[]>([]);
  const [saved, setSaved] = useState(false);

  const canQuery = Boolean(draft.endpoint.trim() && draft.apiKey.trim());

  const loadModels = async () => {
    if (!canQuery) return;
    setLoadingModels(true);
    setModelsError('');
    try {
      // Modèles de la clé ∩ modèles autorisés par l'administrateur
      const cfg = await fetchServerConfig();
      const list = eligibleModels(await LLMClient.listModels(draft.endpoint, draft.apiKey), cfg);
      setModels(list);
      if (!list.length) setModelsError("Aucun des modèles de cette clé n'est autorisé pour PowerPoint : demandez à l'administrateur InexIA.");
      const preferred = cfg?.models.default && list.some((m) => m.id === cfg.models.default) ? cfg.models.default : list[0]?.id;
      if (!list.some((m) => m.id === draft.model)) setDraft((d) => ({ ...d, model: preferred ?? '' }));
    } catch (e) {
      setModels([]);
      setModelsError((e as Error).message);
    } finally {
      setLoadingModels(false);
    }
  };

  useEffect(() => {
    loadModels();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  const runTests = async () => {
    setTesting(true);
    setTests([]);
    const client = new LLMClient(draft);
    const lines: TestLine[] = [];
    const t1 = performance.now();
    try {
      const reply = await client.chat([{ role: 'user', content: 'Réponds uniquement par le mot « OK ».' }], { temperature: 0 });
      lines.push({ label: 'Conversation', ok: true, detail: `« ${reply.trim().slice(0, 40)} » en ${Math.round(performance.now() - t1)} ms` });
    } catch (e) {
      lines.push({ label: 'Conversation', ok: false, detail: (e as Error).message });
    }
    setTests([...lines]);
    const t2 = performance.now();
    try {
      const plan = await client.structured(
        [{ role: 'user', content: 'Propose un plan de présentation en 3 parties sur la cybersécurité en PME.' }],
        ProbeSchema,
        'plan_test'
      );
      lines.push({ label: 'Réponse structurée (JSON)', ok: true, detail: `${plan.parties.length} parties, en ${Math.round(performance.now() - t2)} ms` });
    } catch (e) {
      lines.push({ label: 'Réponse structurée (JSON)', ok: false, detail: (e as Error).message });
    }
    setTests(lines);
    setTesting(false);
  };

  const save = () => {
    updateSettings({ ...draft, endpoint: draft.endpoint.trim(), apiKey: draft.apiKey.trim(), unsplashKey: draft.unsplashKey.trim(), pexelsKey: draft.pexelsKey.trim() });
    setSaved(true);
    setTimeout(() => setView('chat'), 400);
  };

  const complete = canQuery && !!draft.model;

  return (
    <div className="flex-1 overflow-y-auto px-4 py-4">
      <section className="space-y-4">
        <h2 className="text-xs font-semibold uppercase tracking-wide text-ink-500">Modèle de langage</h2>

        <div>
          <label className="label">URL de l'endpoint (LiteLLM)</label>
          <input
            type="url"
            className="field"
            value={draft.endpoint}
            onChange={(e) => setDraft({ ...draft, endpoint: e.target.value })}
            onBlur={loadModels}
            placeholder="https://litellm.example.com"
          />
          <p className="mt-1 text-[11px] text-ink-400">API compatible OpenAI ; « /v1 » est ajouté si absent.</p>
        </div>

        <div>
          <label className="label">Clé API</label>
          <div className="relative">
            <input
              type={showKey ? 'text' : 'password'}
              className="field pr-9"
              value={draft.apiKey}
              onChange={(e) => setDraft({ ...draft, apiKey: e.target.value })}
              onBlur={loadModels}
              placeholder="sk-..."
              autoComplete="off"
            />
            <button className="icon-btn absolute right-0.5 top-0.5 h-8 w-8" onClick={() => setShowKey(!showKey)} title={showKey ? 'Masquer' : 'Afficher'}>
              {showKey ? <EyeOff className="h-4 w-4" /> : <Eye className="h-4 w-4" />}
            </button>
          </div>
          <p className="mt-1 text-[11px] text-ink-400">Enregistrée sur ce poste uniquement, jamais dans le document.</p>
        </div>

        <div>
          <label className="label">Modèle</label>
          <div className="flex gap-2">
            <select className="field" value={draft.model} onChange={(e) => setDraft({ ...draft, model: e.target.value })} disabled={!models.length && !draft.model}>
              {!models.length && <option value={draft.model}>{draft.model || 'Renseignez URL et clé'}</option>}
              {models.map((m) => (
                <option key={m.id} value={m.id}>
                  {m.id}
                </option>
              ))}
            </select>
            <button className="btn-secondary shrink-0 px-2.5" onClick={loadModels} disabled={!canQuery || loadingModels} title="Recharger la liste">
              <RefreshCw className={`h-4 w-4 ${loadingModels ? 'animate-spin' : ''}`} />
            </button>
          </div>
          {modelsError && <p className="mt-1 text-[11px] text-brand-600">{modelsError}</p>}
          {!modelsError && models.length > 0 && <p className="mt-1 text-[11px] text-ink-400">{models.length} modèles disponibles pour cette clé.</p>}
        </div>

        {tests.length > 0 && (
          <ul className="space-y-1.5 rounded-lg border border-ink-100 p-3 dark:border-ink-800">
            {tests.map((t) => (
              <li key={t.label} className="flex items-start gap-2 text-xs">
                {t.ok ? <CheckCircle2 className="mt-0.5 h-3.5 w-3.5 shrink-0 text-emerald-600" /> : <XCircle className="mt-0.5 h-3.5 w-3.5 shrink-0 text-brand-600" />}
                <span>
                  <span className="font-medium">{t.label}</span>
                  <span className="text-ink-500 dark:text-ink-400"> — {t.detail}</span>
                </span>
              </li>
            ))}
            {testing && (
              <li className="flex items-center gap-2 text-xs text-ink-500">
                <Loader2 className="h-3.5 w-3.5 animate-spin" /> Test en cours…
              </li>
            )}
          </ul>
        )}

      </section>

      <section className="mt-6 space-y-3">
        <h2 className="text-xs font-semibold uppercase tracking-wide text-ink-500">Comportement</h2>
        <Toggle
          label="Recherche web"
          hint="Le modèle peut chercher des faits publics (chiffres, réglementation) ; les sources sont affichées."
          checked={draft.webSearch}
          onChange={(v) => setDraft({ ...draft, webSearch: v })}
        />
        <Toggle
          label="Créer les diapositives directement"
          hint="La création démarre dès que le plan est rédigé ; le plan reste modifiable pour recréer."
          checked={draft.directBuild}
          onChange={(v) => setDraft({ ...draft, directBuild: v })}
        />
        <Toggle
          label="Visuels de la trame graphique"
          hint="Frises, pyramide, SWOT, cartes à pictogrammes… quand le nombre d'éléments s'y prête ; sinon, mise en page composée."
          checked={draft.visuals}
          onChange={(v) => setDraft({ ...draft, visuals: v })}
        />
        <div>
          <label className="label">API du proxy</label>
          <select className="field" value={draft.api} onChange={(e) => setDraft({ ...draft, api: e.target.value as typeof draft.api })}>
            <option value="auto">Automatique (Responses, repli sur Chat Completions)</option>
            <option value="responses">Responses</option>
            <option value="chat">Chat Completions</option>
          </select>
          <p className="mt-1 text-[11px] text-ink-400">Responses permet la recherche web avec tous les modèles (GPT compris).</p>
        </div>
      </section>

      <section className="mt-6 space-y-2">
        <h2 className="text-xs font-semibold uppercase tracking-wide text-ink-500">Connecteurs</h2>
        {draft.connectors.length ? (
          <ul className="space-y-1 text-xs">
            {draft.connectors.map((c) => (
              <li key={c.id} className="flex items-center gap-2">
                <input type="checkbox" checked={c.enabled} onChange={(e) => setDraft({ ...draft, connectors: draft.connectors.map((x) => (x.id === c.id ? { ...x, enabled: e.target.checked } : x)) })} />
                <span className="font-medium">{c.name}</span>
                <span className="truncate text-ink-400">{c.kind.toUpperCase()} · {c.url}</span>
              </li>
            ))}
          </ul>
        ) : (
          <p className="text-[11px] text-ink-500 dark:text-ink-400">
            Bientôt : connecteurs API ou MCP vers vos outils (CRM, comptabilité, documentation), appelés par le modèle pendant la conversation et la
            rédaction.
          </p>
        )}
      </section>

      <section className="mt-6 space-y-4">
        <h2 className="text-xs font-semibold uppercase tracking-wide text-ink-500">Images libres de droits</h2>
        <p className="text-[11px] text-ink-500 dark:text-ink-400">
          Facultatif : sans clé, les zones d'image restent vides. Clés gratuites sur unsplash.com/developers et pexels.com/api.
        </p>
        {(['unsplashKey', 'pexelsKey'] as const).map((k) => (
          <div key={k}>
            <label className="label">{k === 'unsplashKey' ? 'Clé Unsplash (Access Key)' : 'Clé Pexels'}</label>
            <input
              type={showKey ? 'text' : 'password'}
              className="field"
              value={draft[k]}
              onChange={(e) => setDraft({ ...draft, [k]: e.target.value })}
              autoComplete="off"
              placeholder="Non renseignée"
            />
          </div>
        ))}
      </section>

      <section className="mt-4">
        <div className="flex gap-2 pt-1">
          <button className="btn-secondary flex-1" onClick={runTests} disabled={!complete || testing}>
            {testing ? <Loader2 className="h-4 w-4 animate-spin" /> : <Zap className="h-4 w-4" />}
            Tester
          </button>
          <button className="btn-primary flex-1" onClick={save} disabled={!complete}>
            {saved ? <CheckCircle2 className="h-4 w-4" /> : null}
            Enregistrer
          </button>
        </div>
      </section>
    </div>
  );
}

function Toggle({ label, hint, checked, onChange }: { label: string; hint?: string; checked: boolean; onChange: (v: boolean) => void }) {
  return (
    <label className="flex cursor-pointer items-start gap-3">
      <span className="min-w-0 flex-1">
        <span className="block text-sm text-ink-800 dark:text-ink-100">{label}</span>
        {hint && <span className="block text-[11px] text-ink-400">{hint}</span>}
      </span>
      <button
        type="button"
        role="switch"
        aria-checked={checked}
        onClick={() => onChange(!checked)}
        className={`mt-0.5 inline-flex h-5 w-9 shrink-0 items-center rounded-full transition-colors ${checked ? 'bg-brand-500' : 'bg-ink-200 dark:bg-ink-700'}`}
      >
        <span className={`h-4 w-4 rounded-full bg-white shadow transition-transform ${checked ? 'translate-x-[18px]' : 'translate-x-0.5'}`} />
      </button>
    </label>
  );
}
