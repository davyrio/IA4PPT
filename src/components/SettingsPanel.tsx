import { useEffect, useState } from 'react';
import { Eye, EyeOff, RefreshCw, Save, X, Zap, CheckCircle, AlertCircle } from 'lucide-react';
import { LLMSettings } from '../services/settings';
import { LLMModel, LLMService } from '../services/llm';

interface Props {
  settings: LLMSettings;
  onSave: (settings: LLMSettings) => void;
  onClose: () => void;
}

type Status = { kind: 'success' | 'error' | 'info'; text: string } | null;

export default function SettingsPanel({ settings, onSave, onClose }: Props) {
  const [draft, setDraft] = useState<LLMSettings>(settings);
  const [showKey, setShowKey] = useState(false);
  const [models, setModels] = useState<LLMModel[]>([]);
  const [loadingModels, setLoadingModels] = useState(false);
  const [testing, setTesting] = useState(false);
  const [status, setStatus] = useState<Status>(null);

  const canQuery = Boolean(draft.endpoint.trim() && draft.apiKey.trim());

  const loadModels = async () => {
    if (!canQuery) {
      setStatus({ kind: 'error', text: "Renseignez l'URL et la clé avant de charger les modèles." });
      return;
    }
    setLoadingModels(true);
    setStatus(null);
    try {
      const list = await LLMService.listModels(draft.endpoint, draft.apiKey);
      setModels(list);
      setStatus({ kind: 'info', text: `${list.length} modèle(s) disponible(s).` });
      if (!list.some((m) => m.id === draft.model)) {
        setDraft((d) => ({ ...d, model: list[0]?.id ?? '' }));
      }
    } catch (error) {
      setModels([]);
      setStatus({ kind: 'error', text: (error as Error).message });
    } finally {
      setLoadingModels(false);
    }
  };

  // Charge la liste à l'ouverture si les réglages sont déjà renseignés
  useEffect(() => {
    if (canQuery) loadModels();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  const testConnection = async () => {
    if (!canQuery || !draft.model) {
      setStatus({ kind: 'error', text: 'Renseignez URL, clé et modèle avant de tester.' });
      return;
    }
    setTesting(true);
    setStatus(null);
    try {
      const { reply, durationMs } = await new LLMService(draft).testConnection();
      setStatus({
        kind: 'success',
        text: `Connexion OK avec ${draft.model} (${durationMs} ms). Réponse : « ${reply} »`,
      });
    } catch (error) {
      setStatus({ kind: 'error', text: `Échec du test : ${(error as Error).message}` });
    } finally {
      setTesting(false);
    }
  };

  const save = () => {
    onSave({
      endpoint: draft.endpoint.trim(),
      apiKey: draft.apiKey.trim(),
      model: draft.model,
    });
  };

  const inputClass =
    'block w-full px-3 py-2 rounded-md border border-gray-300 focus:ring-indigo-500 focus:border-indigo-500 text-sm';

  return (
    <div className="mb-6 border border-indigo-100 rounded-lg p-4 bg-indigo-50/40">
      <div className="flex items-center justify-between mb-4">
        <h2 className="text-lg font-semibold text-gray-900">Settings LLM</h2>
        <button onClick={onClose} className="text-gray-400 hover:text-gray-600" title="Fermer">
          <X className="h-5 w-5" />
        </button>
      </div>

      <div className="space-y-4">
        <div>
          <label className="block text-sm font-medium text-gray-700 mb-1">URL de l'endpoint LLM</label>
          <input
            type="url"
            value={draft.endpoint}
            onChange={(e) => setDraft({ ...draft, endpoint: e.target.value })}
            className={inputClass}
            placeholder="https://litellm.example.com"
          />
          <p className="mt-1 text-xs text-gray-500">Proxy compatible OpenAI (LiteLLM). « /v1 » est ajouté si absent.</p>
        </div>

        <div>
          <label className="block text-sm font-medium text-gray-700 mb-1">Clé API</label>
          <div className="flex">
            <input
              type={showKey ? 'text' : 'password'}
              value={draft.apiKey}
              onChange={(e) => setDraft({ ...draft, apiKey: e.target.value })}
              className={`${inputClass} rounded-r-none`}
              placeholder="sk-..."
              autoComplete="off"
            />
            <button
              onClick={() => setShowKey(!showKey)}
              className="px-3 border border-l-0 border-gray-300 rounded-r-md bg-gray-50 hover:bg-gray-100"
              title={showKey ? 'Masquer' : 'Afficher'}
            >
              {showKey ? <EyeOff className="h-4 w-4 text-gray-500" /> : <Eye className="h-4 w-4 text-gray-500" />}
            </button>
          </div>
        </div>

        <div>
          <label className="block text-sm font-medium text-gray-700 mb-1">Modèle</label>
          <div className="flex gap-2">
            <select
              value={draft.model}
              onChange={(e) => setDraft({ ...draft, model: e.target.value })}
              className={inputClass}
              disabled={models.length === 0 && !draft.model}
            >
              {models.length === 0 && (
                <option value={draft.model}>{draft.model || 'Chargez la liste des modèles'}</option>
              )}
              {models.map((m) => (
                <option key={m.id} value={m.id}>
                  {m.id}
                </option>
              ))}
            </select>
            <button
              onClick={loadModels}
              disabled={loadingModels}
              className="inline-flex items-center px-3 py-2 text-sm border border-gray-300 rounded-md bg-white hover:bg-gray-50 whitespace-nowrap disabled:opacity-50"
              title="Récupérer la liste des modèles"
            >
              <RefreshCw className={`h-4 w-4 mr-1 ${loadingModels ? 'animate-spin' : ''}`} />
              Modèles
            </button>
          </div>
        </div>

        {status && (
          <div
            className={`p-3 rounded-md text-sm flex items-start ${
              status.kind === 'success'
                ? 'bg-green-50 text-green-700'
                : status.kind === 'error'
                ? 'bg-red-50 text-red-700'
                : 'bg-gray-100 text-gray-700'
            }`}
          >
            {status.kind === 'success' && <CheckCircle className="h-4 w-4 mr-2 mt-0.5 flex-shrink-0" />}
            {status.kind === 'error' && <AlertCircle className="h-4 w-4 mr-2 mt-0.5 flex-shrink-0" />}
            <span>{status.text}</span>
          </div>
        )}

        <div className="flex gap-2">
          <button
            onClick={testConnection}
            disabled={testing}
            className="flex-1 inline-flex justify-center items-center px-4 py-2 text-sm border border-indigo-300 text-indigo-700 rounded-md bg-white hover:bg-indigo-50 disabled:opacity-50"
          >
            {testing ? <RefreshCw className="h-4 w-4 mr-2 animate-spin" /> : <Zap className="h-4 w-4 mr-2" />}
            Tester la connexion
          </button>
          <button
            onClick={save}
            className="flex-1 inline-flex justify-center items-center px-4 py-2 text-sm text-white rounded-md bg-indigo-600 hover:bg-indigo-700"
          >
            <Save className="h-4 w-4 mr-2" />
            Enregistrer
          </button>
        </div>
      </div>
    </div>
  );
}
