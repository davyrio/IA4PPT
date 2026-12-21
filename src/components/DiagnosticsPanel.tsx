import { useState } from 'react';
import { Play, RefreshCw, X, CheckCircle, AlertTriangle, XCircle, MinusCircle, ChevronRight, ChevronDown, Copy } from 'lucide-react';
import { runDiagnostics, CheckResult, DiagnosticsReport } from '../diagnostics/checks';

const ICON = {
  ok: <CheckCircle className="h-4 w-4 text-green-600" />,
  warn: <AlertTriangle className="h-4 w-4 text-amber-500" />,
  ko: <XCircle className="h-4 w-4 text-red-600" />,
  skip: <MinusCircle className="h-4 w-4 text-gray-400" />,
};

/** Envoie le rapport au serveur de développement (fichier diag/last-report.json). */
async function sendReport(report: DiagnosticsReport): Promise<boolean> {
  try {
    const r = await fetch('/__diag/report', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(report) });
    return r.ok;
  } catch {
    return false;
  }
}

export default function DiagnosticsPanel({ onClose }: { onClose: () => void }) {
  const [running, setRunning] = useState(false);
  const [cleanup, setCleanup] = useState(false);
  const [results, setResults] = useState<CheckResult[]>([]);
  const [open, setOpen] = useState<Record<string, boolean>>({});
  const [report, setReport] = useState<DiagnosticsReport | null>(null);
  const [sent, setSent] = useState<boolean | null>(null);

  const officeReady = typeof window.Office !== 'undefined' && !!Office.context?.document && Office.context.host === Office.HostType.PowerPoint;

  const start = async () => {
    setRunning(true);
    setResults([]);
    setReport(null);
    setSent(null);
    try {
      const r = await runDiagnostics({ cleanup }, (res) => setResults((prev) => [...prev, res]));
      setReport(r);
      setSent(await sendReport(r));
    } finally {
      setRunning(false);
    }
  };

  return (
    <div className="mb-6 border border-gray-200 rounded-lg p-4 bg-white">
      <div className="flex items-center justify-between mb-2">
        <h2 className="text-lg font-semibold text-gray-900">Étape 0 · Vérifications techniques</h2>
        <button onClick={onClose} className="text-gray-400 hover:text-gray-600" title="Fermer">
          <X className="h-5 w-5" />
        </button>
      </div>
      <p className="text-xs text-gray-500 mb-3">
        Ajoute des diapositives de test en fin de présentation pour vérifier ce que cette version de PowerPoint sait faire.
      </p>

      {!officeReady && (
        <div className="mb-3 p-3 rounded-md bg-amber-50 text-amber-800 text-sm">À lancer depuis le volet, dans PowerPoint.</div>
      )}

      <div className="flex items-center justify-between gap-3 mb-3">
        <label className="flex items-center gap-2 text-sm text-gray-700">
          <input type="checkbox" checked={cleanup} onChange={(e) => setCleanup(e.target.checked)} />
          Supprimer les diapositives de test à la fin
        </label>
        <button
          onClick={start}
          disabled={running || !officeReady}
          className="inline-flex items-center px-4 py-2 text-sm text-white rounded-md bg-indigo-600 hover:bg-indigo-700 disabled:opacity-50"
        >
          {running ? <RefreshCw className="h-4 w-4 mr-2 animate-spin" /> : <Play className="h-4 w-4 mr-2" />}
          {running ? 'En cours…' : 'Lancer'}
        </button>
      </div>

      <ul className="divide-y divide-gray-100">
        {results.map((r) => (
          <li key={r.id} className="py-2">
            <button className="w-full flex items-start gap-2 text-left" onClick={() => setOpen((o) => ({ ...o, [r.id]: !o[r.id] }))}>
              <span className="mt-0.5">{ICON[r.status]}</span>
              <span className="flex-1">
                <span className="block text-sm font-medium text-gray-900">{r.label}</span>
                <span className="block text-xs text-gray-600">{r.summary}</span>
              </span>
              <span className="text-xs text-gray-400 whitespace-nowrap">{r.ms} ms</span>
              {r.data !== undefined && (open[r.id] ? <ChevronDown className="h-4 w-4 text-gray-400" /> : <ChevronRight className="h-4 w-4 text-gray-400" />)}
            </button>
            {open[r.id] && r.data !== undefined && (
              <pre className="mt-2 p-2 bg-gray-50 rounded text-[11px] overflow-x-auto max-h-64">{JSON.stringify(r.data, null, 2)}</pre>
            )}
          </li>
        ))}
      </ul>

      {report && (
        <div className="mt-3 flex items-center justify-between text-xs text-gray-600">
          <span>
            Terminé en {(report.durationMs / 1000).toFixed(1)} s ·{' '}
            {sent ? 'rapport transmis à Claude' : "rapport non transmis : copiez-le et collez-le dans la conversation"}
          </span>
          <button
            onClick={() => navigator.clipboard.writeText(JSON.stringify(report, null, 2))}
            className="inline-flex items-center px-2 py-1 border border-gray-300 rounded hover:bg-gray-50"
          >
            <Copy className="h-3 w-3 mr-1" /> Copier
          </button>
        </div>
      )}
    </div>
  );
}
