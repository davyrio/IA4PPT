import { useState } from 'react';
import { AlertTriangle, CheckCircle2, ChevronDown, ChevronRight, Copy, Loader2, MinusCircle, Play, XCircle } from 'lucide-react';
import { runDiagnostics, CheckResult, DiagnosticsReport } from '../../diagnostics/checks';
import { getLLMLogs, LLMCallLog } from '../../llm/client';

const ICON = {
  ok: <CheckCircle2 className="h-4 w-4 text-emerald-600" />,
  warn: <AlertTriangle className="h-4 w-4 text-amber-500" />,
  ko: <XCircle className="h-4 w-4 text-danger-600" />,
  skip: <MinusCircle className="h-4 w-4 text-ink-400" />,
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

function Details({ data }: { data: unknown }) {
  return <pre className="mt-2 max-h-64 overflow-auto rounded-md bg-ink-50 p-2 text-[10.5px] leading-snug dark:bg-ink-900">{JSON.stringify(data, null, 2)}</pre>;
}

function ChecksSection() {
  const [running, setRunning] = useState(false);
  const [cleanup, setCleanup] = useState(true);
  const [results, setResults] = useState<CheckResult[]>([]);
  const [open, setOpen] = useState<Record<string, boolean>>({});
  const [report, setReport] = useState<DiagnosticsReport | null>(null);
  const [sent, setSent] = useState<boolean | null>(null);

  const officeReady = typeof Office !== 'undefined' && Office.context?.host === Office.HostType.PowerPoint;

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
    <section>
      <h2 className="text-xs font-semibold uppercase tracking-wide text-ink-500">Vérifications PowerPoint</h2>
      <p className="mt-1 text-xs text-ink-500 dark:text-ink-400">
        Ajoute des diapositives de test en fin de présentation pour vérifier ce que cette version de PowerPoint sait faire.
      </p>
      {!officeReady && <p className="mt-2 rounded-md bg-amber-50 px-3 py-2 text-xs text-amber-800 dark:bg-amber-900/20 dark:text-amber-200">À lancer depuis le volet, dans PowerPoint.</p>}

      <div className="mt-3 flex items-center justify-between gap-3">
        <label className="flex items-center gap-2 text-xs text-ink-700 dark:text-ink-300">
          <input type="checkbox" checked={cleanup} onChange={(e) => setCleanup(e.target.checked)} />
          Supprimer les diapositives de test
        </label>
        <button className="btn-primary" onClick={start} disabled={running || !officeReady}>
          {running ? <Loader2 className="h-4 w-4 animate-spin" /> : <Play className="h-4 w-4" />}
          {running ? 'En cours…' : 'Lancer'}
        </button>
      </div>

      <ul className="mt-3 divide-y divide-ink-100 dark:divide-ink-800">
        {results.map((r) => (
          <li key={r.id} className="py-2">
            <button className="flex w-full items-start gap-2 text-left" onClick={() => setOpen((o) => ({ ...o, [r.id]: !o[r.id] }))}>
              <span className="mt-0.5">{ICON[r.status]}</span>
              <span className="min-w-0 flex-1">
                <span className="block text-xs font-medium">{r.label}</span>
                <span className="block text-[11px] text-ink-500 dark:text-ink-400">{r.summary}</span>
              </span>
              <span className="whitespace-nowrap text-[10px] text-ink-400">{r.ms} ms</span>
              {r.data !== undefined && (open[r.id] ? <ChevronDown className="h-4 w-4 text-ink-400" /> : <ChevronRight className="h-4 w-4 text-ink-400" />)}
            </button>
            {open[r.id] && r.data !== undefined && <Details data={r.data} />}
          </li>
        ))}
      </ul>

      {report && (
        <div className="mt-2 flex items-center justify-between gap-2 text-[11px] text-ink-500">
          <span>
            Terminé en {(report.durationMs / 1000).toFixed(1)} s · {sent ? 'rapport transmis' : 'rapport non transmis : copiez-le'}
          </span>
          <button className="btn-secondary px-2 py-1 text-[11px]" onClick={() => navigator.clipboard.writeText(JSON.stringify(report, null, 2))}>
            <Copy className="h-3 w-3" /> Copier
          </button>
        </div>
      )}
    </section>
  );
}

function LlmLogSection() {
  const [logs, setLogs] = useState<LLMCallLog[]>(getLLMLogs);
  const [open, setOpen] = useState<number | null>(null);

  return (
    <section>
      <div className="flex items-center justify-between">
        <h2 className="text-xs font-semibold uppercase tracking-wide text-ink-500">Appels au modèle</h2>
        <button className="text-[11px] text-ink-500 underline-offset-2 hover:underline" onClick={() => setLogs(getLLMLogs())}>
          Actualiser
        </button>
      </div>
      {logs.length === 0 ? (
        <p className="mt-2 text-xs text-ink-400">Aucun appel depuis l'ouverture du volet.</p>
      ) : (
        <ul className="mt-2 divide-y divide-ink-100 dark:divide-ink-800">
          {logs.map((l, i) => (
            <li key={i} className="py-1.5">
              <button className="flex w-full items-center gap-2 text-left text-[11px]" onClick={() => setOpen(open === i ? null : i)}>
                {l.ok ? <CheckCircle2 className="h-3.5 w-3.5 text-emerald-600" /> : <XCircle className="h-3.5 w-3.5 text-danger-600" />}
                <span className="font-medium">{l.kind}</span>
                <span className="truncate text-ink-500">{l.model ?? ''}</span>
                <span className="ml-auto whitespace-nowrap text-ink-400">
                  {new Date(l.at).toLocaleTimeString()} · {l.ms} ms
                </span>
              </button>
              {open === i && <Details data={l} />}
            </li>
          ))}
        </ul>
      )}
    </section>
  );
}

export default function DiagnosticsView() {
  return (
    <div className="flex-1 space-y-6 overflow-y-auto px-4 py-4">
      <ChecksSection />
      <LlmLogSection />
    </div>
  );
}
