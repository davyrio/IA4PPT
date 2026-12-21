/**
 * Canal de test (développement uniquement, jamais dans le build) : le volet ouvert dans
 * PowerPoint interroge le serveur de dev et exécute les scripts qu'on lui envoie
 * (POST /__dev/bridge/run). Sert à vérifier le rendu dans le vrai PowerPoint.
 * Le script reçoit `ctx` : { PowerPoint, Office, load(path) } et peut renvoyer une valeur.
 */
const AsyncFunction = Object.getPrototypeOf(async () => {}).constructor as new (...args: string[]) => (ctx: unknown) => Promise<unknown>;

function serialise(v: unknown): unknown {
  try {
    return JSON.parse(JSON.stringify(v ?? null));
  } catch {
    return String(v);
  }
}

export function startDevBridge() {
  if (!import.meta.env.DEV || typeof Office === 'undefined' || Office.context?.host !== Office.HostType.PowerPoint) return;
  const ctx = { PowerPoint, Office, load: (p: string) => import(/* @vite-ignore */ p) };
  let stopped = false;
  const loop = async () => {
    while (!stopped) {
      try {
        const res = await fetch('/__dev/bridge/poll');
        if (res.status !== 200) {
          if (res.status !== 204) await new Promise((r) => setTimeout(r, 3000));
          continue;
        }
        const cmd = (await res.json()) as { id: string; code: string };
        let out: { id: string; ok: boolean; value?: unknown; error?: string };
        try {
          out = { id: cmd.id, ok: true, value: serialise(await new AsyncFunction('ctx', cmd.code)(ctx)) };
        } catch (e) {
          out = { id: cmd.id, ok: false, error: e instanceof Error ? `${e.message}\n${e.stack ?? ''}` : String(e) };
        }
        await fetch('/__dev/bridge/result', { method: 'POST', body: JSON.stringify(out) });
      } catch {
        await new Promise((r) => setTimeout(r, 3000));
      }
    }
  };
  loop();
  import.meta.hot?.dispose(() => (stopped = true));
}
