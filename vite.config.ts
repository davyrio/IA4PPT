import { defineConfig, Plugin } from 'vite';
import react from '@vitejs/plugin-react';
import fs from 'fs';
import path from 'path';
import { apiHandler } from './server/api.ts';

/**
 * Outils de développement uniquement (serveur de dev, jamais dans le build) :
 * - POST /__diag/report : enregistre le rapport de l'écran Diagnostic dans diag/last-report.json
 * - GET  /__diag/sample?file= : sert un fichier du dossier INEXIA_SAMPLES (tests du lecteur de masque)
 */
function devDiagnostics(): Plugin {
  return {
    name: 'inexia-dev-diagnostics',
    apply: 'serve',
    configureServer(server) {
      server.middlewares.use('/__diag/report', (req, res) => {
        if (req.method !== 'POST') {
          res.statusCode = 405;
          return res.end();
        }
        let body = '';
        req.on('data', (c) => (body += c));
        req.on('end', () => {
          const dir = path.resolve(__dirname, 'diag');
          fs.mkdirSync(dir, { recursive: true });
          const stamp = new Date().toISOString().replace(/[:.]/g, '-');
          fs.writeFileSync(path.join(dir, `report-${stamp}.json`), body);
          fs.writeFileSync(path.join(dir, 'last-report.json'), body);
          res.statusCode = 204;
          res.end();
        });
      });
      server.middlewares.use('/__diag/sample', (req, res) => {
        // ?file=nom.pptx : fichier du dossier INEXIA_SAMPLES (nom simple, sans chemin)
        const dir = process.env.INEXIA_SAMPLES;
        const name = new URL(req.url ?? '', 'http://x').searchParams.get('file') ?? '';
        const file = dir && /^[\w.-]+$/.test(name) ? path.join(dir, name) : '';
        if (!file || !fs.existsSync(file)) {
          res.statusCode = 404;
          return res.end('Échantillon introuvable (INEXIA_SAMPLES, ?file=)');
        }
        res.setHeader('Content-Type', 'application/octet-stream');
        fs.createReadStream(file).pipe(res);
      });
    },
  };
}


/**
 * Canal de test vers le volet ouvert dans PowerPoint (serveur de dev uniquement) :
 * - POST /__dev/bridge/run  (corps = script JS) : exécute le script dans le volet, renvoie le résultat
 * - GET  /__dev/bridge/poll : le volet attend un script (attente longue)
 * - POST /__dev/bridge/result : le volet renvoie le résultat
 */
function devBridge(): Plugin {
  type Cmd = { id: string; code: string };
  const queue: Cmd[] = [];
  const pollers: ((c: Cmd) => void)[] = [];
  const waiting = new Map<string, (r: string) => void>();
  let seq = 0;
  let lastPoll = 0;
  const readBody = (req: import('http').IncomingMessage) =>
    new Promise<string>((ok) => {
      let b = '';
      req.on('data', (c) => (b += c));
      req.on('end', () => ok(b));
    });
  return {
    name: 'inexia-dev-bridge',
    apply: 'serve',
    configureServer(server) {
      server.middlewares.use('/__dev/bridge/status', (_req, res) => {
        res.setHeader('Content-Type', 'application/json');
        res.end(JSON.stringify({ connected: Date.now() - lastPoll < 30000 || pollers.length > 0, lastPoll: lastPoll ? new Date(lastPoll).toISOString() : null, queued: queue.length }));
      });
      server.middlewares.use('/__dev/bridge/poll', (req, res) => {
        lastPoll = Date.now();
        const send = (c: Cmd) => {
          res.setHeader('Content-Type', 'application/json');
          res.end(JSON.stringify(c));
        };
        const next = queue.shift();
        if (next) return send(next);
        const timer = setTimeout(() => {
          const i = pollers.indexOf(deliver);
          if (i >= 0) pollers.splice(i, 1);
          res.statusCode = 204;
          res.end();
        }, 25000);
        const deliver = (c: Cmd) => {
          clearTimeout(timer);
          send(c);
        };
        pollers.push(deliver);
        req.on('close', () => {
          const i = pollers.indexOf(deliver);
          if (i >= 0) {
            pollers.splice(i, 1);
            clearTimeout(timer);
          }
        });
      });
      server.middlewares.use('/__dev/bridge/result', async (req, res) => {
        const body = await readBody(req);
        try {
          const r = JSON.parse(body);
          waiting.get(r.id)?.(body);
          waiting.delete(r.id);
        } catch {
          /* ignoré */
        }
        res.statusCode = 204;
        res.end();
      });
      server.middlewares.use('/__dev/bridge/run', async (req, res) => {
        if (req.method !== 'POST') {
          res.statusCode = 405;
          return res.end();
        }
        const cmd = { id: String(++seq), code: await readBody(req) };
        const timeout = setTimeout(() => {
          waiting.delete(cmd.id);
          res.statusCode = 504;
          res.end(JSON.stringify({ ok: false, error: 'Pas de réponse du volet PowerPoint (ouvert ?)' }));
        }, 600000);
        waiting.set(cmd.id, (r) => {
          clearTimeout(timeout);
          res.setHeader('Content-Type', 'application/json');
          res.end(r);
        });
        const poller = pollers.shift();
        if (poller) poller(cmd);
        else queue.push(cmd);
      });
    },
  };
}

/** API du serveur (modèles autorisés, administration…), servie à la même adresse que le volet. */
function inexiaApi(): Plugin {
  return {
    name: 'inexia-api',
    configureServer(server) {
      server.middlewares.use(apiHandler());
    },
    configurePreviewServer(server) {
      server.middlewares.use(apiHandler());
    },
  };
}

// https://vitejs.dev/config/
export default defineConfig({
  plugins: [react(), inexiaApi(), devDiagnostics(), devBridge()],
  server: {
    port: 3000,
    strictPort: true,
    https: {
      key: fs.readFileSync('.cert/key.pem'),
      cert: fs.readFileSync('.cert/cert.pem'),
    },
  },
  build: {
    outDir: 'dist',
    sourcemap: true
  }
});
