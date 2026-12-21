import { defineConfig, Plugin } from 'vite';
import react from '@vitejs/plugin-react';
import fs from 'fs';
import path from 'path';

/**
 * Outils de développement uniquement (serveur de dev, jamais dans le build) :
 * - POST /__diag/report : enregistre le rapport de l'écran Diagnostic dans diag/last-report.json
 * - GET  /__diag/sample : sert le fichier désigné par INEXIA_SAMPLE (tests du lecteur de masque)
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
      server.middlewares.use('/__diag/sample', (_req, res) => {
        const file = process.env.INEXIA_SAMPLE;
        if (!file || !fs.existsSync(file)) {
          res.statusCode = 404;
          return res.end('INEXIA_SAMPLE non défini');
        }
        res.setHeader('Content-Type', 'application/octet-stream');
        fs.createReadStream(file).pipe(res);
      });
    },
  };
}

// https://vitejs.dev/config/
export default defineConfig({
  plugins: [react(), devDiagnostics()],
  server: {
    port: 3000,
    strictPort: true,
    https: {
      key: fs.readFileSync('.cert/key.pem'),
      cert: fs.readFileSync('.cert/cert.pem'),
    },
    headers: {
      'Access-Control-Allow-Origin': 'https://api.unsplash.com'
    }
  },
  build: {
    outDir: 'dist',
    sourcemap: true
  }
});
