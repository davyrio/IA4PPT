import fs from 'node:fs';
import https from 'node:https';
import http from 'node:http';
import path from 'node:path';
import { apiHandler } from './api.ts';
import { DATA_DIR } from './store.ts';

/**
 * Serveur autonome (hébergement) : sert l'application construite (dist/) et l'API.
 * Lancement : npm run build, puis npm run server. HTTPS avec .cert/ si présent (PORT, 3000 par défaut).
 * En développement, l'API est montée directement dans le serveur Vite (vite.config.ts).
 */
const PORT = Number(process.env.PORT ?? 3000);
const DIST = path.resolve(process.cwd(), 'dist');
const TYPES: Record<string, string> = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'text/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.json': 'application/json; charset=utf-8',
  '.png': 'image/png',
  '.svg': 'image/svg+xml',
  '.ico': 'image/x-icon',
  '.map': 'application/json',
  '.xml': 'application/xml',
};

const api = apiHandler();

function serveStatic(req: http.IncomingMessage, res: http.ServerResponse) {
  const url = new URL(req.url ?? '/', 'http://localhost');
  const rel = decodeURIComponent(url.pathname).replace(/^\/+/, '');
  let file = path.resolve(DIST, rel || 'index.html');
  if (!file.startsWith(DIST)) {
    res.statusCode = 403;
    return res.end();
  }
  if (!fs.existsSync(file) || fs.statSync(file).isDirectory()) file = path.join(DIST, 'index.html');
  res.setHeader('Content-Type', TYPES[path.extname(file)] ?? 'application/octet-stream');
  fs.createReadStream(file).pipe(res);
}

const handler = (req: http.IncomingMessage, res: http.ServerResponse) => api(req, res, () => serveStatic(req, res));

const cert = path.resolve('.cert');
const server = fs.existsSync(path.join(cert, 'key.pem'))
  ? https.createServer({ key: fs.readFileSync(path.join(cert, 'key.pem')), cert: fs.readFileSync(path.join(cert, 'cert.pem')) }, handler)
  : http.createServer(handler);

server.listen(PORT, () => console.log(`InexIA PowerPoint : port ${PORT}, données dans ${DATA_DIR}`));
