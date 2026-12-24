// Tests unitaires (npm test) : chaque tests/*.test.ts est assemblé par esbuild (livré avec Vite)
// puis lancé par le lanceur de tests de Node.
import { build } from 'esbuild';
import { spawnSync } from 'node:child_process';
import fs from 'node:fs';
import path from 'node:path';

const out = path.resolve('node_modules/.cache/inexia-tests');
fs.rmSync(out, { recursive: true, force: true });
const entryPoints = fs.readdirSync('tests').filter((f) => f.endsWith('.test.ts')).map((f) => `tests/${f}`);
await build({ entryPoints, outdir: out, outExtension: { '.js': '.mjs' }, bundle: true, platform: 'node', format: 'esm', external: ['jszip', 'yaml'], define: { 'import.meta.env.BASE_URL': '"/"', 'import.meta.env.DEV': 'false' }, logLevel: 'error' });
const files = fs.readdirSync(out).map((f) => path.join(out, f));
process.exit(spawnSync(process.execPath, ['--test', ...files], { stdio: 'inherit' }).status ?? 1);
