import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import { DATA_DIR, readSecrets, writeSecrets } from './store.ts';

/**
 * Coffre des jetons des utilisateurs (connecteurs à connexion personnelle).
 *
 * Le volet ne connaît qu'un identifiant de session opaque (64 caractères hexadécimaux, tiré au
 * hasard et gardé sur le poste) ; les jetons restent ici, chiffrés (AES-256-GCM, clé dans
 * secrets.yaml), rangés sous l'empreinte SHA-256 de cet identifiant.
 */

export interface UserToken {
  accessToken: string;
  refreshToken?: string;
  /** Expiration du jeton d'accès (ms depuis 1970) */
  expiresAt?: number;
  scope?: string;
  connectedAt: string;
  /** Client OAuth avec lequel le jeton a été obtenu (une nouvelle inscription l'invalide) */
  clientId?: string;
  /** Compte Microsoft : à qui est ce jeton */
  user?: { id: string; name: string; email: string };
}

const FILE = path.join(DATA_DIR, 'vault.json');
export const SID = /^[a-f0-9]{64}$/;

function key(): Buffer {
  const s = readSecrets();
  if (!s.vaultKey) {
    s.vaultKey = crypto.randomBytes(32).toString('base64');
    writeSecrets(s);
  }
  return Buffer.from(s.vaultKey, 'base64');
}

const slot = (sid: string) => crypto.createHash('sha256').update(sid).digest('hex');

type Store = Record<string, Record<string, string>>;

function load(): Store {
  try {
    return JSON.parse(fs.readFileSync(FILE, 'utf8')) as Store;
  } catch {
    return {};
  }
}

function save(s: Store) {
  fs.mkdirSync(path.dirname(FILE), { recursive: true });
  fs.writeFileSync(FILE, JSON.stringify(s), { encoding: 'utf8', mode: 0o600 });
}

/** Chiffre une valeur avec la clé du coffre. */
export function seal(v: unknown): string {
  const iv = crypto.randomBytes(12);
  const c = crypto.createCipheriv('aes-256-gcm', key(), iv);
  const body = Buffer.concat([c.update(JSON.stringify(v), 'utf8'), c.final()]);
  return Buffer.concat([iv, c.getAuthTag(), body]).toString('base64');
}

export function open<T = UserToken>(s: string): T | undefined {
  try {
    const b = Buffer.from(s, 'base64');
    const d = crypto.createDecipheriv('aes-256-gcm', key(), b.subarray(0, 12));
    d.setAuthTag(b.subarray(12, 28));
    return JSON.parse(Buffer.concat([d.update(b.subarray(28)), d.final()]).toString('utf8')) as T;
  } catch {
    return undefined;
  }
}

export function getToken(sid: string, connector: string): UserToken | undefined {
  const v = load()[slot(sid)]?.[connector];
  return v ? open(v) : undefined;
}

export function setToken(sid: string, connector: string, t: UserToken) {
  const s = load();
  const k = slot(sid);
  s[k] = { ...s[k], [connector]: seal(t) };
  save(s);
}

export function dropToken(sid: string, connector: string) {
  const s = load();
  const k = slot(sid);
  if (!s[k]?.[connector]) return;
  delete s[k][connector];
  if (!Object.keys(s[k]).length) delete s[k];
  save(s);
}

/** Retire les jetons d'un connecteur pour tous les utilisateurs (suppression, nouvelle inscription). */
export function dropConnector(connector: string) {
  const s = load();
  for (const k of Object.keys(s)) {
    delete s[k][connector];
    if (!Object.keys(s[k]).length) delete s[k];
  }
  save(s);
}

/** Nombre d'utilisateurs connectés par connecteur (tableau de bord de l'admin). */
export function connectedCounts(): Record<string, number> {
  const out: Record<string, number> = {};
  for (const u of Object.values(load())) for (const c of Object.keys(u)) out[c] = (out[c] ?? 0) + 1;
  return out;
}
