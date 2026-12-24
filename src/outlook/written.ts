import { remember, WRITTEN_KEY } from './prefs';

/**
 * Textes rédigés par InexIA, reconnus à l'envoi (public/outlook-envoi.js) pour rappeler de les relire.
 * Seules des empreintes de phrases sont gardées : ni le texte, ni le destinataire. `prints` et `hash`
 * existent aussi dans ce fichier, qu'Outlook exécute seul ; un test vérifie qu'ils donnent le même résultat.
 */
export interface Written {
  /** Domaines internes, pour reconnaître un destinataire externe */
  domains: string[];
  /** Un élément par texte : jour (depuis 1970) et empreintes de ses phrases */
  texts: { day: number; prints: string[] }[];
}
/** Place comptée : Outlook limite à 32 Ko tout ce que le complément garde dans la boîte. */
const MAX_TEXTS = 25;
const MAX_PRINTS = 30;
const DAYS = 14;

function hash(s: string): string {
  let a = 0xdeadbeef;
  let b = 0x41c6ce57;
  for (let i = 0; i < s.length; i++) {
    const c = s.charCodeAt(i);
    a = Math.imul(a ^ c, 2654435761);
    b = Math.imul(b ^ c, 1597334677);
  }
  return ((a ^ (b >>> 15)) >>> 0).toString(36) + ((b ^ (a >>> 13)) >>> 0).toString(36);
}

/** Empreintes des phrases assez longues pour être reconnues ; ponctuation, casse et mise en forme ignorées. */
export const prints = (text: string): string[] =>
  text.split(/[!?;\r\n]+|[.:](?=\s|$)/).map((s) => s.toLowerCase().replace(/[^0-9a-zà-öø-ÿœ]/g, '')).filter((s) => s.length >= 15).map(hash);

export function addWritten(before: Written | undefined, text: string, domains: string[], day = Math.floor(Date.now() / 86_400_000)): Written {
  const mine = [...new Set(prints(text))].slice(0, MAX_PRINTS);
  const old = (before?.texts ?? []).filter((t) => t.day > day - DAYS && t.prints.join() !== mine.join());
  return { domains, texts: mine.length ? [{ day, prints: mine }, ...old].slice(0, MAX_TEXTS) : old };
}

/** Échec sans conséquence : le mail partira sans rappel. */
export const rememberWritten = (text: string, domains: string[]) => void remember<Written>(WRITTEN_KEY, (old) => addWritten(old, text, domains)).catch(() => {});
