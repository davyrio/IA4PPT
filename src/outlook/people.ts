import type { Person } from './types';

/** Destinataires : adresses, domaines internes, rappels avant l'envoi. */

export const EMAIL = /^[^\s@,;<>"]+@[^\s@,;<>"]+\.[^\s@,;<>"]+$/;
export const domainOf = (address: string) => address.toLowerCase().split('@')[1] ?? '';

/** Domaine interne : exactement celui-là, ou un de ses sous-domaines (« faux-cabinet.fr » n'en est pas un). */
export function isInternal(address: string, domains: string[]): boolean {
  const d = domainOf(address);
  return !!d && domains.some((x) => x && (d === x.toLowerCase() || d.endsWith(`.${x.toLowerCase()}`)));
}

export const showPerson = (p: Person) => (p.name && p.name.toLowerCase() !== p.address ? `${p.name} <${p.address}>` : p.address);

/** Adresses écrites par le modèle : nettoyées, sans doublon ; `bad` : illisibles. */
export function readAddresses(v: unknown): { ok: string[]; bad: string[] } {
  const raw = (Array.isArray(v) ? v : typeof v === 'string' ? v.split(/[;,]/) : []).map((x) => String(x).trim()).filter(Boolean);
  const ok = new Set<string>();
  const bad: string[] = [];
  for (const r of raw) {
    const a = (/<([^>]+)>/.exec(r)?.[1] ?? r).trim().toLowerCase();
    if (EMAIL.test(a)) ok.add(a);
    else bad.push(r);
  }
  return { ok: [...ok], bad };
}

/** Rappels affichés sur un brouillon ou une invitation : domaines externes et adresses jamais vues. */
export function recipientNotes(addresses: string[], domains: string[], seen: Set<string>): string[] {
  const outside = [...new Set(addresses.filter((a) => !isInternal(a, domains)).map(domainOf))];
  const unknown = addresses.filter((a) => !seen.has(a));
  return [
    ...(outside.length ? [`Destinataires externes : ${outside.join(', ')}.`] : []),
    ...(unknown.length ? [`À vérifier, ${unknown.length > 1 ? 'adresses absentes' : 'adresse absente'} de vos demandes et des mails lus : ${unknown.join(', ')}.`] : []),
  ];
}
