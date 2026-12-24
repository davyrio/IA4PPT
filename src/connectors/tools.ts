import type { ToolCall, ToolSpec } from '../llm/client';
import { takeConnectorResult } from '../data/session';
import { activeSkillDef } from '../skills/active';
import { figuresText, stillToRead } from '../skills/figures';
import { CAUSE_ADVICE, FailCause, failCause } from './errors';
import { callConnectorTool, ConnectorError, connectorTools, ToolResult, UserConnector } from './client';

/** Appel d'outil affiché sous la réponse (le résultat lui-même n'est gardé qu'en mémoire). */
export interface ToolUse {
  id: string;
  connector: string;
  connectorName: string;
  tool: string;
  title?: string;
  /** Arguments donnés par le modèle (filtres, dossier, période…) */
  args: Record<string, unknown>;
  status: 'running' | 'done' | 'error';
  ms?: number;
  error?: string;
  /** Nature de l'échec, pour le dire simplement */
  cause?: FailCause;
  truncated?: boolean;
}

/**
 * Résultats des outils, en mémoire seulement : ils servent aux tours suivants et au plan, mais ne
 * sont jamais écrits dans le document (données de dossiers clients).
 */
const results = new Map<string, string>();
export const toolResult = (id: string) => results.get(id);
export const keepResult = (id: string, text: string) => void results.set(id, text);

/** Longueur d'un résultat transmise au modèle ; le volet, lui, garde tout pour les calculs. */
const MODEL_RESULT = 60_000;

const HISTORY_RESULT = 8_000;
const HISTORY_TOTAL = 24_000;

/** Données consultées par une réponse, à joindre à son texte pour la suite de la conversation et le plan. */
export function toolDataOf(uses?: ToolUse[]): string {
  if (!uses?.length) return '';
  let budget = HISTORY_TOTAL;
  const parts: string[] = [];
  for (const u of uses.filter((x) => x.status === 'done')) {
    const r = results.get(u.id);
    const head = `[${u.connectorName} · ${u.title || u.tool} ${JSON.stringify(u.args)}]`;
    if (!r) {
      parts.push(`${head}\n(résultat non conservé : volet rechargé ; rappeler l'outil si ces données sont nécessaires)`);
      continue;
    }
    const cut = r.slice(0, Math.min(HISTORY_RESULT, Math.max(0, budget)));
    budget -= cut.length;
    parts.push(`${head}\n${cut}${cut.length < r.length ? '\n…(tronqué)' : ''}`);
  }
  return parts.length ? `\n\n<donnees_consultees>\n${parts.join('\n\n')}\n</donnees_consultees>` : '';
}

/** Longueur de description admise par les API ; la suite est donnée dans les consignes. */
const MAX_ABOUT = 1024;

/** Nom d'outil accepté par les API (lettres, chiffres, « _ » et « - », 64 caractères). */
const safeName = (s: string) => s.replace(/[^a-zA-Z0-9_-]+/g, '_');

/** Attente avant un nouvel essai : le connecteur est saturé, ou n'a pas répondu à une lecture. */
const RETRY_WAIT = 2_000;
async function patient(fn: () => Promise<ToolResult>, readOnly: boolean, signal?: AbortSignal): Promise<ToolResult> {
  // Saturé : l'appel n'a pas eu lieu, il peut être refait ; sans réponse : seulement s'il ne fait que lire
  const again = (cause: FailCause) => cause === 'busy' || (cause === 'down' && readOnly);
  const pause = () => new Promise((r) => setTimeout(r, RETRY_WAIT + Math.random() * 1_000));
  try {
    const r = await fn();
    if (!r.isError || !again(failCause(r.text))) return r;
  } catch (e) {
    if (signal?.aborted || !(e instanceof Error) || !again(e instanceof ConnectorError && e.needsLogin ? 'login' : failCause(e.message, e instanceof ConnectorError ? e.status : 0))) throw e;
  }
  await pause();
  signal?.throwIfAborted();
  return fn();
}

export interface ConnectorToolkit {
  specs: ToolSpec[];
  /** Texte ajouté aux consignes système : connecteurs disponibles et consignes de leurs serveurs */
  prompt: string;
  run: (call: ToolCall, signal?: AbortSignal) => Promise<{ use: ToolUse; output: string }>;
  /** Description d'un appel avant exécution (pour l'afficher pendant qu'il tourne) */
  describe: (call: ToolCall) => ToolUse;
}

/**
 * Outils des connecteurs utilisables dans cette conversation. Un connecteur dont la liste d'outils
 * ne peut être lue (connexion expirée…) est signalé au modèle plutôt que de bloquer la réponse.
 */
export async function connectorToolkit(connectors: UserConnector[], onNeedsLogin?: (id: string) => void): Promise<ConnectorToolkit | null> {
  if (!connectors.length) return null;
  const byName = new Map<string, { c: UserConnector; tool: string; title?: string; readOnly?: boolean }>();
  const specs: ToolSpec[] = [];
  const lines: string[] = [];
  const missing: string[] = [];
  const rest: string[] = [];
  await Promise.all(
    connectors.map(async (c) => {
      if (!c.connected) {
        missing.push(`- ${c.name} : l'utilisateur n'est pas connecté.`);
        return;
      }
      try {
        const list = await connectorTools(c.id);
        for (const t of list) {
          const name = `${safeName(c.id)}__${safeName(t.name)}`.slice(0, 64);
          byName.set(name, { c, tool: t.name, title: t.title, readOnly: t.readOnly });
          const about = `[${c.name}] ${t.title ? `${t.title}. ` : ''}${t.description ?? ''}`;
          specs.push({ name, description: about.slice(0, MAX_ABOUT), parameters: t.inputSchema ?? { type: 'object', properties: {} } });
          if (about.length > MAX_ABOUT) rest.push(`- ${name} : …${about.slice(MAX_ABOUT, MAX_ABOUT + 2_000)}`);
        }
        lines.push(
          `### ${c.name}\nOutils préfixés « ${safeName(c.id)}__ ».${c.description ? `\n${c.description}` : ''}${c.instructions ? `\n\nConsignes du serveur ${c.name} :\n${c.instructions.trim()}` : ''}`
        );
      } catch (e) {
        if (e instanceof ConnectorError && e.needsLogin) {
          onNeedsLogin?.(c.id);
          missing.push(`- ${c.name} : la connexion de l'utilisateur a expiré.`);
        } else missing.push(`- ${c.name} : indisponible (${e instanceof Error ? e.message : String(e)}).`);
      }
    })
  );
  if (!specs.length && !missing.length) return null;

  const prompt = [
    '## Connecteurs',
    specs.length
      ? "Tu peux consulter les outils de l'utilisateur ci-dessous quand sa demande porte sur ses données (dossiers clients, comptabilité, paie, CRM…). Appelle-les seulement si nécessaire, en regroupant les besoins (peu d'appels). Ne devine jamais un chiffre : appuie-toi sur les résultats, et dis d'où viennent les données (nom du connecteur). Si un outil répond par une erreur (droits insuffisants, domaine non ouvert, dossier introuvable) ou un résultat vide, ne conclus pas tout de suite : essaie les autres outils qui donnent la même information (par exemple les outils de comptabilité quand ceux d'indicateurs sont refusés), puis dis simplement ce qui n'a pas pu être obtenu. Les données sont confidentielles : ne les reprends que dans la mesure utile à la présentation."
      : '',
    ...lines,
    rest.length ? `Suite des descriptions d'outils trop longues :\n${rest.join('\n')}` : '',
    missing.length ? `Connecteurs non disponibles pour le moment (si l'utilisateur demande ces données, invite-le à se connecter depuis le menu « + » › Connecteurs) :\n${missing.join('\n')}` : '',
  ]
    .filter(Boolean)
    .join('\n\n');

  const describe = (call: ToolCall): ToolUse => {
    const m = byName.get(call.name);
    return { id: call.id, connector: m?.c.id ?? '', connectorName: m?.c.name ?? 'Outil', tool: m?.tool ?? call.name, title: m?.title, args: call.args, status: 'running' };
  };

  const run = async (call: ToolCall, signal?: AbortSignal) => {
    const use = describe(call);
    const m = byName.get(call.name);
    const t = performance.now();
    if (!m) return { use: { ...use, status: 'error' as const, error: 'Outil inconnu' }, output: `Erreur : outil « ${call.name} » inconnu.` };
    try {
      const r = await patient(() => callConnectorTool(m.c.id, m.tool, call.args, signal), !!m.readOnly, signal);
      // Balance comptable : gardée pour les calculs, cumulée par compte pour l'IA
      const balance = r.isError || r.truncated ? undefined : takeConnectorResult(r.text, call.args, m.c.name);
      const text = (balance ?? r.text).slice(0, MODEL_RESULT);
      const cause = r.isError ? failCause(r.text) : undefined;
      const truncated = r.truncated || text.length < (balance ?? r.text).length;
      // Lecture refusée : l'IA reçoit les calculs possibles avec ce qui est déjà lu
      const next = balance ? stillToRead(activeSkillDef()) : r.isError ? figuresText(activeSkillDef()) : '';
      results.set(call.id, text);
      return {
        use: { ...use, status: r.isError ? ('error' as const) : ('done' as const), ms: Math.round(performance.now() - t), truncated, ...(cause ? { error: r.text.slice(0, 400), cause } : {}) },
        output: (r.isError ? `Erreur renvoyée par ${m.c.name} : ` : '') + (text || '(résultat vide)') + (truncated ? '\n…(résultat tronqué : affine les filtres si besoin)' : '') + (cause ? `\n\n${CAUSE_ADVICE[cause]}` : '') + next,
      };
    } catch (e) {
      if (e instanceof DOMException && e.name === 'AbortError') throw e;
      const needsLogin = e instanceof ConnectorError && e.needsLogin;
      if (needsLogin) onNeedsLogin?.(m.c.id);
      const msg = e instanceof Error ? e.message : String(e);
      const cause = needsLogin ? 'login' : failCause(msg, e instanceof ConnectorError ? e.status : 0);
      return {
        use: { ...use, status: 'error' as const, ms: Math.round(performance.now() - t), error: msg, cause },
        output: needsLogin ? `Erreur : la connexion de l'utilisateur à ${m.c.name} a expiré ; invite-le à se reconnecter depuis le menu « + » › Connecteurs.` : `Erreur : ${msg}\n\n${CAUSE_ADVICE[cause]}`,
      };
    }
  };

  return { specs, prompt, run, describe };
}
