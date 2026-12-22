import { toApiBase } from './client';

/**
 * Coût et budget, d'après le proxy LiteLLM.
 * - Coût : jetons consommés (renvoyés par chaque réponse) × tarifs de `/model/info`. La recherche
 *   web, facturée à part par certains fournisseurs, n'est pas comptée : c'est une estimation.
 * - Budget : `/key/info` (plafonds par jour, par mois… de la clé) ; rien si la clé n'en a pas.
 */

interface Price {
  input?: number;
  output?: number;
  cacheRead?: number;
  cacheWrite?: number;
}

interface Endpoint {
  endpoint: string;
  apiKey: string;
}

const pricing = new Map<string, Promise<Map<string, Price>>>();

function proxyBase(endpoint: string) {
  return toApiBase(endpoint).replace(/\/v1$/, '');
}

function pricesFor({ endpoint, apiKey }: Endpoint): Promise<Map<string, Price>> {
  const key = endpoint;
  let p = pricing.get(key);
  if (!p) {
    p = fetch(`${proxyBase(endpoint)}/model/info`, { headers: { Authorization: `Bearer ${apiKey}` } })
      .then((r) => (r.ok ? r.json() : { data: [] }))
      .then((j: { data?: { model_name: string; model_info?: Record<string, number | null> }[] }) => {
        const m = new Map<string, Price>();
        for (const d of j.data ?? []) {
          const i = d.model_info ?? {};
          m.set(d.model_name, {
            input: i.input_cost_per_token ?? undefined,
            output: i.output_cost_per_token ?? undefined,
            cacheRead: i.cache_read_input_token_cost ?? undefined,
            cacheWrite: i.cache_creation_input_token_cost ?? undefined,
          });
        }
        return m;
      })
      .catch(() => {
        pricing.delete(key);
        return new Map<string, Price>();
      });
    pricing.set(key, p);
  }
  return p;
}

/** Usage renvoyé par Chat Completions ou Responses (champs des deux formats). */
export interface RawUsage {
  prompt_tokens?: number;
  completion_tokens?: number;
  input_tokens?: number;
  output_tokens?: number;
  prompt_tokens_details?: { cached_tokens?: number; cache_write_tokens?: number } | null;
  input_tokens_details?: { cached_tokens?: number; cache_write_tokens?: number } | null;
  cache_creation_input_tokens?: number;
  cost?: number | null;
}

function costOf(u: RawUsage, p: Price | undefined): number {
  if (typeof u.cost === 'number') return u.cost;
  if (!p) return 0;
  const input = u.input_tokens ?? u.prompt_tokens ?? 0;
  const output = u.output_tokens ?? u.completion_tokens ?? 0;
  const details = u.input_tokens_details ?? u.prompt_tokens_details ?? {};
  const cached = details?.cached_tokens ?? 0;
  const written = u.cache_creation_input_tokens || details?.cache_write_tokens || 0;
  const fresh = Math.max(0, input - cached - written);
  return fresh * (p.input ?? 0) + cached * (p.cacheRead ?? p.input ?? 0) + written * (p.cacheWrite ?? p.input ?? 0) + output * (p.output ?? 0);
}

type Listener = (cost: number) => void;
const listeners = new Set<Listener>();

/** Abonnement au coût de chaque appel (en dollars). */
export function onUsage(fn: Listener): () => void {
  listeners.add(fn);
  return () => listeners.delete(fn);
}

/** Appelé par le client après chaque réponse. */
export function recordUsage(at: Endpoint, model: string, usage: RawUsage | undefined | null) {
  if (!usage) return;
  pricesFor(at).then((prices) => {
    const cost = costOf(usage, prices.get(model));
    if (cost > 0) listeners.forEach((l) => l(cost));
  });
}

export interface BudgetLimit {
  /** « jour », « mois »… */
  label: string;
  spend: number;
  max: number;
  resetAt?: string;
}

export interface Budget {
  limits: BudgetLimit[];
  /** Part consommée du plafond le plus entamé (0-1) */
  ratio: number;
}

const PERIODS: Record<string, string> = { '1d': 'jour', '24h': 'jour', '7d': 'semaine', '1w': 'semaine', '30d': 'mois', '1mo': 'mois', '31d': 'mois', '365d': 'an', '1y': 'an' };
const periodLabel = (d?: string | null) => (d ? (PERIODS[d] ?? d) : 'total');

/** Budget de la clé ; `null` si elle n'a aucun plafond. */
export async function fetchBudget({ endpoint, apiKey }: Endpoint): Promise<Budget | null> {
  const res = await fetch(`${proxyBase(endpoint)}/key/info`, { headers: { Authorization: `Bearer ${apiKey}` } });
  if (!res.ok) return null;
  const j = await res.json();
  const i = j?.info ?? j ?? {};
  const limits: BudgetLimit[] = [];
  const usage: Record<string, { current_spend?: number }> = i.budget_limits_usage ?? {};
  for (const l of (i.budget_limits ?? []) as { max_budget?: number; budget_duration?: string; reset_at?: string }[]) {
    if (!l.max_budget) continue;
    const spend = usage[l.budget_duration ?? '']?.current_spend ?? 0;
    limits.push({ label: periodLabel(l.budget_duration), spend, max: l.max_budget, resetAt: l.reset_at });
  }
  if (!limits.length && i.max_budget) limits.push({ label: periodLabel(i.budget_duration), spend: i.spend ?? 0, max: i.max_budget, resetAt: i.budget_reset_at ?? undefined });
  if (!limits.length) return null;
  return { limits, ratio: Math.max(...limits.map((l) => l.spend / l.max)) };
}

export function formatDollars(v: number): string {
  const digits = v < 0.1 ? 3 : 2;
  return `${v.toLocaleString('fr-FR', { minimumFractionDigits: digits, maximumFractionDigits: digits })} $`;
}
