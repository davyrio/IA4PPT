import { z } from 'zod';
import { RawUsage, recordUsage } from './usage';
import { LLMSettings } from '../state/settings';
import { Attachment } from './attachments';

export type Role = 'system' | 'user' | 'assistant';
export interface ChatMessage {
  role: Role;
  content: string;
  /** Fichiers joints (messages utilisateur) : PDF et images envoyés tels quels, autres en texte */
  attachments?: Attachment[];
}

export interface LLMModel {
  id: string;
  mode?: string;
}

/** Source web citée par le modèle. */
export interface WebSource {
  url: string;
  title?: string;
}

export interface LLMCallLog {
  at: string;
  kind: 'chat' | 'stream' | 'structured' | 'models';
  api?: Api;
  model?: string;
  ms: number;
  ok: boolean;
  request?: unknown;
  response?: unknown;
  error?: string;
}

export interface CallOptions {
  temperature?: number;
  signal?: AbortSignal;
  maxTokens?: number;
  /** Autorise le modèle à chercher sur le web */
  webSearch?: boolean;
  /** Sources web consultées (appelé une fois, en fin de réponse) */
  onSources?: (sources: WebSource[]) => void;
  /** Recherche web en cours (pour l'afficher) */
  onStatus?: (status: 'searching' | 'writing') => void;
  /** Outils que le modèle peut appeler (connecteurs) ; réponse diffusée seulement */
  tools?: ToolSpec[];
  /** Exécute un appel d'outil du modèle et renvoie le texte du résultat */
  onToolCall?: (call: ToolCall) => Promise<string>;
  /** Nombre maximal d'allers-retours avec les outils (8 par défaut) */
  maxToolRounds?: number;
  /**
   * Avancement d'une réponse longue (réponse structurée diffusée) : réflexion du modèle quand il en
   * fournit un résumé, et texte produit jusqu'ici. Appelé au plus quelques fois par seconde.
   */
  onProgress?: (p: LLMProgress) => void;
}

/** Avancement d'une réponse : réflexion (résumé fourni par le modèle) et texte produit. */
export interface LLMProgress {
  thinking: string;
  text: string;
}

/** Ce que fait le modèle en ce moment, en une ligne : réflexion, sinon rédaction. */
export function progressLine(p: LLMProgress): string {
  return lastThought(p.thinking) || (p.text ? `Rédaction en cours (${p.text.length} caractères)…` : '');
}

/** Dernière phrase (ou fin) d'une réflexion, pour l'afficher sur une ligne. */
export function lastThought(thinking: string, max = 180): string {
  const t = thinking.replace(/\*\*/g, '').replace(/\s+/g, ' ').trim();
  if (!t) return '';
  const parts = t.split(/(?<=[.!?…])\s+/).filter(Boolean);
  // Phrase en cours d'écriture encore courte : la dernière phrase complète est plus lisible
  let last = parts[parts.length - 1] ?? t;
  if (parts.length > 1 && !/[.!?…]$/.test(last) && last.length < 60) last = parts[parts.length - 2];
  else if (parts.length === 1 && !/[.!?…]$/.test(last) && last.length < 30) return '';
  return last.length > max ? `…${last.slice(-max)}` : last;
}

/** Outil déclaré au modèle (appel de fonction). */
export interface ToolSpec {
  name: string;
  description?: string;
  parameters: Record<string, unknown>;
}
export interface ToolCall {
  id: string;
  name: string;
  /** Arguments décodés (objet vide si le JSON du modèle est invalide) */
  args: Record<string, unknown>;
  raw: string;
}
/** Outils à transmettre à une rédaction : déclarations, exécution et consignes système. */
export interface ConnectorTools {
  specs: ToolSpec[];
  onToolCall: (call: ToolCall) => Promise<string>;
  prompt?: string;
}
export const toolOptions = (t?: ConnectorTools): Pick<CallOptions, 'tools' | 'onToolCall'> => (t?.specs.length ? { tools: t.specs, onToolCall: t.onToolCall } : {});

/** Tour d'outils déjà joué : texte du modèle, appels et résultats, renvoyés au tour suivant. */
interface ToolTurn {
  text: string;
  calls: (ToolCall & { output: string })[];
}

const parseArgs = (raw: string): Record<string, unknown> => {
  try {
    const v = JSON.parse(raw || '{}');
    return v && typeof v === 'object' && !Array.isArray(v) ? v : {};
  } catch {
    return {};
  }
};
const toolParams = (p?: Record<string, unknown>) => (p && p.type === 'object' ? p : { type: 'object', properties: {}, ...(p ?? {}) });

/** responses : API Responses (recherche web pour tous les modèles) ; chat : Chat Completions. */
export type Api = 'responses' | 'chat';

export class LLMError extends Error {
  constructor(message: string, readonly status?: number) {
    super(message);
  }
}

/** Normalise l'URL saisie : retire le « / » final et ajoute « /v1 » si absent. */
export function toApiBase(endpoint: string): string {
  const trimmed = endpoint.trim().replace(/\/+$/, '');
  return /\/v1$/.test(trimmed) ? trimmed : `${trimmed}/v1`;
}

const LOG_LIMIT = 50;
const logs: LLMCallLog[] = [];
function log(entry: LLMCallLog) {
  logs.unshift(entry);
  logs.length = Math.min(logs.length, LOG_LIMIT);
}
export const getLLMLogs = () => logs.slice();

async function readError(res: Response): Promise<LLMError> {
  let detail = res.statusText;
  try {
    const data = await res.json();
    detail = data?.error?.message ?? detail;
  } catch {
    /* corps non JSON */
  }
  return new LLMError(`HTTP ${res.status} - ${detail}`, res.status);
}

/** Certains modèles refusent une température personnalisée : on retente sans. */
const isTemperatureError = (e: unknown) => e instanceof LLMError && /temperature/i.test(e.message);
/** API absente du proxy : on bascule sur l'autre. */
const isApiMissing = (e: unknown) => e instanceof LLMError && (e.status === 404 || e.status === 405 || (e.status === 400 && /not (supported|implemented)|unknown (url|endpoint)/i.test(e.message)));

/**
 * Balises de citation que certains modèles (Claude via LiteLLM) laissent dans le texte :
 * `<invoke name="cite" index="…">texte</invoke>` → texte.
 */
export function stripCiteTags(text: string): string {
  return text.replace(/<invoke name="cite"[^>]*>/g, '').replace(/<\/invoke>/g, '').replace(/^\s*\n/, '');
}
/** Texte affichable d'un flux en cours : nettoyé, sans balise entamée en fin de chaîne. */
const stableText = (raw: string) => stripCiteTags(raw.replace(/<[^>]*$/, ''));

const WEB_HINT = "Si tu utilises la recherche web, n'écris aucune balise : la liste des sources est affichée à part.";

function dedupe(sources: WebSource[]): WebSource[] {
  const seen = new Map<string, WebSource>();
  for (const s of sources) if (s.url && !seen.has(s.url)) seen.set(s.url, s);
  return [...seen.values()].slice(0, 12);
}

/* ---------- API Responses ---------- */

type Part = Record<string, unknown>;

function responsesInput(messages: ChatMessage[], webSearch?: boolean) {
  return messages.map((m) => {
    const text = m.role === 'system' && webSearch ? `${m.content}\n\n${WEB_HINT}` : m.content;
    if (m.role !== 'user' || !m.attachments?.length) return { role: m.role, content: text };
    const parts: Part[] = [{ type: 'input_text', text }];
    for (const a of m.attachments) {
      if (a.kind === 'image') parts.push({ type: 'input_image', image_url: a.dataUrl });
      else if (a.kind === 'pdf') parts.push({ type: 'input_file', filename: a.name, file_data: a.dataUrl });
      else parts.push({ type: 'input_text', text: attachmentText(a) });
    }
    return { role: 'user', content: parts };
  });
}

interface ResponsesOutput {
  type: string;
  content?: { type: string; text?: string; annotations?: { type: string; url?: string; title?: string }[] }[];
  action?: { sources?: { url?: string; title?: string }[] };
}

function responsesText(output: ResponsesOutput[]): string {
  return output
    .filter((o) => o.type === 'message')
    .flatMap((o) => o.content ?? [])
    .map((c) => c.text ?? '')
    .join('');
}

function responsesSources(output: ResponsesOutput[]): WebSource[] {
  const out: WebSource[] = [];
  for (const o of output) {
    for (const c of o.content ?? []) for (const a of c.annotations ?? []) if (a.type === 'url_citation' && a.url) out.push({ url: a.url, title: a.title });
    for (const s of o.action?.sources ?? []) if (s.url) out.push({ url: s.url, title: s.title });
  }
  return dedupe(out);
}

/* ---------- API Chat Completions ---------- */

function chatMessages(messages: ChatMessage[], webSearch?: boolean) {
  return messages.map((m) => {
    const text = m.role === 'system' && webSearch ? `${m.content}\n\n${WEB_HINT}` : m.content;
    if (m.role !== 'user' || !m.attachments?.length) return { role: m.role, content: text };
    const parts: Part[] = [{ type: 'text', text }];
    for (const a of m.attachments) {
      if (a.kind === 'image') parts.push({ type: 'image_url', image_url: { url: a.dataUrl } });
      else if (a.kind === 'pdf') parts.push({ type: 'file', file: { filename: a.name, file_data: a.dataUrl } });
      else parts.push({ type: 'text', text: attachmentText(a) });
    }
    return { role: 'user', content: parts };
  });
}

interface ChatCitation {
  url?: string;
  title?: string;
}
function chatSources(message: { annotations?: { url_citation?: ChatCitation }[]; provider_specific_fields?: { citations?: ChatCitation[][] } }): WebSource[] {
  const out: WebSource[] = [];
  for (const a of message?.annotations ?? []) if (a.url_citation?.url) out.push({ url: a.url_citation.url, title: a.url_citation.title });
  for (const group of message?.provider_specific_fields?.citations ?? []) for (const c of group ?? []) if (c?.url) out.push({ url: c.url, title: c.title });
  return dedupe(out);
}

/** Texte d'un fichier non transmis tel quel (Word, Excel, texte…), délimité pour le modèle. */
export function attachmentText(a: Attachment): string {
  return `<fichier nom="${a.name}">\n${a.text ?? ''}\n</fichier>`;
}

/**
 * Client d'un proxy LiteLLM.
 * - API Responses par défaut (recherche web, fichiers, sorties structurées pour tous les modèles),
 *   repli automatique sur Chat Completions si le proxy ne la propose pas.
 * - chat : réponse complète ; stream : au fil de l'eau ; structured : JSON validé par zod.
 */
export class LLMClient {
  private static fallback = new Map<string, Api>();
  /** Modèles qui refusent le résumé de réflexion (paramètre reasoning) */
  private static noReasoning = new Set<string>();
  /** Modèles qui refusent le paramètre thinking (réflexion des modèles Claude) */
  private static noThinking = new Set<string>();

  constructor(private readonly settings: LLMSettings) {}

  get model() {
    return this.settings.model;
  }

  private get api(): Api {
    const chosen = this.settings.api ?? 'auto';
    if (chosen !== 'auto') return chosen;
    return LLMClient.fallback.get(this.settings.endpoint) ?? 'responses';
  }

  private headers() {
    return { Authorization: `Bearer ${this.settings.apiKey}`, 'Content-Type': 'application/json' };
  }

  static async listModels(endpoint: string, apiKey: string): Promise<LLMModel[]> {
    const t = performance.now();
    try {
      const res = await fetch(`${toApiBase(endpoint)}/models`, { headers: { Authorization: `Bearer ${apiKey}` } });
      if (!res.ok) throw await readError(res);
      const data = await res.json();
      const models: LLMModel[] = (data?.data ?? []).filter((m: LLMModel) => m.mode !== 'embedding');
      log({ at: new Date().toISOString(), kind: 'models', ms: Math.round(performance.now() - t), ok: true, response: models.map((m) => m.id) });
      return models.sort((a, b) => a.id.localeCompare(b.id));
    } catch (e) {
      const msg = e instanceof Error ? e.message : String(e);
      log({ at: new Date().toISOString(), kind: 'models', ms: Math.round(performance.now() - t), ok: false, error: msg });
      throw new LLMError(`Impossible de récupérer les modèles : ${msg}`);
    }
  }

  private body(api: Api, messages: ChatMessage[], opts: CallOptions, extra: { stream?: boolean; schema?: { name: string; schema: Record<string, unknown> }; turns?: ToolTurn[] } = {}) {
    const fnTools = opts.tools?.length && opts.onToolCall ? opts.tools : [];
    const turns = extra.turns ?? [];
    const body: Record<string, unknown> = { model: this.settings.model };
    if (api === 'responses') {
      const input: unknown[] = responsesInput(messages, opts.webSearch);
      for (const t of turns) {
        if (t.text) input.push({ role: 'assistant', content: t.text });
        for (const c of t.calls) input.push({ type: 'function_call', call_id: c.id, name: c.name, arguments: c.raw || '{}' });
        for (const c of t.calls) input.push({ type: 'function_call_output', call_id: c.id, output: c.output });
      }
      body.input = input;
      const tools: Record<string, unknown>[] = [];
      if (opts.webSearch) {
        tools.push({ type: 'web_search' });
        body.include = ['web_search_call.action.sources'];
      }
      // Connecteurs : outils appelés par le volet via le serveur InexIA
      for (const t of fnTools) tools.push({ type: 'function', name: t.name, description: t.description ?? '', parameters: toolParams(t.parameters) });
      if (tools.length) body.tools = tools;
      if (extra.schema) body.text = { format: { type: 'json_schema', name: extra.schema.name, strict: true, schema: extra.schema.schema } };
      if (opts.maxTokens !== undefined) body.max_output_tokens = opts.maxTokens;
    } else {
      const msgs: unknown[] = chatMessages(messages, opts.webSearch);
      for (const t of turns) {
        msgs.push({ role: 'assistant', content: t.text || null, tool_calls: t.calls.map((c) => ({ id: c.id, type: 'function', function: { name: c.name, arguments: c.raw || '{}' } })) });
        for (const c of t.calls) msgs.push({ role: 'tool', tool_call_id: c.id, content: c.output });
      }
      body.messages = msgs;
      if (fnTools.length) body.tools = fnTools.map((t) => ({ type: 'function', function: { name: t.name, description: t.description ?? '', parameters: toolParams(t.parameters) } }));
      if (opts.webSearch) body.web_search_options = {};
      if (extra.schema) body.response_format = { type: 'json_schema', json_schema: { name: extra.schema.name, strict: true, schema: extra.schema.schema } };
      if (opts.maxTokens !== undefined) body.max_tokens = opts.maxTokens;
    }
    // Avancement suivi : résumé de la réflexion demandé. `thinking` pour les modèles Claude (via
    // LiteLLM, les deux API) ; `reasoning.summary` pour les modèles OpenAI (Responses). Chacun est
    // retiré et mémorisé si le modèle le refuse.
    if (extra.stream && opts.onProgress) {
      if (!LLMClient.noThinking.has(this.settings.model)) body.thinking = { type: 'adaptive', display: 'summarized' };
      if (api === 'responses' && !LLMClient.noReasoning.has(this.settings.model)) body.reasoning = { summary: 'auto' };
    }
    if (extra.stream) {
      body.stream = true;
      // Jetons consommés renvoyés en fin de flux (coût de la présentation)
      if (api === 'chat') body.stream_options = { include_usage: true };
    }
    if (opts.temperature !== undefined) body.temperature = opts.temperature;
    return body;
  }

  private async post(api: Api, body: Record<string, unknown>, signal?: AbortSignal): Promise<Response> {
    const res = await fetch(`${toApiBase(this.settings.endpoint)}/${api === 'responses' ? 'responses' : 'chat/completions'}`, {
      method: 'POST',
      headers: this.headers(),
      body: JSON.stringify(body),
      signal,
    });
    if (!res.ok) throw await readError(res);
    return res;
  }

  /**
   * Envoie une requête : sans température si le modèle la refuse ; sur l'autre API si le proxy
   * ne connaît pas celle-ci (mémorisé pour les appels suivants).
   */
  private async send(messages: ChatMessage[], opts: CallOptions, extra: Parameters<LLMClient['body']>[3] = {}): Promise<{ res: Response; api: Api; body: Record<string, unknown> }> {
    let api = this.api;
    let body = this.body(api, messages, opts, extra);
    for (let attempt = 0; ; attempt++) {
      try {
        return { res: await this.post(api, body, opts.signal), api, body };
      } catch (e) {
        if (attempt < 2 && isTemperatureError(e) && 'temperature' in body) {
          delete body.temperature;
          continue;
        }
        // Résumé de réflexion refusé (modèle sans raisonnement) : retiré, et plus demandé à ce modèle
        if (attempt < 4 && 'thinking' in body && e instanceof Error && /thinking/i.test(e.message)) {
          LLMClient.noThinking.add(this.settings.model);
          delete body.thinking;
          continue;
        }
        if (attempt < 4 && 'reasoning' in body && e instanceof Error && /reasoning|summary/i.test(e.message)) {
          LLMClient.noReasoning.add(this.settings.model);
          delete body.reasoning;
          continue;
        }
        if (attempt < 2 && isApiMissing(e) && (this.settings.api ?? 'auto') === 'auto') {
          api = api === 'responses' ? 'chat' : 'responses';
          LLMClient.fallback.set(this.settings.endpoint, api);
          body = this.body(api, messages, opts, extra);
          continue;
        }
        throw e;
      }
    }
  }

  /** Lit une réponse complète : texte, sources et appels d'outils demandés. */
  private static async read(api: Api, res: Response): Promise<{ text: string; sources: WebSource[]; data: unknown; calls: ToolCall[] }> {
    const data = await res.json();
    if (api === 'responses') {
      const output: (ResponsesOutput & { call_id?: string; name?: string; arguments?: string })[] = data?.output ?? [];
      const calls = output.filter((o) => o.type === 'function_call' && o.name).map((o, i) => ({ id: o.call_id || `call_${i}`, name: o.name!, raw: o.arguments ?? '', args: parseArgs(o.arguments ?? '') }));
      return { text: stripCiteTags(responsesText(output)), sources: responsesSources(output), data, calls };
    }
    const message = data?.choices?.[0]?.message;
    const calls: ToolCall[] = (message?.tool_calls ?? [])
      .filter((c: { function?: { name?: string } }) => c.function?.name)
      .map((c: { id?: string; function: { name: string; arguments?: string } }, i: number) => ({ id: c.id || `call_${i}`, name: c.function.name, raw: c.function.arguments ?? '', args: parseArgs(c.function.arguments ?? '') }));
    if (typeof message?.content !== 'string' && !calls.length) throw new LLMError('Réponse du LLM sans contenu');
    return { text: stripCiteTags(message?.content ?? ''), sources: chatSources(message), data, calls };
  }

  /** Réponse complète (non diffusée). */
  async chat(messages: ChatMessage[], opts: CallOptions = {}): Promise<string> {
    const t = performance.now();
    let api: Api | undefined;
    let body: unknown;
    try {
      const sent = await this.send(messages, opts);
      api = sent.api;
      body = sent.body;
      const { text, sources, data } = await LLMClient.read(sent.api, sent.res);
      recordUsage(this.settings, this.model, (data as { usage?: RawUsage })?.usage);
      if (!text) throw new LLMError('Réponse du LLM sans contenu');
      if (sources.length) opts.onSources?.(sources);
      log({ at: new Date().toISOString(), kind: 'chat', api, model: this.model, ms: Math.round(performance.now() - t), ok: true, request: body, response: data });
      return text;
    } catch (e) {
      log({ at: new Date().toISOString(), kind: 'chat', api, model: this.model, ms: Math.round(performance.now() - t), ok: false, request: body, error: String(e) });
      throw e;
    }
  }

  /**
   * Réponse diffusée au fil de l'eau ; renvoie le texte complet.
   * Avec des outils (opts.tools + opts.onToolCall) : quand le modèle demande des appels, ils sont
   * exécutés puis renvoyés au modèle, jusqu'à sa réponse finale (opts.maxToolRounds tours au plus).
   */
  async stream(messages: ChatMessage[], onDelta: (text: string) => void, opts: CallOptions = {}): Promise<string> {
    const t = performance.now();
    let raw = '';
    let emitted = '';
    let api: Api | undefined;
    let body: unknown;
    let sources: WebSource[] = [];
    const turns: ToolTurn[] = [];
    const maxRounds = opts.tools?.length && opts.onToolCall ? (opts.maxToolRounds ?? 12) : 0;
    // Réflexion du modèle (résumé), signalée au plus 4 fois par seconde
    let thinking = '';
    let at = 0;
    let timer: ReturnType<typeof setTimeout> | undefined;
    const progress = () => {
      if (!opts.onProgress || timer) return;
      timer = setTimeout(() => {
        timer = undefined;
        at = performance.now();
        opts.onProgress?.({ thinking, text: raw });
      }, Math.max(0, 250 - (performance.now() - at)));
    };
    const push = (final = false) => {
      const clean = final ? stripCiteTags(raw) : stableText(raw);
      if (clean.startsWith(emitted) && clean.length > emitted.length) {
        onDelta(clean.slice(emitted.length));
        emitted = clean;
      }
    };
    try {
      for (let round = 0; ; round++) {
        // Dernier tour : plus d'outils, le modèle doit conclure avec ce qu'il a
        const last = round >= maxRounds;
        const roundOpts = last ? { ...opts, tools: undefined } : opts;
        const sent = await this.send(messages, roundOpts, { stream: true, turns });
        api = sent.api;
        body = sent.body;
        if (!sent.res.body) throw new LLMError('Flux de réponse indisponible');
        // Séparation lisible entre le texte d'un tour et celui du suivant
        if (raw && !/\n\s*$/.test(raw)) raw += '\n\n';
        const before = raw.length;
        const calls = await this.readStream(api, sent.res.body, opts, {
          text: (d) => {
            raw += d;
            push();
          },
          sources: (s) => (sources = dedupe([...sources, ...s])),
          thinking: (d) => {
            thinking += d;
            progress();
          },
        });
        if (!calls.length || last || !opts.onToolCall) break;
        const done: ToolTurn['calls'] = [];
        for (const c of calls) {
          if (opts.signal?.aborted) throw new DOMException('Interrompu', 'AbortError');
          done.push({ ...c, output: await opts.onToolCall(c) });
        }
        turns.push({ text: raw.slice(before).trim(), calls: done });
      }
      push(true);
      if (timer) clearTimeout(timer);
      if (sources.length) opts.onSources?.(sources);
      log({ at: new Date().toISOString(), kind: 'stream', api, model: this.model, ms: Math.round(performance.now() - t), ok: true, request: body, response: emitted });
      return emitted;
    } catch (e) {
      if (timer) clearTimeout(timer);
      const aborted = e instanceof DOMException && e.name === 'AbortError';
      log({ at: new Date().toISOString(), kind: 'stream', api, model: this.model, ms: Math.round(performance.now() - t), ok: aborted, request: body, response: emitted, error: aborted ? 'interrompu' : String(e) });
      if (aborted) return emitted;
      throw e;
    }
  }

  /** Lit une réponse diffusée en signalant l'avancement (réflexion, texte) ; même résultat que read(). */
  private async readProgress(api: Api, res: Response, opts: CallOptions): Promise<Awaited<ReturnType<typeof LLMClient.read>>> {
    if (!res.body) throw new LLMError('Flux de réponse indisponible');
    let text = '';
    let thinking = '';
    let sources: WebSource[] = [];
    let at = 0;
    let timer: ReturnType<typeof setTimeout> | undefined;
    const flush = () => {
      timer = undefined;
      at = performance.now();
      opts.onProgress?.({ thinking, text });
    };
    const tick = () => {
      if (timer) return;
      const wait = Math.max(0, 250 - (performance.now() - at));
      timer = setTimeout(flush, wait);
    };
    try {
      const calls = await this.readStream(api, res.body, opts, {
        text: (d) => ((text += d), tick()),
        thinking: (d) => ((thinking += d), tick()),
        sources: (s) => (sources = dedupe([...sources, ...s])),
      });
      if (timer) clearTimeout(timer);
      flush();
      if (!text.trim() && !calls.length) throw new LLMError('Réponse du LLM sans contenu');
      return { text: stripCiteTags(text), sources, data: null, calls };
    } finally {
      if (timer) clearTimeout(timer);
    }
  }

  /** Lit un flux SSE : texte au fil de l'eau, sources, et appels d'outils demandés (renvoyés). */
  private async readStream(api: Api, stream: ReadableStream<Uint8Array>, opts: CallOptions, on: { text: (d: string) => void; sources: (s: WebSource[]) => void; thinking?: (d: string) => void }): Promise<ToolCall[]> {
    const reader = stream.getReader();
    const decoder = new TextDecoder();
    let buffer = '';
    const calls: ToolCall[] = [];
    // Chat Completions : appels reçus par morceaux, indexés
    const partial = new Map<number, { id: string; name: string; raw: string }>();
    for (;;) {
      const { done, value } = await reader.read();
      if (done) break;
      buffer += decoder.decode(value, { stream: true });
      const lines = buffer.split('\n');
      buffer = lines.pop() ?? '';
      for (const line of lines) {
        const l = line.trim();
        if (!l.startsWith('data:')) continue;
        const payload = l.slice(5).trim();
        if (payload === '[DONE]') continue;
        let ev: Record<string, unknown>;
        try {
          ev = JSON.parse(payload);
        } catch {
          continue; // ligne partielle ou commentaire SSE
        }
        if (api === 'responses') {
          const type = ev.type as string;
          if (type === 'response.output_text.delta' && typeof ev.delta === 'string') {
            on.text(ev.delta);
            opts.onStatus?.('writing');
          } else if ((type === 'response.reasoning_summary_text.delta' || type === 'response.reasoning_text.delta') && typeof ev.delta === 'string') on.thinking?.(ev.delta);
          else if (type === 'response.reasoning_summary_part.added') on.thinking?.('\n\n');
          else if (type?.startsWith('response.web_search_call')) opts.onStatus?.('searching');
          else if (type === 'response.completed') {
            const output = ((ev.response as { output?: ResponsesOutput[] })?.output ?? []) as (ResponsesOutput & { call_id?: string; name?: string; arguments?: string })[];
            on.sources(responsesSources(output));
            for (const o of output) if (o.type === 'function_call' && o.name) calls.push({ id: o.call_id || `call_${calls.length}`, name: o.name, raw: o.arguments ?? '', args: parseArgs(o.arguments ?? '') });
            recordUsage(this.settings, this.model, (ev.response as { usage?: RawUsage })?.usage);
          } else if (type === 'response.failed' || type === 'error') {
            const err = (ev.response as { error?: { message?: string } })?.error?.message ?? (ev as { message?: string }).message ?? 'Réponse interrompue par le modèle';
            throw new LLMError(err);
          }
        } else {
          const choice = (ev.choices as { delta?: { content?: string; tool_calls?: { index?: number; id?: string; function?: { name?: string; arguments?: string } }[]; annotations?: { url_citation?: ChatCitation }[]; provider_specific_fields?: { citations?: ChatCitation[][] } } }[])?.[0];
          const delta = choice?.delta as (typeof choice extends { delta?: infer D } ? D : never) & { reasoning_content?: string; reasoning?: string };
          if (typeof delta?.content === 'string' && delta.content) on.text(delta.content);
          // Réflexion transmise par le proxy (modèles qui en fournissent : Claude, Gemini, DeepSeek…)
          const thought = delta?.reasoning_content ?? delta?.reasoning;
          if (typeof thought === 'string' && thought) on.thinking?.(thought);
          for (const tc of delta?.tool_calls ?? []) {
            const i = tc.index ?? 0;
            const cur = partial.get(i) ?? { id: '', name: '', raw: '' };
            if (tc.id) cur.id = tc.id;
            if (tc.function?.name) cur.name += tc.function.name;
            if (tc.function?.arguments) cur.raw += tc.function.arguments;
            partial.set(i, cur);
          }
          if (delta) on.sources(chatSources(delta));
          if (ev.usage) recordUsage(this.settings, this.model, ev.usage as RawUsage);
        }
      }
    }
    for (const [i, c] of [...partial].sort((a, b) => a[0] - b[0])) if (c.name) calls.push({ id: c.id || `call_${i}`, name: c.name, raw: c.raw, args: parseArgs(c.raw) });
    return calls;
  }

  /**
   * Collecte des données de l'utilisateur avec les outils avant une réponse structurée : relevé du
   * modèle et résultats bruts des outils (texte vide si aucune donnée n'était nécessaire).
   */
  private async gather(messages: ChatMessage[], opts: CallOptions): Promise<string> {
    const outputs: string[] = [];
    const notes = await this.stream(
      [...messages, { role: 'user', content: GATHER_PROMPT }],
      () => undefined,
      {
        ...opts,
        webSearch: false,
        onToolCall: async (call) => {
          const out = await opts.onToolCall!(call);
          outputs.push(`[${call.name} ${call.raw || '{}'}]\n${out.slice(0, 8000)}`);
          return out;
        },
      }
    );
    if (!outputs.length) return '';
    return `Données de l'utilisateur rassemblées avec les outils, à utiliser telles quelles (n'invente rien au-delà) :\n${notes.trim()}\n\nRésultats des outils :\n${outputs.join('\n\n').slice(0, 30_000)}\n\nProduis maintenant la réponse demandée.`;
  }

  /**
   * Réponse JSON conforme à un schéma, validée par zod.
   * En cas de JSON invalide, une relance est faite avec le message d'erreur.
   */
  async structured<S extends z.ZodType>(
    messages: ChatMessage[],
    schema: S,
    name: string,
    opts: CallOptions & { retries?: number } = {}
  ): Promise<z.infer<S>> {
    // Outils : collecte préalable des données (réponse libre, comme en conversation), puis réponse
    // structurée sans outils avec ces données ; un format JSON strict pousse sinon le modèle à
    // conclure trop tôt
    if (opts.tools?.length && opts.onToolCall) {
      const gathered = await this.gather(messages, opts);
      messages = gathered ? [...messages, { role: 'user', content: gathered }] : messages;
      opts = { ...opts, tools: undefined, onToolCall: undefined };
    }
    const jsonSchema = z.toJSONSchema(schema) as Record<string, unknown>;
    delete jsonSchema.$schema;
    const retries = opts.retries ?? 1;
    let convo = messages.slice();
    const allSources: WebSource[] = [];
    // Outils (connecteurs) : le modèle peut consulter des données avant de répondre
    const maxRounds = opts.tools?.length && opts.onToolCall ? (opts.maxToolRounds ?? 6) : 0;
    let turns: ToolTurn[] = [];
    let rounds = 0;

    for (let attempt = 0; ; attempt++) {
      const t = performance.now();
      let raw = '';
      let api: Api | undefined;
      let body: unknown;
      try {
        let read: Awaited<ReturnType<typeof LLMClient.read>>;
        for (;;) {
          const roundOpts = rounds >= maxRounds ? { ...opts, tools: undefined } : opts;
          const streamed = !!opts.onProgress;
          const sent = await this.send(convo, roundOpts, { schema: { name, schema: jsonSchema }, turns, stream: streamed });
          api = sent.api;
          body = sent.body;
          if (streamed) read = await this.readProgress(sent.api, sent.res, opts);
          else {
            read = await LLMClient.read(sent.api, sent.res);
            recordUsage(this.settings, this.model, (read.data as { usage?: RawUsage })?.usage);
          }
          allSources.push(...read.sources);
          if (!read.calls.length || rounds >= maxRounds || !opts.onToolCall) break;
          const done: ToolTurn['calls'] = [];
          for (const c of read.calls) {
            if (opts.signal?.aborted) throw new DOMException('Interrompu', 'AbortError');
            done.push({ ...c, output: await opts.onToolCall(c) });
          }
          turns = [...turns, { text: read.text.trim(), calls: done }];
          rounds++;
        }
        raw = read.text;
        const parsed = schema.parse(JSON.parse(extractJson(raw)));
        if (allSources.length) opts.onSources?.(dedupe(allSources));
        log({ at: new Date().toISOString(), kind: 'structured', api, model: this.model, ms: Math.round(performance.now() - t), ok: true, request: body, response: parsed });
        return parsed;
      } catch (e) {
        const msg = e instanceof z.ZodError ? z.prettifyError(e) : e instanceof Error ? e.message : String(e);
        log({ at: new Date().toISOString(), kind: 'structured', api, model: this.model, ms: Math.round(performance.now() - t), ok: false, request: body, response: raw, error: msg });
        if (e instanceof DOMException && e.name === 'AbortError') throw e;
        const recoverable = raw && (e instanceof z.ZodError || e instanceof SyntaxError);
        if (!recoverable || attempt >= retries) {
          throw new LLMError(`Réponse structurée invalide : ${msg}`);
        }
        // Relance sans les tours d'outils : leurs résultats sont repris en texte
        const consulted = turns.flatMap((tt) => tt.calls.map((c) => `[${c.name} ${c.raw || '{}'}]\n${c.output}`)).join('\n\n');
        turns = [];
        convo = [
          ...messages,
          ...(consulted ? [{ role: 'user' as const, content: `Données consultées avec les outils :\n${consulted}` }] : []),
          { role: 'assistant', content: raw },
          { role: 'user', content: `Ta réponse ne respecte pas le schéma demandé :\n${msg}\nRenvoie uniquement le JSON corrigé.` },
        ];
      }
    }
  }
}

const GATHER_PROMPT =
  "Étape préalable, avant de produire la réponse demandée : rassemble avec les outils disponibles les données de l'utilisateur dont elle a besoin. Procède méthodiquement (dossier, exercice ou période, puis les données elles-mêmes) ; si un outil est refusé ou vide, essaie les autres outils qui donnent la même information. Si aucune donnée n'est nécessaire, réponds seulement « Aucune donnée nécessaire. » Sinon, termine par un relevé des données obtenues (chiffres exacts, périodes, unités) et de ce qui manque. Ne produis pas encore la réponse finale.";

/** Isole l'objet ou le tableau JSON d'une réponse (au cas où le modèle ajoute du texte ou des ```). */
function extractJson(raw: string): string {
  const s = raw.trim().replace(/^```(?:json)?\s*/i, '').replace(/```$/, '').trim();
  if (s.startsWith('{') || s.startsWith('[')) return s;
  const start = s.search(/[[{]/);
  return start >= 0 ? s.slice(start) : s;
}
