import { z } from 'zod';
import { RawUsage, recordUsage } from './usage';
import { LLMSettings } from '../state/settings';
import { Attachment } from './attachments';
import { connectorTools } from '../connectors/registry';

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
}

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

  private body(api: Api, messages: ChatMessage[], opts: CallOptions, extra: { stream?: boolean; schema?: { name: string; schema: Record<string, unknown> } } = {}) {
    const body: Record<string, unknown> = { model: this.settings.model };
    if (api === 'responses') {
      body.input = responsesInput(messages, opts.webSearch);
      const tools: Record<string, unknown>[] = [];
      if (opts.webSearch) {
        tools.push({ type: 'web_search' });
        body.include = ['web_search_call.action.sources'];
      }
      // Connecteurs MCP : conversation seulement (pas les réponses structurées)
      if (!extra.schema) tools.push(...connectorTools(this.settings));
      if (tools.length) body.tools = tools;
      if (extra.schema) body.text = { format: { type: 'json_schema', name: extra.schema.name, strict: true, schema: extra.schema.schema } };
      if (opts.maxTokens !== undefined) body.max_output_tokens = opts.maxTokens;
    } else {
      body.messages = chatMessages(messages, opts.webSearch);
      if (opts.webSearch) body.web_search_options = {};
      if (extra.schema) body.response_format = { type: 'json_schema', json_schema: { name: extra.schema.name, strict: true, schema: extra.schema.schema } };
      if (opts.maxTokens !== undefined) body.max_tokens = opts.maxTokens;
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

  /** Lit une réponse complète : texte et sources. */
  private static async read(api: Api, res: Response): Promise<{ text: string; sources: WebSource[]; data: unknown }> {
    const data = await res.json();
    if (api === 'responses') {
      const output: ResponsesOutput[] = data?.output ?? [];
      return { text: stripCiteTags(responsesText(output)), sources: responsesSources(output), data };
    }
    const message = data?.choices?.[0]?.message;
    if (typeof message?.content !== 'string') throw new LLMError('Réponse du LLM sans contenu');
    return { text: stripCiteTags(message.content), sources: chatSources(message), data };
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

  /** Réponse diffusée au fil de l'eau ; renvoie le texte complet. */
  async stream(messages: ChatMessage[], onDelta: (text: string) => void, opts: CallOptions = {}): Promise<string> {
    const t = performance.now();
    let raw = '';
    let emitted = '';
    let api: Api | undefined;
    let body: unknown;
    let sources: WebSource[] = [];
    const push = (final = false) => {
      const clean = final ? stripCiteTags(raw) : stableText(raw);
      if (clean.startsWith(emitted) && clean.length > emitted.length) {
        onDelta(clean.slice(emitted.length));
        emitted = clean;
      }
    };
    try {
      const sent = await this.send(messages, opts, { stream: true });
      api = sent.api;
      body = sent.body;
      if (!sent.res.body) throw new LLMError('Flux de réponse indisponible');
      const reader = sent.res.body.getReader();
      const decoder = new TextDecoder();
      let buffer = '';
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
              raw += ev.delta;
              push();
              opts.onStatus?.('writing');
            } else if (type?.startsWith('response.web_search_call')) opts.onStatus?.('searching');
            else if (type === 'response.completed') {
              sources = responsesSources(((ev.response as { output?: ResponsesOutput[] })?.output ?? []) as ResponsesOutput[]);
              recordUsage(this.settings, this.model, (ev.response as { usage?: RawUsage })?.usage);
            }
            else if (type === 'response.failed' || type === 'error') {
              const err = (ev.response as { error?: { message?: string } })?.error?.message ?? (ev as { message?: string }).message ?? 'Réponse interrompue par le modèle';
              throw new LLMError(err);
            }
          } else {
            const choice = (ev.choices as { delta?: { content?: string; annotations?: { url_citation?: ChatCitation }[]; provider_specific_fields?: { citations?: ChatCitation[][] } } }[])?.[0];
            const delta = choice?.delta;
            if (typeof delta?.content === 'string' && delta.content) {
              raw += delta.content;
              push();
            }
            if (delta) sources = dedupe([...sources, ...chatSources(delta)]);
            if (ev.usage) recordUsage(this.settings, this.model, ev.usage as RawUsage);
          }
        }
      }
      push(true);
      if (sources.length) opts.onSources?.(sources);
      log({ at: new Date().toISOString(), kind: 'stream', api, model: this.model, ms: Math.round(performance.now() - t), ok: true, request: body, response: emitted });
      return emitted;
    } catch (e) {
      const aborted = e instanceof DOMException && e.name === 'AbortError';
      log({ at: new Date().toISOString(), kind: 'stream', api, model: this.model, ms: Math.round(performance.now() - t), ok: aborted, request: body, response: emitted, error: aborted ? 'interrompu' : String(e) });
      if (aborted) return emitted;
      throw e;
    }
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
    const jsonSchema = z.toJSONSchema(schema) as Record<string, unknown>;
    delete jsonSchema.$schema;
    const retries = opts.retries ?? 1;
    let convo = messages.slice();
    const allSources: WebSource[] = [];

    for (let attempt = 0; ; attempt++) {
      const t = performance.now();
      let raw = '';
      let api: Api | undefined;
      let body: unknown;
      try {
        const sent = await this.send(convo, opts, { schema: { name, schema: jsonSchema } });
        api = sent.api;
        body = sent.body;
        const read = await LLMClient.read(sent.api, sent.res);
        recordUsage(this.settings, this.model, (read.data as { usage?: RawUsage })?.usage);
        raw = read.text;
        allSources.push(...read.sources);
        const parsed = schema.parse(JSON.parse(extractJson(raw)));
        if (allSources.length) opts.onSources?.(dedupe(allSources));
        log({ at: new Date().toISOString(), kind: 'structured', api, model: this.model, ms: Math.round(performance.now() - t), ok: true, request: body, response: parsed });
        return parsed;
      } catch (e) {
        const msg = e instanceof z.ZodError ? z.prettifyError(e) : e instanceof Error ? e.message : String(e);
        log({ at: new Date().toISOString(), kind: 'structured', api, model: this.model, ms: Math.round(performance.now() - t), ok: false, request: body, response: raw, error: msg });
        const recoverable = raw && (e instanceof z.ZodError || e instanceof SyntaxError);
        if (!recoverable || attempt >= retries) {
          throw new LLMError(`Réponse structurée invalide : ${msg}`);
        }
        convo = [
          ...messages,
          { role: 'assistant', content: raw },
          { role: 'user', content: `Ta réponse ne respecte pas le schéma demandé :\n${msg}\nRenvoie uniquement le JSON corrigé.` },
        ];
      }
    }
  }
}

/** Isole l'objet ou le tableau JSON d'une réponse (au cas où le modèle ajoute du texte ou des ```). */
function extractJson(raw: string): string {
  const s = raw.trim().replace(/^```(?:json)?\s*/i, '').replace(/```$/, '').trim();
  if (s.startsWith('{') || s.startsWith('[')) return s;
  const start = s.search(/[[{]/);
  return start >= 0 ? s.slice(start) : s;
}
