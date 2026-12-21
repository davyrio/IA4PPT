import { z } from 'zod';
import { LLMSettings } from '../state/settings';

export type Role = 'system' | 'user' | 'assistant';
export interface ChatMessage {
  role: Role;
  content: string;
}

export interface LLMModel {
  id: string;
  mode?: string;
}

export interface LLMCallLog {
  at: string;
  kind: 'chat' | 'stream' | 'structured' | 'models';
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
}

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

/**
 * Client d'un proxy LiteLLM (API compatible OpenAI).
 * - chat : réponse complète
 * - stream : réponse au fil de l'eau (SSE)
 * - structured : réponse JSON validée par un schéma zod, avec une relance en cas d'échec
 */
export class LLMClient {
  constructor(private readonly settings: LLMSettings) {}

  get model() {
    return this.settings.model;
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

  private body(messages: ChatMessage[], opts: CallOptions, extra: Record<string, unknown> = {}) {
    const body: Record<string, unknown> = { model: this.settings.model, messages, ...extra };
    if (opts.temperature !== undefined) body.temperature = opts.temperature;
    if (opts.maxTokens !== undefined) body.max_tokens = opts.maxTokens;
    return body;
  }

  private async post(body: Record<string, unknown>, signal?: AbortSignal): Promise<Response> {
    const res = await fetch(`${toApiBase(this.settings.endpoint)}/chat/completions`, {
      method: 'POST',
      headers: this.headers(),
      body: JSON.stringify(body),
      signal,
    });
    if (!res.ok) throw await readError(res);
    return res;
  }

  /** Réponse complète (non diffusée). */
  async chat(messages: ChatMessage[], opts: CallOptions = {}): Promise<string> {
    const t = performance.now();
    const body = this.body(messages, opts);
    try {
      let res: Response;
      try {
        res = await this.post(body, opts.signal);
      } catch (e) {
        if (!isTemperatureError(e)) throw e;
        delete body.temperature;
        res = await this.post(body, opts.signal);
      }
      const data = await res.json();
      const content = data?.choices?.[0]?.message?.content;
      if (typeof content !== 'string') throw new LLMError('Réponse du LLM sans contenu');
      log({ at: new Date().toISOString(), kind: 'chat', model: this.model, ms: Math.round(performance.now() - t), ok: true, request: body, response: data });
      return content;
    } catch (e) {
      log({ at: new Date().toISOString(), kind: 'chat', model: this.model, ms: Math.round(performance.now() - t), ok: false, request: body, error: String(e) });
      throw e;
    }
  }

  /** Réponse diffusée au fil de l'eau ; renvoie le texte complet. */
  async stream(messages: ChatMessage[], onDelta: (text: string) => void, opts: CallOptions = {}): Promise<string> {
    const t = performance.now();
    const body = this.body(messages, opts, { stream: true });
    let full = '';
    try {
      let res: Response;
      try {
        res = await this.post(body, opts.signal);
      } catch (e) {
        if (!isTemperatureError(e)) throw e;
        delete body.temperature;
        res = await this.post(body, opts.signal);
      }
      if (!res.body) throw new LLMError('Flux de réponse indisponible');
      const reader = res.body.getReader();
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
          try {
            const delta = JSON.parse(payload)?.choices?.[0]?.delta?.content;
            if (typeof delta === 'string' && delta) {
              full += delta;
              onDelta(delta);
            }
          } catch {
            /* ligne partielle ou commentaire SSE */
          }
        }
      }
      log({ at: new Date().toISOString(), kind: 'stream', model: this.model, ms: Math.round(performance.now() - t), ok: true, request: body, response: full });
      return full;
    } catch (e) {
      const aborted = e instanceof DOMException && e.name === 'AbortError';
      log({ at: new Date().toISOString(), kind: 'stream', model: this.model, ms: Math.round(performance.now() - t), ok: aborted, request: body, response: full, error: aborted ? 'interrompu' : String(e) });
      if (aborted) return full;
      throw e;
    }
  }

  /**
   * Réponse JSON conforme à un schéma (response_format json_schema), validée par zod.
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
    const responseFormat = { type: 'json_schema', json_schema: { name, strict: true, schema: jsonSchema } };
    const retries = opts.retries ?? 1;
    let convo = messages.slice();

    for (let attempt = 0; ; attempt++) {
      const t = performance.now();
      const body = this.body(convo, opts, { response_format: responseFormat });
      let raw = '';
      try {
        let res: Response;
        try {
          res = await this.post(body, opts.signal);
        } catch (e) {
          if (!isTemperatureError(e)) throw e;
          delete body.temperature;
          res = await this.post(body, opts.signal);
        }
        const data = await res.json();
        raw = data?.choices?.[0]?.message?.content ?? '';
        const parsed = schema.parse(JSON.parse(extractJson(raw)));
        log({ at: new Date().toISOString(), kind: 'structured', model: this.model, ms: Math.round(performance.now() - t), ok: true, request: body, response: parsed });
        return parsed;
      } catch (e) {
        const msg = e instanceof z.ZodError ? z.prettifyError(e) : e instanceof Error ? e.message : String(e);
        log({ at: new Date().toISOString(), kind: 'structured', model: this.model, ms: Math.round(performance.now() - t), ok: false, request: body, response: raw, error: msg });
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
