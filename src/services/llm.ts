import axios from 'axios';
import { LLMSettings } from './settings';

export interface Slide {
  title: string;
  content: string;
  imageUrl?: string;
  /** Identifiant de la diapositive PowerPoint créée pour ce contenu */
  slideId?: string;
}

export interface ApiLog {
  timestamp: string;
  request: any; // eslint-disable-line @typescript-eslint/no-explicit-any
  response?: any; // eslint-disable-line @typescript-eslint/no-explicit-any
  error?: any; // eslint-disable-line @typescript-eslint/no-explicit-any
}

export interface LLMModel {
  id: string;
  mode?: string;
}

/** Normalise l'URL saisie : retire le "/" final et ajoute "/v1" si absent. */
export function toApiBase(endpoint: string): string {
  const trimmed = endpoint.trim().replace(/\/+$/, '');
  return /\/v1$/.test(trimmed) ? trimmed : `${trimmed}/v1`;
}

function describeError(error: unknown): string {
  if (axios.isAxiosError(error)) {
    if (error.response) {
      const data = error.response.data as { error?: { message?: string } } | undefined;
      const detail = data?.error?.message ?? error.response.statusText;
      return `HTTP ${error.response.status} - ${detail}`;
    }
    return error.message || 'Endpoint injoignable';
  }
  return error instanceof Error ? error.message : String(error);
}

/** Client pour un proxy LiteLLM (API compatible OpenAI). */
export class LLMService {
  private logs: ApiLog[] = [];

  constructor(private settings: LLMSettings) {}

  getLogs(): ApiLog[] {
    return this.logs;
  }

  clearLogs(): void {
    this.logs = [];
  }

  private get headers() {
    return {
      Authorization: `Bearer ${this.settings.apiKey}`,
      'Content-Type': 'application/json',
    };
  }

  /** Liste les modèles de chat disponibles pour cette clé. */
  static async listModels(endpoint: string, apiKey: string): Promise<LLMModel[]> {
    try {
      const response = await axios.get(`${toApiBase(endpoint)}/models`, {
        headers: { Authorization: `Bearer ${apiKey}` },
        timeout: 15000,
      });
      const models: LLMModel[] = response.data?.data ?? [];
      return models
        .filter((m) => m.mode !== 'embedding')
        .sort((a, b) => a.id.localeCompare(b.id));
    } catch (error) {
      throw new Error(`Impossible de récupérer les modèles : ${describeError(error)}`);
    }
  }

  private async chat(messages: { role: string; content: string }[], temperature: number): Promise<string> {
    try {
      return await this.send(messages, temperature);
    } catch (error) {
      // Certains modèles (ex. Claude récents) n'acceptent pas de température personnalisée :
      // on retente sans ce paramètre.
      if (/temperature/i.test((error as Error).message)) {
        return this.send(messages);
      }
      throw error;
    }
  }

  private async send(messages: { role: string; content: string }[], temperature?: number): Promise<string> {
    const request: Record<string, unknown> = { model: this.settings.model, messages };
    if (temperature !== undefined) request.temperature = temperature;
    const log: ApiLog = { timestamp: new Date().toISOString(), request };

    try {
      const response = await axios.post(`${toApiBase(this.settings.endpoint)}/chat/completions`, request, {
        headers: this.headers,
        timeout: 180000,
      });
      log.response = response.data;
      this.logs.unshift(log);
      const content = response.data?.choices?.[0]?.message?.content;
      if (typeof content !== 'string') {
        throw new Error('Réponse du LLM sans contenu');
      }
      return content;
    } catch (error) {
      if (!log.response) {
        log.error = describeError(error);
        this.logs.unshift(log);
      }
      throw new Error(describeError(error));
    }
  }

  /** Envoie un message court au modèle choisi pour vérifier la connexion. */
  async testConnection(): Promise<{ reply: string; durationMs: number }> {
    const start = performance.now();
    const reply = await this.chat(
      [{ role: 'user', content: 'Réponds uniquement par le mot "OK".' }],
      0
    );
    return { reply: reply.trim(), durationMs: Math.round(performance.now() - start) };
  }

  async generatePresentation(prompt: string): Promise<Slide[]> {
    let content: string;
    try {
      content = await this.chat(
        [{
          role: 'user',
          content: `Crée une présentation powerpoint sur le sujet suivant :  [${prompt}]. Ta réponse contiendra un texte brut au Format JSON array contenant title and content, sans aucun autre caractère de mise forme. Ta réponse doit contenir au moins 3 slides et maximum 20 slides. La présentation doit débuter obligatoirement par une slide avec le titre de la présentation et un sous titre.`,
        }],
        0.7
      );
    } catch (error) {
      throw new Error(`Erreur lors de la génération de la présentation : ${(error as Error).message}`);
    }

    // Extraire le tableau JSON s'il est entouré de texte ou de balises ```
    const jsonMatch = content.match(/\[[\s\S]*\]/);
    if (jsonMatch) {
      content = jsonMatch[0];
    }

    try {
      return JSON.parse(content);
    } catch {
      // Second essai après nettoyage des caractères échappés
      const cleaned = content
        .replace(/\\"/g, '"')
        .replace(/\\n/g, ' ')
        .replace(/\\\\/g, '\\');
      try {
        return JSON.parse(cleaned);
      } catch (parseError) {
        console.error('JSON Parse Error:', parseError, content);
        throw new Error('Erreur lors du traitement de la réponse JSON');
      }
    }
  }

  async generateKeywordsForImage(slideContent: string): Promise<string> {
    try {
      const keywords = await this.chat(
        [{
          role: 'user',
          content: `Analyse le contenu suivant d'une diapositive PowerPoint et génère 3 mots-clés maximum pertinents en français qui pourraient être utilisés pour rechercher une image illustrant parfaitement ce contenu. Réponds uniquement avec les mots-clés séparés par des virgules, sans phrases ni explications supplémentaires.\n\nContenu de la diapositive:\n${slideContent}`,
        }],
        0.3
      );
      return keywords.trim();
    } catch (error) {
      throw new Error(`Erreur lors de la génération des mots-clés : ${(error as Error).message}`);
    }
  }
}
