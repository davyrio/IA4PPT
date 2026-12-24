import { currentApp } from '../apps/current';

export interface LLMSettings {
  endpoint: string;
  apiKey: string;
  model: string;
  /** Images libres de droits : clés Unsplash et Pexels (facultatives) */
  unsplashKey: string;
  pexelsKey: string;
  /** API du proxy : auto (Responses, repli sur Chat Completions), ou forcée */
  api: 'auto' | 'responses' | 'chat';
  /** Recherche web autorisée dans la conversation et la rédaction */
  webSearch: boolean;
  /** Créer les diapositives dès que le plan est rédigé, sans attendre la validation */
  directBuild: boolean;
  /** Plan et mises en forme appliqués sans demander l'accord */
  autoApply: boolean;
  /** Visuels de la trame graphique (frises, pyramide, SWOT…) à la place des mises en page composées */
  visuals: boolean;
  /** Connecteurs (réglés dans l'administration) que l'utilisateur a mis de côté pour ses conversations */
  connectorsOff: string[];
}

const STORAGE_KEY = 'llm_settings';
/** Réglages communs aux applications, sauf le modèle : PowerPoint garde le sien dans les réglages, les autres à part. */
const MODEL_KEY = currentApp === 'powerpoint' ? null : `inexia.${currentApp}.model`;

export const DEFAULT_SETTINGS: LLMSettings = {
  endpoint: 'https://litellm-preprod.inextenso.fr',
  apiKey: '',
  model: '',
  unsplashKey: '',
  pexelsKey: '',
  api: 'auto',
  webSearch: false,
  directBuild: false,
  autoApply: false,
  visuals: true,
  connectorsOff: [],
};

export function loadSettings(): LLMSettings {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (raw) {
      // « connectors » : anciens connecteurs réglés sur le poste, remplacés par ceux de l'administration
      const { connectors: _old, ...saved } = JSON.parse(raw);
      void _old;
      return { ...DEFAULT_SETTINGS, ...saved, ...(MODEL_KEY ? { model: localStorage.getItem(MODEL_KEY) || saved.model || '' } : {}) };
    }
  } catch {
    // réglages corrompus : on repart des valeurs par défaut
  }
  return { ...DEFAULT_SETTINGS };
}

export function saveSettings(settings: LLMSettings): void {
  if (!MODEL_KEY) return localStorage.setItem(STORAGE_KEY, JSON.stringify(settings));
  localStorage.setItem(MODEL_KEY, settings.model);
  let shared = settings.model;
  try {
    shared = JSON.parse(localStorage.getItem(STORAGE_KEY) ?? '{}').model || shared;
  } catch {
    // réglages corrompus : remplacés
  }
  localStorage.setItem(STORAGE_KEY, JSON.stringify({ ...settings, model: shared }));
}

export function isConfigured(settings: LLMSettings): boolean {
  return Boolean(settings.endpoint && settings.apiKey && settings.model);
}

export const hasImageKeys = (s: LLMSettings) => Boolean(s.unsplashKey?.trim() || s.pexelsKey?.trim());
