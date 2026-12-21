export interface LLMSettings {
  endpoint: string;
  apiKey: string;
  model: string;
  /** Images libres de droits : clés Unsplash et Pexels (facultatives) */
  unsplashKey: string;
  pexelsKey: string;
}

const STORAGE_KEY = 'llm_settings';

export const DEFAULT_SETTINGS: LLMSettings = {
  endpoint: 'https://litellm-preprod.inextenso.fr',
  apiKey: '',
  model: '',
  unsplashKey: '',
  pexelsKey: '',
};

export function loadSettings(): LLMSettings {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (raw) {
      return { ...DEFAULT_SETTINGS, ...JSON.parse(raw) };
    }
  } catch {
    // réglages corrompus : on repart des valeurs par défaut
  }
  return { ...DEFAULT_SETTINGS };
}

export function saveSettings(settings: LLMSettings): void {
  localStorage.setItem(STORAGE_KEY, JSON.stringify(settings));
}

export function isConfigured(settings: LLMSettings): boolean {
  return Boolean(settings.endpoint && settings.apiKey && settings.model);
}

export const hasImageKeys = (s: LLMSettings) => Boolean(s.unsplashKey?.trim() || s.pexelsKey?.trim());
