import { createContext, useContext } from 'react';
import type { Attachment } from '../llm/attachments';
import type { Budget } from '../llm/usage';
import type { LLMModel } from '../llm/client';
import type { Shared } from './useShared';
import type { ServerConfig } from './serverConfig';

/** Ce que l'interface commune (saisie, messages, Skills, connecteurs, réglages) attend d'une application. */
export interface Core
  extends Pick<
    Shared,
    'settings' | 'services' | 'recheckAccess' | 'configured' | 'skills' | 'refreshSkills' | 'skill' | 'pickSkill' | 'updateSettings' | 'conversation' | 'connectors' | 'refreshConnectors' | 'loginConnector' | 'logoutConnector' | 'toggleConnector'
  > {
  /** Réglages appliqués : ceux de l'utilisateur, sauf ce que le Skill impose le temps de son utilisation */
  live: Shared['settings'];
  /** Chaque application a ses écrans ; tous ont la conversation, les réglages et l'historique */
  setView: (v: 'chat' | 'settings' | 'history') => void;
  busy: boolean;
  send: (text: string, attachments?: Attachment[]) => Promise<void>;
  stop: () => void;
  retry: () => Promise<void>;
  newConversation: () => void;
  openConversation: (id: string) => void;
  serverConfig: ServerConfig | null | undefined;
  models: LLMModel[] | null;
  modelBlocker: string | null;
  budget: Budget | null | undefined;
}

export const CoreCtx = createContext<Core | null>(null);

export function useCore(): Core {
  const c = useContext(CoreCtx);
  if (!c) throw new Error("useCore hors d'une application InexIA");
  return c;
}
