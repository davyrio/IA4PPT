import type { SkillContent, SkillDef } from './types';

/**
 * Connecteurs et recherche web pendant un Skill. Le Skill peut les activer, les couper ou laisser le
 * choix à l'utilisateur. Rien n'est écrit dans ses réglages : l'état appliqué est recalculé à partir
 * d'eux et du Skill, ils se retrouvent donc tels quels dès que le Skill n'est plus utilisé.
 */

/** Tous les connecteurs que le Skill n'active pas, présents ou à venir. */
export const ALL_OTHERS = '*';

export const WEB_NAME = 'la recherche web';

export interface Services {
  webSearch: boolean;
  connectorsOff: string[];
}

type Rules = Pick<SkillContent, 'web' | 'connectors' | 'connectorsOff' | 'inputs'>;
type Listed = { id: string; name: string; connected: boolean };

/** Connecteurs que le Skill active : ceux qu'il cite, et ceux dont il attend une donnée. */
export const wantedConnectors = (s: Rules): string[] => [...new Set([...s.connectors, ...s.inputs.filter((i) => i.kind === 'connector' && i.connector).map((i) => i.connector)])];

/** Choix du Skill pour un connecteur : activé, coupé, ou laissé à l'utilisateur. */
export function connectorRule(s: Rules | undefined, id: string): 'on' | 'off' | 'user' {
  if (!s) return 'user';
  if (wantedConnectors(s).includes(id)) return 'on';
  return s.connectorsOff.includes(id) || s.connectorsOff.includes(ALL_OTHERS) ? 'off' : 'user';
}

/** Réglages appliqués pendant le Skill ; ceux de l'utilisateur ne sont pas modifiés. */
export function withSkill<T extends Services>(user: T, s: Rules | undefined, connectors: Pick<Listed, 'id'>[] | null | undefined): T {
  if (!s) return user;
  const ids = [...new Set([...user.connectorsOff, ...(connectors ?? []).map((c) => c.id)])];
  return {
    ...user,
    webSearch: s.web === 'user' ? user.webSearch : s.web === 'on',
    connectorsOff: ids.filter((id) => {
      const rule = connectorRule(s, id);
      return rule === 'user' ? user.connectorsOff.includes(id) : rule === 'off';
    }),
  };
}

/** Ce que le Skill change pour cet utilisateur (rien si ses réglages conviennent déjà). */
export function serviceChanges(user: Services, s: Rules | undefined, connectors: Listed[] | null | undefined): { on: string[]; off: string[] } {
  const now = withSkill(user, s, connectors);
  const on: string[] = [];
  const off: string[] = [];
  for (const c of connectors ?? []) {
    const was = !user.connectorsOff.includes(c.id);
    const is = !now.connectorsOff.includes(c.id);
    // Non connecté et coupé : rien ne change pour l'utilisateur
    if (was !== is && (is || c.connected)) (is ? on : off).push(c.name);
  }
  if (now.webSearch !== user.webSearch) (now.webSearch ? on : off).push(WEB_NAME);
  return { on, off };
}

/** Service demandé par le Skill et inutilisable : pas ouvert à l'utilisateur, ou sans connexion. */
export interface ServiceGap {
  id: string;
  name: string;
  state: 'absent' | 'login';
}

export function serviceGaps(s: SkillDef | undefined, connectors: Listed[] | null | undefined): ServiceGap[] {
  // Liste non lue (serveur injoignable) : on ne conclut pas à une absence de droit
  if (!s || !connectors) return [];
  return wantedConnectors(s).flatMap((id): ServiceGap[] => {
    const c = connectors.find((x) => x.id === id);
    if (!c) return [{ id, name: s.links?.connectors.find((x) => x.id === id)?.name ?? id, state: 'absent' }];
    return c.connected ? [] : [{ id, name: c.name, state: 'login' }];
  });
}
