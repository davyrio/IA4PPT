import { readModels, readSecrets } from './store.ts';

/**
 * Assistant de création de Skills : conversation de l'administrateur relayée au modèle par défaut
 * avec la clé de l'application. Ni les messages ni les exemples ne sont enregistrés ou journalisés.
 */
export class AssistError extends Error {}

const TIMEOUT = 240_000;

/** Réponse par appel d'outil : le format est tenu par l'API, guillemets des formules compris. */
const TOOL = {
  type: 'function',
  function: {
    name: 'repondre',
    description: "Réponse à l'administrateur, avec les changements à apporter au Skill. À appeler à chaque tour, une seule fois.",
    parameters: {
      type: 'object',
      required: ['reply'],
      properties: {
        reply: { type: 'string', description: "Message à l'administrateur" },
        names: { type: 'array', items: { type: 'string' }, description: 'Noms de sociétés et de personnes vus dans les exemples' },
        trial: { type: 'array', items: { type: 'object', properties: { information: { type: 'string' }, valeur: { type: 'string' } } }, description: "Valeurs, dans l'exemple, des informations demandées par DONNEE" },
        changes: {
          type: 'object',
          description: 'Seulement les champs modifiés',
          properties: {
            mode: { type: 'string', enum: ['fixed', 'free'] },
            context: { type: 'string', enum: ['any', 'mail', 'draft', 'event'], description: 'Skill Outlook seulement' },
            output: { type: 'string', enum: ['answer', 'draft', 'invitation'], description: 'Skill Outlook seulement' },
            name: { type: 'string' },
            description: { type: 'string' },
            instructions: { type: 'string' },
            inputs: { type: 'array', items: { type: 'object', properties: { id: { type: 'string' }, label: { type: 'string' }, kind: { type: 'string', enum: ['file', 'text', 'connector', 'skill'] }, accept: { type: 'string' }, hint: { type: 'string' }, connector: { type: 'string' }, skill: { type: 'string' }, check: { type: 'string' }, missing: { type: 'string', enum: ['ask', 'skip', 'stop'] } } } },
            connectors: { type: 'array', items: { type: 'string' } },
            connectorsOff: { type: 'array', items: { type: 'string' } },
            web: { type: 'string', enum: ['user', 'on', 'off'] },
            figures: { type: 'array', items: { type: 'object', properties: { id: { type: 'string' }, label: { type: 'string' }, formula: { type: 'string' }, format: { type: 'string' } } } },
            removeFigures: { type: 'array', items: { type: 'string' } },
            outline: {
              type: 'object',
              properties: {
                title: { type: 'string' },
                subtitle: { type: 'string' },
                agenda: { type: 'boolean' },
                closing: { type: 'boolean' },
                extra: { type: 'boolean' },
                sections: {
                  type: 'array',
                  items: {
                    type: 'object',
                    properties: {
                      id: { type: 'string' },
                      title: { type: 'string' },
                      divider: { type: 'boolean' },
                      slides: {
                        type: 'array',
                        items: {
                          type: 'object',
                          properties: { id: { type: 'string' }, title: { type: 'string' }, message: { type: 'string' }, pattern: { type: 'string' }, content: { type: 'string' }, required: { type: 'boolean' }, condition: { type: 'string' }, data: { type: 'string' } },
                        },
                      },
                    },
                  },
                },
              },
            },
          },
        },
      },
    },
  },
};

export async function assistReply(messages: unknown): Promise<{ text: string; model: string }> {
  const list = (Array.isArray(messages) ? messages : []).filter((m): m is { role: string; content: unknown } => !!m && ['system', 'user', 'assistant'].includes((m as { role?: string }).role ?? ''));
  if (!list.some((m) => m.role === 'user')) throw new AssistError('Message vide.');
  const { endpoint, appKey } = readSecrets().litellm ?? {};
  if (!endpoint || !appKey) throw new AssistError("Renseignez d'abord la clé LiteLLM de l'application, page « Modèles IA ».");
  const m = readModels();
  const model = m.default || m.allowed[0]?.id;
  if (!model) throw new AssistError('Autorisez au moins un modèle, page « Modèles IA ».');
  // Format imposé selon ce que le modèle accepte : outil, JSON, sinon la seule consigne
  const tools = { tools: [TOOL], tool_choice: 'auto' };
  const object = { response_format: { type: 'json_object' } };
  const tries: object[] = /gpt|^o\d/i.test(model) ? [object, tools, {}] : [tools, object, {}];
  const signal = AbortSignal.timeout(TIMEOUT);
  let res: Response | undefined;
  let detail = '';
  for (const format of tries) {
    try {
      res = await fetch(`${endpoint.trim().replace(/\/+$/, '').replace(/\/v1$/, '')}/v1/chat/completions`, {
        method: 'POST',
        headers: { Authorization: `Bearer ${appKey}`, 'Content-Type': 'application/json' },
        body: JSON.stringify({ model, max_tokens: 24_000, messages: list.map(({ role, content }) => ({ role, content })), ...format }),
        signal,
      });
    } catch (e) {
      throw new AssistError(e instanceof Error && e.name === 'TimeoutError' ? "L'IA n'a pas répondu en 4 minutes. Demandez une partie à la fois." : 'LiteLLM injoignable.');
    }
    if (res.ok) break;
    detail = (await res.text()).slice(0, 200);
    if (res.status !== 400) break;
  }
  if (!res?.ok) throw new AssistError(`LiteLLM a répondu ${res?.status} : ${detail}`);
  const j = (await res.json()) as { choices?: { message?: { content?: string; tool_calls?: { function?: { arguments?: string } }[] }; finish_reason?: string }[] };
  const c = j.choices?.[0];
  if (c?.finish_reason === 'length') throw new AssistError('Réponse trop longue. Demandez une partie du Skill à la fois.');
  return { text: c?.message?.tool_calls?.[0]?.function?.arguments || c?.message?.content || '', model };
}
