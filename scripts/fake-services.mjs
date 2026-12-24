/** Lance le faux Microsoft et le faux LiteLLM (voir fake-microsoft.mjs). */
import { scripted } from './fake-llm.mjs';
import { fakeMicrosoft } from './fake-microsoft.mjs';

const fake = fakeMicrosoft();
fake.state.reply = scripted();
// Demandes reçues, pour vérifier ce que le modèle voit : GET /essai/appels
console.log(`Faux Microsoft et LiteLLM : ${await fake.listen(Number(process.env.PORT) || 3999)}`);
