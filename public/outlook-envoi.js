/*
 * Contrôle à l'envoi (Outlook, événement OnMessageSend), si l'utilisateur l'a activé dans les réglages
 * du volet. Tout se passe dans Outlook : ni IA, ni appel au serveur. En cas de doute ou d'erreur, le
 * mail part. Outlook classique exécute ce fichier seul, sans page ni module : JavaScript simple.
 */
var INEXIA_FILE = /(ci-joint|(?:en|la|les|une|des|cette|ces) pi[eè]ces? jointes?|\bPJ\b|en annexe|je (?:vous|te) joins|trouvere?z [^.\n]{0,60}(?:joint|annexe)|please find attached|is attached|are attached|see attached)/i;

/** Texte écrit par l'utilisateur, sans l'historique cité dessous. */
function inexiaOwnText(text) {
  var at = text.search(/^[ \t>]*(?:_{10,}|-{3,} ?(?:Message d'origine|Original Message)|(?:De|From)\s?:\s?.+\r?\n[ \t>]*(?:Envoyé|Sent|Date|À|To)\s?:)/im);
  return at >= 0 ? text.slice(0, at) : text;
}

function inexiaProblems(text, files) {
  var own = inexiaOwnText(text);
  var out = [];
  var todo = own.match(/\[à compléter[^\]]*\]/gi);
  if (todo) out.push(todo.length > 1 ? 'il reste ' + todo.length + ' passages « [à compléter] »' : 'il reste un passage « ' + todo[0] + ' »');
  if (!files && INEXIA_FILE.test(own)) out.push("vous annoncez une pièce jointe, mais aucun fichier n'est joint");
  return out;
}

function onMessageSendHandler(event) {
  function send() {
    event.completed({ allowEvent: true });
  }
  try {
    var prefs = Office.context.roamingSettings.get('inexia.prefs');
    if (!prefs || !prefs.checkOnSend) return send();
    var item = Office.context.mailbox.item;
    item.body.getAsync('text', function (body) {
      if (body.status !== 'succeeded') return send();
      item.getAttachmentsAsync(function (r) {
        if (r.status !== 'succeeded') return send();
        var files = r.value.filter(function (f) {
          return !f.isInline;
        }).length;
        var found = inexiaProblems(body.value || '', files);
        if (!found.length) return send();
        event.completed({ allowEvent: false, errorMessage: 'InexIA : ' + found.join(' ; ') + '. Voulez-vous envoyer quand même ?' });
      });
    });
  } catch (e) {
    send();
  }
}

if (typeof Office !== 'undefined' && Office.actions) Office.actions.associate('onMessageSendHandler', onMessageSendHandler);
