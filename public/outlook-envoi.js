/*
 * Contrôle à l'envoi (Outlook, événement OnMessageSend), selon les réglages du volet : oublis (au choix),
 * texte d'InexIA à relire (activé par défaut). Tout se passe dans Outlook : ni IA, ni appel au serveur. En cas de doute ou d'erreur, le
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
  if (todo) out.push(todo.length > 1 ? 'il reste ' + todo.length + ' passages « [à compléter] »' : 'il reste un passage « ' + todo[0].slice(0, 80) + ' »');
  if (!files && INEXIA_FILE.test(own)) out.push("vous annoncez une pièce jointe, mais aucun fichier n'est joint");
  return out;
}

/** Empreintes : mêmes règles que src/outlook/written.ts (vérifié par un test). */
function inexiaHash(s) {
  var a = 0xdeadbeef;
  var b = 0x41c6ce57;
  for (var i = 0; i < s.length; i++) {
    var c = s.charCodeAt(i);
    a = Math.imul(a ^ c, 2654435761);
    b = Math.imul(b ^ c, 1597334677);
  }
  return ((a ^ (b >>> 15)) >>> 0).toString(36) + ((b ^ (a >>> 13)) >>> 0).toString(36);
}
function inexiaSentences(text) {
  return text
    .split(/[!?;\r\n]+|[.:](?=\s|$)/)
    .map(function (s) {
      var bare = s.toLowerCase().replace(/[^0-9a-zà-öø-ÿœ]/g, '');
      return { text: s, print: bare.length >= 15 ? inexiaHash(bare) : '' };
    })
    .filter(function (s) {
      return s.print;
    });
}

/** Montants, dates, heures, références */
var INEXIA_FACT = /\d[\d\s.,]*(?:€|k€|M€|euros?\b|%)|\b\d{1,2}(?:er)?\s(?:janvier|février|mars|avril|mai|juin|juillet|août|septembre|octobre|novembre|décembre)(?:\s\d{4})?|\b\d{1,2}\/\d{1,2}(?:\/\d{2,4})?\b|\b\d{1,2}\s?h(?:\s?\d{2})?\b|\b[A-Z]{1,5}[-\s]?\d{3,}\b/g;

/** Rappel si un texte d'InexIA est resté presque intact (4 phrases sur 5) et qu'il y a de quoi se tromper. */
function inexiaWritten(text, addresses, written) {
  var sentences = inexiaSentences(inexiaOwnText(text));
  var today = Math.floor(Date.now() / 86400000);
  var kept = {};
  (written.texts || []).forEach(function (t) {
    if (today - t.day > 14 || !t.prints.length) return;
    var here = t.prints.filter(function (p) {
      return sentences.some(function (s) {
        return s.print === p;
      });
    });
    if (here.length / t.prints.length < 0.8) return;
    here.forEach(function (p) {
      kept[p] = true;
    });
  });
  var facts = [];
  var any = false;
  sentences.forEach(function (s) {
    if (!kept[s.print]) return;
    any = true;
    (s.text.match(INEXIA_FACT) || []).forEach(function (f) {
      f = f.replace(/\s+/g, ' ').trim();
      if (facts.indexOf(f) < 0) facts.push(f);
    });
  });
  if (!any) return null;
  var outside = [];
  addresses.forEach(function (a) {
    var d = String(a || '').toLowerCase().split('@')[1];
    var internal = (written.domains || []).some(function (x) {
      return d === x || (d && d.slice(-x.length - 1) === '.' + x);
    });
    // Domaines internes inconnus : pas de conclusion
    if (d && !internal && (written.domains || []).length && outside.indexOf(d) < 0) outside.push(d);
  });
  if (!facts.length && !outside.length) return null;
  function some(l, n) {
    return l.slice(0, n).map(function (x) {
      return x.slice(0, 40);
    }).concat(l.length > n ? ['…'] : []);
  }
  return { facts: some(facts, 4), outside: some(outside, 2) };
}

/** Message de l'alerte : texte simple partout ; mis en forme, avec un bouton vers les réglages, si Outlook le permet (Mailbox 1.15). */
function inexiaAlert(problems, reread) {
  var plain = problems.slice();
  var rich = [];
  function bold(x) {
    return '**' + x.replace(/([\\*_[\]])/g, '\\$1') + '**';
  }
  function bullet(x) {
    return '- ' + x + '\r';
  }
  if (reread) {
    plain.push('ce texte a été rédigé par InexIA et presque pas modifié : relisez-le' + (reread.facts.length ? ' (à vérifier : ' + reread.facts.join(', ') + ')' : '') + (reread.outside.length ? '. Destinataire externe : ' + reread.outside.join(', ') : ''));
    rich.push('**Relisez ce mail avant de l\'envoyer**\n\nInexIA l\'a rédigé et son texte n\'a presque pas changé.\n\n' + (reread.facts.length ? bullet('À vérifier : ' + reread.facts.map(bold).join(', ')) : '') + (reread.outside.length ? bullet('Destinataire externe : ' + reread.outside.map(bold).join(', ')) : ''));
  }
  if (problems.length)
    rich.push('**Oubli possible**\n\n' + problems.map(function (p) {
      return bullet(p.charAt(0).toUpperCase() + p.slice(1).replace(/([\\*_[\]])/g, '\\$1'));
    }).join(''));
  var alert = { allowEvent: false, errorMessage: ('InexIA : ' + plain.join(' ; ')).slice(0, 380) + '.' + INEXIA_WHERE };
  var text = rich.join('\n\n');
  var able = false;
  try {
    able = Office.context.requirements.isSetSupported('Mailbox', '1.15');
  } catch (e) {
    /* version inconnue : texte simple */
  }
  if (able && text.length <= 500) {
    alert.errorMessageMarkdown = text;
    // Identifiant du bouton de rédaction dans manifest-outlook.xml ; le volet lit la donnée (mailbox.ts)
    alert.commandId = 'inexia.compose.open';
    alert.cancelLabel = 'Régler ce contrôle';
    alert.contextData = JSON.stringify({ inexia: 'reglages-envoi' });
  }
  return alert;
}

var INEXIA_WHERE = ' Pour régler ou désactiver ce contrôle : volet InexIA > Réglages > Contrôle à l\'envoi.';

function onMessageSendHandler(event) {
  var over = false;
  function end(result) {
    if (over) return;
    over = true;
    event.completed(result);
  }
  function send() {
    end({ allowEvent: true });
  }
  /** Une erreur ne bloque jamais l'envoi. */
  function safe(f) {
    return function (r) {
      try {
        f(r);
      } catch (e) {
        send();
      }
    };
  }
  // Outlook ne répond pas à une lecture : le mail part, sans faire attendre
  if (typeof setTimeout === 'function') setTimeout(send, 5000);
  safe(function () {
    var stored = Office.context.roamingSettings;
    var prefs = stored.get('inexia.prefs') || {};
    var written = prefs.checkWritten === false ? null : stored.get('inexia.written');
    if (!prefs.checkOnSend && !written) return send();
    var item = Office.context.mailbox.item;

    function finish(text, files, addresses) {
      var found = prefs.checkOnSend ? inexiaProblems(text, files) : [];
      var reread = written ? inexiaWritten(text, addresses, written) : null;
      if (!found.length && !reread) return send();
      end(inexiaAlert(found, reread));
    }
    function recipients(fields, all, then) {
      if (!fields.length) return then(all);
      var field = item[fields[0]];
      if (!field || !field.getAsync) return recipients(fields.slice(1), all, then);
      field.getAsync(
        safe(function (r) {
          var more = r.status === 'succeeded' ? r.value : [];
          recipients(fields.slice(1), all.concat(more.map(function (p) { return p.emailAddress; })), then);
        })
      );
    }
    item.body.getAsync(
      'text',
      safe(function (body) {
        if (body.status !== 'succeeded') return send();
        item.getAttachmentsAsync(
          safe(function (r) {
            if (r.status !== 'succeeded') return send();
            var files = r.value.filter(function (f) {
              return !f.isInline;
            }).length;
            recipients(written ? ['to', 'cc', 'bcc'] : [], [], function (addresses) {
              finish(body.value || '', files, addresses);
            });
          })
        );
      })
    );
  })();
}

if (typeof Office !== 'undefined' && Office.actions) Office.actions.associate('onMessageSendHandler', onMessageSendHandler);
