/** Mails : HTML reçu → texte pour le modèle ; texte du modèle → HTML pour Outlook. */

const BLOCK = /^(P|DIV|TR|LI|H[1-6]|BLOCKQUOTE|UL|OL|TABLE|SECTION|ARTICLE|HEADER|FOOTER|PRE|HR)$/;
/** Caractères sans dessin : ils coupent les mots ou cachent un texte. */
const INVISIBLE = /\u034f|[\u00ad\u200b-\u200f\u202a-\u202e\u2060-\u2064\ufeff]/g;
const SKIP = /^(STYLE|SCRIPT|HEAD|TITLE|META|LINK|NOSCRIPT|TEMPLATE|IFRAME|OBJECT|SVG)$/i;

function hidden(e: HTMLElement): boolean {
  const s = (e.getAttribute('style') ?? '').toLowerCase().replace(/\s+/g, '');
  return (
    e.hasAttribute('hidden') ||
    /display:none|visibility:hidden|mso-hide:all|opacity:0(?:\.0+)?(?:;|$)|max-height:0(?:px)?(?:;|!|$)|(?:left|top|text-indent):-\d{3,}/.test(s) ||
    // Mises en page courantes : taille nulle ou couleur blanche redéfinie plus bas, donc visible
    (/font-size:(?:0|1)(?:px|pt|em|%)?(?:;|!|$)/.test(s) && !e.querySelector('[style*="font-size"]')) ||
    (/(?:^|;)color:(?:#fff(?:fff)?|white|rgb\(255,255,255\))(?:;|!|$)/.test(s) && !e.closest('[bgcolor],[style*="background"]') && !e.querySelector('[style*="color"]'))
  );
}

/**
 * Texte d'un mail. Le texte caché (invisible pour le lecteur) est retiré et rendu à part : il peut
 * servir à glisser des ordres à l'assistant. Rien n'est chargé : ni image, ni script.
 */
export function mailText(html: string): { text: string; hidden: string } {
  const doc = new DOMParser().parseFromString(html, 'text/html');
  let out = '';
  const secret: string[] = [];
  const walk = (n: Node) => {
    if (n.nodeType === Node.TEXT_NODE) {
      out += (n.textContent ?? '').replace(INVISIBLE, '').replace(/\s+/g, ' ');
      return;
    }
    if (n.nodeType !== Node.ELEMENT_NODE) return;
    const e = n as HTMLElement;
    if (SKIP.test(e.tagName)) return;
    if (hidden(e)) {
      const t = (e.textContent ?? '').replace(/\s+/g, ' ').trim();
      if (t.replace(INVISIBLE, '').replace(/\s/g, '').length > 3) secret.push(t);
      return;
    }
    if (e.tagName === 'BR') out += '\n';
    if (BLOCK.test(e.tagName) && !out.endsWith('\n')) out += '\n';
    if (e.tagName === 'LI') out += '- ';
    e.childNodes.forEach(walk);
    if (/^T[DH]$/.test(e.tagName)) out += ' | ';
    if (BLOCK.test(e.tagName)) out += '\n';
  };
  walk(doc.body);
  return { text: out.replace(/[ \t]+\n/g, '\n').replace(/\n[ \t]+/g, '\n').replace(/(?: \|)+\n/g, '\n').replace(/\n{3,}/g, '\n\n').trim(), hidden: secret.join(' / ').slice(0, 500) };
}

const escape = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const inline = (s: string) =>
  escape(s)
    .replace(/\[à compléter[^\]]*\]/gi, (m) => `<span style="background-color:#fff2a8">${m}</span>`)
    .replace(/\*\*(.+?)\*\*/g, '<b>$1</b>')
    .replace(/(^|[\s(])\*(?!\s)([^*]+?)\*(?=[\s).,;:!?]|$)/g, '$1<i>$2</i>');

/** Texte du brouillon (gras, listes, paragraphes) en HTML simple : aucune balise du modèle ne passe. */
export function draftHtml(text: string): string {
  const out: string[] = [];
  let list: 'ul' | 'ol' | '' = '';
  let para: string[] = [];
  const flush = () => {
    if (para.length) out.push(`<p>${para.map(inline).join('<br>')}</p>`);
    para = [];
  };
  const close = () => {
    if (list) out.push(`</${list}>`);
    list = '';
  };
  for (const raw of text.replace(/\r/g, '').split('\n')) {
    const line = raw.trim();
    const item = /^(?:[-*•]|(\d+)[.)])\s+(.*)$/.exec(line);
    if (item) {
      flush();
      const kind = item[1] ? 'ol' : 'ul';
      if (list !== kind) {
        close();
        out.push(`<${(list = kind)}>`);
      }
      out.push(`<li>${inline(item[2])}</li>`);
    } else if (!line) {
      flush();
      close();
    } else {
      close();
      para.push(line.replace(/^#{1,6}\s+/, ''));
    }
  }
  flush();
  close();
  return out.join('');
}

/** Même texte sans mise en forme (invitations : Outlook y attend du texte). */
export const plainText = (text: string) => text.replace(/\*\*(.+?)\*\*/g, '$1').replace(/^#{1,6}\s+/gm, '');
