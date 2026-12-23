import JSZip from 'jszip';
import { patchSlide } from '../render/visuals';

/**
 * Commentaires du présentateur : Office.js ne les donne pas, ils sont lus et écrits dans le fichier
 * d'une diapositive exportée.
 */

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS = `xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${REL}" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"`;
const TREE = '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>';
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const RELS = 'xmlns="http://schemas.openxmlformats.org/package/2006/relationships"';

const escape = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const doc = (xml: string) => new DOMParser().parseFromString(xml, 'application/xml');
const texts = (el: Element | Document, tag: string) => [...el.getElementsByTagName('*')].filter((x) => x.localName === tag);

export interface SlideExtras {
  /** Commentaires du présentateur, un paragraphe par ligne */
  notes: string[];
  /** Adresses des liens hypertexte */
  links: string[];
  animated: boolean;
  /** Commentaires de relecture (bulles) */
  comments: boolean;
}

/** Ce qu'une diapositive exportée porte en plus de ses formes. */
export async function readExtras(base64: string): Promise<SlideExtras> {
  const zip = await JSZip.loadAsync(base64, { base64: true });
  const names = Object.keys(zip.files);
  const read = async (re: RegExp) => {
    const n = names.find((x) => re.test(x));
    return n ? zip.file(n)!.async('string') : undefined;
  };
  const [notesXml, slide, rels] = await Promise.all([read(/^ppt\/notesSlides\/[^/]+\.xml$/), read(/^ppt\/slides\/[^/]+\.xml$/), read(/^ppt\/slides\/_rels\/[^/]+\.rels$/)]);
  const notes: string[] = [];
  if (notesXml) {
    for (const sp of texts(doc(notesXml), 'sp')) {
      if (texts(sp, 'ph')[0]?.getAttribute('type') !== 'body') continue;
      for (const p of texts(sp, 'p')) notes.push(texts(p, 't').map((t) => t.textContent ?? '').join(''));
    }
  }
  while (notes.length && !notes[notes.length - 1].trim()) notes.pop();
  const links = rels
    ? texts(doc(rels), 'Relationship')
        .filter((r) => r.getAttribute('Type')?.endsWith('/hyperlink') && r.getAttribute('TargetMode') === 'External')
        .map((r) => r.getAttribute('Target') ?? '')
        .filter(Boolean)
    : [];
  return { notes, links: [...new Set(links)], animated: /<p:timing[\s\S]*presetClass=/.test(slide ?? ''), comments: names.some((n) => /^ppt\/comments\/.+\.xml$/.test(n)) };
}

/** Écrit les commentaires d'une diapositive (elle est réinsérée) ; renvoie son nouvel identifiant. */
export function writeNotes(slideId: string, lines: string[]): Promise<string> {
  return patchSlide(slideId, async (zip, path, slideXml) => {
    const types: string[] = [];
    const relsOf = (p: string) => p.replace(/([^/]+)$/, '_rels/$1.rels');
    const addRel = async (part: string, type: string, target: string) => {
      const file = zip.file(relsOf(part));
      const xml = file ? await file.async('string') : `${HEAD}<Relationships ${RELS}></Relationships>`;
      let n = 1;
      while (xml.includes(`"rIdN${n}"`)) n++;
      zip.file(relsOf(part), xml.replace('</Relationships>', `<Relationship Id="rIdN${n}" Type="${REL}/${type}" Target="${target}"/></Relationships>`));
      return `rIdN${n}`;
    };
    let master = Object.keys(zip.files).find((n) => /^ppt\/notesMasters\/[^/]+\.xml$/.test(n));
    if (!master) {
      // Présentation sans aucun commentaire : elle n'a pas encore de masque de commentaires
      master = 'ppt/notesMasters/notesMaster1.xml';
      const theme = Object.keys(zip.files).find((n) => /^ppt\/theme\/theme\d+\.xml$/.test(n))!;
      zip.file('ppt/theme/theme99.xml', await zip.file(theme)!.async('string'));
      zip.file(
        master,
        `${HEAD}<p:notesMaster ${NS}><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree>${TREE}<p:sp><p:nvSpPr><p:cNvPr id="2" name="Image"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg" idx="2"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="685800" y="1143000"/><a:ext cx="5486400" cy="3086100"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:sp><p:sp><p:nvSpPr><p:cNvPr id="3" name="Commentaires"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" sz="quarter" idx="3"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="685800" y="4400550"/><a:ext cx="5486400" cy="3600450"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="fr-FR"/></a:p></p:txBody></p:sp></p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/></p:notesMaster>`
      );
      // Le thème copié peut porter des images : ses liens suivent
      const themeRels = zip.file(relsOf(theme));
      if (themeRels) zip.file(relsOf('ppt/theme/theme99.xml'), await themeRels.async('string'));
      await addRel(master, 'theme', '../theme/theme99.xml');
      const id = await addRel('ppt/presentation.xml', 'notesMaster', 'notesMasters/notesMaster1.xml');
      const pres = await zip.file('ppt/presentation.xml')!.async('string');
      zip.file('ppt/presentation.xml', pres.replace('</p:sldMasterIdLst>', `</p:sldMasterIdLst><p:notesMasterIdLst><p:notesMasterId r:id="${id}"/></p:notesMasterIdLst>`));
      types.push('<Override PartName="/ppt/theme/theme99.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>', `<Override PartName="/${master}" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml"/>`);
    }
    const body = `<p:txBody><a:bodyPr/><a:lstStyle/>${lines.map((l) => (l ? `<a:p><a:r><a:rPr lang="fr-FR"/><a:t>${escape(l)}</a:t></a:r></a:p>` : '<a:p/>')).join('')}</p:txBody>`;
    const old = Object.keys(zip.files).find((n) => /^ppt\/notesSlides\/[^/]+\.xml$/.test(n));
    const target = old ?? 'ppt/notesSlides/notesSlide1.xml';
    zip.file(
      target,
      `${HEAD}<p:notes ${NS}><p:cSld><p:spTree>${TREE}<p:sp><p:nvSpPr><p:cNvPr id="2" name="Image"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp><p:sp><p:nvSpPr><p:cNvPr id="3" name="Commentaires"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/>${body}</p:sp></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>`
    );
    if (!old) {
      await addRel(target, 'notesMaster', `../notesMasters/${master.split('/').pop()}`);
      await addRel(target, 'slide', `../slides/${path.split('/').pop()}`);
      await addRel(path, 'notesSlide', '../notesSlides/notesSlide1.xml');
      types.push(`<Override PartName="/${target}" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>`);
    }
    if (types.length) {
      const ct = await zip.file('[Content_Types].xml')!.async('string');
      zip.file('[Content_Types].xml', ct.replace('</Types>', `${types.join('')}</Types>`));
    }
    return slideXml;
  });
}
