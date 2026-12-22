"""Construit la bibliothèque de visuels (server/seed/library/visuels.json) à partir de la trame graphique.

Chaque visuel est une diapositive de la trame dont on garde les formes (sans le titre ni les
espaces réservés), regroupées dans un groupe unique que l'application place dans la zone de
contenu du cadre. Les textes d'exemple sont remplacés par des jetons « {{i.champ}} » que
l'application remplit (i : numéro d'élément ; champ : value, title, text, heading).

Usage : python scripts/build_library.py "<trame>.pptx" [server/seed/library/visuels.json]
"""
import copy
import json
import re
import sys
import zipfile

from lxml import etree

NS = {
    'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
    'p': 'http://schemas.openxmlformats.org/presentationml/2006/main',
    'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
}
A = '{%s}' % NS['a']
P = '{%s}' % NS['p']

# Paragraphe produit : (champ, paragraphe source, course source) ; champ « lead » = titre en gras + texte
# dans le même paragraphe.
V = [
    dict(id='kpi-venn', slide=15, label='Trois cercles chiffrés', fits={'kpis': [3]}, remove=[154],
         items=[{144: [('value', 0)], 161: [('title', 0)], 162: [('text', 0)]},
                {147: [('value', 0)], 165: [('title', 0)], 166: [('text', 0)]},
                {150: [('value', 0)], 169: [('title', 0)], 170: [('text', 0)]}]),
    dict(id='kpi-hexagons', slide=91, label='Trois hexagones chiffrés', fits={'kpis': [3]},
         items=[{10: [('title', 0)], 14: [('value', 0)], 15: [('text', 0)]},
                {30: [('title', 0)], 25: [('value', 0)], 26: [('text', 0)]},
                {31: [('title', 0)], 28: [('value', 0)], 29: [('text', 0)]}]),
    dict(id='two-arrows', slide=60, label='Deux flèches', fits={'cards': [2], 'columns': [2]}, remove=[7],
         items=[{4: [('title', 0)], 6: [('text', 0)]}, {5: [('title', 0)], 9: [('text', 0)]}]),
    dict(id='three-badges', slide=63, label='Trois cartes à pictogramme', fits={'cards': [3], 'columns': [3]},
         items=[{i: [('title', 0), ('text', 2)]} for i in (42, 46, 57)]),
    dict(id='three-options', slide=66, label='Trois options', fits={'cards': [3]}, grow=1.25,
         items=[{t: [('value', 0)], i: [('title', 0), ('text', 2)]} for t, i in ((5, 14), (6, 15), (7, 16))]),
    dict(id='three-arrows', slide=70, label='Trois flèches numérotées', fits={'process': [3]},
         items=[{i: [('title', 0), ('text', 1)]} for i in (8, 9, 10)]),
    dict(id='three-steps', slide=74, label='Trois étapes sur une ligne', fits={'process': [3], 'cards': [3]},
         items=[{i: [('title', 0), ('text', 2)]} for i in (12, 14, 16)]),
    dict(id='three-rows', slide=87, label='Trois bandeaux numérotés', fits={'rows': [3]},
         items=[{i: [('lead', 0)]} for i in (17, 19, 21)]),
    dict(id='swot', slide=97, label='Matrice SWOT', fits={'swot': [4]}, grow=1.8,
         items=[{t: [('title', 0)], x: [('text', 0)]} for t, x in ((22, 18), (23, 19), (24, 20), (25, 21))]),
    dict(id='four-tabs', slide=100, label='Quatre onglets numérotés', fits={'process': [4], 'cards': [4]},
         items=[{t: [('title', 0)], x: [('text', 0, 0, 1400)]} for t, x in ((4, 3), (7, 6), (10, 9), (13, 12))]),
    dict(id='four-columns', slide=104, label='Quatre colonnes de couleur', fits={'cards': [4], 'columns': [4]},
         items=[{i: [('title', 0), ('text', 2)]} for i in (7, 10, 13, 16)]),
    dict(id='four-panels', slide=114, label='Quatre panneaux titrés', fits={'cards': [4]}, remove=[18, 20, 22, 24],
         items=[{t: [('title', 0)], x: [('text', 0)]} for t, x in ((25, 17), (26, 19), (27, 21), (28, 23))]),
    dict(id='pyramid', slide=118, label='Pyramide à quatre niveaux', fits={'pyramid': [4]},
         items=[{i: [('title', 0, 0), ('text', 0, 2)]} for i in (16, 18, 17, 19)]),
    dict(id='four-pins', slide=120, label='Quatre jalons sur une frise', fits={'timeline': [4]},
         items=[{t: [('heading', 0)], x: [('text', 0)]} for t, x in ((65, 66), (62, 63), (59, 60), (55, 56))]),
    dict(id='four-chevrons', slide=124, label='Quatre chevrons', fits={'process': [4]},
         items=[{i: [('title', 0, 0), ('text', 0, 1)]} for i in (13, 15, 16, 17)]),
    dict(id='four-quadrants', slide=139, label='Cercle en quatre quadrants', fits={'cards': [4]}, remove=[577, 594],
         items=[{t: [('title', 0)], x: [('text', 0)]} for t, x in ((589, 588), (581, 579), (593, 592), (585, 584))]),
    dict(id='six-cards', slide=149, label='Six cartes numérotées', fits={'cards': [6]}, grow=1.2,
         items=[{i: [('title', 0), ('text', 1)]} for i in (14, 16, 18, 20, 22, 24)]),
    dict(id='funnel', slide=164, label='Entonnoir en cinq étapes', fits={'funnel': [5]}, grow=1.7, remove=[3],
         items=[{s: [('value', 0)], i: [('title', 0), ('text', 1)]} for s, i in ((144, 98), (145, 99), (146, 100), (147, 101), (148, 102))]),
    dict(id='five-dates', slide=168, label='Frise à cinq dates', fits={'timeline': [5]}, grow=1.4,
         items=[{d: [('value', 0)], t: [('lead', 0)]} for d, t in ((408, 407), (404, 403), (397, 396), (389, 388), (385, 384))]),
    dict(id='seven-dates', slide=178, label='Frise à sept dates', fits={'timeline': [7]}, remove=[401],
         items=[{d: [('value', 0)], t: [('lead', 0)]} for d, t in ((167, 346), (157, 381), (147, 386), (137, 391), (127, 396), (102, 404), (92, 409))]),
]

DROP_TAGS = {P + 'custDataLst', A + 'extLst', P + 'extLst'}
SHAPES = {P + 'sp', P + 'grpSp', P + 'cxnSp', P + 'pic', P + 'graphicFrame'}


def slide_paths(z):
    pres = z.read('ppt/presentation.xml').decode('utf8')
    rels = z.read('ppt/_rels/presentation.xml.rels').decode('utf8')
    target = {}
    for m in re.finditer(r'<Relationship [^>]*>', rels):
        t = m.group(0)
        rid = re.search(r'Id="([^"]+)"', t).group(1)
        g = re.search(r'Target="(?:/ppt/)?(slides/slide\d+\.xml)"', t)
        if g:
            target[rid] = 'ppt/' + g.group(1)
    order = re.findall(r'<p:sldId [^>]*r:id="([^"]+)"', pres)
    return [target[r] for r in order]


def xfrm_of(el):
    pr = el.find(P + 'spPr')
    if pr is None:
        pr = el.find(P + 'grpSpPr')
    x = pr.find(A + 'xfrm') if pr is not None else el.find(P + 'xfrm')
    if x is None or x.find(A + 'off') is None:
        return None
    off, ext = x.find(A + 'off'), x.find(A + 'ext')
    return int(off.get('x')), int(off.get('y')), int(ext.get('cx')), int(ext.get('cy'))


def abs_rect(el):
    """Position et taille réelles (EMU) d'une forme, à travers ses groupes parents."""
    x, y, w, h = xfrm_of(el)
    g = el.getparent()
    while g is not None and g.tag == P + 'grpSp':
        xf = g.find(P + 'grpSpPr/' + A + 'xfrm')
        if xf is not None and xf.find(A + 'chExt') is not None:
            off, ext, cho, che = (xf.find(A + t) for t in ('off', 'ext', 'chOff', 'chExt'))
            sx = int(ext.get('cx')) / max(1, int(che.get('cx')))
            sy = int(ext.get('cy')) / max(1, int(che.get('cy')))
            x = int(off.get('x')) + (x - int(cho.get('x'))) * sx
            y = int(off.get('y')) + (y - int(cho.get('y'))) * sy
            w, h = w * sx, h * sy
        g = g.getparent()
    return x, y, w, h


def widen(shapes):
    """Titres et valeurs dans une forme étroite, au-dessus ou au-dessous d'un texte plus large de la
    même colonne : élargis à la largeur de ce texte (même centre), pour ne pas couper les mots."""
    rects = {id(sp): abs_rect(sp) for sp, _ in shapes}
    for sp, fields in shapes:
        if not any(f in ('title', 'value', 'heading') for f in fields):
            continue
        x, y, w, h = rects[id(sp)]
        cx = x + w / 2
        wider = [r[2] for o, _ in shapes for r in [rects[id(o)]] if o is not sp and abs(r[0] + r[2] / 2 - cx) < 360000 and r[2] > w / 0.75]
        if not wider:
            continue
        target = max(wider)
        xf = sp.find(P + 'spPr/' + A + 'xfrm')
        off, ext = xf.find(A + 'off'), xf.find(A + 'ext')
        old = int(ext.get('cx'))
        new = int(old * target / w)
        ext.set('cx', str(new))
        off.set('x', str(int(off.get('x')) - (new - old) // 2))


def abs_size(el):
    """Taille réelle (EMU) d'une forme, groupes parents compris (leurs coordonnées internes sont mises à l'échelle)."""
    x = xfrm_of(el)
    w, h = x[2], x[3]
    g = el.getparent()
    while g is not None and g.tag == P + 'grpSp':
        xf = g.find(P + 'grpSpPr/' + A + 'xfrm')
        if xf is not None and xf.find(A + 'chExt') is not None:
            ext, che = xf.find(A + 'ext'), xf.find(A + 'chExt')
            w *= int(ext.get('cx')) / max(1, int(che.get('cx')))
            h *= int(ext.get('cy')) / max(1, int(che.get('cy')))
        g = g.getparent()
    return x[0], x[1], int(w), int(h)


def visual_box(el):
    """Rectangle occupé à l'écran (les formes tournées d'un quart de tour échangent largeur et hauteur)."""
    r = xfrm_of(el)
    if not r:
        return None
    pr = el.find(P + 'spPr')
    if pr is None:
        pr = el.find(P + 'grpSpPr')
    x = pr.find(A + 'xfrm') if pr is not None else None
    rot = int(x.get('rot', '0')) if x is not None else 0
    if round(rot / 5400000) % 2 == 1:
        cx, cy = r[0] + r[2] / 2, r[1] + r[3] / 2
        return int(cx - r[3] / 2), int(cy - r[2] / 2), r[3], r[2]
    return r


def clean(el):
    for bad in [e for e in el.iter() if e.tag in DROP_TAGS]:
        bad.getparent().remove(bad)
    # Polices de la trame (Roboto, Open Sans…) → police du thème (celle de la charte)
    for f in el.iter(A + 'latin'):
        if not f.get('typeface', '').startswith('+'):
            f.set('typeface', '+mn-lt')
            for k in ('panose', 'pitchFamily', 'charset'):
                f.attrib.pop(k, None)
    for tag in ('ea', 'cs'):
        for f in list(el.iter(A + tag)):
            f.getparent().remove(f)
    for r in el.iter(A + 'rPr', A + 'endParaRPr', A + 'defRPr'):
        for k in ('err', 'dirty', 'lang', 'altLang', 'kumimoji', 'noProof'):
            r.attrib.pop(k, None)
        r.set('lang', 'fr-FR')


def find_shape(root, sid):
    for nv in root.iter(P + 'cNvPr'):
        if nv.get('id') == str(sid):
            return nv.getparent().getparent()
    raise KeyError(sid)


def runs_of(p):
    return [r for r in p if r.tag == A + 'r']


def make_para(src_p, src_run, texts, sz=None):
    """Paragraphe de remplacement : pPr du paragraphe source, une course par texte."""
    p = etree.Element(A + 'p')
    ppr = src_p.find(A + 'pPr')
    if ppr is not None:
        p.append(copy.deepcopy(ppr))
    runs = runs_of(src_p)
    if src_run is None:
        # Course la plus longue : la première est parfois une tabulation d'une autre couleur
        src = max(runs, key=lambda r: len(r.findtext(A + 't') or '')) if runs else None
    else:
        src = runs[min(src_run, len(runs) - 1)] if runs else None
    base = src.find(A + 'rPr') if src is not None else None
    for text, bold in texts:
        r = etree.SubElement(p, A + 'r')
        rpr = copy.deepcopy(base) if base is not None else etree.Element(A + 'rPr')
        rpr.tag = A + 'rPr'
        if bold is not None:
            rpr.set('b', '1' if bold else '0')
        if sz:
            rpr.set('sz', str(sz))
        r.append(rpr)
        etree.SubElement(r, A + 't').text = text
    return p


def fill_shape(sp, item, entries):
    body = sp.find(P + 'txBody')
    paras = body.findall(A + 'p')
    out = []
    sizes = []
    for e in entries:
        field, pi = e[0], e[1]
        ri = e[2] if len(e) > 2 else None
        sz = e[3] if len(e) > 3 else None
        src = paras[min(pi, len(paras) - 1)]
        if field == 'lead':
            texts = [('{{%d.title}} ' % item, True), ('{{%d.text}}' % item, False)]
        else:
            texts = [('{{%d.%s}}' % (item, field), None)]
        np = make_para(src, ri, texts, sz)
        out.append(np)
        r = np.find(A + 'r/' + A + 'rPr')
        sizes.append(int(r.get('sz', '1800')))
    for p in paras:
        body.remove(p)
    centered = any(p.find(A + 'pPr') is not None and p.find(A + 'pPr').get('algn') == 'ctr' for p in out)
    for p in out:
        ppr = p.find(A + 'pPr')
        # Texte justifié de la trame : grands blancs avec des textes courts
        if ppr is not None and ppr.get('algn') in ('just', 'dist'):
            ppr.set('algn', 'ctr' if centered else 'l')
        for rpr in p.iter(A + 'rPr'):
            darken(rpr)
        body.append(p)
    return out, sizes


def darken(rpr):
    """Gris clairs de la trame (texte d'exemple pâle) → gris foncé lisible."""
    c = rpr.find(A + 'solidFill/' + A + 'srgbClr')
    if c is None:
        return
    v = c.get('val', '000000')
    r, g, b = (int(v[i:i + 2], 16) for i in (0, 2, 4))
    if max(r, g, b) - min(r, g, b) < 24 and 110 < (r + g + b) / 3 < 220:
        c.set('val', '595959')
        for k in list(c):
            c.remove(k)


def build(trame, dest):
    z = zipfile.ZipFile(trame)
    paths = slide_paths(z)
    lib = []
    for v in V:
        root = etree.fromstring(z.read(paths[v['slide'] - 1]))
        tree = root.find('.//' + P + 'spTree')
        # Formes à remplir : jetons à la place des textes d'exemple
        boxes = []
        for i, item in enumerate(v['items']):
            widen([(find_shape(tree, sid), [e[0] for e in entries]) for sid, entries in item.items()])
            for sid, entries in item.items():
                sp = find_shape(tree, sid)
                _, sizes = fill_shape(sp, i, entries)
                x = abs_size(sp)
                fields = [['%d.title' % i, '%d.text' % i] if e[0] == 'lead' else ['%d.%s' % (i, e[0])] for e in entries]
                boxes.append({'fields': fields, 'w': x[2], 'h': x[3], 'sz': max(sizes), 'paras': len(entries)})
        # Formes retirées (titre de la trame, textes inutiles), à toute profondeur
        for sid in v.get('remove', []):
            el = find_shape(tree, sid)
            el.getparent().remove(el)
        children = []
        for el in list(tree):
            if el.tag not in SHAPES:
                continue
            nv = el.find('.//' + P + 'cNvPr')
            if el.tag == P + 'pic' or el.find('.//' + P + 'ph') is not None:
                continue
            if el.tag == P + 'graphicFrame':
                continue
            children.append(el)
        for el in children:
            for pic in [e for e in el.iter(P + 'pic')]:
                pic.getparent().remove(pic)
        # Restes de texte d'exemple (hors jetons) : signalés pour vérifier la liste des formes à retirer
        for el in children:
            for t in el.iter(A + 't'):
                if t.text and re.search(r'lorem|ipsum|votre titre|title here|infographic', t.text, re.I):
                    print(f"  ! {v['id']} : texte d'exemple restant « {t.text[:40]} »")
        # Boîte englobante
        rects = [visual_box(el) for el in children]
        rects = [r for r in rects if r]
        x0 = min(r[0] for r in rects)
        y0 = min(r[1] for r in rects)
        x1 = max(r[0] + r[2] for r in rects)
        y1 = max(r[1] + r[3] for r in rects)
        # Identifiants renumérotés (uniques dans la diapositive d'accueil)
        ids = {}
        n = 5000
        for el in children:
            for nv in el.iter(P + 'cNvPr'):
                ids[nv.get('id')] = str(n)
                nv.set('id', str(n))
                n += 1
        for el in children:
            for c in el.iter(A + 'stCxn', A + 'endCxn'):
                if c.get('id') in ids:
                    c.set('id', ids[c.get('id')])
                else:
                    c.getparent().remove(c)
        grp = etree.Element(P + 'grpSp', nsmap={'a': NS['a'], 'p': NS['p'], 'r': NS['r']})
        nvg = etree.SubElement(grp, P + 'nvGrpSpPr')
        etree.SubElement(nvg, P + 'cNvPr', id='4999', name='InexIA visuel ' + v['id'])
        etree.SubElement(nvg, P + 'cNvGrpSpPr')
        etree.SubElement(nvg, P + 'nvPr')
        gpr = etree.SubElement(grp, P + 'grpSpPr')
        xf = etree.SubElement(gpr, A + 'xfrm')
        etree.SubElement(xf, A + 'off', x='0', y='0')
        etree.SubElement(xf, A + 'ext', cx=str(x1 - x0), cy=str(y1 - y0))
        etree.SubElement(xf, A + 'chOff', x=str(x0), y=str(y0))
        etree.SubElement(xf, A + 'chExt', cx=str(x1 - x0), cy=str(y1 - y0))
        for el in children:
            clean(el)
            grp.append(el)
        xml = etree.tostring(grp, encoding='unicode')
        lib.append({
            'id': v['id'], 'label': v['label'], 'source': v['slide'], 'fits': v['fits'],
            'count': len(v['items']), 'grow': v.get('grow', 1.05), 'w': x1 - x0, 'h': y1 - y0, 'boxes': boxes, 'xml': xml,
        })
        print(f"{v['id']:<16} {len(v['items'])} éléments  {len(xml) // 1024:>4} Ko  {(x1 - x0) / 360000:.1f} x {(y1 - y0) / 360000:.1f} cm")
    with open(dest, 'w', encoding='utf8') as f:
        json.dump({'version': 1, 'source': 'Trame graphique nouvelle charte (07/04/2026)', 'visuals': lib}, f, ensure_ascii=False, separators=(',', ':'))
    print(f'{len(lib)} visuels -> {dest}')


if __name__ == '__main__':
    build(sys.argv[1], sys.argv[2] if len(sys.argv) > 2 else 'server/seed/library/visuels.json')
