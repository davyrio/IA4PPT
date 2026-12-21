"""Liste les formes texte des diapositives de la trame, en positions absolues (cm).

Aide à écrire scripts/library_manifest.json : pour chaque visuel, quelles formes portent le titre,
le texte ou la valeur de chaque élément.

Usage : python scripts/library_analyse.py <dossier pptx décompressé> <numéros de diapositives…>
"""
import io
import sys
from xml.dom import minidom

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
EMU = 360000


def child(el, tag):
    return next((c for c in el.childNodes if c.nodeType == 1 and c.tagName == tag), None)


def xfrm(el):
    pr = child(el, 'p:spPr') or child(el, 'p:grpSpPr')
    x = child(pr, 'a:xfrm') if pr else child(el, 'p:xfrm')
    if not x:
        return None
    off, ext = child(x, 'a:off'), child(x, 'a:ext')
    res = {'x': int(off.getAttribute('x')), 'y': int(off.getAttribute('y')), 'w': int(ext.getAttribute('cx')), 'h': int(ext.getAttribute('cy'))}
    cho, che = child(x, 'a:chOff'), child(x, 'a:chExt')
    if cho is not None and che is not None:
        res.update(cx=int(cho.getAttribute('x')), cy=int(cho.getAttribute('y')), cw=int(che.getAttribute('cx')) or 1, ch=int(che.getAttribute('cy')) or 1)
    return res


def text_of(el):
    paras = []
    for p in el.getElementsByTagName('a:p'):
        paras.append(''.join(t.firstChild.data if t.firstChild else '' for t in p.getElementsByTagName('a:t')))
    return paras


def visit(node, tf, depth, out):
    """tf : fonction (x, y, w, h) enfant -> absolu."""
    for ch in node.childNodes:
        if ch.nodeType != 1 or ch.tagName not in ('p:sp', 'p:grpSp', 'p:pic', 'p:graphicFrame', 'p:cxnSp'):
            continue
        nv = ch.getElementsByTagName('p:cNvPr')[0]
        xf = xfrm(ch)
        if ch.tagName == 'p:grpSp':
            if xf and 'cw' in xf:
                sx, sy = xf['w'] / xf['cw'], xf['h'] / xf['ch']

                def inner(x, y, w, h, xf=xf, sx=sx, sy=sy, tf=tf):
                    return tf(xf['x'] + (x - xf['cx']) * sx, xf['y'] + (y - xf['cy']) * sy, w * sx, h * sy)
            else:
                inner = tf
            visit(ch, inner, depth + 1, out)
            continue
        paras = text_of(ch)
        if not any(p.strip() for p in paras):
            continue
        x, y, w, h = tf(xf['x'], xf['y'], xf['w'], xf['h']) if xf else (0, 0, 0, 0)
        sz = next((r.getAttribute('sz') for r in ch.getElementsByTagName('a:rPr') if r.getAttribute('sz')), '')
        shown = ' / '.join(p[:40] for p in paras if p.strip())
        out.append(f"id={nv.getAttribute('id'):>4} d{depth} @({x / EMU:5.1f},{y / EMU:5.1f}) {w / EMU:4.1f}x{h / EMU:4.1f} sz={sz:>4} p{len([p for p in paras if p.strip()])} : {shown[:110]}")


if __name__ == '__main__':
    root = sys.argv[1]
    for n in sys.argv[2:]:
        doc = minidom.parse(f'{root}/ppt/slides/slide{n}.xml')
        out = [f'=== slide {n}']
        visit(doc.getElementsByTagName('p:spTree')[0], lambda x, y, w, h: (x, y, w, h), 0, out)
        print('\n'.join(out))
