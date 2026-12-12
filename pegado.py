"""Lee HTML del portapapeles y lo vuelve párrafos con formato de Word: [(pPr, [(texto, rPr, Enlace o None)])]."""
import re
from lxml import html
from documento import cambiar, etree

BLOQUES = {'p', 'div', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'li', 'blockquote', 'pre', 'tr', 'section', 'article', 'table', 'ul', 'ol', 'dt', 'dd', 'header', 'footer', 'figure', 'hr'}
FUERA = {'script', 'style', 'head', 'title', 'meta', 'noscript', 'template', 'svg', 'button', 'select', 'textarea'}
NOMBRES = {'red': 'FF0000', 'blue': '0000FF', 'green': '008000', 'orange': 'FFA500', 'purple': '800080', 'gray': '808080', 'grey': '808080', 'white': 'FFFFFF', 'black': '000000'}


def color(v):
    v = v.strip().lower()
    if v in NOMBRES: return NOMBRES[v]
    m = re.fullmatch(r'#([0-9a-f]{3}|[0-9a-f]{6})', v)
    if m: return ''.join(c * 2 for c in m[1]).upper() if len(m[1]) == 3 else m[1].upper()
    m = re.match(r'rgba?\((\d+)[, ]+(\d+)[, ]+(\d+)(?:[,/ ]+([\d.]+))?', v)
    return None if not m or m[4] and float(m[4]) < .2 else '%02X%02X%02X' % tuple(min(int(m[i]), 255) for i in (1, 2, 3))


def leer(doc, datos):
    t = datos.decode('utf-16' if datos[:2] in (b'\xff\xfe', b'\xfe\xff') else 'utf-8', 'replace').replace('\0', '') if isinstance(datos, bytes) else datos
    if not t.strip(): return []
    raiz = html.fromstring(t); r = [['', []]]; listas = []; b = raiz.find('.//body'); raiz = raiz if b is None else b

    def corte(ppr=''):
        if any(x[0].strip() for x in r[-1][1]): r.append([ppr, []])
        else: r[-1] = [ppr, []]
    def poner(tx, f, e, pre):
        if not pre:
            tx = re.sub(r'[ \t\r\n\f]+', ' ', tx); ant = r[-1][1]
            if tx[:1] == ' ' and (not ant or ant[-1][0][-1:] in (' ', ' ')): tx = tx[1:]
        for i, x in enumerate(tx.split('\n') if pre else [tx]):
            if i: r.append([r[-1][0], []])
            if x: r[-1][1].append((x, f, e))
    def estilo(n, f):
        t = n.tag
        if t in ('b', 'strong', 'th'): f = cambiar(f, 'r', 'b', {})
        if t in ('i', 'em', 'cite'): f = cambiar(f, 'r', 'i', {})
        if t in ('u', 'ins'): f = cambiar(f, 'r', 'u', {'val': 'single'})
        if t in ('s', 'del', 'strike'): f = cambiar(f, 'r', 'strike', {})
        if t in ('sup', 'sub'): f = cambiar(f, 'r', 'vertAlign', {'val': t + 'erscript' if t == 'sup' else 'subscript'})
        if t in ('code', 'pre', 'kbd'): f = cambiar(f, 'r', 'rFonts', {k: 'Courier New' for k in ('ascii', 'hAnsi', 'cs')})
        s = dict((k.strip().lower(), v.strip()) for k, _, v in (x.partition(':') for x in (n.get('style') or '').split(';')) if v)
        p = s.get('font-weight', ''); p = {'bold': '700', 'bolder': '700', 'normal': '400'}.get(p, p)
        if p.isdigit(): f = cambiar(f, 'r', 'b', {} if int(p) >= 600 else None)
        if 'font-style' in s: f = cambiar(f, 'r', 'i', {} if s['font-style'] == 'italic' else None)
        d = s.get('text-decoration', '') + s.get('text-decoration-line', '')
        if 'underline' in d: f = cambiar(f, 'r', 'u', {'val': 'single'})
        if 'line-through' in d: f = cambiar(f, 'r', 'strike', {})
        c = color(s.get('color', ''))
        if c and c not in ('000000', 'FFFFFF'): f = cambiar(f, 'r', 'color', {'val': c})
        return f
    def ver(n, f, e, ppr, pre):
        if not isinstance(n.tag, str) or n.tag in FUERA: return
        t = n.tag; f = estilo(n, f); pre = pre or t == 'pre'
        if t == 'br': r[-1][1].append((' ', f, e)); return
        if t == 'a' and (n.get('href') or '').startswith(('http:', 'https:', 'mailto:')): e = doc.enlace(n.get('href'))
        if t in ('ul', 'ol'): listas.append(doc.nueva_lista('decimal' if t == 'ol' else 'bullet'))
        if t in ('td', 'th') and n.getprevious() is not None: r[-1][1].append(('\t', f, None))
        if t in BLOQUES:
            ppr = ''
            if re.fullmatch('h[1-6]', t): ppr = cambiar('', 'p', 'pStyle', {'val': doc.estilo('heading ' + t[1])}); f = cambiar(f, 'r', 'b')
            elif t == 'li' and listas: ppr = cambiar('', 'p', 'numPr', {}, {'ilvl': min(len(listas) - 1, 8), 'numId': listas[-1]})
            elif t == 'hr': corte(); r[-1] = [doc.con_raya(''), [('​', '', None)]]; corte(); return
            corte(ppr)
        if n.text: poner(n.text, f, e, pre)
        for h in n:
            ver(h, f, e, ppr, pre)
            if h.tail: poner(h.tail, f, e, pre)
        if t in ('ul', 'ol'): listas.pop()
        if t in BLOQUES: corte()
    ver(raiz, '', None, '', False)
    sal = []
    for ppr, segs in r:
        while segs and not segs[-1][0].strip(' \n\t '): segs.pop()
        while segs and not segs[0][0].strip(' \n '): segs.pop(0)
        if segs: segs[-1] = (segs[-1][0].rstrip(' \n '), *segs[-1][1:]); sal.append((ppr, [(x.replace('\n', ' ').replace('\xa0', ' ').replace('​', ''), f, e) for x, f, e in segs if x.replace('​', '')]))
    return sal
