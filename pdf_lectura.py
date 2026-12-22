"""Lee un documento de Word para componerlo en hojas: párrafos con sus trozos, tablas, dibujos y secciones. Sin GTK ni ventana.
Parte de las líneas del editor, así que lo que sale al PDF es lo que se está viendo, aunque no esté guardado. Medidas en puntos."""
import colorsys
import re
from lxml import etree
from docx.opc.constants import RELATIONSHIP_TYPE as RT
import documento as D
import imagenes
import indice as I
import membrete as M
from documento import NS, qn, val, xml

TW = 1 / 20            # un twip
EMU = 1 / 12700
GRAFICA = '{http://schemas.openxmlformats.org/drawingml/2006/chart}chart'
MC = '{http://schemas.openxmlformats.org/markup-compatibility/2006}'
MAT = '{http://schemas.openxmlformats.org/officeDocument/2006/math}'
OFI = '{urn:schemas-microsoft-com:office:office}'
VML = '{%s}' % M.V
RESALTE = {'yellow': 'F9F06B', 'green': '8FF0A4', 'cyan': '93DDEB', 'magenta': 'F0A6E8', 'blue': '99C1F1', 'red': 'F66151', 'lightGray': 'DEDDDA', 'darkGray': '9A9996',
           'black': '000000', 'white': 'FFFFFF', 'darkBlue': '00008B', 'darkCyan': '008B8B', 'darkGreen': '006400', 'darkMagenta': '8B008B', 'darkRed': '8B0000', 'darkYellow': '808000'}
# Signos de Wingdings y Symbol, que casi nunca están instaladas fuera de Windows
SIGNOS = {0xB7: '•', 0xA7: '▪', 0xD8: '➢', 0xFC: '✓', 0xFB: '✗', 0x76: '❖', 0x6F: '□', 0xA8: '□', 0x71: '❑', 0xFE: '☑', 0xFD: '☒', 0x52: '☑', 0xE0: '→', 0xDF: '←', 0xE1: '↑', 0xE2: '↓',
          0x4A: '☺', 0x4C: '☹', 0x28: '☎', 0x2A: '✉', 0x6C: '●', 0x6E: '■', 0x75: '◆', 0xAB: '★', 0xB2: '✧', 0xF0: '⇒'}


def nombre(e):
    return etree.QName(e).localname if isinstance(e.tag, str) else ''


def numero(t, si_no=0.0):
    try:
        return float(t)
    except (TypeError, ValueError):
        return si_no


def si(e):
    """Valor de una marca de sí o no (w:keepNext, w:titlePg...)."""
    return e is not None and val(e) not in ('0', 'false', 'off')


class Tramo:
    """Un trozo de párrafo. tipo: 't' texto, 'dibujo', 'nota', 'campo', 'salto' (página), 'columna' o 'marca' (destino de enlaces)."""
    __slots__ = ('tipo', 't', 'rpr', 'enl', 'dato')

    def __init__(s, tipo, t='', rpr='', enl=None, dato=None):
        s.tipo, s.t, s.rpr, s.enl, s.dato = tipo, t, rpr, enl, dato


class Par:
    def __init__(s, ppr, tramos):
        s.ppr, s.tramos, s.lista, s.tabla = ppr, tramos, '', {}
        s.titulo = None         # (nivel, texto) para el índice lateral


class Tab:
    def __init__(s, e, celdas):
        s.e, s.celdas = e, celdas           # celdas: {elemento tc: [bloques]}


class Dibujo:
    """Fotos y figuras de un tamaño fijo. figuras: [(clase, x, y, w, h, dato)]; lugar es None si va en el renglón."""
    def __init__(s, w, h, figuras, lugar=None, detras=False, ajuste='nada'):
        s.w, s.h, s.figuras, s.lugar, s.detras, s.ajuste = w, h, figuras, lugar, detras, ajuste


class Seccion:
    """Hoja de una parte del documento: tamaño, márgenes, columnas, encabezados y numeración."""
    def __init__(s, e, antes=None):
        def med(ruta, k, si_no):
            x = e.find(qn(ruta)) if e is not None else None
            return abs(numero(val(x, 'w:' + k), si_no / TW)) * TW if x is not None else si_no
        s.w, s.h = med('w:pgSz', 'w', 612), med('w:pgSz', 'h', 792)
        s.izq, s.der, s.arr, s.aba = (med('w:pgMar', k, 72) for k in ('left', 'right', 'top', 'bottom'))
        s.izq += med('w:pgMar', 'gutter', 0)
        s.enc, s.pie = med('w:pgMar', 'header', 36), med('w:pgMar', 'footer', 36)
        if s.w - s.izq - s.der < 60:
            s.w = s.izq + s.der + 75
        if s.h - s.arr - s.aba < 60:
            s.arr = s.aba = max((s.h - 75) / 2, 0)
        b = (lambda n: e.find(qn('w:' + n))) if e is not None else lambda n: None
        s.tipo = val(b('type'), d='nextPage')
        c = b('cols')
        n = max(int(numero(val(c, 'w:num', '1'), 1)), 1)
        hueco = numero(val(c, 'w:space', '720'), 720) * TW
        util = s.w - s.izq - s.der
        propias = [(numero(x.get(qn('w:w'))) * TW, numero(x.get(qn('w:space'))) * TW) for x in c.findall(qn('w:col'))] if c is not None else []
        s.columnas = []                    # [(x, ancho)]
        if propias and val(c, 'w:equalWidth', '1') in ('0', 'false', 'off'):
            x = s.izq
            for a, h in propias:
                s.columnas.append((x, max(a, 20)))
                x += a + h
        else:
            a = max((util - hueco * (n - 1)) / n, 20)
            s.columnas = [(s.izq + i * (a + hueco), a) for i in range(n)]
        s.raya = c is not None and val(c, 'w:sep', '0') in ('1', 'true', 'on')
        s.primera = si(b('titlePg'))
        t = b('pgNumType')
        s.inicio, s.cifra = (int(numero(val(t, 'w:start'), 1)) if val(t, 'w:start') is not None else None), val(t, 'w:fmt', 'decimal')
        s.partes = dict(antes.partes) if antes else {}
        for x in e if e is not None else ():
            if nombre(x) in ('headerReference', 'footerReference'):
                s.partes[nombre(x)[:6], val(x, 'w:type', 'default')] = x.get(qn('r:id'))
        s.bordes = b('pgBorders')

    @property
    def util(s):
        return s.w - s.izq - s.der


class Formatos:
    """Formato que resulta de estilos, listas y tablas, con memoria."""
    def __init__(s, doc):
        s.doc, s.E, s.p, s.r = doc, doc.estilos, {}, {}
        s.ajustes = doc.d.settings.element
        t = s.ajustes.find(qn('w:defaultTabStop'))
        s.tab = max(numero(val(t), 720) * TW, 4)
        s.modo = next((int(numero(val(c), 12)) for c in s.ajustes.iter(qn('w:compatSetting')) if c.get(qn('w:name')) == 'compatibilityMode'), 12)
        s.pares = si(s.ajustes.find(qn('w:evenAndOddHeaders')))
        s.tema = {}
        try:
            t = etree.fromstring(doc.parte.part_related_by(RT.THEME).blob)
            for e in t.find('.//a:clrScheme', NS):
                s.tema[nombre(e)] = e[0].get('lastClr') or e[0].get('val')
        except (KeyError, AttributeError, TypeError, IndexError, etree.XMLSyntaxError):
            pass
        for a, b in (('tx1', 'dk1'), ('bg1', 'lt1'), ('tx2', 'dk2'), ('bg2', 'lt2')):
            s.tema[a] = s.tema.get(b, '000000' if a[0] == 't' else 'FFFFFF')

    def parrafo(s, ppr, tabla=None):
        """Formato del párrafo y de su letra. `tabla` es (clave, letra, párrafo) de lo que pone el estilo de la tabla."""
        k = (ppr, tabla[0] if tabla else None)
        if k in s.p:
            return s.p[k]
        E, base = s.E, s.E.base
        try:
            if tabla:
                E.base = {**base, **tabla[1], **tabla[2]}
            d = E.parrafo(ppr)
        finally:
            E.base = base
        p = D.elem(ppr, 'p')
        estilo = val(p.find(qn('w:pStyle')), d=E.normal)
        capas = [x for e in E.cadena(estilo) for x in e.findall(qn('w:pPr'))] + [p]
        d.update(estilo=estilo, tabs={}, lados={})
        l = E.nivel(d.get('num'), d.get('nivel', 0))
        if l is not None and l.find(qn('w:pPr')) is not None:
            s._extras(l.find(qn('w:pPr')), d)
        for x in capas:
            s._extras(x, d)
        d['pt'] = {k: d.get(k, 0) * TW for k in ('izq', 'der', 'pri', 'before', 'after')}
        d.setdefault('sz', 10)
        s.p[k] = d
        return d

    @staticmethod
    def _extras(p, d):
        for h in p:
            n = nombre(h)
            if n in ('keepNext', 'keepLines', 'widowControl', 'contextualSpacing', 'pageBreakBefore'):
                d[n] = si(h)
            elif n == 'tabs':
                for t in h.findall(qn('w:tab')):
                    pos = numero(t.get(qn('w:pos'))) * TW
                    if val(t) == 'clear':
                        d['tabs'].pop(round(pos, 1), None)
                    else:
                        d['tabs'][round(pos, 1)] = (val(t), t.get(qn('w:leader')))
            elif n == 'pBdr':
                for b in h:
                    d['lados'][nombre(b)] = borde(b)
            elif n == 'spacing':
                for a, k in (('beforeAutospacing', 'before'), ('afterAutospacing', 'after')):
                    if h.get(qn('w:' + a)) in ('1', 'true', 'on'):
                        d[k] = 280

    def corrida(s, rpr):
        if rpr not in s.r:
            d = s.r[rpr] = s.E.corrida(rpr)
            r = D.elem(rpr, 'r')
            for e in [x for e in s.E.cadena(val(r.find(qn('w:rStyle')))) for x in e.findall(qn('w:rPr'))] + [r]:
                for h in e:
                    n = nombre(h)
                    if n == 'u':
                        d['forma_u'] = val(h, d='single')
                    elif n in ('spacing', 'position'):
                        d['n_' + n] = numero(val(h)) * (TW if n == 'spacing' else .5)
                    elif n == 'dstrike':
                        d['strike'] = si(h)
        return s.r[rpr]

    def color(s, e):
        """Elemento de DrawingML con un color dentro -> RRGGBB o None."""
        x = next((h for h in e if nombre(h) in ('srgbClr', 'schemeClr', 'sysClr', 'prstClr')), None) if e is not None else None
        if x is None:
            return None
        c = {'srgbClr': x.get('val'), 'sysClr': x.get('lastClr'), 'schemeClr': s.tema.get(x.get('val')),
             'prstClr': {'black': '000000', 'white': 'FFFFFF', 'red': 'FF0000', 'blue': '0000FF', 'green': '008000', 'yellow': 'FFFF00'}.get(x.get('val'), '808080')}[nombre(x)]
        if not c:
            return None
        r = [int(c[i:i + 2], 16) / 255 for i in (0, 2, 4)]
        for m in x:
            k, q = nombre(m), numero(m.get('val')) / 100000
            if k in ('lumMod', 'lumOff'):
                a, l, b = colorsys.rgb_to_hls(*r)
                r = colorsys.hls_to_rgb(a, min(max(l * q if k == 'lumMod' else l + q, 0), 1), b)
            elif k in ('shade', 'tint'):
                r = [v * q if k == 'shade' else 1 - (1 - v) * q for v in r]
        return ''.join('%02X' % round(min(max(v, 0), 1) * 255) for v in r)


def borde(b):
    """(estilo, grosor, color, espacio) de un borde de Word, o None si dice que no hay."""
    if b is None or val(b) in (None, 'none', 'nil'):
        return None
    c = val(b, 'w:color')
    return val(b), max(numero(val(b, 'w:sz'), 4) / 8, .25), c if c and c != 'auto' and len(c) == 6 else '000000', numero(val(b, 'w:space'))


class Lector:
    """Convierte el XML de una parte (cuerpo, encabezado, notas) en bloques."""
    def __init__(s, doc, parte, formatos):
        s.doc, s.parte, s.F = doc, parte, formatos
        s.campos = []           # campos abiertos: {'fase', 'ins', 'dado'}
        s.nota = ''             # número de la nota que se está leyendo

    # bloques
    def bloques(s, elementos):
        r = []
        for e in elementos:
            n = nombre(e)
            if n == 'p':
                r.append(s.parrafo(e))
            elif n == 'tbl':
                r.append(s.tabla(e))
            elif n == 'sdt':
                c = e.find(qn('w:sdtContent'))
                dentro = s.bloques(c) if c is not None else []
                if I.es_indice(e):
                    s._indice(dentro)
                r += dentro
            elif n in ('customXml', 'ins', 'moveTo'):
                r += s.bloques(e)
            elif n == 'AlternateContent':
                r += s.bloques(_eleccion(e))
            elif n == 'bookmarkStart' and r and isinstance(r[-1], Par):
                r[-1].tramos.append(Tramo('marca', dato=e.get(qn('w:name'))))
        return r

    def parrafo(s, p):
        t = []
        for e in p:
            s.ver(e, t, None)
        return Par(xml(p.find(qn('w:pPr'))), t)

    def tabla(s, e):
        celdas = {}
        for f in e.iter(qn('w:tr')):
            if next(f.iterancestors(qn('w:tbl')), None) is not e:
                continue
            for tc in s.celdas_de(f):
                celdas[tc] = s.bloques(h for h in tc if h.tag != qn('w:tcPr'))
        return Tab(e, celdas)

    @staticmethod
    def celdas_de(f):
        r = []
        for h in f:
            if h.tag == qn('w:tc'):
                r.append(h)
            elif h.tag in (qn('w:sdt'), qn('w:customXml')):
                r += [c for c in h.iter(qn('w:tc')) if next(c.iterancestors(qn('w:tr'))) is f]
        return r

    @staticmethod
    def _indice(bloques):
        """Tabla de contenido: el número de cada renglón será el de la hoja donde cayó el título, y el renglón llevará a él."""
        vistos = {}
        for b in bloques:
            if not isinstance(b, Par):
                continue
            t = [x for x in b.tramos if x.tipo in ('t', 'campo')]
            i = next((i for i in reversed(range(len(t))) if t[i].t.strip()), None)
            if i is None or t[i].tipo == 'campo' or not re.search(r'(^|\t)\d+\s*$', t[i].t):
                continue
            junto = ''.join(x.t for x in t)
            texto = limpio(junto.rsplit('\t', 1)[0])
            if '\t' not in junto or not texto:
                continue
            k = vistos[texto] = vistos.get(texto, 0) + 1
            x = t[i]
            antes, num = re.fullmatch(r'(.*?)(\d+)\s*', x.t, re.S).groups()
            x.t = antes
            clave = 'titulo:%d:%s' % (k, texto)
            b.tramos.insert(b.tramos.index(x) + 1, Tramo('campo', num, x.rpr, x.enl, ('PAGEREF', clave)))
            for y in b.tramos:
                y.enl = y.enl or ('destino', clave)

    # contenido de un párrafo
    def _oculto(s):
        return any(c['fase'] != 'resultado' for c in s.campos)

    def enlace(s, e):
        rid, a = e.get(qn('r:id')), e.get(qn('w:anchor'))
        if rid and rid in s.parte.rels and s.parte.rels[rid].is_external:
            u = s.parte.rels[rid].target_ref
            return ('uri', u + ('#' + a if a else ''))
        return ('destino', a) if a else None

    def ver(s, e, t, enl):
        n = nombre(e)
        if n == 'r':
            s.run(e, t, enl)
        elif n == 'hyperlink':
            k = s.enlace(e) or enl
            for h in e:
                s.ver(h, t, k)
        elif n == 'fldSimple':
            c = s._campo(e.get(qn('w:instr')) or '')
            dentro = []
            for h in e:
                s.ver(h, dentro, enl)
            if c:
                t.append(Tramo('campo', ''.join(x.t for x in dentro), dentro[0].rpr if dentro else '', enl, c))
            else:
                t += dentro
        elif n == 'sdt':
            c = e.find(qn('w:sdtContent'))
            for h in c if c is not None else ():
                s.ver(h, t, enl)
        elif n in ('ins', 'moveTo', 'smartTag', 'customXml', 'bdo', 'dir'):
            for h in e:
                s.ver(h, t, enl)
        elif n == 'bookmarkStart':
            t.append(Tramo('marca', dato=e.get(qn('w:name'))))
        elif n in ('oMath', 'oMathPara'):
            t.append(Tramo('t', formula(e), '<w:rPr xmlns:w="%s"><w:rFonts w:ascii="Cambria Math"/><w:i/></w:rPr>' % D.W, enl))
        elif n == 'AlternateContent':
            for h in _eleccion(e):
                s.ver(h, t, enl)

    @staticmethod
    def _campo(ins):
        p = ins.split()
        if not p:
            return None
        k = p[0].upper()
        if k in ('PAGE', 'NUMPAGES', 'SECTIONPAGES'):
            return k, None
        if k == 'PAGEREF' and len(p) > 1:
            return k, p[1]
        return None

    def run(s, r, t, enl):
        rpr = xml(r.find(qn('w:rPr')))
        for h in r:
            s.pieza(h, t, rpr, enl)

    def pieza(s, h, t, rpr, enl):
        n = nombre(h)
        if n == 'fldChar':
            k = val(h, 'w:fldCharType')
            if k == 'begin':
                s.campos.append({'fase': 'ins', 'ins': '', 'dado': None})
            elif s.campos and k == 'separate':
                c = s.campos[-1]
                c['fase'], c['dado'] = 'resultado', s._campo(c['ins'])
                m = re.match(r'\s*HYPERLINK\s+(\\l\s+)?"([^"]*)"', c['ins'], re.I)
                c['enl'] = (('destino', m[2]) if m[1] else ('uri', m[2])) if m else None
            elif s.campos and k == 'end':
                c = s.campos.pop()
                if c['fase'] == 'ins' and s._campo(c['ins']) and not s._oculto():
                    t.append(Tramo('campo', '1', rpr, enl, s._campo(c['ins'])))
            return
        if n == 'instrText':
            if s.campos:
                s.campos[-1]['ins'] += h.text or ''
            return
        if s._oculto():
            return
        dado = next((c for c in reversed(s.campos) if c['dado']), None)
        enl = enl or next((c['enl'] for c in reversed(s.campos) if c.get('enl')), None)
        if dado and n in ('t', 'tab', 'br'):
            if n == 't' and dado['dado'] != 'puesto':
                t.append(Tramo('campo', h.text or '', rpr, enl, dado['dado']))
                dado['dado'] = 'puesto'
            return
        texto = {'t': h.text or '', 'tab': '\t', 'ptab': '\t', 'cr': '\u2028', 'noBreakHyphen': '\u2011', 'softHyphen': '\u00ad', 'footnoteRef': s.nota, 'endnoteRef': s.nota}.get(n)
        if texto is not None:
            t.append(Tramo('t', re.sub('[\r\n]', ' ', texto), rpr, enl))
        elif n == 'pgNum':
            t.append(Tramo('campo', '1', rpr, enl, ('PAGE', None)))
        elif n == 'br':
            k = h.get(qn('w:type'))
            t.append(Tramo({'page': 'salto', 'column': 'columna'}.get(k, 't'), '' if k in ('page', 'column') else '\u2028', rpr, enl))
        elif n == 'sym':
            c = int(numero(int(h.get(qn('w:char')) or '2022', 16)))
            t.append(Tramo('t', signo(chr(c)), rpr, enl))
        elif n in ('footnoteReference', 'endnoteReference'):
            t.append(Tramo('nota', '', rpr, enl, (n[:-9], h.get(qn('w:id')))))
        elif n == 'drawing':
            d = s.dibujo(h)
            if d:
                t.append(Tramo('dibujo', '\ufffc', rpr, enl, d))
        elif n in ('pict', 'object'):
            t += [Tramo('dibujo', '\ufffc', rpr, enl, d) for d in s.vml(h)]
        elif n == 'AlternateContent':
            for x in _eleccion(h):
                s.pieza(x, t, rpr, enl)

    # dibujos
    def dibujo(s, e):
        a = next((x for x in e if nombre(x) in ('inline', 'anchor')), None)
        x = a.find('wp:extent', NS) if a is not None else None
        if x is None:
            return None
        w, h = numero(x.get('cx')) * EMU, numero(x.get('cy')) * EMU
        gd = a.find('a:graphic/a:graphicData', NS)
        figuras = []
        for g in gd if gd is not None else ():
            s._figura(g, 0, 0, w, h, figuras, True)
        if nombre(a) == 'inline':
            return Dibujo(w, h, figuras)

        def eje(e):
            if e is None:
                return None, 0, None
            d = e.findtext('wp:posOffset', namespaces=NS)
            return e.get('relativeFrom'), numero(d) * EMU if d is not None else None, e.findtext('wp:align', namespaces=NS)
        ajuste = next((nombre(x)[4:] for x in a if nombre(x).startswith('wrap')), 'None')
        return Dibujo(w, h, figuras, (eje(a.find('wp:positionH', NS)), eje(a.find('wp:positionV', NS))), a.get('behindDoc') in ('1', 'true'), 'nada' if ajuste == 'None' else 'aparte')

    def _figura(s, g, x, y, w, h, r, entera=False):
        """Agrega a r lo que hay en un gráfico de DrawingML, con los grupos ya colocados."""
        n = nombre(g)
        if n in ('wgp', 'grpSp', 'wpc'):
            f = next((q.find('a:xfrm', NS) for q in g if nombre(q) == 'grpSpPr'), None)
            cx, cy, cw, ch = 0, 0, w / EMU, h / EMU
            if f is not None and f.find('a:chOff', NS) is not None:
                o, c = f.find('a:chOff', NS), f.find('a:chExt', NS)
                cx, cy, cw, ch = numero(o.get('x')), numero(o.get('y')), numero(c.get('cx')) or cw, numero(c.get('cy')) or ch
            for q in g:
                f = next((z for k in q for z in ([k] if nombre(k) == 'xfrm' else k.findall('a:xfrm', NS)) if nombre(k) in ('spPr', 'grpSpPr', 'xfrm')), None)
                if f is None or f.find('a:off', NS) is None:
                    continue
                o, c = f.find('a:off', NS), f.find('a:ext', NS)
                kx, ky = w / cw, h / ch
                s._figura(q, x + (numero(o.get('x')) - cx) * kx, y + (numero(o.get('y')) - cy) * ky, numero(c.get('cx')) * kx, numero(c.get('cy')) * ky, r)
        elif n == 'pic':
            b = g.find('.//a:blip', NS)
            rid = b.get(qn('r:embed')) if b is not None else None
            if rid in s.parte.rels and not s.parte.rels[rid].is_external:
                q = g.find('.//a:srcRect', NS)
                rec = tuple(min(max(numero(q.get(k)) / 100000, 0), .95) for k in 'ltrb') if q is not None else (0, 0, 0, 0)
                sp = next((k for k in g if nombre(k) == 'spPr'), None)
                ln = sp.find('a:ln', NS) if sp is not None else None
                c = s.F.color(ln.find('a:solidFill', NS)) if ln is not None else None
                r.append(('foto', x, y, w, h, (s.parte.rels[rid].target_part.blob, rec, (c, numero(ln.get('w'), 9525) * EMU) if c else None)))
        elif n == 'wsp':
            sp = next((k for k in g if nombre(k) == 'spPr'), None)
            est = next((k for k in g if nombre(k) == 'style'), None)
            forma = sp.find('a:prstGeom', NS).get('prst') if sp is not None and sp.find('a:prstGeom', NS) is not None else 'rect'
            forma = 'ellipse' if forma == 'ellipse' else 'line' if forma in ('line', 'straightConnector1') else 'rect'
            fondo = s.F.color(sp.find('a:solidFill', NS)) if sp is not None else None
            if fondo is None and est is not None and (sp is None or sp.find('a:noFill', NS) is None):
                q = est.find('a:fillRef', NS)
                fondo = s.F.color(q) if q is not None and q.get('idx') != '0' else None
            ln = sp.find('a:ln', NS) if sp is not None else None
            linea, grueso = s.F.color(ln.find('a:solidFill', NS)) if ln is not None else None, numero(ln.get('w'), 9525) * EMU if ln is not None else .75
            if linea is None and est is not None and (ln is None or ln.find('a:noFill', NS) is None):
                q = est.find('a:lnRef', NS)
                linea = s.F.color(q) if q is not None and q.get('idx') != '0' else None
            r.append((forma, x, y, w, h, (fondo, linea, grueso)))
            c = next(g.iter(qn('w:txbxContent')), None)
            if c is not None:
                b = next((k for k in g if nombre(k) == 'bodyPr'), None)
                b = b if b is not None else {}
                m = [numero(b.get(k), d) * EMU for k, d in (('lIns', 91440), ('tIns', 45720), ('rIns', 91440), ('bIns', 45720))]
                r.append(('texto', x + m[0], y + m[1], w - m[0] - m[2], h - m[1] - m[3], (s.aparte(c), b.get('anchor', 't'))))
        elif g.tag == GRAFICA:
            rid = g.get(qn('r:id'))
            r.append(('grafica', x, y, w, h, s.parte.rels[rid].target_part.blob if rid in s.parte.rels else None))
        elif entera:                    # SmartArt y otros: su texto, para no perderlo
            r.append(('hueco', x, y, w, h, 'Dibujo que no se puede mostrar'))

    def aparte(s, c):
        """Bloques de un cuadro de texto, que no comparte campos con lo que lo rodea."""
        antes, s.campos = s.campos, []
        try:
            return s.bloques(c)
        finally:
            s.campos = antes

    def vml(s, p):
        """Dibujos de Word viejo y marcas de agua."""
        r = []
        for v in p.iter():
            n = nombre(v)
            if not isinstance(v.tag, str) or not v.tag.startswith(VML) or n not in ('shape', 'rect', 'roundrect', 'oval', 'line') or next(v.iterancestors(qn('w:txbxContent')), None) is not None and p not in v.iterancestors(qn('w:txbxContent')):
                continue
            e = {k.strip(): x.strip() for k, _, x in (c.partition(':') for c in v.get('style', '').split(';'))}
            w, h = M._medida(e.get('width')) * .75, M._medida(e.get('height')) * .75
            if v.get(OFI + 'hr') in ('t', 'true'):          # línea horizontal
                r.append(Dibujo(0, 3, [('regla', 0, 0, 0, 0, (v.get('fillcolor') or '#A0A0A0').split()[0])]))
                continue
            if w < 1 or h < 1:
                continue
            figs = []
            fondo = _color_vml(v.get('fillcolor'), 'FFFFFF') if v.get('filled') not in ('f', 'false') else None
            i, tp, tx = v.find(VML + 'imagedata'), v.find(VML + 'textpath'), next(v.iter(qn('w:txbxContent')), None)
            if i is not None:
                rid = i.get(qn('r:id'))
                if rid in s.parte.rels and not s.parte.rels[rid].is_external:
                    rec = tuple(_fraccion(i.get(k)) for k in ('cropleft', 'croptop', 'cropright', 'cropbottom'))
                    figs.append(('foto', 0, 0, w, h, (s.parte.rels[rid].target_part.blob, rec, None)))
            elif tp is not None and tp.get('string'):
                f = {k.strip(): x.strip().strip('"') for k, _, x in (c.partition(':') for c in tp.get('style', '').split(';'))}
                o = v.find(VML + 'fill')
                figs.append(('marca', 0, 0, w, h, (tp.get('string'), f.get('font-family'), fondo or 'C0C0C0', _fraccion(o.get('opacity') if o is not None else None, 1), numero(e.get('rotation')), 'bold' in f.get('font-weight', ''))))
            elif n != 'shape' or tx is not None:
                linea = _color_vml(v.get('strokecolor'), '000000') if v.get('stroked') not in ('f', 'false') else None
                figs.append(({'oval': 'ellipse', 'line': 'line'}.get(n, 'rect'), 0, 0, w, h, (fondo, linea, .75)))
                if tx is not None:
                    figs.append(('texto', 7.2, 3.6, w - 14.4, h - 7.2, (s.aparte(tx), 't')))
            if not figs:
                continue
            lugar = None
            if e.get('position') == 'absolute':
                rel = lambda k: M.VML.get(e.get('mso-position-%s-relative' % k), e.get('mso-position-%s-relative' % k))
                eje = lambda m, k: (rel(k), M._medida(e.get('margin-' + m) or e.get(m)) * .75, e.get('mso-position-' + k))
                lugar = eje('left', 'horizontal'), eje('top', 'vertical')
            r.append(Dibujo(w, h, figs, lugar, numero(e.get('z-index')) < 0))
        return r


def _eleccion(e):
    """Lo que se usa de un mc:AlternateContent: la versión nueva si se entiende; si no, la de respaldo."""
    a, b = e.find(MC + 'Choice'), e.find(MC + 'Fallback')
    return a if a is not None and len(a) else b if b is not None else ()


def _fraccion(t, si_no=0):
    """Fracción de VML: '6554f' es sobre 65536; '.5' va directa."""
    t = t or ''
    return numero(t[:-1]) / 65536 if t.endswith('f') else numero(t, si_no)


def _color_vml(t, si_no):
    t = (t or '').split(' ')[0].lower()
    if re.fullmatch('#[0-9a-f]{6}', t):
        return t[1:].upper()
    if re.fullmatch('#[0-9a-f]{3}', t):
        return ''.join(c * 2 for c in t[1:]).upper()
    return {'silver': 'C0C0C0', 'black': '000000', 'white': 'FFFFFF', 'red': 'FF0000', 'gray': '808080', 'blue': '0000FF', 'green': '008000', 'yellow': 'FFFF00'}.get(t, si_no)


def signo(c):
    n = ord(c)
    return SIGNOS.get(n - 0xF000, '•') if 0xF000 <= n <= 0xF0FF else c


def limpio(t):
    return ' '.join(re.sub('[\ufffc\u2028]', ' ', t).split())


def formula(e):
    """Texto en línea de una ecuación."""
    def t(x):
        n = nombre(x)
        h = lambda k: ''.join(t(y) for y in x.findall(MAT + k))
        if n == 't':
            return x.text or ''
        if n == 'f':
            return '(%s)/(%s)' % (h('num'), h('den'))
        if n == 'sSup':
            return '%s^%s' % (h('e'), h('sup') if len(h('sup')) == 1 else '(%s)' % h('sup'))
        if n == 'sSub':
            return '%s_%s' % (h('e'), h('sub'))
        if n == 'rad':
            return '%s√(%s)' % (h('deg'), h('e'))
        if n == 'nary':
            c = x.find(MAT + 'naryPr/' + MAT + 'chr')
            return '%s_%s^%s %s' % (c.get(MAT + 'val') if c is not None else '∫', h('sub'), h('sup'), h('e'))
        if n == 'd':
            return '(%s)' % ', '.join(t(y) for y in x.findall(MAT + 'e'))
        return ''.join(t(y) for y in x) if isinstance(x.tag, str) else ''
    return t(e)


# ----- documento completo -----
class Lectura:
    """El documento listo para componer: partes = [(Seccion, [bloques])], notas y encabezados."""
    def __init__(s, doc, lineas):
        s.doc, s.F = doc, Formatos(doc)
        s.partes, s._sueltas = [], {}
        lector = Lector(doc, doc.parte, s.F)
        bloques, antes, titulos = [], None, {}

        def cierra(sect):
            nonlocal bloques, antes
            antes = Seccion(sect, antes)
            s.partes.append((antes, bloques))
            bloques = []
        for l in lineas:
            nuevos = s._linea(lector, l)
            for b in nuevos:
                if isinstance(b, Par):
                    s._titulo(b, titulos)
            bloques += nuevos
            if 'sectPr' in l.ppr:
                x = D.elem(l.ppr, 'p').find(qn('w:sectPr'))
                if x is not None:
                    cierra(x)
        cierra(doc.cuerpo.find(qn('w:sectPr')))
        s.titulos = titulos
        s.notas = {k: s._notas(k) for k in ('footnote', 'endnote')}
        s.numerar(b for _, bs in s.partes for b in bs)

    def _linea(s, lector, l):
        """Bloques de una línea del editor: casi siempre un párrafo; las tablas y lo protegido van aparte."""
        r, act = [], []
        for t, f, o, e in l.segs:
            enl = lector.enlace(e.elem) or (('uri', e.url) if e.url else None) if e else None
            if o is None:
                act.append(Tramo('t', t, f, enl))
            elif o.tipo in ('tabla', 'bloque', 'invisible'):
                if any(x.tipo != 't' or x.t.strip() for x in act):
                    r.append(Par(l.ppr, act))
                act = []
                r += lector.bloques(o.elems)
            elif o.tipo == 'imagen':
                d = next((q for x in o.elems for y in x.iter(qn('w:drawing')) if (q := lector.dibujo(y))), None)
                d = d or Dibujo(o.tam[0] * .75, o.tam[1] * .75, [('foto', 0, 0, o.tam[0] * .75, o.tam[1] * .75, (o.datos, imagenes.recorte(o), None))])
                act.append(Tramo('dibujo', '\ufffc', f, enl, d))
            elif o.tipo != 'comentario':
                for x in o.elems:
                    lector.ver(x, act, enl)
        if act or not r:
            r.append(Par(l.ppr, act))
        orig = s.doc.origenes.get(l.origen) if isinstance(l.origen, int) else None         # los marcadores no viajan por el editor
        if orig is not None and orig.tag == qn('w:p') and isinstance(r[0], Par) and orig is not next((o.elems[0] for _, _, o, _ in l.segs if o), None):
            r[0].tramos[:0] = [Tramo('marca', dato=m.get(qn('w:name'))) for m in orig.iter(qn('w:bookmarkStart'))]
        return r

    def _titulo(s, b, vistos):
        n = s.doc.estilos.nombre(b.ppr)
        nivel = int(n[8:]) if n.startswith('heading ') and n[8:].isdigit() else 1 if n == 'title' else 0
        t = limpio(''.join(x.t for x in b.tramos)) if nivel else ''
        if t:
            k = vistos[t] = vistos.get(t, 0) + 1
            b.titulo = (nivel, t)
            b.tramos.insert(0, Tramo('marca', dato='titulo:%d:%s' % (k, t)))

    def _notas(s, clase):
        """{id: elemento} de las notas al pie o al final."""
        try:
            p = s.doc.parte.part_related_by(RT.FOOTNOTES if clase == 'footnote' else RT.ENDNOTES)
        except KeyError:
            return {}
        return {'': p, **{n.get(qn('w:id')): n for n in etree.fromstring(p.blob).findall(qn('w:' + clase)) if n.get(qn('w:type')) in (None, 'normal')}}

    def nota(s, clase, i, num):
        """Bloques de una nota, con su número."""
        n = s.notas[clase].get(i)
        if n is None:
            return []
        l = Lector(s.doc, s.notas[clase][''], s.F)
        l.nota = num
        b = l.bloques(n)
        s.numerar(b)
        return b

    def parte(s, sec, cual, tipo):
        """Bloques frescos del encabezado ('header') o pie ('footer') de una sección, o None."""
        rid = sec.partes.get((cual, tipo))
        if rid not in s.doc.parte.rels:
            return None
        p = s.doc.parte.rels[rid].target_part
        b = Lector(s.doc, p, s.F).bloques(p.element if hasattr(p, 'element') else etree.fromstring(p.blob))
        s.numerar(b)
        return b

    def numerar(s, bloques):
        """Viñetas y números, contando en el orden del documento también dentro de las tablas."""
        ps = list(parrafos(bloques))
        fs = [s.F.parrafo(p.ppr) for p in ps]
        if any('num' in f for f in fs):
            for p, m in zip(ps, s.doc.estilos.marcas(fs)):
                p.lista = m


def parrafos(bloques):
    for b in bloques:
        if isinstance(b, Par):
            yield b
            for t in b.tramos:
                if t.tipo == 'dibujo':
                    for f in t.dato.figuras:
                        if f[0] == 'texto':
                            yield from parrafos(f[5][0])
        else:
            for c in b.celdas.values():
                yield from parrafos(c)
