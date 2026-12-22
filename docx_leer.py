"""Pasa un documento.Documento al modelo neutro de intermedio.py, para exportarlo. No cambia el documento. Sin GTK."""
import re
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from lxml import etree
from documento import Estilos, NS, W, qn, val, xml
from intermedio import (LADOS, LADO_WORD, LETRA, PARRAFO, RESALTES, SIMBOLOS, Ancla, Campo, Celda, Comentario, Doc, Estilo, Fila,
                        Imagen, Lista, Nivel, Nota, Parrafo, Salto, Tabla, agrega, color, limpio, numerar, recortar, sin_espacio, tipo_de_campo, url_buena,
                        url_de_campo)

MC = '{http://schemas.openxmlformats.org/markup-compatibility/2006}'
M = '{http://schemas.openxmlformats.org/officeDocument/2006/math}'
V = '{urn:schemas-microsoft-com:vml}'
WPS = '{http://schemas.microsoft.com/office/word/2010/wordprocessingShape}'
CHART = '{http://schemas.openxmlformats.org/drawingml/2006/chart}'
PIC = '{http://schemas.openxmlformats.org/drawingml/2006/picture}'
ENVUELVE = {qn('w:' + n) for n in ('ins', 'moveTo', 'smartTag', 'customXml', 'sdt', 'sdtContent', 'dir', 'bdo')}
NO = ('0', 'false', 'off')
BORDE = {'double': 'double', 'triple': 'double', 'dotted': 'dotted', 'dashed': 'dashed', 'dashSmallGap': 'dashed', 'dotDash': 'dashed',
         'dotDotDash': 'dashed'}


def numero(e, n, omision=0.0):
    try: return float(val(e, 'w:' + n))
    except (TypeError, ValueError): return omision


def borde(e):
    """(tipo, grosor, color) de un borde de Word; None si dice que no hay; False si no dice nada."""
    if e is None: return False
    t = val(e)
    if t in (None, 'none', 'nil'): return None
    return BORDE.get(t, 'single'), max(numero(e, 'sz', 4) / 8, .25), color(val(e, 'w:color')) or '000000'


class EstilosN(Estilos):
    """Los estilos de documento.py, con lo que hace falta para exportar y no se ve en pantalla."""
    def _p(s, p, d):
        super()._p(p, d)
        for h in p:
            n = etree.QName(h).localname if isinstance(h.tag, str) else ''
            if n in ('pageBreakBefore', 'keepNext', 'contextualSpacing', 'bidi'): d[n] = val(h) not in NO
            elif n == 'spacing' and h.get(qn('w:line')) and not h.get(qn('w:lineRule')): d['lineRule'] = 'auto'
            elif n == 'outlineLvl': d['esquema'] = int(numero(h, 'val', 9))
            elif n == 'pBdr':
                b = {l: borde(h.find(qn('w:' + w))) for l, w in LADO_WORD.items()}
                d['bordes'] = tuple((l, *b[l]) for l in LADOS if b[l])
            elif n == 'tabs':
                t = dict((x[0], x) for x in d.get('tabs', ()))
                for x in h.findall(qn('w:tab')):
                    pos, tipo = numero(x, 'pos') / 20, val(x) or 'left'
                    if tipo == 'clear': t.pop(pos, None)
                    elif tipo not in ('bar', 'num'):
                        guia = {'dot': '.', 'middleDot': '.', 'hyphen': '-', 'underscore': '_'}.get(val(x, 'w:leader'), '')
                        t[pos] = (pos, {'start': 'left', 'end': 'right'}.get(tipo, tipo), guia)
                d['tabs'] = tuple(t[k] for k in sorted(t))

    def _r(s, r, d):
        super()._r(r, d)
        for h in r:
            if h.tag == qn('w:dstrike'): d['strike'] = val(h) not in NO


def letra(d):
    f = {k: d.get(k, v) for k, v in LETRA.items()}
    f['color'] = color(d.get('color'))
    f['fondo'] = color(d.get('fondo')) if not d.get('hl') else RESALTES.get(d['hl'])
    if f['vert'] not in ('superscript', 'subscript'): f['vert'] = None
    return f


def forma(d):
    p = dict(PARRAFO)
    p['rtl'] = bool(d.get('bidi'))
    p['jc'] = {'center': 'center', 'right': 'right', 'end': 'right', 'both': 'both', 'distribute': 'both'}.get(d.get('jc'), 'left')
    if p['rtl'] and p['jc'] in ('left', 'right'): p['jc'] = 'left' if p['jc'] == 'right' else 'right'      # en estos párrafos «left» es el inicio
    for a, b in (('antes', 'before'), ('despues', 'after'), ('izq', 'izq'), ('der', 'der'), ('pri', 'pri')): p[a] = round(d.get(b, 0) / 20, 2)
    if d.get('line'):
        r = d.get('lineRule', 'auto')
        p['linea'] = round(d['line'] / 240, 3) if r == 'auto' else ('exacto' if r == 'exact' else 'minimo', d['line'] / 20)
    p['sombra'] = color(d.get('sombra'))
    p['bordes'], p['tabs'] = d.get('bordes', ()), d.get('tabs', ())
    p['salto'], p['junto'], p['contextual'] = (bool(d.get(k)) for k in ('pageBreakBefore', 'keepNext', 'contextualSpacing'))
    return p


def _largo(t):
    """Largo de VML ('77.45pt', '2in') en puntos."""
    m = re.match(r'\s*(-?[\d.]+)\s*([a-z]*)', t or '')
    try: return float(m[1]) * {'in': 72, 'cm': 72 / 2.54, 'mm': 72 / 25.4, 'px': .75}.get(m[2], 1) if m else 0
    except ValueError: return 0


def leer(d):
    """documento.Documento -> Doc."""
    return _Lector(d).todo()


class _Lector:
    def __init__(s, d):
        s.d, s.parte, s.r = d, d.parte, Doc()
        s.E = EstilosN(d)
        s.campos, s.sueltas, s.salto = [], [], False       # campos abiertos; marcadores fuera de párrafo; salto de sección pendiente
        s.aparte = []                                      # bloques de cuadros de texto, que van después de su párrafo
        s.dentro_nota = False

    def todo(s):
        r, d = s.r, s.d
        for i, x in s.E.num.items(): s._lista(i, x)
        r.estilos['Normal'] = Estilo('Normal', forma(s.E.parrafo('')), letra(s.E.parrafo('')))
        s.normal = 'Normal'
        s._hoja()
        r.bloques = s.bloques(d.cuerpo)
        s._encabezados()
        c = d.d.core_properties
        r.titulo, r.autor, r.idioma = limpio(c.title or ''), limpio(c.author or ''), s._idioma()
        return numerar(r)

    def _idioma(s):
        for e in (s.E.e.get(s.E.normal), s.parte.styles.element.find(qn('w:docDefaults'))):
            for x in e.iter(qn('w:lang')) if e is not None else ():
                if val(x): return val(x).replace('_', '-')
        return 'es-MX'

    # ----- estilos, listas y hoja -----
    def estilo(s, i):
        """Apunta un estilo de párrafo y devuelve su nombre en el Doc."""
        if i not in s.E.e or i == s.E.normal: return 'Normal'
        if i not in s.r.estilos:
            d = s.E.parrafo('<w:pPr xmlns:w="%s"><w:pStyle w:val="%s"/></w:pPr>' % (W, i.replace('&', '&amp;').replace('"', '&quot;').replace('<', '&lt;')))
            n = val(s.E.e[i].find(qn('w:name')), d=i)
            m = re.fullmatch(r'heading ([1-9])', n.lower())
            s.r.estilos[i] = Estilo(n, forma(d), letra(d), int(m[1]) if m else d.get('esquema', 9) + 1 if d.get('esquema', 9) < 9 else 0)
        return i

    def _lista(s, i, x):
        ab, inicios = x
        niveles = []
        for k in range(9):
            l = s.E.abs.get(ab, {}).get(k)
            if l is None:
                niveles.append(Nivel('none', '', 1, 36 * (k + 1), -18))
                continue
            f, t = val(l.find(qn('w:numFmt')), d='decimal'), val(l.find(qn('w:lvlText')), d='')
            if f == 'bullet':
                rf = l.find(qn('w:rPr') + '/' + qn('w:rFonts'))
                t = '◦' if t == 'o' and 'courier' in (val(rf, 'w:ascii') or '').lower() else ''.join(SIMBOLOS.get(c, '•' if '\ue000' <= c <= '\uf8ff' else c)
                        for c in t) or '•'
            q = {}
            if l.find(qn('w:pPr')) is not None: s.E._p(l.find(qn('w:pPr')), q)
            niveles.append(Nivel(f, t, int(numero(l.find(qn('w:start')), 'val', 1)), q.get('izq', 0) / 20, q.get('pri', 0) / 20))
        s.r.listas[i] = Lista(niveles, 'g' + str(ab), dict(inicios))

    def _hoja(s):
        """La hoja de la sección con más párrafos: el modelo solo tiene una."""
        secciones, n = [], 0
        for e in s.d.cuerpo.iter(qn('w:p'), qn('w:sectPr')):
            if e.tag == qn('w:p'): n += 1
            else:
                secciones.append((n, e))
                n = 0
        x = max(secciones, key=lambda y: y[0])[1] if secciones else None
        t, m, h = x.find(qn('w:pgSz')) if x is not None else None, x.find(qn('w:pgMar')) if x is not None else None, s.r.hoja
        h.w, h.h = max(numero(t, 'w', 12240) / 20, 72), max(numero(t, 'h', 15840) / 20, 72)
        for k, w, o in (('izq', 'left', 1440), ('der', 'right', 1440), ('arriba', 'top', 1440), ('abajo', 'bottom', 1440), ('enc', 'header', 720),
                        ('pie', 'footer', 720)): setattr(h, k, abs(numero(m, w, o)) / 20)
        c = x.find(qn('w:cols')) if x is not None else None
        h.columnas, h.fondo = min(max(int(numero(c, 'num', 1)), 1), 9), color(s.d.color_pagina())
        if len({(val(y.find(qn('w:pgSz')), 'w:w'), val(y.find(qn('w:pgSz')), 'w:h')) for _, y in secciones}) > 1:
            s.r.pierde('el tamaño distinto de algunas páginas: todas quedan iguales')

    def _encabezados(s):
        sec = s.d.d.sections[0]
        pares = s.d.d.settings.odd_and_even_pages_header_footer
        for destino, n in ((s.r.encabezados, 'header'), (s.r.pies, 'footer')):
            for k, pre, si in (('normal', '', True), ('primera', 'first_page_', sec.different_first_page_header_footer), ('pares', 'even_page_', pares)):
                h = getattr(sec, pre + n) if si else None
                if h is None: continue
                if h.is_linked_to_previous:
                    if k != 'normal': destino[k] = []
                    continue
                s.parte = h.part
                s.campos = []
                b = s.bloques(h._element)
                if k != 'normal' or any(isinstance(x, Tabla) or x.partes for x in b): destino[k] = b
        s.parte = s.d.parte
        if len({val(r, 'r:id') for r in s.d.cuerpo.iter(qn('w:headerReference'), qn('w:footerReference')) if val(r, 'w:type') == 'default'}) > 2:
            s.r.pierde('los encabezados y pies distintos de cada sección: se usan los de la primera')

    # ----- bloques -----
    def bloques(s, cont):
        r = []
        for e in cont:
            if not isinstance(e.tag, str): continue
            if e.tag == qn('w:p'): s.parrafo(e, r)
            elif e.tag == qn('w:tbl'):
                t = s.tabla(e)
                if t: r.append(t)
            elif e.tag in ENVUELVE: r += s.bloques(e)
            elif e.tag == qn('w:bookmarkStart'): s._ancla(e, s.sueltas)
            elif e.tag == qn('w:altChunk'): s.r.pierde('un archivo incrustado')
        return r

    def parrafo(s, p, r):
        pp = p.find(qn('w:pPr'))
        x = xml(pp)
        d = s.E.parrafo(x)
        estilo = s.estilo(val(pp.find(qn('w:pStyle')) if pp is not None else None, d=s.E.normal))
        q = Parrafo(estilo, forma(d), letra(d), s.sueltas)
        s.sueltas = []
        if s.salto: q.p['salto'], s.salto = True, False
        if d.get('num') in s.r.listas and d.get('num') != '0': q.lista = d['num'], min(max(d.get('nivel', 0), 0), 8)
        s.base = d
        aparte, s.aparte = s.aparte, []
        s.dentro(p, q.partes, '')
        r.append(q)
        r += s.aparte
        s.aparte = aparte
        sec = pp.find(qn('w:sectPr')) if pp is not None else None
        if sec is not None: s.salto = s._siguiente(sec)

    def _siguiente(s, sec):
        """Si la sección que sigue a `sec` empieza en otra hoja: lo dice la que empieza."""
        l = list(s.d.cuerpo.iter(qn('w:sectPr')))
        i = next((i for i, x in enumerate(l) if x is sec), len(l))
        return i + 1 >= len(l) or val(l[i + 1].find(qn('w:type')), d='nextPage') != 'continuous'

    def _ancla(s, e, partes):
        n = val(e, 'w:name') or ''
        if n and n != '_GoBack': partes.append(Ancla(limpio(n)))

    def dentro(s, cont, partes, url):
        for e in cont:
            if not isinstance(e.tag, str): continue
            if e.tag == qn('w:r'): s.corrida(e, partes, url)
            elif e.tag == qn('w:hyperlink'):
                rid, a = e.get(qn('r:id')), val(e, 'w:anchor')
                u = s.parte.rels[rid].target_ref if rid in s.parte.rels and s.parte.rels[rid].is_external else ''
                s.dentro(e, partes, url_buena(u) or (url_buena('#' + a) if a else '') or url)
            elif e.tag in ENVUELVE: s.dentro(e, partes, url)
            elif e.tag == qn('w:fldSimple'):
                k = tipo_de_campo(val(e, 'w:instr'))
                if k: partes.append(Campo(k, letra(s.base)))
                else: s.dentro(e, partes, url_de_campo(val(e, 'w:instr')) or url)
            elif e.tag == qn('w:bookmarkStart'): s._ancla(e, partes)
            elif e.tag in (M + 'oMath', M + 'oMathPara'): s._ecuacion(e, partes, letra(s.base), url)

    def _ecuacion(s, e, partes, f, url):
        agrega(partes, ''.join(t.text or '' for t in e.iter(M + 't')), f, url)
        s.r.pierde('las ecuaciones: quedan como texto')

    def corrida(s, r, partes, url):
        rp = r.find(qn('w:rPr'))
        d = dict(s.base)
        e = s.E.corrida(xml(rp))
        if e.get('hl') is None and 'fondo' in e: d.pop('hl', None)
        d.update(e)
        f = letra(d)
        for h in r:
            if not isinstance(h.tag, str) or h.tag == qn('w:rPr'): continue
            n = etree.QName(h).localname
            if n == 'fldChar':
                s._campo(val(h, 'w:fldCharType'), partes, f)
                continue
            if n == 'instrText':
                if s.campos: s.campos[-1]['ins'] += h.text or ''
                continue
            if any(c['oculto'] for c in s.campos): continue
            u = next((c['url'] for c in reversed(s.campos) if c['url']), url)
            if n == 't': agrega(partes, re.sub('[\r\n]', ' ', h.text or ''), f, u)
            elif n in ('tab', 'ptab'): agrega(partes, '\t', f, u)
            elif n in ('br', 'cr'):
                t = val(h, 'w:type')
                if t in ('page', 'column'): partes.append(Salto('pagina' if t == 'page' else 'columna'))
                else: agrega(partes, '\n', f, u)
            elif n == 'noBreakHyphen': agrega(partes, '\u2011', f, u)
            elif n == 'softHyphen': agrega(partes, '\u00ad', f, u)
            elif n == 'sym': s._simbolo(h, partes, f, u)
            elif n in ('footnoteReference', 'endnoteReference'): s._nota(h, n == 'endnoteReference', partes)
            elif n == 'commentReference': s._comentario(h, partes)
            else: s.dibujo(h, partes, u)

    def _campo(s, t, partes, f):
        if t == 'begin': s.campos.append({'ins': '', 'url': '', 'oculto': True, 'res': False})
        elif s.campos:
            c = s.campos[-1]
            k = tipo_de_campo(c['ins'])
            if not c['res'] and k and not any(x['oculto'] for x in s.campos[:-1]): partes.append(Campo(k, f))
            if t == 'separate': c.update(res=True, oculto=bool(k), url=url_de_campo(c['ins']))
            else: s.campos.pop()

    def _simbolo(s, h, partes, f, u):
        try: c = chr(int(val(h, 'w:char') or '', 16))
        except (ValueError, OverflowError): return
        k = '\uf000' <= c <= '\uf0ff'
        c = SIMBOLOS.get(c) or (chr(ord(c) - 0xf000) if k else c)
        if k and (val(h, 'w:font') or '').lower() in ('wingdings', 'wingdings 2', 'wingdings 3', 'webdings') and c.isalnum(): c = '▪'
        agrega(partes, c, f, u)

    def _nota(s, h, final, partes):
        if s.dentro_nota: return
        try: p = s.parte.part_related_by(RT.ENDNOTES if final else RT.FOOTNOTES)
        except KeyError: return
        raiz = getattr(p, 'element', None)
        if raiz is None: raiz = etree.fromstring(p.blob)
        n = next((x for x in raiz if val(x, 'w:id') == val(h, 'w:id')), None)
        if n is None: return
        antes = s.parte, s.base, s.campos, s.aparte
        s.parte, s.campos, s.aparte, s.dentro_nota = p, [], [], True
        b = s.bloques(n)
        s.parte, s.base, s.campos, s.aparte = antes
        s.dentro_nota = False
        partes.append(Nota(sin_espacio(b), final))

    def _comentario(s, h, partes):
        try: c = s.d.d.comments.get(int(val(h, 'w:id')))
        except (TypeError, ValueError, KeyError): return
        if c is not None: partes.append(Comentario(limpio(c.author or ''), limpio(c.text or '')))

    # ----- dibujos -----
    def dibujo(s, h, partes, url):
        if h.tag == MC + 'AlternateContent':
            c = h.find(MC + 'Choice')
            for x in (c if c is not None else h.find(MC + 'Fallback')): s.dibujo(x, partes, url)
            return
        if h.tag not in (qn('w:drawing'), qn('w:pict'), qn('w:object')): return
        antes = len(partes)
        hizo = False
        for d in h.iterfind('.//wp:inline', NS): hizo |= s._fotos(d, None, partes, url)
        for d in h.iterfind('.//wp:anchor', NS): hizo |= s._fotos(d, s._lugar(d), partes, url)
        if h.tag != qn('w:drawing'): hizo |= s._vml(h, partes, url)
        cajas = [t for t in h.iter(qn('w:txbxContent'))
                 if not any(a.tag == MC + 'Fallback' or a.tag == qn('w:txbxContent') for a in t.iterancestors() if a is not h)]
        for t in cajas:
            base = s.base
            s.aparte += s.bloques(t)
            s.base = base
            s.r.pierde('los cuadros de texto: su texto queda como párrafos')
        if h.find('.//' + CHART + 'chart') is not None: s.r.pierde('las gráficas')
        elif not hizo and not cajas and len(partes) == antes: s.r.pierde('los dibujos y las formas')

    @staticmethod
    def _lugar(d):
        r = {'detras': d.get('behindDoc') in ('1', 'true')}
        for k, n in (('h', 'positionH'), ('v', 'positionV')):
            e = d.find('wp:' + n, NS)
            if e is None: return None
            x, a = e.findtext('wp:posOffset', namespaces=NS), e.findtext('wp:align', namespaces=NS)
            try: r[k] = e.get('relativeFrom', 'page'), int(x or 0) / 12700, a or ''
            except ValueError: r[k] = 'page', 0, ''
        return r

    def _fotos(s, d, lugar, partes, url):
        x, fotos = d.find('wp:extent', NS), list(d.iter(PIC + 'pic'))
        q = d.find('wp:docPr', NS)
        alt = limpio(q.get('descr') or '') if q is not None else ''
        n = q.find('a:hlinkClick', NS) if q is not None else None
        if n is not None and n.get(qn('r:id')) in s.parte.rels: url = url_buena(s.parte.rels[n.get(qn('r:id'))].target_ref) or url
        hizo = False
        for f in fotos:
            b = f.find('.//a:blip', NS)
            rid = b.get(qn('r:embed')) if b is not None else None
            if rid not in s.parte.related_parts: continue
            t = x if len(fotos) == 1 and x is not None else f.find('.//a:xfrm/a:ext', NS)
            try: w, h = int(t.get('cx')) / 12700, int(t.get('cy')) / 12700
            except (AttributeError, TypeError, ValueError): continue
            c, datos = f.find('.//a:srcRect', NS), s.parte.related_parts[rid].blob
            if c is not None:
                try: datos = recortar(datos, *(int(c.get(k) or 0) / 100000 for k in 'ltrb'))
                except ValueError: pass
            y = f.find('.//a:xfrm', NS)
            if y is not None and y.get('rot') not in (None, '0'): s.r.pierde('el giro de algunas imágenes')
            partes.append(Imagen(datos, w, h, alt, lugar if len(fotos) == 1 else None, url))
            hizo = True
        return hizo

    def _vml(s, h, partes, url):
        hizo = False
        for i in h.iter(V + 'imagedata'):
            rid, v = i.get(qn('r:id')), i.getparent()
            if rid not in s.parte.related_parts: continue
            e = {k.strip(): x.strip() for k, _, x in (c.partition(':') for c in v.get('style', '').split(';'))}
            lugar = None
            if e.get('position') == 'absolute':
                de = lambda k, o: {'margin': 'margin', 'page': 'page', 'text': o}.get(e.get('mso-position-%s-relative' % k), o)
                eje = lambda k, m, o: (de(k, o), _largo(e.get('margin-' + m) or e.get(m)), e.get('mso-position-' + k, '').replace('absolute', ''))
                lugar = {'h': eje('horizontal', 'left', 'column'), 'v': eje('vertical', 'top', 'paragraph'), 'detras': e.get('z-index', '').startswith('-')}
            w, a = _largo(e.get('width')), _largo(e.get('height'))
            if w > 0 and a > 0:
                partes.append(Imagen(s.parte.related_parts[rid].blob, w, a, limpio(v.get('alt', '')), lugar, url))
                hizo = True
        return hizo

    # ----- tablas -----
    def _hijos(s, e, n):
        """Los w:tr o w:tc de una tabla, también los que van en controles de contenido o marcados como nuevos."""
        for h in e:
            if h.tag == qn('w:' + n): yield h
            elif h.tag in ENVUELVE: yield from s._hijos(h, n)

    def tabla(s, t):
        pr = t.find(qn('w:tblPr'))
        cadena = s.E.cadena(val(pr.find(qn('w:tblStyle')))) if pr is not None and pr.find(qn('w:tblStyle')) is not None else []
        capas = [x.find(qn('w:tblPr')) for x in cadena] + [pr]
        capas = [x for x in capas if x is not None]
        b_tabla, margen, jc, sangria = {}, [0, 5.4, 0, 5.4], 'left', 0
        for x in capas:
            for h in x.findall(qn('w:tblBorders')): b_tabla.update({etree.QName(k).localname: borde(k) for k in h})
            for h in x.findall(qn('w:tblCellMar')): margen = s._margen(h, margen)
            if x.find(qn('w:jc')) is not None: jc = {'center': 'center', 'right': 'right', 'end': 'right'}.get(val(x.find(qn('w:jc'))), 'left')
            if x.find(qn('w:tblInd')) is not None: sangria = numero(x.find(qn('w:tblInd')), 'w') / 20
        filas, crudas = list(s._hijos(t, 'tr')), []
        anchos = [numero(g, 'w') / 20 for g in t.findall(qn('w:tblGrid') + '/' + qn('w:gridCol'))]
        ncols = len(anchos)
        for tr in filas:
            q, c, l = tr.find(qn('w:trPr')), 0, []
            c += int(numero(q.find(qn('w:gridBefore')) if q is not None else None, 'val'))
            for tc in s._hijos(tr, 'tc'):
                n = max(int(numero(tc.find(qn('w:tcPr') + '/' + qn('w:gridSpan')), 'val', 1)), 1)
                l.append((tc, c, n))
                c += n
            ncols = max(ncols, c)
            crudas.append((tr, q, l))
        if not crudas or not ncols or ncols > 1000: return None
        anchos += [0] * (ncols - len(anchos))
        if min(anchos) <= 0:
            falta = [i for i, a in enumerate(anchos) if a <= 0]
            for i in falta: anchos[i] = max((s.r.hoja.util - sum(anchos)) / len(falta), 20)
        look = s._look(pr)
        res = Tabla([], anchos, jc, sangria)
        base, abiertas = s.E.base, {}
        for i, (tr, q, l) in enumerate(crudas):
            alto = numero(q.find(qn('w:trHeight')) if q is not None else None, 'val') / 20
            enc = q.find(qn('w:tblHeader')) if q is not None else None
            fila, c0 = Fila([], alto, enc is not None and val(enc) not in NO), 0
            for tc, c, n in l:
                if c > c0: fila.celdas.append(Celda([Parrafo(s.normal, dict(PARRAFO), dict(LETRA))], c - c0))
                c0 = c + n
                tp = tc.find(qn('w:tcPr'))
                vm = tp.find(qn('w:vMerge')) if tp is not None else None
                if vm is not None and val(vm) != 'restart' and c in abiertas and abiertas[c][1] == n:
                    abiertas[c][0].filas += 1
                    abiertas[c][0].bordes['abajo'] = s._bordes(tp, b_tabla, [], i, c, n, len(crudas), ncols)['abajo']
                    continue
                conds = s._condiciones(cadena, look, i, c, n, len(crudas), ncols)
                s.E.base = s._base(base, cadena, conds)
                cel = Celda([], n, 1, None, s._bordes(tp, b_tabla, conds, i, c, n, len(crudas), ncols), 'top', tuple(margen))
                for x in conds + ([tp] if tp is not None else []):
                    sh, va, ma = x.find(qn('w:shd')), x.find(qn('w:vAlign')), x.find(qn('w:tcMar'))
                    if sh is not None: cel.fondo = color(val(sh, 'w:fill'))
                    if va is not None: cel.valign = {'center': 'center', 'bottom': 'bottom'}.get(val(va), 'top')
                    if ma is not None: cel.margen = tuple(s._margen(ma, list(cel.margen)))
                guarda = getattr(s, 'base', None)
                cel.bloques = s.bloques(tc) or [Parrafo(s.normal, forma(s.E.parrafo('')), letra(s.E.parrafo('')))]
                s.base, s.E.base = guarda, base
                abiertas[c] = (cel, n)
                fila.celdas.append(cel)
            if c0 < ncols and l: fila.celdas.append(Celda([Parrafo(s.normal, dict(PARRAFO), dict(LETRA))], ncols - c0))
            res.filas.append(fila)
            for c in [c for c in abiertas if not any(c == y for _, y, _ in l)]: del abiertas[c]
        return res

    @staticmethod
    def _margen(e, m):
        for k, ns in enumerate((('top',), ('left', 'start'), ('bottom',), ('right', 'end'))):
            for n in ns:
                x = e.find(qn('w:' + n))
                if x is not None: m[k] = numero(x, 'w') / 20
        return m

    @staticmethod
    def _look(pr):
        """Qué partes del estilo de la tabla se usan."""
        l = pr.find(qn('w:tblLook')) if pr is not None else None
        if l is None: return {'firstRow', 'firstColumn', 'hBand'}
        try: h = int(val(l) or '0', 16)
        except ValueError: h = 0
        r = set()
        for k, bit, al in (('firstRow', 0x20, 0), ('lastRow', 0x40, 0), ('firstColumn', 0x80, 0), ('lastColumn', 0x100, 0), ('noHBand', 0x200, 1),
                           ('noVBand', 0x400, 1)):
            v = val(l, 'w:' + k)
            si = v not in NO if v is not None else bool(h & bit)
            if si != bool(al): r.add(k.replace('no', '').replace('HB', 'hB').replace('VB', 'vB'))
        return r

    @staticmethod
    def _condiciones(cadena, look, i, c, n, filas, cols):
        """Los tcPr de las partes del estilo que tocan a la celda, de menos a más importante."""
        p, j = 'firstRow' in look, c - ('firstColumn' in look)
        k = i - p
        tipos = []
        if 'vBand' in look and j >= 0: tipos.append('band%dVert' % (j % 2 + 1))
        if 'hBand' in look and k >= 0: tipos.append('band%dHorz' % (k % 2 + 1))
        if 'lastColumn' in look and c + n == cols: tipos.append('lastCol')
        if 'firstColumn' in look and c == 0: tipos.append('firstCol')
        if 'lastRow' in look and i == filas - 1: tipos.append('lastRow')
        if p and i == 0: tipos.append('firstRow')
        r = [x.find(qn('w:tcPr')) for x in cadena]
        for t in tipos: r += [y.find(qn('w:tcPr')) for x in cadena for y in x.findall(qn('w:tblStylePr')) if val(y, 'w:type') == t]
        s = [x for x in r if x is not None]
        for t in tipos: s += [y for x in cadena for y in x.findall(qn('w:tblStylePr'))
                              if val(y, 'w:type') == t]      # su letra y párrafo; no tienen shd directo
        return s

    def _base(s, base, cadena, conds):
        """Lo que hereda el texto de la celda del estilo de la tabla."""
        d = dict(base)
        for x in cadena + [y for y in conds if y.tag == qn('w:tblStylePr')]:
            for y in x.findall(qn('w:pPr')): s.E._p(y, d)
            for y in x.findall(qn('w:rPr')): s.E._r(y, d)
        return d

    @staticmethod
    def _bordes(tp, tabla, conds, i, c, n, filas, cols):
        orilla = {'arriba': i == 0, 'abajo': i == filas - 1, 'izq': c == 0, 'der': c + n >= cols}
        r = {}
        for l in LADOS:
            w = LADO_WORD[l]
            v = tabla.get(w if orilla[l] else 'insideH' if l in ('arriba', 'abajo') else 'insideV', False)
            for x in [y for y in conds if y.tag == qn('w:tcPr')] + ([tp] if tp is not None else []):
                b = x.find(qn('w:tcBorders'))
                if b is None: continue
                for k in (w, {'left': 'start', 'right': 'end'}.get(w, w)):
                    y = borde(b.find(qn('w:' + k)))
                    if y is not False: v = y
            r[l] = v or None
        return r
