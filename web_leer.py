"""Leer páginas web (.html y .mht) con el modelo neutro: muchos programas las guardan con extensión .doc. Sin GTK y sin red."""
import base64, binascii, codecs, re, urllib.parse
from lxml import etree
from intermedio import (LADOS, LADO_WORD, LETRA, MAX_CELDAS, MAX_XML, PARRAFO, Ancla, Celda, Corrida, Doc, Estilo, Fila, Imagen, Lista, Nivel, NoSeAbre,
                        Parrafo, Salto, Tabla, agrega, limpio, numerar, puntos_de, rejilla, tipo_imagen, url_buena)

IGNORA = {'script', 'style', 'head', 'title', 'meta', 'link', 'template', 'noscript', 'object', 'embed', 'iframe', 'svg', 'math', 'audio', 'video', 'canvas',
          'select',
          'button', 'textarea'}
BLOQUES = {'p', 'div', 'body', 'html', 'section', 'article', 'header', 'footer', 'main', 'nav', 'aside', 'figure', 'figcaption', 'address', 'center', 'pre',
           'blockquote', 'dl', 'dt', 'dd', 'form', 'fieldset', 'legend', 'caption', 'li', 'ul', 'ol', 'details', 'summary', 'h1', 'h2', 'h3', 'h4', 'h5',
           'h6'}
LETRAS = {'b': 'b', 'strong': 'b', 'th': 'b', 'i': 'i', 'em': 'i', 'cite': 'i', 'var': 'i', 'dfn': 'i', 'u': 'u', 'ins': 'u', 's': 'strike',
          'strike': 'strike', 'del': 'strike'}
FIJAS = {'pre', 'code', 'tt', 'kbd', 'samp'}
TITULOS = {'h1': 20.0, 'h2': 16.0, 'h3': 14.0, 'h4': 12.0, 'h5': 11.0, 'h6': 10.0}
TAMANOS = {'xx-small': 7.5, 'x-small': 8, 'small': 10, 'medium': 12, 'large': 13.5, 'x-large': 18, 'xx-large': 24}
FONT = {'1': 7.5, '2': 10, '3': 12, '4': 13.5, '5': 18, '6': 24, '7': 36}
UNIDAD = {'pt': 1, 'px': .75, 'in': 72, 'cm': 72 / 2.54, 'mm': 72 / 25.4, 'pc': 12, '': .75}
NUMEROS = {'lower-alpha': 'lowerLetter', 'lower-latin': 'lowerLetter', 'a': 'lowerLetter', 'upper-alpha': 'upperLetter', 'upper-latin': 'upperLetter',
           'A': 'upperLetter',
           'lower-roman': 'lowerRoman', 'i': 'lowerRoman', 'upper-roman': 'upperRoman', 'I': 'upperRoman', 'none': 'none'}
ALINEA = {'left': 'left', 'start': 'left', 'center': 'center', 'right': 'right', 'end': 'right', 'justify': 'both'}
BORDE = {'solid': 'single', 'double': 'double', 'dotted': 'dotted', 'dashed': 'dashed', 'inset': 'single', 'outset': 'single', 'groove': 'single',
         'ridge': 'single'}
MAX_HONDO = 150


def a_texto(d):
    """Los bytes de una página como texto, según su marca, lo que dice o lo que parece."""
    for marca, c in ((b'\xef\xbb\xbf', 'utf-8'), (b'\xff\xfe', 'utf-16-le'), (b'\xfe\xff', 'utf-16-be')):
        if d.startswith(marca): return d[len(marca):].decode(c, 'replace')
    m = re.search(rb'(?:charset|encoding)\s*=\s*["\']?\s*([\w.:-]+)', d[:4096], re.I)
    for c in (m[1].decode('ascii', 'replace') if m else '', 'utf-8'):
        try:
            c = codecs.lookup(c).name
            if c.startswith(('utf-16', 'utf-32')): c = 'utf-8'          # si se leyó esa línea, no es de 16 bits
            return d.decode('cp1252' if c in ('iso8859-1', 'ascii') else c)
        except (LookupError, UnicodeError, ValueError): pass
    return d.decode('cp1252', 'replace')


def _color(v):
    from PIL import ImageColor
    v = (v or '').strip().lower()
    if not v or v in ('transparent', 'inherit', 'initial', 'auto', 'windowtext', 'currentcolor') or len(v) > 60: return None
    m = re.fullmatch(r'rgba?\(\s*(\d+)[\s,]+(\d+)[\s,]+(\d+)(?:[\s,/]+([\d.]+)%?)?\s*\)', v)
    if m: return None if m[4] and not m[4].strip('0.') else '%02X%02X%02X' % tuple(min(int(m[i]), 255) for i in (1, 2, 3))
    try: return '%02X%02X%02X' % ImageColor.getrgb(v)[:3]
    except ValueError:
        try: return '%02X%02X%02X' % ImageColor.getrgb('#' + v)[:3]
        except ValueError: return None


def _medida(v, base=11.0, cien=0):
    """Una medida de CSS en puntos, o None."""
    m = re.match(r'\s*(-?\d{0,6}(?:\.\d{1,6})?)\s*(pt|px|in|cm|mm|pc|r?em|ex|%|)', v or '', re.I)
    if not m or m[1] in ('', '-', '.'): return None
    x, u = float(m[1]), m[2].lower()
    if u == '%': return x * cien / 100 if cien else None
    return x * base if u in ('em', 'rem') else x * base / 2 if u == 'ex' else x * UNIDAD[u]


def _reglas(t):
    """'a:b; c:d' -> {'a': 'b', 'c': 'd'}"""
    r = {}
    for x in re.split(r';(?![^(]*\))', (t or '')[:20000]):
        k, _, v = x.partition(':')
        if v: r[k.strip().lower()] = v.replace('!important', '').strip()
    return r


def _hoja_css(t):
    """Solo los selectores sencillos: etiqueta, .clase y etiqueta.clase."""
    r = {}
    t = re.sub(r'/\*.*?\*/|<!--|-->', '', t[:2_000_000], flags=re.S)
    for x in t.split('}'):
        sel, _, cuerpo = x.rpartition('{')
        if '{' in sel or '@' in sel: continue
        d = _reglas(cuerpo)
        for q in sel.split(','):
            q = q.strip()
            if re.fullmatch(r'[A-Za-z][\w]*|[A-Za-z]?[\w]*\.[\w-]+', q) and len(r) < 5000:
                a, p, b = q.partition('.')
                r.setdefault(a.lower() + p + b, {}).update(d)
    return r


class _Lector:
    def __init__(s, t, archivos):
        s.doc, s.archivos = Doc(), archivos
        s.celdas = s.nivel = s.listas = 0
        s.par, s.sale = None, s.doc.bloques
        t = re.sub(r'^\s*<\?xml[^>]*>', '', limpio(t))
        try: s.raiz = etree.fromstring(t, etree.HTMLParser(no_network=True, huge_tree=False, remove_comments=True, remove_pis=True)) if t.strip() else None
        except (etree.XMLSyntaxError, ValueError) as e: raise NoSeAbre('El archivo está dañado') from e
        if s.raiz is None: raise NoSeAbre('El archivo está vacío')
        s.css = _hoja_css('\n'.join(''.join(x.itertext()) for x in s.raiz.iter('style')))
        s.citados = {urllib.parse.unquote(x.get('href')[1:]) for x in s.raiz.iter('a') if (x.get('href') or '').startswith('#')}

    def todo(s):
        d = s.doc
        q = s.raiz.find('.//title')
        d.titulo = ' '.join(''.join(q.itertext()).split()) if q is not None else ''
        d.idioma = s.raiz.get('lang') or ''
        f, p = {**LETRA, 'sz': 11.0}, {**PARRAFO, 'despues': 8.0}
        d.estilos['Normal'] = Estilo('Normal', p, f)
        cuerpo = s.raiz.find('body')
        cuerpo = s.raiz if cuerpo is None else cuerpo
        s._css_letra(s._estilo(cuerpo), f)
        for i, (k, sz) in enumerate(TITULOS.items(), 1):
            d.estilos['heading %d' % i] = Estilo('heading %d' % i, {**PARRAFO, 'antes': 12.0, 'despues': 6.0, 'junto': True}, {**f, 'b': True, 'sz': sz}, i)
        s.elemento(cuerpo, {'f': f, 'p': p, 'estilo': 'Normal', 'url': '', 'pre': False, 'marca': None, 'lista': None, 'hondo': 0})
        s.cierra()
        d.hoja.fondo = _color(cuerpo.get('bgcolor'))
        return numerar(d)

    # ----- formato -----
    def _estilo(s, e):
        t, r = e.tag, dict(s.css.get(e.tag, ()))
        for c in (e.get('class') or '').split()[:20]:
            r.update(s.css.get('.' + c, ()))
            r.update(s.css.get(t + '.' + c, ()))
        r.update(_reglas(e.get('style')))
        return r

    @staticmethod
    def _css_letra(c, f):
        v = c.get('font-weight', '').lower()
        if v: f['b'] = v in ('bold', 'bolder') or v.isdigit() and int(v[:5]) >= 600
        if 'font-style' in c: f['i'] = c['font-style'].lower() in ('italic', 'oblique')
        v = (c.get('text-decoration') or c.get('text-decoration-line') or '').lower()
        if v: f['u'], f['strike'] = 'underline' in v or f['u'] and 'none' not in v, 'line-through' in v or f['strike'] and 'none' not in v
        v = c.get('font-size', '').lower()
        x = TAMANOS.get(v) or (_medida(v, f['sz'], f['sz']) if v else None)
        if x: f['sz'] = min(max(round(x * 2) / 2, 1), 400)
        v = c.get('font-family', '').split(',')[0].strip(' "\'')
        if v and v.lower() not in ('inherit', 'initial'): f['fuente'] = {'serif': 'Times New Roman', 'sans-serif': 'Arial',
                                                                         'monospace': 'Courier New'}.get(v.lower(), v[:80])
        if 'color' in c: f['color'] = _color(c['color'])
        v = c.get('vertical-align', '').lower()
        if v in ('super', 'sub', 'baseline'): f['vert'] = {'super': 'superscript', 'sub': 'subscript'}.get(v)
        if 'text-transform' in c: f['caps'] = c['text-transform'].lower() == 'uppercase'
        if 'font-variant' in c: f['smallCaps'] = c['font-variant'].lower() == 'small-caps'

    @staticmethod
    def _bordes(c):
        r = {}
        for l in LADOS:
            v = c.get('border-' + LADO_WORD[l], c.get('border', ''))
            tipo = next((BORDE[x] for x in v.lower().split() if x in BORDE), None)
            if not tipo: continue
            v = re.sub(r'\brgba?\([^)]*\)', lambda m: '#' + (_color(m[0]) or '000000'), v)
            ancho = next((_medida(x) for x in v.split() if re.match(r'[\d.]', x)), .75) or .75
            r[l] = (tipo, min(max(ancho, .25), 12), next((k for x in v.split() if not re.match(r'[\d.]', x) and x.lower() not in BORDE and (k := _color(x))),
                                                         None))
        return r

    def _css_parrafo(s, e, c, p, sz):
        v = ALINEA.get((c.get('text-align') or e.get('align') or '').lower())
        if v: p['jc'] = v
        if (c.get('direction') or e.get('dir') or '').lower() == 'rtl': p['rtl'], p['jc'] = True, v or 'right'
        m = c.get('margin', '').split()
        m = dict(zip(('top', 'right', 'bottom', 'left'), m * 4 if len(m) == 1 else m * 2 if len(m) == 2 else m + m[1:2] if len(m) == 3 else m))
        for k, l in (('antes', 'top'), ('despues', 'bottom'), ('izq', 'left'), ('der', 'right')):
            x = _medida(c.get('margin-' + l, m.get(l, '')), sz)
            if x is not None: p[k] = min(max(x + (p[k] if k in ('izq', 'der') else 0), 0), 400)
        x = _medida(c.get('text-indent', ''), sz)
        if x is not None: p['pri'] = min(max(x, -400), 400)
        v = c.get('line-height', '').strip()
        if re.fullmatch(r'\d(\.\d+)?', v): p['linea'] = max(round(float(v) / 1.17, 2), .5)
        elif re.fullmatch(r'\d{2,3}(\.\d+)?%', v): p['linea'] = max(round(float(v[:-1]) / 100, 2), .5)
        v = _color(c.get('background-color') or c.get('background'))
        if v: p['sombra'] = v
        b = s._bordes(c)
        if b: p['bordes'] = tuple((l, *b[l]) for l in LADOS if l in b)
        v = c.get('page-break-before', c.get('break-before', '')).lower()
        if v in ('always', 'page'): p['salto'] = True

    # ----- párrafos -----
    def abre(s, c):
        if s.par is None:
            p = dict(c['p'])
            s.par = Parrafo(c['estilo'], p, dict(s.doc.estilos[c['estilo']].f))
            if c['marca']: s.par.lista = c['marca'].pop()
            if c['lista']:
                n = s.doc.listas[c['lista'][0]].niveles[c['lista'][1]]
                p['izq'], p['pri'] = n.izq, n.pri if s.par.lista else 0.0
            if c.get('salto'): p['salto'] = c.pop('salto')
            c['p']['salto'] = False
            s.sale.append(s.par)
        return s.par

    def cierra(s):
        p, s.par = s.par, None
        if p and p.partes and isinstance(p.partes[-1], Corrida):
            u = p.partes[-1]
            u.texto = u.texto[:-1] if u.texto.endswith('\n') else u.texto.rstrip(' ')
            if not u.texto: p.partes.pop()

    def texto(s, t, c):
        if not t: return
        if not c['pre']:
            t = re.sub('[ \t\r\n\f]+', ' ', t)
            u = s.par.partes[-1] if s.par and s.par.partes else None
            if u is None or isinstance(u, Corrida) and u.texto[-1:] in (' ', '\n'): t = t.lstrip(' ')
        else: t = t.replace('\r\n', '\n')
        if t: agrega(s.abre(c).partes, t, c['f'], c['url'])

    def dentro(s, e, c):
        s.texto(e.text, c)
        for h in e:
            if isinstance(h.tag, str): s.elemento(h, c)
            s.texto(h.tail, c)

    def elemento(s, e, c):
        t = e.tag.lower()
        if t in IGNORA: return
        if c['hondo'] > MAX_HONDO: return s.texto(' '.join(e.itertext()), c)
        r = s._estilo(e)
        if r.get('display', '').lower() == 'none' or e.get('hidden') is not None: return
        c = {**c, 'f': dict(c['f']), 'hondo': c['hondo'] + 1}
        f = c['f']
        for n in {e.get('id'), e.get('name') if t == 'a' else None} & s.citados - {None}: s._ancla(n, c)
        if t == 'br':
            if 'always' in (r.get('page-break-before'), r.get('break-before')): s.abre(c).partes.append(Salto())
            else: agrega(s.abre(c).partes, '\n', f, c['url'])
        elif t == 'hr':
            s.cierra()
            s.sale.append(Parrafo('Normal', {**c['p'], 'bordes': (('abajo', 'single', .75, '808080'),)}, dict(f)))
        elif t == 'img': s.imagen(e, c, r)
        elif t == 'input':
            if (e.get('type') or '').lower() in ('checkbox', 'radio'): s.texto('☑' if e.get('checked') is not None else '☐', c)
        elif t == 'table': s.tabla(e, c, r)
        elif t in BLOQUES or r.get('display', '').lower() == 'block': s.bloque(e, t, c, r)
        else:
            if t in LETRAS: f[LETRAS[t]] = True
            elif t in ('sup', 'sub'): f['vert'] = {'sup': 'superscript', 'sub': 'subscript'}[t]
            elif t in FIJAS: f['fuente'] = 'Courier New'
            elif t == 'mark': f['fondo'] = 'FFFF00'
            elif t in ('small', 'big'): f['sz'] = max(round(f['sz'] * (1.2 if t == 'big' else .83) * 2) / 2, 1)
            elif t == 'font':
                f['sz'], f['fuente'] = FONT.get(e.get('size'), f['sz']), (e.get('face') or f['fuente'] or '').split(',')[0].strip()[:80] or None
                if e.get('color'): f['color'] = _color(e.get('color'))
            elif t == 'a' and e.get('href'):
                c['url'] = url_buena(urllib.parse.unquote(e.get('href')) if e.get('href').startswith('#') else e.get('href'))
                if c['url']: f['u'], f['color'] = True, '0563C1'
            s._css_letra(r, f)
            v = _color(r.get('background-color') or r.get('background'))
            if v: f['fondo'] = v
            s.dentro(e, c)

    def _ancla(s, n, c):
        if s.par is not None: s.par.partes.append(Ancla(n))
        else: c.setdefault('anclas', []).append(n)

    def bloque(s, e, t, c, r):
        s.cierra()
        p, f = dict(c['p']), c['f']
        c['p'] = p
        if t in TITULOS:
            c['estilo'] = 'heading ' + t[1]
            x = s.doc.estilos[c['estilo']]
            c['p'], c['f'] = p, f = {**p, **{k: x.p[k] for k in ('antes', 'despues', 'junto')}}, {**f, 'b': True, 'sz': x.f['sz']}
        elif t == 'blockquote': p['izq'], p['der'] = p['izq'] + 28, p['der'] + 28
        elif t == 'dd': p['izq'] += 28
        elif t == 'center': p['jc'] = 'center'
        elif t == 'pre': c['pre'], f['fuente'] = True, 'Courier New'
        elif t in ('ul', 'ol'): s._lista(e, t, c, r)
        elif t == 'li': c['marca'] = [c['lista']] if c['lista'] else None
        s._css_letra(r, f)
        if t not in ('body', 'html', 'ul', 'ol'): s._css_parrafo(e, r, p, f['sz'])
        if 'pre' in r.get('white-space', '').lower(): c['pre'] = True
        for n in c.pop('anclas', ()): s.abre(c).partes.append(Ancla(n))
        s.dentro(e, c)
        if t == 'li' and c['marca']: s.abre(c)
        s.cierra()

    def _lista(s, e, t, c, r):
        niv = min(c['lista'][1] + 1, 8) if c['lista'] else 0
        li = e.find('li')
        v = r.get('list-style-type') or r.get('list-style', '').split(' ')[0] or e.get('type') or (s._estilo(li).get('list-style-type') if li is not None
                else '') or ''
        forma = NUMEROS.get(v) or ('bullet' if t == 'ul' else 'decimal')
        ini = e.get('start') or (li.get('value') if li is not None else '') or ''
        if s.listas < 3000:
            s.listas += 1
            uno = lambda k: Nivel(forma, {'bullet': '•◦▪'[k % 3], 'none': ''}.get(forma, '%%%d.' % (k + 1)), int(ini) if re.fullmatch(r'\d{1,5}', ini) else 1,
                                  36.0 * (k + 1), -18.0)
            s.doc.listas[s.listas] = Lista([uno(k) for k in range(9)], 'g%d' % s.listas)
        c['lista'], c['marca'] = (s.listas, niv), None
        c['p']['despues'] = 2.0

    # ----- imágenes y tablas -----
    def imagen(s, e, c, r):
        src = e.get('src') or ''
        d = b''
        if src[:5].lower() == 'data:':
            cab, _, b = src[5:].partition(',')
            b = urllib.parse.unquote_to_bytes(b)
            try: d = base64.b64decode(b) if 'base64' in cab.lower() else b
            except (binascii.Error, ValueError): pass
        else: d = s.archivos.get(urllib.parse.unquote(src[4:] if src[:4].lower() == 'cid:' else src), b'')
        alt = ' '.join((e.get('alt') or '').split())[:500]
        if not tipo_imagen(d):
            s.doc.pierde('las imágenes que no van dentro del archivo' if not d else 'algunas imágenes en un formato desconocido')
            return s.texto(alt, c)
        w, h = (_medida(r.get(k) or e.get(k), c['f']['sz'], s.doc.hoja.util if k == 'width' else 0) for k in ('width', 'height'))
        w0, h0 = puntos_de(d)
        w, h = w or (h * w0 / h0 if h and h0 else w0) or 100, h or (w * h0 / w0 if w and w0 else h0) or 100
        k = min(1, s.doc.hoja.util / w, 700 / h)
        s.abre(c).partes.append(Imagen(d, max(w * k, 1), max(h * k, 1), alt, None, c['url']))

    def tabla(s, e, c, r):
        s.cierra()
        for x in e.findall('caption'): s.elemento(x, c)
        if s.nivel >= 8: return s.texto(' '.join(e.itertext()), c)
        filas = [x for g in e if isinstance(g.tag, str) for x in ([g] if g.tag == 'tr' else g.findall('tr') if g.tag in ('thead', 'tbody', 'tfoot') else ())]
        borde = (e.get('border') or '0').strip() not in ('0', '')
        t, anchos = Tabla([], [], 'center' if (e.get('align') or '').lower() == 'center' or 'auto' in r.get('margin', '') + r.get('margin-left', '')
                          else 'left'), {}
        antes, s.nivel = s.sale, s.nivel + 1
        for i, x in enumerate(filas):
            fila = Fila([], 0, x.getparent().tag == 'thead')
            fondo = _color(s._estilo(x).get('background-color') or x.get('bgcolor'))
            for y in x:
                if y.tag not in ('td', 'th'): continue
                fila.celdas.append(s._celda(y, c, borde, fondo, len(filas) - i, anchos))
            t.filas.append(fila)
        s.sale, s.par, s.nivel = antes, None, s.nivel - 1
        t.filas = [f for f in t.filas if f.celdas] if not any(y.filas > 1 for f in t.filas for y in f.celdas) else t.filas
        lugares, ocupa = rejilla(t)
        n = max((k[1] for k in ocupa), default=-1) + 1
        if not n: return
        if n * len(t.filas) > MAX_CELDAS: raise NoSeAbre('El documento tiene tablas demasiado grandes')
        for i, f in enumerate(t.filas):
            usadas = sum((i, k) in ocupa for k in range(n))
            if usadas < n: f.celdas.append(Celda([Parrafo('Normal', dict(c['p']), dict(c['f']))], n - usadas))
        dados = {k: anchos[id(x)] for x, _, k in lugares if id(x) in anchos and x.cols == 1}
        libre = max(s.doc.hoja.util - sum(dados.values()), 0) / max(n - len(dados), 1)
        t.anchos = [max(dados.get(k, libre), 12) for k in range(n)]
        k = min(1, s.doc.hoja.util / sum(t.anchos))
        t.anchos = [x * k for x in t.anchos]
        s.sale.append(t)

    def _celda(s, y, c, borde, fondo, quedan, anchos):
        r = s._estilo(y)
        num = lambda k, tope: min(max(int(y.get(k)) if re.fullmatch(r'\s*\d{1,5}\s*', y.get(k) or '') else 1, 1), tope)
        x = Celda([], num('colspan', 200), num('rowspan', quedan))
        s.celdas += x.cols * x.filas
        if s.celdas > MAX_CELDAS: raise NoSeAbre('El documento tiene tablas demasiado grandes')
        x.fondo = _color(r.get('background-color') or r.get('background') or y.get('bgcolor')) or fondo
        x.bordes = s._bordes(r) or (dict.fromkeys(LADOS, ('single', .75, None)) if borde else {})
        x.valign = {'middle': 'center', 'bottom': 'bottom'}.get((r.get('vertical-align') or y.get('valign') or '').lower(), 'top')
        ancho = _medida(r.get('width') or y.get('width'), 11, s.doc.hoja.util)
        if ancho: anchos[id(x)] = ancho
        f, p = dict(c['f']), {**PARRAFO, 'despues': 0.0}
        if y.tag == 'th': f['b'], p['jc'] = True, 'center'
        s._css_letra(r, f)
        s._css_parrafo(y, {k: v for k, v in r.items() if k in ('text-align', 'direction')}, p, f['sz'])
        s.sale, s.par = x.bloques, None
        s.dentro(y, {**c, 'f': f, 'p': p, 'estilo': 'Normal', 'marca': None, 'lista': None})
        s.cierra()
        if not x.bloques or isinstance(x.bloques[-1], Tabla): x.bloques.append(Parrafo('Normal', dict(p), dict(f)))
        return x


def leer(datos, archivos=None):
    """Los bytes de una página -> Doc. `archivos` son las imágenes que venían con ella: nombre -> bytes."""
    if len(datos) > MAX_XML: raise NoSeAbre('El archivo es demasiado grande para abrirlo')
    return _Lector(a_texto(datos), archivos or {}).todo()


def leer_mht(datos):
    """Una página guardada como un solo archivo de correo (.mht), como las que hace Word."""
    import email, email.policy
    m = email.message_from_bytes(datos, policy=email.policy.compat32)
    pagina, archivos = None, {}
    for x in m.walk():
        if x.is_multipart(): continue
        d = x.get_payload(decode=True) or b''
        if x.get_content_type() == 'text/html' and pagina is None:
            pagina, base = d, x.get('Content-Location') or ''
            c = x.get_content_charset()
            if c and not re.search(rb'charset', d[:4096], re.I):
                try: pagina = b'\xef\xbb\xbf' + d.decode(c, 'replace').encode()
                except LookupError: pass
        elif x.get_content_maintype() == 'image':
            lugar = x.get('Content-Location') or ''
            for k in (lugar, (x.get('Content-ID') or '').strip('<> ')):
                if k: archivos[k] = d
    if pagina is None: raise NoSeAbre('El archivo está dañado')
    raiz = base.rpartition('/')[0] + '/'
    archivos.update({k[len(raiz):]: v for k, v in list(archivos.items()) if len(raiz) > 1 and k.startswith(raiz)})
    return leer(pagina, archivos)
