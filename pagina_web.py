"""Exporta el modelo neutro a HTML (un solo archivo) y a EPUB 3, y a texto simple. Sin GTK."""
import base64, datetime, hashlib, io, re, uuid, zipfile
from html import escape
from documento import contar
from intermedio import (LADOS, LADO_WORD, LETRA, MIME, PARRAFO, Ancla, Campo, Comentario, Corrida, Estilo, Imagen, Nota, Parrafo, Salto, Tabla,
                        a_png, diferencia, limpio, parrafos, tipo_imagen, url_buena)

GENERICA = (('mono', 'monospace'), ('courier', 'monospace'), ('consol', 'monospace'), ('sans', 'sans-serif'), ('times', 'serif'), ('georgia', 'serif'),
            ('garamond', 'serif'), ('cambria', 'serif'), ('serif', 'serif'))
TIPO_OL = {'decimal': '1', 'lowerLetter': 'a', 'upperLetter': 'A', 'lowerRoman': 'i', 'upperRoman': 'I'}
CSS = '''html { background: %s; }
body { max-width: %spt; margin: 2em auto; padding: 0 1em; }
p, h1, h2, h3, h4, h5, h6, li, blockquote { white-space: pre-wrap; tab-size: 4em; overflow-wrap: break-word; }
h1, h2, h3, h4, h5, h6 { font-weight: inherit; }
ul, ol { margin: 0; padding-left: 36pt; }
img { max-width: 100%%; height: auto; }
table { border-collapse: collapse; max-width: 100%%; margin: 4pt 0; }
th { font-weight: inherit; text-align: inherit; }
sup, sub { line-height: 0; }
hr.salto { border: 0; margin: 1em 0; break-after: page; page-break-after: always; }
.linea { display: flex; justify-content: space-between; gap: 1em; }
.notas { margin-top: 2em; border-top: 1px solid #888; padding-top: .5em; }
.nota > p { margin: .2em 0; }
'''


def n(v): return ('%.2f' % v).rstrip('0').rstrip('.') or '0'


def css_letra(d):
    """Lo que no tiene etiqueta propia, como CSS."""
    r = []
    if 'b' in d: r.append('font-weight:' + ('bold' if d['b'] else 'normal'))
    if 'i' in d: r.append('font-style:' + ('italic' if d['i'] else 'normal'))
    if 'u' in d or 'strike' in d: r.append('text-decoration:'
                                           + (' '.join(k for k, v in (('underline', d.get('u')), ('line-through', d.get('strike'))) if v) or 'none'))
    if 'caps' in d: r.append('text-transform:' + ('uppercase' if d['caps'] else 'none'))
    if 'smallCaps' in d: r.append('font-variant:' + ('small-caps' if d['smallCaps'] else 'normal'))
    if 'sz' in d: r.append('font-size:%spt' % n(d['sz']))
    if 'color' in d: r.append('color:#' + (d['color'] or '000000'))
    if 'fondo' in d: r.append('background-color:' + ('#' + d['fondo'] if d['fondo'] else 'transparent'))
    if d.get('fuente'):
        f = re.sub(r'[^\w .-]', '', d['fuente'])
        r.append("font-family:'%s', %s" % (f, next((g for k, g in GENERICA if k in f.lower()), 'sans-serif')))
    return ';'.join(r)


def css_borde(b): return '%spt %s #%s' % (n(max(b[1], .5 if b[0] != 'double' else 2.25)), {'single': 'solid'}.get(b[0], b[0]), b[2]
                                          or '000000') if b else 'none'


def css_parrafo(d, lista=False):
    r = []
    if 'jc' in d: r.append('text-align:' + {'both': 'justify'}.get(d['jc'], d['jc']))
    for k, c in (('antes', 'margin-top'), ('despues', 'margin-bottom'), ('izq', 'margin-left'), ('der', 'margin-right'), ('pri', 'text-indent')):
        if k in d and not (lista and k in ('izq', 'pri')): r.append('%s:%spt' % (c, n(d[k])))
    if 'linea' in d: r.append('line-height:' + ('%spt' % n(d['linea'][1]) if isinstance(d['linea'], tuple) else n(d['linea'] * 1.17)))
    if 'sombra' in d: r.append('background-color:' + ('#' + d['sombra'] if d['sombra'] else 'transparent'))
    if 'bordes' in d:
        b = {x[0]: x[1:] for x in d['bordes']}
        r += ['border-%s:%s' % (LADO_WORD[l], css_borde(b.get(l))) for l in LADOS if l in b or not b]
    return ';'.join(r)


def sin_numeros(bloques):
    """Un encabezado o pie sin los trozos que llevan el número de página: aquí no hay hojas. [[partes de cada trozo]]"""
    r = []
    for p in parrafos(bloques):
        trozos = [[]]
        for x in p.partes:
            if isinstance(x, Corrida):
                for i, t in enumerate(x.texto.split('\t')):
                    if i: trozos.append([])
                    if t: trozos[-1].append(Corrida(t, x.f, x.url))
            else: trozos[-1].append(x)
        trozos = [[] if any(isinstance(x, Campo) for x in t) else t for t in trozos]
        if any(trozos): r.append((p, trozos))
    return r


class Escritor:
    """Párrafos y tablas como HTML; las imágenes las coloca `foto(datos, tipo)`, que devuelve su dirección."""
    def __init__(s, doc, foto):
        s.doc, s.foto = doc, foto
        s.notas, s.clases, s.ids = [], {}, {}
        s.lugar = lambda ancla: '#' + ancla                   # en un libro el ancla puede estar en otro capítulo
        s.puestas = set()
        for i, k in enumerate(doc.estilos): s.clases[k] = 'e-' + (re.sub('[^a-z0-9]+', '-', doc.estilos[k].nombre.lower()).strip('-') or 'x') + (''
                if k == 'Normal' else '-%d' % i)

    def css(s):
        h, r = s.doc.hoja, []
        r.append(CSS % ('#' + h.fondo if h.fondo else '#FFFFFF', n(h.util)))
        r.append('@page { size: %spt %spt; margin: %spt %spt %spt %spt; }\n' % tuple(n(v) for v in (h.w, h.h, h.arriba, h.der, h.abajo, h.izq)))
        for k, c in s.clases.items():
            e = s.doc.estilos[k]
            p = css_parrafo({**PARRAFO, **e.p, 'bordes': e.p.get('bordes', ())} if e.p.get('bordes')
                            else {x: v for x, v in {**PARRAFO, **e.p}.items() if x != 'bordes'})
            r.append('.%s { %s; %s; }\n' % (c, p, css_letra({**{x: v for x, v in LETRA.items() if x != 'fondo'},
                                                             **{x: v for x, v in e.f.items() if v is not None}})))
        return ''.join(r)

    def ancla(s, nombre):
        if nombre not in s.ids: s.ids[nombre] = 'm%d-%s' % (len(s.ids) + 1, re.sub('[^A-Za-z0-9_-]', '', nombre)[:40])
        return s.ids[nombre]

    # ----- texto -----
    def partes(s, p, partes):
        base = {**LETRA, **s._estilo(p).f}
        r = []
        for x in partes:
            if isinstance(x, Corrida):
                if x.f.get('vanish'): continue
                r.append(s._enlace(x.url, s._texto(x, base)))
            elif isinstance(x, Imagen): r.append(s._enlace(x.url, s._imagen(x)))
            elif isinstance(x, Ancla):
                a = s.ancla(x.nombre)
                if a not in s.puestas:
                    s.puestas.add(a)
                    r.append('<a id="%s"></a>' % a)
            elif isinstance(x, Nota):
                s.notas.append(x)
                k = s._nota(x)
                r.append('<sup><a id="r%s" href="#%s"%s>%s</a></sup>' % (k, k, s.EPUB_REF, s._cuenta(x)))
            elif isinstance(x, Comentario): s.doc.pierde('los comentarios')
        return ''.join(r)

    EPUB_REF = EPUB_NOTA = ''

    @staticmethod
    def _nota(x): return ('f' if x.final else 'n') + str(x.numero)
    @staticmethod
    def _cuenta(x): return contar(x.numero, 'lowerRoman' if x.final else 'decimal')

    def _estilo(s, p): return s.doc.estilos.get(p.estilo) or s.doc.estilos.setdefault('Normal', Estilo('Normal', {}, {}))

    def _enlace(s, url, t):
        u = url_buena(url)
        if not u or not t: return t
        return '<a href="%s">%s</a>' % (escape(s.lugar(s.ancla(u[1:])) if u[0] == '#' else u), t)

    def _texto(s, x, base):
        d = diferencia(x.f, base, LETRA)
        t = escape(limpio(x.texto), quote=False).replace('\n', '<br/>')
        v = d.pop('vert', None)
        etiquetas = [e for k, e in (('b', 'b'), ('i', 'i'), ('u', 'u'), ('strike', 's')) if d.get(k)]
        for k in ('b', 'i', 'u', 'strike'):
            if d.get(k): del d[k]
        c = css_letra(d)
        if c: t = '<span style="%s">%s</span>' % (escape(c), t)
        for e in etiquetas: t = '<%s>%s</%s>' % (e, t, e)
        if v: t = '<{0}>{1}</{0}>'.format('sup' if v == 'superscript' else 'sub', t)
        return t

    def _imagen(s, x):
        d, t = x.datos, tipo_imagen(x.datos)
        if t not in ('png', 'jpg', 'gif', 'svg'):
            d, t = a_png(d), 'png'
        if not d:
            s.doc.pierde('algunas imágenes en formatos que no se ven en la web (EMF, WMF)')
            return escape('[%s]' % (x.alt or 'Imagen'))
        flota = {'left': ';float:left;margin-right:9pt', 'right': ';float:right;margin-left:9pt'}.get(x.lugar['h'][2] if x.lugar and not x.lugar['detras']
                else '', '')
        return '<img src="%s" alt="%s" style="width:%spt%s"/>' % (escape(s.foto(d, t)), escape(x.alt), n(x.w), flota)

    # ----- bloques -----
    def bloques(s, bloques):
        r, abiertas, i = [], [], 0          # listas abiertas: (id, etiqueta)
        def cierra(hasta):
            while len(abiertas) > hasta: r.append('</li></%s>' % abiertas.pop())
        for i, b in enumerate(bloques):
            if isinstance(b, Tabla):
                cierra(0)
                r.append(s.tabla(b) + '\n')
                continue
            sig, ant = (bloques[k] if 0 <= k < len(bloques) else None for k in (i + 1, i - 1))
            junto = [b.p.get('contextual') and isinstance(q, Parrafo) and q.estilo == b.estilo for q in (ant, sig)]
            if b.lista and b.lista[0] in s.doc.listas:
                if b.p.get('salto'):
                    cierra(0)
                    r.append('<hr class="salto"/>\n')
                s._elemento(b, abiertas, cierra, r, junto)
                continue
            cierra(0)
            r.append(s.parrafo(b, junto) + '\n')
        cierra(0)
        return ''.join(r)

    def _elemento(s, b, abiertas, cierra, r, junto):
        """Un párrafo de lista: abre o cierra las listas que hagan falta para quedar en su nivel."""
        niv, v = b.lista[1], s.doc.listas[b.lista[0]].niveles[b.lista[1]]
        et = 'ul' if v.formato in ('bullet', 'none') else 'ol'
        cierra(niv + 1)
        if len(abiertas) == niv + 1:
            if abiertas[-1] != et: cierra(niv)
            else: r.append('</li>')
        while len(abiertas) < niv + 1:
            ultima = len(abiertas) == niv
            e = et if ultima else 'ul'
            r.append('<%s>' % e if ultima else '<%s><li style="list-style-type:none">' % e)
            abiertas.append(e)
        marca, at = b.marca, ''
        if et == 'ol': at = ' value="%d"' % b.numero
        c = s._css(b, junto, True)
        if et == 'ol' and v.formato in TIPO_OL and marca == contar(b.numero, v.formato) + '.':
            c.append('list-style-type:' + {'1': 'decimal', 'a': 'lower-alpha', 'A': 'upper-alpha', 'i': 'lower-roman',
                                           'I': 'upper-roman'}[TIPO_OL[v.formato]])
        elif marca in ('•', '◦', '▪'): c.append('list-style-type:' + {'•': 'disc', '◦': 'circle', '▪': 'square'}[marca])
        elif marca: c.append('list-style-type:"%s "' % re.sub(r'[\\"\n<>&]', lambda m: '\\%x ' % ord(m[0]), marca))
        else: c.append('list-style-type:none')
        r.append('<li class="%s"%s style="%s">%s' % (s.clases.get(b.estilo, s.clases.get('Normal', '')), at, escape(';'.join(c)),
                                                     s.partes(b, [x for x in b.partes if not isinstance(x, Salto)])))

    def _css(s, b, junto=(False, False), lista=False):
        e = s._estilo(b)
        d = diferencia(b.p, {**PARRAFO, **e.p}, PARRAFO) if b.p else {}
        if junto[0]: d['antes'] = 0
        if junto[1]: d['despues'] = 0
        c = css_parrafo(d, lista)
        if lista and (e.p.get('izq') or e.p.get('pri')): c = 'margin-left:0;text-indent:0;' + c
        return [c] if c else []

    def parrafo(s, b, junto=(False, False)):
        e = s._estilo(b)
        t = 'h%d' % min(e.titulo, 6) if e.titulo else {'title': 'h1', 'quote': 'blockquote', 'intense quote': 'blockquote'}.get(e.nombre.lower(), 'p')
        c = ';'.join(s._css(b, junto))
        at = ' class="%s"%s%s' % (s.clases.get(b.estilo, s.clases['Normal'] if 'Normal' in s.clases else ''), ' style="%s"' % escape(c) if c else '',
                                  ' dir="rtl"' if b.p.get('rtl') else '')
        r, trozo, primero = ['<hr class="salto"/>\n'] if b.p.get('salto') else [], [], True
        for x in b.partes + [None]:
            if x is not None and not isinstance(x, Salto):
                trozo.append(x)
                continue
            if trozo or (x is None and primero): r.append('<%s%s>%s</%s>' % (t, at, s.partes(b, trozo) or '<br/>', t))
            if x is not None and x.tipo == 'pagina': r.append('<hr class="salto"/>')
            trozo, primero = [], False
        return ''.join(r)

    def tabla(s, t):
        c = 'width:%spt' % n(sum(t.anchos)) + {'center': ';margin-left:auto;margin-right:auto', 'right': ';margin-left:auto;margin-right:0'}.get(t.jc,
                ';margin-left:%spt' % n(t.sangria) if t.sangria > 0 else '')
        tot = sum(t.anchos) or 1
        r = ['<table style="%s"><colgroup>%s</colgroup>' % (c, ''.join('<col style="width:%s%%"/>' % n(a * 100 / tot) for a in t.anchos))]
        cab = 0
        while cab < len(t.filas) - 1 and t.filas[cab].titulo: cab += 1
        if any(x.filas > cab - i for i, f in enumerate(t.filas[:cab]) for x in f.celdas): cab = 0
        for i, f in enumerate(t.filas):
            if i == 0: r.append('<thead>' if cab else '<tbody>')
            elif i == cab: r.append('</thead><tbody>')
            r.append('<tr%s>' % (' style="height:%spt"' % n(f.alto) if f.alto else ''))
            for x in f.celdas:
                st = ['vertical-align:' + {'center': 'middle'}.get(x.valign, x.valign), 'padding:'
                      + ' '.join(n(max(v, 0)) + 'pt' for v in (x.margen[0], x.margen[3], x.margen[2], x.margen[1]))]
                b = [css_borde(x.bordes.get(l)) for l in LADOS]
                if len(set(b)) == 1: st.append('border:' + b[0])
                else: st += ['border-%s:%s' % (LADO_WORD[l], v) for l, v in zip(LADOS, b)]
                if x.fondo: st.append('background-color:#' + x.fondo)
                e = 'th' if i < cab else 'td'
                r.append('<%s%s%s style="%s">%s</%s>' % (e, ' colspan="%d"' % x.cols if x.cols > 1 else '', ' rowspan="%d"' % x.filas if x.filas > 1 else '',
                                                         escape(';'.join(st)), s.bloques(x.bloques).strip(), e))
            r.append('</tr>')
        return ''.join(r) + '</tbody></table>'

    def pie_notas(s):
        """Las notas citadas hasta ahora, cada una con su regreso al texto."""
        r = []
        while s.notas:
            x = s.notas.pop(0)
            k = s._nota(x)
            regreso = '<a href="#r%s">%s.</a> ' % (k, s._cuenta(x))
            c = s.bloques(x.bloques)
            c, van = re.subn(r'^<p([^>]*)>', lambda m: m[0] + regreso, c, count=1)
            r.append('<div class="nota" id="%s"%s>%s%s</div>\n' % (k, s.EPUB_NOTA, '' if van else '<p>%s</p>' % regreso, c))
        return '<section class="notas">\n%s</section>\n' % ''.join(r) if r else ''

    def marginal(s, bloques, tag):
        """Encabezado o pie de página, una sola vez."""
        r = []
        for p, trozos in sin_numeros(bloques or []):
            t = [s.partes(p, x) for x in trozos]
            c = ';'.join(s._css(p))
            r.append('<div class="linea %s"%s>%s</div>' % (s.clases.get(p.estilo, ''), ' style="%s"' % escape(c) if c else '',
                                                           ''.join('<span>%s</span>' % x for x in t)))
        return '<%s>%s</%s>\n' % (tag, ''.join(r), tag) if r else ''


def _titulo(doc, nombre):
    return doc.titulo.strip() or next((p.texto.strip() for p in parrafos(doc.bloques) if p.estilo in doc.estilos
                                       and (doc.estilos[p.estilo].titulo or doc.estilos[p.estilo].nombre.lower() == 'title') and p.texto.strip()),
                                      '') or nombre or 'Documento'


def _idioma(doc): return doc.idioma if re.fullmatch('[A-Za-z]{2,3}(-[A-Za-z0-9]{2,8})*', doc.idioma or '') else 'es'
def _primero(d): return d.get('primera') or d.get('normal')


def html(doc, nombre=''):
    """Los bytes de una página web que no necesita ningún otro archivo."""
    e = Escritor(doc, lambda d, t: 'data:%s;base64,%s' % (MIME[t], base64.b64encode(d).decode()))
    c = e.marginal(_primero(doc.encabezados), 'header') + '<main>\n' + e.bloques(doc.bloques) + '</main>\n' + e.pie_notas() + e.marginal(_primero(doc.pies),
            'footer')
    return ('<!DOCTYPE html>\n<html lang="%s">\n<head>\n<meta charset="utf-8"/>\n<meta name="viewport" content="width=device-width, initial-scale=1"/>\n<title>%s</title>\n<style>\n%s</style>\n</head>\n<body>\n%s</body>\n</html>\n'
            % (_idioma(doc), escape(_titulo(doc, nombre)), e.css(), c)).encode()


# ----- EPUB -----
class EscritorLibro(Escritor):
    EPUB_REF, EPUB_NOTA = ' epub:type="noteref"', ' epub:type="footnote"'


XHTML = ('<?xml version="1.0" encoding="UTF-8"?>\n<!DOCTYPE html>\n<html xmlns="http://www.w3.org/1999/xhtml" xmlns:epub="http://www.idpf.org/2007/ops" lang="{l}" xml:lang="{l}">\n'
         '<head>\n<title>{t}</title>\n<link rel="stylesheet" type="text/css" href="estilo.css"/>\n</head>\n<body>\n{c}</body>\n</html>\n')


def epub(doc, nombre=''):
    """Los bytes de un EPUB 3: un capítulo por cada título 1, con índice (y NCX para lectores viejos)."""
    imagenes, titulo, idioma = {}, _titulo(doc, nombre), _idioma(doc)
    def foto(d, t):
        k = hashlib.sha1(d).hexdigest()
        return imagenes.setdefault(k, ('imagenes/i%d.%s' % (len(imagenes) + 1, t), d, t))[0]
    e = EscritorLibro(doc, foto)
    nivel = lambda b: doc.estilos[b.estilo].titulo if isinstance(b, Parrafo) and b.estilo in doc.estilos and b.texto.strip() else 0
    caps = [[]]
    for b in doc.bloques:
        if nivel(b) == 1 and any(isinstance(x, Tabla) or x.partes for x in caps[-1]): caps.append([])
        caps[-1].append(b)
    donde, entradas, k = {}, [], 0
    for i, c in enumerate(caps):
        for p in parrafos(c, True):
            for x in p.partes:
                if isinstance(x, Ancla): donde.setdefault(e.ancla(x.nombre), i)
        for b in c:
            if nivel(b):
                k += 1
                b.partes.insert(0, Ancla('titulo %d' % k))
                entradas.append((nivel(b), re.sub(r'\s+', ' ', b.marca + ' ' + b.texto).strip(), i, e.ancla('titulo %d' % k)))
    archivos = []
    for i, c in enumerate(caps):
        e.lugar = lambda a, i=i: ('#' if donde.get(a, i) == i else 'cap%d.xhtml#' % (donde[a] + 1)) + a
        t = (e.marginal(_primero(doc.encabezados), 'header') if i == 0 else '') + e.bloques(c) + e.pie_notas() + (e.marginal(_primero(doc.pies), 'footer')
                if i == len(caps) - 1 else '')
        for a in re.findall(r'href="(?:cap\d+\.xhtml)?#(m\d+-[^"]*)"', t):
            if a not in donde: t = re.sub(r'<a href="#%s">(.*?)</a>' % re.escape(a), r'\1', t, flags=re.S)       # enlaces a marcadores que no existen
        archivos.append(('cap%d.xhtml' % (i + 1), XHTML.format(l=idioma, t=escape(next((x[1] for x in entradas if x[2] == i), titulo)), c=t)))
    entradas = entradas or [(1, titulo, 0, '')]
    enlace = lambda x: 'cap%d.xhtml%s' % (x[2] + 1, '#' + x[3] if x[3] else '')
    nav = '<nav epub:type="toc" id="toc" role="doc-toc">\n<h1>Contenido</h1>\n%s\n</nav>\n' % _arbol(entradas, lambda x: '<li><a href="%s">%s</a>'
            % (enlace(x), escape(x[1])), '<ol>', '</ol>', '</li>')
    puntos = iter(range(1, len(entradas) + 1))
    ncx = _arbol(entradas, lambda x: '<navPoint id="p{0}" playOrder="{0}"><navLabel><text>{1}</text></navLabel><content src="{2}"/>'.format(next(puntos),
            escape(x[1]), enlace(x)), '', '', '</navPoint>')
    ident = 'urn:uuid:' + str(uuid.uuid4())
    ahora = datetime.datetime.now(datetime.timezone.utc).strftime('%Y-%m-%dT%H:%M:%SZ')
    man = ['<item id="nav" href="nav.xhtml" media-type="application/xhtml+xml" properties="nav"/>',
           '<item id="ncx" href="toc.ncx" media-type="application/x-dtbncx+xml"/>', '<item id="css" href="estilo.css" media-type="text/css"/>']
    man += ['<item id="c%d" href="%s" media-type="application/xhtml+xml"/>' % (i + 1, a) for i, (a, _) in enumerate(archivos)]
    man += ['<item id="i%d" href="%s" media-type="%s"/>' % (i + 1, a, MIME[t]) for i, (a, _, t) in enumerate(imagenes.values())]
    opf = ('<?xml version="1.0" encoding="UTF-8"?>\n<package xmlns="http://www.idpf.org/2007/opf" version="3.0" unique-identifier="id" xml:lang="{l}">\n<metadata xmlns:dc="http://purl.org/dc/elements/1.1/">\n'
           '<dc:identifier id="id">{i}</dc:identifier>\n<dc:title>{t}</dc:title>\n<dc:language>{l}</dc:language>\n{a}<meta property="dcterms:modified">{h}</meta>\n</metadata>\n<manifest>\n{m}\n</manifest>\n<spine toc="ncx">\n{s}\n</spine>\n</package>\n'
           ).format(l=idioma, i=ident, t=escape(titulo), a='<dc:creator>%s</dc:creator>\n' % escape(doc.autor) if doc.autor.strip() else '', h=ahora,
                    m='\n'.join(man), s='\n'.join('<itemref idref="c%d"/>' % (i + 1) for i in range(len(archivos))))
    toc = ('<?xml version="1.0" encoding="UTF-8"?>\n<ncx xmlns="http://www.daisy.org/z3986/2005/ncx/" version="2005-1" xml:lang="%s">\n<head><meta name="dtb:uid" content="%s"/></head>\n<docTitle><text>%s</text></docTitle>\n<navMap>%s</navMap>\n</ncx>\n'
           % (idioma, ident, escape(titulo), ncx))
    css = re.sub(r'max-width: [\d.]+pt; ', '', re.sub('@page[^\n]*\n', '', e.css()))
    b = io.BytesIO()
    with zipfile.ZipFile(b, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr(zipfile.ZipInfo('mimetype', (2020, 1, 1, 0, 0, 0)), 'application/epub+zip', zipfile.ZIP_STORED)
        z.writestr('META-INF/container.xml', '<?xml version="1.0" encoding="UTF-8"?>\n<container version="1.0" xmlns="urn:oasis:names:tc:opendocument:xmlns:container"><rootfiles><rootfile full-path="OEBPS/libro.opf" media-type="application/oebps-package+xml"/></rootfiles></container>')
        z.writestr('OEBPS/libro.opf', opf)
        z.writestr('OEBPS/toc.ncx', toc)
        z.writestr('OEBPS/nav.xhtml', XHTML.format(l=idioma, t='Contenido', c=nav))
        z.writestr('OEBPS/estilo.css', css)
        for a, t in archivos: z.writestr('OEBPS/' + a, t)
        for a, d, _ in imagenes.values(): z.writestr('OEBPS/' + a, d)
    return b.getvalue()


def _arbol(entradas, poner, abre, cierra, fin):
    """Títulos con su nivel -> listas anidadas; un nivel saltado cuenta como el siguiente."""
    raiz = (None, [])
    pila = [(0, raiz)]
    for x in entradas:
        while pila[-1][0] >= x[0]: pila.pop()
        nodo = (x, [])
        pila[-1][1][1].append(nodo)
        pila.append((x[0], nodo))

    def ver(hijos): return abre + ''.join(poner(x) + (ver(h) if h else '') + fin for x, h in hijos) + cierra if hijos else ''
    return ver(raiz[1])


# ----- texto simple -----
def txt(doc, nombre=''):
    """Texto en UTF-8: las listas con su marca, las tablas separadas con tabuladores y las notas al final."""
    r, notas = [], []

    def linea(partes):
        t = []
        for x in partes:
            if isinstance(x, Corrida):
                if x.f.get('vanish'): continue
                t.append(x.texto.replace('\u00ad', '').replace('\u2011', '-'))
                u = url_buena(x.url)
                if u and u[0] != '#' and x is next((y for y in reversed(partes) if getattr(y, 'url', '') == x.url), x) and re.sub('^(mailto:|https?://)|/$',
                        '', u) not in ''.join(
                        y.texto for y in partes if isinstance(y, Corrida) and y.url == x.url): t.append(' <%s>' % u)
            elif isinstance(x, Imagen): t.append('[Imagen%s]' % (': ' + x.alt if x.alt else ''))
            elif isinstance(x, Nota):
                notas.append(x)
                t.append('[%s]' % Escritor._cuenta(x))
            elif isinstance(x, Salto): t.append('\n')
            elif isinstance(x, Comentario): doc.pierde('los comentarios')
        return ''.join(t)

    def parrafo(p):
        sangria = '    ' * p.lista[1] if p.lista else ''
        t = linea(p.partes)
        return sangria + p.marca + ' ' + t.replace('\n', '\n' + sangria + '  ') if p.lista and p.marca else t

    def ver(bloques):
        for b in bloques:
            if not isinstance(b, Tabla):
                r.append(parrafo(b))
                continue
            for f in b.filas:
                c = []
                for x in f.celdas: c += [' '.join(re.sub(r'\s+', ' ', parrafo(p)).strip() for p in parrafos(x.bloques)).strip()] + [''] * (x.cols - 1)
                r.append('\t'.join(c))

    for p, t in sin_numeros(_primero(doc.encabezados) or []): r.append('\t'.join(linea(x) for x in t).strip())
    if r: r.append('')
    ver(doc.bloques)
    if notas: r.append('')
    while notas:
        x = notas.pop(0)
        a = len(r)
        ver(x.bloques)
        if len(r) == a: r.append('')
        r[a] = '[%s] %s' % (Escritor._cuenta(x), r[a])
    pie = ['\t'.join(linea(x) for x in t).strip() for p, t in sin_numeros(_primero(doc.pies) or [])]
    if pie: r += [''] + pie
    return ('\n'.join(r).rstrip('\n') + '\n').encode('utf-8')
