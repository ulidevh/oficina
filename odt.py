"""Leer y escribir OpenDocument de texto (.odt) con el modelo neutro. Sin GTK y sin programas externos."""
import functools, io, re, zipfile
from html import escape
from lxml import etree
from intermedio import (LADOS, LADO_WORD, LETRA, MAX_CELDAS, MIME, PARRAFO, Ancla, Campo, Celda, Comentario, Corrida, Doc, Estilo, Fila, Imagen,
                        Lista, Nivel, NoSeAbre, Nota, Parrafo, SIMBOLOS, Salto, Tabla, Zip, a_png, agrega, color, diferencia, leer_xml, limpio, numerar,
                        puntos_de,
                        recortar, rejilla, sin_espacio, tipo_imagen, url_buena)

U = 'urn:oasis:names:tc:opendocument:xmlns:'
NS = {'office': U + 'office:1.0', 'style': U + 'style:1.0', 'text': U + 'text:1.0', 'table': U + 'table:1.0', 'draw': U + 'drawing:1.0', 'fo': U
      + 'xsl-fo-compatible:1.0',
      'svg': U + 'svg-compatible:1.0', 'xlink': 'http://www.w3.org/1999/xlink', 'dc': 'http://purl.org/dc/elements/1.1/', 'meta': U + 'meta:1.0', 'number': U
      + 'datastyle:1.0'}
ESPACIOS = ' '.join('xmlns:%s="%s"' % x for x in NS.items())
TIPO = 'application/vnd.oasis.opendocument.text'
GENERADOR = 'Oficina'

# Nombres de estilo: el de Word <-> el de OpenDocument
NOMBRES = {'normal': 'Standard', 'title': 'Title', 'subtitle': 'Subtitle', 'quote': 'Quotations', 'body text': 'Text body',
           'list paragraph': 'List Paragraph', 'header': 'Header',
           'footer': 'Footer', 'footnote text': 'Footnote', 'endnote text': 'Endnote', 'caption': 'Caption',
           **{'heading %d' % i: 'Heading %d' % i for i in range(1, 10)}}
DE_ODT = {v.lower(): k for k, v in NOMBRES.items()}
FORMATO = {'decimal': '1', 'lowerLetter': 'a', 'upperLetter': 'A', 'lowerRoman': 'i', 'upperRoman': 'I', 'decimalZero': '1', 'none': ''}
DE_FORMATO = {'1': 'decimal', 'a': 'lowerLetter', 'A': 'upperLetter', 'i': 'lowerRoman', 'I': 'upperRoman', '': 'none'}
REL_H = {'page': 'page', 'margin': 'page-content', 'leftMargin': 'page-start-margin', 'rightMargin': 'page-end-margin', 'column': 'paragraph',
         'character': 'char'}
REL_V = {'page': 'page', 'margin': 'page-content', 'paragraph': 'paragraph', 'line': 'line', 'topMargin': 'page', 'bottomMargin': 'page'}


@functools.cache
def q(n):
    p, _, x = n.partition(':')
    return '{%s}%s' % (NS[p], x)


def pt(v): return ('%.3f' % v).rstrip('0').rstrip('.') + 'pt'


# ----------------------------------------------------------------------------------------------------------------- escribir
def props_letra(d):
    r = {}
    for s in ('', '-asian', '-complex'):
        o = 'fo:' if not s else 'style:'
        if 'b' in d: r[o + 'font-weight' + s] = 'bold' if d['b'] else 'normal'
        if 'i' in d: r[o + 'font-style' + s] = 'italic' if d['i'] else 'normal'
        if 'sz' in d: r[o + 'font-size' + s] = pt(d['sz'])
        if d.get('fuente'): r['style:font-name' + s] = d['fuente']
    if 'u' in d:
        r['style:text-underline-style'] = 'solid' if d['u'] else 'none'
        if d['u']: r.update({'style:text-underline-width': 'auto', 'style:text-underline-color': 'font-color'})
    if 'strike' in d:
        r['style:text-line-through-style'] = 'solid' if d['strike'] else 'none'
        if d['strike']: r['style:text-line-through-type'] = 'single'
    if 'caps' in d: r['fo:text-transform'] = 'uppercase' if d['caps'] else 'none'
    if 'smallCaps' in d: r['fo:font-variant'] = 'small-caps' if d['smallCaps'] else 'normal'
    if 'vanish' in d: r['text:display'] = 'none' if d['vanish'] else 'true'
    if 'color' in d:
        r['fo:color'] = '#' + (d['color'] or '000000').lower()
        r['style:use-window-font-color'] = 'false' if d['color'] else 'true'
        if not d['color']: del r['fo:color']
    if 'fondo' in d: r['fo:background-color'] = '#' + d['fondo'].lower() if d['fondo'] else 'transparent'
    if 'vert' in d: r['style:text-position'] = {'superscript': 'super 58%', 'subscript': 'sub 58%'}.get(d['vert'], '0% 100%')
    return r


def borde(b): return '%s %s #%s' % (pt(max(b[1], .05)), {'single': 'solid'}.get(b[0], b[0]), (b[2] or '000000').lower()) if b else 'none'


def props_parrafo(d, p):
    """(atributos, hijos) de style:paragraph-properties con lo que cambia."""
    r, h = {}, ''
    if 'jc' in d or 'rtl' in d: r['fo:text-align'] = {'both': 'justify'}.get(p.get('jc'), p.get('jc') or 'left')
    for k, n in (('antes', 'top'), ('despues', 'bottom'), ('izq', 'left'), ('der', 'right')):
        if k in d: r['fo:margin-' + n] = pt(d[k])
    if 'pri' in d: r.update({'fo:text-indent': pt(d['pri']), 'style:auto-text-indent': 'false'})
    if 'linea' in d:
        l = d['linea']
        if not isinstance(l, tuple): r['fo:line-height'] = '%d%%' % round(l * 100)
        else: r['fo:line-height' if l[0] == 'exacto' else 'style:line-height-at-least'] = pt(l[1])
    if 'sombra' in d: r['fo:background-color'] = '#' + d['sombra'].lower() if d['sombra'] else 'transparent'
    if 'bordes' in d:
        b = {x[0]: x[1:] for x in d['bordes']}
        for l in LADOS: r['fo:border-' + LADO_WORD[l]] = borde(b.get(l))
        if b: r['fo:padding'] = '1pt'
    if 'salto' in d: r['fo:break-before'] = 'page' if d['salto'] else 'auto'
    if 'junto' in d: r['fo:keep-with-next'] = 'always' if d['junto'] else 'auto'
    if 'contextual' in d: r['style:contextual-spacing'] = 'true' if d['contextual'] else 'false'
    if 'rtl' in d: r['style:writing-mode'] = 'rl-tb' if d['rtl'] else 'lr-tb'
    if 'tabs' in d:
        r['style:tab-stop-distance'] = '36pt'
        h = '<style:tab-stops>%s</style:tab-stops>' % ''.join('<style:tab-stop%s/>'
                                                              % atr({'style:position': pt(t[0] - (0 if not p.get('izq') else p['izq'])),
                                                                     'style:type': {'decimal': 'char'}.get(t[1], t[1]),
                                                              'style:char': ',' if t[1] == 'decimal' else None,
                                                                     'style:leader-style': {'.': 'dotted', '-': 'dash', '_': 'solid'}.get(t[2]),
                                                                     'style:leader-text': t[2] or None}) for t in d['tabs'])
    return r, h


def atr(d): return ''.join(' %s="%s"' % (k, escape(limpio(str(v)))) for k, v in d.items() if v is not None)


class _Escritor:
    def __init__(s, doc):
        s.doc, s.autos, s.cuerpo_autos = doc, {}, []         # estilos automáticos: (familia, contenido) -> nombre
        s.imagenes, s.fuentes = {}, set()
        s.n = s.n_tabla = s.n_img = s.n_nota = 0
        s.nombres = {}
        for k, e in doc.estilos.items():
            b = c = NOMBRES.get(e.nombre.lower(), e.nombre) or 'Estilo'
            i = 1
            while c.lower() in {x.lower() for x in s.nombres.values()}: i, c = i + 1, '%s %d' % (b, i + 1)
            s.nombres[k] = c
        s.listas, s.primero = {k: 'L%d' % (i + 1) for i, k in enumerate(doc.listas)}, True

    @staticmethod
    def id(n):
        """El nombre como identificador XML: ODF escribe los demás caracteres como _20_."""
        t = ''.join(c if c.isalnum() or c in '-.' else '_%x_' % ord(c) for c in limpio(n))
        return t if t and (t[0].isalpha() or t[0] == '_') else '_' + t

    def auto(s, familia, cuerpo, padre=None, extra='', prefijo=None):
        k = familia, cuerpo, padre, extra
        if k not in s.autos:
            s.autos[k] = '%s%d' % (prefijo or {'paragraph': 'P', 'text': 'T', 'graphic': 'fr'}.get(familia, 'X'), len(s.autos) + 1)
            s.cuerpo_autos.append('<style:style style:name="%s" style:family="%s"%s%s>%s</style:style>'
                                  % (s.autos[k], familia, ' style:parent-style-name="%s"' % padre if padre else '', extra, cuerpo))
        return s.autos[k]

    # ----- texto -----
    def texto(s, t):
        """Espacios repetidos, tabuladores y renglones con sus etiquetas."""
        r = []
        for x in re.split('(\t|\n|  +|^ | $)', limpio(t)):
            if not x: continue
            if x == '\t': r.append('<text:tab/>')
            elif x == '\n': r.append('<text:line-break/>')
            elif not x.strip(' '): r.append('<text:s text:c="%d"/>' % len(x))
            else: r.append(escape(x, quote=False))
        return ''.join(r)

    def _span(s, f, base, t):
        d = diferencia({**LETRA, **f}, base, LETRA)
        if d.get('fuente'): s.fuentes.add(d['fuente'])
        c = props_letra(d)
        return '<text:span text:style-name="%s">%s</text:span>' % (s.auto('text', '<style:text-properties%s/>' % atr(c)), t) if c else t

    def partes(s, partes, base):
        r = []
        for x in partes:
            u = url_buena(getattr(x, 'url', ''))
            if isinstance(x, Corrida): t = s._span(x.f, base, s.texto(x.texto))
            elif isinstance(x, Imagen): t = s.imagen(x)
            elif isinstance(x, Campo): t = s._span(x.f, base, '<text:page-number text:select-page="current">1</text:page-number>' if x.tipo == 'pagina'
                                                   else '<text:page-count>1</text:page-count>')
            elif isinstance(x, Ancla): t = '<text:bookmark text:name="%s"/>' % escape(x.nombre)
            elif isinstance(x, Comentario): t = '<office:annotation><dc:creator>%s</dc:creator>%s</office:annotation>' % (escape(x.autor),
                    ''.join('<text:p>%s</text:p>' % s.texto(l) for l in x.texto.split('\n')))
            elif isinstance(x, Nota):
                s.n_nota += 1
                c = 'endnote' if x.final else 'footnote'
                t = '<text:note text:id="ftn%d" text:note-class="%s"><text:note-citation>%s</text:note-citation><text:note-body>%s</text:note-body></text:note>' % (s.n_nota, c, x.numero, re.sub('(<text:p[^>]*[^/]>)', r'\1<text:s/>', s.bloques(x.bloques), count=1) or '<text:p/>')
            else: t = ''
            r.append('<text:a xlink:type="simple" xlink:href="%s">%s</text:a>' % (escape(u), t) if u and t else t)
        return ''.join(r)

    def imagen(s, x):
        d, t = x.datos, tipo_imagen(x.datos)
        if not t: d, t = a_png(d), 'png'
        if not d:
            s.doc.pierde('algunas imágenes en un formato desconocido')
            return ''
        a = s.imagenes.setdefault(d, 'Pictures/%d.%s' % (len(s.imagenes) + 1, t))
        s.n_img += 1
        g, c, ancla = {'fo:padding': '0pt', 'fo:border': 'none'}, {}, 'as-char'
        if x.lugar:
            ancla = 'char'
            (rh, dx, ah), (rv, dy, av), detras = x.lugar['h'], x.lugar['v'], x.lugar.get('detras')
            g.update({'style:horizontal-rel': REL_H.get(rh, 'paragraph'), 'style:horizontal-pos': ah if ah in ('left', 'center', 'right') else 'from-left',
                      'style:vertical-rel': REL_V.get(rv, 'paragraph'),
                      'style:vertical-pos': {'center': 'middle'}.get(av, av) if av in ('top', 'center', 'bottom') else 'from-top',
                      'style:wrap': 'run-through' if detras else 'parallel', 'style:flow-with-text': 'false'})
            if detras: g['style:run-through'] = 'background'
            if rv == 'bottomMargin': dy += s.doc.hoja.h - s.doc.hoja.abajo
            c = {'svg:x': pt(dx) if g['style:horizontal-pos'] == 'from-left' else None, 'svg:y': pt(dy) if g['style:vertical-pos'] == 'from-top' else None}
        else: g.update({'style:vertical-pos': 'top', 'style:vertical-rel': 'baseline'})
        e = s.auto('graphic', '<style:graphic-properties%s/>' % atr(g))
        return '<draw:frame%s><draw:image xlink:href="%s" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/>%s</draw:frame>' % (
            atr({'draw:style-name': e, 'draw:name': 'Imagen %d' % s.n_img, 'text:anchor-type': ancla, **c, 'svg:width': pt(max(x.w, 1)),
                 'svg:height': pt(max(x.h, 1)), 'draw:z-index': s.n_img}), a, '<svg:desc>%s</svg:desc>' % escape(x.alt) if x.alt else '')

    # ----- bloques -----
    def bloques(s, bloques):
        r, abiertas = [], []
        def cierra(hasta):
            while len(abiertas) > hasta:
                abiertas.pop()
                r.append('</text:list-item></text:list>')
        ult = None                  # lista abierta
        for b in bloques:
            if isinstance(b, Tabla):
                cierra(0)
                r.append(s.tabla(b))
                continue
            if b.lista and b.lista[0] in s.listas:
                i, niv = b.lista
                if ult != i: cierra(0)
                if len(abiertas) > niv:
                    cierra(niv + 1)
                    r.append('</text:list-item>')
                    nueva = False
                else: nueva = True
                while len(abiertas) < niv + 1:
                    r.append('<text:list%s>' % (' text:style-name="%s"' % s.listas[i] if not abiertas else ''))
                    if len(abiertas) < niv: r.append('<text:list-item>')
                    abiertas.append(0)
                v = s.doc.listas[i].niveles[niv]
                salta = v.formato not in ('bullet', 'none') and b.numero != (v.inicio if nueva else s.cuenta + 1 if s.nivel == niv else s.cuentas.get(niv, 0)
                                                                             + 1)
                r.append('<text:list-item%s>' % (' text:start-value="%d"' % b.numero if salta else ''))
                if nueva or s.nivel > niv: s.cuentas = {k: x for k, x in getattr(s, 'cuentas', {}).items() if k <= niv}
                s.cuenta, s.nivel, ult = b.numero, niv, i
                s.cuentas[niv] = b.numero
                r.append(s.parrafo(b))
                continue
            cierra(0)
            ult = None
            r.append(s.parrafo(b))
        cierra(0)
        return ''.join(r)

    nivel, cuenta, cuentas = 0, 0, {}

    def parrafo(s, b):
        """Un párrafo; los saltos de hoja de en medio lo parten."""
        e = s.doc.estilos.get(b.estilo) or s.doc.estilos['Normal']
        p, base, estilo = {**PARRAFO, **e.p, **b.p}, {**LETRA, **e.f}, s.nombres.get(b.estilo, 'Standard')
        trozos = [[]]
        for x in b.partes:
            if isinstance(x, Salto): trozos += [x, []]
            else: trozos[-1].append(x)
        r, salto = [], None
        for i, t in enumerate(trozos):
            if isinstance(t, Salto):
                salto = t.tipo
                continue
            if not t and i == 0 and len(trozos) > 1: continue
            d = diferencia(p, {**PARRAFO, **e.p}, PARRAFO)
            if b.lista: d.update(izq=p['izq'], pri=p['pri'])       # si no, manda la sangría de la lista
            if i: d.pop('salto', None)
            a, h = props_parrafo(d, p)
            if salto: a['fo:break-before'] = 'page' if salto == 'pagina' else 'column'
            master = ''
            if s.primero:
                s.primero = False
                master = ' style:master-page-name="Standard"'
            n = s.auto('paragraph', '<style:paragraph-properties%s>%s</style:paragraph-properties>' % (atr(a), h) if a or h else '', s.id(estilo),
                       master) if a or h or master else s.id(estilo)
            c = s.partes(t, base)
            r.append('<text:h text:style-name="%s" text:outline-level="%d">%s</text:h>' % (n, e.titulo, c) if e.titulo
                     else '<text:p text:style-name="%s">%s</text:p>' % (n, c))
            salto = None
        if salto:          # el salto era lo último: lo que sigue empieza en otra hoja
            n = s.auto('paragraph', '<style:paragraph-properties fo:break-before="%s"/>' % ('page' if salto == 'pagina' else 'column'), s.id(estilo))
            r.append('<text:p text:style-name="%s"/>' % n)
        return ''.join(r)

    def tabla(s, t):
        s.n_tabla += 1
        n = 'Tabla%d' % s.n_tabla
        ancho = sum(t.anchos)
        libre = s.doc.hoja.util - ancho
        pr = {'style:width': pt(ancho), 'table:align': {'center': 'center', 'right': 'right'}.get(t.jc, 'margins' if abs(libre) < 1 and not t.sangria
                else 'left'), 'table:border-model': 'collapsing'}
        if t.jc == 'left' and t.sangria: pr['fo:margin-left'] = pt(t.sangria)
        extra = ''
        if s.primero: s.primero, extra = False, ' style:master-page-name="Standard"'
        e = s.auto('table', '<style:table-properties%s/>' % atr(pr), None, extra, 'Ta')
        r = ['<table:table table:name="%s" table:style-name="%s">' % (n, e)]
        for a in t.anchos: r.append('<table:table-column table:style-name="%s"/>'
                                    % s.auto('table-column', '<style:table-column-properties style:column-width="%s"/>' % pt(a), None, '', 'Co'))
        lugar, ocupa = rejilla(t)
        empieza = {(i, c): x for x, i, c in lugar}
        cab = 0
        while cab < len(t.filas) and t.filas[cab].titulo: cab += 1
        for i, f in enumerate(t.filas):
            if cab and i == 0: r.append('<table:table-header-rows>')
            fe = s.auto('table-row', '<style:table-row-properties style:min-row-height="%s"/>' % pt(f.alto), None, '', 'Fi') if f.alto else None
            r.append('<table:table-row%s>' % atr({'table:style-name': fe}))
            for c in range(len(t.anchos)):
                x = empieza.get((i, c))
                if x is None:
                    r.append('<table:covered-table-cell/>' if (i, c) in ocupa else '<table:table-cell><text:p/></table:table-cell>')
                    continue
                m = x.margen
                cp = {'style:vertical-align': {'center': 'middle'}.get(x.valign, x.valign), 'fo:background-color': '#' + x.fondo.lower() if x.fondo else None,
                      **{'fo:padding-' + LADO_WORD[l]: pt(max(v, 0)) for l, v in zip(LADOS, m)},
                      **{'fo:border-' + LADO_WORD[l]: borde(x.bordes.get(l)) for l in LADOS}}
                ce = s.auto('table-cell', '<style:table-cell-properties%s/>' % atr(cp), None, '', 'Ce')
                r.append('<table:table-cell%s>%s</table:table-cell>'
                         % (atr({'table:style-name': ce, 'table:number-columns-spanned': x.cols if x.cols > 1 or x.filas > 1 else None,
                                                                            'table:number-rows-spanned': x.filas if x.cols > 1 or x.filas > 1 else None,
                                 'office:value-type': 'string'}), s.bloques(x.bloques) or '<text:p/>'))
            r.append('</table:table-row>')
            if cab and i == cab - 1: r.append('</table:table-header-rows>')
        return ''.join(r) + '</table:table>'

    # ----- estilos -----
    def estilos(s):
        r = []
        n = s.doc.estilos['Normal']
        for k, e in s.doc.estilos.items():
            p, f = {**PARRAFO, **e.p}, {**LETRA, **e.f}
            base = ({}, {}) if e is n else ({**PARRAFO, **n.p}, {**LETRA, **n.f})
            a, h = props_parrafo(p if e is n else diferencia(p, base[0], PARRAFO), p)
            l = props_letra({x: v for x, v in f.items() if v is not None} if e is n else diferencia(f, base[1], LETRA))
            if f['fuente']: s.fuentes.add(f['fuente'])
            r.append('<style:style%s><style:paragraph-properties%s>%s</style:paragraph-properties><style:text-properties%s/></style:style>' % (
                atr({'style:name': s.id(s.nombres[k]), 'style:display-name': s.nombres[k], 'style:family': 'paragraph', 'style:parent-style-name': None
                     if e is n else 'Standard',
                     'style:default-outline-level': e.titulo or None, 'style:class': 'text'}), atr(a), h, atr(l)))
        r.sort(key=lambda x: 'style:name="Standard"' not in x)
        return ''.join(r)

    def listas_xml(s):
        r = []
        for k, l in s.doc.listas.items():
            r.append('<text:list-style style:name="%s">' % s.listas[k])
            for i, v in enumerate(l.niveles[:9]):
                pos = ('<style:list-level-properties text:list-level-position-and-space-mode="label-alignment"><style:list-level-label-alignment text:label-followed-by="listtab" fo:text-indent="%s" fo:margin-left="%s"/>'
                       '</style:list-level-properties>' % (pt(v.pri), pt(v.izq)))
                if v.formato == 'bullet': r.append('<text:list-level-style-bullet text:level="%d" text:bullet-char="%s">%s</text:list-level-style-bullet>'
                                                   % (i + 1, escape((limpio(v.texto) or '•')[:1]), pos))
                else:
                    m = list(re.finditer(r'%(\d)', v.texto))
                    num = {'style:num-format': FORMATO.get(v.formato, '1'), 'text:start-value': max(v.inicio, 0) if v.inicio != 1 else None}
                    if m: num.update({'style:num-prefix': v.texto[:m[0].start()] or None, 'style:num-suffix': v.texto[m[-1].end():] or None,
                                      'text:display-levels': len(m) if len(m) > 1 else None})
                    else: num.update({'style:num-format': '', 'style:num-prefix': v.texto or None})
                    r.append('<text:list-level-style-number text:level="%d"%s>%s</text:list-level-style-number>' % (i + 1, atr(num), pos))
            r.append('</text:list-style>')
        return ''.join(r)

    def todo(s):
        doc, h = s.doc, s.doc.hoja
        doc.estilos.setdefault('Normal', Estilo('Normal', {}, {}))
        estilos = s.estilos()
        cuerpo = s.bloques(doc.bloques)
        autos, s.autos, s.cuerpo_autos, s.primero = ''.join(s.cuerpo_autos), {}, [], False
        master = []
        for d, n, k, tag in ((doc.encabezados, 'header', 'normal', 'header'), (doc.encabezados, 'header', 'pares', 'header-left'),
                             (doc.encabezados, 'header', 'primera', 'header-first'),
                             (doc.pies, 'footer', 'normal', 'footer'), (doc.pies, 'footer', 'pares', 'footer-left'),
                             (doc.pies, 'footer', 'primera', 'footer-first')):
            if k in d or k == 'normal' and d: master.append('<style:{0}>{1}</style:{0}>'.format(tag, s.bloques(d.get(k) or [Parrafo()])))
        # en ODF el margen de la hoja llega hasta el encabezado, y el resto es alto del encabezado
        arriba, abajo = min(h.enc, h.arriba) if doc.encabezados else h.arriba, min(h.pie, h.abajo) if doc.pies else h.abajo
        zona = lambda tag, si, alto, m: '<style:%s-style>%s</style:%s-style>' % (tag,
                '<style:header-footer-properties fo:min-height="%s" fo:margin-%s="0pt" style:dynamic-spacing="true"/>' % (pt(max(alto, 0)), m) if si else '',
                        tag)
        hoja = ('<style:page-layout style:name="Hoja"><style:page-layout-properties%s>%s</style:page-layout-properties>%s%s</style:page-layout>' % (
            atr({'fo:page-width': pt(h.w), 'fo:page-height': pt(h.h), 'style:print-orientation': 'landscape' if h.w > h.h else 'portrait',
                 'fo:margin-top': pt(arriba), 'fo:margin-bottom': pt(abajo), 'fo:margin-left': pt(h.izq),
                 'fo:margin-right': pt(h.der), 'fo:background-color': '#' + h.fondo.lower() if h.fondo else None}),
            '<style:columns fo:column-count="%d" fo:column-gap="35.4pt"/>' % h.columnas if h.columnas > 1 else '',
                    zona('header', doc.encabezados, h.arriba - arriba, 'bottom'), zona('footer', doc.pies, h.abajo - abajo, 'top')))
        fuentes = '<office:font-face-decls>%s</office:font-face-decls>' % ''.join('<style:font-face%s/>'
                % atr({'style:name': f, 'svg:font-family': "'%s'" % f.replace("'", '')}) for f in sorted(s.fuentes))
        idioma, _, pais = (doc.idioma or 'es-MX').partition('-')
        xml = '<?xml version="1.0" encoding="UTF-8"?>\n<office:document-%s ' + ESPACIOS + ' office:version="1.3">%s</office:document-%s>'
        styles = xml % ('styles', fuentes + '<office:styles><style:default-style style:family="paragraph"><style:paragraph-properties style:tab-stop-distance="36pt"/><style:text-properties%s/></style:default-style>'
                        % atr({'style:use-window-font-color': 'true', 'fo:language': idioma, 'fo:country': pais or 'none'})
                        + '<style:default-style style:family="graphic"/>' + estilos
                        + '<text:notes-configuration text:note-class="footnote" style:num-format="1" text:start-value="0" text:footnotes-position="page" text:start-numbering-at="document"/>'
                        '<text:notes-configuration text:note-class="endnote" style:num-format="i" text:start-value="0"/></office:styles><office:automatic-styles>' + ''.join(s.cuerpo_autos) + s.listas_xml() + hoja +
                        '</office:automatic-styles><office:master-styles><style:master-page style:name="Standard" style:page-layout-name="Hoja">'
                        + ''.join(master) + '</style:master-page></office:master-styles>', 'styles')
        content = xml % ('content', fuentes + '<office:automatic-styles>' + autos + s.listas_xml() + '</office:automatic-styles><office:body><office:text>'
                         + cuerpo + '</office:text></office:body>', 'content')
        meta = xml % ('meta', '<office:meta><meta:generator>%s</meta:generator>%s%s</office:meta>'
                      % (GENERADOR, '<dc:title>%s</dc:title>' % escape(doc.titulo) if doc.titulo else '',
                                                                                                      '<dc:creator>%s</dc:creator>' % escape(doc.autor)
                         if doc.autor else ''), 'meta')
        archivos = [('content.xml', 'text/xml', content.encode()), ('styles.xml', 'text/xml', styles.encode()), ('meta.xml', 'text/xml', meta.encode())]
        archivos += [(a, MIME[a.rsplit('.', 1)[1]], d) for d, a in s.imagenes.items()]
        man = ('<?xml version="1.0" encoding="UTF-8"?>\n<manifest:manifest xmlns:manifest="%smanifest:1.0" manifest:version="1.3"><manifest:file-entry manifest:full-path="/" manifest:version="1.3" manifest:media-type="%s"/>%s</manifest:manifest>'
               % (U, TIPO, ''.join('<manifest:file-entry manifest:full-path="%s" manifest:media-type="%s"/>' % x[:2] for x in archivos)))
        b = io.BytesIO()
        with zipfile.ZipFile(b, 'w', zipfile.ZIP_DEFLATED) as z:
            z.writestr(zipfile.ZipInfo('mimetype', (2020, 1, 1, 0, 0, 0)), TIPO, zipfile.ZIP_STORED)
            for a, _, d in archivos: z.writestr(a, d)
            z.writestr('META-INF/manifest.xml', man)
        return b.getvalue()


def escribir(doc, nombre=''):
    """Doc -> los bytes de un .odt."""
    return _Escritor(doc).todo()


# ----------------------------------------------------------------------------------------------------------------- leer
LARGO = {'pt': 1, 'cm': 72 / 2.54, 'mm': 72 / 25.4, 'in': 72, 'inch': 72, 'pc': 12, 'px': .75}


def medida(t, base=None):
    """'2.5cm' -> puntos; un porcentaje usa `base`; None si no se entiende."""
    m = re.fullmatch(r'\s*(-?[\d.]+)\s*(pt|cm|mm|inch|in|pc|px|%)\s*', t or '')
    try: v = float(m[1])
    except (TypeError, ValueError): return None
    if m[2] == '%': return v * base / 100 if base is not None else None
    v *= LARGO[m[2]]
    return round(v, 2) if abs(v) < 20000 else None


def entero(e, n, omision=1, tope=10 ** 6):
    try: return min(max(int(e.get(q(n), omision)), 0), tope)
    except ValueError: return omision


def _borde(t):
    """'0.5pt solid #000000' -> (tipo, grosor, color) o None."""
    if not t or t.strip() in ('none', 'hidden'): return None
    g = next((medida(x) for x in t.split() if medida(x) is not None), .75)
    k = next((x for x in t.split() if x in ('solid', 'double', 'dotted', 'dashed', 'dash-dot', 'dash-dot-dot', 'groove', 'ridge', 'inset', 'outset')),
             'solid')
    return {'double': 'double', 'dotted': 'dotted', 'dashed': 'dashed', 'dash-dot': 'dashed', 'dash-dot-dot': 'dashed'}.get(k, 'single'), max(g,
            .25), next((color(x) for x in t.split() if color(x) and x[0] == '#'), '000000')


def _bordes(a, previos):
    r = dict(previos)
    if a.get(q('fo:border')) is not None: r = {l: _borde(a.get(q('fo:border'))) for l in LADOS}
    for l in LADOS:
        v = a.get(q('fo:border-' + LADO_WORD[l]))
        if v is not None: r[l] = _borde(v)
    return r


class _Lector:
    def __init__(s, datos):
        s.z = Zip(datos)
        man = s.z.leer('META-INF/manifest.xml') or b''
        if b'encryption-data' in man: raise NoSeAbre('El archivo tiene contraseña')
        s.c, s.s = leer_xml(s.z.leer('content.xml')), leer_xml(s.z.leer('styles.xml'))
        if s.c is None or s.c.find(q('office:body') + '/' + q('office:text')) is None: raise NoSeAbre('El archivo no es un documento de texto')
        s.doc, s.celdas, s.sin_nota = Doc(), 0, 0
        s.estilos, s.omision, s.fuentes, s.listas_x, s.hojas, s.masters, s.hechos = {}, {}, {}, {}, {}, {}, {}
        for raiz, propio in ((s.s, 's'), (s.c, 'c')):
            if raiz is None: continue
            for e in raiz.iter(q('style:font-face')):
                f = (e.get(q('svg:font-family')) or '').split(',')[0].strip(' \'"')
                if f: s.fuentes[e.get(q('style:name'))] = f
            for e in raiz.iter(q('style:default-style')): s.omision[e.get(q('style:family'))] = e
            for cont in raiz.findall(q('office:styles')) + raiz.findall(q('office:automatic-styles')):
                clave = propio if cont.tag == q('office:automatic-styles') else ''
                for e in cont:
                    if e.tag == q('style:style'): s.estilos[clave, e.get(q('style:family')), e.get(q('style:name'))] = e
                    elif e.tag == q('text:list-style'): s.listas_x[clave, e.get(q('style:name'))] = e
                    elif e.tag == q('style:page-layout'): s.hojas[e.get(q('style:name'))] = e
            for e in raiz.iter(q('style:master-page')): s.masters[e.get(q('style:name'))] = e
        s.zona = 'c'                                  # de qué archivo son los estilos automáticos
        s.vivas, s.por_id, s.ultima = {}, {}, None    # listas: estilo -> id que se puede continuar

    def _e(s, familia, nombre):
        e = s.estilos.get((s.zona, familia, nombre))
        return e if e is not None else s.estilos.get(('', familia, nombre))

    def cadena(s, familia, nombre):
        """El estilo y sus padres, del más general al propio."""
        r = []
        e = s._e(familia, nombre)
        while e is not None and e not in r and len(r) < 50:
            r.append(e)
            e = s.estilos.get(('', familia, e.get(q('style:parent-style-name'))))
        return r[::-1]

    # ----- propiedades -----
    def _letra(s, e, f):
        a = e.find(q('style:text-properties'))
        if a is None: return
        g = lambda n: a.get(q(n))
        if g('fo:font-weight'): f['b'] = g('fo:font-weight') in ('bold', '600', '700', '800', '900')
        if g('fo:font-style'): f['i'] = g('fo:font-style') in ('italic', 'oblique')
        for n in ('style:text-underline-style', 'style:text-underline-type'):
            if g(n): f['u'] = g(n) != 'none'
        for n in ('style:text-line-through-style', 'style:text-line-through-type'):
            if g(n): f['strike'] = g(n) != 'none'
        if g('fo:text-transform'): f['caps'] = g('fo:text-transform') == 'uppercase'
        if g('fo:font-variant'): f['smallCaps'] = g('fo:font-variant') == 'small-caps'
        if g('text:display'): f['vanish'] = g('text:display') == 'none'
        if g('fo:font-size'):
            v = medida(g('fo:font-size'), f.get('sz') or 12)
            if v and v > 0: f['sz'] = min(v, 1600)
        if g('style:use-window-font-color') == 'true': f['color'] = None          # el negro que escribe junto no cuenta
        elif g('fo:color'): f['color'] = color(g('fo:color'))
        if g('fo:background-color'): f['fondo'] = color(g('fo:background-color'))
        if g('style:text-position'):
            v = g('style:text-position').split()[0]
            n = float(v[:-1]) if re.fullmatch(r'-?[\d.]+%', v) else 0
            f['vert'] = 'superscript' if v == 'super' or n > 0 else 'subscript' if v == 'sub' or n < 0 else None
        if g('style:font-name'): f['fuente'] = s.fuentes.get(g('style:font-name'), g('style:font-name'))
        elif g('fo:font-family'): f['fuente'] = g('fo:font-family').split(',')[0].strip(' \'"')

    def _parrafo(s, e, p):
        a = e.find(q('style:paragraph-properties'))
        if a is None: return
        g = lambda n: a.get(q(n))
        if g('fo:text-align'):
            j = g('fo:text-align')
            rtl = (g('style:writing-mode') or '').startswith('rl') if g('style:writing-mode') else p.get('rtl')
            p['jc'] = {'center': 'center', 'justify': 'both', 'right': 'right', 'left': 'left', 'end': 'left' if rtl else 'right', 'start': 'right' if rtl
                       else 'left'}.get(j, 'left')
        if g('fo:margin'):
            for k in ('antes', 'despues', 'izq', 'der'): p[k] = medida(g('fo:margin'), 0) or 0
        for k, n in (('antes', 'fo:margin-top'), ('despues', 'fo:margin-bottom'), ('izq', 'fo:margin-left'), ('der', 'fo:margin-right'),
                     ('pri', 'fo:text-indent')):
            if g(n):
                p[k] = medida(g(n), p.get(k, 0)) or 0
                if k in ('izq', 'pri'): p['_sangria'] = True
        if g('fo:line-height'):
            v = g('fo:line-height')
            m = re.fullmatch(r'([\d.]+)%', v)
            p['linea'] = 1.0 if v == 'normal' else round(float(m[1]) / 100, 2) if m and m[1].count('.') < 2 else ('exacto', medida(v)) if medida(v) else 1.0
        if g('style:line-height-at-least') and medida(g('style:line-height-at-least')): p['linea'] = 'minimo', medida(g('style:line-height-at-least'))
        if g('fo:background-color'): p['sombra'] = color(g('fo:background-color'))
        if any(k.startswith('{%s}border' % NS['fo']) for k in a.keys()):
            b = _bordes(a, {x[0]: x[1:] for x in p.get('bordes', ())})
            p['bordes'] = tuple((l, *b[l]) for l in LADOS if b.get(l))
        if g('fo:break-before'): p['salto'], p['_columna'] = g('fo:break-before') == 'page', g('fo:break-before') == 'column'
        if g('fo:break-after'): p['_despues'] = g('fo:break-after') == 'page'
        if g('fo:keep-with-next'): p['junto'] = g('fo:keep-with-next') == 'always'
        if g('style:contextual-spacing'): p['contextual'] = g('style:contextual-spacing') == 'true'
        if g('style:writing-mode'): p['rtl'] = g('style:writing-mode').startswith('rl')
        t = a.find(q('style:tab-stops'))
        if t is not None:
            r = []
            for x in t.findall(q('style:tab-stop'))[:60]:
                v = medida(x.get(q('style:position')))
                if v is None: continue
                guia = x.get(q('style:leader-style')) or 'none'
                r.append((v, {'char': 'decimal', 'right': 'right', 'center': 'center'}.get(x.get(q('style:type')), 'left'),
                          {'none': '', 'dotted': '.', 'dash': '-', 'solid': '_'}.get(guia, '.')))
            p['tabs'] = tuple(r)

    def resuelve(s, nombre, familia='paragraph'):
        """(párrafo, letra) de un estilo con todo lo que hereda."""
        k = s.zona, familia, nombre
        if k not in s.hechos:
            p, f = dict(PARRAFO), {**LETRA, 'sz': 12.0, 'fuente': 'Times New Roman'}
            o = s.omision.get('paragraph')
            for e in ([o] if o is not None else []) + s.cadena(familia, nombre):
                s._parrafo(e, p)
                s._letra(e, f)
            if s.relativos and p['tabs'] and p['izq']: p['tabs'] = tuple((round(t[0] + p['izq'], 2), *t[1:]) for t in p['tabs'])
            s.hechos[k] = p, f
        return s.hechos[k]

    def _estilo(s, nombre):
        """Apunta el estilo con nombre del que sale `nombre` y devuelve su clave en el Doc."""
        c = [e for e in s.cadena('paragraph', nombre) if s.estilos.get(('', 'paragraph', e.get(q('style:name')))) is e]
        if not c: return 'Normal'
        n = c[-1].get(q('style:name'))
        if n == 'Standard': return 'Normal'
        if n not in s.doc.estilos:
            v = c[-1].get(q('style:display-name')) or re.sub('_([0-9a-f]{2,4})_', lambda m: chr(int(m[1], 16)), n)
            p, f = s.resuelve(n)
            m = re.fullmatch(r'Heading ([1-9])', v)
            s.doc.estilos[n] = Estilo(DE_ODT.get(v.lower(), v), s._limpia(p), dict(f), int(m[1]) if m else 0)
        return n

    @staticmethod
    def _limpia(p): return {k: v for k, v in p.items() if k in PARRAFO}

    # ----- listas -----
    def _niveles(s, nombre):
        e = s.listas_x.get((s.zona, nombre))
        if e is None: e = s.listas_x.get(('', nombre))
        r = [Nivel('none', '', 1, 18 * (i + 1), -18) for i in range(9)]
        for x in e if e is not None else ():
            i = entero(x, 'text:level') - 1
            if not 0 <= i < 9: continue
            pr = x.find(q('style:list-level-properties'))
            izq, pri = 18 * (i + 1), -18
            if pr is not None:
                l = pr.find(q('style:list-level-label-alignment'))
                if l is not None: izq, pri = medida(l.get(q('fo:margin-left'))) or 0, medida(l.get(q('fo:text-indent'))) or 0
                else:
                    antes, ancho = medida(pr.get(q('text:space-before'))) or 0, medida(pr.get(q('text:min-label-width'))) or 0
                    izq, pri = antes + ancho, -ancho
            if x.tag == q('text:list-level-style-bullet'):
                c = x.get(q('text:bullet-char')) or '•'
                r[i] = Nivel('bullet', SIMBOLOS.get(c, '•' if '\ue000' <= c <= '\uf8ff' else c), 1, izq, pri)
            elif x.tag == q('text:list-level-style-number'):
                f = DE_FORMATO.get(x.get(q('style:num-format'), ''), 'decimal')
                n = min(entero(x, 'text:display-levels'), i + 1)
                t = '.'.join('%%%d' % (k + 1) for k in range(i + 1 - n, i + 1)) if f != 'none' else ''
                r[i] = Nivel(f, limpio(x.get(q('style:num-prefix'), '') + t + x.get(q('style:num-suffix'), '')), entero(x, 'text:start-value'), izq, pri)
            else: r[i] = Nivel('bullet', '•', 1, izq, pri)
        return r

    def _lista_nueva(s, estilo, inicios=None):
        k = 'l%d' % (len(s.doc.listas) + 1)
        g = s.zona, estilo
        if g not in s.vivas: s.vivas[g] = [None, s._niveles(estilo)]
        else: inicios = {0: s.vivas[g][1][0].inicio, **(inicios or {})}
        s.doc.listas[k] = Lista(s.vivas[g][1], '%s-%s' % g, inicios or {})
        s.vivas[g][0] = k
        return k

    def lista(s, e, r, nivel=0, k=None, estilo=None):
        propio = e.get(q('text:style-name'))
        if nivel == 0 or k is None:
            estilo = propio or estilo or ''
            g = s.vivas.get((s.zona, estilo))
            cont = s.por_id.get(e.get(q('text:continue-list')))
            if cont and s.doc.listas[cont].grupo == '%s-%s' % (s.zona, estilo): k = cont
            elif g and e.get(q('text:continue-numbering')) == 'true': k = g[0]
            else: k = s._lista_nueva(estilo)
        elif propio and propio != estilo: k, estilo = s._lista_nueva(propio), propio
        i = e.get('{http://www.w3.org/XML/1998/namespace}id')
        if i: s.por_id[i] = k
        for x in e:
            if x.tag not in (q('text:list-item'), q('text:list-header')): continue
            v = x.get(q('text:start-value'))
            if v and v.isdigit(): k = s._lista_nueva(estilo, {**({0: s._vuelta(r, k)} if nivel else {}), min(nivel, 8): int(v[:6])})
            primero = x.tag == q('text:list-item')
            for h in x:
                if h.tag == q('text:list'): k = s.lista(h, r, nivel + 1, k, estilo)
                elif h.tag in (q('text:p'), q('text:h')):
                    a = len(r)
                    s.parrafo(h, r, (k, min(nivel, 8)), primero)
                    primero = primero and len(r) == a
                else: s.bloque(h, r)
            if i: s.por_id[i] = k
        return k

    @staticmethod
    def _vuelta(r, k):
        """En qué número va el nivel de arriba, para no cambiarlo al empezar de nuevo uno de adentro."""
        n = 0
        for p in reversed(r):
            if not isinstance(p, Parrafo) or not p.lista: break
            if p.lista[1] == 0: n += 1
            if p.lista[0] != k: break
        return n + 1

    # ----- bloques -----
    def bloques(s, cont):
        r = []
        for e in cont: s.bloque(e, r)
        return r

    def bloque(s, e, r):
        t = e.tag
        if t in (q('text:p'), q('text:h')): s.parrafo(e, r)
        elif t == q('text:list'): s.lista(e, r)
        elif t == q('table:table'):
            x = s.tabla(e)
            if x: r.append(x)
        elif t in (q('text:section'), q('text:index-body'), q('text:index-title'), q('text:numbered-paragraph'), q('draw:text-box'), q('text:note-body')):
            for h in e: s.bloque(h, r)
        elif isinstance(t, str) and etree.QName(t).localname in ('table-of-content', 'illustration-index', 'table-index', 'object-index', 'user-index',
                                                                 'alphabetical-index', 'bibliography'):
            b = e.find(q('text:index-body'))
            if b is not None: s.bloque(b, r)
        elif t == q('text:tracked-changes'):
            if len(e): s.doc.pierde('el historial de cambios: queda el texto como está ahora')
        elif t in (q('draw:frame'), q('draw:g'), q('draw:custom-shape'), q('draw:a')):          # anclado a la hoja, fuera de los párrafos
            p = Parrafo('Normal', *map(dict, (s._limpia(s.resuelve('Standard')[0]), s.resuelve('Standard')[1])))
            aparte = []
            s.dentro([e], p.partes, p.f, '', aparte, True)
            if p.partes: r.append(p)
            r += aparte

    def parrafo(s, e, r, lista=None, marca=True):
        n = e.get(q('text:style-name'))
        estilo = s._estilo(n)
        p0, f = s.resuelve(n)
        p = s._limpia(p0)
        if e.tag == q('text:h'):
            i = min(max(entero(e, 'text:outline-level'), 1), 9)
            if not s.doc.estilos.get(estilo, Estilo('', {}, {})).titulo:            # un título que usa otro estilo: que siga siendo título
                x = 'Heading_20_%d' % i
                if estilo == 'Normal' or s._e('paragraph', x) is None: estilo = s._estilo(x) if s._e('paragraph', x) is not None else s._titulo(i)
                else: s.doc.estilos[estilo].titulo = i
        b = Parrafo(estilo, p, dict(f))
        if lista:
            v = s.doc.listas[lista[0]].niveles[lista[1]]
            if not s._propia(n): p['izq'], p['pri'] = v.izq, v.pri
            if marca: b.lista = lista
            else: p['pri'] = 0.0
        if p0.get('_columna'): b.partes.append(Salto('columna'))
        if s.pagina_nueva: p['salto'], s.pagina_nueva = True, False
        aparte = []
        s.dentro([e], b.partes, f, '', aparte, primero=True)
        r.append(b)
        r += aparte
        if p0.get('_despues'): s.pagina_nueva = True
        m = s._master(n)
        if m and any(isinstance(x, Tabla) or x is not b for x in r) and s.zona == 'c': p['salto'] = True
        if m and m != s.hoja_actual and s.zona == 'c':
            if s.hoja_actual is None: s.hoja_actual = m
            else: s.doc.pierde('las hojas con otro tamaño, encabezado o pie: todas quedan como la primera')

    pagina_nueva, hoja_actual, relativos = False, None, True

    def _titulo(s, i):
        k = 'titulo%d' % i
        p, f = s.resuelve('Standard')
        s.doc.estilos.setdefault(k, Estilo('heading %d' % i, s._limpia(p), dict(f), i))
        return k

    def _propia(s, n):
        """Si el párrafo trae su propia sangría, que manda sobre la de la lista."""
        c = s.cadena('paragraph', n)
        for e in reversed(c):
            a = e.find(q('style:paragraph-properties'))
            if a is not None and (a.get(q('fo:margin-left')) or a.get(q('fo:margin')) or a.get(q('fo:text-indent'))): return True
            if e.get(q('style:list-style-name')): return False
        return False

    def _master(s, n):
        e = s._e('paragraph', n)
        return (e.get(q('style:master-page-name')) or None) if e is not None else None

    # ----- texto -----
    def dentro(s, elems, partes, f, url, aparte, primero=False):
        """Lee el contenido de un párrafo; `elems` son las etiquetas que se abren."""
        for e in elems: s._contenido(e, partes, f, url, aparte)
        u = partes[-1] if partes else None                 # los espacios de las orillas no cuentan
        if primero and isinstance(u, Corrida) and s.espacio:
            u.texto = u.texto[:-1]
            if not u.texto: partes.pop()
        if primero: s.espacio = True

    espacio = True          # lo último puesto fue un espacio que se puede juntar con el siguiente

    def _pon(s, t, partes, f, url):
        t = re.sub('[ \t\r\n]+', ' ', t or '')
        if s.espacio and t[:1] == ' ': t = t[1:]
        if not t: return
        s.espacio = t[-1] == ' '
        agrega(partes, t, f, url)

    def _contenido(s, e, partes, f, url, aparte):
        if e.tag in (q('draw:frame'), q('draw:g'), q('draw:custom-shape'), q('draw:a')): return s._hijo(e, partes, f, url, aparte)
        s._pon(e.text, partes, f, url)
        for h in e:
            s._hijo(h, partes, f, url, aparte)
            s._pon(h.tail, partes, f, url)

    def _hijo(s, h, partes, f, url, aparte):
        t = h.tag
        if not isinstance(t, str): return
        n = etree.QName(t).localname
        if t == q('text:span'):
            g = dict(f)
            for x in s.cadena('text', h.get(q('text:style-name'))): s._letra(x, g)
            s._contenido(h, partes, g, url, aparte)
        elif t == q('text:a'): s._contenido(h, partes, f, url_buena(s._direccion(h)) or url, aparte)
        elif t == q('text:s'):
            agrega(partes, ' ' * entero(h, 'text:c', 1, 2000), f, url)
            s.espacio = False
        elif t == q('text:tab'):
            agrega(partes, '\t', f, url)
            s.espacio = False
        elif t == q('text:line-break'):
            agrega(partes, '\n', f, url)
            s.espacio = False
        elif t == q('text:page-number'):
            partes.append(Campo('pagina', f))
            s.espacio = False
        elif t == q('text:page-count'):
            partes.append(Campo('paginas', f))
            s.espacio = False
        elif t in (q('text:bookmark'), q('text:bookmark-start'), q('text:reference-mark'), q('text:reference-mark-start')):
            if h.get(q('text:name')): partes.append(Ancla(limpio(h.get(q('text:name')))))
        elif t == q('text:note'): s._nota(h, partes)
        elif t == q('office:annotation'):
            partes.append(Comentario(limpio(h.findtext(q('dc:creator')) or ''), '\n'.join(limpio(''.join(p.itertext())) for p in h.iter(q('text:p')))))
        elif t == q('draw:a'):
            for x in h: s._hijo(x, partes, f, url_buena(h.get(q('xlink:href'))) or url, aparte)
        elif t == q('draw:frame'): s._marco(h, partes, url, aparte)
        elif n == 'g' or h.tag.startswith('{%s}' % NS['draw']):
            s.doc.pierde('los dibujos y las formas: solo queda su texto')
            for x in h.iter(q('text:p')): aparte += s._aparte([x])
        elif n in ('ruby',): s._contenido(h.find(q('text:ruby-base')), partes, f, url, aparte) if h.find(q('text:ruby-base')) is not None else None
        elif n in ('soft-page-break', 'bookmark-end', 'reference-mark-end', 'annotation-end', 'change', 'change-start', 'change-end', 'tracked-changes',
                   'forms'): pass
        else: s._contenido(h, partes, f, url, aparte)          # fechas, contadores y otros campos: se queda lo que muestran

    @staticmethod
    def _direccion(h):
        u = h.get(q('xlink:href')) or ''
        return re.sub(r'\|(outline|region|table|graphic|text|frame|ole)$', '', u) if u[:1] == '#' else u

    def _aparte(s, elems):
        espacio, s.espacio = s.espacio, True
        r = s.bloques(elems)
        s.espacio = espacio
        return r

    def _nota(s, h, partes):
        b = h.find(q('text:note-body'))
        if b is None or s.sin_nota: return
        s.sin_nota += 1
        partes.append(Nota(sin_espacio(s._aparte(list(b))), h.get(q('text:note-class')) == 'endnote'))
        s.sin_nota -= 1
        s.espacio = False

    def _marco(s, h, partes, url, aparte):
        w, a = medida(h.get(q('svg:width')), s.doc.hoja.util) or 0, medida(h.get(q('svg:height')), s.doc.hoja.h) or 0
        alt = limpio(h.findtext(q('svg:desc')) or h.findtext(q('svg:title')) or '')
        imagenes = h.findall(q('draw:image'))
        if h.find(q('draw:text-box')) is not None:
            for x in h.findall(q('draw:text-box')): aparte += s._aparte([x])
            s.doc.pierde('los cuadros de texto: su texto queda como párrafos')
            return
        if h.find(q('draw:object')) is not None or h.find(q('draw:object-ole')) is not None: s.doc.pierde('los objetos incrustados (gráficas, ecuaciones): queda su imagen, si la traen')
        for x in sorted(imagenes, key=lambda x: tipo_imagen(s._datos(x)) not in ('png', 'jpg', 'gif')):          # puede traer la misma en varios formatos
            d = s._datos(x)
            if not tipo_imagen(d): continue
            c = [e.find(q('style:graphic-properties')) for e in s.cadena('graphic', h.get(q('draw:style-name')))]
            g = lambda n: next((e.get(q(n)) for e in reversed(c) if e is not None and e.get(q(n))), '')
            m = re.fullmatch(r'rect\(([^)]*)\)', g('fo:clip'))
            if m:
                v, (pw, ph) = [medida(k) or 0 for k in re.split(r'[,\s]+', m[1].strip())], puntos_de(d)
                if len(v) == 4 and pw and ph: d = recortar(d, *(max(k, 0) for k in (v[3] / pw, v[0] / ph, v[1] / pw, v[2] / ph)))
            if not w or not a:
                pw, ph = puntos_de(d)
                w, a = w or (a * pw / ph if a and ph else pw) or 72, a or (w * ph / pw if w and pw else ph) or 72
            partes.append(Imagen(d, w, a, alt, s._lugar(h, g), url))
            s.espacio = False
            return
        if imagenes: s.doc.pierde('las imágenes que no van dentro del archivo')

    def _datos(s, x):
        n = (x.get(q('xlink:href')) or '').removeprefix('./')
        d = s.z.leer(n) if n else None                # solo lo que está dentro del ZIP: ni la red ni otros archivos
        if d is None and x.find(q('office:binary-data')) is not None:
            import base64, binascii
            try: d = base64.b64decode(x.findtext(q('office:binary-data')) or '')
            except (binascii.Error, ValueError): d = None
        return d or b''

    @staticmethod
    def _lugar(h, g):
        if h.get(q('text:anchor-type'), 'as-char') == 'as-char': return None
        inv = lambda d, v, o: next((k for k, x in d.items() if x == v), o)
        hp, vp = g('style:horizontal-pos'), g('style:vertical-pos')
        return {'h': (inv(REL_H, g('style:horizontal-rel'), 'column'), medida(h.get(q('svg:x'))) or 0, hp if hp in ('left', 'center', 'right') else ''),
                'v': (inv(REL_V, g('style:vertical-rel'), 'paragraph'), medida(h.get(q('svg:y'))) or 0,
                      {'top': 'top', 'middle': 'center', 'bottom': 'bottom'}.get(vp, '')),
                'detras': g('style:run-through') == 'background'}

    # ----- tablas -----
    def _filas(s, e, titulo=False):
        for h in e:
            if h.tag == q('table:table-row'): yield h, titulo
            elif h.tag == q('table:table-header-rows'): yield from s._filas(h, True)
            elif h.tag in (q('table:table-rows'), q('table:table-row-group')): yield from s._filas(h, titulo)

    def _columnas(s, e):
        for h in e:
            if h.tag == q('table:table-column'): yield h
            elif h.tag in (q('table:table-columns'), q('table:table-header-columns'), q('table:table-column-group')): yield from s._columnas(h)

    def _pr(s, familia, nombre, hijo):
        r = {}
        for e in s.cadena(familia, nombre):
            x = e.find(q('style:' + hijo))
            if x is not None: r.update(x.attrib)
        return r

    def tabla(s, e):
        anchos, rel = [], []
        for c in s._columnas(e):
            pr = s._pr('table-column', c.get(q('table:style-name')), 'table-column-properties')
            for _ in range(min(entero(c, 'table:number-columns-repeated'), 1000 - len(anchos))):
                anchos.append(medida(pr.get(q('style:column-width'))) or 0)
                rel.append(float(re.sub(r'[^\d]', '', pr.get(q('style:rel-column-width'), '')) or 0))
        t = s._pr('table', e.get(q('table:style-name')), 'table-properties')
        if s._salta(t): s.pagina_nueva = True
        ancho = medida(t.get(q('style:width'))) or s.doc.hoja.util
        res, crudas = Tabla([], anchos), []
        for f, titulo in s._filas(e):
            ocupa = sum(min(entero(c, 'table:number-columns-repeated'), 1000) for c in f if c.tag == q('table:table-cell')) or 1
            for _ in range(min(entero(f, 'table:number-rows-repeated'), 5000)):
                s.celdas += ocupa
                if s.celdas > MAX_CELDAS: raise NoSeAbre('El documento tiene tablas demasiado grandes')
                crudas.append((f, titulo))
                if not any(True for _ in f.iter(q('text:p'))): break           # filas vacías repetidas: basta una
        for i, (f, titulo) in enumerate(crudas):
            alto = s._pr('table-row', f.get(q('table:style-name')), 'table-row-properties')
            fila = Fila([], medida(alto.get(q('style:min-row-height')) or alto.get(q('style:row-height'))) or 0, titulo)
            for c in f:
                if c.tag != q('table:table-cell'): continue
                for _ in range(min(entero(c, 'table:number-columns-repeated'), 1000)):
                    fila.celdas.append(s._celda(c, len(crudas) - i))
            res.filas.append(fila)
        if not res.filas: return None
        n = max(sum(c.cols for c in f.celdas) for f in res.filas)
        res.anchos += [0] * max(n - len(anchos), 0)
        if any(a <= 0 for a in res.anchos):
            k = sum(rel) if len(rel) == len(res.anchos) and all(rel) else 0
            res.anchos = [ancho * x / k for x in rel] if k else [a or ancho / len(res.anchos) for a in res.anchos]
        res.jc = {'center': 'center', 'right': 'right'}.get(t.get(q('table:align')), 'left')
        res.sangria = medida(t.get(q('fo:margin-left')), 0) or 0 if res.jc == 'left' and t.get(q('table:align')) == 'left' else 0
        return res

    @staticmethod
    def _salta(t): return t.get(q('fo:break-before')) == 'page'

    def _celda(s, c, quedan):
        pr = s._pr('table-cell', c.get(q('table:style-name')), 'table-cell-properties')
        m = medida(pr.get(q('fo:padding')))
        margen = tuple(medida(pr.get(q('fo:padding-' + LADO_WORD[l]))) if pr.get(q('fo:padding-' + LADO_WORD[l])) else m or 0 for l in LADOS)
        b = s._aparte(list(c))
        f = s.resuelve('Standard')
        return Celda(b or [Parrafo('Normal', s._limpia(f[0]), dict(f[1]))], max(entero(c, 'table:number-columns-spanned', 1, 1000), 1),
                     max(entero(c, 'table:number-rows-spanned', 1, quedan), 1), color(pr.get(q('fo:background-color'))),
                     _bordes(pr, {}), {'middle': 'center', 'bottom': 'bottom'}.get(pr.get(q('style:vertical-align')), 'top'), tuple(v or 0 for v in margen))

    # ----- todo -----
    def _hoja(s):
        """Tamaño y márgenes de la hoja del primer párrafo que la pide, o de la normal."""
        m = None
        for e in s.c.find(q('office:body') + '/' + q('office:text')).iter(q('text:p'), q('text:h'), q('table:table')):
            n = e.get(q('table:style-name' if e.tag == q('table:table') else 'text:style-name'))
            x = s._e('table' if e.tag == q('table:table') else 'paragraph', n)
            m = x.get(q('style:master-page-name')) if x is not None else None
            break
        m = s.masters.get(m)
        if m is None: m = s.masters.get('Standard')
        if m is None: m = next(iter(s.masters.values()), None)
        if m is None: return None
        s.hoja_actual = m.get(q('style:name'))
        l = s.hojas.get(m.get(q('style:page-layout-name')))
        p = l.find(q('style:page-layout-properties')) if l is not None else None
        if p is None: return m
        h = s.doc.hoja
        g = lambda n, o: v if (v := medida(p.get(q(n)))) is not None else o
        todo = g('fo:margin', None)
        h.w, h.h = max(g('fo:page-width', 595.3), 72), max(g('fo:page-height', 841.9), 72)
        h.izq, h.der, h.arriba, h.abajo = (max(g('fo:margin-' + n, todo if todo is not None else 56.7), 0) for n in ('left', 'right', 'top', 'bottom'))
        h.enc, h.pie = h.arriba, h.abajo
        for tag, k, lado in (('header', 'arriba', 'bottom'), ('footer', 'abajo', 'top')):
            x = l.find(q('style:%s-style' % tag) + '/' + q('style:header-footer-properties'))
            if x is not None and m.find(q('style:' + tag)) is not None and m.find(q('style:' + tag)).get(q('style:display')) != 'false':
                alto = medida(x.get(q('fo:min-height')) or x.get(q('svg:height'))) or 0
                setattr(h, k, getattr(h, k) + alto + (0 if x.get(q('fo:min-height')) else medida(x.get(q('fo:margin-' + lado))) or 0))
        h.fondo = color(p.get(q('fo:background-color')))
        c = p.find(q('style:columns'))
        if c is not None: h.columnas = min(max(entero(c, 'fo:column-count'), 1), 9)
        return m

    def todo(s):
        doc = s.doc
        x = leer_xml(s.z.leer('settings.xml')) if s.z.leer('settings.xml') else None
        for e in x.iter() if x is not None else ():
            if any(k.endswith('}name') and v == 'TabsRelativeToIndent' for k, v in e.attrib.items()): s.relativos = (e.text or '') == 'true'
        p, f = s.resuelve('Standard')
        doc.estilos['Normal'] = Estilo('Normal', s._limpia(p), dict(f))
        o = s.omision.get('paragraph')
        o = o.find(q('style:text-properties')) if o is not None else None
        if o is not None and re.fullmatch('[a-z]{2,3}', o.get(q('fo:language'), '')):
            doc.idioma = o.get(q('fo:language')) + ('-' + o.get(q('fo:country')) if re.fullmatch('[A-Z]{2}', o.get(q('fo:country'), '')) else '')
        m = s._hoja()
        doc.bloques = s.bloques(s.c.find(q('office:body') + '/' + q('office:text')))
        if m is not None and s.s is not None:
            s.zona = 's'
            for d, tag in ((doc.encabezados, 'header'), (doc.pies, 'footer')):
                for k, suf in (('normal', ''), ('pares', '-left'), ('primera', '-first')):
                    e = m.find(q('style:' + tag + suf))
                    if e is not None and e.get(q('style:display')) != 'false': d[k] = s._aparte(list(e))
        x = leer_xml(s.z.leer('meta.xml')) if s.z.leer('meta.xml') else None
        if x is not None:
            doc.titulo = limpio(next((e.text or '' for e in x.iter(q('dc:title'))), ''))
            doc.autor = limpio(next((e.text or '' for e in x.iter(q('dc:creator'))), ''))
        return numerar(doc)


def leer(datos):
    """Los bytes de un .odt -> Doc."""
    return _Lector(datos).todo()
