"""Exporta un libro abierto (libro.Libro) a .ods sin LibreOffice: valores, fórmulas, formato, comentarios, enlaces y paneles."""
import datetime as dt, os, re, tempfile, zipfile
from xml.sax.saxutils import escape, quoteattr
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE, MergedCell
from openpyxl.cell.rich_text import TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.utils import column_index_from_string as num_col, range_boundaries
from openpyxl.utils.datetime import from_excel
import formulas as F
import openformula as O
from libro import Libro
from ods_oficina import NS, _COLORES

MIME = 'application/vnd.oasis.opendocument.spreadsheet'
_RAIZ = ' '.join('xmlns:%s="%s"' % x for x in NS.items() if x[0] not in ('config', 'manifest')) \
    + ' xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2" office:version="1.3"'
_CABEZA = '<?xml version="1.0" encoding="UTF-8"?>\n'
_COLOR_DE = {n.upper(): c for c, n in _COLORES.items()}
_MONEDAS = '$€£¥'
# Cuánto del color de la trama se ve
_TRAMA = {'darkGray': .75, 'mediumGray': .5, 'lightGray': .25, 'gray125': .125, 'gray0625': .0625, **dict.fromkeys(
    ('darkHorizontal', 'darkVertical', 'darkDown', 'darkUp', 'darkGrid', 'darkTrellis'), .5), **dict.fromkeys(
    ('lightHorizontal', 'lightVertical', 'lightDown', 'lightUp', 'lightGrid', 'lightTrellis'), .3)}
_FICHA = re.compile(r'"([^"]*)"|\\(.)|_(.)|\*(.)|\[([^\]]*)\]|(general)|(am/pm|a/p)|(y+|m+|d+|h+|s+)|(e[+-]0+)|([0#?](?:[0#?,]*[0#?])?)|(.)', re.I | re.S)


def _xml(t): return escape(ILLEGAL_CHARACTERS_RE.sub('', t))


def _atr(t): return quoteattr(ILLEGAL_CHARACTERS_RE.sub('', t))


# ----- formatos de número -----
def _secciones(f): return re.split(r';(?=(?:[^"]*"[^"]*")*[^"]*$)', re.sub(r'\\;', '";"', f))


def _fichas(f):
    """[(clase, texto)]: 'lit', 'cor' (entre corchetes), 'gen', 'ampm', 'fec', 'exp', 'num', 'otro'."""
    r = []
    for m in _FICHA.finditer(f):
        i = m.lastindex
        if i in (1, 2): r.append(('lit', m[i]))
        elif i == 3: r.append(('hueco', m[i]))
        elif i == 4: r.append(('rell', m[i]))
        else: r.append((('cor', 'gen', 'ampm', 'fec', 'exp', 'num', 'otro')[i - 5], m[i]))
    return r


def _hueco(k, x):
    """El espacio del ancho de una letra (_x) y el relleno (*x) de Excel."""
    if k == 'rell': return '<number:fill-character>%s</number:fill-character>' % _xml(x)
    return '<number:text loext:blank-width-char=%s> </number:text>' % _atr(x)


def _texto_num(t): return '<number:text>%s</number:text>' % _xml(t) if t else ''


def _de_fecha(fs):
    """Cuerpo de un date-style o time-style. Devuelve (xml, si hay fecha, si pasa de 24 h)."""
    r, hay, largo, i = [], False, False, 0
    fecha = [x.lower() for _, x in fs]
    es_hora = lambda j: 0 <= j < len(fs) and (fs[j][0] == 'fec' and fecha[j][0] in 'hs' or fs[j][0] == 'cor' and fecha[j].strip('hms') == '' and fecha[j] != '')
    while i < len(fs):
        k, x = fs[i]
        y = x.lower()
        if k == 'cor':
            if y and y.strip(y[0]) == '' and y[0] in 'hms':
                largo = True
                r.append('<number:%s number:style="%s"/>' % ({'h': 'hours', 'm': 'minutes', 's': 'seconds'}[y[0]], 'long' if len(y) > 1 else 'short'))
            elif y[:1] == '$': r.append(_texto_num(x[1:].split('-')[0]))
        elif k == 'fec':
            c, l = y[0], 'long' if len(y) > 1 else 'short'
            if c == 'm':
                antes = next((j for j in range(i - 1, -1, -1) if fs[j][0] in ('fec', 'cor')), -1)
                despues = next((j for j in range(i + 1, len(fs)) if fs[j][0] in ('fec', 'cor')), -1)
                if len(y) < 3 and (es_hora(antes) and fecha[antes][0] == 'h' or es_hora(despues) and fecha[despues][0] == 's'):
                    r.append('<number:minutes number:style="%s"/>' % l)
                else:
                    hay = True
                    if len(y) > 2: r.append('<number:month number:textual="true" number:style="%s"/>' % ('long' if len(y) == 4 else 'short'))
                    else: r.append('<number:month number:style="%s"/>' % l)
            elif c == 'y':
                hay = True
                r.append('<number:year number:style="%s"/>' % ('long' if len(y) > 2 else 'short'))
            elif c == 'd':
                hay = True
                if len(y) > 2: r.append('<number:day-of-week number:style="%s"/>' % ('long' if len(y) > 3 else 'short'))
                else: r.append('<number:day number:style="%s"/>' % l)
            elif c == 'h': r.append('<number:hours number:style="%s"/>' % l)
            else:
                dec = 0
                if i + 2 < len(fs) and fs[i + 1][1] == '.' and fs[i + 2][0] == 'num': dec, i = len(fs[i + 2][1]), i + 2
                r.append('<number:seconds number:style="%s"%s/>' % (l, ' number:decimal-places="%d"' % dec if dec else ''))
        elif k == 'ampm': r.append('<number:am-pm/>')
        elif k in ('hueco', 'rell'): r.append(_hueco(k, x))
        elif k in ('lit', 'otro', 'num'): r.append(_texto_num(x))
        i += 1
    return ''.join(r), hay, largo


def _de_numero(fs):
    """(clase, cuerpo) de una sección de número."""
    ns = [i for i, x in enumerate(fs) if x[0] == 'num']
    clase, r, i = 'number-style', [], 0
    a, z = (ns[0], ns[-1]) if ns else (-1, -1)
    if a > 0 and fs[a - 1] == ('otro', '.'): a -= 1
    if z >= 0 and fs[z + 1:z + 2] == [('otro', '/')]:            # denominador fijo: # ?/8
        while z + 1 < len(fs) and (fs[z + 1][1] == '/' or fs[z + 1][1].isdigit()): z += 1
    if any(k == 'otro' and x == '%' for k, x in fs): clase = 'percentage-style'
    while i < len(fs):
        k, x = fs[i]
        if i == a:
            tramo = fs[a:z + 1]
            barra = next((j for j, y in enumerate(tramo) if y == ('otro', '/')), None)
            exp = z + 1 < len(fs) and fs[z + 1][0] == 'exp'
            if barra is not None:
                antes = [y for q, y in tramo[:barra] if q == 'num']
                abajo = ''.join(y for q, y in tramo[barra + 1:] if q == 'num' or y.isdigit())
                fijo = abajo.isdigit() and int(abajo or 0)
                r.append('<number:fraction%s number:min-numerator-digits="%d" %s/>' % (
                    ' number:min-integer-digits="%d"' % ('0' in antes[0]) if len(antes) > 1 else '', len(antes[-1]) if antes else 1,
                    'number:denominator-value="%d"' % fijo if fijo else 'number:min-denominator-digits="%d"' % max(len(abajo), 1)))
            else:
                ent, dec, dentro, punto = '', '', [], False
                for q, y in tramo:
                    if (q, y) == ('otro', '.') and not punto: punto = True
                    elif q == 'num':
                        if punto: dec += y
                        else: ent += y
                    elif not punto: dentro.append((len(re.sub(',', '', ent)), y))
                miles = 0
                while z + 1 < len(fs) and fs[z + 1] == ('otro', ',') and not exp: miles, z = miles + 1, z + 1
                cifras = ent.replace(',', '')
                d, obl = len(re.findall('[0#?]', dec)), dec.count('0')
                blancos = cifras.count('?')
                at = ' number:decimal-places="%d" number:min-decimal-places="%d" number:min-integer-digits="%d"' % (d, obl, cifras.count('0') + blancos)
                if blancos: at += ' loext:max-blank-integer-digits="%d"' % blancos
                if ',' in ent: at += ' number:grouping="true"'
                if exp:
                    signo = fs[z + 1][1]
                    r.append('<number:scientific-number%s number:min-exponent-digits="%d" number:forced-exponent-sign="%s"/>'
                        % (at, len(signo) - 2, 'true' if signo[1] == '+' else 'false'))
                    z += 1
                else:
                    if miles: at += ' number:display-factor="1%s"' % ('000' * miles)
                    r.append('<number:number%s>%s</number:number>' % (at,
                        ''.join('<number:embedded-text number:position="%d">%s</number:embedded-text>' % (len(cifras) - p, _xml(t)) for p, t in dentro)))
            i = z + 1
            continue
        if k in ('hueco', 'rell'): r.append(_hueco(k, x))
        elif k == 'gen': r.append('<number:number number:min-integer-digits="1"/>')
        elif k == 'cor' and x[:1] == '$' and x[1:].split('-')[0]:
            clase = 'currency-style' if clase == 'number-style' else clase
            r.append(('<number:currency-symbol>%s</number:currency-symbol>' if clase == 'currency-style' else '<number:text>%s</number:text>')
                % _xml(x[1:].split('-')[0]))
        elif k in ('lit', 'otro', 'fec', 'ampm'):
            if x in _MONEDAS and clase == 'number-style':
                clase = 'currency-style'
                r.append('<number:currency-symbol>%s</number:currency-symbol>' % x)
            elif x == '@' and k == 'otro': r.append('<number:text-content/>')
            else: r.append(_texto_num(x))
        i += 1
    return clase, ''.join(r)


def estilo_de_datos(f, nombre):
    """Formato de Excel -> (xml de los estilos, clase: 'fecha', 'hora', 'porcentaje', 'moneda', 'texto' o 'numero')."""
    ss = _secciones(f)[:4]
    partes, clases, conds = [], [], []
    for s in ss:
        fs = _fichas(s)
        color = next((_COLOR_DE[x.upper()] for k, x in fs if k == 'cor' and x.upper() in _COLOR_DE), None)
        cond = next((m for k, x in fs if k == 'cor' and (m := re.fullmatch(r'(>=|<=|<>|=|>|<)(-?\d+(?:\.\d+)?)', x))), None)
        fs = [x for x in fs if x[0] != 'cor' or x[1][:1] == '$' or x[1].lower().strip('hms') == '']
        antes = '<style:text-properties fo:color="#%s"/>' % color.lower() if color else ''
        at = ''
        if F.es_fecha(s):
            cuerpo, hay, largo = _de_fecha(fs)
            clase = 'date-style' if hay else 'time-style'
            if largo: at = ' number:truncate-on-overflow="false"'
        elif any(x == ('otro', '@') for x in fs): clase, cuerpo = 'text-style', _de_numero(fs)[1]
        else: clase, cuerpo = _de_numero(fs)
        partes.append((clase, at, antes + cuerpo or '<number:text/>'))          # vacía: Excel no muestra nada
        clases.append(clase)
        conds.append((cond[1].replace('<>', '!='), cond[2]) if cond else None)
    if len(ss) > 1 and clases[-1] == 'text-style' and len(ss) < 4: ss, partes, conds = ss[:-1], partes[:-1], conds[:-1]
    n = len(partes)
    if not any(conds): conds = {1: [], 2: [('>=', '0')], 3: [('>', '0'), ('<', '0')], 4: [('>', '0'), ('<', '0'), ('=', '0')]}[n]
    else: conds = [c or ('<', '0') for c in conds[:n - 1]]
    r, mapas = [], ''
    for i, (c, (clase, at, cuerpo)) in enumerate(zip(conds, partes)):
        r.append('<number:%s style:name="%sP%d" style:volatile="true"%s>%s</number:%s>' % (clase, nombre, i, at, cuerpo, clase))
        mapas += '<style:map style:condition="value()%s%s" style:apply-style-name="%sP%d"/>' % (_xml(c[0]), c[1], nombre, i)
    clase, at, cuerpo = partes[-1]
    r.append('<number:%s style:name="%s"%s>%s%s</number:%s>' % (clase, nombre, at, cuerpo, mapas, clase))
    return ''.join(r), {
        'date-style': 'fecha', 'time-style': 'hora', 'percentage-style': 'porcentaje', 'currency-style': 'moneda', 'text-style': 'texto'}.get(clases[0], 'numero')


# ----- texto -----
_RARO = re.compile(r'^ |  |[\t\n\r]')


def _parrafos(t):
    """Texto de una celda -> uno o más <text:p>."""
    if not _RARO.search(t): return '<text:p>%s</text:p>' % _xml(t)
    return ''.join('<text:p>%s</text:p>' % _linea(x, True) for x in t.replace('\r\n', '\n').split('\n'))


def _linea(t, inicio=False):
    """Un renglón con sus espacios y tabuladores escritos como los pide el formato."""
    r = []
    for i, x in enumerate(re.split(r'( +|\t)', t)):
        if x == '\t': r.append('<text:tab/>')
        elif x and not x.strip(' '):
            solo = i == 1 and inicio and not r           # al principio de un renglón el espacio no cuenta
            n = len(x) - (not solo)
            r.append(('' if solo else ' ') + ('<text:s text:c="%d"/>' % n if n else ''))
        elif x: r.append(_xml(x))
    return ''.join(r)


def _duracion(dias):
    s = round(abs(dias) * 86400, 3)
    h, s = divmod(s, 3600)
    m, s = divmod(s, 60)
    return '%sPT%02dH%02dM%sS' % ('-' if dias < 0 else '', h, m, '%02d' % s if s == int(s) else ('%06.3f' % s).rstrip('0'))


class Escritor:
    def __init__(s, l):
        s.l, s.w = l, l.w
        s.estilos, s.datos, s.datos_xml, s.auto = {}, {}, [], []
        s.cols, s.filas, s.textos, s.letras = {}, {}, {}, {}
        s.tablas = O.tablas_de(l.w)
        s.sin_formula = s.sin_valor = 0

    # ----- estilos -----
    def _letra(s, f):
        """Atributos de texto de una fuente de openpyxl (Font o InlineFont)."""
        r = ''
        n = f.rFont if isinstance(f, InlineFont) else f.name
        if n:
            s.letras[n] = 1
            r += ' style:font-name=' + _atr(n)
        if f.sz: r += ' fo:font-size="%gpt"' % f.sz
        r += ' fo:font-weight="%s" fo:font-style="%s"' % ('bold' if f.b else 'normal', 'italic' if f.i else 'normal')
        if f.strike: r += ' style:text-line-through-style="solid" style:text-line-through-type="single"'
        if f.u and f.u != 'none':
            r += ' style:text-underline-style="solid" style:text-underline-width="auto" style:text-underline-type="%s"' % ('double' if 'double' in f.u else 'single')
        c = s.l.color(f.color)
        if c is None or f.color.type == 'theme' and f.color.theme == 1 and not f.color.tint: r += ' style:use-window-font-color="true"'
        else: r += ' fo:color="#%s"' % c.lower()
        if f.vertAlign in ('superscript', 'subscript'): r += ' style:text-position="%s 58%%"' % f.vertAlign[:-6]
        return '<style:text-properties%s/>' % r

    def _dato(s, f):
        """Nombre y clase del estilo de datos de un formato de número."""
        if f in s.datos: return s.datos[f]
        if f == 'General': r = None, 'numero'
        else:
            n = 'N%d' % (len(s.datos) + 1)
            x, clase = estilo_de_datos(f, n)
            s.datos_xml.append(x)
            r = n, clase
        s.datos[f] = r
        return r

    def _borde(s, x):
        if x is None or not x.style: return None
        g, t = {'thin': ('0.75pt', 'solid'), 'medium': ('1.75pt', 'solid'), 'thick': ('2.5pt', 'solid'), 'hair': ('0.05pt', 'solid'), 'double': ('1.76pt', 'double'),
                'dotted': ('0.75pt', 'dotted'), 'dashed': ('0.75pt', 'dashed'), 'mediumDashed': ('1.75pt', 'dashed'),
                'dashDot': ('0.75pt', 'dash-dot'), 'dashDotDot': ('0.75pt', 'dash-dot-dot'),
                'mediumDashDot': ('1.75pt', 'dash-dot'), 'mediumDashDotDot': ('1.75pt', 'dash-dot-dot'), 'slantDashDot': ('1.75pt', 'dash-dot')}.get(x.style, ('0.75pt', 'solid'))
        return '%s %s #%s' % (g, t, (s.l.color(x.color) or '000000').lower())

    def estilo(s, x, formato=None):
        """(nombre del estilo o None, clase del formato) de una celda; `formato` lo cambia si hace falta."""
        k = (x._style.tobytes() if x._style is not None else b'', formato)
        r = s.estilos.get(k)
        if r is None: r = s.estilos[k] = s._estilo(x, formato)
        return r

    def _estilo(s, x, formato):
        f = formato or x.number_format or 'General'
        dato, clase = ('NB', 'numero') if formato == 'si/no' else s._dato(f)
        if not x.has_style and not dato: return None, clase
        c, p = '', ''
        a, r = x.alignment, x.fill
        if r is not None and r.fill_type == 'solid':
            fondo = s.l.color(r.fgColor)
            if fondo: c += ' fo:background-color="#%s"' % fondo.lower()
        elif r is not None and r.fill_type in _TRAMA:          # las tramas no existen en .ods: va la mezcla de sus dos colores
            uno, otro = (bytes.fromhex(s.l.color(x) or y) for x, y in ((r.fgColor, '000000'), (r.bgColor, 'FFFFFF')))
            parte = _TRAMA[r.fill_type]
            c += ' fo:background-color="#%s"' % bytes(round(a * parte + b * (1 - parte)) for a, b in zip(uno, otro)).hex()
        for k in ('left', 'right', 'top', 'bottom'):
            b = s._borde(getattr(x.border, k))
            if b: c += ' fo:border-%s="%s"' % (k, b)
            if b and ' double ' in b: c += ' style:border-line-width-%s="0.018cm 0.026cm 0.018cm"' % k
        b = s._borde(x.border.diagonal)
        if b and x.border.diagonalDown: c += ' style:diagonal-tl-br="%s"' % b
        if b and x.border.diagonalUp: c += ' style:diagonal-bl-tr="%s"' % b
        v = {'top': 'top', 'center': 'middle', 'bottom': 'bottom'}.get(a.vertical)
        if v: c += ' style:vertical-align="%s"' % v
        if a.wrap_text: c += ' fo:wrap-option="wrap"'
        if a.shrink_to_fit: c += ' style:shrink-to-fit="true"'
        g = a.textRotation or 0
        if g == 255: c += ' style:direction="ttb"'
        elif g: c += ' style:rotation-angle="%d" style:rotation-align="none"' % (g if g <= 90 else 450 - g)
        h = {'left': 'start', 'center': 'center', 'centerContinuous': 'center', 'right': 'end', 'justify': 'justify', 'distributed': 'justify'}.get(a.horizontal)
        if a.horizontal == 'fill': c += ' style:repeat-content="true"'
        if h:
            c += ' style:text-align-source="fix" style:repeat-content="false"'
            p += ' fo:text-align="%s"' % h
        if a.indent: p += ' fo:margin-left="%gpt"' % (a.indent * 10)
        if x.protection is not None and not x.protection.locked: c += ' style:cell-protect="%s"' % ('formula-hidden' if x.protection.hidden else 'none')
        n = 'ce%d' % (len(s.estilos) + 1)
        s.auto.append('<style:style style:name="%s" style:family="table-cell" style:parent-style-name="Default"%s>%s%s%s</style:style>' % (
            n, ' style:data-style-name="%s"' % dato if dato else '', '<style:table-cell-properties%s/>' % c if c else '',
                '<style:paragraph-properties%s/>' % p if p else '', s._letra(x.font)))
        return n, clase

    def _medida(s, memo, familia, letra_, prop, v):
        n = memo.get(v)
        if n is None:
            n = memo[v] = '%s%d' % (letra_, len(memo) + 1)
            s.auto.append('<style:style style:name="%s" style:family="table-%s"><style:table-%s-properties %s/></style:style>' % (n, familia, familia, prop))
        return n

    def _ancho(s, w):
        t = '%.4fin' % (int(w * 7 + 5) / 96)
        return s._medida(s.cols, 'column', 'co', 'style:column-width="%s"' % t, t)

    def _alto(s, pt):
        return s._medida(s.filas, 'row', 'ro', 'style:row-height="%gpt" style:use-optimal-row-height="false"' % pt if pt else 'style:use-optimal-row-height="true"', pt)

    # ----- celdas -----
    def _celda(s, h, f, c, x, unida):
        """XML de una celda con algo."""
        v, clase_v, formula, matriz, avisa = x._value, x.data_type, None, None, None
        at = ''
        if unida: at += ' table:number-columns-spanned="%d" table:number-rows-spanned="%d"' % unida
        if clase_v == 'f':
            t = v if isinstance(v, str) else getattr(v, 'text', None)
            if not isinstance(v, str) and t and hasattr(v, 'ref') and type(v).__name__ == 'ArrayFormula':
                c1, f1, c2, f2 = range_boundaries(v.ref)
                matriz = c2 - c1 + 1, f2 - f1 + 1
                t = '=' + t.lstrip('=')
            elif not isinstance(v, str): t = None
            try: formula = O.a_ods(t, s.tablas, (h.title, c, f)) if t else None
            except O.NoTraducible: formula = None
            if not formula: s.sin_formula += 1
            v, es_error, _ = s.l.valor(h, f, c)
            if v == '#¿?': v, es_error, avisa = None, False, True
        else: es_error = clase_v == 'e'
        if avisa: s.sin_valor += 1
        if es_error and not formula: formula = 'of:=' + str(v)
        if formula: at += ' table:formula=' + _atr(formula)
        if matriz and formula: at += ' table:number-matrix-columns-spanned="%d" table:number-matrix-rows-spanned="%d"' % matriz
        formato = x.number_format or 'General'
        estilo, clase = s.estilo(x)
        cuerpo = ''
        if es_error:
            at += ' office:value-type="string" office:string-value="" calcext:value-type="error"'
            cuerpo = '<text:p>%s</text:p>' % _xml(str(v))
        elif isinstance(v, bool):
            if formato == 'General': estilo = s.estilo(x, 'si/no')[0]
            at += ' office:value-type="boolean" office:boolean-value="%s"' % ('true' if v else 'false')
            cuerpo = '<text:p>%s</text:p>' % F.formatear(v)
        elif isinstance(v, (int, float, dt.date, dt.time, dt.timedelta)):
            if clase in ('fecha', 'hora') and isinstance(v, (int, float)) and v >= 0:
                if clase == 'hora': v = dt.timedelta(days=v)
                else:
                    try: v = from_excel(v) if v >= 1 else dt.datetime(1899, 12, 30) + dt.timedelta(seconds=round(v * 86400, 3))
                    except (ValueError, OverflowError): pass
            if not isinstance(v, (int, float)) and clase not in ('fecha', 'hora'):
                formato = 'hh:mm:ss' if isinstance(v, dt.time) else '[h]:mm:ss' if isinstance(v, dt.timedelta) else \
                    'dd/mm/yyyy' + (' hh:mm' if isinstance(v, dt.datetime) and v.time() != dt.time() else '')
                estilo, clase = s.estilo(x, formato)
            if isinstance(v, (dt.time, dt.timedelta)) or isinstance(v, dt.datetime) and clase == 'hora':
                at += ' office:value-type="time" office:time-value="%s"' % _duracion(F.to_excel(v))
            elif isinstance(v, dt.date):
                v = v if isinstance(v, dt.datetime) else dt.datetime(v.year, v.month, v.day)
                at += ' office:value-type="date" office:date-value="%04d-%02d-%02d%s"' % (
                    v.year, v.month, v.day, '' if v.time() == dt.time() else v.strftime('T%H:%M:%S') + ('.%03d' % (v.microsecond // 1000) if v.microsecond else ''))
            else: at += ' office:value-type="%s" office:value="%r"' % ('percentage' if clase == 'porcentaje' else 'float', v)
            try: t = F.formatear(v, formato)
            except (ValueError, OverflowError, TypeError, IndexError): t = F.general(v) if isinstance(v, (int, float)) else str(v)
            cuerpo = _parrafos(t)
        elif v is not None:
            at += ' office:value-type="string"'
            cuerpo = s._partes(v) if isinstance(v, list) else _parrafos(str(v))
            if formula and not str(v): at += ' office:string-value=""'
        y = getattr(x, '_hyperlink', None)
        if y is not None and (y.target or y.location):
            url = y.target or ''
            if y.location and not url:
                m = re.fullmatch(r"((?:'(?:[^']|'')+'|[^'!]+)!)?(\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?)", y.location)
                url = '#' + (O.ref_a_ods(m[1], m[2]).lstrip('$') if m and m[1] else y.location)
            elif y.location: url += '#' + y.location
            cuerpo = re.sub(r'<text:p>(.*?)</text:p>',
                lambda m: '<text:p><text:a xlink:type="simple" xlink:href=%s>%s</text:a></text:p>' % (_atr(url), m[1]), cuerpo, flags=re.S)
        n = getattr(x, '_comment', None)
        if n is not None and n.text:
            cuerpo = '<office:annotation office:display="false">%s%s</office:annotation>' % (
                '<dc:creator>%s</dc:creator>' % _xml(n.author) if n.author else '', _parrafos(n.text)) + cuerpo
        return '<table:table-cell%s%s%s' % (' table:style-name="%s"' % estilo if estilo else '', at, '>' + cuerpo + '</table:table-cell>' if cuerpo else '/>')

    def _partes(s, v):
        """Texto con letra distinta por partes."""
        lineas = [[]]
        for t in v:
            b = None
            if isinstance(t, TextBlock):
                x = s._letra(t.font)
                b = s.textos.get(x)
                if b is None:
                    b = s.textos[x] = 'T%d' % (len(s.textos) + 1)
                    s.auto.append('<style:style style:name="%s" style:family="text">%s</style:style>' % (b, x))
                t = t.text
            for i, x in enumerate(t.replace('\r\n', '\n').split('\n')):
                if i: lineas.append([])
                if x: lineas[-1].append(('<text:span text:style-name="%s">%s</text:span>' % (b, '%s') if b else '%s') % _linea(x, not lineas[-1]))
        return ''.join('<text:p>%s</text:p>' % ''.join(x) for x in lineas)

    # ----- hojas -----
    def _columnas(s, h):
        normal = h.sheet_format.defaultColWidth or 13 + 1 / 7         # 13.14 caracteres: las 96 unidades de una columna nueva de la app
        dims = {}
        for k, d in h.column_dimensions.items():
            a = d.min or num_col(k)
            for c in range(a, min(d.max or a, a + 300, F.MAXC) + 1): dims[c] = d.width or normal, bool(d.hidden)
        r, c = [], 1
        for k in [*sorted(dims), F.MAXC + 1]:
            if k > c: r.append((k - c, normal, False))
            if k <= F.MAXC: r.append((1, *dims[k]))
            c = k + 1
        juntas = []
        for n, w, oculta in r:
            if juntas and juntas[-1][1:] == [w, oculta]: juntas[-1][0] += n
            else: juntas.append([n, w, oculta])
        return ''.join('<table:table-column table:style-name="%s"%s%s table:default-cell-style-name="Default"/>' % (
            s._ancho(w), ' table:number-columns-repeated="%d"' % n if n > 1 else '', ' table:visibility="collapse"' if o else '') for n, w, o in juntas)

    def hoja(s, h, i, salida):
        s.auto.append('<style:style style:name="ta%d" style:family="table" style:master-page-name="Default"><style:table-properties table:display="%s"/></style:style>'
            % (i, 'true' if h.sheet_state == 'visible' else 'false'))
        salida('<table:table table:name=%s table:style-name="ta%d">%s' % (_atr(h.title), i, s._columnas(h)))
        unidas = {(m.min_row, m.min_col): (m.max_col - m.min_col + 1, m.max_row - m.min_row + 1) for m in h.merged_cells.ranges}
        por_fila = {}
        for (f, c), x in h._cells.items(): por_fila.setdefault(f, []).append((c, x))
        filtro = set()
        if h.auto_filter.ref and h.auto_filter.filterColumn:
            _, a, _, z = range_boundaries(h.auto_filter.ref)
            filtro = range(a, z + 1)
        siguiente = 1
        vacias = lambda n: salida('<table:table-row table:style-name="%s"%s><table:table-cell table:number-columns-repeated="%d"/></table:table-row>' % (
            s._alto(None), ' table:number-rows-repeated="%d"' % n if n > 1 else '', F.MAXC))
        for f in sorted(por_fila.keys() | {k for k, d in h.row_dimensions.items() if d.hidden or d.height}):
            if f > siguiente: vacias(f - siguiente)
            siguiente = f + 1
            d = h.row_dimensions[f] if f in h.row_dimensions else None
            r = ['<table:table-row table:style-name="%s"%s>' % (s._alto(d.height if d else None),
                '' if d is None or not d.hidden else ' table:visibility="%s"' % ('filter' if f in filtro else 'collapse'))]
            c = 1
            igual, veces = None, 0
            for k, x in sorted(por_fila.get(f, ()), key=lambda p: p[0]):
                if k > c: t, n = '<table:table-cell/>', k - c
                else: t, n = None, 0
                if isinstance(x, MergedCell): e = '<table:covered-table-cell%s/>' % (' table:style-name="%s"' % q if (q := s.estilo(x)[0]) else '')
                elif x._value is None and x._comment is None and (f, k) not in unidas:
                    e = '<table:table-cell%s/>' % (' table:style-name="%s"' % q if (q := s.estilo(x)[0]) else '')
                else: e = s._celda(h, f, k, x, unidas.get((f, k)))
                c = k + 1
                for t, n in ((t, n), (e, 1)):          # las vacías iguales seguidas van una sola vez
                    if not n: continue
                    if t == igual and t[-2:] == '/>': veces += n
                    else:
                        if veces: r.append(s._veces(igual, veces))
                        igual, veces = t, n
            if veces: r.append(s._veces(igual, veces))
            r.append('</table:table-row>' if len(r) > 1 else '<table:table-cell/></table:table-row>')
            salida(''.join(r))
        if siguiente == 1: vacias(1)
        salida(s._con_nombre(h.defined_names))
        salida('</table:table>')

    @staticmethod
    def _veces(t, n): return t if n == 1 else t[:-2] + ' table:number-columns-repeated="%d"/>' % n

    def _con_nombre(s, nombres):
        r = []
        for n, d in nombres.items():
            if n.lower().startswith('_xl') or not d.attr_text: continue
            m = re.fullmatch(r"((?:'(?:[^']|'')+'|[\w.]+)!)(\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?)", d.attr_text)
            base = O.ref_a_ods(O.citar(s.w.worksheets[0].title) + '!', '$A$1')
            if m: r.append('<table:named-range table:name=%s table:base-cell-address=%s table:cell-range-address=%s/>' % (
                _atr(n), _atr(base), _atr(O.ref_a_ods(m[1], m[2]))))
            else:
                try: r.append('<table:named-expression table:name=%s table:base-cell-address=%s table:expression=%s/>' % (
                    _atr(n), _atr(base), _atr(O.a_ods('=' + d.attr_text, s.tablas))))
                except O.NoTraducible: s.sin_formula += 1
        return '<table:named-expressions>%s</table:named-expressions>' % ''.join(r) if r else ''

    def _filtros(s):
        r = []
        for i, h in enumerate(s.w.worksheets):
            for ref in {h.auto_filter.ref, *(t.autoFilter.ref for t in h.tables.values() if t.autoFilter)} - {None}:
                if ':' not in ref: continue
                hoja = O._citar_odf(h.title)
                a, z = ref.replace('$', '').split(':')
                r.append('<table:database-range table:name="__Anonymous_Sheet_DB__%d" table:target-range-address=%s table:display-filter-buttons="true"/>' % (
                    len(r), _atr('%s.%s:%s.%s' % (hoja, a, hoja, z))))
        return '<table:database-ranges>%s</table:database-ranges>' % ''.join(r) if r else ''

    # ----- archivo -----
    def _estilos(s):
        n = s.w._named_styles['Normal'].font
        return _CABEZA + '<office:document-styles %s><office:font-face-decls>%s</office:font-face-decls><office:styles>' \
            '<style:default-style style:family="table-cell">%s</style:default-style>' \
            '<style:style style:name="Default" style:family="table-cell">%s</style:style></office:styles>' \
            '<office:automatic-styles><style:page-layout style:name="pm1"/></office:automatic-styles>' \
            '<office:master-styles><style:master-page style:name="Default" style:page-layout-name="pm1"/></office:master-styles></office:document-styles>' \
            % (_RAIZ, s._decl(), s._letra(n), s._letra(n))

    def _decl(s): return ''.join('<style:font-face style:name=%s svg:font-family=%s/>' % (_atr(n), _atr("'%s'" % n if ' ' in n else n)) for n in s.letras)

    def _vistas(s):
        cosa = lambda n, t, v: '<config:config-item config:name="%s" config:type="%s">%s</config:config-item>' % (n, t, _xml(str(v)))
        r = []
        for h in s.w.worksheets:
            c, f = 0, 0
            m = re.fullmatch(r'([A-Z]+)(\d+)', h.freeze_panes or '')
            if m: c, f = num_col(m[1]) - 1, int(m[2]) - 1
            r.append('<config:config-item-map-entry config:name=%s>%s</config:config-item-map-entry>' % (_atr(h.title), ''.join((
                cosa('CursorPositionX', 'int', 0), cosa('CursorPositionY', 'int', 0),
                cosa('HorizontalSplitMode', 'short', 2 if c else 0), cosa('VerticalSplitMode', 'short', 2 if f else 0),
                cosa('HorizontalSplitPosition', 'int', c), cosa('VerticalSplitPosition', 'int', f), cosa('ActiveSplitRange', 'short', 3 if c and f else 1 if c else 2),
                cosa('PositionLeft', 'int', 0), cosa('PositionRight', 'int', c), cosa('PositionTop', 'int', 0),
                cosa('PositionBottom', 'int', f),
                cosa('ShowGrid', 'boolean', 'false' if h.sheet_view.showGridLines is False else 'true')))))
        activa = s.w.active.title if s.w.active is not None else s.w.worksheets[0].title
        return _CABEZA + '<office:document-settings xmlns:office="%s" xmlns:config="%s" xmlns:ooo="http://openoffice.org/2004/office" office:version="1.3">' \
            '<office:settings><config:config-item-set config:name="ooo:view-settings">' \
            '<config:config-item-map-indexed config:name="Views"><config:config-item-map-entry>%s' \
            '<config:config-item-map-named config:name="Tables">%s</config:config-item-map-named>%s' \
            '</config:config-item-map-entry></config:config-item-map-indexed>' \
            '</config:config-item-set></office:settings></office:document-settings>' % (
            NS['office'], NS['config'], cosa('ViewId', 'string', 'view1'), ''.join(r), cosa('ActiveTable', 'string', activa))

    def _avisos(s):
        r, hs = [], s.w.worksheets
        if s.sin_formula: r.append('%d fórmulas no existen en .ods y se guardaron con su resultado' % s.sin_formula)
        if s.sin_valor: r.append('%d fórmulas van sin resultado: se calcularán al abrir el archivo' % s.sin_valor)
        faltan = [n for n, si in (('gráficas', any(h._charts for h in hs)),
            ('imágenes', any(h._images for h in hs)),
                ('reglas de color', any(len(h.conditional_formatting) for h in hs)),
                                  ('listas y validaciones', any(h.data_validations.dataValidation for h in hs))) if si]
        if faltan: r.append('No van en el .ods: ' + ', '.join(faltan))
        return r

    def escribir(s, ruta):
        s._letra(s.w._named_styles['Normal'].font)
        with zipfile.ZipFile(ruta, 'w', zipfile.ZIP_DEFLATED, compresslevel=4) as z:
            i = zipfile.ZipInfo('mimetype', dt.datetime.now().timetuple()[:6])          # va primero y sin comprimir: así se reconoce el archivo
            z.writestr(i, MIME, zipfile.ZIP_STORED)
            cuerpo = []
            for n, h in enumerate(s.w.worksheets, 1): s.hoja(h, n, cuerpo.append)
            cuerpo.append(s._con_nombre(s.w.defined_names))
            cuerpo.append(s._filtros())
            with z.open('content.xml', 'w', force_zip64=True) as f:
                f.write((_CABEZA + '<office:document-content %s><office:font-face-decls>%s</office:font-face-decls>'
                    '<office:automatic-styles>' % (_RAIZ, s._decl())).encode())
                f.write(('<number:boolean-style style:name="NB"><number:boolean/></number:boolean-style>' + ''.join(s.datos_xml) + ''.join(s.auto)).encode())
                f.write(b'</office:automatic-styles><office:body><office:spreadsheet>')
                for a in range(0, len(cuerpo), 2000): f.write(''.join(cuerpo[a:a + 2000]).encode('utf-8', 'replace'))
                f.write(b'</office:spreadsheet></office:body></office:document-content>')
            z.writestr('styles.xml', s._estilos())
            z.writestr('settings.xml', s._vistas())
            z.writestr('meta.xml', _CABEZA + '<office:document-meta xmlns:office="%s" xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0" office:version="1.3">'
                '<office:meta><meta:generator>Oficina</meta:generator>'
                       '<meta:creation-date>%s</meta:creation-date></office:meta></office:document-meta>' % (
                       NS['office'], dt.datetime.now().isoformat(timespec='seconds')))
            z.writestr('META-INF/manifest.xml', _CABEZA + '<manifest:manifest xmlns:manifest="%s" manifest:version="1.3">'
                '<manifest:file-entry manifest:full-path="/" manifest:version="1.3" manifest:media-type="%s"/>%s</manifest:manifest>' % (
                NS['manifest'], MIME, ''.join('<manifest:file-entry manifest:full-path="%s" manifest:media-type="text/xml"/>' % n
                    for n in ('content.xml', 'styles.xml', 'settings.xml', 'meta.xml'))))
        return s._avisos()


def escribir(l, ruta):
    """Guarda el libro.Libro completo en `ruta`. Devuelve los avisos de lo que no se pudo llevar."""
    return Escritor(l).escribir(ruta)


def de_foto(foto, ruta):
    """Lo mismo con una guardado.Foto, sin tocar el libro abierto: sirve desde otro hilo."""
    from comun import guardar_atomico
    r = []
    with tempfile.TemporaryDirectory(prefix='oficina-') as carpeta:
        copia = os.path.join(carpeta, 'libro.xlsx')
        foto.escribir(copia)
        l = Libro(copia)
    guardar_atomico(ruta, lambda x: r.extend(escribir(l, x)))
    return r
