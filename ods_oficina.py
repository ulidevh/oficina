"""Leer hojas .ods (OpenDocument) sin LibreOffice. Sin GTK. Para escribirlas está ods_escribir.py.

El XML se lee por partes y sin entidades ni red; las repeticiones se acotan, así que un archivo chico no puede pedir millones de celdas."""
import datetime as dt, functools, io, math, re, zipfile
from lxml import etree
from openpyxl.cell.cell import Cell
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.utils import get_column_letter as letra
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.dimensions import ColumnDimension
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.hyperlink import Hyperlink
import formulas as F
import openformula as O
from hojas_ajenas import CLAVE, Armado, fecha, libro_nuevo, titulo

NS = {'office': 'urn:oasis:names:tc:opendocument:xmlns:office:1.0', 'style': 'urn:oasis:names:tc:opendocument:xmlns:style:1.0',
      'text': 'urn:oasis:names:tc:opendocument:xmlns:text:1.0', 'table': 'urn:oasis:names:tc:opendocument:xmlns:table:1.0',
      'draw': 'urn:oasis:names:tc:opendocument:xmlns:drawing:1.0', 'fo': 'urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0',
      'xlink': 'http://www.w3.org/1999/xlink', 'dc': 'http://purl.org/dc/elements/1.1/', 'svg': 'urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0',
      'number': 'urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0', 'config': 'urn:oasis:names:tc:opendocument:xmlns:config:1.0',
      'loext': 'urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0',
      'calcext': 'urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0', 'manifest': 'urn:oasis:names:tc:opendocument:xmlns:manifest:1.0'}
TOPE_XML = 600 * 2 ** 20           # content.xml sin comprimir; medio millón de celdas ocupa unos 100 MB
TOPE_PARTE = 32 * 2 ** 20          # las demás partes


@functools.lru_cache(maxsize=None)          # solo se llama con nombres escritos en este archivo
def q(n):
    p, n = n.split(':')
    return '{%s}%s' % (NS[p], n)


_corto = {}


def _nombre(t):
    """'{urn…}color' -> 'fo:color'."""
    n = _corto.get(t)
    if n is None and isinstance(t, str) and len(_corto) < 5000:
        u, _, x = t[1:].partition('}')
        n = _corto[t] = next((k for k, v in NS.items() if v == u), '?') + ':' + x
    return n or ''


def puntos(t):
    """'0.45cm' -> puntos, o None."""
    m = re.fullmatch(r'\s*(-?\d*\.?\d+)\s*(cm|mm|in|pt|pc|px)\s*', t or '')
    return float(m[1]) * {'cm': 72 / 2.54, 'mm': 72 / 25.4, 'in': 72, 'pt': 1, 'pc': 12, 'px': .75}[m[2]] if m else None


def _color(t):
    """'#1a5fb4' -> 'FF1A5FB4'."""
    return 'FF' + t[1:].upper() if re.fullmatch(r'#[0-9a-fA-F]{6}', t or '') else None


def entero(t, si_no=1, tope=2 ** 31):
    try: return min(int(t), tope) if t and len(t) < 12 else si_no
    except ValueError: return si_no


# ----- estilos -----
_SEGURO = re.compile(r'[ \-/:.,()+]*')          # lo que en un formato de Excel no necesita comillas
_COLORES = {'FF0000': 'Red', '0000FF': 'Blue', '00FF00': 'Green', 'FFFF00': 'Yellow', 'FF00FF': 'Magenta', '00FFFF': 'Cyan', 'FFFFFF': 'White', '000000': 'Black'}


def _literal(t, en_fecha):
    if not t: return ''
    if _SEGURO.fullmatch(t) and (en_fecha or not re.search(r'[/,.:]', t)): return t
    if len(t) == 1 and t != '"': return '\\' + t if t not in '$€£¥' else '"%s"' % t
    return '"' + t.replace('"', "'") + '"'


class Estilos:
    """Estilos del archivo -> estilos de openpyxl y formatos de número de Excel."""
    PARTES = 'style:table-cell-properties', 'style:paragraph-properties', 'style:text-properties', 'style:table-column-properties', \
             'style:table-row-properties', 'style:table-properties'

    def __init__(s):
        s.crudos, s.normales, s.numeros, s.fuentes, s.memo, s.memo_n = {}, {}, {}, {}, {}, {}

    def agregar(s, e, solo_formatos=False):
        """Apunta los estilos de un <office:styles> o <office:automatic-styles>. Lo último tapa a lo anterior."""
        for x in e.iterchildren(tag=etree.Element):
            n = _nombre(x.tag)
            nombre = x.get(q('style:name'))
            if n in ('style:style', 'style:default-style') and not solo_formatos:
                d = {_nombre(k): v for p in x.iterchildren(tag=etree.Element) if _nombre(p.tag) in s.PARTES for k, v in p.items()}
                familia = x.get(q('style:family'))
                if n == 'style:default-style': s.normales[familia] = d
                else: s.crudos[familia, nombre] = (x.get(q('style:parent-style-name')), x.get(q('style:data-style-name')), d)
            elif n.startswith('number:'): s.numeros[nombre] = x

    def letras(s, e):
        for x in e.iterchildren(q('style:font-face')):
            s.fuentes[x.get(q('style:name'))] = (x.get(q('svg:font-family')) or '').strip('\'"') or x.get(q('style:name'))

    def props(s, familia, nombre):
        """(propiedades con las heredadas, formato de datos)."""
        cadena, vistos = [], set()
        while nombre and nombre not in vistos and (familia, nombre) in s.crudos and len(vistos) < 50:
            vistos.add(nombre)
            cadena.append(s.crudos[familia, nombre])
            nombre = cadena[-1][0]
        r = {}
        if familia == 'table-cell':          # de lo general solo la letra: LibreOffice pone ahí ajustes que él mismo no aplica
            r = {k: v for k, v in s.normales.get(familia, {}).items() if k in ('style:font-name', 'fo:font-family', 'fo:font-size')}
        for _, _, d in reversed(cadena):
            if 'fo:color' in d: r.pop('style:use-window-font-color', None)          # el color propio gana al automático heredado
            r.update(d)
        return r, next((x[1] for x in cadena if x[1]), None)

    def fuente(s, d):
        """Lo que va en Font o InlineFont."""
        n = d.get('style:font-name')
        r = {'name': s.fuentes.get(n, n) or (d.get('fo:font-family') or '').split(',')[0].strip('\'" ') or None}
        t = puntos(d.get('fo:font-size'))
        r['sz'] = round(min(max(t, 1), 409), 2) if t else None
        r['b'] = d.get('fo:font-weight', '') in ('bold', '600', '700', '800', '900')
        r['i'] = d.get('fo:font-style', '') in ('italic', 'oblique')
        r['strike'] = d.get('style:text-line-through-style', 'none') != 'none'
        if d.get('style:text-underline-style', 'none') != 'none': r['u'] = 'double' if d.get('style:text-underline-type') == 'double' else 'single'
        c = _color(d.get('fo:color'))
        if c and d.get('style:use-window-font-color') != 'true': r['color'] = c
        p = (d.get('style:text-position') or '').split(' ')[0]
        if p in ('super', 'sub'): r['vertAlign'] = p + 'script'
        elif re.fullmatch(r'-?\d+%', p) and p != '0%': r['vertAlign'] = 'subscript' if p[0] == '-' else 'superscript'
        return r

    @staticmethod
    def _lado(t, doble=None):
        if not t or t in ('none', 'hidden'): return None
        m = re.match(r'\s*(\S+)\s+(\S+)(?:\s+(#[0-9a-fA-F]{6}))?', t)
        if not m: return None
        g, e = puntos(m[1]) or {'thin': .75, 'medium': 1.75, 'thick': 2.5}.get(m[1], .75), m[2]
        medio = g > 1.3
        n = {'double': 'double', 'double-thin': 'double', 'dashed': 'mediumDashed' if medio else 'dashed', 'fine-dashed': 'dashed', 'dotted': 'dotted',
             'dash-dot': 'mediumDashDot' if medio else 'dashDot', 'dash-dot-dot': 'mediumDashDotDot' if medio else 'dashDotDot'}.get(e)
        return Side(n or ('hair' if g < .3 else 'thin' if g <= 1.3 else 'medium' if g <= 2.1 else 'thick'), color=_color(m[3]) or 'FF000000')

    def celda(s, a, nombre):
        """Estilo listo para Armado.poner; None si es el normal. También da el formato de número."""
        nombre = nombre or 'Default'
        if nombre in s.memo: return s.memo[nombre]
        d, datos = s.props('table-cell', nombre)
        formato = s.formato(datos)
        x = {'formato': formato}
        if s.fuente(d) != s.normal: x['letra_'] = Font(**{k: v for k, v in s.fuente(d).items() if v is not None})
        c = _color(d.get('fo:background-color'))
        if c: x['relleno'] = PatternFill('solid', fgColor=c)
        lados = {k: s._lado(d.get('fo:border-' + k, d.get('fo:border'))) for k in ('left', 'right', 'top', 'bottom')}
        diag = {k: s._lado(d.get(p)) for k, p in (('diagonalDown', 'style:diagonal-tl-br'), ('diagonalUp', 'style:diagonal-bl-tr'))}
        if any(diag.values()): lados.update({k: True for k, v in diag.items() if v}, diagonal=next(v for v in diag.values() if v))
        if any(lados.values()): x['borde'] = Border(**{k: v for k, v in lados.items() if v})
        al = {}
        if d.get('style:text-align-source') != 'value-type':
            al['horizontal'] = {
                'start': 'left', 'left': 'left', 'center': 'center', 'end': 'right', 'right': 'right', 'justify': 'justify'}.get(d.get('fo:text-align'))
        if d.get('style:repeat-content') == 'true': al['horizontal'] = 'fill'
        al['vertical'] = {'top': 'top', 'middle': 'center', 'bottom': None}.get(d.get('style:vertical-align'))          # abajo es lo normal
        if d.get('fo:wrap-option') == 'wrap': al['wrap_text'] = True
        if d.get('style:shrink-to-fit') == 'true': al['shrink_to_fit'] = True
        m = re.fullmatch(r'(\d{1,3})(?:\.\d+)?(?:deg)?', d.get('style:rotation-angle', '0'))
        g = int(m[1]) % 360 if m else 0
        if 0 < g <= 90: al['textRotation'] = g
        elif 270 <= g: al['textRotation'] = 90 + 360 - g
        if d.get('style:direction') == 'ttb': al['textRotation'] = 255
        sangria = puntos(d.get('fo:margin-left'))
        if sangria and al.get('horizontal') in ('left', 'right', None) and sangria > 3:
            al['indent'] = min(round(sangria / 10) or 1, 250)
            al['horizontal'] = al.get('horizontal') or 'left'
        if any(al.values()): x['alineacion'] = Alignment(**{k: v for k, v in al.items() if v})
        if d.get('style:cell-protect') in ('none', 'formula-hidden'): x['proteccion'] = Protection(locked=False, hidden=d['style:cell-protect'] != 'none')
        r = s.memo[nombre] = a.estilo(**x), formato
        return r

    # ----- formatos de número -----
    def formato(s, nombre, nivel=0):
        if not nombre or nombre not in s.numeros or nivel > 4: return 'General'
        if nombre in s.memo_n: return s.memo_n[nombre]
        s.memo_n[nombre] = 'General'          # por si se llama a sí mismo
        try: r = s._formato(s.numeros[nombre], nivel)
        except (ValueError, KeyError): r = 'General'
        r = s.memo_n[nombre] = r if len(r) < 256 else 'General'
        return r

    def _formato(s, e, nivel):
        clase = _nombre(e.tag)
        if clase == 'number:boolean-style': return 'General'
        cuerpo, mapas = s._piezas(e, clase), []
        for m in e.iterchildren(q('style:map')):
            c = re.fullmatch(r'\s*value\(\)\s*(>=|<=|!=|<>|=|>|<)\s*(-?\d+(?:\.\d+)?)\s*', m.get(q('style:condition')) or '')
            if c and len(mapas) < 3: mapas.append((c[1].replace('!=', '<>'), float(c[2]), s.formato(m.get(q('style:apply-style-name')), nivel + 1).split(';')[0]))
        if not mapas: return cuerpo or ('' if nivel else 'General')          # una sección vacía no muestra nada
        conds = [(o, v) for o, v, _ in mapas]
        if conds in ([('>=', 0)], [('>', 0), ('<', 0)], [('>', 0), ('<', 0), ('=', 0)]): return ';'.join([x[2] for x in mapas] + [cuerpo])
        return ';'.join(['[%s%s]%s' % (o, F.general(v), x) for o, v, x in mapas[:2]] + [cuerpo])

    def _piezas(s, e, clase):
        es_fecha = clase in ('number:date-style', 'number:time-style')
        r = []
        sigue = e.get(q('number:truncate-on-overflow')) == 'false'
        for x in e.iterchildren(tag=etree.Element):
            n = _nombre(x.tag)
            largo = x.get(q('number:style')) == 'long'
            dec = entero(x.get(q('number:decimal-places')), 0, 30)
            if n == 'style:text-properties':
                c = (x.get(q('fo:color')) or '')[1:].upper()
                if c in _COLORES: r.append('[%s]' % _COLORES[c])
            elif n == 'number:text':
                t, hueco = x.text or '', x.get(q('loext:blank-width-char')) or ''
                if t == ' ' and len(hueco) == 1: r.append('_' + hueco)
                elif clase == 'number:percentage-style' and '%' in t:
                    r += [_literal(p, es_fecha) if i % 2 == 0 else '%' for i, p in enumerate(re.split('(%)', t, maxsplit=1))]
                else: r.append(_literal(t, es_fecha))
            elif n == 'number:currency-symbol': r.append('"%s"' % (x.text or '').replace('"', ''))
            elif n == 'number:text-content': r.append('@')
            elif n == 'number:fill-character' and x.text: r.append('*' + x.text[0])
            elif n == 'number:day': r.append('dd' if largo else 'd')
            elif n == 'number:day-of-week': r.append('dddd' if largo else 'ddd')
            elif n == 'number:month': r.append(('mmmm' if largo else 'mmm') if x.get(q('number:textual')) == 'true' else 'mm' if largo else 'm')
            elif n == 'number:year': r.append('yyyy' if largo else 'yy')
            elif n in ('number:hours', 'number:minutes', 'number:seconds'):
                t = n[7] * (2 if largo else 1)
                r.append(('[%s]' % t if sigue else t) + ('.' + '0' * min(dec, 3) if dec else ''))
                sigue = False
            elif n == 'number:am-pm': r.append('AM/PM')
            elif n == 'number:number': r.append(s._cifras(x, dec))
            elif n == 'number:scientific-number':
                r.append(s._cifras(x, dec) + 'E' + ('-' if x.get(q('number:forced-exponent-sign')) == 'false' else '+')
                    + '0' * entero(x.get(q('number:min-exponent-digits')), 2, 5))
            elif n == 'number:fraction':
                ent = x.get(q('number:min-integer-digits'))
                fijo = entero(x.get(q('number:denominator-value')), 0)
                abajo = str(fijo) if fijo else '?' * max(entero(x.get(q('number:min-denominator-digits')), 1, 5), 1)
                r.append(('' if ent is None else '0 ' if ent != '0' else '# ') + '?' * max(entero(x.get(q('number:min-numerator-digits')), 1, 5), 1) + '/' + abajo)
        return ''.join(r)

    @staticmethod
    def _cifras(x, dec):
        if x.get(q('number:decimal-places')) is None and x.get(q('number:grouping')) != 'true' \
            and entero(x.get(q('number:min-integer-digits')), 1, 30) <= 1 and not len(x):
            return 'General' if _nombre(x.tag) == 'number:number' else '0'
        minimo = entero(x.get(q('number:min-integer-digits')), 0, 30)
        t = '0' * minimo
        blancos = min(entero(x.get(q('loext:max-blank-integer-digits')), 0, 30), minimo)          # los ? de Excel
        if blancos: t = '?' * blancos + t[blancos:]
        if x.get(q('number:grouping')) == 'true':
            t = t.rjust(4, '#')
            t = re.sub(r'(?<=.)(?=(?:.{3})+$)', ',', t)
        elif not t: t = '#'
        puestos = []
        for p in x.iterchildren(q('number:embedded-text')):
            puestos.append((min(entero(p.get(q('number:position')), 0, 40), 40), p.text or ''))
        for lugar, lit in sorted(puestos):              # el lugar cuenta cifras desde el punto
            vistas, i = 0, len(t)
            while i and vistas < lugar:
                i -= 1
                if t[i] in '0#?' and not t[:i].endswith('\\'): vistas += 1
            t = t[:i] + (lit if lit in '- ()' else '\\' + lit if len(lit) == 1 else '"%s"' % lit.replace('"', '')) + t[i:]
        if dec:
            obl = min(entero(x.get(q('number:min-decimal-places')), 0 if x.get(q('number:decimal-replacement')) is not None else dec, 30), dec)
            t += '.' + '0' * obl + '#' * (dec - obl)
        factor = x.get(q('number:display-factor'))
        if factor and re.fullmatch(r'1(000)+(\.0+)?', factor): t += ',' * (len(factor.split('.')[0]) // 3)
        return t


# ----- contenido -----
_BLANCOS = re.compile(r'[\t\r\n]+')


def _parrafo(e, r, estilo=None, enlace=None):
    """Agrega a `r` los tramos (texto, estilo) de un párrafo. Devuelve la dirección del primer enlace."""
    if e.text: r.append((_BLANCOS.sub(' ', e.text), estilo))
    for x in e:
        n = _nombre(x.tag)
        if n == 'text:s': r.append((' ' * entero(x.get(q('text:c')), 1, 32767), estilo))
        elif n == 'text:tab': r.append(('\t', estilo))
        elif n == 'text:line-break': r.append(('\n', estilo))
        elif n == 'text:a': enlace = _parrafo(x, r, estilo, enlace or x.get(q('xlink:href')))
        elif n == 'text:span': enlace = _parrafo(x, r, x.get(q('text:style-name')) or estilo, enlace)
        elif n and n not in ('office:annotation', 'text:note', 'draw:frame', 'text:ruby-text'): enlace = _parrafo(x, r, estilo, enlace)
        if x.tail: r.append((_BLANCOS.sub(' ', x.tail), estilo))
    return enlace


def _fecha(t):
    m = re.fullmatch(r'(-?\d{1,6})-(\d\d)-(\d\d)(?:T(\d\d):(\d\d)(?::(\d\d)(?:[.,](\d+))?)?Z?)?', t or '')
    if not m or int(m[1]) < 1: return None
    try: return dt.datetime(int(m[1]), int(m[2]), int(m[3]), int(m[4] or 0), int(m[5] or 0), int(m[6] or 0),
        round(int((m[7] or '0')[:6].ljust(6, '0')), -3) % 10 ** 6)
    except ValueError: return None


def _dias(t):
    """'PT12H30M05.5S' -> fracción de día, o None."""
    m = re.fullmatch(r'(-?)P(?:(\d{1,7})D)?(?:T(?:(\d{1,9})H)?(?:(\d{1,9})M)?(?:(\d{1,9}(?:[.,]\d+)?)S)?)?', t or '')
    if not m: return None
    v = int(m[2] or 0) + (int(m[3] or 0) * 3600 + int(m[4] or 0) * 60 + float((m[5] or '0').replace(',', '.'))) / 86400
    return -v if m[1] else v


class Lector:
    def __init__(s, z):
        s.z, s.e = z, Estilos()
        s.nombres, s.faltan, s.expresiones, s.filtros, s.formulas = {}, set(), [], [], []

    def _parte(s, n, tope=TOPE_PARTE):
        try: i = s.z.getinfo(n)
        except KeyError: return None
        if i.flag_bits & 1: raise ValueError(CLAVE)
        if i.file_size > tope or i.file_size > 100 * 2 ** 20 and i.file_size > 400 * max(i.compress_size, 1):
            raise ValueError('El archivo pide demasiada memoria al descomprimirlo')
        return i

    def _arbol(s, n):
        i = s._parte(n)
        if i is None: return None
        with s.z.open(i) as f: return etree.parse(f, etree.XMLParser(resolve_entities=False, no_network=True, load_dtd=False, huge_tree=False)).getroot()

    def leer(s):
        m = s._arbol('META-INF/manifest.xml')
        if m is not None and next(m.iter(q('manifest:encryption-data')), None) is not None or 'encrypted-package' in s.z.namelist(): raise ValueError(CLAVE)
        if s._parte('content.xml', TOPE_XML) is None: raise ValueError('no es una hoja de cálculo')
        r = s._arbol('styles.xml')
        if r is not None:
            for x in r.iterchildren(tag=etree.Element):
                if _nombre(x.tag) == 'office:font-face-decls': s.e.letras(x)
                elif _nombre(x.tag) == 'office:styles': s.e.agregar(x)
                elif _nombre(x.tag) == 'office:automatic-styles': s.e.agregar(x, True)          # LibreOffice deja aquí formatos que usan las celdas
        normal = s.e.fuente(s.e.props('table-cell', 'Default')[0])
        s.e.normal = normal
        s.w = libro_nuevo(normal['name'] or 'Liberation Sans', normal['sz'] or 10)
        s.normal_pt = normal['sz'] or 10
        s.a = Armado(s.w)
        s._contenido()
        s._traducir()
        s._vistas()
        s._nombres()
        faltan = [t for t in ('reglas de color', 'listas y validaciones', 'imágenes, gráficas y formas') if t in s.faltan]
        if faltan: s.a.avisos.mas('No se importan: ' + ', '.join(faltan))
        return s.a.fin()

    def _contenido(s):
        """Recorre content.xml soltando cada celda ya leída."""
        T = {n: q('table:' + n) for n in ('table', 'table-row', 'table-cell', 'covered-table-cell', 'table-column',
            'named-expressions', 'database-range', 'shapes', 'content-validations', 'content-validation')}
        auto, letras, hoja_de = q('office:automatic-styles'), q('office:font-face-decls'), q('office:spreadsheet')
        cond, mapa, marco = q('calcext:conditional-formats'), q('style:map'), q('draw:frame')
        usados, nivel, visto, dentro = set(), 0, False, False
        with s.z.open('content.xml') as f:
            for ev, e in etree.iterparse(f, events=('start', 'end'), tag=[*T.values(), auto, letras, hoja_de, cond, marco], resolve_entities=False, no_network=True,
                                         load_dtd=False, huge_tree=False, remove_comments=True, remove_pis=True):
                t = e.tag
                if ev == 'start':
                    if t == T['table']:
                        nivel += 1
                        if nivel == 1: s._abrir(e, usados)
                    elif t == T['table-row'] and nivel == 1: s.c, s.fila, dentro = 1, [], True
                    elif t == hoja_de: visto = True
                    elif t == cond: s.faltan.add('reglas de color')
                    elif t == marco or t == T['shapes']: s.faltan.add('imágenes, gráficas y formas')
                    elif t == T['content-validation']: s.faltan.add('listas y validaciones')
                    continue
                if t == T['table']:
                    nivel -= 1
                    if nivel == 0: s._cerrar()
                    else: continue
                elif nivel > 1: continue
                elif t == T['table-cell'] or t == T['covered-table-cell']:
                    if dentro: s._celda(e, t == T['table-cell'])
                elif t == T['table-row']:
                    s._fila(e)
                    dentro = False
                elif t == T['table-column'] and nivel: s._columna(e)
                elif t == auto:
                    s.e.agregar(e)
                    if next((x for x in e.iter(mapa) if _nombre(x.getparent().tag) == 'style:style'), None) is not None: s.faltan.add('reglas de color')
                    continue                # los formatos de número se traducen cuando se usan
                elif t == letras: s.e.letras(e)
                elif t == T['named-expressions']: s._apuntar(e, s.a.h.title if nivel else None)
                elif t == T['database-range']:
                    if e.get(q('table:display-filter-buttons')) == 'true' and len(s.filtros) < 1000: s.filtros.append(e.get(q('table:target-range-address')) or '')
                else: continue
                e.clear()
                p = e.getparent()
                if p is not None:
                    while e.getprevious() is not None: del p[0]
        if not visto: raise ValueError('no es una hoja de cálculo')

    # ----- hojas, columnas y filas -----
    def _abrir(s, e, usados):
        if len(usados) >= 2000: raise ValueError('El archivo tiene demasiadas hojas')
        nombre = e.get(q('table:name')) or ''
        s.h = s.a.hoja(titulo(nombre, usados))
        s.nombres.setdefault(nombre, s.h.title)
        if s.e.props('table', e.get(q('table:style-name')))[0].get('table:display') == 'false': s.h.sheet_state = 'hidden'
        s.f, s.col, s.columnas, s.uniones = 1, 1, [], []

    def _columna(s, e):
        n = max(entero(e.get(q('table:number-columns-repeated'))), 1)
        a, z = s.col, min(s.col + n - 1, F.MAXC)
        s.col += n
        if a > F.MAXC: return
        w = puntos(s.e.props('table-column', e.get(q('table:style-name')))[0].get('style:column-width'))
        s.columnas.append((a, z,
            None if w is None else max((w * 96 / 72 - 5) / 7, 0), e.get(q('table:visibility')) in ('collapse', 'filter'), e.get(q('table:default-cell-style-name'))))

    def _de_columna(s, c):
        return next((x[4] for x in s.columnas if x[0] <= c <= x[1]), None)

    def _celda(s, e, visible):
        """Apunta la celda (y sus repetidas a la derecha) en la fila que se está leyendo."""
        d = dict(e.items())             # pedir cada atributo a lxml es lo más lento de todo
        n = max(entero(d.get(q('table:number-columns-repeated'))), 1)
        c, s.c = s.c, s.c + n
        if c > F.MAXC: return
        n = min(n, F.MAXC - c + 1)
        estilo = d.get(q('table:style-name'))
        tipo, formula = d.get(q('office:value-type')) or d.get(q('calcext:value-type')), d.get(q('table:formula'))
        an, al = d.get(q('table:number-columns-spanned')), d.get(q('table:number-rows-spanned'))
        if visible and (an or al):
            an, al = entero(an), entero(al)
            s.uniones.append((s.f, c, s.f + max(al, 1) - 1, c + max(an, 1) - 1))
        if tipo is None and formula is None and not len(e) or not visible:
            s.fila.append((c, n, estilo, None))
            return
        tramos, enlace, nota, parrafos = [], None, None, 0
        for x in e:
            if x.tag == q('text:p') or x.tag == q('text:h'):
                if parrafos: tramos.append(('\n', None))
                parrafos += 1
                if not len(x) and x.text and not _BLANCOS.search(x.text): tramos.append((x.text, None))
                else: enlace = _parrafo(x, tramos, None, enlace)
            elif x.tag == q('office:annotation'): nota = nota or s._nota(x)
        texto = ''.join(t for t, _ in tramos)
        error = d.get(q('calcext:value-type')) == 'error' or bool(formula) and texto[:1] == '#' and re.fullmatch(O._ERROR, texto) is not None
        v = None
        if error: v = texto if re.fullmatch(O._ERROR, texto) else '#VALUE!'
        elif tipo in ('float', 'percentage', 'currency'):
            try: v = float(d.get(q('office:value')))
            except (TypeError, ValueError): v = None
            if v is None or not math.isfinite(v): v = texto or None
            elif v == int(v) and abs(v) < 1e15: v = int(v)
        elif tipo == 'boolean': v = d.get(q('office:boolean-value')) == 'true'
        elif tipo == 'date': v = _fecha(d.get(q('office:date-value'))) or texto or d.get(q('office:date-value'))
        elif tipo == 'time':
            v = _dias(d.get(q('office:time-value')))
            v = texto if v is None else v
        else:
            v = d.get(q('office:string-value'))
            if v is None: v = texto
            if v == '' and (not formula or tipo is None): v = None
            if v and not formula and any(k for _, k in tramos): v = [(t, k) for t, k in tramos if t]
        matriz = None
        if formula and d.get(q('table:number-matrix-rows-spanned')):
            matriz = entero(d.get(q('table:number-matrix-rows-spanned'))), entero(d.get(q('table:number-matrix-columns-spanned')))
        if v is None and not formula and not nota: s.fila.append((c, n, estilo, None))
        else: s.fila.append((c, n, estilo, (tipo, v, formula, error, enlace, nota, matriz)))

    @staticmethod
    def _nota(x):
        r = []
        for p in x.iter(q('text:p')):
            if r: r.append(('\n', None))
            _parrafo(p, r)
        c = x.find(q('dc:creator'))
        return ''.join(t for t, _ in r)[:32767], (c.text or '' if c is not None else '')[:255]

    def _fila(s, e):
        n = max(entero(e.get(q('table:number-rows-repeated'))), 1)
        f, s.f = s.f, s.f + n
        if f > F.MAXF:
            if any(x[3] for x in s.fila): s.a.avisos.mas('%d filas pasaban del final de la hoja y no se abrieron')
            return
        n = min(n, F.MAXF - f + 1)
        d = s.e.props('table-row', e.get(q('table:style-name')))[0]
        alto, oculta = puntos(d.get('style:row-height')), e.get(q('table:visibility')) in ('collapse', 'filter')
        automatico = d.get('style:use-optimal-row-height') != 'false'
        if alto is not None and (automatico and alto <= s.normal_pt * 1.6 or alto <= 0): alto = None
        if alto or oculta: s.a.alto(f, n, alto, oculta)
        propio = e.get(q('table:default-cell-style-name'))
        con_estilo = any(x[4] and s.e.celda(s.a, x[4])[0] is not None for x in s.columnas)
        for c, m, estilo, dato in s.fila:
            if dato is None:
                if estilo or propio: s.a.vacia(f, c, f + n - 1, c + m - 1, s.e.celda(s.a, estilo or propio)[0])
                elif s.columnas:
                    for a, z, _, _, k in s.columnas:
                        if k and a < c + m and z >= c: s.a.vacia(f, max(a, c), f + n - 1, min(z, c + m - 1), s.e.celda(s.a, k)[0])
                continue
            for i in range(f, f + n):
                for j in range(c, c + m): s._poner(i, j, estilo or propio or con_estilo and s._de_columna(j) or None, dato)

    def _poner(s, f, c, nombre, dato):
        tipo, v, formula, error, enlace, nota, matriz = dato
        estilo, formato = s.e.celda(s.a, nombre)
        # Un dato sin formato que le corresponda: se le pone el de su clase
        falta = None
        if tipo == 'date' and isinstance(v, dt.datetime) and not F.es_fecha(formato): falta = 'dd/mm/yyyy' + (' hh:mm' if v.time() != dt.time() else '')
        elif tipo == 'time' and isinstance(v, (int, float)) and not F.es_fecha(formato): falta = 'hh:mm:ss' if 0 <= v < 1 else '[h]:mm:ss'
        elif tipo == 'percentage' and formato == 'General': falta = '0%' if isinstance(v, int) or round(v * 100, 9) % 1 == 0 else '0.00%'
        if falta:
            formato = falta
            k = nombre, falta
            if k not in s.e.memo:
                x = Cell(s.h, 1, 1)
                if estilo is not None: x._style = type(estilo)(estilo)
                x.number_format = falta
                s.e.memo[k] = x._style, falta
            estilo = s.e.memo[k][0]
        if isinstance(v, list) and len({k for _, k in v}) == 1:          # todo el texto con la misma letra: es de la celda
            k = nombre, 'letra', v[0][1]
            if k not in s.e.memo:
                x = Cell(s.h, 1, 1)
                if estilo is not None: x._style = type(estilo)(estilo)
                x.font = Font(**{a: b for a, b in s._fuente_de(nombre, v[0][1]).items() if b is not None})
                s.e.memo[k] = x._style, formato
            estilo, v = s.e.memo[k][0], ''.join(t for t, _ in v)
        if formula in ('of:=TRUE()', 'of:=FALSE()'): formula, v = None, formula == 'of:=TRUE()'          # así guarda LibreOffice un sí o no
        elif error and formula == 'of:=' + v: formula = None
        if error: x = s.a.error(f, c, v, estilo)
        else:
            if tipo == 'time' and isinstance(v, (int, float)): v = fecha(v, formato)
            if isinstance(v, dt.datetime) and v.year < 1900: v = v.strftime('%Y-%m-%d')
            if isinstance(v, list): v = s._partes(v, nombre)
            x = s.a.poner(f, c, v, estilo)
        if formula: s.formulas.append((x, formula, matriz))
        if enlace and len(enlace) < 2084: s._enlazar(x, enlace)
        if nota: x.comment = Comment(nota[0], nota[1])

    def _traducir(s):
        """Pone las fórmulas al final, cuando ya se sabe cómo quedó el nombre de cada hoja."""
        for x, f, matriz in s.formulas:
            if x.parent._cells.get((x.row, x.column)) is not x: continue          # la tapó una zona unida
            try: f = O.a_excel(f, s.nombres)
            except O.NoTraducible: f = ''
            if not 1 < len(f) <= 8192:
                s.a.avisos.mas('%d fórmulas no existen en Excel y se quedaron con su resultado')
                continue
            v = x._value
            if v is not None: s.w.viejos[x.parent.title, x.row, x.column] = \
                F.to_excel(v) if isinstance(v, (dt.date, dt.time, dt.timedelta)) else str(v) if isinstance(v, list) else v
            if matriz:
                c, d = min(x.column + max(matriz[1], 1) - 1, F.MAXC), min(x.row + max(matriz[0], 1) - 1, F.MAXF)
                f = ArrayFormula('%s:%s%d' % (x.coordinate, letra(c), d), f)
            x._value, x.data_type = f, 'f'

    def _fuente_de(s, celda, tramo=None):
        """Letra de una celda o de un tramo de su texto."""
        r = dict(s.e.props('table-cell', celda or 'Default')[0])
        propio = s.e.props('text', tramo)[0] if tramo else {}
        if 'fo:color' in propio: r.pop('style:use-window-font-color', None)
        return s.e.fuente({**r, **propio})

    def _partes(s, tramos, nombre):
        """Texto con letra distinta por partes -> CellRichText, o texto simple si todo es igual."""
        normal = s._fuente_de(nombre)
        r = CellRichText()
        for t, k in tramos:
            t = s.a.texto(t)
            p = s._fuente_de(nombre, k) if k else normal
            if p == normal: r.append(t)
            else: r.append(TextBlock(InlineFont(**{('rFont' if a == 'name' else a): b for a, b in p.items() if b not in (None, False)}), t))
        return r if any(isinstance(x, TextBlock) for x in r) and sum(len(str(x)) for x in r) <= 32767 else ''.join(t for t, _ in tramos)

    def _enlazar(s, x, url):
        a = x.coordinate
        if url[0] != '#': x._hyperlink = Hyperlink(ref=a, target=url)
        else:
            try: lugar = O.ref_a_excel(url[1:], s.nombres)
            except O.NoTraducible: lugar = url[1:]
            x._hyperlink = Hyperlink(ref=a, location=lugar)

    def _cerrar(s):
        """Fin de una hoja: columnas, zonas unidas y celdas vacías con formato."""
        s.a.cerrar()
        for u in s.uniones: s.a.unir(*u)
        cola = s.columnas[-1] if s.columnas and s.columnas[-1][1] - s.columnas[-1][0] >= 300 and not s.columnas[-1][3] else None
        if cola and cola[2]: s.h.sheet_format.defaultColWidth = round(cola[2], 2)
        for x in s.columnas:
            a, z, w, oculta, k = x
            estilo = s.e.celda(s.a, k)[0] if k else None
            if x is cola and estilo is None or not (w or oculta or estilo is not None): continue
            if cola and w == cola[2] and not oculta and estilo is None: continue
            grupos = [(a, z)] if z - a >= 300 else [(c, c) for c in range(a, z + 1)]
            for b, d in grupos:
                y = ColumnDimension(s.h, index=letra(b), width=round(w, 2) if w else 13, hidden=oculta, min=b, max=d)
                if estilo is not None: y._style = type(estilo)(estilo)
                s.h.column_dimensions[letra(b)] = y
        s.columnas, s.uniones, s.fila = [], [], []

    # ----- lo que va aparte -----
    def _apuntar(s, e, hoja):
        for x in e.iterchildren(tag=etree.Element):
            if len(s.expresiones) < 20000: s.expresiones.append((x.get(q('table:name')), x.get(q('table:cell-range-address')), x.get(q('table:expression')), hoja))

    def _nombres(s):
        perdidos = 0
        for nombre, rango, formula, hoja in s.expresiones:
            try:
                if not nombre or not re.fullmatch(r'[^\W\d][\w.]*', nombre) or re.fullmatch(r'[A-Za-z]{1,3}\d+|[RrCc]', nombre): raise O.NoTraducible(nombre)
                t = O.ref_a_excel(rango, s.nombres) if rango else \
                    O.a_excel(formula if '=' in (formula or '')[:6] else 'of:=' + (formula or '')[3 * (formula or '').startswith('of:'):], s.nombres)[1:]
                (s.w[hoja] if hoja else s.w).defined_names[nombre] = DefinedName(nombre, attr_text=t)
            except O.NoTraducible: perdidos += 1
        if perdidos: s.a.avisos.mas('%d nombres de rango no se pudieron importar', perdidos)
        for r in s.filtros:
            try: t = O.ref_a_excel(r, s.nombres)
            except O.NoTraducible: continue
            _, h, c = F.partir_ref(t)
            if h in s.w.sheetnames and re.fullmatch(r'\$?[A-Z]+\$?\d+:\$?[A-Z]+\$?\d+', c): s.w[h].auto_filter.ref = c.replace('$', '')

    def _vistas(s):
        """Paneles fijos, hoja activa y cuadrícula, de settings.xml."""
        r = s._arbol('settings.xml')
        if r is None: return
        nombre = q('config:name')
        vista = next((x for x in r.iter(q('config:config-item-map-indexed')) if x.get(nombre) == 'Views'), None)
        if vista is None or not len(vista): return
        for x in vista[0]:
            if x.get(nombre) == 'ActiveTable':
                t = s.nombres.get(x.text, x.text)
                if t in s.w.sheetnames: s.w.active = s.w.sheetnames.index(t)
            if x.get(nombre) != 'Tables': continue
            for hoja in x.iterchildren(tag=etree.Element):
                t = s.nombres.get(hoja.get(nombre), hoja.get(nombre))
                if t not in s.w.sheetnames: continue
                d = {y.get(nombre): y.text or '' for y in hoja}
                c = entero(d.get('HorizontalSplitPosition'), 0) if d.get('HorizontalSplitMode') == '2' else 0
                f = entero(d.get('VerticalSplitPosition'), 0) if d.get('VerticalSplitMode') == '2' else 0
                if (f or c) and 0 <= f < F.MAXF and 0 <= c < F.MAXC: s.w[t].freeze_panes = '%s%d' % (letra(c + 1), f + 1)
                if d.get('ShowGrid') == 'false': s.w[t].sheet_view.showGridLines = False


def leer_bytes(b):
    """Libro de openpyxl con el contenido de un .ods. ValueError con el motivo si no se puede."""
    with zipfile.ZipFile(io.BytesIO(b)) as z: return Lector(z).leer()
