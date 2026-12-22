"""Leer hojas .xls (BIFF8 de Excel 97-2003 y BIFF5 de Excel 5 y 95) sin LibreOffice. Sin GTK.

El contenedor lo abre ole.py; aquí se recorren los registros del libro. Las fórmulas van en xls_formulas.py."""
import re, struct
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.styles.colors import COLOR_INDEX
from openpyxl.styles.numbers import BUILTIN_FORMATS
from openpyxl.utils import get_column_letter as letra
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.dimensions import ColumnDimension
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.hyperlink import Hyperlink
import formulas as F
import openformula as O
from hojas_ajenas import CLAVE, Armado, DemasiadoGrande, fecha, libro_nuevo, titulo
from ole import Ole
from xls_formulas import ERRORES, Decodificador, NoSeDecodifica, cadena

TRAMAS = ('none solid mediumGray darkGray lightGray darkHorizontal darkVertical darkDown darkUp darkGrid darkTrellis lightHorizontal lightVertical '
          'lightDown lightUp lightGrid lightTrellis gray125 gray0625').split()
LINEAS = (None, 'thin', 'medium', 'dashed', 'dotted', 'thick', 'double', 'hair',
    'mediumDashed', 'dashDot', 'mediumDashDot', 'dashDotDot', 'mediumDashDotDot', 'slantDashDot')
CONTINUE = 0x3C
_CABEZA = struct.Struct('<HH')
_CELDA = struct.Struct('<HHH')
_URL = bytes.fromhex('E0C9EA79F9BACE118C8200AA004BA90B')
_RUTA = bytes.fromhex('0303000000000000C000000000000046')


def _rk(n):
    """Número comprimido en 30 bits."""
    v = (n - (1 << 32) if n & 0x80000000 else n) >> 2 if n & 2 else struct.unpack('<d', b'\0\0\0\0' + struct.pack('<I', n & 0xFFFFFFFC))[0]
    return v / 100 if n & 1 else v


def _limpio(v):
    """Excel guarda todo con decimales: 5.0 -> 5."""
    if v != v or v in (float('inf'), float('-inf')): return '#NUM!'
    return int(v) if v == int(v) and abs(v) < 1e15 else v


class _Cadenas:
    """La tabla de textos compartidos, que sigue de un registro CONTINUE a otro: al cortarse un texto se repite su marca de ancho."""

    def __init__(s, partes): s.p, s.i, s.j = partes, 0, 0

    def _hay(s):
        while s.i < len(s.p) and s.j >= len(s.p[s.i]): s.i, s.j = s.i + 1, 0
        return s.i < len(s.p)

    def bytes_(s, n):
        r = b''
        while n:
            if not s._hay(): raise ValueError('El archivo está dañado: faltan textos')
            x = s.p[s.i][s.j:s.j + n]
            s.j += len(x)
            n -= len(x)
            r += x
        return r

    def saltar(s, n):
        while n and s._hay():
            k = min(n, len(s.p[s.i]) - s.j)
            s.j += k
            n -= k

    def una(s):
        """(texto, partes con letra propia) o texto."""
        n, marca = struct.unpack('<HB', s.bytes_(3))
        partes = struct.unpack('<H', s.bytes_(2))[0] if marca & 8 else 0
        extra = struct.unpack('<I', s.bytes_(4))[0] if marca & 4 else 0
        ancha, r = marca & 1, []
        while n:
            if s.i >= len(s.p) or s.j >= len(s.p[s.i]):
                if not s._hay(): raise ValueError('El archivo está dañado: faltan textos')
                ancha = s.p[s.i][0] & 1
                s.j = 1
                if not s._hay(): raise ValueError('El archivo está dañado: faltan textos')
            k = min(n, (len(s.p[s.i]) - s.j) // (2 if ancha else 1))
            if not k: raise ValueError('El archivo está dañado: un texto está cortado')
            fin = s.j + k * (2 if ancha else 1)
            r.append(s.p[s.i][s.j:fin].decode('utf-16-le' if ancha else 'latin-1', 'surrogatepass'))
            s.j = fin
            n -= k
        t = ''.join(r)
        if ancha or len(r) > 1: t = t.encode('utf-16-le', 'surrogatepass').decode('utf-16-le', 'replace')          # une pares cortados
        tramos = list(struct.iter_unpack('<HH', s.bytes_(4 * partes))) if partes else None
        s.saltar(extra)
        return (t, tramos) if tramos else t


class Lector:
    def __init__(s, b):
        s.b = b
        s.fuentes, s.xf, s.formatos, s.sst, s.hojas_xls = [], [], dict(BUILTIN_FORMATS), [], []
        s.nombres, s.crudos, s.libros, s.ext, s.ext5 = [], [], [], [], []
        s.codec, s.base1904, s.activa, s.incompleto = 'cp1252', False, 0, False
        s.color = {i: 'FF' + c[-6:] for i, c in enumerate(COLOR_INDEX[:64])}
        s.memo, s.faltan, s.filtradas = {}, set(), set()
        s.dec = Decodificador(s)

    def registros(s, i):
        """(clase, datos) desde `i`; los CONTINUE salen aparte."""
        b, n = s.b, len(s.b)
        while i + 4 <= n:
            t, largo = _CABEZA.unpack_from(b, i)
            i += 4
            if i + largo > n:
                s.incompleto = True
                return
            yield t, b[i:i + largo]
            i += largo
        s.incompleto = True

    # ----- libro -----
    def leer(s):
        g = s.registros(0)
        t, d = next(g, (0, b''))
        if t != 0x809 or len(d) < 4: raise ValueError('El archivo está dañado: no empieza como un libro de Excel')
        s.biff8 = struct.unpack_from('<H', d)[0] == 0x600
        if not s.biff8 and struct.unpack_from('<H', d)[0] != 0x500: raise ValueError('es de una versión de Excel que no se conoce')
        partes = None
        for t, d in g:
            if t == CONTINUE:
                if partes is not None: partes.append(d)
                continue
            if partes is not None: s._textos(partes)
            partes = None
            if t == 0x0A: break
            if t == 0x2F: raise ValueError(CLAVE)
            if t == 0xFC: partes = [d]
            else: s._global(t, d)
        else: raise ValueError('El archivo está dañado: le falta el final')
        if partes is not None: s._textos(partes)
        n = s.fuentes[0] if s.fuentes else {}
        s.w = libro_nuevo(n.get('name') or 'Arial', n.get('sz') or 10)
        s.a = Armado(s.w)
        usados = set()
        s.titulos = [titulo(h[1], usados) for h in s.hojas_xls]
        s._leer_nombres()
        vistos = set()
        for (pos, _, oculta, clase), nombre in zip(s.hojas_xls, s.titulos):
            if clase == 2: s.faltan.add('hojas de gráfica')
            if clase or pos in vistos: continue
            vistos.add(pos)
            h = s.a.hoja(nombre)
            if oculta: h.sheet_state = 'veryHidden' if oculta == 2 else 'hidden'
            Hoja(s, h).leer(pos)
        activa = s.titulos[s.activa] if s.activa < len(s.titulos) else None
        if activa in s.w.sheetnames: s.w.active = s.w.sheetnames.index(activa)
        s._poner_nombres()
        orden = 'reglas de color', 'listas y validaciones', 'imágenes, gráficas y formas', 'hojas de gráfica', 'tablas de datos'
        if s.faltan: s.a.avisos.mas('No se importan: ' + ', '.join(x for x in orden if x in s.faltan))
        if s.incompleto: s.a.avisos.mas('El archivo está incompleto: se abrió lo que se pudo leer')
        return s.a.fin()

    def _textos(s, partes):
        n = struct.unpack_from('<I', partes[0], 4)[0]
        c = _Cadenas([partes[0][8:], *partes[1:]])
        try:
            for _ in range(n): s.sst.append(c.una())
        except (ValueError, IndexError, struct.error): s.incompleto = True

    def _corta(s, d, i):
        """Texto con el largo en un byte."""
        t, _ = cadena(d, i + 1, d[i], s.biff8)
        return t if s.biff8 else t.decode(s.codec, 'replace')

    def _global(s, t, d):
        try:
            if t == 0x85:
                pos, oculta, clase = struct.unpack_from('<IBB', d)
                if len(s.hojas_xls) < 2000: s.hojas_xls.append((pos, s._corta(d, 6), oculta & 3, clase))
            elif t == 0x31: s._fuente(d)
            elif t == 0xE0: s.xf.append(d)
            elif t == 0x41E:
                n = struct.unpack_from('<H', d)[0]
                s.formatos[n] = cadena(d, 4, struct.unpack_from('<H', d, 2)[0], True)[0] if s.biff8 else s._corta(d, 2)
            elif t == 0x92:
                for i in range(min(struct.unpack_from('<H', d)[0], 56)): s.color[8 + i] = 'FF' + d[2 + 4 * i:5 + 4 * i].hex().upper()
            elif t == 0x22: s.base1904 = d[:1] == b'\1'
            elif t == 0x42:
                n = struct.unpack_from('<H', d)[0]
                s.codec = {10000: 'mac_roman', 32768: 'mac_roman', 32769: 'cp1252', 1200: 'cp1252'}.get(n, 'cp%d' % n)
                try: b''.decode(s.codec)
                except LookupError: s.codec = 'cp1252'
            elif t == 0x3D: s.activa = struct.unpack_from('<H', d, 10)[0]
            elif t == 0x1AE: s.libros.append([d[2:4], []])
            elif t == 0x23:
                n = s._corta(d, 6)
                if s.biff8 and s.libros: s.libros[-1][1].append(n)
                elif not s.biff8 and s.ext5: s.ext5[-1][1].append(n)
            elif t == 0x17:
                if s.biff8: s.ext += list(struct.iter_unpack('<HHH', d[2:2 + 6 * struct.unpack_from('<H', d)[0]]))
                else: s.ext5.append([d[1:1 + d[0] + (d[1:2] == b'\3')], []])
            elif t == 0x18: s.crudos.append(d)
        except (struct.error, IndexError, NoSeDecodifica): s.incompleto = True

    def _fuente(s, d):
        alto, op, icv, peso, pos, sub = struct.unpack_from('<HHHHHB', d)
        r = {'name': s._corta(d, 14), 'sz': round(min(max(alto / 20, 1), 409), 2)}
        if peso >= 600: r['b'] = True
        if op & 2: r['i'] = True
        if op & 8: r['strike'] = True
        if sub: r['u'] = {1: 'single', 2: 'double', 0x21: 'singleAccounting', 0x22: 'doubleAccounting'}.get(sub, 'single')
        if pos in (1, 2): r['vertAlign'] = 'superscript' if pos == 1 else 'subscript'
        if icv in s.color or icv < 64: r['color'] = icv          # la paleta puede venir después
        s.fuentes.append(r)

    def fuente(s, i):
        if i >= 4: i -= 1                       # el número 4 no existe
        r = dict(s.fuentes[i]) if i < len(s.fuentes) else {}
        if 'color' in r: r['color'] = s.color.get(r['color'], 'FF000000')
        return r

    # ----- nombres y otras hojas -----
    def externas(s, i, a=None, z=None):
        """Prefijo de hoja de una referencia ('Hoja 1'!)."""
        if s.biff8:
            libro, a, z = s.ext[i]
            if s.libros[libro][0] != b'\1\4': raise NoSeDecodifica('otro libro')
        elif i >= 0:
            t = s.ext5[i - 1][0] if i else b''
            if t[:1] == b'\2': return ''
            if t[:1] != b'\3': raise NoSeDecodifica('otro libro')
        if a >= 0xFFFE or z >= 0xFFFE: return '#REF!'
        if a == z: return O.citar(s.titulos[a]) + '!'
        a, z = s.titulos[a], s.titulos[z]
        return a + ':' + z + '!' if O.citar(a) == a and O.citar(z) == z else "'%s:%s'!" % (a.replace("'", "''"), z.replace("'", "''"))

    def nombre_externo(s, i, n):
        """Función de un complemento, o un nombre de este mismo libro."""
        if s.biff8:
            libro = s.libros[s.ext[i][0]]
            if libro[0] == b'\1\4': return s.nombres[n - 1] or ''
            if libro[0] != b'\1\x3a': raise NoSeDecodifica('otro libro')
            return libro[1][n - 1]
        if i < 0: return s.nombres[n - 1] or ''
        return s.ext5[i - 1][1][n - 1]

    def _leer_nombres(s):
        """Primero todos los nombres: una fórmula puede usar uno que está más adelante."""
        s.definidos = []
        for d in s.crudos:
            nombre = None
            try:
                op, _, largo, n, _, hoja = struct.unpack_from('<HBBHHH', d)
                nombre, i = cadena(d, 14, largo, s.biff8)
                if not s.biff8: nombre = nombre.decode(s.codec, 'replace')
                s.definidos.append((op, nombre, d[i:i + n], d[i + n:], hoja))
                if op & 0x20 or not re.fullmatch(r'[^\W\d\\][\w.\\?]*', nombre): nombre = None
            except (struct.error, IndexError, NoSeDecodifica): s.definidos.append((0x20, '', b'', b'', 0))
            s.nombres.append(nombre)

    def _poner_nombres(s):
        perdidos = 0
        for (op, nombre, b, extra, hoja), bueno in zip(s.definidos, s.nombres):
            h = s.titulos[hoja - 1] if 0 < hoja <= len(s.titulos) else None
            if h and h not in s.w.sheetnames: continue
            filtro = op & 0x20 and nombre == '\r' and h
            if not filtro and (op & 0x20 or not bueno or op & 0xE or bueno.lower().startswith('_xl')): continue
            try: t = s.dec.texto(b, extra)
            except NoSeDecodifica:
                perdidos += 1
                continue
            if filtro:
                c = F.partir_ref(t)[2].replace('$', '')
                if re.fullmatch(r'[A-Z]+\d+:[A-Z]+\d+', c) and h in s.filtradas: s.w[h].auto_filter.ref = c
            else: (s.w[h] if h else s.w).defined_names[bueno] = DefinedName(bueno, attr_text=t)
        if perdidos: s.a.avisos.mas('%d nombres de rango no se pudieron importar', perdidos)

    # ----- estilos -----
    def estilo(s, i):
        """(estilo, formato de número, si es fecha) del formato número `i`."""
        r = s.memo.get(i)
        if r is None:
            try: r = s._estilo(i)
            except (struct.error, IndexError): r = None, 'General', False
            s.memo[i] = r
        return r

    def _estilo(s, i):
        d = s.xf[i]
        nf, nn, op, al = struct.unpack_from('<HHHB', d)
        formato = s.formatos.get(nn) or 'General'
        formato = re.sub(r'\\(.)', lambda m: m[1] if m[1] in '- ' else m[0], formato)          # «\\-» y «-» se ven igual
        if formato.lower() == 'general' or formato.upper() in ('GENERAL', 'ESTÁNDAR', 'STANDARD'): formato = 'General'
        x = {'formato': formato}
        if nf: x['letra_'] = Font(**s.fuente(nf))
        a = {'horizontal': (None, 'left', 'center', 'right', 'fill', 'justify', 'centerContinuous', 'distributed')[al & 7],
             'vertical': ('top', 'center', None, 'justify', 'distributed', None, None, None)[al >> 4 & 7]}
        if al & 8: a['wrap_text'] = True
        if s.biff8:
            giro, sangria = d[7], d[8]
            b1, b2, rell = struct.unpack_from('<IIH', d, 10)
            if giro == 255 or giro <= 180: a['textRotation'] = giro
            if sangria & 15: a['indent'] = sangria & 15
            if sangria & 16: a['shrink_to_fit'] = True
            trama, frente, fondo = b2 >> 26, rell & 127, rell >> 7 & 127
            lados = {'left': (b1 & 15, b1 >> 16 & 127), 'right': (b1 >> 4 & 15, b1 >> 23 & 127),
                'top': (b1 >> 8 & 15, b2 & 127), 'bottom': (b1 >> 12 & 15, b2 >> 7 & 127)}
            if b1 >> 30: lados['diagonal'] = b2 >> 21 & 15, b2 >> 14 & 127
        else:
            b2, b1 = struct.unpack_from('<II', d, 8)
            a['textRotation'] = (0, 255, 90, 180)[d[7] & 3]
            trama, frente, fondo = b2 >> 16 & 63, b2 & 127, b2 >> 7 & 127
            lados = {'top': (b1 & 7, b1 >> 9 & 127), 'left': (b1 >> 3 & 7, b1 >> 16 & 127),
                'right': (b1 >> 6 & 7, b1 >> 23 & 127), 'bottom': (b2 >> 22 & 7, b2 >> 25)}
        if any(a.values()): x['alineacion'] = Alignment(**{k: v for k, v in a.items() if v})
        borde = {k: Side(LINEAS[n], color=s.color.get(c, 'FF000000')) for k, (n, c) in lados.items() if 0 < n < len(LINEAS)}
        if 'diagonal' in borde: borde.update(diagonalDown=bool(b1 >> 30 & 1), diagonalUp=bool(b1 >> 31))
        if borde: x['borde'] = Border(**borde)
        if 0 < trama < len(TRAMAS):
            x['relleno'] = PatternFill(TRAMAS[trama], fgColor=s.color.get(frente, 'FF000000'), bgColor=s.color.get(fondo, 'FFFFFFFF'))
        if op & 3 != 1: x['proteccion'] = Protection(locked=bool(op & 1), hidden=bool(op & 2))
        return s.a.estilo(**x), formato, F.es_fecha(formato)


class Hoja:
    """Lee una hoja de celdas."""

    def __init__(s, l, h):
        s.l, s.h, s.a = l, h, l.a
        s.pendientes, s.compartidas, s.uniones, s.textos, s.notas, s.enlaces = [], {}, [], {}, [], []
        s.alto, s.ancho, s.columnas, s.matrices = 12.75, None, [], []

    def leer(s, pos):
        l, dentro = s.l, 0
        g = l.registros(pos)
        t, d = next(g, (0, b''))
        if t != 0x809:
            l.incompleto = True
            return
        previo = None                       # la fórmula o el cuadro de texto que espera el registro siguiente
        for t, d in g:
            if t == 0x809: dentro += 1
            elif t == 0x0A:
                if not dentro: break
                dentro -= 1
            elif not dentro:
                f = s.HACE.get(t)
                if f:
                    try: previo = f(s, d, previo)
                    except DemasiadoGrande: raise
                    except (struct.error, IndexError, NoSeDecodifica, ValueError, OverflowError): l.incompleto = True
                elif t in (0x1B0, 0x879): l.faltan.add('reglas de color')
                elif t == 0x1BE: l.faltan.add('listas y validaciones')
        s._terminar()

    # ----- datos -----
    def _valor(s, v, formato, es_fecha):
        """Número guardado -> valor de la celda, con su fecha si le toca."""
        if es_fecha:
            if s.l.base1904 and re.search('[yd]', re.sub(r'"[^"]*"|\\.|\[[^\]]*\]', '', formato), re.I): v += 1462
            return fecha(v, formato)
        return _limpio(v)

    def _numero(s, f, c, xf, v):
        estilo, formato, es_fecha = s.l.estilo(xf)
        s.a.poner(f + 1, c + 1, s._valor(v, formato, es_fecha), estilo)

    def _rk(s, d, _):
        f, c, xf, n = struct.unpack_from('<HHHI', d)
        s._numero(f, c, xf, _rk(n))

    def _mulrk(s, d, _):
        f, c = struct.unpack_from('<HH', d)
        for xf, n in struct.iter_unpack('<HI', d[4:4 + (len(d) - 6) // 6 * 6]):
            s._numero(f, c, xf, _rk(n))
            c += 1

    def _number(s, d, _):
        f, c, xf, v = struct.unpack_from('<HHHd', d)
        s._numero(f, c, xf, v)

    def _labelsst(s, d, _):
        f, c, xf, i = struct.unpack_from('<HHHI', d)
        if i >= len(s.l.sst):
            s.l.incompleto = True
            return
        t = s.l.sst[i]
        if t: s.a.poner(f + 1, c + 1, t if isinstance(t, str) else s._partes(*t, xf), s.l.estilo(xf)[0])

    def _label(s, d, _):
        f, c, xf, n = struct.unpack_from('<HHHH', d)
        t, i = cadena(d, 8, n, s.l.biff8)
        if not s.l.biff8: t = t.decode(s.l.codec, 'replace')
        if t: s.a.poner(f + 1, c + 1, t, s.l.estilo(xf)[0])

    def _partes(s, t, tramos, xf):
        """Texto con letra distinta por partes."""
        r, a, fuente = CellRichText(), 0, None
        normal = s.l.fuente(struct.unpack_from('<H', s.l.xf[xf])[0]) if xf < len(s.l.xf) else {}
        negro = lambda p: {'color': 'FF000000', **p}
        for i, n in [*tramos, (len(t), None)]:
            if i > a:
                x = s.a.texto(t[a:i])
                p = {('rFont' if k == 'name' else k): v for k, v in s.l.fuente(fuente).items()} \
                    if fuente is not None and negro(s.l.fuente(fuente)) != negro(normal) else None
                r.append(TextBlock(InlineFont(**p), x) if p else x)
                a = i
            fuente = n
        return r if len(t) <= 32767 and any(isinstance(x, TextBlock) for x in r) else t

    def _boolerr(s, d, _):
        f, c, xf, v, error = struct.unpack_from('<HHHBB', d)
        if error: s.a.error(f + 1, c + 1, ERRORES.get(v, '#VALUE!'), s.l.estilo(xf)[0])
        else: s.a.poner(f + 1, c + 1, bool(v), s.l.estilo(xf)[0])

    def _blank(s, d, _):
        f, c, xf = _CELDA.unpack_from(d)
        s.a.vacia(f + 1, c + 1, f + 1, c + 1, s.l.estilo(xf)[0])

    def _mulblank(s, d, _):
        f, c = struct.unpack_from('<HH', d)
        for (xf,) in struct.iter_unpack('<H', d[4:4 + (len(d) - 6) // 2 * 2]):
            s.a.vacia(f + 1, c + 1, f + 1, c + 1, s.l.estilo(xf)[0])
            c += 1

    # ----- fórmulas -----
    def _formula(s, d, _):
        f, c, xf = _CELDA.unpack_from(d)
        n = struct.unpack_from('<H', d, 20)[0]
        estilo, formato, es_fecha = s.l.estilo(xf)
        espera = False
        if d[12:14] == b'\xff\xff':
            clase = d[6]
            v = bool(d[8]) if clase == 1 else ERRORES.get(d[8], '#VALUE!') if clase == 2 else ''
            espera = clase == 0
        else: v = s._valor(struct.unpack_from('<d', d, 6)[0], formato, es_fecha)
        x = s.a.poner(f + 1, c + 1, v, estilo)
        if v == '': x._value = ''
        s.pendientes.append((x, d[22:22 + n], d[22 + n:]))
        return x if espera else None

    def _string(s, d, x):
        """Resultado de texto de la fórmula anterior."""
        if x is None: return
        n = struct.unpack_from('<H', d)[0]
        if s.l.biff8:
            ancha = d[2] & 1
            t = d[3:3 + n * (2 if ancha else 1)].decode('utf-16-le' if ancha else 'latin-1', 'replace')
        else: t = d[2:2 + n].decode(s.l.codec, 'replace')
        x._value = s.a.texto(t)

    def _compartida(s, d, previo):
        f1, f2, c1, c2 = struct.unpack_from('<HHBB', d)
        n = struct.unpack_from('<H', d, 8)[0]
        if s.pendientes: s.compartidas[s.pendientes[-1][0].row - 1, s.pendientes[-1][0].column - 1] = None, d[10:10 + n], d[10 + n:]
        s.compartidas[f1, c1] = None, d[10:10 + n], d[10 + n:]
        return previo

    def _matriz(s, d, previo):
        f1, f2, c1, c2 = struct.unpack_from('<HHBB', d)
        n = struct.unpack_from('<H', d, 12)[0]
        if f1 <= f2 and c1 <= c2: s.compartidas[f1, c1] = (f1, c1, f2, c2), d[14:14 + n], d[14 + n:]
        return previo

    def _terminar(s):
        s._poner_formulas()
        for x in s.uniones: s.a.unir(*x)
        s.a.cerrar()
        s._medidas()
        for f, c, t, autor in s.notas:
            if not t: continue
            x = s.h._cells.get((f, c))
            if x is None: x = s.a.poner(f, c, None)
            if hasattr(x, '_comment'): x.comment = Comment(t, autor)
        for f, c, url, lugar in s.enlaces:
            x = s.h._cells.get((f, c))
            if x is not None and hasattr(x, '_hyperlink'): x._hyperlink = Hyperlink(ref=x.coordinate, target=url, location=lugar)

    def _poner_formulas(s):
        for x, b, extra in s.pendientes:
            f, c = x.row - 1, x.column - 1
            v, es, zona = x._value, None, None
            try:
                if b[:1] in (b'\1', b'\2') and len(b) >= 5:
                    zona, b2, extra = s.compartidas[struct.unpack_from('<HH', b, 1)] if b[0] == 1 else (None, b'', b'')
                    if zona and (f, c) != zona[:2]: continue          # las demás celdas de una matriz solo guardan su valor
                    b = b2
                if len(b) == 2 and b[0] in (0x1C, 0x1D) and not zona:          # =VERDADERO o =#N/A: es un dato, no un cálculo
                    if b[0] == 0x1C: x.data_type = 'e'
                    continue
                t = '=' + s.l.dec.texto(b, extra, f, c)
                if len(t) <= 8192: es = t
            except (NoSeDecodifica, KeyError): pass
            if es is None:
                s.a.avisos.mas('%d fórmulas no se pudieron leer y se quedaron con su resultado')
                if isinstance(v, str) and v in ERRORES.values(): x.data_type = 'e'
                continue
            if zona: es = ArrayFormula('%s:%s%d' % (x.coordinate, letra(zona[3] + 1), zona[2] + 1), es)
            if v is not None: s.a.w.viejos[s.h.title, f + 1, c + 1] = F.to_excel(v) if x.data_type == 'd' else v
            x._value, x.data_type = es, 'f'

    # ----- medidas y vista -----
    def _fila(s, d, _):
        f, _, _, alto, _, _, op = struct.unpack_from('<HHHHHHI', d)
        pt = (alto & 0x7FFF) / 20
        if not (op & 0x40 or pt > s.alto * 1.25) or alto & 0x8000 or not pt: pt = None
        if pt or op & 0x20: s.a.alto(f + 1, 1, pt, bool(op & 0x20))

    def _columna(s, d, _):
        a, z, ancho, xf, op = struct.unpack_from('<HHHHH', d)
        if a <= z and a < 256: s.columnas.append((a + 1, min(z, 255) + 1, ancho / 256, bool(op & 1), xf))

    def _medidas(s):
        if s.ancho: s.h.sheet_format.defaultColWidth = round(s.ancho, 2)
        cola = next((x for x in s.columnas if x[1] >= 256 and x[1] - x[0] > 30 and not x[3]), None)          # «todas las demás»
        if cola: s.h.sheet_format.defaultColWidth = round(cola[2], 2)
        for a, z, ancho, oculta, xf in s.columnas:
            estilo = s.l.estilo(xf)[0]
            if cola and ancho == cola[2] and not oculta and estilo is None: continue
            for c in range(a, z + 1):
                y = s.h.column_dimensions[letra(c)] = ColumnDimension(s.h, index=letra(c), width=round(ancho, 2) or 13, hidden=oculta, min=c, max=c)
                if estilo is not None: y._style = type(estilo)(estilo)

    def _defcol(s, d, _): s.ancho = s.ancho or (struct.unpack_from('<H', d)[0] * 7 + 5) / 7

    def _estandar(s, d, _): s.ancho = struct.unpack_from('<H', d)[0] / 256

    def _defalto(s, d, _): s.alto = struct.unpack_from('<H', d, 2)[0] / 20 or 12.75

    def _unidas(s, d, _):
        for f1, f2, c1, c2 in struct.iter_unpack('<HHHH', d[2:2 + (len(d) - 2) // 8 * 8]): s.uniones.append((f1 + 1, c1 + 1, f2 + 1, c2 + 1))

    def _ventana(s, d, _):
        op = struct.unpack_from('<H', d)[0]
        s.fijos = bool(op & 8)
        if not op & 2: s.h.sheet_view.showGridLines = False

    fijos = False

    def _panel(s, d, _):
        c, f = struct.unpack_from('<HH', d)
        if s.fijos and (f or c) and c < 256: s.h.freeze_panes = '%s%d' % (letra(c + 1), f + 1)

    def _filtro(s, d, _): s.l.filtradas.add(s.h.title)          # el rango está en un nombre del libro

    # ----- comentarios y enlaces -----
    def _objeto(s, d, _):
        if not s.l.biff8:
            s.l.faltan.add('imágenes, gráficas y formas')
            return None
        clase, n = struct.unpack_from('<HH', d, 4)
        if clase not in (0x19, 0x14): s.l.faltan.add('imágenes, gráficas y formas')
        return ('objeto', n) if clase == 0x19 else None

    def _cuadro(s, d, previo):
        return ('texto', previo[1], struct.unpack_from('<H', d, 10)[0]) if isinstance(previo, tuple) and previo[0] == 'objeto' else None

    def _continua(s, d, previo):
        if not isinstance(previo, tuple) or previo[0] != 'texto' or not previo[2]: return previo if not isinstance(previo, tuple) else None
        ancha = d[0] & 1
        t = d[1:1 + previo[2] * (2 if ancha else 1)].decode('utf-16-le' if ancha else 'latin-1', 'replace')
        s.textos[previo[1]] = s.textos.get(previo[1], '') + t
        return previo[0], previo[1], max(previo[2] - (len(d) - 1) // (2 if ancha else 1), 0)

    def _dibujo(s, d, previo): return previo          # va entre el objeto y su texto

    def _nota(s, d, _):
        f, c, n, i = struct.unpack_from('<HHHH', d)
        if s.l.biff8:
            autor = cadena(d, 10, struct.unpack_from('<H', d, 8)[0], True)[0] if len(d) > 10 else ''
            s.notas.append((f + 1, c + 1, s.textos.get(i, ''), autor))
        else:
            t = d[6:6 + n].decode(s.l.codec, 'replace')
            if f == 0xFFFF and s.notas: s.notas[-1] = (*s.notas[-1][:2], s.notas[-1][2] + t, '')
            elif f != 0xFFFF: s.notas.append((f + 1, c + 1, t, ''))

    def _enlace(s, d, _):
        f, _, c, _ = struct.unpack_from('<HHHH', d)
        op = struct.unpack_from('<I', d, 28)[0]
        i, url, lugar = 32, None, None

        def ancho(i):
            n = struct.unpack_from('<I', d, i)[0]
            if n > len(d): raise IndexError
            return d[i + 4:i + 4 + 2 * n].decode('utf-16-le', 'replace').split('\0')[0], i + 4 + 2 * n
        if op & 0x14 == 0x14: _, i = ancho(i)
        if op & 0x80: _, i = ancho(i)
        if op & 1:
            if op & 0x100: url, i = ancho(i)
            elif d[i:i + 16] == _URL:
                n = struct.unpack_from('<I', d, i + 16)[0]
                url = d[i + 20:i + 20 + n].decode('utf-16-le', 'replace').split('\0')[0]
                i += 20 + n
            elif d[i:i + 16] == _RUTA:
                sube, n = struct.unpack_from('<HI', d, i + 16)
                url = '../' * min(sube, 20) + d[i + 22:i + 22 + n].split(b'\0')[0].decode(s.l.codec, 'replace').replace('\\', '/')
                i += 22 + n + 24
                n = struct.unpack_from('<I', d, i)[0]
                if n: url = d[i + 10:i + 4 + n].decode('utf-16-le', 'replace').replace('\\', '/')
                i += 4 + n
        if op & 8 and i + 4 <= len(d): lugar, i = ancho(i)
        if (url or lugar) and len(s.enlaces) < 100000: s.enlaces.append((f + 1, c + 1, url or None, lugar or None))

    HACE = {0x27E: _rk, 0xBD: _mulrk, 0x203: _number, 0xFD: _labelsst, 0x204: _label, 0xD6: _label, 0x205: _boolerr, 0x201: _blank, 0xBE: _mulblank,
            0x06: _formula, 0x207: _string, 0x4BC: _compartida, 0x221: _matriz, 0x208: _fila, 0x7D: _columna, 0x55: _defcol, 0x99: _estandar, 0x225: _defalto,
            0xE5: _unidas, 0x23E: _ventana, 0x41: _panel, 0x9D: _filtro, 0x5D: _objeto, 0x1B6: _cuadro, CONTINUE: _continua, 0xEC: _dibujo, 0x1C: _nota,
            0x1B8: _enlace}


def leer_libro(b): return Lector(b).leer()


def leer_bytes(b):
    """Libro de openpyxl con el contenido de un .xls. ValueError con el motivo si no se puede."""
    o = Ole(b)
    if o.existe('EncryptedPackage'): raise ValueError(CLAVE)
    for n in ('Workbook', 'Book'):
        if o.existe(n): return leer_libro(o.leer(n))
    raise ValueError('es un documento de Word' if o.existe('WordDocument') else 'no es una hoja de cálculo')
