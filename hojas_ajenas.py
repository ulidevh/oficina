"""Abre hojas de otros programas (.ods y .xls) sin LibreOffice: mira qué es de verdad el archivo y llama a su lector. Sin GTK.

`leer(ruta)` da un libro de openpyxl con `avisos` (lo que no se pudo conservar) y `viejos` (resultados que traía el archivo, para
las fórmulas que la app no sabe calcular). Aquí está también lo que comparten los lectores: armar celdas con topes."""
import datetime as dt, io, re, warnings, zipfile
from copy import copy
import openpyxl
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE, Cell, MergedCell
from openpyxl.styles import Font
from openpyxl.styles.numbers import is_date_format, is_timedelta_format
from openpyxl.utils import get_column_letter as letra
from openpyxl.utils.datetime import from_excel
from openpyxl.worksheet.merge import MergedCellRange
import formulas as F
import ole

TOPE_CELDAS = 2_000_000            # celdas con contenido que se aceptan en un libro
TOPE_VACIAS = 300_000              # celdas vacías con formato, contando las de zonas unidas
TOPE_FILAS = 100_000               # filas con alto propio u ocultas
TOPE_ARCHIVO = 512 * 2 ** 20
CLAVE = 'tiene contraseña: ábrelo en el programa donde se hizo y guárdalo sin ella'


class DemasiadoGrande(ValueError):
    """Pasa de los topes: no se sigue leyendo."""


class Avisos:
    """Cuenta lo que no se pudo conservar y lo dice al final con una frase por clase."""

    def __init__(s): s.n, s.orden = {}, []

    def mas(s, texto, n=1):
        """`texto` puede llevar %d."""
        if texto not in s.n: s.orden.append(texto)
        s.n[texto] = s.n.get(texto, 0) + n

    def lista(s): return [t % s.n[t] if '%d' in t else t for t in s.orden]


def libro_nuevo(letra_base='Arial', puntos=11):
    """Libro sin hojas cuya letra normal es la del archivo."""
    w = openpyxl.Workbook()
    w.remove(w.active)
    base = Font(name=letra_base, sz=puntos, family=2)
    w._fonts = type(w._fonts)([base])
    w._named_styles['Normal'].font = base
    w.avisos, w.viejos = [], {}
    return w


def titulo(nombre, usados):
    """Nombre de hoja que Excel acepta y que no se repite."""
    t = ILLEGAL_CHARACTERS_RE.sub('', re.sub(r'[\\/*?:\[\]]', ' ', nombre or '')).strip().strip("'")[:31] or 'Hoja'
    base, i = t, 1
    while t.lower() in usados:
        i += 1
        t = '%s (%d)' % (base[:31 - len(str(i)) - 3], i)
    usados.add(t.lower())
    return t


def fecha(v, formato):
    """Número de serie (sistema 1900) -> fecha, hora o duración según el formato, como hace openpyxl. Si no se puede, el número."""
    if v < 0: return v
    try: return from_excel(v, timedelta=is_timedelta_format(formato))
    except (ValueError, OverflowError): return v


class Armado:
    """Pone celdas en una hoja de openpyxl por el camino corto y con topes."""

    def __init__(s, w):
        s.w, s.avisos = w, Avisos()
        s.celdas = s.vacias = s.filas = 0

    def hoja(s, nombre):
        s.h = s.w.create_sheet(nombre)
        s._c, s._unidas, s._por_poner, s._altos = s.h._cells, set(), [], []
        s.mf = s.mc = 0
        return s.h

    def estilo(s, letra_=None, relleno=None, borde=None, alineacion=None, formato=None, proteccion=None):
        """Estilo listo para usarse en muchas celdas; None si es el normal."""
        x = Cell(s.w.worksheets[0] if s.w.worksheets else s.w.create_sheet('x'), 1, 1)
        if letra_ is not None: x.font = letra_
        if relleno is not None: x.fill = relleno
        if borde is not None: x.border = borde
        if alineacion is not None: x.alignment = alineacion
        if formato and formato != 'General': x.number_format = formato
        if proteccion is not None: x.protection = proteccion
        return x._style if x._style is not None and any(x._style) else None

    def poner(s, f, c, v, estilo=None, formula=None):
        """Celda con contenido. `formula` va con = y entonces `v` es el resultado que traía el archivo."""
        s.celdas += 1
        if s.celdas > TOPE_CELDAS: raise DemasiadoGrande('La hoja tiene más de %d millones de celdas: es demasiado grande para abrirla' % (TOPE_CELDAS // 10 ** 6))
        x = s._c[f, c] = Cell(s.h, f, c)
        if estilo is not None: x._style = copy(estilo)
        if f > s.mf: s.mf = f
        if c > s.mc: s.mc = c
        if formula is not None:
            x._value, x.data_type = formula, 'f'
            if v is not None: s.w.viejos[s.h.title, f, c] = v
            return x
        if isinstance(v, str): x._value, x.data_type = s.texto(v), 's'
        elif isinstance(v, bool): x._value, x.data_type = v, 'b'
        elif isinstance(v, (int, float)): x._value = v
        elif isinstance(v, (dt.date, dt.time, dt.timedelta)): x._value, x.data_type = v, 'd'
        elif v is not None: x._value, x.data_type = v, 's'          # texto con formato por partes
        return x

    def error(s, f, c, v, estilo=None):
        x = s.poner(f, c, v, estilo)
        x.data_type = 'e'
        return x

    def texto(s, v):
        v = ILLEGAL_CHARACTERS_RE.sub('', v)
        if len(v) > 32767:
            s.avisos.mas('%d celdas tenían más de 32 767 letras y se recortaron')
            v = v[:32767]
        return v

    def vacia(s, f1, c1, f2, c2, estilo):
        """Zona vacía con formato: se resuelve en cerrar(), cuando ya se sabe hasta dónde llegan los datos."""
        if estilo is not None and len(s._por_poner) < TOPE_VACIAS: s._por_poner.append((f1, c1, f2, c2, estilo))

    def alto(s, f, n, puntos=None, oculta=False):
        if len(s._altos) < TOPE_FILAS: s._altos.append((f, n, puntos, oculta))

    def unir(s, f1, c1, f2, c2):
        """Une celdas; después de poner todas las de la hoja."""
        f2, c2 = min(f2, F.MAXF), min(c2, F.MAXC)
        if f1 < 1 or c1 < 1 or f2 < f1 or c2 < c1 or (f1, c1) == (f2, c2): return
        s.vacias += (f2 - f1 + 1) * (c2 - c1 + 1)
        if s.vacias > TOPE_VACIAS: return s.avisos.mas('%d zonas de celdas unidas eran demasiado grandes y quedaron separadas')
        ks = [(f, c) for f in range(f1, f2 + 1) for c in range(c1, c2 + 1)]
        if not s._unidas.isdisjoint(ks): return s.avisos.mas('%d zonas de celdas unidas se encimaban y quedaron separadas')
        s._unidas.update(ks)
        if (f1, c1) not in s._c: s._c[f1, c1] = Cell(s.h, f1, c1)
        r = MergedCellRange(s.h, '%s%d:%s%d' % (letra(c1), f1, letra(c2), f2))
        s.h.merged_cells.ranges.add(r)
        for k in ks[1:]:
            if k in s._c and s._c[k]._value is not None: s.avisos.mas('%d datos tapados por celdas unidas no se conservaron')
            s._c[k] = MergedCell(s.h, *k)
        r.format()

    def cerrar(s):
        """Pone las celdas vacías con formato y los altos, sin pasar mucho de donde hay datos."""
        faltan = 0
        for f1, c1, f2, c2, e in s._por_poner:
            if (f2 - f1 + 1) > 1000: f2 = min(f2, max(s.mf, f1 - 1))
            if (c2 - c1 + 1) > 256: c2 = min(c2, max(s.mc, c1 - 1))
            n = max(f2 - f1 + 1, 0) * max(c2 - c1 + 1, 0)
            if s.vacias + n > TOPE_VACIAS:
                faltan += 1
                continue
            s.vacias += n
            for f in range(f1, f2 + 1):
                for c in range(c1, c2 + 1):
                    if (f, c) not in s._c:
                        x = s._c[f, c] = Cell(s.h, f, c)
                        x._style = copy(e)
        if faltan: s.avisos.mas('%d zonas vacías con formato eran demasiado grandes y quedaron sin él', faltan)
        for f, n, puntos, oculta in s._altos:
            if n > 1000: n = min(n, max(s.mf - f + 1, 0))
            n = min(n, TOPE_FILAS - s.filas)
            s.filas += n
            for i in range(f, min(f + n, F.MAXF + 1)):
                d = s.h.row_dimensions[i]
                if puntos: d.height = round(min(puntos, 409.5), 2)
                if oculta: d.hidden = True
        s._por_poner, s._altos = [], []
        s.h._current_row = max((k[0] for k in s._c), default=0)

    def fin(s):
        if not s.w.worksheets: raise ValueError('El archivo no tiene hojas de celdas')
        if all(h.sheet_state != 'visible' for h in s.w.worksheets): s.w.worksheets[0].sheet_state = 'visible'
        if s.w.active is None or s.w.active.sheet_state != 'visible': s.w.active = next(i for i, h in enumerate(s.w.worksheets) if h.sheet_state == 'visible')
        s.w.avisos += s.avisos.lista()
        return s.w


# ----- qué es el archivo -----
def _de_html(b):
    """Tablas de una página web, que muchos sistemas guardan con extensión .xls."""
    from lxml import etree
    import csv_oficina as C
    t = C.decodificar(b)
    m = re.search(rb'charset=["\']?([\w-]+)', b[:4096], re.I)
    if m and not b.startswith((b'\xef\xbb\xbf', b'\xff\xfe', b'\xfe\xff')):
        try: t = b.decode(m[1].decode(), 'replace')
        except LookupError: pass
    t = re.sub(r'^\s*<\?xml[^>]*\?>', '', t.replace('\0', ''))
    raiz = etree.fromstring(t.encode('utf-8'), etree.HTMLParser(encoding='utf-8', no_network=True, huge_tree=False))
    if raiz is None: raise ValueError('El archivo es una página web sin tablas')
    w = libro_nuevo()
    a, usados = Armado(w), set()
    tablas = [x for x in raiz.iter('table') if next(x.iterancestors('table'), None) is None]
    if not any(True for x in tablas for _ in x.iter('td', 'th')): raise ValueError('El archivo es una página web sin tablas')
    a.hoja(titulo('Hoja 1', usados))
    f, uniones, tapadas, estilos = 0, [], {}, {}
    entero = lambda x, k: min(max(int(x.get(k)), 1), 1000) if (x.get(k) or '').strip().isdecimal() and len(x.get(k)) < 8 else 1
    for k, tabla in enumerate(tablas):
        if k and f: f += 1                  # un renglón vacío entre tablas
        for tr in tabla.iter('tr'):
            f += 1
            if f > F.MAXF: raise ValueError('El archivo tiene más filas de las que caben en una hoja')
            c, sigue = 1, tapadas.pop(f, set())
            for td in tr.iterchildren('td', 'th'):
                while c in sigue: c += 1
                if c > F.MAXC: break
                for br in td.iter('br'): br.tail = '\n' + (br.tail or '')
                v = '\n'.join(' '.join(p.split()) for p in ''.join(td.itertext()).split('\n')).strip('\n')
                an, al = min(entero(td, 'colspan'), F.MAXC - c + 1), min(entero(td, 'rowspan'), F.MAXF - f + 1)
                if v:
                    v, formato = C.convertir(v)
                    q = td.tag, formato
                    if q not in estilos: estilos[q] = a.estilo(Font(name='Arial', sz=11, b=True) if td.tag == 'th' else None, formato=formato)
                    a.poner(f, c, v, estilos[q])
                if an > 1 or al > 1:
                    if len(uniones) < 20000: uniones.append((f, c, f + al - 1, c + an - 1))
                    for i in range(1, al): tapadas.setdefault(f + i, set()).update(range(c, c + an))
                c += an
    for u in uniones: a.unir(*u)
    a.cerrar()
    a.avisos.mas('El archivo es en realidad una página web: se abrieron sus tablas')
    return a.fin()


def _de_xlsx(b, nombre):
    """Un .xlsx con otra extensión."""
    import libro
    with warnings.catch_warnings():
        warnings.simplefilter('ignore')
        w = openpyxl.load_workbook(io.BytesIO(b), rich_text=True)
        v = openpyxl.load_workbook(io.BytesIO(b), data_only=True)
    w.viejos = {(h.title, *k): v[h.title]._cells[k].value for h in w.worksheets for k, x in h._cells.items() if x.data_type == 'f' and k in v[h.title]._cells}
    for h in w.worksheets:
        for i in h._images:
            if i.format in ('gif', 'jpeg', 'png') and hasattr(i.ref, 'getvalue'): i._data = i.ref.getvalue
    w.avisos = ['«%s» es en realidad un archivo .xlsx' % nombre]
    r = libro.revisar(io.BytesIO(b))
    if r: w.avisos.append('Al guardar se perderían: ' + ', '.join(r))
    return w


def leer(ruta):
    """Libro de openpyxl con lo que haya en `ruta`, sin fiarse de su extensión. ValueError con el motivo si no se puede."""
    nombre = re.split(r'[\\/]', str(ruta))[-1]
    malo = 'No se pudo abrir «%s»: ' % nombre
    with open(ruta, 'rb') as f: b = f.read(TOPE_ARCHIVO + 1)
    if len(b) > TOPE_ARCHIVO: raise ValueError(malo + 'es demasiado grande')
    if not b.strip(b'\0 \r\n\t'): raise ValueError(malo + 'está vacío')
    try:
        if b[:8] == ole.FIRMA:
            import xls_oficina
            return xls_oficina.leer_bytes(b)
        if b[:2] == b'PK':
            with zipfile.ZipFile(io.BytesIO(b)) as z: nombres = set(z.namelist())
            if 'xl/workbook.xml' in nombres or '[Content_Types].xml' in nombres: return _de_xlsx(b, nombre)
            import ods_oficina
            return ods_oficina.leer_bytes(b)
        if b[:2] == b'\x09\x08' and len(b) > 8 and b[2] in (6, 8, 16):          # sin contenedor: Excel 5
            import xls_oficina
            return xls_oficina.leer_libro(b)
        if b[:1] == b'\x09' and b[1:2] in (b'\0', b'\2', b'\4') and b[3:4] == b'\0': raise ValueError('es de una versión de Excel anterior a la 5 (1993)')
        inicio = b[:4096].replace(b'\0', b'').lower()
        if b'urn:schemas-microsoft-com:office:spreadsheet' in inicio: raise ValueError('es una hoja de Excel 2003 en XML; guárdala como .xlsx en Excel')
        if re.search(rb'<(html|table|!doctype html|meta|head|body)\b', inicio): return _de_html(b)
        if str(ruta).lower().endswith('.ods') or b'\0' in b[:4096] and b[:2] not in (b'\xff\xfe', b'\xfe\xff') \
            or inicio.lstrip().startswith((b'<?xml', b'%pdf', b'{\\rtf')):
            raise ValueError('está dañado o no es una hoja de cálculo')
        import csv_oficina
        w = csv_oficina.leer(ruta)
        w.avisos.insert(0, '«%s» es en realidad texto separado, como un CSV' % nombre)
        return w
    except ValueError as e:
        if str(e).startswith(malo): raise
        t = 'está dañado' if 'está dañado' in str(e) and 'no es una' not in str(e) else str(e)          # el detalle queda en la causa
        propio = t[:1].islower() or t.startswith(('El ', 'La '))
        raise ValueError(malo + (t[0].lower() + t[1:] if propio else 'está dañado')) from e
    except (zipfile.BadZipFile, KeyError, IndexError, TypeError, AttributeError, SyntaxError, EOFError, OverflowError, ArithmeticError,
            NotImplementedError, RecursionError, MemoryError, LookupError) as e:
        raise ValueError(malo + 'está dañado') from e
    except Exception as e:                # zlib.error y struct.error no tienen un padre común
        if type(e).__module__ in ('zlib', 'struct'): raise ValueError(malo + 'está dañado') from e
        raise
