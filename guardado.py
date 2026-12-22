"""Abrir y guardar hojas grandes sin detener la interfaz. Sin GTK.

Un libro abierto se puede estar editando, así que nunca se escribe desde otro hilo: `congelar` copia en el hilo de la
interfaz todo lo que va al archivo (rápido) y `Foto.escribir` arma el archivo después, solo con esa copia."""
import copy, datetime as dt, gc, io, itertools, os, re, sys, threading, zipfile
from xml.sax.saxutils import escape
from gi.repository import GLib
from openpyxl.cell.rich_text import CellRichText
from openpyxl.cell._writer import write_cell
from openpyxl.comments.comment_sheet import CommentRecord
from openpyxl.compat import safe_string
from openpyxl.drawing.spreadsheet_drawing import SpreadsheetDrawing
from openpyxl.utils import get_column_letter as letra
from openpyxl.utils.datetime import to_excel
from openpyxl.worksheet._writer import WorksheetWriter
from openpyxl.writer.excel import ExcelWriter
from openpyxl.xml.functions import Element, xmlfile
import formulas as F

CELDAS = 15000                 # desde aquí vale la pena usar otro hilo
XML_GRANDE = 1_000_000         # bytes de hojas sin comprimir; más o menos esas mismas celdas
HUECO = b'<sheetData/>'
ILEGAL = re.compile('[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]')
CONTROL = re.compile('[\x00-\x08\x0b\x0c\x0e-\x1f]')
ERRORES = ('#DIV/0!', '#N/A', '#NAME?', '#NULL!', '#NUM!', '#REF!', '#VALUE!')


class CambioEnDisco(Exception):
    """El archivo cambió mientras se preparaba el nuevo; no se tocó."""


class SoloAqui(Exception):
    """La copia congelada no alcanza para calcular algo: hay que guardar desde el hilo de la interfaz."""


# ----- otro hilo -----
_pendientes, _numeros = {}, itertools.count()
_activos = 0
_ritmo = sys.getswitchinterval()


def en_otro_hilo(trabajo, al_terminar, esperar=False):
    """Corre trabajo() en otro hilo y luego al_terminar(resultado, error) en el de la interfaz.

    `trabajo` no debe tocar GTK ni modelos abiertos. Mientras tanto se apaga el recolector de Python: podría destruir
    widgets desde el otro hilo. Con `esperar`, la app no termina hasta que el trabajo acabe."""
    global _activos
    n = next(_numeros)
    _pendientes[n] = al_terminar          # el hilo no guarda referencias a la página
    _activos += 1
    gc.disable()
    sys.setswitchinterval(.0005)          # cede pronto el turno a la interfaz
    hilo = threading.Thread(target=_correr, args=(n, trabajo), daemon=not esperar)
    try:
        hilo.start()
    except BaseException:
        _pendientes.pop(n)
        _soltar()
        raise


def _correr(n, trabajo):
    resultado = error = None
    try:
        resultado = trabajo()
    except BaseException as e:
        error = e
    GLib.idle_add(_entregar, n, resultado, error)


def _entregar(n, resultado, error):
    _soltar()
    _pendientes.pop(n)(resultado, error)
    return False


def _soltar():
    global _activos
    _activos -= 1
    if not _activos:
        sys.setswitchinterval(_ritmo)
        gc.enable()


# ----- abrir -----
def es_grande(ruta):
    """Si conviene leer esta hoja en otro hilo."""
    try:
        with zipfile.ZipFile(ruta) as z:
            return sum(i.file_size for i in z.infolist() if i.filename.startswith('xl/worksheets/')) > XML_GRANDE
    except (OSError, zipfile.BadZipFile):
        return False


def sello(ruta):
    """Con qué se reconoce que otro programa cambió el archivo."""
    try:
        e = os.stat(ruta)
        return e.st_mtime_ns, e.st_size
    except (OSError, TypeError):
        return None


# ----- congelar (hilo de la interfaz) -----
class _HojaSinCeldas(WorksheetWriter):
    """Escribe todo lo de la hoja menos las celdas, que quedan copiadas en `filas`."""

    def write_rows(s):
        s.filas, estilos, dims = [], {}, s.ws.row_dimensions
        fila = actual = None
        for (f, c), x in sorted(s.ws._cells.items()):
            if f != actual:
                actual, fila = f, []
                s.filas.append((f, dict(dims[f]) if f in dims else {}, fila))
            if x._comment is not None:
                s.ws._comments.append(CommentRecord.from_cell(x))
            clave = x._style.tobytes() if x._style is not None else b''          # las celdas unidas no tienen
            estilo = estilos.get(clave)
            if estilo is None:
                estilo = estilos[clave] = str(x.style_id) if x.has_style else ''
            v, tipo, hecha = x._value, x.data_type, None
            if v is None and not estilo and x._comment is None:
                continue
            if tipo not in 'nsbedf' or v is not None and type(v) not in SIMPLES:
                hecha = s._aparte(x, bool(estilo))
                v = str(v) if isinstance(v, CellRichText) else copy.copy(v)
            elif x._hyperlink is not None:
                s.ws._hyperlinks.append(x._hyperlink)
            fila.append((c, estilo, tipo, v, hecha))
        con_celdas = {f for f, _, _ in s.filas}
        s.filas += [(f, dict(dims[f]), []) for f in dims.keys() - con_celdas]
        s.filas.sort(key=lambda x: x[0])
        s.xf.send(Element('sheetData'))

    def _aparte(s, x, con_estilo):
        """Celdas poco comunes (texto con formato, fórmulas de matriz): las escribe openpyxl desde ahora."""
        b = io.BytesIO()
        with xmlfile(b) as xf:
            write_cell(xf, s.ws, x, con_estilo)
        return b.getvalue().decode('ascii')


SIMPLES = {str, int, float, bool, dt.datetime, dt.date, dt.time, dt.timedelta}


class _Archivo(ExcelWriter):
    def __init__(s, libro, zip_):
        super().__init__(libro, zip_)
        s.filas = {}

    def write_worksheet(s, ws):
        ws._drawing = SpreadsheetDrawing()
        ws._drawing.charts, ws._drawing.images = ws._charts, ws._images
        b = io.BytesIO()
        w = _HojaSinCeldas(ws, b)
        w.write()
        ws._rels = w._rels
        s._archive.writestr(ws.path[1:], b.getvalue())
        s.filas[ws.path[1:]] = ws.title, w.filas
        s.manifest.append(ws)


class Foto:
    """Copia congelada de un libro; ya no depende de él."""

    def __init__(s, partes, hojas, viejos, editado, epoca, iso):
        s.partes, s.hojas, s.viejos, s.editado, s.epoca, s.iso = partes, hojas, viejos, editado, epoca, iso

    def escribir(s, ruta):
        """Hace el archivo. Se puede llamar desde otro hilo."""
        calcular = s._calculador()
        columnas = {}
        with zipfile.ZipFile(s.partes) as de, zipfile.ZipFile(ruta, 'w', zipfile.ZIP_DEFLATED, allowZip64=True) as a:
            for i in de.infolist():
                datos = de.read(i)
                if i.filename not in s.hojas:
                    a.writestr(i.filename, datos)
                    continue
                titulo, filas = s.hojas[i.filename]
                antes, _, despues = datos.partition(HUECO)
                with a.open(i.filename, 'w', force_zip64=True) as z:
                    z.write(antes + b'<sheetData>')
                    for n in range(0, len(filas), 200):
                        t = ''.join([s._fila(f, titulo, calcular, columnas) for f in filas[n:n + 200]])
                        if ILEGAL.search(t):
                            raise ValueError('Hay caracteres que no se pueden guardar')
                        z.write(t.encode('ascii', 'xmlcharrefreplace'))
                    z.write(b'</sheetData>' + despues)

    def _fila(s, fila, titulo, calcular, columnas):
        f, attrs, celdas = fila
        attrs = {'r': str(f), **attrs}
        t = ['<row %s>' % ' '.join('%s="%s"' % (k, escape(str(v), {'"': '&quot;'})) for k, v in attrs.items())]
        for c, estilo, tipo, v, hecha in celdas:
            if hecha is not None:
                t.append(hecha)
                continue
            col = columnas.get(c) or columnas.setdefault(c, letra(c))
            ini = '<c r="%s%d"' % (col, f) + (' s="%s"' % estilo if estilo else '')
            if tipo == 'f' and isinstance(v, str):
                t.append(s._formula(ini, v, calcular(titulo, f, c)))
            elif tipo == 's':
                if not v:
                    t.append(ini + ' t="inlineStr"/>')
                    continue
                v = str(v)
                espacio = ' xml:space="preserve"' if v != v.strip() else ''
                t.append('%s t="inlineStr"><is><t%s>%s</t></is></c>' % (ini, espacio, _texto(v)))
            else:
                if tipo == 'd':
                    v = s._fecha(v)
                    tipo = 'n'
                ini += ' t="%s"' % tipo
                t.append(ini + '/>' if v is None or v == '' else '%s><v>%s</v></c>' % (ini, _texto(safe_string(v))))
        t.append('</row>')
        return ''.join(t)

    def _fecha(s, v):
        if s.iso and not isinstance(v, dt.timedelta):
            raise SoloAqui('fechas ISO')
        if getattr(v, 'tzinfo', None) is not None:
            raise TypeError('Las fechas con zona horaria no se pueden guardar')
        return to_excel(v, s.epoca)

    @staticmethod
    def _formula(ini, formula, v):
        """Como libro._celda_con_valor: la fórmula con su resultado."""
        formula = _texto(formula[1:])
        if v is None:
            return '%s><f>%s</f><v/></c>' % (ini, formula)
        if isinstance(v, bool):
            tipo, v = 'b', str(int(v))
        elif isinstance(v, (F.ErrorF, str)):
            tipo, v = 'e' if isinstance(v, F.ErrorF) else 'str', _texto(CONTROL.sub('', str(v)))
        else:
            tipo, v = '', repr(v)
        return '%s%s><f>%s</f><v>%s</v></c>' % (ini, ' t="%s"' % tipo if tipo else '', formula, v)

    def _calculador(s):
        """Resultados de las fórmulas, con un motor propio sobre las celdas congeladas (igual que Libro.guardar)."""
        if not any(x[2] == 'f' for _, filas in s.hojas.values() for _, _, celdas in filas for x in celdas):
            return None
        m = F.Motor(_Libro(s.hojas.values()), lambda h, f, c: s.viejos.get((h, f, c)))

        def calcular(h, f, c):
            try:
                v = m.valor(h, f, c)
            except F.ErrorF as e:
                v = e if str(e) in ERRORES else None
            if (h, f, c) in m.viejas and s.editado:
                return None
            return v if isinstance(v, (int, float, str, F.ErrorF)) else None
        return calcular


def _texto(t): return escape(t).replace('\r', '&#13;')


class _Falta:
    """Si el motor pide algo que la copia no tiene, se nota: un AttributeError lo tomaría por #VALUE!."""
    __slots__ = ()

    def __getattr__(s, n): raise SoloAqui(n)


class _Celda(_Falta):
    __slots__ = 'value', 'data_type'

    def __init__(s, v, t): s.value, s.data_type = v, t


class _Hoja(_Falta):
    def __init__(s, titulo, filas):
        s.title = titulo
        s._cells = {(f, x[0]): _Celda(x[3], x[2]) for f, _, celdas in filas for x in celdas}
        s.max_row = max((k[0] for k in s._cells), default=1)
        s.max_column = max((k[1] for k in s._cells), default=1)


class _Libro(_Falta):
    def __init__(s, hojas):
        s.worksheets = [_Hoja(*h) for h in hojas]
        s._por_titulo = {h.title: h for h in s.worksheets}

    def __getitem__(s, titulo): return s._por_titulo[titulo]


def congelar(l):
    """Foto de un libro.Libro, lista para escribirse. Va en el hilo de la interfaz."""
    w = l.w
    if w.calculation:
        w.calculation.fullCalcOnLoad = True
    w.properties.modified = dt.datetime.now(tz=dt.timezone.utc).replace(tzinfo=None)
    b = io.BytesIO()
    recolectaba = gc.isenabled()
    gc.disable()                          # con tantas celdas nuevas solo estorba
    try:
        with zipfile.ZipFile(b, 'w', zipfile.ZIP_STORED) as z:
            a = _Archivo(w, z)
            a.save()
        return Foto(b, a.filas, dict(l.viejos), l.editado, w.epoch, w.iso_dates)
    finally:
        if recolectaba:
            gc.enable()


def foto(p, ruta):
    """Foto de la página si es una hoja tan grande que conviene escribirla en otro hilo; si no, None."""
    if p.ext != '.xlsx' or os.path.splitext(ruta)[1].lower() not in ('.xlsx', '.xlsm'):
        return None
    if sum(len(h._cells) for h in p.l.w.worksheets) < CELDAS:
        return None
    p.l.w.active = p.l.w.index(p.h)
    return congelar(p.l)
