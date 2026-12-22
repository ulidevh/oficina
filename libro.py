"""Modelo de hoja de cálculo sobre openpyxl: estados para deshacer, filas/columnas, estilos. Sin GTK."""
import copy, csv, datetime as dt, io, re, warnings, zipfile
import openpyxl
from openpyxl.cell.cell import ERROR_CODES, ILLEGAL_CHARACTERS_RE, MergedCell
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.formula.translate import Translator
from openpyxl.styles.colors import COLOR_INDEX
from openpyxl.utils import get_column_letter as letra, column_index_from_string as num_col
from openpyxl.worksheet import _writer
from openpyxl.worksheet.filters import AutoFilter, FilterColumn, Filters
from lxml import etree
import estructura as E
import formulas as F
import reglas
from estructura import NoSePuede

MAXF, MAXC = F.MAXF, F.MAXC
_escribe_celda = _writer.write_cell


def _celda_con_valor(xf, ws, cell, styled=False):
    """openpyxl guarda las fórmulas sin resultado; aquí se agrega para que se vean en visores y en el teléfono."""
    calc = getattr(ws.parent, '_calcular', None)
    if calc is None or cell.data_type != 'f' or not isinstance(cell._value, str): return _escribe_celda(xf, ws, cell, styled)
    v = calc(ws.title, cell.row, cell.column)
    if v is None: return _escribe_celda(xf, ws, cell, styled)
    a = {'r': cell.coordinate}
    if styled: a['s'] = str(cell.style_id)
    t = 'b' if isinstance(v, bool) else 'e' if isinstance(v, F.ErrorF) else 'str' if isinstance(v, str) else None
    if t: a['t'] = t
    if cell.hyperlink: ws._hyperlinks.append(cell.hyperlink)
    with xf.element('c', a):
        with xf.element('f'): xf.write(cell._value[1:])
        with xf.element('v'): xf.write(str(int(v)) if t == 'b' else re.sub('[\x00-\x08\x0b\x0c\x0e-\x1f]', '', str(v)) if t else repr(v))
_writer.write_cell = _celda_con_valor


class Libro:
    def __init__(s, ruta=None):
        s.riesgos = []; s.viejos = {}; s.editado = False; s._vistas = {}; s.rev = 0
        if isinstance(ruta, openpyxl.Workbook): s.w, s.viejos, ruta = ruta, getattr(ruta, 'viejos', {}), None          # ya leído (CSV, .ods, .xls)
        elif ruta:
            with warnings.catch_warnings():
                warnings.simplefilter('ignore')
                s.w = openpyxl.load_workbook(ruta, rich_text=True, keep_vba=ruta.lower().endswith('.xlsm'))
            s.riesgos = revisar(ruta)
            for i in (i for h in s.w.worksheets for i in h._images):          # openpyxl cierra la imagen al leerla: verla o guardar dos veces fallaba
                if i.format in ('gif', 'jpeg', 'png') and hasattr(i.ref, 'getvalue'): i._data = i.ref.getvalue
        else:
            s.w = openpyxl.Workbook(); s.w.active.title = 'Hoja 1'; b = openpyxl.styles.Font(name='Arial', sz=11, family=2); s.w._fonts = type(s.w._fonts)([b]); s.w._named_styles['Normal'].font = b
        if not s.w.worksheets: raise ValueError('El libro no tiene hojas de celdas')
        for h in s.w.worksheets: s._separar(h)
        s.m = F.Motor(s.w, lambda h, f, c: s.viejos.get((h, f, c)))
        if ruta and s._hay_no_soportadas():
            with warnings.catch_warnings():
                warnings.simplefilter('ignore'); v = openpyxl.load_workbook(ruta, data_only=True)
            for h in s.w.worksheets:
                for (f, c), x in h._cells.items():
                    if x.data_type == 'f': s.viejos[h.title, f, c] = v[h.title]._cells[f, c].value if (f, c) in v[h.title]._cells else None
        s.hechos, s.deshechos = [], []; s._tema = None

    @staticmethod
    def _separar(h):
        """Los anchos por grupo de columnas (A:C) pasan a ser uno por columna."""
        for k, d in list(h.column_dimensions.items()):
            if d.min and d.max and d.max > d.min and d.max - d.min < 300:
                a, z = d.min, d.max
                for c in range(a, z + 1):
                    n = copy.copy(d); n.index = letra(c); n.min = n.max = c; h.column_dimensions[letra(c)] = n

    def _hay_no_soportadas(s):
        for h in s.w.worksheets:
            for x in h._cells.values():
                if x.data_type == 'f':
                    if not isinstance(x.value, str): return True
                    try: a = s.m.arbol(x.value)
                    except F.NoSoportada: return True
                    if not _conocida(a): return True
        return False

    # ----- valores -----
    def valor(s, h, f, c):
        """(valor, es_error, calculada_aquí)"""
        x = h._cells.get((f, c))
        if x is None or x.value is None: return None, False, True
        if x.data_type != 'f': return (str(x.value) if isinstance(x.value, list) else x.value), x.data_type == 'e', True
        try: v = s.m.valor(h.title, f, c); e = False
        except F.ErrorF as er: v, e = str(er), True
        return v, e, (h.title, f, c) not in s.m.viejas

    def texto(s, h, f, c):
        v, e, _ = s.valor(h, f, c)
        if v is None: return ''
        if e: return str(v)
        try: return F.formatear(v, h._cells[f, c].number_format)
        except Exception: return F.general(v) if isinstance(v, (int, float)) else str(v)

    def editable(s, h, f, c):
        """Texto que se edita en la celda."""
        x = h._cells.get((f, c)); v = x.value if x is not None else None
        if v is None: return ''
        if x.data_type == 'f': return F.a_visible(v) if isinstance(v, str) else '{' + (getattr(v, 'text', '') or '') + '}'
        if isinstance(v, bool): return F.texto(v)
        if isinstance(v, dt.datetime): return v.strftime('%d/%m/%Y' + (' %H:%M:%S' if v.time() != dt.time() else ''))
        if isinstance(v, dt.date): return v.strftime('%d/%m/%Y')
        if isinstance(v, dt.time): return v.strftime('%H:%M:%S' if v.second else '%H:%M')
        if isinstance(v, (int, float)):
            if '%' in (x.number_format or ''): return '%.12g%%' % (v * 100)
            return repr(int(v)) if v == int(v) and abs(v) < 1e15 else repr(v)
        v = str(v)
        return "'" + v if x.number_format != '@' and (not isinstance(F.interpretar(v)[0], str) or v[:1] in "='") else v

    def poner(s, h, f, c, t):
        """Escribe lo tecleado en una celda (dentro de un cambio())."""
        if isinstance(h._cells.get((f, c)), MergedCell): return
        x = h.cell(f, c)
        if not isinstance(x.value, (str, int, float, list, dt.date, dt.time, dt.timedelta, type(None))): raise NoSePuede('Es una fórmula de matriz: cámbiala en Excel o LibreOffice')
        if t == '': x.value = None; return
        if t[0] == '=' and len(t) > 1 and x.number_format != '@':
            x.value = F.a_interna(t)
            if x.number_format == 'General':
                n = s._formato_heredado(h, x.value)
                if n: x.number_format = n
            return
        if x.number_format == '@' and t[0] != "'": x.value = t; x.data_type = 's'; return
        v, n = F.interpretar(t)
        m = re.fullmatch(r'(\d+/\d+/\d{4}) (\d+:\d+(?::\d+)?)', t.strip())
        if m:
            a, b = F.interpretar(m[1])[0], F.interpretar(m[2])[0]
            if isinstance(a, dt.datetime) and isinstance(b, dt.time): v, n = dt.datetime.combine(a, b), 'dd/mm/yyyy hh:mm'
        antes = x.number_format
        x.value = openpyxl.cell.cell.ILLEGAL_CHARACTERS_RE.sub('', v)[:32767] if isinstance(v, str) else v
        if isinstance(v, str): x.data_type = 's'
        x.number_format = n if n and n != '@' and (antes == 'General' or F.es_fecha(antes) != F.es_fecha(n)) else antes

    def _formato_heredado(s, h, f):
        try: a = s.m.arbol(f)
        except F.NoSoportada: return None
        while True:
            if a[0] == 'f' and a[1] in ('TODAY', 'DATE', 'EDATE', 'EOMONTH', 'WORKDAY'): return 'dd/mm/yyyy'
            if a[0] == 'f' and a[1] == 'TIME': return 'hh:mm:ss'
            if a[0] == 'f' and a[1] == 'NOW': return 'dd/mm/yyyy hh:mm'
            if a[0] == 'f' and a[1] in ('SUM', 'AVERAGE', 'MIN', 'MAX', 'ROUND', 'SUMIF', 'SUMIFS') and a[2]: a = a[2][-1 if a[1] == 'SUMIF' else 0]
            elif a[0] == 'o' and a[1] in '+-*': 
                b = next(F._refs(a[3]), None)
                if a[1] == '-' and b and a[2][0] == 'r' and all(F.es_fecha(s._nf(h, r)) for r in (a[2], b)): return None
                a = a[2]
            elif a[0] == 'r': n = s._nf(h, a); return n if n not in ('General', '@') else None
            else: return None

    def _nf(s, h, r):
        try: h = s.w[s.m.hoja(r[1])] if r[1] else h
        except F.ErrorF: return 'General'
        x = h._cells.get((r[2][0] or 1, r[2][1] or 1)); return x.number_format if x is not None else 'General'

    # ----- deshacer -----
    @staticmethod
    def estado(h, f, c):
        x = h._cells.get((f, c))
        return None if x is None or isinstance(x, MergedCell) else (x._value, x.data_type, copy.copy(x._style), x._hyperlink, x._comment)

    @staticmethod
    def restaurar(h, k, e):
        if e is None:
            if not isinstance(h._cells.get(k), MergedCell): h._cells.pop(k, None)
            return
        x = h.cell(*k)
        if isinstance(x, MergedCell): return
        x._value, x.data_type, x._style, x._hyperlink = e[0], e[1], copy.copy(e[2]), e[3]; x._comment = e[4]

    def cambio(s, h, celdas, f):
        """Ejecuta f() y anota cómo estaban y quedaron `celdas` [(fila, col)]."""
        a = {k: s.estado(h, *k) for k in celdas}
        titulos = None
        try:
            f()
            if h.tables: titulos = s._titulos_de_tabla(h, a)
        except BaseException:
            for k, e in a.items(): s.restaurar(h, k, e)
            s.recalcular(); raise
        z = {k: s.estado(h, *k) for k in celdas}
        def ir(estados, i):
            for k, e in estados.items(): s.restaurar(h, k, e)
            for o, at, *v in titulos or ():
                o = o[0]._cells.get(o[1]) if isinstance(o, tuple) else o          # las celdas se buscan: pudieron volver a crearse
                if o is not None: setattr(o, at, v[i])
        s.anotar(lambda: ir(a, 0), lambda: ir(z, 1), h, next(iter(a), None))

    def _titulos_de_tabla(s, h, celdas):
        """Si se escribió en el encabezado de una tabla, su columna y las fórmulas que la nombran cambian con él.

        Devuelve [(objeto, atributo, antes, después)] ya aplicado; Excel da por dañado un archivo donde no coinciden."""
        r, tablas = [], {}
        for c, t, k in E.encabezados_cambiados(h, celdas):
            x = h._cells.get(k)
            v = s.texto(h, *k) if x is not None and x.value is not None else ''
            if x is not None and x.data_type == 's' and v == c.name: continue
            if not v: raise NoSePuede('%s es el encabezado de una tabla y no puede quedar vacío' % (letra(k[1]) + str(k[0])))
            if x.data_type != 's': x.value, x.data_type = v, 's'
            if v != c.name: tablas.setdefault(id(t), (t, {}))[1][c.name] = v; r.append((c, 'name', c.name, v))
        for t, cambios in tablas.values():
            finales = [cambios.get(c.name, c.name).lower() for c in t.tableColumns]
            repetido = next((v for v in cambios.values() if finales.count(v.lower()) > 1), None)
            if repetido: raise NoSePuede('La tabla ya tiene una columna «%s»; usa otro encabezado' % repetido)
        for t, cambios in tablas.values():
            nombre = t.displayName or t.name
            for w in s.w.worksheets:
                for k, x in w._cells.items():
                    if x.data_type == 'f' and isinstance(x._value, str) and '[' in x._value: r.append(((w, k), '_value', x._value, F.cambiar_tabla(x._value, nombre, (), cambios)))
                for q in w.tables.values():
                    for c in q.tableColumns:
                        for y in (c.calculatedColumnFormula, c.totalsRowFormula):
                            if y is not None and y.attr_text: r.append((y, 'attr_text', y.attr_text, F.cambiar_tabla(y.attr_text, nombre, (), cambios, q is t)))
        r = [q for q in r if q[2] != q[3]]
        for o, at, _, v in r: setattr(o[0]._cells[o[1]] if isinstance(o, tuple) else o, at, v)
        return r

    def anotar(s, atras, adelante, h=None, foco=None):
        s.hechos.append((atras, adelante, h, foco)); s.deshechos.clear(); s.recalcular()

    def recalcular(s): s.editado = True; s.rev += 1; s.m.limpiar(); s._vistas.clear()

    def formato_de(s, h, f, c):
        """Lo que cambia el formato condicional en la celda ({'fondo', 'color', 'b'...}) o None."""
        if not len(h.conditional_formatting): return None
        v = s._vistas.get(h)
        if v is None: v = s._vistas[h] = reglas.Vista(s, h)
        return v.en(f, c)

    def deshacer(s, rehacer=False):
        de, a = (s.deshechos, s.hechos) if rehacer else (s.hechos, s.deshechos)
        if not de: return None
        op = de.pop(); op[1 if rehacer else 0](); a.append(op); s.recalcular(); return op

    # ----- filas y columnas -----
    def mover(s, h, eje, en, n):
        """Inserta (n>0) o borra (n<0) filas 'f' o columnas 'c' y ajusta todo lo que apunta a ellas (ver estructura.py)."""
        atras, adelante = E.mover(s, h, eje, en, n)
        s.anotar(atras, adelante, h, (en, 1) if eje == 'f' else (1, en))

    @staticmethod
    def _desunir(h, r):
        for m in list(h.merged_cells.ranges):
            if str(m) == r:
                h.merged_cells.remove(m)
                for f, c in list(m.cells)[0:]:
                    if isinstance(h._cells.get((f, c)), MergedCell): del h._cells[f, c]

    def ancho(s, h, eje, k, v):
        dims = h.row_dimensions if eje == 'f' else h.column_dimensions; q = k if eje == 'f' else letra(k); at = 'height' if eje == 'f' else 'width'
        a = getattr(dims[q], at) if q in dims else None
        def p(v):
            if v is None: dims.pop(q, None); return
            if eje == 'c': dims[q].min = dims[q].max = k
            setattr(dims[q], at, v); dims[q].hidden = False
        p(v); s.anotar(lambda: p(a), lambda: p(v), h)

    def unir(s, h, r):
        a, b, c, d = r; ref = '%s%d:%s%d' % (letra(b), a, letra(d), c)
        ya = [str(m) for m in h.merged_cells.ranges if not (m.max_row < a or m.min_row > c or m.max_col < b or m.min_col > d)]
        celdas = {(f, k): s.estado(h, f, k) for f in range(a, c + 1) for k in range(b, d + 1)}
        def adelante():
            for m in ya: s._desunir(h, m)
            if not ya: h.merge_cells(ref)
        def atras():
            if not ya: s._desunir(h, ref)
            for m in ya: h.merge_cells(m)
            for k, e in celdas.items(): s.restaurar(h, k, e)
        if not ya and (a, b) == (c, d): raise NoSePuede('Selecciona varias celdas para unirlas')
        if not ya and sum(e is not None and e[0] is not None for k, e in celdas.items() if k != (a, b)): raise NoSePuede('Al unir se perdería el contenido de algunas celdas; bórralo primero')
        adelante(); s.anotar(atras, adelante, h, (a, b))

    # ----- filtros -----
    @staticmethod
    def region(h, f, c):
        """Bloque de datos alrededor de una celda, como Ctrl+* en Excel."""
        lleno = lambda a, b, d, e: any((x := h._cells.get((i, j))) is not None and x.value is not None for i in range(a, d + 1) for j in range(b, e + 1) if i > 0 and j > 0)
        a, b, d, e = f, c, f, c; mf, mc = h.max_row, h.max_column
        while True:
            q = a, b, d, e
            if a > 1 and lleno(a - 1, b - 1, a - 1, e + 1): a -= 1
            if d < mf and lleno(d + 1, b - 1, d + 1, e + 1): d += 1
            if b > 1 and lleno(a - 1, b - 1, d + 1, b - 1): b -= 1
            if e < mc and lleno(a - 1, e + 1, d + 1, e + 1): e += 1
            if q == (a, b, d, e): return q

    @staticmethod
    def rango_filtro(h): return F.limites(h.auto_filter.ref) if h.auto_filter.ref else None

    def filtros(s, h):
        """{columna: textos permitidos}; None si la columna usa un filtro que no sabemos aplicar."""
        r = s.rango_filtro(h); d = {}
        for x in h.auto_filter.filterColumn if r else ():
            g = x.filters
            d[r[1] + x.colId] = None if g is None or g.dateGroupItem or x.customFilters or x.top10 or x.dynamicFilter or x.colorFilter or x.iconFilter else set(g.filter) | ({''} if g.blank else set())
        return d

    def filtrar(s, h, ref, filtros):
        """Pone (o quita, con ref None) el filtro y oculta las filas que no pasan."""
        if any(v is None for v in s.filtros(h).values()) and ref: raise NoSePuede('Esta hoja usa filtros avanzados; cámbialos en Excel o LibreOffice')
        def foto(): r = s.rango_filtro(h); return copy.deepcopy(h.auto_filter), {k for k, d in h.row_dimensions.items() if d.hidden}
        def poner(x):
            h.auto_filter = copy.deepcopy(x[0])
            for k, d in list(h.row_dimensions.items()):
                if d.hidden and k not in x[1]: d.hidden = False
            for k in x[1]: h.row_dimensions[k].hidden = True
        a = foto(); v = s.rango_filtro(h)
        if v and s.filtros(h):
            for k in range(v[0] + 1, v[2] + 1):
                if k in h.row_dimensions: h.row_dimensions[k].hidden = False
        h.auto_filter = AutoFilter(ref=ref)
        if ref:
            r = F.limites(ref)
            for c, t in sorted(filtros.items()): h.auto_filter.filterColumn.append(FilterColumn(colId=c - r[1], filters=Filters(blank='' in t or None, filter=sorted(t - {''}))))
            for f in range(r[0] + 1, r[2] + 1) if filtros else ():
                if any(s.texto(h, f, c) not in t for c, t in filtros.items()): h.row_dimensions[f].hidden = True
        z = foto(); s.anotar(lambda: poner(a), lambda: poner(z), h)

    @staticmethod
    def ocultas(h, a, d):
        """Filas escondidas por el filtro entre a y d."""
        filtrada = h.auto_filter.filterColumn or any(t.autoFilter is not None and t.autoFilter.filterColumn for t in h.tables.values())
        return {k for k, x in h.row_dimensions.items() if a <= k <= d and x.hidden} if filtrada else set()

    def lista(s, lst, f):
        """Cambia una lista (gráficas) con f() de modo que se pueda deshacer."""
        foto = lambda: [(g, g.anchor) for g in lst]
        def poner(x):
            lst[:] = [g for g, _ in x]
            for g, a in x: g.anchor = a
        a = foto(); f(); z = foto(); s.anotar(lambda: poner(a), lambda: poner(z))

    # ----- reemplazar -----
    def reemplazar(s, h, celdas, patron, nuevo):
        """Cambia lo que encuentra `patron` (re) en esas celdas, en un solo paso de deshacer.

        Las fórmulas y los errores no se tocan, ni las celdas escondidas. Un texto sigue siendo texto aunque quede como
        número o empiece con =; un número o fecha se vuelve a leer como si se tecleara. Devuelve (celdas cambiadas,
        {'fórmula', 'escondida', 'formato': cuántas se dejaron igual})."""
        filas = {k for k, d in h.row_dimensions.items() if d.hidden}
        cols = {c for k, d in h.column_dimensions.items() if d.hidden for c in range(d.min or num_col(k), (d.max or num_col(k)) + 1)}
        nuevos, dejadas = {}, {'fórmula': 0, 'escondida': 0, 'formato': 0}
        pone = lambda m: nuevo
        for k in celdas:
            x = h._cells.get(k)
            v = getattr(x, 'value', None)
            if v is None: continue
            if k[0] in filas or k[1] in cols: dejadas['escondida'] += 1; continue
            if x.data_type in 'fe': dejadas['fórmula'] += 1; continue
            t = str(v) if isinstance(v, (str, list)) else s.editable(h, *k)
            z = patron.sub(pone, t)
            if z == t: dejadas['formato'] += 1; continue              # solo coincide con el formato: $, comas, nombre del mes
            if len(z) > 32767: raise NoSePuede('El texto de %s quedaría demasiado largo' % x.coordinate)
            nuevos[k] = z

        def aplicar():
            for k, z in nuevos.items():
                x = h._cells[k]
                if not z: x.value = None
                elif isinstance(x.value, CellRichText): x.value = _en_tramos(x.value, patron, nuevo)
                elif isinstance(x.value, str) or z[0] == '=': x.value, x.data_type = ILLEGAL_CHARACTERS_RE.sub('', z), 's'
                else: s.poner(h, *k, z)
        if nuevos: s.cambio(h, nuevos, aplicar)
        return len(nuevos), dejadas

    # ----- copiar, rellenar, ordenar -----
    def a_tsv(s, h, r):
        b = io.StringIO(); w = csv.writer(b, 'excel-tab', lineterminator='\n')
        for f in range(r[0], r[2] + 1): w.writerow([s.texto(h, f, c) for c in range(r[1], r[3] + 1)])
        return b.getvalue()

    def copiar(s, h, r):
        """Copia solo estados existentes, sin los comentarios ni enlaces del libro de origen."""
        a, b, _, _ = r
        return {(f - a, c - b): (*estado[:3], None, None)
                for f, c in s.m.posiciones(h.title, r, solo_presentes=True)
                if (estado := s.estado(h, f, c)) is not None}

    def trasladar(s, h, e, origen, destino):
        """Pone un estado copiado en otra celda, ajustando referencias relativas."""
        if e is not None and e[1] == 'f' and isinstance(e[0], str):
            o, d = ('%s%d' % (letra(k[1]), k[0]) for k in (origen, destino))
            try: e = (Translator(e[0], o).translate_formula(d), *e[1:])
            except Exception: pass
        elif e is not None and e[1] == 'f': e = None
        if e is not None: e = (*e[:3], None, None)
        s.restaurar(h, destino, e)

    def rellenar_borde(s, h, r, vertical):
        """Copia la primera fila o columna sobre el resto de la selección."""
        a, b, c, d = r
        if (a == c if vertical else b == d):
            return False
        if s.ocultas(h, a, c):
            raise NoSePuede('Hay filas escondidas por el filtro en medio; muéstralas primero')
        if any(a <= u.max_row and c >= u.min_row and b <= u.max_col and d >= u.min_col for u in h.merged_cells.ranges):
            raise NoSePuede('Hay celdas unidas en la selección; sepáralas antes de rellenar')
        if any(a <= f <= c and b <= k <= d and x.data_type == 'f' and not isinstance(x.value, str)
               for (f, k), x in h._cells.items()):
            raise NoSePuede('Hay fórmulas de matriz en la selección; elige otras celdas')
        destinos = [(f, k) for f in range(a + int(vertical), c + 1) for k in range(b + int(not vertical), d + 1)]

        def aplicar():
            for f, k in destinos:
                origen = (a, k) if vertical else (f, b)
                s.trasladar(h, s.estado(h, *origen), origen, (f, k))

        s.cambio(h, destinos, aplicar)
        return True

    def convertir_en_valores(s, h, r):
        """Fija los resultados de las fórmulas seleccionadas y conserva su formato."""
        a, b, c, d = r
        ocultas = s.ocultas(h, a, c)
        resultados = {}
        for (f, k), celda in h._cells.items():
            if celda.data_type != 'f' or not (a <= f <= c and b <= k <= d) or f in ocultas:
                continue
            valor, error, calculada = s.valor(h, f, k)
            if not calculada or (error and valor not in ERROR_CODES):
                raise NoSePuede('No se puede fijar el resultado de %s' % celda.coordinate)
            if isinstance(valor, str) and (len(valor) > 32767 or ILLEGAL_CHARACTERS_RE.search(valor)):
                raise NoSePuede('El resultado de %s no se puede guardar como texto' % celda.coordinate)
            resultados[f, k] = valor, error

        def aplicar():
            for k, (valor, error) in resultados.items():
                celda = h._cells[k]
                celda.value = valor
                if isinstance(valor, str):
                    celda.data_type = 'e' if error else 's'

        if resultados:
            s.cambio(h, resultados, aplicar)
        return len(resultados)

    def rellenar(s, h, o, d):
        """Extiende el rango `o` sobre `d` (que lo contiene): series de números y fechas, o copia."""
        vert = d[2] != o[2] or d[0] != o[0]
        n = (o[2] - o[0] if vert else o[3] - o[1]) + 1
        dest = [(f, c) for f in range(d[0], d[2] + 1) for c in range(d[1], d[3] + 1) if not (o[0] <= f <= o[2] and o[1] <= c <= o[3])]
        def hacer():
            for i in range(o[1], o[3] + 1) if vert else range(o[0], o[2] + 1):
                lin = [(f, i) for f in range(o[0], o[2] + 1)] if vert else [(i, c) for c in range(o[1], o[3] + 1)]
                es = [s.estado(h, *k) for k in lin]; v = [e[0] if e else None for e in es]; paso = None
                num = all(isinstance(x, (int, float)) and not isinstance(x, bool) for x in v); fec = all(isinstance(x, dt.datetime) for x in v)
                if num and n > 1 or fec:
                    ps = [b - a for a, b in zip(v, v[1:])] or [dt.timedelta(days=1)]
                    if all(abs(p - ps[0]) < (1e-9 if num else dt.timedelta(seconds=1)) for p in ps): paso = ps[0]
                for k in dest:
                    if (k[1] if vert else k[0]) != i: continue
                    j = (k[0] - o[0]) if vert else (k[1] - o[1]); e = es[j % n]
                    if paso is not None: x = v[0] + paso * j; e = (round(x, 12) if isinstance(x, float) else x, *e[1:])
                    s.trasladar(h, e, lin[j % n], k)
        s.cambio(h, dest, hacer)

    def ordenar(s, h, r, col, desc):
        celdas = [(f, c) for f in range(r[0], r[2] + 1) for c in range(r[1], r[3] + 1)]
        if s.ocultas(h, r[0], r[2]): raise NoSePuede('Hay filas escondidas por el filtro; muéstralas antes de ordenar')
        if any(isinstance(h._cells.get(k), MergedCell) for k in celdas): raise NoSePuede('Hay celdas unidas; sepáralas antes de ordenar')
        if any((x := h._cells.get(k)) is not None and x.data_type == 'f' for k in celdas): raise NoSePuede('Hay fórmulas en la selección; ordena solo los datos')
        fs = [[s.estado(h, f, c) for c in range(r[1], r[3] + 1)] for f in range(r[0], r[2] + 1)]
        def llave(x):
            v = x[col - r[1]]; v = str(v[0]) if v and isinstance(v[0], list) else v[0] if v else None
            if isinstance(v, (dt.date, dt.time, dt.timedelta)): v = F.to_excel(v)
            return (1, v.lower()) if isinstance(v, str) else (2, v) if isinstance(v, bool) else (0, v)
        llenos = sorted((x for x in fs if llave(x)[1] is not None), key=llave, reverse=desc)
        fs = llenos + [x for x in fs if llave(x)[1] is None]
        s.cambio(h, celdas, lambda: [s.restaurar(h, (r[0] + i, r[1] + j), e) for i, x in enumerate(fs) for j, e in enumerate(x)])

    # ----- colores -----
    def color(s, c):
        """Color de openpyxl -> RRGGBB o None."""
        if c is None: return None
        if c.type == 'rgb': b = c.rgb if isinstance(c.rgb, str) else None
        elif c.type == 'indexed': b = COLOR_INDEX[c.indexed] if c.indexed < 64 else None
        elif c.type == 'theme':
            if s._tema is None:
                s._tema = 'FFFFFF 000000 E7E6E6 44546A 4472C4 ED7D31 A5A5A5 FFC000 5B9BD5 70AD47 0563C1 954F72'.split()
                try:
                    t = etree.fromstring(s.w.loaded_theme)[0][0]; l = [x[0].get('lastClr') or x[0].get('val') for x in t]
                    s._tema = [l[1], l[0], l[3], l[2], *l[4:]]
                except Exception: pass
            b = s._tema[c.theme] if c.theme < len(s._tema) else None
        else: b = None
        if not b: return None
        b = b[-6:]; t = c.tint or 0
        if t: b = ''.join('%02X' % int(max(0, min(255, x * (1 + t) if t < 0 else x + (255 - x) * t))) for x in bytes.fromhex(b))
        return b

    # ----- guardar -----
    def guardar(s, ruta):
        def calc(h, f, c):
            try: v = s.m.valor(h, f, c)
            except F.ErrorF as e: v = e if str(e) in ('#DIV/0!', '#N/A', '#NAME?', '#NULL!', '#NUM!', '#REF!', '#VALUE!') else None
            if (h, f, c) in s.m.viejas and s.editado: return None
            return v if isinstance(v, (int, float, str, F.ErrorF)) else None
        s.m.limpiar(); s.w._calcular = calc
        if s.w.calculation: s.w.calculation.fullCalcOnLoad = True
        try: s.w.save(ruta)
        finally: del s.w._calcular


def _en_tramos(r, patron, nuevo):
    """Reemplaza en un texto con formato por partes: lo nuevo toma el formato de donde empezaba lo hallado."""
    tramos = [[t.text if isinstance(t, TextBlock) else t, t] for t in r]
    inicio = [sum(len(t) for t, _ in tramos[:i]) for i in range(len(tramos))]
    for m in reversed(list(patron.finditer(''.join(t for t, _ in tramos)))):
        a, z = m.span()
        for q, i in reversed(list(zip(tramos, inicio))):
            p, u = max(a - i, 0), min(z - i, len(q[0]))
            if p < u: q[0] = q[0][:p] + (nuevo if a >= i else '') + q[0][u:]
    return CellRichText([TextBlock(o.font, t) if isinstance(o, TextBlock) else t for t, o in tramos if t])


def _conocida(a):
    if a[0] == 'f': return (a[1] in F.FUNC or a[1] in F.PEREZOSAS) and all(map(_conocida, a[2]))
    return _conocida(a[1]) if a[0] == 'n' else _conocida(a[2]) and _conocida(a[3]) if a[0] == 'o' else True


def revisar(ruta):
    """Qué trae el archivo que openpyxl no conserva (o no igual) al guardar."""
    r = []
    with zipfile.ZipFile(ruta) as z:
        n = z.namelist(); hay = lambda p: any(x.startswith(p) for x in n)
        leer = lambda p, *b: any(any(t in z.read(x) for t in b) for x in n if x.startswith(p) and x.endswith('.xml'))
        if hay('xl/charts/') and not ('docProps/app.xml' in n and b'penpyxl' in z.read('docProps/app.xml')): r.append('gráficas (pueden cambiar de aspecto)')
        if leer('xl/drawings/drawing', b':sp>', b':sp ', b':grpSp>', b':cxnSp'): r.append('formas y cuadros de texto')
        if hay('xl/ctrlProps') or hay('xl/activeX'): r.append('botones y controles')
        if hay('xl/slicer') or hay('xl/timeline'): r.append('segmentaciones de datos')
        if hay('xl/threadedComments'): r.append('conversaciones en comentarios')
        if hay('xl/diagrams'): r.append('SmartArt')
        if leer('xl/worksheets/sheet', b'sparkline', b'x14:conditionalFormatting', b'x14:dataValidation'): r.append('minigráficos o reglas avanzadas')
        if hay('xl/connections') or hay('xl/queryTables'): r.append('conexiones a datos externos')
    return r
