"""Insertar y quitar filas y columnas en cualquier hoja: qué se mueve, qué se rechaza y cómo se deshace. Sin GTK.

`mover` revisa y calcula todo antes de tocar el libro: si algo no se puede hacer bien, lanza NoSePuede y nada cambia."""
import copy
from openpyxl.cell.cell import MergedCell
from openpyxl.descriptors.serialisable import Serialisable
from openpyxl.drawing.spreadsheet_drawing import AbsoluteAnchor, AnchorMarker
from openpyxl.formatting.formatting import ConditionalFormatting, ConditionalFormattingList
from openpyxl.utils import get_column_letter as letra, column_index_from_string as num_col
from openpyxl.worksheet.cell_range import MultiCellRange
from openpyxl.worksheet.datavalidation import DataValidation, DataValidationList
from openpyxl.worksheet.filters import AutoFilter
from openpyxl.worksheet.formula import ArrayFormula, DataTableFormula
from openpyxl.worksheet.merge import MergedCellRange
from openpyxl.worksheet.print_settings import ColRange, PrintArea, RowRange
from openpyxl.worksheet.table import TableColumn
from openpyxl.worksheet.views import Selection
import formulas as F

CACHES = {'NumRef': 'numCache', 'StrRef': 'strCache', 'MultiLevelStrRef': 'multiLvlStrCache'}


class NoSePuede(Exception): pass


def a_texto(r):
    """(fila1, col1, fila2, col2) -> 'A1:B2' (o 'A1' si es una sola celda)."""
    a = '%s%d' % (letra(r[1]), r[0])
    return a if r[:2] == r[2:] else '%s:%s%d' % (a, letra(r[3]), r[2])


def zonas(sqref):
    """Rangos de una regla o validación como [(fila1, col1, fila2, col2)], en orden."""
    return sorted((r.min_row, r.min_col, r.max_row, r.max_col) for r in sqref.ranges)


def rangos(zs): return MultiCellRange([a_texto(z) for z in zs])


class Mov:
    """Inserta (n>0) o borra (n<0) filas 'f' o columnas 'c' de la hoja h desde `en`."""
    def __init__(s, w, h, eje, en, n):
        s.w, s.h, s.eje, s.en, s.n = w, h, eje, en, n
        s.i = 0 if eje == 'f' else 1
        s.lim = F.MAXF if eje == 'f' else F.MAXC
        s.fin = en - n if n < 0 else en               # primera fila o columna que sobrevive al borrar
        s.titulos = [x.title for x in w.worksheets]

    def pos(s, v): return v if v < s.en else v + s.n if s.n > 0 or v >= s.fin else None

    def zona(s, r):
        """Dónde queda un rango, o None si se borra entero."""
        i = s.i
        t = F.mover_tramo(r[i], r[i + 2], s.en, s.n, s.lim)
        if t is None: return None
        r = list(r)
        r[i], r[i + 2] = t
        return tuple(r)

    def parte(s, r):
        """El cambio cae dentro del rango y lo rompería: se inserta en medio o se borra un pedazo."""
        a, z = r[s.i], r[s.i + 2]
        if s.n > 0: return a < s.en <= z
        return a < s.fin and z >= s.en and not (s.en <= a and z < s.fin)

    def toca(s, r): return s.parte(r) or s.n < 0 and s.zona(r) is None

    def formula(s, f, hoja, solo_fijas=False):
        try: return F.recorrer(f, hoja, s.h.title, s.eje, s.en, s.n, solo_fijas, s.titulos)
        except F.VariasHojas as e:
            raise NoSePuede('Una fórmula usa varias hojas a la vez (%s) y no se puede ajustar. Cámbiala antes.' % e)

    def que(s, plural=True): return ('filas' if s.eje == 'f' else 'columnas') if plural else ('fila' if s.eje == 'f' else 'columna')


# ----- reglas y validaciones -----
def ajustar_zonas(m, h, zs, formulas):
    """Reparte una regla de la hoja h tras el cambio: [(zonas, fórmulas)].

    Sus fórmulas valen para la esquina de arriba a la izquierda y se recorren en las demás celdas. Si el cambio
    cae entre una celda y la que consulta, cada lado necesita su propia fórmula y la regla se divide."""
    propia = h is m.h
    f0, c0 = min(z[0] for z in zs), min(z[1] for z in zs)
    i = m.i
    ps = [F.Plantilla(f, f0, c0) for f in formulas]
    cortes = {m.en, m.fin} if propia else set()
    for p in ps:
        for hoja, d in p.distancias(m.eje):
            if (propia if hoja is None else hoja.lower() == m.h.title.lower()):
                cortes |= {m.en - d, m.fin - d}
                if -30 < m.n < 0: cortes.update(range(m.en - d, m.fin - d))      # la orilla de un rango se recorta distinto en cada celda
            if d < 0: cortes.add(1 - d)
            if d > 0: cortes.add(m.lim - d + 1)
            if hoja and ':' in hoja: m.formula('=' + p.texto(f0, c0), h.title)
    grupos = {}
    for z in zs:
        orillas = [z[i], *sorted(x for x in cortes if z[i] < x <= z[i + 2]), z[i + 2] + 1]
        tramos = []
        for a, b in zip(orillas, orillas[1:]):
            q = m.pos(a) if propia else a
            if q is None or q > m.lim: continue
            r = min(q + b - 1 - a, m.lim)
            nuevas = [p.mover(propia, m.h.title, m.eje, m.en, m.n, a, q) for p in ps]
            clave = tuple(p.texto(1, 1) for p in nuevas)
            if tramos:                                           # lo insertado en medio sigue lo de arriba (o de la izquierda)
                tramos[-1][2] = q - 1
                if tramos[-1][0] == clave:
                    tramos[-1][2] = r
                    continue
            tramos.append([clave, q, r, nuevas])
        for clave, a, b, nuevas in tramos:
            r = list(z)
            r[i], r[i + 2] = a, b
            grupos.setdefault(clave, ([], nuevas))[0].append(tuple(r))
    return [(g, [p.texto(min(z[0] for z in g), min(z[1] for z in g)) for p in ps]) for g, ps in grupos.values()]


def ajustar_formato(m, h):
    """Lista nueva de formato condicional de la hoja h."""
    r, quedan = ConditionalFormattingList(), []
    for cf in h.conditional_formatting:
        zs = zonas(cf.sqref)
        for regla in cf.rules:
            partes = ajustar_zonas(m, h, zs, regla.formula or [])
            for nuevas, fs in partes:
                x = copy.copy(regla)
                x.dxf = regla.dxf
                x.formula = fs
                for tipo in ('colorScale', 'dataBar', 'iconSet'):
                    for v in getattr(getattr(x, tipo), 'cfvo', None) or ():
                        if isinstance(v.val, str):
                            q = m.formula('=' + v.val, h.title)[1:]
                            if '#' in q: v.type = 'formula'
                            v.val = q
                quedan.append((x, nuevas, cf.pivot))
    quedan.sort(key=lambda q: q[0].priority)
    for i, (x, nuevas, pivot) in enumerate(quedan, 1):
        x.priority = i
        r.add(ConditionalFormatting(rangos(nuevas), pivot=pivot), x)
    return r


def ajustar_validaciones(m, h):
    v = h.data_validations
    lista = []
    for d in v.dataValidation:
        if not d.sqref: continue
        fs = [d.formula1, d.formula2]
        for nuevas, gs in ajustar_zonas(m, h, zonas(d.sqref), [f for f in fs if f is not None]):
            x = copiar_validacion(d, nuevas)
            gs = iter(gs)
            x.formula1, x.formula2 = (None if f is None else next(gs) for f in fs)
            lista.append(x)
    return DataValidationList(v.disablePrompts, v.xWindow, v.yWindow, dataValidation=lista)


def copiar_validacion(d, zs):
    x = DataValidation(**{k: getattr(d, k) for k in ('type', 'formula1', 'formula2', 'showErrorMessage', 'showInputMessage', 'showDropDown', 'allowBlank',
                                                     'promptTitle', 'errorStyle', 'error', 'prompt', 'errorTitle', 'imeMode', 'operator')})
    x.sqref = rangos(zs)
    return x


# ----- filtros y tablas -----
def _ordenado(m, o, h):
    """Ajusta el sortState de un filtro o tabla; None si se pierde."""
    if o is None: return None
    o = copy.deepcopy(o)
    ref = m.formula('=' + o.ref, h.title)[1:] if o.ref else None
    cs = []
    for c in o.sortCondition:
        q = m.formula('=' + c.ref, h.title)[1:]
        if '#' in q: return None
        c.ref = q
        cs.append(c)
    if not ref or '#' in ref: return None
    o.ref, o.sortCondition = ref, cs
    return o


def _columnas_filtro(m, r, columnas, donde):
    """Mueve los colId; se niega si se borra una columna con un filtro puesto."""
    for x in columnas:
        if m.eje == 'c':
            p = m.pos(r[1] + x.colId)
            if p is None: raise NoSePuede('La columna %s tiene un filtro puesto%s. Muestra todos sus valores antes de quitarla.' % (letra(r[1] + x.colId), donde))
            x.colId = p - m.zona(r)[1]
    return columnas


def ajustar_filtro(m):
    f = m.h.auto_filter
    if not f.ref: return f
    r = F.limites(f.ref)
    n = m.zona(r)
    if n is None or m.eje == 'f' and m.n < 0 and m.en <= r[0] < m.fin:
        if f.filterColumn: raise NoSePuede('Esas %s llevan el encabezado de un filtro puesto. Quita el filtro antes.' % m.que())
        return AutoFilter()
    x = copy.deepcopy(f)
    x.sortState = _ordenado(m, f.sortState, m.h)
    x.filterColumn = _columnas_filtro(m, r, x.filterColumn, '')
    x.ref = '%s%d:%s%d' % (letra(n[1]), n[0], letra(n[3]), n[2])
    return x


def _nombre_libre(usados):
    i = 1
    while 'columna%d' % i in usados: i += 1
    usados.add('columna%d' % i)
    return 'Columna%d' % i


def ajustar_tablas(m):
    """({nombre: tabla nueva}, {(fila, col): encabezado}, [(tabla, columnas quitadas o None)])."""
    nuevas, celdas, rotas = {}, {}, []
    for nombre, t in dict(m.h.tables).items():
        r = F.limites(t.ref)
        n = m.zona(r)
        if n == r:
            nuevas[nombre] = t
            continue
        visible = t.displayName or nombre
        if n is None:
            rotas.append((visible, None))
            continue
        cab = 1 if t.headerRowCount is None else t.headerRowCount
        tot = t.totalsRowCount or 0
        x = copy.deepcopy(t)
        if m.eje == 'f' and m.n < 0:
            if cab and m.en < r[0] + cab and m.fin > r[0]:
                raise NoSePuede('No se puede quitar el encabezado de la tabla «%s» y dejar sus datos. Quita la tabla entera o elige otras filas.' % visible)
            if tot and m.en <= r[2] < m.fin: x.totalsRowCount, tot = None, 0
            if n[2] - n[0] + 1 <= cab + tot:
                raise NoSePuede('La tabla «%s» se quedaría sin filas de datos. Deja al menos una o quita la tabla entera.' % visible)
        x.ref = '%s%d:%s%d' % (letra(n[1]), n[0], letra(n[3]), n[2])
        if t.autoFilter is not None:
            x.autoFilter.ref = '%s%d:%s%d' % (letra(n[1]), n[0], letra(n[3]), n[2] - tot)
            x.autoFilter.sortState = _ordenado(m, t.autoFilter.sortState, m.h)
            x.autoFilter.filterColumn = _columnas_filtro(m, r, x.autoFilter.filterColumn, ' en la tabla «%s»' % visible)
        x.sortState = _ordenado(m, t.sortState, m.h)
        if m.eje == 'c' and t.tableColumns:
            cols = list(x.tableColumns)
            if m.n > 0 and r[1] < m.en <= r[3]:
                usados = {c.name.lower() for c in cols}
                libre = max(c.id for c in cols) + 1
                for k in range(m.n):
                    c = TableColumn(id=libre + k, name=_nombre_libre(usados))
                    cols.insert(m.en - r[1] + k, c)
                    if cab: celdas[r[0], m.en + k] = c.name
            elif m.n < 0:
                quitadas = [c.name for k, c in enumerate(cols) if m.en <= r[1] + k < m.fin]
                cols = [c for k, c in enumerate(cols) if not m.en <= r[1] + k < m.fin]
                if quitadas: rotas.append((visible, quitadas))
            x.tableColumns = cols
        nuevas[nombre] = x
    return nuevas, celdas, rotas


def _romper(f, rotas, propia=None):
    for tabla, cols in rotas: f = F.cambiar_tabla(f, tabla, cols, propia=tabla == propia)
    return f


# ----- gráficas e imágenes -----
def referencias(o, vistos=None):
    """Objetos de una gráfica de openpyxl que apuntan a celdas (tienen .f)."""
    vistos = set() if vistos is None else vistos
    if id(o) in vistos: return
    vistos.add(id(o))
    if type(o).__name__ in CACHES:
        yield o
        return
    for v in vars(o).values():
        for x in v if isinstance(v, (list, tuple)) else (v,):
            if isinstance(x, Serialisable): yield from referencias(x, vistos)


def graficas(w):
    """(hoja, gráfica) de todo el libro, también las hojas que son una gráfica."""
    for h in [*w.worksheets, *w.chartsheets]:
        for g in h._charts: yield h, g


def ajustar_ancla(m, a):
    """Ancla nueva de una gráfica o imagen; la misma si no se mueve. Los objetos nunca se pierden."""
    if isinstance(a, str):
        c = a.split('!')[-1].replace('$', '')
        r = F.limites(c)
        p = m.pos(r[m.i]) or m.en
        r = (p, r[1]) if m.i == 0 else (r[0], p)
        return '%s%d' % (letra(r[1]), r[0])
    if isinstance(a, AbsoluteAnchor) or not hasattr(a, '_from') or getattr(a, 'editAs', None) == 'absolute': return a
    k, o = ('row', 'rowOff') if m.eje == 'f' else ('col', 'colOff')

    def marca(d, orilla=False):
        v = getattr(d, k) + 1
        if orilla and v == m.en and not getattr(d, o): return d                # termina justo donde empieza el cambio
        p = m.pos(v)
        n = AnchorMarker(d.col, d.colOff, d.row, d.rowOff)
        setattr(n, k, min(p or m.en, m.lim) - 1)
        if p is None: setattr(n, o, 0)
        return n
    n = copy.copy(a)
    for x in ('pic', 'graphicFrame', 'sp', 'grpSp', 'cxnSp', 'contentPart', 'clientData', 'ext'):
        if hasattr(a, x): setattr(n, x, getattr(a, x))
    n._from = marca(a._from)
    t = getattr(a, 'to', None)
    if t is not None:
        n.to = marca(t, True)
        x, y = getattr(a._from, k), getattr(t, k)
        if m.n < 0 and m.pos(x + 1) is None and (m.pos(y + 1) is None or m.pos(y + 1) == m.en) or getattr(a, 'editAs', None) == 'oneCell':
            n.to = AnchorMarker(n.to.col, n.to.colOff, n.to.row, n.to.rowOff)      # conserva su tamaño
            setattr(n.to, k, min(getattr(n._from, k) + y - x, m.lim - 1))
            setattr(n.to, o, getattr(t, o))
            if m.n < 0 and m.pos(x + 1) is None: setattr(n._from, o, getattr(a._from, o))
    return n


# ----- lo demás -----
def _tablas_dinamicas(m):
    """[(objeto, ref nueva)] de las tablas dinámicas; se niega a deformarlas."""
    r, vistos = [], set()
    for h in m.w.worksheets:
        for p in h._pivots:
            if h is m.h:
                z = F.limites(p.location.ref)
                alto = p.location.rowPageCount
                if m.toca((max(z[0] - alto - 1, 1), *z[1:]) if alto else z):
                    raise NoSePuede('Ahí hay una tabla dinámica («%s») y se dañaría. Haz este cambio fuera de ella.' % p.name)
                r.append((p.location, a_texto(m.zona(z))))
            q = getattr(p.cache.cacheSource, 'worksheetSource', None) if p.cache is not None else None
            if q is None or id(q) in vistos or not q.ref or (q.sheet or h.title).lower() != m.h.title.lower(): continue
            vistos.add(id(q))
            z = F.limites(q.ref)
            if m.eje == 'c' and m.toca(z) or m.eje == 'f' and m.n < 0 and m.en <= z[0] < m.fin:
                raise NoSePuede('La tabla dinámica «%s» usa esos datos y quedaría dañada. Haz el cambio fuera de %s.' % (p.name, q.ref))
            r.append((q, a_texto(m.zona(z))))
    return r


def _matriz(m, h, k, v):
    """Fórmula de matriz (o tabla de datos) ya movida; la misma si no cambia."""
    if isinstance(v, DataTableFormula):
        if h is not m.h: return v
        z = max(F.limites(x)[m.i + 2] for x in (v.ref, v.r1, v.r2) if x)
        if m.en <= z: raise NoSePuede('La hoja tiene una tabla de datos (análisis de hipótesis) en %s; haz este cambio después de ella.' % v.ref)
        return v
    ref = v.ref
    if h is m.h:
        r = F.limites(ref)
        if m.parte(r): raise NoSePuede('La fórmula de matriz de %s quedaría partida. Elige %s fuera de ella o bórrala antes.' % (ref, m.que()))
        n = m.zona(r)
        if n is None: return v
        ref = a_texto(n)
    t = m.formula(v.text, h.title) if isinstance(v.text, str) else v.text
    return v if (ref, t) == (v.ref, v.text) else ArrayFormula(ref, t)


def _uniones(m):
    """({rango: rango nuevo}) de las celdas unidas; None donde dejan de existir."""
    r = {}
    for u in m.h.merged_cells.ranges:
        z = (u.min_row, u.min_col, u.max_row, u.max_col)
        n = m.zona(z)
        r[z] = n if n is not None and n[:2] != n[2:] else None
    return r


def _pone_uniones(h, sueltas, todas):
    """Quita las celdas de relleno de `sueltas`; luego deja `todas` como celdas unidas."""
    for a, b, c, d in sueltas:
        for f in range(a, c + 1):
            for k in range(b, d + 1):
                if isinstance(h._cells.get((f, k)), MergedCell): del h._cells[f, k]


def _une(h, zs, rehacer):
    h.merged_cells = MultiCellRange()
    for z in zs:
        if z in rehacer: h.merge_cells(a_texto(z))
        else: h.merged_cells.ranges.add(MergedCellRange(h, a_texto(z)))


def _corre_celdas(h, i, pos):
    viejas = list(h._cells.items())
    h._cells.clear()
    for k, x in viejas:
        p = pos(k[i])
        if p is None: continue
        if p != k[i]:
            if i: x.column = p
            else: x.row = p
            if getattr(x, '_hyperlink', None) is not None: x._hyperlink.ref = x.coordinate
        h._cells[x.row, x.column] = x


def _corre_medidas(h, eje, pos, lim):
    """Alturas de fila o anchos de columna; un grupo de columnas se mueve por sus dos orillas."""
    dims = h.row_dimensions if eje == 'f' else h.column_dimensions
    viejas = sorted(((k if eje == 'f' else num_col(k)), d) for k, d in dims.items())
    dims.clear()
    for k, d in viejas:
        if eje == 'c' and d.min and d.max and d.max > d.min:
            a = next((p for p in map(pos, range(d.min, d.max + 1)) if p), None)
            z = next((p for p in map(pos, range(d.max, d.min - 1, -1)) if p), None)
            if a is None: continue
            d.min, d.max = a, lim if d.max == lim else z
            d.index = letra(a)
            dims[letra(a)] = d
            continue
        p = pos(k)
        if p is None or p > lim: continue
        if eje == 'f':
            d.index = p
            dims[p] = d
        else:
            d.index, d.min, d.max = letra(p), p, p
            dims[letra(p)] = d


def _panel(m):
    """(xSplit, ySplit, topLeftCell) nuevos si se insertan o quitan filas o columnas fijas."""
    p = m.h.sheet_view.pane
    if p is None or p.state not in ('frozen', 'frozenSplit'): return None
    at = 'ySplit' if m.eje == 'f' else 'xSplit'
    n = int(getattr(p, at) or 0)
    if m.en > n: return None
    d = m.n if m.n > 0 else -(min(m.fin - 1, n) - m.en + 1)
    f, c = F.limites(p.topLeftCell or 'A1')[:2]
    v = [int(p.ySplit or 0), int(p.xSplit or 0)]
    v[m.i] = n + d
    e = [f, c]
    e[m.i] = max(e[m.i] + d, 1)
    return p, v, '%s%d' % (letra(e[1]), e[0])


def mover(l, h, eje, en, n):
    """Inserta (n>0) o borra (n<0) en el Libro l. Devuelve (deshacer, rehacer) ya aplicado."""
    m = Mov(l.w, h, eje, en, n)
    i, w = m.i, l.w
    dims = h.row_dimensions if eje == 'f' else h.column_dimensions
    if n > 0:
        usadas = [k if eje == 'f' else (d.max if d.max and d.max < m.lim else num_col(k)) for k, d in dims.items()]
        if en + n - 1 > m.lim or any(k[i] >= en and k[i] > m.lim - n for k in h._cells) or any(k >= en and k > m.lim - n for k in usadas):
            raise NoSePuede('La inserción rebasa el límite de la hoja')
        for t in h.tables.values():
            if m.zona(F.limites(t.ref))[i + 2] - F.limites(t.ref)[i + 2] not in (0, n): raise NoSePuede('La inserción rebasa el límite de la hoja')

    # 1. Calcular (aquí se rechaza lo que no se puede)
    tablas, encabezados, rotas = ajustar_tablas(m)
    filtro = ajustar_filtro(m)
    dinamicas = _tablas_dinamicas(m)
    formulas = {}                                          # (hoja, posición vieja): (valor viejo, valor nuevo)
    enlaces = []
    nombres_tablas = [t for t, _ in rotas]
    for q in w.worksheets:
        for k, x in q._cells.items():
            if x.data_type == 'f':
                v = x._value
                if isinstance(v, str):
                    z = m.formula(v, q.title)
                    if nombres_tablas: z = _romper(z, rotas)
                else:
                    z = _matriz(m, q, k, v)
                    if nombres_tablas and isinstance(z, ArrayFormula) and isinstance(z.text, str):
                        t = _romper(z.text, rotas)
                        if t != z.text: z = ArrayFormula(z.ref, t)
                if z is not v and z != v: formulas[q, k] = v, z
            y = getattr(x, '_hyperlink', None)
            if y is not None and y.location:
                z = m.formula(y.location, None)
                if z != y.location and '#REF!' not in z: enlaces.append((y, y.location, z))
    propios = []                                           # [(objeto, atributo, viejo, nuevo)]
    def poner(o, a, nuevo):
        viejo = getattr(o, a)
        if nuevo is not viejo and nuevo != viejo: propios.append((o, a, viejo, nuevo))
    for y, _, z in enlaces: poner(y, 'location', z)
    for o, ref in dinamicas: poner(o, 'ref', ref)
    for q, nombres in [(None, w.defined_names)] + [(q, q.defined_names) for q in w.worksheets]:
        for x in nombres.values():
            if isinstance(x.attr_text, str): poner(x, 'attr_text', _romper(m.formula(x.attr_text, None, True), rotas))
    for _, g in graficas(w):
        for r in referencias(g):
            f = m.formula(r.f, None) if r.f else r.f
            if f != r.f:
                poner(r, 'f', f)
                poner(r, CACHES[type(r).__name__], None)
    for o in [*h._charts, *h._images]: poner(o, 'anchor', ajustar_ancla(m, o.anchor))
    for q in w.worksheets:
        otras = tablas if q is h else dict(q.tables)
        for nombre, t in list(otras.items()):
            for c in t.tableColumns:
                for a in ('calculatedColumnFormula', 'totalsRowFormula'):
                    x = getattr(c, a)
                    if x is None or not isinstance(x.attr_text, str): continue
                    f = _romper(m.formula('=' + x.attr_text, q.title), rotas, t.displayName)[1:]
                    if f != x.attr_text: poner(x, 'attr_text', f)
        if len(q.conditional_formatting): propios.append((q, 'conditional_formatting', q.conditional_formatting, ajustar_formato(m, q)))
        if q.data_validations.dataValidation: propios.append((q, 'data_validations', q.data_validations, ajustar_validaciones(m, q)))
    propios.append((h, 'auto_filter', h.auto_filter, filtro))
    if h._print_area.ranges:
        zs = [z for z in map(m.zona, zonas(h._print_area)) if z]
        propios.append((h, '_print_area', h._print_area, PrintArea([a_texto(z) for z in zs]) if zs else PrintArea()))
    if h._print_rows and eje == 'f':
        t = F.mover_tramo(h._print_rows.min_row, h._print_rows.max_row, en, n, m.lim)
        propios.append((h, '_print_rows', h._print_rows, RowRange(min_row=t[0], max_row=t[1]) if t else None))
    if h._print_cols and eje == 'c':
        t = F.mover_tramo(num_col(h._print_cols.min_col), num_col(h._print_cols.max_col), en, n, m.lim)
        propios.append((h, '_print_cols', h._print_cols, ColRange(min_col=letra(t[0]), max_col=letra(t[1])) if t else None))
    saltos = h.row_breaks if eje == 'f' else h.col_breaks
    if saltos.brk:
        vistos, brk = set(), []
        for b in saltos.brk:
            p = m.pos(b.id) or en - 1
            if p < 1 or p in vistos: continue
            vistos.add(p)
            x = copy.copy(b)
            x.id = p
            brk.append(x)
        propios.append((saltos, 'brk', saltos.brk, brk))
    for e in h.scenarios.scenario:
        celdas = []
        for c in e.inputCells:
            z = m.formula('=' + c.r, h.title)[1:]
            if '#' in z: continue
            c = copy.copy(c)
            c.r = z
            celdas.append(c)
        propios.append((e, 'inputCells', e.inputCells, celdas))
    panel = _panel(m)
    if panel:
        p, v, esquina = panel
        poner(p, 'ySplit', v[0] or None)
        poner(p, 'xSplit', v[1] or None)
        poner(p, 'topLeftCell', esquina)
        if not any(v): propios.append((h.sheet_view, 'pane', p, None))
        if not all(v) and p.ySplit and p.xSplit or not any(v):              # ya no existen algunos de los paneles
            zona_ = 'bottomLeft' if v[0] else 'topRight' if v[1] else None
            poner(p, 'activePane', zona_ or 'topLeft')
            propios.append((h.sheet_view, 'selection', h.sheet_view.selection, [Selection(pane=zona_)]))
    uniones = _uniones(m)
    deshechas = [z for z, q in uniones.items() if q is None or (q[2] - q[0], q[3] - q[1]) != (z[2] - z[0], z[3] - z[1])]
    esquinas = {z[:2]: l.estado(h, *z[:2]) for z in deshechas}

    # 2. Lo que se pierde, para deshacer
    borradas = range(en, m.fin) if n < 0 else range(0)
    perdidas = {k: l.estado(h, *k) for k in h._cells if k[i] in borradas}
    grupos = {k: (d.min, d.max) for k, d in dims.items()} if eje == 'c' else {}
    medidas = {k: d for k, d in dims.items() if (k if eje == 'f' else num_col(k)) in borradas and not (eje == 'c' and d.max and d.min and d.max > d.min)}
    enteros = {k: d for k, d in dims.items() if eje == 'c' and d.max and d.min and d.max > d.min and m.zona((1, d.min, 1, d.max)) is None}
    viejas_tablas = dict(h.tables)
    viejos = l.viejos
    nuevos_viejos = {}
    for k, v in viejos.items():
        p = m.pos(k[1 + i]) if k[0] == h.title else k[1 + i]
        if p: nuevos_viejos[(k[0], p, k[2]) if i == 0 else (k[0], k[1], p)] = v

    def pon_tablas(d):
        h._tables.clear()
        dict.update(h._tables, d)

    def nueva(q, k):
        """Posición que tiene ahora una celda de antes."""
        if q is not h: return k
        p = m.pos(k[i])
        return None if p is None else (p, k[1]) if i == 0 else (k[0], p)

    def valor(q, k, v):
        x = q._cells.get(k) if k else None
        if x is not None and not isinstance(x, MergedCell): x._value, x.data_type = v, 'f'

    def adelante():
        _pone_uniones(h, deshechas, ())
        _corre_celdas(h, i, m.pos)
        _corre_medidas(h, eje, m.pos, m.lim)
        for (q, k), (_, z) in formulas.items(): valor(q, nueva(q, k), z)
        for o, a, _, z in propios: setattr(o, a, z)
        pon_tablas(tablas)
        for k, t in encabezados.items():
            x = h.cell(*k)
            x._value, x.data_type = t, 's'
            vecina = h._cells.get((k[0], en - 1))
            if vecina is not None and vecina.has_style: x._style = copy.copy(vecina._style)
        _une(h, [q for q in uniones.values() if q], {uniones[z] for z in deshechas if uniones[z]})
        l.viejos = nuevos_viejos

    def atras():
        for k in encabezados: h._cells.pop(k, None)
        _pone_uniones(h, [uniones[z] for z in deshechas if uniones[z]], ())
        _corre_celdas(h, i, (lambda p: p if p < en else None if p < en + n else p - n) if n > 0 else (lambda p: p if p < en else p - n))
        _corre_medidas(h, eje, (lambda p: p if p < en else None if p < en + n else p - n) if n > 0 else (lambda p: p if p < en else p - n), m.lim)
        for k, d in medidas.items():
            if eje == 'f': d.index = k
            else: d.index, (d.min, d.max) = k, grupos[k]
            dims[k] = d
        for k, d in enteros.items(): dims[k] = d
        for k, (a, z) in grupos.items():
            if k not in dims and a and z and z > a:                   # el grupo cambió de primera columna
                d = next((x for x in dims.values() if x.max == z and x.min and x.max > x.min), None)
                if d is not None:
                    dims.pop(letra(d.min), None)
                    dims[k] = d
            if k in dims and a: dims[k].index, dims[k].min, dims[k].max = k, a, z
        for k, e in perdidas.items(): l.restaurar(h, k, e)
        for (q, k), (v, _) in formulas.items(): valor(q, k, v)
        for o, a, v, _ in reversed(propios): setattr(o, a, v)
        pon_tablas(viejas_tablas)
        _une(h, list(uniones), set(deshechas))
        for k, e in esquinas.items(): l.restaurar(h, k, e)
        l.viejos = viejos
    adelante()
    return atras, adelante


# ----- cambiar el nombre de una hoja -----
def renombrar(l, h, nuevo):
    """Pone el nombre nuevo en todo lo que apunta a la hoja: fórmulas, reglas, listas, gráficas, nombres y enlaces."""
    viejo = h.title
    r = lambda f: F.renombrar_hoja(f, viejo, nuevo) if isinstance(f, str) and '!' in f else f
    for q in l.w.worksheets:
        for x in q._cells.values():
            if x.data_type == 'f':
                if isinstance(x._value, str): x._value = r(x._value)
                elif isinstance(x._value, ArrayFormula): x._value = ArrayFormula(x._value.ref, r(x._value.text))
            y = getattr(x, '_hyperlink', None)
            if y is not None and y.location: y.location = r(y.location)
        for cf in q.conditional_formatting:
            for regla in cf.rules: regla.formula = [r(f) for f in regla.formula or []]
        for d in q.data_validations.dataValidation: d.formula1, d.formula2 = r(d.formula1), r(d.formula2)
        for t in q.tables.values():
            for c in t.tableColumns:
                for x in (c.calculatedColumnFormula, c.totalsRowFormula):
                    if x is not None: x.attr_text = r(x.attr_text)
        for p in q._pivots:
            o = getattr(p.cache.cacheSource, 'worksheetSource', None) if p.cache is not None else None
            if o is not None and (o.sheet or '').lower() == viejo.lower(): o.sheet = nuevo
        for x in q.defined_names.values(): x.attr_text = r(x.attr_text)
    for x in l.w.defined_names.values(): x.attr_text = r(x.attr_text)
    for _, g in graficas(l.w):
        for x in referencias(g): x.f = r(x.f)
    h.title = nuevo
    l.viejos = {(nuevo, *k[1:]) if k[0] == viejo else k: x for k, x in l.viejos.items()}


# ----- encabezados de tabla -----
def tabla_en(h, f, c):
    """Tabla que ocupa la celda, o None."""
    for t in h.tables.values():
        r = F.limites(t.ref)
        if r[0] <= f <= r[2] and r[1] <= c <= r[3]: return t


def encabezados_cambiados(h, celdas):
    """[(columna de la tabla, tabla, posición)] cuyo título de celda ya no es el que guarda la tabla."""
    r = []
    for t in h.tables.values():
        if t.headerRowCount == 0 or not t.tableColumns: continue
        a, b, _, d = F.limites(t.ref)
        for k, c in enumerate(t.tableColumns):
            if b + k <= d and (a, b + k) in celdas: r.append((c, t, (a, b + k)))
    return r
