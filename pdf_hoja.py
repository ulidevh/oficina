"""El PDF de un libro: qué hojas y celdas salen, en cuántas páginas se reparten y cómo se dibuja cada una.
Se hace desde el libro y no desde la vista, y se escribe página por página: una hoja grande no llena la memoria. Las medidas van en puntos."""
import bisect
import datetime as dt
import math
import os
import re
from gi.repository import Gtk, Pango
from openpyxl.cell.cell import MergedCell
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.utils import column_index_from_string as num_col, get_column_letter as letra_col, range_boundaries
from openpyxl.worksheet.worksheet import Worksheet
from lxml import etree
import formulas as F
import graficas
import graficas_dia
import pdf
from pdf_texto import Hoja_letras, Letras, TemaWord

K = Pango.SCALE
PX = .75                        # un pixel de Excel en puntos
ANCHO_MAX = 104 * PX             # hasta dónde crece una columna sin ancho propio si algo no cabe: lo que mide en pantalla
MARGEN = 2                      # entre la orilla de la celda y su texto
PAPEL = {1: (612, 792), 2: (612, 792), 3: (792, 1224), 4: (1224, 792), 5: (612, 1008), 6: (396, 612), 7: (522, 756), 8: (841.9, 1190.6), 9: (595.3, 841.9), 10: (595.3, 841.9),
         11: (419.5, 595.3), 12: (708.7, 1000.6), 13: (515.9, 728.5), 14: (612, 936), 66: (1190.6, 1683.8), 70: (297.6, 419.5)}
GRUESO = {'hair': .25, 'thin': .5, 'dotted': .5, 'dashed': .5, 'dashDot': .5, 'dashDotDot': .5, 'medium': 1.25, 'mediumDashed': 1.25, 'mediumDashDot': 1.25, 'mediumDashDotDot': 1.25,
          'slantDashDot': 1.25, 'thick': 2.25, 'double': .5}
RAYA = {'hair': 'dotted', 'dotted': 'dotted', 'dashed': 'dashed', 'mediumDashed': 'dashed', 'dashDot': 'dash-dot', 'mediumDashDot': 'dash-dot', 'slantDashDot': 'dash-dot',
        'dashDotDot': 'dash-dot-dot', 'mediumDashDotDot': 'dash-dot-dot'}
TRAMA = {'solid': 1, 'darkGray': .75, 'mediumGray': .5, 'lightGray': .25, 'gray125': .125, 'gray0625': .0625}        # cuánto tapa; las demás tramas, a medias
COLORES = {'red': 'FF0000', 'rojo': 'FF0000', 'blue': '0000FF', 'azul': '0000FF', 'green': '00B050', 'verde': '00B050', 'black': '000000', 'negro': '000000', 'white': 'FFFFFF',
           'blanco': 'FFFFFF', 'yellow': 'FFFF00', 'amarillo': 'FFFF00', 'magenta': 'FF00FF', 'cyan': '00FFFF'}


def _mezcla(a, b, k):
    """El color a sobre el b, tapándolo en la proporción k."""
    return ''.join('%02X' % round(x * k + y * (1 - k)) for x, y in zip(bytes.fromhex(a[-6:]), bytes.fromhex(b[-6:])))


def _color_numero(formato, v):
    """El [Rojo] de un formato de número, según el signo del valor."""
    if '[' not in formato or not isinstance(v, (int, float)):
        return None
    p = formato.split(';')
    t = p[1] if v < 0 and len(p) > 1 else p[2] if v == 0 and len(p) > 2 else p[0]
    m = re.search(r'\[([A-Za-z]+)\]', t)
    return COLORES.get(m[1].lower()) if m else None


# ----- medidas -----
class Eje:
    """Dónde empieza cada fila o columna."""
    def __init__(s, base, propios, n):
        s.base, s.propios = base, propios
        s.ini = [0]
        for i in range(1, n + 1):
            s.ini.append(s.ini[-1] + propios.get(i, base))

    def pos(s, i):
        n = len(s.ini)
        return s.ini[i - 1] if i <= n else s.ini[-1] + (i - n) * s.base

    def tam(s, i):
        return s.propios.get(i, s.base)


def cortar(eje, a, z, cabe, saltos=(), titulo=None):
    """Reparte de a a z en tramos [(inicio, fin)] de a lo más `cabe`. Una fila o columna que no cabe sola se parte.
    titulo = (primera, última) de lo que se repite: quita lugar en los tramos que empiezan después."""
    r, x, fin = [], eje.pos(a), eje.pos(z + 1)
    saltos = sorted(eje.pos(i + 1) for i in saltos if a <= i < z)
    orillas = [eje.pos(i) for i in range(a, z + 2)]
    while x < fin - .01:
        util = cabe
        if titulo and x >= eje.pos(titulo[1] + 1) - .01:
            t = eje.pos(titulo[1] + 1) - eje.pos(titulo[0])
            util = cabe - t if t < cabe * .75 else cabe
        tope = min(x + util, fin)
        i = bisect.bisect_right(saltos, x + .01)
        if i < len(saltos):
            tope = min(tope, saltos[i])
        y = orillas[bisect.bisect_right(orillas, tope + .01) - 1]
        if y <= x + .01:                    # más grande que la página
            y = tope
        r.append((x, y))
        x = y
    return r


class Estilo:
    """El formato de una celda ya traducido. Se comparte entre todas las que lo usan."""
    def __init__(s, w, x, cambios=None):
        l, q, a = w.l, x.font, x.alignment
        c = cambios or {}
        s.w, s.nf = w, x.number_format or 'General'
        s.e = {'fuente': q.name or w.normal, 'sz': q.sz or 11, 'b': c.get('b', q.b), 'i': c.get('i', q.i)}
        s.color = c.get('color') or l.color(q.color) or '000000'
        s.sub = c.get('u', q.u)
        s.tacha, s.vert = c.get('strike', q.strike), q.vertAlign
        s.fondo = c.get('fondo') or s._relleno(l, x.fill)
        b = x.border
        lado = lambda z: (z.style, l.color(z.color) or '000000') if z is not None and z.style else None
        s.lados = [lado(z) for z in (b.left, b.top, b.right, b.bottom)]
        d = lado(b.diagonal)
        s.diagonal = d and (d, b.diagonalDown, b.diagonalUp)
        s.con_lados = any(s.lados) or bool(d)
        s.h, s.v = a.horizontal or 'general', a.vertical or 'bottom'
        s.envuelve = bool(a.wrap_text) or s.h in ('justify', 'distributed') or s.v in ('justify', 'distributed')
        s.encoge, s.sangria, s.giro = bool(a.shrink_to_fit), (a.indent or 0) * 6.75, a.textRotation or 0
        s.visible = bool(s.fondo or s.con_lados)
        s.fuente, (asc, desc, _) = w.letras.fuente(s.e, .65 if s.vert in ('superscript', 'subscript') else 1)
        s.alto = asc + desc
        s.l = None

    @staticmethod
    def _relleno(l, r):
        p = getattr(r, 'patternType', None)
        if getattr(r, 'stop', None):                    # degradado: el color de en medio
            c = [l.color(x.color) or 'FFFFFF' for x in r.stop]
            return _mezcla(c[0], c[-1], .5)
        if p in (None, 'none'):
            return None
        f = l.color(r.fgColor)
        if p == 'solid':
            return f or 'FFFFFF'
        return _mezcla(f or '000000', (l.color(r.bgColor) if r.bgColor is not None and r.bgColor.rgb != '00000000' else None) or 'FFFFFF', TRAMA.get(p, .5))

    def atributos(s, l, bloques=()):
        at = Pango.AttrList()

        def pon(a, i=0, f=2 ** 31 - 1):
            a.start_index, a.end_index = i, f
            at.insert(a)
        pon(Pango.attr_insert_hyphens_new(False))
        if s.sub and s.sub != 'none':
            pon(Pango.attr_underline_new(Pango.Underline.DOUBLE if 'double' in str(s.sub) else Pango.Underline.SINGLE))
        if s.tacha:
            pon(Pango.attr_strikethrough_new(True))
        if s.vert in ('superscript', 'subscript'):
            pon(Pango.attr_rise_new(int(s.e['sz'] * (.34 if s.vert == 'superscript' else -.12) * K)))
        i = 0
        for t, q in bloques:
            f = i + len(t.encode())
            if q is not None and f > i:
                e = {'fuente': q.rFont or s.e['fuente'], 'sz': q.sz or s.e['sz'], 'b': q.b, 'i': q.i}
                alto = q.vertAlign in ('superscript', 'subscript')
                pon(Pango.attr_font_desc_new(s.w.letras.fuente(e, .65 if alto else 1)[0]), i, f)
                if alto:
                    pon(Pango.attr_rise_new(int(e['sz'] * (.34 if q.vertAlign == 'superscript' else -.12) * K)), i, f)
                if q.u and q.u != 'none':
                    pon(Pango.attr_underline_new(Pango.Underline.SINGLE), i, f)
                if q.strike:
                    pon(Pango.attr_strikethrough_new(True), i, f)
                c = s.w.l.color(q.color)
                if c:
                    pon(Pango.attr_foreground_new(*(int(c[k:k + 2], 16) * 257 for k in (0, 2, 4))), i, f)
            i = f
        l.set_attributes(at)

    def composicion(s, t, ancho=None, bloques=()):
        """Texto de Pango. El sencillo se reutiliza: sirve hasta que se pide el siguiente."""
        if ancho is None and not bloques and '\n' not in t:
            l = s.l
            if l is None:
                l = s.l = s.w.lz.composicion('')
                l.set_font_description(s.fuente)
                s.atributos(l)
            l.set_text(t, -1)
            return l
        l = s.w.lz.composicion(t)
        l.set_font_description(s.fuente)
        s.atributos(l, bloques)
        if ancho is not None:
            l.set_width(int(max(ancho, 4) * K))
            l.set_wrap(Pango.WrapMode.WORD_CHAR)
        return l


class Trozo:
    """Un rectángulo de celdas que se reparte en páginas: la hoja entera o una de sus áreas de impresión."""
    def __init__(s, r, xs, ys, hechas):
        s.r, s.xs, s.ys, s.hechas = r, xs, ys, hechas          # hechas: [(columna de páginas, fila de páginas)]


class Plana:
    """Una hoja del libro lista para imprimirse."""
    def __init__(s, w, h):
        s.w, s.h, s.l = w, h, w.l
        s.estilos, s.cambiados = {}, {}
        s.condicional = bool(len(h.conditional_formatting))
        s.unidas, s.uniones = {}, []
        for m in h.merged_cells.ranges:
            r = (m.min_row, m.min_col, m.max_row, m.max_col)
            s.uniones.append(r)
        p = h.page_setup
        s.papel()
        s.fijo = p.scale if p.scale and not s._ajusta() else None
        s.trozos, s.escala = [], 1

    # página
    def papel(s):
        p, m = s.h.page_setup, s.h.page_margins
        if p.paperSize:
            w, h = PAPEL.get(int(p.paperSize), PAPEL[1])
        else:                           # el de este país
            q = Gtk.PaperSize.new(Gtk.PaperSize.get_default())
            w, h = q.get_width(Gtk.Unit.POINTS), q.get_height(Gtk.Unit.POINTS)
        a, b = (_medida(getattr(p, k, None)) for k in ('paperWidth', 'paperHeight'))
        if a and b:
            w, h = a, b
        if (p.orientation == 'landscape') != (w > h):
            w, h = h, w
        s.pw, s.ph = w, h
        v = lambda x, d: (d if x is None else max(float(x), 0)) * 72
        s.izq, s.der, s.arr, s.aba = v(m.left, .7), v(m.right, .7), v(m.top, .75), v(m.bottom, .75)
        s.sobre, s.bajo = v(m.header, .3), v(m.footer, .3)
        if s.pw - s.izq - s.der < 36:
            s.izq = s.der = 18
        if s.ph - s.arr - s.aba < 36:
            s.arr = s.aba = 18
        s.util_w, s.util_h = s.pw - s.izq - s.der, s.ph - s.arr - s.aba

    def _ajusta(s):
        q = s.h.sheet_properties.pageSetUpPr
        return bool(q is not None and q.fitToPage)

    # estilos y textos
    def estilo(s, x, f, c):
        regla = s.l.formato_de(s.h, f, c) if s.condicional else None
        k = x._style.tobytes() if x is not None and x._style is not None else b''
        if regla:
            k = (k, tuple(sorted(regla.items())))
        e = s.estilos.get(k)
        if e is None:
            e = s.estilos[k] = Estilo(s.w, x if x is not None else s.w.vacia(s.h), regla)
        return e

    def texto(s, x, f, c, e):
        """(texto, es número, valor) de una celda con algo dentro."""
        v, mal, _ = s.l.valor(s.h, f, c)
        if v is None:
            return '', False, None
        if mal:
            return str(v), False, None
        if isinstance(v, str):
            return v, False, v
        try:
            t = F.formatear(v, e.nf)
        except Exception:
            t = F.general(v) if isinstance(v, (int, float)) else str(v)
        return t, not isinstance(v, bool), v

    def alineado(s, x, e, num, v):
        """left, center o right de un texto."""
        if e.h != 'general':
            return {'center': 'center', 'centerContinuous': 'center', 'right': 'right'}.get(e.h, 'left')
        return 'right' if num else 'center' if isinstance(v, bool) or v is None else 'left'

    # medir
    def medir(s):
        """Recorre las celdas una vez: hasta dónde llega lo que se ve y cuánto miden las filas y columnas sin tamaño propio."""
        h, d = s.h, s.h.sheet_format
        for a, b, c, e in s.uniones:
            if (c - a + 1) * (e - b + 1) < 200000:
                for f in range(a, c + 1):
                    for k in range(b, e + 1):
                        s.unidas[f, k] = (a, b, c, e)
        letra = s.w.digito * PX
        base_c = d.defaultColWidth * letra if d.defaultColWidth else math.ceil(((d.baseColWidth or 8) * s.w.digito + 5) / 8) * 8 * PX
        cols, grupos = {}, []
        for k, x in h.column_dimensions.items():
            w = 0 if x.hidden else x.width * letra if x.width else None
            if w is None:
                continue
            if x.min and x.max and x.max > x.min:
                grupos.append((x.min, x.max, w))
            else:
                cols[num_col(k)] = w
        filas = {k: 0 if x.hidden else x.height for k, x in h.row_dimensions.items() if x.hidden or x.height}
        base_f = d.defaultRowHeight or 15
        altas, largos, envueltas = {}, {}, []
        s.nf = s.nc = 0
        s.llenas = h._cells
        s.contenido = []
        n = 0
        for (f, c), x in h._cells.items():
            n += 1
            if n % 400 == 0:
                yield
            if filas.get(f) == 0:
                continue
            e = s.estilo(x, f, c)
            vale = x.value is not None and not isinstance(x, MergedCell)
            if not vale and not e.visible:
                continue
            s.contenido.append((f, c))
            s.nf, s.nc = max(s.nf, f), max(s.nc, c)
            if not vale:
                continue
            u = s.unidas.get((f, c))
            if f not in filas and (not u or u[0] == u[2]):
                if u:
                    altas[f] = max(altas.get(f, 0), e.alto + 1.5)
                elif e.envuelve or e.giro or type(x.value) is CellRichText or isinstance(x.value, str) and '\n' in x.value:
                    envueltas.append((f, c))
                elif e.alto > base_f - 1:
                    altas[f] = max(altas.get(f, 0), e.alto + 1.5)
            if d.defaultColWidth or c in cols or e.envuelve or e.giro or (f, c) in s.unidas:
                continue
            t, num, v = s.texto(x, f, c, e)
            if isinstance(v, str) and not s._llena(f, c + 1):
                continue
            l = largos.setdefault(c, [])
            k = len(t) * e.e['sz']
            if len(l) < 4 or k > l[-1][0]:
                l.append((k, t, e))
                l.sort(key=lambda q: -q[0])
                del l[4:]
        # las columnas que necesitan más lugar
        for c, l in largos.items():
            if any(a <= c <= z for a, z, _ in grupos):
                continue
            w = max(e.composicion(t).get_size()[0] / K for _, t, e in l) + 2 * MARGEN + .5
            if w > base_c:
                cols[c] = min(w, ANCHO_MAX)
        for a, z, w in grupos:
            for c in range(a, min(z, max(s.nc + 40, a + 1)) + 1):
                cols.setdefault(c, w)
        s.C = Eje(base_c, cols, s.nc + 1)
        for n, (f, c) in enumerate(envueltas):
            if n % 200 == 0:
                yield
            x = h._cells[f, c]
            e = s.estilo(x, f, c)
            l, w, a = s._letrero(x, f, c, e, s.C.tam(c))[:3]
            if e.giro:
                q = math.radians(min(e.giro if e.giro <= 90 else e.giro - 90, 90))
                a = w * math.sin(q) + a * math.cos(q) if e.giro != 255 else a
            altas[f] = min(max(altas.get(f, 0), a + 1.5), 409)
        for f, a in altas.items():
            if a > base_f:
                filas[f] = a
        s.F = Eje(base_f, filas, s.nf + 1)
        s.objetos = []
        for o in [*h._images, *h._charts]:
            r = s._caja(o.anchor, o)
            if r and r[2] > 0 and r[3] > 0:
                s.objetos.append((o, r))
        yield

    def _llena(s, f, c):
        x = s.llenas.get((f, c))
        return x is not None and x.value is not None

    def _caja(s, a, o):
        """Lugar de una imagen o gráfica en la hoja."""
        p, t = getattr(a, '_from', None), getattr(a, 'to', None)
        grande = o in s.h._charts
        if isinstance(a, str):
            m = re.match(r'([A-Z]+)(\d+)', a)
            k = 360000 if grande else 9525
            return s.C.pos(num_col(m[1])), s.F.pos(int(m[2])), o.width * k / 12700, o.height * k / 12700
        if p is not None:
            en = lambda q: (s.C.pos(q.col + 1) + min((q.colOff or 0) / 12700, max(s.C.tam(q.col + 1), 0)), s.F.pos(q.row + 1) + min((q.rowOff or 0) / 12700, max(s.F.tam(q.row + 1), 0)))
            x, y = en(p)
            if t is not None:
                x1, y1 = en(t)
                return x, y, x1 - x, y1 - y
            return x, y, a.ext.width / 12700, a.ext.height / 12700
        if getattr(a, 'pos', None) is not None:
            return a.pos.x / 12700, a.pos.y / 12700, a.ext.width / 12700, a.ext.height / 12700
        return None

    # repartir
    def repartir(s):
        """Divide la hoja en páginas. Devuelve cuántas."""
        h = s.h
        areas = [(r.min_row, r.min_col, r.max_row, r.max_col) for r in h._print_area.sorted()] if h._print_area.ranges else []
        propias = bool(areas)
        xs = [x + w for _, (x, _, w, _) in s.objetos]
        ys = [y + a for _, (_, y, _, a) in s.objetos]
        nf, nc = s.nf, s.nc
        for a, b, c, d in s.uniones:
            if (a, b) in s.llenas and (s.llenas[a, b].value is not None or s.estilo(s.llenas[a, b], a, b).visible):
                nf, nc = max(nf, c), max(nc, d)
        while xs and s.C.pos(nc + 1) < max(xs) - .5 and nc < 16384:
            nc += 1
        while ys and s.F.pos(nf + 1) < max(ys) - .5 and nf < 1048576:
            nf += 1
        if not nf or not nc:
            return 0
        if propias:
            areas = [(a, b, min(c, max(nf, a)), min(d, max(nc, b))) for a, b, c, d in areas]
        else:
            areas = [(1, 1, nf, max(nc, s._derrame(nf, nc)))]
        tf, tc = h.print_title_rows, h.print_title_cols
        s.tf = tuple(int(x) for x in tf.replace('$', '').split(':')) if tf else None
        s.tc = tuple(num_col(x) for x in tc.replace('$', '').split(':')) if tc else None
        o = h.print_options
        s.rejilla, s.rotulos = bool(o.gridLines), bool(o.headings)
        s.rot = (len(str(nf)) * 5.5 + 8, 13) if s.rotulos else (0, 0)
        ajusta = s._ajusta()
        s.escala = min(max(h.page_setup.scale or 100, 10), 400) / 100
        saltos_f = [b.id for b in h.row_breaks.brk] if not ajusta else []
        saltos_c = [b.id for b in h.col_breaks.brk] if not ajusta else []

        def reparte(k):
            w, a = s.util_w / k - s.rot[0], s.util_h / k - s.rot[1]
            return [(r, cortar(s.C, r[1], r[3], w, saltos_c, s.tc), cortar(s.F, r[0], r[2], a, saltos_f, s.tf)) for r in areas]
        if ajusta:
            q = lambda v: 1 if v is None else int(v)
            pw, ph = q(h.page_setup.fitToWidth), q(h.page_setup.fitToHeight)
            bien = lambda k: all((not pw or len(x) <= pw) and (not ph or len(y) <= ph) for _, x, y in reparte(k / 100))
            a, z = 10, 100
            while a < z:
                m = (a + z + 1) // 2
                if bien(m):
                    a = m
                else:
                    z = m - 1
            s.escala = a / 100
        s.trozos = []
        for r, x, y in reparte(s.escala):
            todas = [(i, j) for i in range(len(x)) for j in range(len(y))] if h.page_setup.pageOrder != 'overThenDown' else [(i, j) for j in range(len(y)) for i in range(len(x))]
            if len(todas) > 1 and not propias:          # las que quedarían en blanco no se gastan
                con = s._con_algo(x, y)
                todas = [p for p in todas if p in con] or todas[:1]
            s.trozos.append(Trozo(r, x, y, todas))
        return sum(len(t.hechas) for t in s.trozos)

    def _derrame(s, nf, nc):
        """Última columna que toca un texto largo que se sale de la suya."""
        ult = {}
        for f, c in s.contenido:
            if s._llena(f, c) and c > ult.get(f, 0):
                ult[f] = c
        fin, tope = s.C.pos(nc + 1), 0
        for f, c in ult.items():
            x = s.llenas[f, c]
            if not isinstance(x.value, str) or (f, c) in s.unidas:
                continue
            e = s.estilo(x, f, c)
            if e.envuelve or e.giro or e.encoge or e.h not in ('general', 'left') or s.C.pos(c) + len(x.value) * e.e['sz'] < fin:
                continue
            t, num, _ = s.texto(x, f, c, e)
            if t and not num and '\n' not in t:
                tope = max(tope, s.C.pos(c) + e.composicion(t).get_size()[0] / K + MARGEN + e.sangria)
        while s.C.pos(nc + 1) < tope and nc < 16384:
            nc += 1
        return nc

    def _con_algo(s, xs, ys):
        """Las páginas (columna, fila) en las que se ve algo."""
        ax, ay = [x for x, _ in xs], [y for y, _ in ys]
        r = set()
        for f, c in s.contenido:
            u = s.unidas.get((f, c))
            y, x0 = s.F.pos(f), s.C.pos(c)
            x1 = s.C.pos((u[3] if u else c) + 1)
            y1 = s.F.pos((u[2] if u else f) + 1)
            q = s.llenas.get((f, c))
            if len(ax) > 1 and q is not None and isinstance(q.value, str) and not u:
                e = s.estilo(q, f, c)
                i = bisect.bisect_right(ax, x0 + .01)
                if not e.envuelve and not e.giro and i < len(ax) and x0 + len(q.value) * e.e['sz'] > ax[i] and e.h in ('general', 'left'):
                    t = s.texto(q, f, c, e)[0]
                    x1 = max(x1, x0 + e.composicion(t.replace('\n', ' ')).get_size()[0] / K)
                    k = c + 1
                    while s.C.pos(k) < x1:
                        if s._llena(f, k):
                            x1 = s.C.pos(k)
                        k += 1
            for i in range(max(bisect.bisect_right(ax, x0 + .01) - 1, 0), max(bisect.bisect_left(ax, x1 - .01), 1)):
                for j in range(max(bisect.bisect_right(ay, y + .01) - 1, 0), max(bisect.bisect_left(ay, y1 - .01), 1)):
                    r.add((i, j))
        for _, (x, y, w, a) in s.objetos:
            r |= {(i, j) for i, (x0, x1) in enumerate(xs) for j, (y0, y1) in enumerate(ys) if x < x1 and x + w > x0 and y < y1 and y + a > y0}
        return r

    # dibujar
    def _letrero(s, x, f, c, e, ancho):
        """(composición, ancho, alto, alineación, encogido) del texto de una celda, o None si no hay."""
        t, num, v = s.texto(x, f, c, e)
        if not t:
            return None
        if len(t) > 8000:
            t = t[:8000]
        al = s.alineado(x, e, num, v)
        cabe = ancho - 2 * MARGEN - e.sangria
        bloques = [(b.text, b.font) if isinstance(b, TextBlock) else (b, None) for b in x.value] if type(x.value) is CellRichText else ()
        if e.giro == 255:
            t = '\n'.join(t)
        elif e.h == 'fill' and not num:
            w = e.composicion(t).get_size()[0] / K
            t *= max(int(cabe / w), 1) if w > 0 else 1
        envuelve = e.envuelve and not num and not e.giro
        l = e.composicion(t, cabe if envuelve else None, bloques)
        if envuelve or '\n' in t:
            l.set_alignment({'center': Pango.Alignment.CENTER, 'right': Pango.Alignment.RIGHT}.get(al, Pango.Alignment.LEFT))
            if e.h in ('justify', 'distributed'):
                l.set_justify(True)
        w, a = (q / K for q in l.get_size())
        k = 1
        if e.giro or envuelve:
            pass
        elif w > cabe and e.encoge:
            k = max(cabe / w, .1)
        elif num and w > cabe + .5:
            if isinstance(v, float) and e.nf == 'General':
                for p in range(9, 0, -1):
                    l.set_text(F.general(float('%.*g' % (p, v))), -1)
                    w = l.get_size()[0] / K
                    if w <= cabe + .5:
                        break
            if w > cabe + .5 and e.nf == 'General' and isinstance(v, (int, float)):
                for p in range(5, -1, -1):
                    l.set_text(re.sub(r'(\.\d*?)0+E', r'\1E', '%.*E' % (p, v)).replace('.E', 'E'), -1)
                    w = l.get_size()[0] / K
                    if w <= cabe + .5:
                        break
            if w > cabe + .5 and w * .85 <= cabe:           # por poco no cabe: mejor un poco más chico que ####
                k = cabe / w
            elif w > cabe + .5:
                l.set_text('#', -1)
                n = max(int(cabe / (l.get_size()[0] / K)), 1)
                l.set_text('#' * n, -1)
                w = l.get_size()[0] / K
        return l, w, a, al, k, num

    def pagina(s, trozo, i, j, num):
        """Dibuja la página (i, j) de un trozo."""
        lz = s.w.lz
        lz.pagina(s.pw, s.ph)
        x0, x1 = trozo.xs[i]
        y0, y1 = trozo.ys[j]
        k = s.escala
        tc = (s.C.pos(s.tc[0]), s.C.pos(s.tc[1] + 1)) if s.tc and x0 >= s.C.pos(s.tc[1] + 1) - .01 else (0, 0)
        tf = (s.F.pos(s.tf[0]), s.F.pos(s.tf[1] + 1)) if s.tf and y0 >= s.F.pos(s.tf[1] + 1) - .01 else (0, 0)
        if (tc[1] - tc[0]) * k > s.util_w * .75:
            tc = (0, 0)
        if (tf[1] - tf[0]) * k > s.util_h * .75:
            tf = (0, 0)
        an, al = s.rot[0] + tc[1] - tc[0] + x1 - x0, s.rot[1] + tf[1] - tf[0] + y1 - y0
        o = s.h.print_options
        ox = s.izq + (max(s.util_w - an * k, 0) / 2 if o.horizontalCentered else 0)
        oy = s.arr + (max(s.util_h - al * k, 0) / 2 if o.verticalCentered else 0)
        lz.guardar()
        lz.mover(ox, oy, k)
        s.enlaces = []
        px, py = s.rot[0], s.rot[1]
        for (a, b), y in ((tf, py), ((y0, y1), py + tf[1] - tf[0])):
            for (c, d), x in ((tc, px), ((x0, x1), px + tc[1] - tc[0])):
                if b > a and d > c:
                    s._zona(c, d, a, b, x, y)
        if s.rotulos:
            s._rotulos([(tc, px), ((x0, x1), px + tc[1] - tc[0])], [(tf, py), ((y0, y1), py + tf[1] - tf[0])])
        lz.soltar()
        for x, y, w, a, uri in s.enlaces:
            lz.enlace(ox + x * k, oy + y * k, w * k, a * k, uri)
        s._encabezados(num)

    def _tramo(s, eje, a, b):
        """Las filas o columnas que se ven entre dos posiciones."""
        i = max(bisect.bisect_right(eje.ini, a + .01), 1)
        if i > len(eje.ini) - 1 and eje.base:
            i = max(i, int((a - eje.ini[-1] + .01) / eje.base) + len(eje.ini))
        r = []
        while eje.pos(i) < b - .01:
            if eje.tam(i) > 0:
                r.append(i)
            i += 1
        return r

    def _zona(s, x0, x1, y0, y1, ex, ey):
        """Las celdas de x0 a x1 y de y0 a y1, con su esquina en (ex, ey)."""
        lz, C, Fi = s.w.lz, s.C, s.F
        cs, fs = s._tramo(C, x0, x1), s._tramo(Fi, y0, y1)
        lz.guardar()
        lz.mover(ex - x0, ey - y0)
        lz.recortar(x0 - 1.2, y0 - 1.2, x1 - x0 + 2.4, y1 - y0 + 2.4)          # lugar para el grueso de los bordes
        textos, bordes, unidas, tapadas = [], [], set(), set()
        nada = s.w.nada
        for f in fs:
            y, a = Fi.pos(f), Fi.tam(f)
            hay = False
            for c in cs:
                x = s.llenas.get((f, c))
                u = s.unidas.get((f, c))
                if x is None and not u and not s.condicional:
                    continue
                e = s.estilo(x, f, c) if x is not None or s.condicional else nada
                if u:
                    if e.con_lados:
                        bordes.append((f, c, e, u))
                    if u[:2] in unidas:
                        continue
                    unidas.add(u[:2])
                    x = s.llenas.get(u[:2])
                    if x is None:
                        continue
                    e = s.estilo(x, *u[:2])
                    r = (C.pos(u[1]), Fi.pos(u[0]), C.pos(u[3] + 1) - C.pos(u[1]), Fi.pos(u[2] + 1) - Fi.pos(u[0]))
                else:
                    r = (C.pos(c), y, C.tam(c), a)
                    if e.con_lados:
                        bordes.append((f, c, e, None))
                if e.fondo:
                    lz.rect(max(r[0], x0), max(r[1], y0), min(r[0] + r[2], x1) - max(r[0], x0), min(r[1] + r[3], y1) - max(r[1], y0), e.fondo)
                if x is not None and x.value is not None:
                    textos.append((f if not u else u[0], c if not u else u[1], x, e, r, u))
                    hay = True
            # textos largos que vienen de la página de al lado
            for paso, orilla in ((-1, cs[0] if cs else 1), (1, cs[-1] if cs else 1)):
                if s._llena(f, orilla):
                    continue
                c = orilla + paso
                while 1 <= c <= s.nc and abs(c - orilla) < 40 and not s._llena(f, c):
                    c += paso
                x = s.llenas.get((f, c))
                if 1 <= c <= s.nc and x is not None and isinstance(x.value, str) and (f, c) not in s.unidas:
                    textos.append((f, c, x, s.estilo(x, f, c), (C.pos(c), y, C.tam(c), a), None))
        if s.rejilla:
            s._raya_rejilla(cs, fs, x0, x1, y0, y1)
        for f, c, x, e, r, u in textos:
            s._texto(f, c, x, e, r, u, x0, x1, y0, y1, ex, ey)
        for f, c, e, u in bordes:
            s._bordes(f, c, e, u)
        lz.soltar()
        lz.soltar()
        objetos = [q for q in s.objetos if q[1][0] < x1 and q[1][0] + q[1][2] > x0 and q[1][1] < y1 and q[1][1] + q[1][3] > y0]
        if objetos:
            lz.guardar()
            lz.mover(ex - x0, ey - y0)
            lz.recortar(x0, y0, x1 - x0, y1 - y0)
            for o, r in objetos:
                s.w.objeto(s, o, r)
            lz.soltar()
            lz.soltar()

    def _raya_rejilla(s, cs, fs, x0, x1, y0, y1):
        lz, C, Fi = s.w.lz, s.C, s.F
        for i, f in enumerate(fs):
            y = Fi.pos(f)
            junta = [c for c in cs if not (s.unidas.get((f, c)) and s.unidas[f, c][0] < f)]
            for a, b in _seguidas(junta, C):
                lz.raya(a, y, b, y, .25, 'A0A0A0')
        for c in cs:
            x = C.pos(c)
            junta = [f for f in fs if not (s.unidas.get((f, c)) and s.unidas[f, c][1] < c)]
            for a, b in _seguidas(junta, Fi):
                lz.raya(x, a, x, b, .25, 'A0A0A0')
        lz.raya(x0, y1, x1, y1, .25, 'A0A0A0')
        lz.raya(x1, y0, x1, y1, .25, 'A0A0A0')

    def _texto(s, f, c, x, e, r, u, x0, x1, y0, y1, ex, ey):
        lz = s.w.lz
        rx, ry, rw, rh = r
        d = s._letrero(x, f, c, e, rw)
        if d is None:
            return
        l, w, a, al, k, num = d
        if x.hyperlink is not None and x.hyperlink.target:
            ax, ay = max(rx, x0), max(ry, y0)
            if min(rx + rw, x1) > ax and min(ry + rh, y1) > ay:
                uri = x.hyperlink.target
                if re.match(r'(https?|mailto|ftp|file):', uri, re.I):
                    s.enlaces.append((ex + ax - x0, ey + ay - y0, min(rx + rw, x1) - ax, min(ry + rh, y1) - ay, uri))
        cx, cw = rx, rw
        if e.giro and e.giro != 255:
            g = e.giro if e.giro <= 90 else 90 - e.giro
            q = math.radians(abs(g))
            bw, bh = w * math.cos(q) + a * math.sin(q), w * math.sin(q) + a * math.cos(q)
            ox = {'center': rw / 2, 'right': rw - bw / 2 - MARGEN}.get(al, bw / 2 + MARGEN + e.sangria)
            oy = {'top': bh / 2 + 1, 'center': rh / 2}.get(e.v, rh - bh / 2 - 1)
            lz.recortar(max(rx, x0), max(ry, y0), min(rx + rw, x1) - max(rx, x0), min(ry + rh, y1) - max(ry, y0))
            lz.mover(rx + ox, ry + oy, 1, -g)
            lz.texto(l, -w / 2, -a / 2, e.color)
            lz.soltar()
            return
        w, a = w * k, a * k
        tx = {'center': rx + (rw - w) / 2 + e.sangria / 2, 'right': rx + rw - w - MARGEN - e.sangria}.get(al, rx + MARGEN + e.sangria)
        if l.get_width() > 0:                    # ya va acomodado dentro de su ancho
            tx = rx + MARGEN + (e.sangria if al != 'right' else 0)
        elif e.h == 'centerContinuous' and not u:
            q, ancho = c + 1, rw
            while q <= s.nc and not s._llena(f, q) and (f, q) in s.llenas and s.estilo(s.llenas[f, q], f, q).h == 'centerContinuous':
                ancho += s.C.tam(q)
                q += 1
            tx, cw = rx + (ancho - w) / 2, ancho
        elif w > rw - 2 * MARGEN - e.sangria and not u and not num and k == 1:
            if al in ('left', 'center'):
                q = c + 1
                while cx + cw < tx + w and q <= 16384 and not s._llena(f, q) and (f, q) not in s.unidas:
                    cw += s.C.tam(q)
                    q += 1
            if al in ('right', 'center'):
                q = c - 1
                while cx > tx and q >= 1 and not s._llena(f, q) and (f, q) not in s.unidas:
                    cx, cw = cx - s.C.tam(q), cw + s.C.tam(q)
                    q -= 1
        ty = {'top': ry + 1, 'justify': ry + 1, 'distributed': ry + 1, 'center': ry + (rh - a) / 2}.get(e.v, ry + rh - a - .5)
        if a > rh:                      # no cabe a lo alto: se ve desde arriba, salvo que esté pegado abajo
            ty = ry + rh - a if e.v == 'bottom' and '\n' not in l.get_text() and l.get_line_count() == 1 else ry
        if cx + cw <= x0 or cx >= x1:
            return
        fuera = tx < cx or tx + w > cx + cw or ty < ry or ty + a > ry + rh or tx < x0 or tx + w > x1 or ty + a > y1 or ty < y0
        if fuera:
            qx, qy = max(cx, x0), max(ry, y0)
            lz.recortar(qx, qy, min(cx + cw, x1) - qx, min(ry + rh, y1) - qy)
        if k != 1:
            lz.guardar()
            lz.mover(tx, ty, k)
            lz.texto(l, 0, 0, e.color)
            lz.soltar()
        else:
            lz.texto(l, tx, ty, _color_numero(e.nf, s.l.valor(s.h, f, c)[0]) or e.color if num and '[' in e.nf else e.color)
        if fuera:
            lz.soltar()

    def _bordes(s, f, c, e, u):
        lz = s.w.lz
        x, y, w, a = s.C.pos(c), s.F.pos(f), s.C.tam(c), s.F.tam(f)
        dentro = (u and c > u[1], u and f > u[0], u and c < u[3], u and f < u[2])
        for b, no, (ax, ay, bx, by) in zip(e.lados, dentro, ((x, y, x, y + a), (x, y, x + w, y), (x + w, y, x + w, y + a), (x, y + a, x + w, y + a))):
            if not b or no:
                continue
            g = GRUESO.get(b[0], .5)
            if b[0] == 'double':
                for q in (-.75, .75):
                    dx, dy = (q, 0) if ax == bx else (0, q)
                    lz.raya(ax + dx, ay + dy, bx + dx, by + dy, g, b[1])
            else:
                lz.raya(ax, ay, bx, by, g, b[1], RAYA.get(b[0]))
        if e.diagonal:
            (est, col), baja, sube = e.diagonal
            if u:
                x, y, w, a = s.C.pos(u[1]), s.F.pos(u[0]), s.C.pos(u[3] + 1) - s.C.pos(u[1]), s.F.pos(u[2] + 1) - s.F.pos(u[0])
            if baja:
                lz.raya(x, y, x + w, y + a, GRUESO.get(est, .5), col, RAYA.get(est))
            if sube:
                lz.raya(x, y + a, x + w, y, GRUESO.get(est, .5), col, RAYA.get(est))

    def _rotulos(s, xs, ys):
        """Las letras de las columnas y los números de las filas, si la hoja pide imprimirlos."""
        lz = s.w.lz

        def cuadro(t, x, y, w, a):
            lz.figura(x, y, w, a, 'rect', 'F0F0F0', 'A0A0A0', .25)
            l = s.w.rotulo(t)
            q, b = (v / K for v in l.get_size())
            lz.texto(l, x + (w - q) / 2, y + (a - b) / 2, '505050')
        for (a, b), x in xs:
            for c in s._tramo(s.C, a, b) if b > a else ():
                q0, q1 = max(s.C.pos(c), a), min(s.C.pos(c + 1), b)
                cuadro(letra_col(c), x + q0 - a, 0, q1 - q0, s.rot[1])
        for (a, b), y in ys:
            for f in s._tramo(s.F, a, b) if b > a else ():
                q0, q1 = max(s.F.pos(f), a), min(s.F.pos(f + 1), b)
                cuadro(str(f), 0, y + q0 - a, s.rot[0], q1 - q0)

    def _encabezados(s, num):
        h, n = s.h, num
        if s.primera is None:
            s.primera = num
        g = h.HeaderFooter
        cual = 'firstHeader firstFooter' if g.differentFirst and num == s.primera else 'evenHeader evenFooter' if g.differentOddEven and n % 2 == 0 else 'oddHeader oddFooter'
        for k, nombre in enumerate(cual.split()):
            p = getattr(g, nombre)
            for al, parte in (('left', p.left), ('center', p.center), ('right', p.right)):
                if not parte.text:
                    continue
                l = s.w.letrero(parte, s, n)
                l.set_width(int((s.pw - s.izq - s.der) * K))
                l.set_alignment({'center': Pango.Alignment.CENTER, 'right': Pango.Alignment.RIGHT}.get(al, Pango.Alignment.LEFT))
                a = l.get_size()[1] / K
                s.w.lz.texto(l, s.izq, s.sobre if not k else s.ph - s.bajo - a, parte.color or '000000')

    primera = None


def _seguidas(indices, eje):
    """[(desde, hasta)] en posiciones de los índices seguidos."""
    r = []
    for i in indices:
        a, b = eje.pos(i), eje.pos(i + 1)
        if r and abs(r[-1][1] - a) < .01:
            r[-1][1] = b
        else:
            r.append([a, b])
    return r


def _medida(t):
    """'210mm' o '8.5in' en puntos."""
    m = re.fullmatch(r'\s*([\d.]+)\s*(mm|cm|in|pt|pc|pi)\s*', t) if isinstance(t, str) else None
    return float(m[1]) * {'mm': 72 / 25.4, 'cm': 72 / 2.54, 'in': 72, 'pt': 1}.get(m[2], 12) if m else None


class Vista:
    """Lo que `graficas.dibujar` le pide a la rejilla, para dibujar en papel."""
    papel = True

    def __init__(s, l, h, letras, ctx):
        s.l, s.h, s.letras, s.ctx = l, h, letras, ctx

    def create_pango_layout(s, t):
        return s.letras.create_pango_layout(t)

    def get_pango_context(s):
        return s.ctx


# ----- libro -----
class Impresion:
    """Un libro entero camino al PDF."""
    def __init__(s, libro, lz, nombre, carpeta):
        s.l, s.lz, s.nombre, s.carpeta = libro, lz, nombre, carpeta
        s.familias = {f.get_name().lower(): f.get_name() for f in lz.ctx.get_font_map().list_families()}
        s.letras = Letras(lz, None, s.familias)
        q = libro.w._named_styles['Normal'].font
        s.normal, s.tam = q.name or 'Calibri', q.sz or 11
        l = lz.composicion('0000000000')            # los anchos de columna se miden en dígitos de la letra normal
        l.set_font_description(s.letras.fuente({'fuente': s.normal, 'sz': s.tam})[0])
        s.digito = max(round(.507 * s.tam / PX if s.normal == 'Calibri' else l.get_size()[0] / K / 10 / PX), 4)
        s.datos, s.nodos, s._rotulo = {}, {}, None
        s.ahora = dt.datetime.now()
        d = Pango.FontDescription()
        d.set_family(s.letras.familia(s.normal))
        d.set_size(int(9 * K))
        s.ctx_graf = lz.ctx.get_font_map().create_context()
        s.ctx_graf.set_font_description(d)

    def vacia(s, h):
        """Una celda sin nada, para el formato de las que no existen."""
        from openpyxl.cell.cell import Cell
        return Cell(h, row=1, column=1)

    def pasos(s):
        """Mide, reparte y dibuja. Entrega (hechas, total o None)."""
        planas = []
        for h in s.l.w._sheets:
            if h.sheet_state != 'visible':
                continue
            if not isinstance(h, Worksheet):
                if h._charts:
                    planas.append((h, 1))
                continue
            p = Plana(s, h)
            for _ in p.medir():
                yield 0, None
            n = p.repartir()
            yield 0, None
            if n:
                p.contenido = None          # solo servía para repartir
                planas.append((p, n))
        s.total = sum(n for _, n in planas)
        s.nada = Estilo(s, s.vacia(s.l.w.worksheets[0]))
        if not planas:                      # un PDF necesita al menos una página
            p = Plana(s, s.l.w.worksheets[0])
            s.lz.pagina(p.pw, p.ph)
            yield 1, 1
            return
        hechas = num = 0
        for p, _ in planas:
            if not isinstance(p, Plana):
                num, hechas = num + 1, hechas + 1
                s._sola(p)
                s._entrada(planas, p.title)
                yield hechas, s.total
                continue
            q = p.h.page_setup
            if q.useFirstPageNumber and q.firstPageNumber is not None:
                num = int(q.firstPageNumber) - 1
            primera = True
            for t in p.trozos:
                for i, j in t.hechas:
                    num, hechas = num + 1, hechas + 1
                    p.pagina(t, i, j, num)
                    if primera:
                        s._entrada(planas, p.h.title)
                    primera = False
                    yield hechas, s.total
            p.trozos = ()

    def _entrada(s, planas, titulo):
        if len(planas) > 1:
            s.lz.indice(titulo, 0)

    def rotulo(s, t):
        if s._rotulo is None:
            s._rotulo = s.lz.composicion('')
            s._rotulo.set_font_description(s.letras.fuente({'fuente': s.normal, 'sz': 8})[0])
        s._rotulo.set_text(t, -1)
        return s._rotulo

    def letrero(s, parte, plana, num):
        """El texto de una parte del encabezado, con sus códigos ya cambiados."""
        t = re.sub(r'&\[(\w+)\]', lambda m: '&' + {'Tab': 'A', 'Pages': 'N', 'Date': 'D', 'Path': 'Z', 'Page': 'P', 'Time': 'T', 'File': 'F', 'Picture': 'G'}.get(m[1], ''), parte.text)
        e = {'fuente': s.normal, 'sz': parte.size or 10, 'b': False, 'i': False, 'u': False, 'tacha': False, 'vert': None}
        if parte.font:
            _letra(e, parte.font)
        valor = {'A': plana.h.title, 'N': str(s.total), 'D': s.ahora.strftime('%d/%m/%Y'), 'T': s.ahora.strftime('%H:%M'), 'F': s.nombre, 'Z': s.carpeta, 'G': '', '&': '&'}
        trozos = []
        for m in re.finditer(r'&P([+-]\d+)?|&"([^"]*)"|&K([0-9A-Fa-f]{6}|\d\d[+-]\d{3})|&(\d{1,3}) ?|&(.)|([^&]+)|&$', t, re.S):
            if m[6] is not None:
                trozos.append((m[6], dict(e)))
            elif m[0][:2] == '&P':
                trozos.append((str(num + int(m[1] or 0)), dict(e)))
            elif m[2] is not None:
                _letra(e, m[2])
            elif m[4]:
                e['sz'] = int(m[4]) or 10
            elif m[5] in valor:
                trozos.append((valor[m[5]], dict(e)))
            elif m[5] in tuple('BIUES'):
                k = {'B': 'b', 'I': 'i', 'U': 'u', 'E': 'u', 'S': 'tacha'}[m[5]]
                e[k] = not e[k]
            elif m[5] in ('X', 'Y'):
                k = 'superscript' if m[5] == 'X' else 'subscript'
                e['vert'] = None if e['vert'] == k else k
        l = s.lz.composicion(''.join(x for x, _ in trozos).replace('_x000D_', '').replace('\r', ''))
        at, i = Pango.AttrList(), 0

        def pon(a, f):
            a.start_index, a.end_index = i, f
            at.insert(a)
        for x, q in trozos:
            f = i + len(x.replace('_x000D_', '').replace('\r', '').encode())
            pon(Pango.attr_font_desc_new(s.letras.fuente(q, .65 if q['vert'] else 1)[0]), f)
            if q['u']:
                pon(Pango.attr_underline_new(Pango.Underline.SINGLE), f)
            if q['tacha']:
                pon(Pango.attr_strikethrough_new(True), f)
            if q['vert']:
                pon(Pango.attr_rise_new(int(q['sz'] * (.34 if q['vert'] == 'superscript' else -.12) * K)), f)
            i = f
        l.set_attributes(at)
        return l

    # imágenes y gráficas
    def objeto(s, plana, o, r):
        x, y, w, a = r
        if o in plana.h._charts:
            return s._grafica(plana.h, o, x, y, w, a)
        if id(o) not in s.datos:
            try:
                s.datos[id(o)] = o._data()
            except Exception:
                s.datos[id(o)] = None
        d = s.datos[id(o)]
        f = s.lz.foto(d) if d else None
        if f:
            s.lz.imagen(f, x, y, w, a)

    def _grafica(s, h, g, x, y, w, a):
        if type(g).__name__ == 'ScatterChart' and len(getattr(g, '_charts', [g])) == 1 and s._dispersion(h, g, x, y, w, a):
            return
        if id(g) not in s.nodos:
            s.nodos[id(g)] = s._nodo(h, g, w, a)
        s.lz.nodo(s.nodos[id(g)], x, y)

    def _dispersion(s, h, g, x, y, w, a):
        """Gráfica de puntos (x, y), con sus líneas si las lleva. Devuelve False si no tiene datos."""
        lz, series = s.lz, []

        def numeros(r):
            f = getattr(r.numRef or r.strRef, 'f', None) if r is not None else None
            l = [s.l.valor(*q)[0] for q in graficas._celdas(s.l, h, f)] if f else []
            return [v if isinstance(v, (int, float)) and not isinstance(v, bool) else None for v in l]
        for i, q in enumerate(g.series):
            ys, xs = numeros(q.yVal), numeros(q.xVal)
            if not any(v is not None for v in xs):
                xs = list(range(1, len(ys) + 1))
            t = q.tx
            nombre = ' '.join(s.l.texto(*c) for c in graficas._celdas(s.l, h, t.strRef.f)) if t is not None and t.strRef is not None else t.v if t is not None and t.v else 'Serie %d' % (i + 1)
            linea = q.graphicalProperties.line if q.graphicalProperties is not None else None
            color = getattr(getattr(linea, 'solidFill', None), 'srgbClr', None)
            simbolo = q.marker.symbol if q.marker is not None else None
            series.append((nombre, [(u, v) for u, v in zip(xs, ys) if u is not None and v is not None], (color.val if color is not None else None) or graficas.CLARO[i % 8],
                           not (linea is not None and linea.noFill) and g.scatterStyle != 'marker', simbolo != 'none'))
        puntos = [q for z in series for q in z[1]]
        if not puntos or w < 60 or a < 50:
            return False

        def letra(t, px, py, al=0, sz=9, b=False, c='595959', giro=0):
            l = lz.composicion(t)
            l.set_font_description(s.letras.fuente({'fuente': s.normal, 'sz': sz, 'b': b})[0])
            q, r = (v / K for v in l.get_size())
            if giro:
                lz.guardar()
                lz.mover(px, py, 1, giro)
                lz.texto(l, -q / 2, 0, c)
                lz.soltar()
            else:
                lz.texto(l, px - q * al, py, c)
            return q, r

        def rotulo(o):
            try:
                return ''.join(r.t for p in o.tx.rich.p for r in p.r or ())
            except (AttributeError, TypeError):
                return ''
        lz.recortar(x, y, w, a)
        lz.figura(x, y, w, a, 'rect', 'FFFFFF', 'D9D9D9', .5)
        x0, y0, x1, y1 = x + 10, y + 8, x + w - 14, y + a - 10
        if rotulo(g.title):
            y0 += letra(rotulo(g.title), x + w / 2, y0, .5, 11, True, '191919')[1] + 6
        if g.legend is not None and len(series) > 1:
            px = x0
            for n, _, c, _, _ in series:
                lz.figura(px, y0 + 3, 6, 6, 'ellipse', c)
                px += letra(n, px + 9, y0)[0] + 22
            y0 += 16
        if rotulo(g.x_axis.title):
            y1 -= 13
            letra(rotulo(g.x_axis.title), (x0 + x1) / 2, y1, .5)
        if rotulo(g.y_axis.title):
            letra(rotulo(g.y_axis.title), x0, (y0 + y1) / 2, giro=-90)
            x0 += 14
        marcas = []
        for k, e, cuantas in ((0, g.x_axis, w / 60), (1, g.y_axis, a / 34)):
            v = [q[k] for q in puntos]
            lo, hi = min(v), max(v)
            lo = 0 if 0 < lo < hi * .6 else lo
            z = e.scaling
            lo, hi = (lo if z is None or z.min is None else z.min), (hi if z is None or z.max is None else z.max)
            marcas.append(graficas._marcas(lo, max(hi, lo), max(int(cuantas), 2)))
        mx, my = marcas
        tx, ty = ([graficas._corto(v, '', max(abs(m[0]), abs(m[-1]))) for v in m] for m in marcas)
        l = lz.composicion(max(ty, key=len))
        l.set_font_description(s.letras.fuente({'fuente': s.normal, 'sz': 9})[0])
        x0, y1 = x0 + l.get_size()[0] / K + 6, y1 - 14
        X = lambda v: x0 + (v - mx[0]) / (mx[-1] - mx[0]) * (x1 - x0)
        Y = lambda v: y1 - (v - my[0]) / (my[-1] - my[0]) * (y1 - y0)
        for v, t in zip(my, ty):
            lz.raya(x0, Y(v), x1, Y(v), .5, 'D9D9D9')
            letra(t, x0 - 5, Y(v) - 6, 1)
        for v, t in zip(mx, tx):
            lz.raya(X(v), y0, X(v), y1, .5, 'E8E8E8')
            letra(t, X(v), y1 + 3, .5)
        lz.recortar(x0 - 4, y0 - 4, x1 - x0 + 8, y1 - y0 + 8)
        for _, ps, c, une, marca in series:
            for p, q in zip(ps, ps[1:]) if une else ():
                lz.raya(X(p[0]), Y(p[1]), X(q[0]), Y(q[1]), 1.5, c)
            for p, q in ps if marca or not une else ():
                lz.figura(X(p) - 2.5, Y(q) - 2.5, 5, 5, 'ellipse', c)
        lz.soltar()
        lz.soltar()
        return True

    def _nodo(s, h, g, w, a):
        """El dibujo de una gráfica. Las sencillas, como en pantalla; las demás, con el dibujante de las presentaciones."""
        letras = Hoja_letras(s.lz)
        try:
            simple = graficas.datos(s.l, h, g)
        except Exception:
            simple = None
        if simple:
            sn = Gtk.Snapshot.new()
            graficas.dibujar(Vista(s.l, h, letras, s.ctx_graf), sn, g, (0, 0, w, a), False)
            return sn.to_node()
        try:
            e = etree.fromstring(etree.tostring(g._write()) if not isinstance(g._write(), (bytes, str)) else g._write())
            s._llenar(h, e)
            from docx.oxml import parse_xml
            n = graficas_dia._nodo(parse_xml(etree.tostring(e)), TemaLibro(s.l), letras, s.familias, w, a)
        except Exception:
            n = None
        if n is None:
            sn = Gtk.Snapshot.new()
            graficas.dibujar(Vista(s.l, h, letras, s.ctx_graf), sn, g, (0, 0, w, a), False)
            return sn.to_node()
        return n

    def _llenar(s, h, e):
        """Pone en la gráfica los valores que tienen ahora las celdas."""
        c = '{http://schemas.openxmlformats.org/drawingml/2006/chart}'
        for ref in [*e.iter(c + 'numRef'), *e.iter(c + 'strRef')]:
            num = ref.tag == c + 'numRef'
            f = ref.find(c + 'f')
            cs = graficas._celdas(s.l, h, f.text) if f is not None else []
            if not cs:
                continue
            if num and ref.getparent().tag == c + 'cat' and any(isinstance(s.l.valor(*q)[0], str) for q in cs):
                num, ref.tag = False, c + 'strRef'
            for v in ref.findall(c + ('numCache' if num else 'strCache')):
                ref.remove(v)
            m = etree.SubElement(ref, c + ('numCache' if num else 'strCache'))
            if num:
                x = cs[0][0]._cells.get(cs[0][1:])
                etree.SubElement(m, c + 'formatCode').text = x.number_format if x is not None else 'General'
            etree.SubElement(m, c + 'ptCount').set('val', str(len(cs)))
            for i, q in enumerate(cs):
                v = s.l.valor(*q)[0] if num else s.l.texto(*q)
                if num and isinstance(v, (dt.date, dt.time, dt.timedelta)):
                    from openpyxl.utils.datetime import to_excel
                    v = to_excel(v)
                if v is None or v == '' or num and (isinstance(v, (str, bool))):
                    continue
                p = etree.SubElement(m, c + 'pt')
                p.set('idx', str(i))
                etree.SubElement(p, c + 'v').text = str(v)

    def _sola(s, h):
        """Una hoja que es solo una gráfica."""
        s.lz.pagina(792, 612)
        s._grafica(s.l.w.worksheets[0], h._charts[0], 36, 36, 720, 540)


def _letra(e, t):
    """'Arial,Bold Italic' de un encabezado."""
    n, _, forma = t.partition(',')
    if n and n != '-':
        e['fuente'] = n
    forma = forma.lower()
    e['b'], e['i'] = 'bold' in forma or 'negrita' in forma, 'italic' in forma or 'cursiva' in forma or 'oblique' in forma


class TemaLibro(TemaWord):
    """Los colores del tema del libro, para las gráficas."""
    def __init__(s, l):
        from openpyxl.styles.colors import Color
        n = 'lt1 dk1 lt2 dk2 accent1 accent2 accent3 accent4 accent5 accent6 hlink folHlink'.split()
        c = {k: l.color(Color(theme=i)) for i, k in enumerate(n)}
        c.update(bg1=c['lt1'], tx1=c['dk1'], bg2=c['lt2'], tx2=c['dk2'])
        s.c, s.mapa, s.f = c, {}, {'major': 'Calibri', 'minor': 'Calibri'}
        from pdf_lectura import Formatos
        s.F = Formatos.__new__(Formatos)
        s.F.tema = c


def pasos(libro, ruta, mapa=None, archivo=None):
    """Escribe el PDF del libro por partes. Entrega (hechas, total o None)."""
    lz = pdf.Lienzo(ruta, mapa)
    bien = False
    try:
        lz.titulo(libro.w.properties.title)
        i = Impresion(libro, lz, os.path.basename(archivo or 'Libro'), (os.path.dirname(archivo) + '/') if archivo else '')
        yield 0, None
        yield from i.pasos()
        bien = True
    finally:
        lz.cerrar(bien)
