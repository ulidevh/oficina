"""Documentos a PDF: compone los párrafos con Pango, los reparte en hojas y los dibuja en vectores. No usa la ventana, el zoom ni el tema.
Todo se vuelve Piezas (renglones, filas de tabla, dibujos) con un alto fijo; una fila que no cabe se parte."""
import math
import re
import gi
gi.require_version('Gtk', '4.0')
from gi.repository import Gtk, Pango
import documento as D
import encabezado
import graficas_dia
import pdf
from comun import familia, rgba
from documento import qn, val
from docx.oxml import parse_xml
from pdf_lectura import RESALTE, TW, Lectura, Par, borde, numero, parrafos, si, signo

K = Pango.SCALE
SUBRAYA = {'double': Pango.Underline.DOUBLE, 'none': Pango.Underline.NONE}
RAYA_NOTA = 10          # alto de la rayita que separa las notas al pie
MIN = 1e-3


def oscuro(c):
    """Si sobre este fondo el texto automático va en blanco."""
    return c is not None and sum(int(c[-6:][i:i + 2], 16) * k for i, k in ((0, .3), (2, .59), (4, .11))) < 75


# ----- piezas -----
class Pieza:
    """Algo que va de una pieza en la hoja. `antes` se quita al empezar hoja; `pega` la une con la siguiente."""
    antes = h = despues = 0
    pega = False
    salto = None            # 'pagina' o 'columna': empieza ahí
    notas = ()
    tabla = None

    def partir(s, alto): return None
    def pinta(s, lz, x, y, hoja): pass
    def flotantes(s, x, y): return ()
    def destinos(s, y): return ()


class Renglon(Pieza):
    def __init__(s, p, i, x, base, h):
        s.p, s.i, s.x, s.base, s.h = p, i, x, base, h
        s.enlaces, s.dibujos, s.marcas, s.puntos, s.sueltos = [], [], [], [], []
        s.primero = s.ultimo = False
        s.sobre = s.bajo = 0            # lo que ocupan los bordes del párrafo
        s.une = False                   # el párrafo de arriba tiene el mismo fondo o borde

    def flotantes(s, x, y):
        return [(d, x, y) for d in s.sueltos]

    def destinos(s, y):
        return [(m, y) for m in s.marcas]

    def pinta(s, lz, x, y, hoja):
        p = s.p
        a, w = x + p.izq, p.ancho
        lados = p.lados
        m = max((b[3] for k, b in lados.items() if b and k in ('left', 'right')), default=0)
        sube = s.antes if s.une and s.antes_puesto else 0
        if p.sombra:
            lz.rect(a - m, y - sube, w + 2 * m, s.h + sube + (.3 if not s.ultimo else 0), p.sombra)
        for k, x0 in (('left', a - m), ('right', a + w + m)):
            if lados.get(k):
                lz.raya(x0, y - sube, x0, y + s.h, lados[k][1], lados[k][2], ESTILO.get(lados[k][0]))
        if lados.get('top') and s.primero and not s.une:
            raya(lz, a - m, y + lados['top'][1] / 2, a + w + m, None, lados['top'])
        if lados.get('bottom') and s.ultimo:
            raya(lz, a - m, y + s.h - lados['bottom'][1] / 2, a + w + m, None, lados['bottom'])
        base = y + s.base
        if p.l is not None:
            lz.renglon(p.l, s.i, x + s.x, base, p.tinta)
        for x0, x1, l, c in s.puntos:
            lz.texto(l, x + x1 - l.get_extents()[1].width / K, base - l.get_baseline() / K, c)
        for x0, d in s.dibujos:
            d.pinta(lz, x + x0, base - d.h, hoja)
        for x0, w, enl in s.enlaces:
            hoja.enlaces.append((x + x0, y + s.sobre, w, s.h - s.sobre - s.bajo, enl))

    antes_puesto = True


class Trazo(Pieza):
    """Un dibujo solo en su propio espacio."""
    def __init__(s, d, x):
        s.d, s.x, s.h, s.despues, s.pega = d, x, d.h, 6, True

    def pinta(s, lz, x, y, hoja):
        s.d.pinta(lz, x + s.x, y, hoja)


ESTILO = {'dotted': 'dotted', 'dashed': 'dashed', 'dashSmallGap': 'dashed', 'dotDash': 'dash-dot', 'dotDotDash': 'dash-dot-dot'}


def raya(lz, x0, y0, x1, y1, b):
    """Raya horizontal (y1 None) o vertical (x1 None) con el estilo de un borde."""
    estilo, g, c, _ = b
    xs, ys = (x0, x1 if x1 is not None else x0), (y0, y1 if y1 is not None else y0)
    if estilo in ('double', 'thinThickSmallGap', 'thickThinSmallGap', 'triple'):
        d = max(g, .75)
        for k in (-d, d):
            dx, dy = (0, k) if y1 is None else (k, 0)
            lz.raya(xs[0] + dx, ys[0] + dy, xs[1] + dx, ys[1] + dy, max(g / 2, .4), c)
        return
    lz.raya(xs[0], ys[0], xs[1], ys[1], g, c, ESTILO.get(estilo))


class Parrafo:
    """Un párrafo (o la parte que queda entre dos saltos) ya compuesto por Pango."""
    l = None

    def __init__(s, f, ancho):
        q = f['pt']
        s.izq = q['izq'] + min(q['pri'], 0)
        s.ancho = max(ancho - s.izq - q['der'], 12)
        s.sombra = f.get('sombra')
        s.lados = {k: b for k, b in f['lados'].items() if b}
        if not s.lados.get('bottom') and f.get('raya'):
            s.lados['bottom'] = ('single', .75, f['raya'] if f['raya'] != 'auto' else '000000', 1)
        s.tinta = '000000'


class Letras:
    """Hace los textos de Pango con el formato de Word."""
    def __init__(s, lz, F, familias):
        s.lz, s.F, s.familias = lz, F, familias
        s._med, s._desc = {}, {}

    def familia(s, n):
        n = n or 'Times New Roman'
        f = familia(n, s.familias)
        if f:
            return f
        con = re.search('roman|serif|georgia|garamond|book|palatino|cambria|caslon|baskerville|minion', n.lower()) and 'sans' not in n.lower()
        for x in (('Liberation Serif', 'Noto Serif', 'DejaVu Serif', 'Times') if con else ('Carlito', 'Liberation Sans', 'Noto Sans', 'DejaVu Sans', 'Helvetica')):
            if x.lower() in s.familias:
                return s.familias[x.lower()]
        return 'Serif' if con else 'Sans'

    def fuente(s, e, k=1):
        c = (e.get('fuente'), bool(e.get('b')), bool(e.get('i')), round(max(e.get('sz', 10), 1) * k, 2))
        if c not in s._desc:
            d = Pango.FontDescription()
            d.set_family(s.familia(c[0]))
            d.set_weight(Pango.Weight.BOLD if c[1] else Pango.Weight.NORMAL)
            d.set_style(Pango.Style.ITALIC if c[2] else Pango.Style.NORMAL)
            d.set_size(int(c[3] * K))
            m = s.lz.ctx.get_metrics(d, None)
            s._desc[c] = d
            a, b = m.get_ascent() / K, m.get_descent() / K
            s._med[c] = a, b, max(m.get_height() / K - a - b, 0)
        return s._desc[c], s._med[c]

    def atributos(s, l, trozos, claro):
        """trozos = [(inicio, fin, formato)] en bytes."""
        at = Pango.AttrList()

        def pon(a, i, f):
            a.start_index, a.end_index = i, f
            at.insert(a)
        for i, f, e in trozos:
            if i == f:
                continue
            chico = e.get('vert') in ('superscript', 'subscript')
            d = s.fuente(e, .62 if chico else 1)[0]
            pon(Pango.attr_font_desc_new(d), i, f)
            pon(Pango.attr_insert_hyphens_new(False), i, f)
            alza = e.get('n_position', 0) + (e.get('sz', 10) * (.34 if e['vert'] == 'superscript' else -.12) if chico else 0)
            if alza:
                pon(Pango.attr_rise_new(int(alza * K)), i, f)
            if e.get('u'):
                pon(Pango.attr_underline_new(SUBRAYA.get(e.get('forma_u'), Pango.Underline.SINGLE)), i, f)
            if e.get('strike'):
                pon(Pango.attr_strikethrough_new(True), i, f)
            if e.get('n_spacing'):
                pon(Pango.attr_letter_spacing_new(int(e['n_spacing'] * K)), i, f)
            if e.get('smallCaps'):
                pon(Pango.attr_variant_new(Pango.Variant.SMALL_CAPS), i, f)
            hl = e.get('hl')
            fondo = (RESALTE.get(hl) or 'F9F06B') if hl else e.get('fondo')
            c = e.get('color') or ('FFFFFF' if oscuro(fondo) or claro and not fondo else None)
            if c and len(c) >= 6:
                pon(Pango.attr_foreground_new(*(int(c[-6:][k:k + 2], 16) * 257 for k in (0, 2, 4))), i, f)
            if fondo:
                pon(Pango.attr_background_new(*(int(fondo[-6:][k:k + 2], 16) * 257 for k in (0, 2, 4))), i, f)
        return at, pon


# ----- componer -----
def agotar(g):
    """Corre un generador hasta el final y da lo que devuelve."""
    while True:
        try:
            next(g)
        except StopIteration as e:
            return e.value


def _contando(g, hojas):
    """Sus descansos avisan cuántas hojas van."""
    while True:
        try:
            next(g)
        except StopIteration as e:
            return e.value
        yield len(hojas)


class Componedor:
    """Convierte bloques en piezas de un ancho dado."""
    def __init__(s, lec, lz, familias):
        s.lec, s.F, s.lz, s.familias = lec, lec.F, lz, familias
        s.letras = Letras(lz, lec.F, familias)
        s.valores, s.usados = {}, {}            # campos de página: lo que valen y lo que se puso
        s.nums = {}                             # número de cada llamada a nota
        s.alto_max = 648

    # campos y notas
    def campo(s, c, dado):
        v = s.valores.get(c, dado or '1')
        s.usados[c] = v
        return v

    def numero_nota(s, k):
        if k not in s.nums:
            n = sum(q[0] == k[0] for q in s.nums) + 1
            s.nums[k] = str(n) if k[0] == 'footnote' else D.contar(n, 'lowerRoman')
        return s.nums[k]

    def piezas(s, bloques, ancho, fondo=None, tabla=None, flota=False):
        """Piezas de una columna, celda, nota o encabezado."""
        return agotar(s.componer(bloques, ancho, fondo, tabla, flota))

    def componer(s, bloques, ancho, fondo=None, tabla=None, flota=False):
        """Lo mismo por partes: descansa después de cada párrafo y cada fila."""
        r, antes = [], None
        for b in bloques:
            yield
            if isinstance(b, Par):
                f = s.F.parrafo(b.ppr, tabla)
                l = s.parrafo(b, f, ancho, fondo, flota)
                if not l:
                    continue
                if antes and antes[0].get('estilo') == f.get('estilo'):
                    if antes[0].get('contextualSpacing'):
                        antes[1][-1].despues = 0
                    if f.get('contextualSpacing'):
                        l[0].antes = 0
                if antes and isinstance(l[0], Renglon) and isinstance(antes[1][-1], Renglon):
                    p, q = antes[1][-1].p, l[0].p
                    if (p.sombra or p.lados) and (p.sombra, p.lados, p.izq, p.ancho) == (q.sombra, q.lados, q.izq, q.ancho):          # como uno solo
                        l[0].une = True
                        l[0].antes += antes[1][-1].despues
                        antes[1][-1].despues = 0
                        if p.lados.get('bottom') and p.lados.get('top'):
                            antes[1][-1].ultimo = False
                antes = f, l
            else:
                l = yield from Tabla(s, b, ancho).componer()
                antes = None
            r += l
        return r

    def parrafo(s, b, f, ancho, fondo, flota):
        """Piezas de un párrafo: sus dibujos aparte y sus renglones, cortado en los saltos de página o de columna."""
        partes, act, salto, r = [], [], 'pagina' if f.get('pageBreakBefore') else None, []
        for t in b.tramos:
            if t.tipo in ('salto', 'columna'):
                partes.append((salto, act))
                act, salto = [], 'pagina' if t.tipo == 'salto' else 'columna'
            else:
                act.append(t)
        corta = salto and partes and not any(t.tipo != 'marca' and (t.tipo != 't' or t.t.strip()) for t in act)
        if not corta:
            partes.append((salto, act))
        fin = salto if corta else None          # el salto cierra el párrafo: lo que sigue empieza hoja
        for i, (k, ts) in enumerate(partes):
            l = s._parte(b, f, ts, ancho, fondo, flota, i == 0)
            if i == 0 and len(partes) + bool(fin) > 1 and not any(t.tipo != 'marca' for t in ts):
                for x in l:                     # un renglón que solo lleva el salto no empuja nada
                    x.h, x.despues = min(x.h, .01), 0
            l[0].salto = k
            if i:
                l[0].antes = 0
            if i < len(partes) - 1:
                l[-1].despues = 0
            r += l
        if fin:
            v = Pieza()
            v.salto, v.hueco = fin, True
            r.append(v)
        return r

    def _parte(s, b, f, tramos, ancho, fondo, flota, primera):
        q = f['pt']
        p = Parrafo(f, ancho)
        fondo = p.sombra or fondo
        claro = oscuro(fondo)
        p.tinta = 'FFFFFF' if claro else '000000'
        letra = {k: v for k, v in f.items() if k in ('b', 'i', 'u', 'strike', 'sz', 'color', 'fuente', 'caps', 'smallCaps', 'vert', 'hl', 'fondo')}
        marca = {**letra, **s.F.corrida(_rpr_marca(b.ppr))}
        aparte, sueltos, trozos, texto, largo = [], [], [], [], 0
        enlaces, dibujos, notas, marcas = [], [], [], []

        def pon(t, e, enl=None):
            nonlocal largo
            t = re.sub('[\x00-\x08\x0b-\x1f\ufffe\uffff]', '', t)
            if e.get('caps'):
                t = t.upper()
            n = len(t.encode())
            if trozos and trozos[-1][2] is e:
                trozos[-1][1] += n
            else:
                trozos.append([largo, largo + n, e])
            if enl and n:
                if enlaces and enlaces[-1][2] == enl and enlaces[-1][1] == largo:
                    enlaces[-1][1] = largo + n
                else:
                    enlaces.append([largo, largo + n, enl])
            texto.append(t)
            largo += n
        nivel = s.F.E.nivel(f.get('num'), f.get('nivel', 0)) if b.lista and primera else None
        if nivel is not None:
            x = nivel.find(qn('w:rPr'))
            e = {**marca, 'u': False, **(s.F.corrida(D.xml(x)) if x is not None else {})}
            if x is not None and b.lista in '•◦▪➢✓❖→☐☑☒':
                e['fuente'] = marca.get('fuente')           # el signo ya no es de Wingdings
            suf = val(nivel.find(qn('w:suff')), d='tab')
            pon(b.lista + {'tab': '\t', 'space': ' '}.get(suf, ''), e)
        cache = {}
        for t in tramos:
            if t.tipo == 'marca':
                marcas.append((largo, t.dato))
                continue
            e = cache.get(t.rpr)
            if e is None:
                e = cache[t.rpr] = {**letra, **s.F.corrida(t.rpr)}
                if e.get('vert') == 'baseline':
                    e['vert'] = None
            if e.get('vanish'):
                continue
            if t.tipo == 't':
                x = t.t
                if any('\uf000' <= c <= '\uf0ff' for c in x):
                    x = ''.join(map(signo, x))
                elif (e.get('fuente') or '').lower().startswith('wingdings'):
                    x = ''.join(signo(chr(0xF000 + ord(c))) if c.strip() else c for c in x)
                pon(x, e, t.enl)
            elif t.tipo == 'campo':
                pon(s.campo(t.dato, t.t), e, t.enl)
            elif t.tipo == 'nota':
                if t.dato[1] in s.lec.notas[t.dato[0]]:
                    notas.append((largo, t.dato))
                    pon(s.numero_nota(t.dato), e if e.get('vert') else {**e, 'vert': 'superscript'}, ('destino', 'nota:%s:%s' % t.dato))
            elif t.tipo == 'dibujo':
                d = Lamina(s, t.dato, p.ancho, s.alto_max)
                if d.lugar and (flota or t.dato.ajuste == 'nada'):
                    sueltos.append((largo, d))
                elif d.lugar:
                    h = d.lugar[0]
                    x = {'center': (p.ancho - d.w) / 2, 'right': p.ancho - d.w}.get(h[2], min(max(h[1] or 0, 0), max(p.ancho - d.w, 0)) if h[0] in ('column', 'margin') else 0)
                    aparte.append(Trazo(d, p.izq + x))
                else:
                    dibujos.append((largo, d))
                    pon('\ufffc', e, t.enl)
        texto = ''.join(texto)
        # el texto de Pango
        l = p.l = Pango.Layout.new(s.lz.ctx)
        desc, (asc, des, aire) = s.letras.fuente(marca if not texto else letra)
        l.set_font_description(desc)
        l.set_width(int(p.ancho * K))
        l.set_wrap(Pango.WrapMode.WORD_CHAR)
        l.set_indent(int(round(q['pri'] * K)))
        jc = f.get('jc')
        if jc in ('both', 'distribute'):
            l.set_justify(True)
        l.set_alignment({'center': Pango.Alignment.CENTER, 'right': Pango.Alignment.RIGHT, 'end': Pango.Alignment.RIGHT}.get(jc, Pango.Alignment.LEFT))
        at, pon_at = s.letras.atributos(l, trozos, claro)
        for i, d in dibujos:
            r = Pango.Rectangle()
            r.x, r.y, r.width, r.height = 0, -int(d.h * K), int(d.w * K), int(d.h * K)
            pon_at(Pango.attr_shape_new(r, r), i, i + 3)
        paradas = s._tabuladores(f, p) if '\t' in texto else []
        if paradas:
            ta = Pango.TabArray.new(len(paradas), False)
            for i, (x, como, _) in enumerate(paradas):
                ta.set_tab(i, {'right': Pango.TabAlign.RIGHT, 'end': Pango.TabAlign.RIGHT, 'center': Pango.TabAlign.CENTER, 'decimal': Pango.TabAlign.DECIMAL}.get(como, Pango.TabAlign.LEFT), int(x * K))
            l.set_tabs(ta)
        l.set_text(texto, -1)
        l.set_attributes(at)
        r = s._renglones(p, f, l, texto.encode(), trozos, dibujos, enlaces, notas, marcas, sueltos, paradas, (asc, des, aire))
        n = len(r)
        r[0].primero, r[-1].ultimo = True, True
        r[0].antes, r[-1].despues = q['before'], q['after']
        for x, k in ((r[0], 'top'), (r[-1], 'bottom')):
            b_ = p.lados.get(k)
            if b_:
                m = b_[1] + b_[3]
                x.h += m
                if k == 'top':
                    x.base += m
                    x.sobre = m
                else:
                    x.bajo = m
        viuda = f.get('widowControl', True)
        for i, x in enumerate(r[:-1]):
            x.pega = bool(f.get('keepLines')) or viuda and (i == 0 or i == n - 2)
        r[-1].pega = bool(f.get('keepNext'))
        if aparte:
            aparte[0].antes, r[0].antes = r[0].antes, 0
        return aparte + r

    def _tabuladores(s, f, p):
        """[(posición, alineación, relleno)] desde la orilla del texto de Pango."""
        propias = {x: v for x, v in f['tabs'].items() if v[0] not in ('num', 'bar')}
        q = f['pt']
        if q['pri'] < 0:
            propias.setdefault(round(q['izq'], 1), ('left', None))         # la sangría francesa hace de tabulador
        r = [(min(x - p.izq, p.ancho), *v) for x, v in sorted(propias.items()) if x - p.izq > .5]
        x = (math.floor(max(propias, default=0) / s.F.tab + 1e-6) + 1) * s.F.tab
        while x - p.izq < p.ancho and len(r) < 80:
            if x - p.izq > .5:
                r.append((x - p.izq, 'left', None))
            x += s.F.tab
        return r

    def _renglones(s, p, f, l, datos, trozos, dibujos, enlaces, notas, marcas, sueltos, paradas, base_med):
        r, it, i = [], l.get_iter(), 0
        regla, valor = f.get('lineRule', 'auto'), f.get('line') or 240
        k = max(valor / 240, .06) if regla == 'auto' else 1
        it_t = 0
        while True:
            ren = it.get_line_readonly()
            log = it.get_line_extents()[1]
            a, z = ren.start_index, ren.start_index + ren.length
            asc = des = aire = 0
            normal = True
            while it_t < len(trozos) and trozos[it_t][1] <= a and it_t < len(trozos) - 1:
                it_t += 1
            j = it_t
            while j < len(trozos) and (trozos[j][0] < z or j == it_t):
                e = trozos[j][2]
                normal = normal and not e.get('vert')
                m = s.letras.fuente(e)[1]
                asc, des, aire = max(asc, m[0]), max(des, m[1]), max(aire, m[2])
                j += 1
            if not trozos:
                asc, des, aire = base_med
            mios = [(x, d) for x, d in dibujos if a <= x < z]
            alto_d = max((d.h for _, d in mios), default=0)
            if normal and not mios:             # letras de repuesto más altas que la pedida
                b = it.get_baseline() / K - log.y / K
                asc, des = max(asc, b), max(des, log.height / K - b)
            h = asc + des + aire
            if regla == 'exact':
                h = max(valor * TW, 1)
                base = h - des
            elif regla == 'atLeast':
                base = asc + max(valor * TW - h, 0)
                h = max(h, valor * TW)
            else:
                base = asc + h * (k - 1)
                h *= k
            if alto_d and alto_d > base:
                h += alto_d - base
                base = alto_d
            x0 = p.izq + log.x / K
            q = Renglon(p, i, x0, base, h)
            en = lambda b: ren.index_to_x(min(b, z), False) / K
            q.dibujos = [(x0 + en(x), d) for x, d in mios]
            for a_, z_, enl in enlaces:
                if a_ < z and z_ > a:
                    xa, xz = sorted((en(max(a_, a)), en(min(z_, z))))
                    q.enlaces.append((x0 + xa, xz - xa, enl))
            ultimo = it.at_last_line()
            toca = lambda x: a <= x < z or ultimo and x >= z
            q.notas = [n for x, n in notas if toca(x)]
            q.marcas = [n for x, n in marcas if toca(x)]
            q.sueltos = [d for x, d in sueltos if toca(x)]
            if any(t[2] for t in paradas):
                s._relleno(q, datos, a, z, x0, en, paradas, log, p, trozos)
            r.append(q)
            i += 1
            if not it.next_line():
                return r

    def _relleno(s, q, datos, a, z, x0, en, paradas, log, p, trozos):
        """Los puntos (o la raya) que llenan un tabulador."""
        x = datos.find(b'\t', a, z)
        while x >= 0:
            xa, xz = en(x), en(x + 1)
            t = next((t for t in paradas if t[0] > xa + log.x / K + .5), None)
            c = {'dot': '.', 'middleDot': '·', 'hyphen': '-', 'underscore': '_', 'heavy': '_'}.get(t[2]) if t else None
            if c and xz - xa > 4:
                e = next((e for i, f, e in trozos if i <= x < f), {})
                l = s.lz.composicion(c)
                l.set_font_description(s.letras.fuente(e)[0])
                w = l.get_extents()[1].width / K
                n = int((xz - xa - 3) / max(w, .5))
                if n > 0:
                    l.set_text(c * n, -1)
                    q.puntos.append((x0 + xa, x0 + xz - 1, l, e.get('color') or p.tinta))
            x = datos.find(b'\t', x + 1, z)


def _rpr_marca(ppr):
    """rPr de la marca de párrafo: da el tamaño a los párrafos vacíos y a las viñetas."""
    x = D.elem(ppr, 'p').find(qn('w:rPr')) if 'rPr' in ppr else None
    return D.xml(x) if x is not None else ''


class Lamina:
    """Un dibujo con su tamaño final: el de Word o, si no cabe en la hoja, reducido."""
    def __init__(s, c, d, ancho, alto):
        s.c, s.d, s.lugar = c, d, d.lugar
        s.k = 1 if d.lugar and d.ajuste == 'nada' else min(1, ancho / max(d.w, .1), alto / max(d.h, .1))
        s.w, s.h = d.w * s.k, d.h * s.k
        if d.figuras and d.figuras[0][0] == 'regla':
            s.w = ancho

    def pinta(s, lz, x, y, hoja):
        lz.guardar()
        lz.mover(x, y, s.k)
        for clase, a, b, w, h, dato in s.d.figuras:
            if clase == 'foto':
                f = lz.foto(dato[0])
                if f:
                    lz.imagen(f, a, b, w, h, dato[1])
                    if dato[2]:
                        lz.figura(a, b, w, h, 'rect', None, *dato[2])
                else:
                    s._hueco(lz, a, b, w, h, 'Imagen que no se puede mostrar')
            elif clase == 'regla':
                lz.rect(0, 1, s.w, .75, dato.lstrip('#') if re.fullmatch('#[0-9a-fA-F]{6}', dato) else 'A0A0A0')
            elif clase == 'texto':
                s._texto(lz, a, b, w, h, dato, hoja, x, y)
            elif clase == 'marca':
                s._marca(lz, a, b, w, h, dato)
            elif clase == 'grafica':
                s._grafica(lz, a, b, w, h, dato)
            elif clase == 'hueco':
                s._hueco(lz, a, b, w, h, dato)
            else:
                lz.figura(a, b, w, h, clase, *dato)
        lz.soltar()

    def _texto(s, lz, x, y, w, h, dato, hoja, ox, oy):
        fondo = next((f[5][0] for f in s.d.figuras if f[0] in ('rect', 'ellipse')), None)
        l = s.c.piezas(dato[0], max(w, 10), fondo, flota=True)
        alto = altura(l)
        y += {'ctr': max((h - alto) / 2, 0), 'b': max(h - alto, 0)}.get(dato[1], 0)
        n = len(hoja.enlaces)
        apila(lz, l, x, y, hoja)
        hoja.enlaces[n:] = [(ox + a * s.k, oy + b * s.k, c * s.k, d * s.k, e) for a, b, c, d, e in hoja.enlaces[n:]]

    def _marca(s, lz, x, y, w, h, dato):
        """Marca de agua de texto: estirada a su caja y girada sobre su centro."""
        t, fuente, c, alfa, giro, negrita = dato
        l = lz.composicion(t)
        l.set_font_description(s.c.letras.fuente({'fuente': fuente or 'Calibri', 'b': negrita, 'sz': 100})[0])
        r = l.get_extents()[0]
        if not r.width or not r.height:
            return
        lz.guardar()
        lz.mover(x + w / 2, y + h / 2, giro=giro)
        lz.g.cairo_scale(lz.cr, w / (r.width / K), h / (r.height / K))
        lz.texto(l, -(r.x + r.width / 2) / K, -(r.y + r.height / 2) / K, c, alfa)
        lz.soltar()

    def _grafica(s, lz, x, y, w, h, datos):
        nodo = None
        if datos:
            nodo = graficas_dia._nodo(parse_xml(datos), TemaWord(s.c.F), Hoja_letras(lz), s.c.familias, w, h)
        if nodo:
            lz.nodo(nodo, x, y)
        else:
            s._hueco(lz, x, y, w, h, 'Gráfica que no se puede mostrar')

    def _hueco(s, lz, x, y, w, h, t):
        lz.figura(x, y, w, h, 'rect', 'F6F5F4', 'C0BFBC', .5)
        l = lz.composicion(t)
        l.set_font_description(s.c.letras.fuente({'fuente': 'Arial', 'sz': 8})[0])
        l.set_width(int(max(w - 8, 10) * K))
        l.set_alignment(Pango.Alignment.CENTER)
        a = l.get_extents()[1].height / K
        if a < h:
            lz.texto(l, x + 4, y + (h - a) / 2, '77767B')


class Hoja_letras:
    """Hace de widget para las gráficas: sus letras salen con la medida del PDF. Sin ligaduras: GTK no guarda qué letras juntó y no se podrían buscar."""
    def __init__(s, lz):
        s.lz = lz

    def create_pango_layout(s, t):
        l = s.lz.composicion(t or '')
        a = Pango.AttrList()
        a.insert(Pango.attr_font_features_new('liga=0, clig=0'))
        l.set_attributes(a)
        return l

    def get_pango_context(s):
        return s.lz.ctx


class TemaWord:
    """Lo que las gráficas piden al tema de una presentación."""
    def __init__(s, F):
        s.F, s.c, s.mapa, s.f = F, F.tema, {}, {'major': F.E._tema('majorAscii'), 'minor': F.E._tema('minorAscii')}

    def color(s, e, ph=None):
        c = s.F.color(e)
        return rgba(c) if c else ph


# ----- apilar -----
def altura(l):
    return sum(p.antes + p.h + p.despues for p in l)


def apila(lz, l, x, y, hoja):
    """Dibuja piezas una debajo de otra (celdas, encabezados, cuadros de texto)."""
    for p in l:
        y += p.antes
        p.pinta(lz, x, y, hoja)
        y += p.h + p.despues


def corta(l, alto):
    """Parte una pila de piezas en (lo que cabe en alto, lo demás)."""
    y, r = 0, []
    for i, p in enumerate(l):
        if y + p.antes + p.h <= alto + MIN:
            r.append(p)
            y += p.antes + p.h + p.despues
            continue
        ab = p.partir(alto - y - p.antes)
        return (r + [ab[0]], [ab[1]] + l[i + 1:]) if ab else (r, l[i:])
    return r, []


# ----- tablas -----
BORDES = ('top', 'left', 'bottom', 'right', 'insideH', 'insideV')


class Celda:
    """Celda en la cuadrícula: filas f0 a f1, su caja y lo que lleva dentro."""
    def __init__(s, f0, f1, x, w, l, m, fondo, lados, alto, giro=0):
        s.f0, s.f1, s.x, s.w, s.l, s.m, s.fondo, s.lados, s.alto, s.giro = f0, f1, x, w, l, m, fondo, lados, alto, giro

    def copia(s, f0, f1, l):
        return Celda(f0, f1, s.x, s.w, l, s.m, s.fondo, s.lados, s.alto, s.giro)

    @property
    def pide(s):
        if s.giro:
            return 0
        return (altura(s.l) if s.l else 0) + s.m[1] + s.m[3]


class Filas(Pieza):
    """Una fila, o varias unidas por celdas combinadas a lo alto."""
    def __init__(s, tabla, filas, celdas, i):
        s.tabla, s.filas, s.celdas, s.i = tabla, filas, celdas, i          # filas = [(alto pedido, regla, indivisible)]
        s.altos = [a for a, _, _ in filas]
        for c in celdas:
            if c.f0 == c.f1:
                a, regla, _ = filas[c.f0]
                if regla != 'exact' or c.pide > a * 1.3:
                    s.altos[c.f0] = max(s.altos[c.f0], c.pide)
        for c in sorted(celdas, key=lambda c: c.f1):
            if c.f0 != c.f1:
                s.altos[c.f1] += max(c.pide - sum(s.altos[c.f0:c.f1 + 1]), 0)
        s.h = sum(s.altos)

    @property
    def notas(s):
        return [n for c in s.celdas for p in c.l for n in p.notas]

    def lugar(s, c, y):
        """(y del contenido, alto de la celda)."""
        a, h = sum(s.altos[:c.f0]), sum(s.altos[c.f0:c.f1 + 1])
        libre = h - c.pide
        return y + a + c.m[1] + (max(libre, 0) * {'center': .5, 'bottom': 1}.get(c.alto, 0)), y + a, h

    def _dentro(s, x, y):
        for c in s.celdas:
            if c.giro:
                continue
            y0 = s.lugar(c, y)[0]
            for p in c.l:
                y0 += p.antes
                yield p, x + s.tabla.x + c.x + c.m[0], y0
                y0 += p.h + p.despues

    def flotantes(s, x, y):
        return [d for p, a, b in s._dentro(x, y) for d in p.flotantes(a, b)]

    def destinos(s, y):
        return [d for p, _, b in s._dentro(0, y) for d in p.destinos(b)]

    def pinta(s, lz, x, y, hoja):
        x += s.tabla.x
        for c in s.celdas:
            if c.fondo:
                _, y0, h = s.lugar(c, y)
                lz.rect(x + c.x, y0, c.w, h, c.fondo)
        for c in s.celdas:
            y1, y0, h = s.lugar(c, y)
            if c.giro:
                lz.guardar()
                lz.mover(x + c.x + (c.m[0] if c.giro < 0 else c.w - c.m[2]), y0 + (h - c.m[3] if c.giro < 0 else c.m[1]), giro=c.giro)
                n = len(hoja.enlaces)
                apila(lz, c.l, 0, 0, hoja)
                del hoja.enlaces[n:]
                lz.soltar()
            else:
                apila(lz, c.l, x + c.x + c.m[0], y1, hoja)
        for c in s.celdas:
            _, y0, h = s.lugar(c, y)
            a, z = x + c.x, x + c.x + c.w
            for k, q in (('top', (a, y0, z, None)), ('bottom', (a, y0 + h, z, None)), ('left', (a, y0, None, y0 + h)), ('right', (z, y0, None, y0 + h))):
                if c.lados.get(k):
                    raya(lz, *q, c.lados[k])

    def partir(s, alto, fuerza=False):
        y = n = 0
        while n < len(s.altos) and y + s.altos[n] <= alto + MIN:
            y += s.altos[n]
            n += 1
        if n == len(s.altos):
            return None
        if n:                       # entre dos filas; las celdas combinadas siguen en la otra hoja
            a, b = [], []
            for c in s.celdas:
                if c.f1 < n:
                    a.append(c)
                elif c.f0 >= n:
                    b.append(c.copia(c.f0 - n, c.f1 - n, c.l))
                else:
                    l, r = corta(c.l, sum(s.altos[c.f0:n]) - c.m[1] - c.m[3])
                    a.append(c.copia(c.f0, n - 1, l))
                    b.append(c.copia(0, c.f1 - n, r))
            return Filas(s.tabla, s.filas[:n], a, s.i), Filas(s.tabla, s.filas[n:], b, s.i + n)
        if s.filas[0][2] and not fuerza:
            return None
        a, b, algo = [], [], False
        for c in s.celdas:
            if c.f0:
                b.append(c)
                continue
            l, r = (corta(c.l, alto - c.m[1] - c.m[3]) if not c.giro else (c.l, []))
            if not l and c.l and not fuerza:
                return None
            if not l and c.l:           # nada cabe ni en una hoja entera: que pase completo antes que perderse
                l, r = c.l[:1], c.l[1:]
            algo = algo or bool(l)
            a.append(c.copia(0, 0, l))
            b.append(c.copia(0, c.f1, r))
        if not algo or not any(c.l for c in b):
            return None
        q = s.filas[0]
        return Filas(s.tabla, [(0, 'auto', q[2])], a, s.i), Filas(s.tabla, [(0, 'auto', q[2])] + s.filas[1:], b, s.i)


class Tabla:
    """Estilo, anchos y celdas de una tabla de Word."""
    def __init__(s, c, b, ancho):
        s.c, s.e, F = c, b.e, c.F
        pr = s.e.find(qn('w:tblPr'))
        busca = lambda e, *n: e.find('/'.join(qn('w:' + x) for x in n)) if e is not None else None
        s.estilo = F.E.cadena(val(busca(pr, 'tblStyle')))
        s.capas = {}                # {condición: [elementos del estilo]}
        for e in s.estilo:
            s.capas.setdefault('todo', []).append(e)
            for x in e.findall(qn('w:tblStylePr')):
                s.capas.setdefault(x.get(qn('w:type')), []).append(x)
        look = busca(pr, 'tblLook')
        bits = int(numero(int(val(look, d='04A0') or '0', 16))) if look is not None else 0x04A0
        dice = lambda k: look.get(qn('w:' + k)) if look is not None else None
        s.ver = {k: dice(k) in ('1', 'true', 'on') if dice(k) is not None else bool(bits & m)
                 for k, m in (('firstRow', 0x20), ('lastRow', 0x40), ('firstColumn', 0x80), ('lastColumn', 0x100), ('noHBand', 0x200), ('noVBand', 0x400))}
        s.lados = {}
        for e in [busca(e, 'tblPr', 'tblBorders') for e in s.estilo] + [busca(pr, 'tblBorders')]:
            s.lados.update(lados(e))
        s.margen = {'top': 0, 'left': 5.4, 'bottom': 0, 'right': 5.4}
        for e in [busca(e, 'tblPr', 'tblCellMar') for e in s.estilo] + [busca(pr, 'tblCellMar')]:
            s.margen.update(margenes(e))
        s.filas = [f for f in s.e.iter(qn('w:tr')) if next(f.iterancestors(qn('w:tbl')), None) is s.e]
        # cuadrícula
        s.mapa = []
        for f in s.filas:
            k, l = int(numero(val(busca(f, 'trPr', 'gridBefore')))), []
            for tc in _celdas(f, b):
                n = max(int(numero(val(busca(tc, 'tcPr', 'gridSpan')), 1)), 1)
                l.append((tc, k, n))
                k += n
            s.mapa.append(l)
        g = [D.ancho(x) * TW for x in s.e.findall(qn('w:tblGrid') + '/' + qn('w:gridCol'))]
        n = max([len(g)] + [k + m for l in s.mapa for _, k, m in l[-1:]] + [1])
        g += [0] * (n - len(g))
        if any(x <= 0 for x in g):              # sin cuadrícula: los anchos de las celdas o partes iguales
            for l in s.mapa:
                for tc, k, m in l:
                    w = busca(tc, 'tcPr', 'tcW')
                    if m == 1 and g[k] <= 0 and w is not None and w.get(qn('w:type'), 'dxa') == 'dxa':
                        g[k] = D.ancho(w) * TW
            falta = [i for i, x in enumerate(g) if x <= 0]
            for i in falta:
                g[i] = max((ancho - sum(max(x, 0) for x in g)) / len(falta), 24)
        w = busca(pr, 'tblW')
        total, pide = sum(g), None
        if w is not None and w.get(qn('w:type')) == 'pct':
            v = w.get(qn('w:w'), '')
            pide = ancho * (numero(v[:-1]) / 100 if v.endswith('%') else numero(v) / 5000)
        if pide and pide > 20:
            g = [x * pide / total for x in g]
        elif total > ancho + s.margen['left'] + s.margen['right'] + 2:          # que no se salga de la hoja
            g = [x * ancho / total for x in g]
        s.g, total = g, sum(g)
        jc, ind = val(busca(pr, 'jc')), busca(pr, 'tblInd')
        s.x = (ancho - total) / 2 if jc == 'center' else ancho - total if jc in ('right', 'end') else D.ancho(ind) * TW - (s.margen['left'] if F.modo < 15 and pr is not None else 0)
        s.cab = []
        s.bloque = b
        s._extra = {}

    def condiciones(s, i, k, n):
        """Partes del estilo que tocan a la celda, de menor a mayor prioridad."""
        F, C = len(s.filas), len(s.g)
        v, r = s.ver, ['todo']
        f0, c0 = i - v['firstRow'], k - v['firstColumn']
        if not v['noVBand'] and c0 >= 0:
            r.append('band%dVert' % (c0 % 2 + 1))
        if not v['noHBand'] and f0 >= 0:
            r.append('band%dHorz' % (f0 % 2 + 1))
        if v['firstColumn'] and k == 0:
            r.append('firstCol')
        if v['lastColumn'] and k + n == C:
            r.append('lastCol')
        if v['firstRow'] and i == 0:
            r.append('firstRow')
        if v['lastRow'] and i == F - 1 and F > 1:
            r.append('lastRow')
        return tuple(x for x in r if x in s.capas)

    def letra(s, cond):
        """(clave, letra, párrafo) que da el estilo de tabla a los párrafos de una celda."""
        if not s.capas:
            return None
        if cond not in s._extra:
            r, p = {}, {}
            for c in cond:
                for e in s.capas[c]:
                    for x in e.findall(qn('w:rPr')):
                        s.c.F.E._r(x, r)
                    for x in e.findall(qn('w:pPr')):
                        s.c.F.E._p(x, p)
            s._extra[cond] = ((s.estilo[-1].get(qn('w:styleId')), cond), r, p) if r or p else None
        return s._extra[cond]

    def componer(s):
        """Las filas, descansando después de cada una."""
        busca = lambda e, *n: e.find('/'.join(qn('w:' + x) for x in n))
        filas, celdas, abiertas = [], [], {}
        xs = [0]
        for w in s.g:
            xs.append(xs[-1] + w)
        F, C = len(s.filas), len(s.g)
        for i, f in enumerate(s.filas):
            yield
            h = busca(f, 'trPr', 'trHeight')
            filas.append((numero(val(h)) * TW, val(h, 'w:hRule', 'atLeast'), si(busca(f, 'trPr', 'cantSplit'))))
            excepcion = lados(busca(f, 'tblPrEx', 'tblBorders'))
            for tc, k, n in s.mapa[i]:
                m = busca(tc, 'tcPr', 'vMerge')
                if m is not None and val(m) != 'restart' and k in abiertas:
                    c = abiertas[k]
                    c.f1 = i
                    c.lados['bottom'] = s._lado(tc, i, k, n, 'bottom', excepcion)
                    continue
                cond = s.condiciones(i, k, n)
                fondo = None
                for e in [x for q in cond for y in s.capas[q] for x in y.findall(qn('w:tcPr') + '/' + qn('w:shd'))] + [busca(tc, 'tcPr', 'shd')]:
                    v = val(e, 'w:fill') if e is not None else None
                    if v:
                        fondo = None if v == 'auto' else v[-6:]
                mar = {**s.margen, **margenes(busca(tc, 'tcPr', 'tcMar'))}
                mar = [mar[x] for x in ('left', 'top', 'right', 'bottom')]
                x, w = xs[k], xs[min(k + n, C)] - xs[k]
                giro = {'btLr': -90, 'tbRl': 90, 'tbRlV': 90}.get(val(busca(tc, 'tcPr', 'textDirection')), 0)
                dentro = max(w - mar[0] - mar[2], 8)
                if giro:
                    dentro = max(filas[-1][0] - mar[1] - mar[3], 60)
                    filas[-1] = (max(filas[-1][0], dentro + mar[1] + mar[3]), *filas[-1][1:])
                l = s.c.piezas(s.bloque.celdas.get(tc, []), dentro, fondo, s.letra(cond))
                for p in l:
                    p.salto = None
                c = Celda(i, i, x, w, l, mar, fondo, {}, val(busca(tc, 'tcPr', 'vAlign')) or next((val(e) for q in reversed(cond) for y in s.capas[q] for e in y.findall(qn('w:tcPr') + '/' + qn('w:vAlign'))), 'top'), giro)
                c.lados = {q: s._lado(tc, i, k, n, q, excepcion) for q in BORDES[:4]}
                celdas.append(c)
                for j in range(k, k + n):
                    abiertas.pop(j, None)
                if m is not None:
                    abiertas[k] = c
        # las filas que comparten una celda combinada van juntas
        por_fila, hasta = [[] for _ in range(F)], list(range(F))
        for c in celdas:
            por_fila[c.f0].append(c)
            hasta[c.f0] = max(hasta[c.f0], c.f1)
        r, i = [], 0
        while i < F:
            z, j = hasta[i], i
            while j < z:
                j += 1
                z = max(z, hasta[j])
            r.append(Filas(s, filas[i:z + 1], [c.copia(c.f0 - i, c.f1 - i, c.l) for l in por_fila[i:z + 1] for c in l], i))
            i = z + 1
        for f, p in zip(s.filas, r) if len(r) == F else ():
            if not si(busca(f, 'trPr', 'tblHeader')):
                break
            s.cab.append(p)
        if len(s.cab) == len(r):
            s.cab = []
        for p in s.cab:
            p.pega = True
        for p in r:                         # «conservar con el siguiente» dentro de la tabla mantiene juntas sus filas
            l = [q for c in p.celdas for q in c.l]
            if p is not r[-1] and l and all(c.l[-1].pega for c in p.celdas if c.l):
                p.pega = True
        return r

    def _lado(s, tc, i, k, n, lado, excepcion):
        F, C = len(s.filas), len(s.g)
        orilla = {'top': i == 0, 'bottom': i == F - 1, 'left': k == 0, 'right': k + n >= C}[lado]
        dentro = 'insideH' if lado in ('top', 'bottom') else 'insideV'
        propios = lados(tc.find(qn('w:tcPr') + '/' + qn('w:tcBorders')))
        if lado in propios:
            return propios[lado]
        v = excepcion.get(lado if orilla else dentro, s.lados.get(lado if orilla else dentro))
        for q in s.condiciones(i, k, n)[1:]:
            for y in s.capas[q]:
                b = lados(y.find(qn('w:tcPr') + '/' + qn('w:tcBorders')))
                fila = q in ('firstRow', 'lastRow', 'band1Horz', 'band2Horz')
                fin = orilla if (lado in ('left', 'right')) == fila else True
                x = lado if fin else dentro
                if x in b:
                    v = b[x]
        return v


def _celdas(f, b):
    return [tc for tc in f.iter(qn('w:tc')) if tc in b.celdas and next(tc.iterancestors(qn('w:tr'))) is f]


def lados(e):
    """{lado: borde o None} de un w:tblBorders o w:tcBorders."""
    r = {}
    for b in e if e is not None else ():
        k = {'start': 'left', 'end': 'right'}.get(D.etree.QName(b).localname, D.etree.QName(b).localname)
        if k in BORDES:
            r[k] = borde(b)
    return r


def margenes(e):
    r = {}
    for b in e if e is not None else ():
        k = {'start': 'left', 'end': 'right'}.get(D.etree.QName(b).localname, D.etree.QName(b).localname)
        r[k] = numero(b.get(qn('w:w'))) * TW
    return r


# ----- hojas -----
class Hoja:
    def __init__(s, sec, num, i):
        s.sec, s.num, s.i = sec, num, i             # i: número de hoja dentro de su sección
        s.puestas, s.notas, s.enlaces = [], [], []           # [(pieza, x, y)], piezas de las notas
        s.arriba, s.abajo = sec.arr, sec.h - sec.aba
        s.rayas = []


class Maqueta:
    """Reparte el documento en hojas y las dibuja."""
    def __init__(s, doc, lineas, lz, familias):
        s.doc, s.lz = doc, lz
        s.lec = Lectura(doc, lineas)
        s.c = Componedor(s.lec, lz, familias)
        s._enc = {}

    # encabezados
    def tipo(s, hoja):
        if hoja.sec.primera and hoja.i == 0:
            return 'first'
        return 'even' if s.lec.F.pares and hoja.num % 2 == 0 else 'default'

    def _rotulo(s, sec, cual, tipo, medir=False):
        """Piezas del encabezado o pie; para medir se recuerdan."""
        k = (id(sec), cual, tipo)
        if medir and k in s._enc:
            return s._enc[k]
        b = s.lec.parte(sec, cual, tipo)
        r = s.c.piezas(b, sec.util, flota=True) if b else []
        if medir:
            s._enc[k] = r
        return r

    def _nueva(s, sec, i):
        n = s.hojas[-1].num + 1 if s.hojas else 1
        if i == 0 and sec.inicio is not None:
            n = sec.inicio
        h = Hoja(sec, n, i)
        t = s.tipo(h)
        e, p = altura(s._rotulo(sec, 'header', t, True)), altura(s._rotulo(sec, 'footer', t, True))
        if e:                       # un encabezado alto empuja el texto
            h.arriba = max(h.arriba, sec.enc + e)
        if p:
            h.abajo = min(h.abajo, sec.h - sec.pie - p)
        if h.abajo - h.arriba < 72:
            h.arriba, h.abajo = sec.arr, sec.h - sec.aba
        s.hojas.append(h)
        s._arrastra(h)
        return h

    # notas al pie
    def _nota(s, k, ancho):
        q = (k, round(ancho))
        if q not in s.hechas:
            b = s.lec.nota(*k, s.c.numero_nota(k))
            l = s.c.piezas(b, ancho)
            if l and isinstance(l[0], Renglon):
                l[0].marcas = [*l[0].marcas, 'nota:%s:%s' % k]
            s.hechas[q] = l
        return s.hechas[q]

    def _alto_notas(s, hoja, mas=()):
        l = list(hoja.notas)
        for k in mas:
            l += s._nota(k, hoja.sec.util)
        return altura(l) + RAYA_NOTA if l else 0

    def _arrastra(s, hoja):
        """Lo que no cupo de una nota sigue en la hoja nueva."""
        if s.pendiente:
            hoja.notas, s.pendiente = corta(s.pendiente, (hoja.abajo - hoja.arriba) * .7)
            if not hoja.notas:
                hoja.notas, s.pendiente = s.pendiente[:1], s.pendiente[1:]

    # reparto
    def pasos(s):
        """Reparte todo en hojas. Se repite si los números de página que salen en el texto cambiaron."""
        for vuelta in range(4):
            s.hojas, s.hechas, s.pendiente, s.saltada = [], {}, [], None
            s.c.usados = {}
            for i, (sec, bloques) in enumerate(s.lec.partes):
                sig = s.lec.partes[i + 1][0] if i + 1 < len(s.lec.partes) else None
                yield from s._seccion(sec, bloques, sig)
            s._finales()
            while s.pendiente:
                s._nueva(s.hojas[-1].sec, s.hojas[-1].i + 1)
            if not s._ajustar():
                return

    def _ajustar(s):
        """Pone al día los campos de página; True si hay que volver a repartir."""
        s.donde, porsec = {}, {}
        for n, h in enumerate(s.hojas):
            porsec[id(h.sec)] = porsec.get(id(h.sec), 0) + 1
            for p, x, y in h.puestas:
                for m, y0 in p.destinos(y):
                    s.donde.setdefault(m, (n, y0))
        v = {}
        for c in s.c.usados:
            if c[0] == 'NUMPAGES':
                v[c] = str(len(s.hojas))
            elif c[0] == 'SECTIONPAGES':
                v[c] = str(max(porsec.values()))
            elif c[0] == 'PAGEREF' and c[1] in s.donde:
                h = s.hojas[s.donde[c[1]][0]]
                v[c] = D.contar(h.num, h.sec.cifra)
        cambio = any(s.c.usados[c] != x for c, x in v.items())
        s.c.valores = v
        return cambio

    def _finales(s):
        """Las notas al final van después del texto."""
        ks = [k for k in s.c.nums if k[0] == 'endnote']
        if not ks:
            return
        h = s.hojas[-1]
        l = [p for k in ks for p in s._nota(k, h.sec.columnas[-1][1])]
        if l:
            l[0].antes = 18
            for _ in s._llenar(list(reversed(l)), h.sec, h, None):
                pass

    def _seccion(s, sec, bloques, sig):
        s.c.alto_max = max(sec.h - sec.arr - sec.aba - 14, 40)
        anchos = {round(w, 1) for _, w in sec.columnas}
        g = s.c.componer(bloques, max(anchos) if len(anchos) == 1 else min(w for _, w in sec.columnas))
        l = yield from _contando(g, s.hojas)
        while len(l) > 1 and getattr(l[-1], 'hueco', False):         # un salto justo antes del cambio de sección no suma otra hoja
            if sig is None or sig.tipo == 'continuous':
                break
            l.pop()
        ant = s.hojas[-1] if s.hojas else None
        if ant and sec.tipo == 'continuous' and (round(ant.sec.w), round(ant.sec.h)) == (round(sec.w), round(sec.h)):
            hoja, y = ant, max([p[2] + p[0].h + p[0].despues for p in ant.puestas], default=ant.arriba)
        else:
            if ant and sec.tipo in ('evenPage', 'oddPage') and sec.inicio is None and (ant.num + 1) % 2 != (sec.tipo == 'oddPage'):
                s._nueva(ant.sec, ant.i + 1)
            hoja, y = s._nueva(sec, 0), None
        yield from s._llenar(list(reversed(l)), sec, hoja, y, bool(sig is not None and sig.tipo == 'continuous'))

    def _llenar(s, cola, sec, hoja, y, balancear=False):
        """Pasa las piezas de la cola (la primera al final) a las hojas, columna por columna."""
        n = len(sec.columnas)
        i = hoja.i
        while True:
            alto0 = y if y is not None else hoja.arriba
            nueva = y is None
            if n == 1:
                s._columna(cola, hoja, sec.columnas[0], alto0, hoja.abajo, nueva)
            else:
                s._varias(cola, hoja, sec, alto0, nueva, balancear)
            yield len(s.hojas)
            if not cola:
                return
            i += 1
            hoja, y = s._nueva(sec, i), None

    def _varias(s, cola, hoja, sec, y0, nueva, balancear):
        """Una hoja con varias columnas. Las notas al pie de la segunda le quitan lugar a la primera: se repite hasta que cuadre."""
        foto, notas = list(cola), list(hoja.notas)
        k = len(hoja.puestas)
        nums = dict(s.c.nums)

        def prueba(fin, reserva):
            cola[:] = foto
            hoja.notas = list(notas)
            del hoja.puestas[k:]
            s.pendiente = []
            for j, c in enumerate(sec.columnas):
                s._columna(cola, hoja, c, y0, fin, nueva or j > 0, reserva)
                if cola and cola[-1].salto == 'pagina' or not cola:
                    break
            return s._alto_notas(hoja)
        reserva = 0
        for _ in range(6):
            r = prueba(hoja.abajo, reserva)
            if r <= reserva + MIN:
                break
            reserva = r
        if balancear and not cola:
            a, z = 0, hoja.abajo - y0
            while z - a > 2:
                m = (a + z) / 2
                prueba(y0 + m, 0 if not reserva else -1)
                pasa = any(p.h + y > y0 + m + 1 for p, _, y in hoja.puestas[k:])
                a, z = (m, z) if cola or pasa else (a, m)
            prueba(y0 + z, 0 if not reserva else -1)
            if cola:
                prueba(hoja.abajo, reserva)
        s.c.nums = {**nums, **s.c.nums}
        xs = [c[0] for c in sec.columnas]
        if sec.raya:
            fin = max((y + p.h for p, _, y in hoja.puestas[k:]), default=y0)
            for (x, w), x1 in zip(sec.columnas, xs[1:]):
                if any(q >= x1 - 1 for _, q, _ in hoja.puestas[k:]):
                    hoja.rayas.append(((x + w + x1) / 2, y0, fin))

    def _columna(s, cola, hoja, col, y, fin, nueva, reserva=None):
        """Llena una columna. `nueva`: empieza hoja o columna, así que no lleva espacio arriba.
        reserva: alto ya apartado para notas (varias columnas); None si se aparta aquí."""
        x, y0 = col[0], y
        vacia = nueva
        llena = fin - y0

        def limite(mas):
            if reserva is None:
                return fin - s._alto_notas(hoja, mas)
            return fin - max(reserva, 0)

        def pon(p, y):
            p.antes_puesto = bool(antes)
            hoja.puestas.append((p, x, y))
            for k in p.notas:
                hoja.notas += s._nota(k, hoja.sec.util)
        empieza, manual = True, nueva and hoja.i == 0 and not hoja.puestas
        while cola:
            p = cola[-1]
            if p.salto:
                if not (nueva and empieza and (p is s.saltada or p.salto == 'pagina' and not hoja.puestas)):
                    s.saltada = p
                    return
                manual = True
                if getattr(p, 'hueco', False):
                    cola.pop()
                    continue
            if empieza and nueva and isinstance(p, Filas) and p.i > 0 and p.tabla.cab and p not in p.tabla.cab:          # se repite la fila de títulos
                h = sum(c.h for c in p.tabla.cab)
                if h < llena / 2:
                    for c in p.tabla.cab:
                        hoja.puestas.append((Repetida(c), x, y))
                        y += c.h
                    empieza = False
                    llena -= h
            antes = 0 if vacia and not manual else p.antes           # tras un corte natural, sin el espacio de arriba
            # lo que debe ir junto
            grupo, h, notas, j = 0, antes, list(p.notas), len(cola) - 1
            while True:
                q = cola[j]
                h += q.h + (q.antes if grupo else 0)
                grupo += 1
                if not q.pega or j == 0 or cola[j - 1].salto or grupo > 80:
                    break
                h += q.despues
                j -= 1
                notas += cola[j].notas
            if y + h > limite(notas) + MIN:
                cabe_en_otra = h - antes <= llena - (s._alto_notas(Vacia(hoja.sec), notas) if reserva is None else 0) + MIN
                if grupo == 1 or not cabe_en_otra:
                    solo = y + antes + p.h <= limite(p.notas) + MIN
                    if not (solo and grupo > 1):
                        libre = limite(()) - y - antes
                        ab = p.partir(libre) if libre > 10 else None
                        if ab:
                            cola.pop()
                            y += antes
                            pon(ab[0], y)
                            cola.append(ab[1])
                            return
                        if not (vacia and empieza) and (y > y0 + MIN or not nueva):
                            return
                        ab = p.partir(max(libre, 20), True) if isinstance(p, Filas) and p.h > libre else None
                        cola.pop()
                        if ab:
                            cola.append(ab[1])
                            p = ab[0]
                        antes_n = len(hoja.notas)
                        pon(p, y + antes)
                        y += antes + p.h
                        mias = hoja.notas[antes_n:]
                        if mias:                    # la nota no cabe con su renglón: sigue en la otra hoja
                            hoja.notas[antes_n:], resto = corta(mias, max(fin - y - RAYA_NOTA - altura(hoja.notas[:antes_n]), 0))
                            s.pendiente += resto
                            if resto:
                                return
                        y += p.despues
                        vacia = empieza = False
                        if ab:
                            return
                        continue
                else:
                    if not (vacia and empieza):
                        return
            cola.pop()
            pon(p, y + antes)
            y += antes + p.h + p.despues
            vacia = empieza = False

    # dibujo
    def dibujar(s, h):
        """Pinta una hoja: fondo, dibujos de atrás, encabezado y pie, texto, notas y dibujos de adelante."""
        lz, sec = s.lz, h.sec
        lz.pagina(sec.w, sec.h)
        c = s.doc.color_pagina()
        if c:
            lz.rect(0, 0, sec.w, sec.h, c)
        v = {**s.c.valores, ('PAGE', None): D.contar(h.num, sec.cifra), ('NUMPAGES', None): str(len(s.hojas)), ('SECTIONPAGES', None): str(sum(q.sec is sec for q in s.hojas))}
        s.c.valores = v
        t = s.tipo(h)
        enc, pie = s._rotulo(sec, 'header', t), s._rotulo(sec, 'footer', t)
        y1 = sec.h - sec.pie - altura(pie)
        capas = [(p, sec.izq, y) for p, y in pila(enc, sec.enc)] + [(p, sec.izq, y) for p, y in pila(pie, y1)]
        notas = []
        if h.notas:
            y = h.abajo - altura(h.notas)
            notas = [(p, sec.izq, y0) for p, y0 in pila(h.notas, y)]
        for grupo in (capas, h.puestas):
            sueltos = [(d, *donde(d, sec, x, y, a, b)) for p, x, y in grupo for d, a, b in p.flotantes(x, y)]
            for d, x, y in sueltos:
                if d.d.detras or grupo is capas:
                    d.pinta(lz, x, y, h)
            if grupo is capas:
                s._marco(sec)
            for p, x, y in grupo:
                p.pinta(lz, x, y, h)
            if grupo is not capas:
                adelante = [q for q in sueltos if not q[0].d.detras]
        for x, a, b in h.rayas:
            lz.raya(x, a, x, b, .5, '000000')
        if notas:
            lz.raya(sec.izq, notas[0][2] - RAYA_NOTA / 2, sec.izq + min(sec.util / 3, 144), notas[0][2] - RAYA_NOTA / 2, .5, '000000')
            for p, x, y in notas:
                p.pinta(lz, x, y, h)
        for d, x, y in adelante:
            d.pinta(lz, x, y, h)
        for p, x, y in [*h.puestas, *notas]:
            for m, y0 in p.destinos(y):
                if m and m not in s.puestos:
                    s.puestos.add(m)
                    lz.destino(m, x, max(y0 - 4, 0))
        for x, y, w, alto, (clase, a) in h.enlaces:
            if clase == 'uri' and a and w > 0:
                lz.enlace(x, y, w, alto, uri=a)
            elif clase == 'destino' and w > 0 and a in s.hay:
                lz.enlace(x, y, w, alto, destino=a)
        for p, _, y in h.puestas:
            q = p.p if isinstance(p, Renglon) and p.primero else None
            for m in p.marcas if q else ():
                if m and m.startswith('titulo:') and m in s.titulos:
                    nivel, texto = s.titulos[m]
                    while s.rama and s.rama[-1][0] >= nivel:
                        s.rama.pop()
                    s.rama.append((nivel, lz.indice(texto, max(y - 4, 0), s.rama[-1][1] if s.rama else 0)))

    def _marco(s, sec):
        """Bordes de página."""
        b = sec.bordes
        if b is None:
            return
        l = {D.etree.QName(x).localname: borde(x) for x in b}
        pagina = b.get(qn('w:offsetFrom')) == 'page'
        e = lambda k: l[k][3] if l.get(k) else 0
        x0, y0, x1, y1 = (e('left'), e('top'), sec.w - e('right'), sec.h - e('bottom')) if pagina else (sec.izq - e('left'), sec.arr - e('top'), sec.w - sec.der + e('right'), sec.h - sec.aba + e('bottom'))
        for k, q in (('top', (x0, y0, x1, None)), ('bottom', (x0, y1, x1, None)), ('left', (x0, y0, None, y1)), ('right', (x1, y0, None, y1))):
            if l.get(k):
                raya(s.lz, *q, l[k])

    def preparar(s):
        s.puestos, s.rama = set(), []
        s.hay = set(s.donde) | {'nota:%s:%s' % k for k in s.c.nums}
        s.titulos = {t.dato: b.titulo for _, bs in s.lec.partes for b in parrafos(bs) if b.titulo for t in b.tramos if t.tipo == 'marca' and t.dato and t.dato.startswith('titulo:')}


class Repetida(Pieza):
    """Fila de títulos que sale otra vez: no repite destinos ni notas."""
    def __init__(s, p):
        s.q, s.h = p, p.h

    def pinta(s, lz, x, y, hoja):
        s.q.pinta(lz, x, y, hoja)


class Vacia:
    def __init__(s, sec):
        s.sec, s.notas = sec, []


def pila(l, y):
    for p in l:
        y += p.antes
        yield p, y
        y += p.h + p.despues


def donde(d, sec, colx, y, x0, y0):
    """Esquina de un dibujo suelto según a qué se ancla."""
    (rh, dx, ah), (rv, dy, av) = d.lugar
    alto = sec.h - sec.arr - sec.aba
    a, w = {'page': (0, sec.w), 'leftMargin': (0, sec.izq), 'rightMargin': (sec.w - sec.der, sec.der), 'margin': (sec.izq, sec.util), None: (x0, sec.util)}.get(rh, (colx, next((w for x, w in sec.columnas if abs(x - colx) < 1), sec.util)))
    b, h = {'page': (0, sec.h), 'margin': (sec.arr, alto), 'topMargin': (0, sec.arr), 'bottomMargin': (sec.h - sec.aba, sec.aba)}.get(rv, (y0, 0))
    x = a + {'center': (w - d.w) / 2, 'right': w - d.w, 'outside': w - d.w}[ah] if ah in ('center', 'right', 'outside') else a + (dx or 0 if ah not in ('left', 'inside') else 0)
    y = b + {'center': (h - d.h) / 2, 'bottom': h - d.h, 'outside': h - d.h}[av] if av in ('center', 'bottom', 'outside') and h else b + (dy or 0 if av not in ('top', 'inside') else 0)
    return x, y


def pasos(doc, lineas, ruta, mapa=None):
    """Escribe el PDF por partes, para no congelar la ventana. Entrega (hechas, total o None)."""
    lz = pdf.Lienzo(ruta, mapa)
    bien = False
    try:
        lz.titulo(doc.d.core_properties.title)
        familias = {f.get_name().lower(): f.get_name() for f in lz.ctx.get_font_map().list_families()}
        m = Maqueta(doc, lineas, lz, familias)
        yield 0, None
        for n in m.pasos():
            yield n, None
        m.preparar()
        for i, h in enumerate(m.hojas):
            m.dibujar(h)
            yield i + 1, len(m.hojas)
        bien = True
    finally:
        lz.cerrar(bien)
