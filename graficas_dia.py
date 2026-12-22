"""Gráficas de las diapositivas: lee el XML de la gráfica y la dibuja en puntos. Nunca cambia el archivo."""
import math
from comun import *
from pptx.oxml.ns import qn

NEGRO = '000000'


def R(x, y, w, h):
    return Graphene.Rect().init(x, y, w, h)


def P(x, y):
    return Graphene.Point().init(x, y)


# ----- lectura -----
def _val(e, ruta, si_no=None):
    """Atributo val del elemento en la ruta; si_no si falta el elemento."""
    x = e.find('/'.join(qn('c:' + n) for n in ruta.split('/'))) if e is not None else None
    return si_no if x is None else x.get('val', '1')


def _si(e, ruta, si_no=False):
    v = _val(e, ruta)
    return si_no if v is None else v in ('1', 'true')


def _num(e, ruta, si_no=None):
    try:
        return float(_val(e, ruta))
    except (TypeError, ValueError):
        return si_no


def _puntos(e):
    """(textos por posición, formato) guardados en una referencia c:strRef, c:numRef, c:strLit, c:numLit o c:multiLvlStrRef."""
    if e is None:
        return [], 'General'
    nivel = e.find('.//' + qn('c:lvl'))          # con varios niveles, el primero es el más cercano al eje
    d = nivel if nivel is not None else e
    pts = {int(p.get('idx')): p.findtext(qn('c:v')) or '' for p in d.iter(qn('c:pt'))}
    n = e.find('.//' + qn('c:ptCount'))
    n = int(n.get('val')) if n is not None else max(pts, default=-1) + 1
    return [pts.get(i) for i in range(min(n, 4000))], e.findtext('.//' + qn('c:formatCode')) or 'General'


def _texto(e):
    """Texto de un título: escrito a mano o tomado de una celda."""
    if e is None:
        return ''
    ps = e.findall('.//' + qn('a:p'))
    if ps:
        return '\n'.join(''.join(t.text or '' for t in p.iter(qn('a:t'))) for p in ps).strip()
    return ' '.join(v for v in _puntos(e.find(qn('c:tx')))[0] if v)


def _numeros(e):
    textos, formato = _puntos(e)
    r = []
    for v in textos:
        try:
            z = float(v)
            r.append(z if math.isfinite(z) else None)
        except (TypeError, ValueError):
            r.append(None)
    return r, formato


def _categorias(e):
    import formulas as F
    textos, formato = _puntos(e)
    if formato == 'General':
        return [v or '' for v in textos]
    r = []
    for v in textos:          # fechas y números con formato
        try:
            r.append(F.formatear(float(v), formato))
        except (TypeError, ValueError):
            r.append(v or '')
    return r


def _eje(e):
    if e is None:
        return {'ver': False, 'e': None, 'titulo': '', 'al_reves': False, 'rejilla': None, 'min': None, 'max': None, 'paso': None, 'formato': None, 'letras': False}
    fmt = e.find(qn('c:numFmt'))
    propio = fmt is not None and fmt.get('sourceLinked') not in ('1', 'true')
    return {'ver': not _si(e, 'delete'), 'e': e, 'titulo': _texto(e.find(qn('c:title'))), 'al_reves': _val(e, 'scaling/orientation') == 'maxMin',
            'rejilla': e.find(qn('c:majorGridlines')), 'min': _num(e, 'scaling/min'), 'max': _num(e, 'scaling/max'), 'paso': _num(e, 'majorUnit'),
            'formato': fmt.get('formatCode') if propio else None, 'letras': _val(e, 'tickLblPos', 'nextTo') != 'none'}


def _etiquetas(serie, plano):
    """{'val', 'pct', 'cat', 'ser', 'pos', 'e', 'formato'} o None si la serie no lleva etiquetas de datos."""
    e = serie.find(qn('c:dLbls'))
    e = e if e is not None else plano.find(qn('c:dLbls'))
    if e is None or _si(e, 'delete'):
        return None
    d = {'val': _si(e, 'showVal'), 'pct': _si(e, 'showPercent'), 'cat': _si(e, 'showCatName'), 'ser': _si(e, 'showSerName')}
    if not any(d.values()):
        return None
    fmt = e.find(qn('c:numFmt'))
    return {**d, 'pos': _val(e, 'dLblPos'), 'e': e, 'formato': fmt.get('formatCode') if fmt is not None and fmt.get('sourceLinked') not in ('1', 'true') else None}


TIPOS = {'barChart': 'barras', 'bar3DChart': 'barras', 'lineChart': 'lineas', 'pieChart': 'pastel', 'pie3DChart': 'pastel', 'doughnutChart': 'pastel'}


def leer(espacio):
    """Datos para dibujar el c:chartSpace, o None si es de un tipo que no se dibuja (combinadas, dispersión, radar, logarítmicas...)."""
    c = espacio.find(qn('c:chart'))
    area = c.find(qn('c:plotArea')) if c is not None else None
    planos = [h for h in area if isinstance(h.tag, str) and h.tag.endswith('Chart')] if area is not None else []
    tipo = TIPOS.get(planos[0].tag.split('}')[1]) if len(planos) == 1 else None
    if not tipo or area.find('.//' + qn('c:logBase')) is not None:
        return None
    p = planos[0]
    series, cat = [], []
    for i, s in enumerate(p.findall(qn('c:ser'))):
        v, formato = _numeros(s.find(qn('c:val')))
        nombre = ' '.join(x for x in _puntos(s.find(qn('c:tx')))[0] if x) or s.findtext(qn('c:tx') + '/' + qn('c:v')) or 'Serie %d' % (i + 1)
        marca = s.find(qn('c:marker'))
        series.append({'nombre': nombre, 'v': v, 'formato': formato, 'i': int(_num(s, 'idx', i)), 'pr': s.find(qn('c:spPr')), 'marca': _val(marca, 'symbol', 'auto' if _si(p, 'marker') else 'none'), 'marca_e': marca,
                       'pts': {int(_num(d, 'idx', 0)): d.find(qn('c:spPr')) for d in s.findall(qn('c:dPt'))}, 'suave': _si(s, 'smooth'), 'et': _etiquetas(s, p)})
        cat = cat or _categorias(s.find(qn('c:cat')))
    if tipo == 'pastel' and p.tag != qn('c:doughnutChart'):
        series = series[:1]
    n = max([len(cat), *(len(s['v']) for s in series)], default=0)
    if not series or not any(z is not None for s in series for z in s['v']):
        return None
    cat = (cat + [str(i + 1) for i in range(len(cat), n)])[:n]
    for s in series:
        s['v'] = (s['v'] + [None] * n)[:n]
    titulo = c.find(qn('c:title'))
    texto = _texto(titulo)
    if not texto and not _si(c, 'autoTitleDeleted') and (titulo is not None or len(series) == 1):
        texto = series[0]['nombre'] if len(series) == 1 else 'Título del gráfico'
    ley = c.find(qn('c:legend'))
    fuera = {int(_num(e, 'idx', -1)) for e in ley.findall(qn('c:legendEntry')) if _si(e, 'delete')} if ley is not None else set()
    varia = _si(p, 'varyColors', True) and (tipo == 'pastel' or len(series) == 1 and tipo == 'barras')
    ejes = [h for h in area if h.tag in (qn('c:catAx'), qn('c:dateAx'))]
    return {'tipo': tipo, 'horizontal': _val(p, 'barDir') == 'bar', 'grupo': _val(p, 'grouping', 'standard'), 'hueco': _num(p, 'gapWidth', 150), 'encima': _num(p, 'overlap', 0), 'varia': varia,
            'cat': cat, 'series': series, 'titulo': texto, 'titulo_e': titulo, 'leyenda': _val(ley, 'legendPos', 'r') if ley is not None else None, 'leyenda_e': ley, 'fuera': fuera,
            'x': _eje(ejes[0] if ejes else None), 'y': _eje(area.find(qn('c:valAx'))), 'giro': _num(p, 'firstSliceAng', 0), 'agujero': _num(p, 'holeSize', 50) / 100 if p.tag == qn('c:doughnutChart') else 0,
            'pr': espacio.find(qn('c:spPr')), 'area_pr': area.find(qn('c:spPr')), 'letra': espacio.find(qn('c:txPr'))}


def escala(d, n):
    """Marcas del eje de valores, de menor a mayor; n es cuántas caben."""
    from graficas import _marcas
    y, grupo = d['y'], d['grupo']
    cols = list(zip(*(s['v'] for s in d['series'])))
    if grupo == 'percentStacked':
        a, z = (-1.0 if any((v or 0) < 0 for c in cols for v in c) else 0.0), (1.0 if any((v or 0) > 0 for c in cols for v in c) else 0.0)
    elif grupo == 'stacked' and d['tipo'] == 'barras':
        a, z = min(sum(min(v or 0, 0) for v in c) for c in cols), max(sum(max(v or 0, 0) for v in c) for c in cols)
    elif grupo == 'stacked':
        sumas = [s for c in cols for s in _acumula(c)]
        a, z = min(sumas), max(sumas)
    else:
        todos = [v for c in cols for v in c if v is not None]
        a, z = min(todos), max(todos)
    if grupo != 'percentStacked':
        aire = (z - a) * .05
        if d['tipo'] == 'barras' or a > 0 and z - a > z / 6:          # como PowerPoint: desde cero, salvo líneas con poca variación
            a = min(a, 0)
        if d['tipo'] == 'barras' or z < 0 and z - a > -a / 6:
            z = max(z, 0)
        a, z = (a - aire if a < 0 else a), (z + aire if z > 0 else z)
    a, z = (y['min'] if y['min'] is not None else a), (y['max'] if y['max'] is not None else z)
    if z <= a:
        z = a + 1
    m = _marcas(a, z, max(n, 2))
    paso = y['paso'] if y['paso'] and 0 < (z - a) / y['paso'] <= 200 else m[1] - m[0]
    a = y['min'] if y['min'] is not None else math.floor(a / paso + 1e-9) * paso
    z = y['max'] if y['max'] is not None else a + math.ceil((z - a) / paso - 1e-9) * paso
    return [a + paso * i for i in range(int((z - a) / paso + 1e-6) + 1)], a, z


def _acumula(c):
    r, t = [], 0
    for v in c:
        t += v or 0
        r.append(t)
    return r


# ----- dibujo -----
class Dibujo:
    """Una gráfica en la caja (x, y, w, h) del snapshot sn, con los colores del tema t. `widget` y `familias` son para las letras."""
    def __init__(s, sn, d, t, widget, familias):
        s.sn, s.d, s.t, s.w, s.familias = sn, d, t, widget, familias
        s.tinta = rgba(t.c.get(t.mapa.get('tx1', 'dk1')) or NEGRO)
        s.base = s.letra(d['letra'], {'sz': 10, 'b': False, 'i': False, 'f': t.f.get('minor'), 'color': s.tinta})

    # letras
    def letra(s, e, base):
        """Formato de texto de un c:txPr, c:rich o título, sobre el de base."""
        r = dict(base)
        for x in (e.find('.//' + qn('a:defRPr')), e.find('.//' + qn('a:rPr'))) if e is not None else ():
            if x is None:
                continue
            if x.get('sz'):
                r['sz'] = int(x.get('sz')) / 100
            for k in 'bi':
                if x.get(k):
                    r[k] = x.get(k) in ('1', 'true')
            r['color'] = s.t.color(x.find(qn('a:solidFill'))) or r['color']
            l = x.find(qn('a:latin'))
            if l is not None:
                v = l.get('typeface')
                r['f'] = s.t.f.get({'+mj': 'major', '+mn': 'minor'}.get(v[:3]), v)
        return r

    def composicion(s, t, f, ancho=None, lineas=1, centro=False):
        l = s.w.create_pango_layout(t)
        q = Pango.FontDescription()
        q.set_family(familia(f['f'], s.familias) or 'Sans')
        q.set_absolute_size(max(f['sz'], 1) * Pango.SCALE)
        q.set_weight(Pango.Weight.BOLD if f['b'] else Pango.Weight.NORMAL)
        q.set_style(Pango.Style.ITALIC if f['i'] else Pango.Style.NORMAL)
        l.set_font_description(q)
        if centro:
            l.set_alignment(Pango.Alignment.CENTER)
        if ancho is not None:
            l.set_width(int(max(ancho, 1) * Pango.SCALE))
            l.set_height(-lineas)
            l.set_wrap(Pango.WrapMode.WORD_CHAR)
            l.set_ellipsize(Pango.EllipsizeMode.END)
        return l

    @staticmethod
    def medida(l):
        r = l.get_extents()[1]
        return r.width / Pango.SCALE, r.height / Pango.SCALE

    def ancho(s, t, f):
        return s.medida(s.composicion(t, f))[0]

    def poner(s, l, x, y, color, ax=0, ay=0, giro=0):
        """Texto en (x, y); ax y ay dicen qué parte de su caja cae ahí (0 el inicio, .5 el centro, 1 el final)."""
        r = l.get_extents()[1]
        w, h = r.width / Pango.SCALE, r.height / Pango.SCALE
        s.sn.save()
        s.sn.translate(P(x, y))
        if giro:
            s.sn.rotate(giro)
        s.sn.translate(P(-w * ax - r.x / Pango.SCALE, -h * ay))
        s.sn.append_layout(l, color)
        s.sn.restore()

    # colores
    def acento(s, i):
        c = rgba(s.t.c.get('accent%d' % (i % 6 + 1)) or '4472C4')
        if i >= 6:          # las series de más repiten los acentos, más oscuros
            c.red, c.green, c.blue = (v * .6 for v in (c.red, c.green, c.blue))
        return c

    def relleno(s, pr, si_no):
        """Color del relleno: None si no lleva, si_no si el archivo no lo dice."""
        for h in pr if pr is not None else ():
            n = h.tag.split('}')[1] if isinstance(h.tag, str) else ''
            if n == 'noFill':
                return None
            if n == 'solidFill':
                return s.t.color(h) or si_no
            if n in ('gradFill', 'pattFill'):
                g = h.find('.//' + qn('a:gs')) if n == 'gradFill' else h.find(qn('a:fgClr'))
                return s.t.color(g) or si_no
        return si_no

    def linea(s, pr, si_no, grueso):
        """(color, grueso) de la línea de un c:spPr; el color es None si no lleva."""
        l = pr.find(qn('a:ln')) if pr is not None else None
        if l is None:
            return si_no, grueso
        return s.relleno(l, si_no), int(l.get('w', grueso * 12700)) / 12700

    def color(s, serie, i):
        """Color del punto i de una barra o rebanada."""
        base = s.relleno(serie['pr'], s.acento(i if s.d['varia'] else serie['i']))
        return s.relleno(serie['pts'][i], base) if serie['pts'].get(i) is not None else base

    def tenue(s, alfa):
        c = s.tinta.copy()
        c.alpha = alfa
        return c

    def trazo(s, puntos, c, g, suave=False):
        if len(puntos) < 2 or c is None or g <= 0:
            return
        b = Gsk.PathBuilder.new()
        b.move_to(*puntos[0])
        for i in range(1, len(puntos)):
            if suave:
                a, p, q, z = puntos[max(i - 2, 0)], puntos[i - 1], puntos[i], puntos[min(i + 1, len(puntos) - 1)]
                b.cubic_to(p[0] + (q[0] - a[0]) / 6, p[1] + (q[1] - a[1]) / 6, q[0] - (z[0] - p[0]) / 6, q[1] - (z[1] - p[1]) / 6, *q)
            else:
                b.line_to(*puntos[i])
        t = Gsk.Stroke.new(g)
        t.set_line_join(Gsk.LineJoin.ROUND)
        s.sn.append_stroke(b.to_path(), t, c)

    def caja(s, pr, x, y, w, h):
        c = s.relleno(pr, None)
        if c:
            s.sn.append_color(c, R(x, y, w, h))
        c, g = s.linea(pr, None, .75)
        if c:
            q = Gsk.RoundedRect()
            q.init_from_rect(R(x, y, w, h), 0)
            s.sn.append_border(q, [g] * 4, [c] * 4)

    # partes
    def dibujar(s, x, y, w, h):
        d = s.d
        s.caja(d['pr'], x, y, w, h)
        m = max(min(w, h) * .03, 3)
        x, y, w, h = x + m, y + m, w - 2 * m, h - 2 * m
        if d['titulo']:
            f = s.letra(d['titulo_e'], {**s.base, 'sz': s.base['sz'] * 1.2, 'b': True})
            l = s.composicion(d['titulo'], f, w, 2, True)
            s.poner(l, x + w / 2, y, f['color'], .5)
            alto = s.medida(l)[1] + m
            y, h = y + alto, h - alto
        if d['leyenda']:
            x, y, w, h = s.leyenda(x, y, w, h, m)
        if w < 20 or h < 20:
            return
        (s.pastel if d['tipo'] == 'pastel' else s.ejes)(x, y, w, h)

    def leyenda(s, x, y, w, h, m):
        """Dibuja la leyenda y devuelve la caja que queda libre."""
        d = s.d
        f = s.letra(d['leyenda_e'].find(qn('c:txPr')), s.base)
        if d['varia']:
            l = [(c, s.color(d['series'][0], i)) for i, c in enumerate(d['cat'])]
        elif d['tipo'] == 'lineas':
            l = [(q['nombre'], s.linea(q['pr'], s.acento(q['i']), 2.25)[0]) for q in d['series']]
        else:
            l = [(q['nombre'], s.relleno(q['pr'], s.acento(q['i']))) for q in d['series']]
        l = [e for i, e in enumerate(l) if i not in d['fuera']]
        if not l:
            return x, y, w, h
        lado, esp = f['sz'] * .7, f['sz'] * .5
        lado_a_lado = d['leyenda'] in ('t', 'b')
        tope = (w if lado_a_lado else w * .38) - lado - esp
        ls = [(s.composicion(t, f, min(s.ancho(t, f) + 1, tope)), c) for t, c in l]
        alto = max(s.medida(q)[1] for q, _ in ls) * 1.15
        if lado_a_lado:
            filas, usado = [[]], 0
            for q, c in ls:
                a = lado + esp + s.medida(q)[0]
                if filas[-1] and usado + a > w:
                    filas.append([])
                    usado = 0
                filas[-1].append((q, c, a))
                usado += a + esp * 2.5
            filas = filas[:max(int(h * .4 / alto), 1)]
            total = alto * len(filas)
            fy = y if d['leyenda'] == 't' else y + h - total
            for fila_ in filas:
                fx = x + (w - sum(a for _, _, a in fila_) - esp * 2.5 * (len(fila_) - 1)) / 2
                for q, c, a in fila_:
                    s.clave(fx, fy + alto / 2, lado, c)
                    s.poner(q, fx + lado + esp, fy + alto / 2, f['color'], 0, .5)
                    fx += a + esp * 2.5
                fy += alto
            return (x, y + total + m, w, h - total - m) if d['leyenda'] == 't' else (x, y, w, h - total - m)
        ls = ls[:max(int(h / alto), 1)]
        ancho = lado + esp + max(s.medida(q)[0] for q, _ in ls)
        fx = x if d['leyenda'] == 'l' else x + w - ancho
        fy = y if d['leyenda'] == 'tr' else y + (h - alto * len(ls)) / 2
        for q, c in ls:
            s.clave(fx, fy + alto / 2, lado, c)
            s.poner(q, fx + lado + esp, fy + alto / 2, f['color'], 0, .5)
            fy += alto
        return (x + ancho + m * 1.5 if d['leyenda'] == 'l' else x), y, w - ancho - m * 1.5, h

    def clave(s, x, cy, lado, c):
        if c is None:
            return
        if s.d['tipo'] == 'lineas':
            s.sn.append_color(c, R(x, cy - 1, lado, 2))
        else:
            s.sn.append_color(c, R(x, cy - lado / 2, lado, lado))

    def valor(s, v, formato):
        import formulas as F
        try:
            return F.formatear(v, formato or 'General').strip()
        except Exception:          # un formato raro no debe impedir ver la gráfica
            return '%g' % v

    def etiqueta(s, serie, i, parte=None):
        """Texto de la etiqueta de datos del punto i; `parte` es su fracción del total."""
        e, v = serie['et'], serie['v'][i]
        r = [s.d['cat'][i]] if e['cat'] else []
        r += [serie['nombre']] if e['ser'] else []
        r += [s.valor(v, e['formato'] or serie['formato'])] if e['val'] else []
        r += [s.valor(parte, e['formato'] if e['formato'] and '%' in e['formato'] else '0%')] if e['pct'] and parte is not None else []
        return '\n'.join(r)

    def claro(s, c):
        return c is not None and .3 * c.red + .59 * c.green + .11 * c.blue > .6

    def pastel(s, x, y, w, h):
        d = s.d
        r0 = min(w, h) / 2 * .96
        cx, cy = x + w / 2, y + h / 2
        n = len(d['series'])
        dentro = r0 * d['agujero']
        etiquetas = []
        for j, q in enumerate(d['series']):
            tot = sum(abs(v) for v in q['v'] if v)
            if not tot:
                continue
            ra, rb = dentro + (r0 - dentro) * j / n, dentro + (r0 - dentro) * (j + 1) / n
            a = math.radians(d['giro'] - 90)
            for i, v in enumerate(q['v']):
                if not v:
                    continue
                b = a + 2 * math.pi * abs(v) / tot
                camino = s.rebanada(cx, cy, ra, rb, a, b)
                c = s.color(q, i)
                if c:
                    s.sn.append_fill(camino, Gsk.FillRule.EVEN_ODD, c)
                pr = q['pts'].get(i)
                borde, g = s.linea(pr if pr is not None else q['pr'], None, .75)
                if borde and g:
                    s.sn.append_stroke(camino, Gsk.Stroke.new(g), borde)
                if q['et']:
                    etiquetas.append((q, i, abs(v) / tot, (a + b) / 2, (ra + rb) / 2 if ra else rb * .68, c))
                a = b
        for q, i, parte, ang, r, c in etiquetas:
            f = s.letra(q['et']['e'].find(qn('c:txPr')), {**s.base, 'color': s.tinta if s.claro(c) else rgba('FFFFFF')})
            l = s.composicion(s.etiqueta(q, i, parte), f, centro=True)
            s.poner(l, cx + r * math.cos(ang), cy + r * math.sin(ang), f['color'], .5, .5)

    @staticmethod
    def rebanada(cx, cy, ra, rb, a, b):
        """Camino de una rebanada (o de un pedazo de anillo) entre los ángulos a y b."""
        n = max(int((b - a) / .035), 2)
        arco = lambda r, i: (cx + r * math.cos(a + (b - a) * i / n), cy + r * math.sin(a + (b - a) * i / n))
        entera = b - a > 2 * math.pi - 1e-6
        p = Gsk.PathBuilder.new()
        p.move_to(*arco(rb, 0))
        for i in range(1, n + 1):
            p.line_to(*arco(rb, i))
        if ra > 0:
            if entera:
                p.close()
                p.move_to(*arco(ra, n))
            for i in range(0 if not entera else 1, n + 1):
                p.line_to(*arco(ra, n - i))
        elif not entera:
            p.line_to(cx, cy)
        p.close()
        return p.to_path()

    def ejes(s, x, y, w, h):
        d = s.d
        hor, ex, ey = d['horizontal'] and d['tipo'] == 'barras', d['x'], d['y']
        letra = lambda e: s.letra(e['e'].find(qn('c:txPr')) if e['e'] is not None else None, s.base)
        fx, fy = letra(ex), letra(ey)
        for e in (ex, ey):          # títulos de los ejes: el de la izquierda va de lado
            if not e['ver'] or not e['titulo']:
                continue
            abajo = (e is ex) != hor
            f = s.letra(e['e'].find(qn('c:title')), {**s.base, 'b': True})
            l = s.composicion(e['titulo'], f, w if abajo else h, 1, True)
            a = s.medida(l)[1] + 3
            if abajo:
                s.poner(l, x + w / 2, y + h - a + 3, f['color'], .5)
                h -= a
            else:
                s.poner(l, x + a / 2, y + h / 2, f['color'], .5, .5, -90)
                x, w = x + a, w - a
        ver_x, ver_y = ex['ver'] and ex['letras'], ey['ver'] and ey['letras']
        cat, n = d['cat'], len(d['cat'])
        marcas, a, z = escala(d, int(w / (fy['sz'] * 4.5)) if hor else int(h / (fy['sz'] * 2.4)))
        pct = d['grupo'] == 'percentStacked'
        formato = ey['formato'] or ('0%' if pct else d['series'][0]['formato'])
        letreros = [s.valor(v, '0%' if pct and formato == 'General' else formato) for v in marcas]
        alto_x, alto_y = s.medida(s.composicion('Ág', fx))[1], s.medida(s.composicion('Ág', fy))[1]
        # lugar de las letras de los ejes
        if hor:
            izq = min(max(s.ancho(c, fx) for c in cat[:200]) + 5, w * .4) if ver_x else 0
            abajo = alto_y + 3 if ver_y else 0
        else:
            izq = max(s.ancho(e, fy) for e in letreros) + 5 if ver_y else 0
            banda = (w - izq) / n
            lineas = 2 if n <= 60 and any(' ' in c and s.ancho(c, fx) > banda - 3 for c in cat) else 1
            abajo = alto_x * lineas + 3 if ver_x else 0
        arriba = alto_y / 2 if ver_y and not hor else 0
        der = s.ancho(letreros[-1], fy) / 2 if ver_y and hor else 0
        x, y, w, h = x + izq, y + arriba, w - izq - der, h - abajo - arriba
        if w < 5 or h < 5:
            return
        s.caja(d['area_pr'], x, y, w, h)

        def V(v):
            """Lugar de un valor en su eje, sin salirse del área."""
            q = (min(max(v, a), z) - a) / (z - a)
            q = 1 - q if ey['al_reves'] else q
            return x + q * w if hor else y + (1 - q) * h
        for v, t in zip(marcas, letreros):
            if ey['rejilla'] is not None:
                c, g = s.linea(ey['rejilla'].find(qn('c:spPr')), s.tenue(.15), .75)
                if c:
                    s.trazo([(V(v), y), (V(v), y + h)] if hor else [(x, V(v)), (x + w, V(v))], c, g)
            if ver_y:
                l = s.composicion(t, fy)
                s.poner(l, V(v) if hor else x - 5, y + h + 3 if hor else V(v), fy['color'], .5 if hor else 1, 0 if hor else .5)
        largo = h if hor else w
        banda = largo / n
        # las categorías de las barras acostadas van de abajo hacia arriba, como en PowerPoint
        C = lambda i: (y + (i + .5 if ex['al_reves'] else n - i - .5) * banda) if hor else x + (n - i - .5 if ex['al_reves'] else i + .5) * banda
        (s.barras if d['tipo'] == 'barras' else s.lineas)(C, V, banda, hor, a, z)
        if ex['ver']:
            c, g = s.linea(ex['e'].find(qn('c:spPr')), s.tenue(.45), .75)
            cero = V(0)
            s.trazo([(cero, y), (cero, y + h)] if hor else [(x, cero), (x + w, cero)], c, g)
        if ver_x:
            if hor:
                salto = max(math.ceil(alto_x / banda), 1)
                for i in range(0, n, salto):
                    s.poner(s.composicion(cat[i], fx, min(s.ancho(cat[i], fx) + 1, izq - 4)), x - 5, C(i), fx['color'], 1, .5)
            else:
                ancho = max(s.ancho(c, fx) for c in cat[:200])
                salto = 1 if ancho + 3 <= banda or banda > fx['sz'] * 3 else math.ceil((min(ancho, w * .3) + 6) / banda)
                for i in range(0, n, salto):
                    s.poner(s.composicion(cat[i], fx, banda * salto - 3, lineas, True), C(i), y + h + 3, fx['color'], .5)

    def barras(s, C, V, banda, hor, a, z):
        d, juntas = s.d, s.d['grupo'] in ('stacked', 'percentStacked')
        k = 1 if juntas else len(d['series'])
        paso = 1 - min(max(d['encima'], -100), 100) / 100          # distancia entre barras vecinas, en anchos de barra
        g = banda / (1 + (k - 1) * paso + d['hueco'] / 100)
        etiquetas = []
        for i in range(len(d['cat'])):
            total = sum(abs(q['v'][i] or 0) for q in d['series'])
            mas, menos = 0, 0
            for j, q in enumerate(d['series']):
                v = q['v'][i]
                if v is None:
                    continue
                t = v / total if d['grupo'] == 'percentStacked' and total else v
                base = (mas if t >= 0 else menos) if juntas else 0
                if t >= 0:
                    mas += t
                else:
                    menos += t
                p, r = sorted((V(base), V(base + t)))
                j2 = 0 if juntas else j
                j2 = k - 1 - j2 if hor != d['x']['al_reves'] else j2
                o = C(i) - (1 + (k - 1) * paso) * g / 2 + j2 * g * paso
                caja_ = R(p, o, r - p, g) if hor else R(o, p, g, r - p)
                c = s.color(q, i)
                if c and r > p:
                    s.sn.append_color(c, caja_)
                pr = q['pts'].get(i)
                borde, grueso = s.linea(pr if pr is not None else q['pr'], None, .75)
                if borde and r > p:
                    b = Gsk.RoundedRect()
                    b.init_from_rect(caja_, 0)
                    s.sn.append_border(b, [grueso] * 4, [borde] * 4)
                if q['et']:
                    etiquetas.append((q, i, t, V(base), V(base + t), o + g / 2, c))
        for q, i, t, v0, v1, o, c in etiquetas:
            dentro = juntas or q['et']['pos'] in ('ctr', 'inEnd', 'inBase')
            f = s.letra(q['et']['e'].find(qn('c:txPr')), {**s.base, 'color': rgba('FFFFFF') if dentro and not s.claro(c) else s.tinta})
            l = s.composicion(s.etiqueta(q, i), f, centro=True)
            medio, sale = (v0 + v1) / 2, 3 if v1 >= v0 else -3
            if hor:
                s.poner(l, medio if dentro else v1 + sale, o, f['color'], .5 if dentro else 0 if sale > 0 else 1, .5)
            else:
                s.poner(l, o, medio if dentro else v1 + (3 if v1 > v0 else -2), f['color'], .5, .5 if dentro else 0 if v1 > v0 else 1)

    def lineas(s, C, V, banda, hor, a, z):
        d = s.d
        n = len(d['cat'])
        filas = [q['v'] for q in d['series']]
        if d['grupo'] in ('stacked', 'percentStacked'):
            cols = [_acumula(c) for c in zip(*filas)]
            if d['grupo'] == 'percentStacked':
                cols = [[v / (sum(abs(u or 0) for u in c) or 1) for v in ac] for c, ac in zip(zip(*filas), cols)]
            filas = [list(f) for f in zip(*cols)]
        for q, v in zip(d['series'], filas):
            c, g = s.linea(q['pr'], s.acento(q['i']), 2.25)
            tramo, pts = [], []
            for i in range(n + 1):          # un dato que falta corta la línea
                if i < n and v[i] is not None:
                    tramo.append((C(i), V(v[i])))
                    pts.append((i, *tramo[-1]))
                    continue
                s.trazo(tramo, c, g, q['suave'])
                tramo = []
            solos = {p for p in pts if (p[0] == 0 or v[p[0] - 1] is None) and (p[0] == n - 1 or v[p[0] + 1] is None)}
            pr = q['marca_e'].find(qn('c:spPr')) if q['marca_e'] is not None else None
            punto = s.relleno(pr, c or s.acento(q['i']))
            r = (_num(q['marca_e'], 'size', 5) if q['marca_e'] is not None else 5) / 2
            for p in pts if q['marca'] != 'none' else solos:
                s.punto(p[1], p[2], r, q['marca'], punto)
            for i, px, py in pts if q['et'] else ():
                f = s.letra(q['et']['e'].find(qn('c:txPr')), s.base)
                s.poner(s.composicion(s.etiqueta(q, i), f, centro=True), px, py - r - 2, f['color'], .5, 1)

    def punto(s, x, y, r, forma, c):
        if c is None:
            return
        b = Gsk.PathBuilder.new()
        if forma == 'diamond':
            r *= 1.2
            b.move_to(x, y - r)
            for u, v in ((r, 0), (0, r), (-r, 0)):
                b.line_to(x + u, y + v)
            b.close()
        elif forma == 'triangle':
            b.move_to(x, y - r)
            b.line_to(x + r, y + r)
            b.line_to(x - r, y + r)
            b.close()
        elif forma == 'square':
            b.add_rect(R(x - r, y - r, 2 * r, 2 * r))
        else:
            b.add_circle(P(x, y), r)
        s.sn.append_fill(b.to_path(), Gsk.FillRule.WINDING, c)


def dibujar(sn, espacio, t, widget, familias, caja_, guardados):
    """Dibuja la gráfica en caja_ = (x, y, w, h). False si no es de un tipo conocido o algo de ella no se entiende.
    `guardados` conserva los dibujos hechos: la app no cambia los datos, así que solo dependen del tamaño y del tema."""
    x, y, w, h = caja_
    clave = (id(espacio), round(w, 2), round(h, 2), tuple(t.c.items()), tuple(t.mapa.items()), tuple(t.f.items()))
    if clave not in guardados:
        if len(guardados) > 300:
            guardados.clear()
        guardados[clave] = (_nodo(espacio, t, widget, familias, w, h), espacio)          # con el espacio vivo, su id no se repite
    nodo = guardados[clave][0]
    if nodo is None:
        return False
    sn.save()
    sn.translate(P(x, y))
    sn.push_clip(R(0, 0, w, h))
    sn.append_node(nodo)
    sn.pop()
    sn.restore()
    return True


def _nodo(espacio, t, widget, familias, w, h):
    try:
        d = leer(espacio)
        if not d:
            return None
        aparte = Gtk.Snapshot.new()          # si algo falla a medias, no deja sin cerrar el dibujo de la diapositiva
        Dibujo(aparte, d, t, widget, familias).dibujar(0, 0, w, h)
        return aparte.to_node()
    except (AttributeError, ValueError, KeyError, TypeError, IndexError, ZeroDivisionError, OverflowError):
        return None
