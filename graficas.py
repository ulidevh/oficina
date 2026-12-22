"""Gráficas de las hojas: crearlas con openpyxl, leer sus datos y dibujarlas con GtkSnapshot."""
import math
from comun import *
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.chart.series import DataPoint
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor, TwoCellAnchor
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.utils import column_index_from_string as num_col
import formulas as F
# Orden fijo y validado para daltonismo en claro y oscuro
CLARO = '257DE0 F47230 00B894 F2A600 EE7FAC 008A17 6A4CE2 EC4647'.split(); OSCURO = '338CED E76624 00A888 D28E05 E24D8B 0AAC23 9887EF EB6263'.split()
EMU = 9525
def R(x, y, w, h): return Graphene.Rect().init(x, y, w, h)
def P(x, y): return Graphene.Point().init(x, y)


def crear(l, h, r, tipo):
    """Gráfica con el rango (fila1, col1, fila2, col2); detecta encabezados y la columna de nombres."""
    a, b, c, d = r; num = lambda f, k: isinstance(l.valor(h, f, k)[0], (int, float)) and not isinstance(l.valor(h, f, k)[0], bool)
    nombres = d > b and (not all(num(f, b) or l.valor(h, f, b)[0] is None for f in range(a + 1, c + 1)) or F.es_fecha(h.cell(min(a + 1, c), b).number_format)); k1 = b + 1 if nombres else b
    cols = [k for k in range(k1, d + 1) if any(num(f, k) and not F.es_fecha(h.cell(f, k).number_format) for f in range(a + 1 if c > a else a, c + 1))]
    if not cols: return None
    titulos = c > a and not any(num(a, k) for k in cols)
    if tipo == 'pastel': cols = cols[:1]
    g = {'barras': BarChart, 'lineas': LineChart, 'pastel': PieChart}[tipo]()
    for k in cols[:8]: g.add_data(Reference(h, min_col=k, min_row=a, max_row=c), titles_from_data=titulos)
    f0 = a + 1 if titulos else a
    if nombres: g.set_categories(Reference(h, min_col=b, min_row=f0, max_row=c))
    if tipo == 'pastel':
        for i in range(min(c - f0 + 1, 8)): p = DataPoint(idx=i); p.graphicalProperties.solidFill = CLARO[i]; g.series[0].data_points.append(p)
    else:
        g.x_axis.delete = g.y_axis.delete = False
        for i, s in enumerate(g.series):
            if tipo == 'lineas': s.graphicalProperties.line.solidFill = CLARO[i]; s.graphicalProperties.line.width = 19050; s.smooth = False
            else: s.graphicalProperties.solidFill = CLARO[i]
        if len(g.series) < 2: g.legend = None
    return g


def rect(v, anc):
    """Posición de un ancla en pixeles de la ventana: v es la Rejilla."""
    z = v.pag.escala; d = anc._from; x, y = v.x(d.col + 1) + (d.colOff or 0) / EMU * z, v.y(d.row + 1) + (d.rowOff or 0) / EMU * z
    if isinstance(anc, TwoCellAnchor): t = anc.to; return x, y, v.x(t.col + 1) + (t.colOff or 0) / EMU * z - x, v.y(t.row + 1) + (t.rowOff or 0) / EMU * z - y
    return x, y, anc.ext.width / EMU * z, anc.ext.height / EMU * z


def ancla(v, x, y, w, h):
    f, c = v.celda_en(max(x, v.mf), max(y, v.mc)); z = v.pag.escala
    return OneCellAnchor(_from=AnchorMarker(col=c - 1, row=f - 1, colOff=int(max(x - v.x(c), 0) / z * EMU), rowOff=int(max(y - v.y(f), 0) / z * EMU)), ext=XDRPositiveSize2D(int(w / z * EMU), int(h / z * EMU)))


def _celdas(l, h, ref):
    """Celdas (hoja, fila, col) de una referencia, sin las filas escondidas."""
    if not ref or ',' in ref: return []
    _, n, c = F.partir_ref(ref)
    try: h = l.w[l.m.hoja(n)] if n else h
    except F.ErrorF: return []
    a, b, d, e = F.limites(c); a, b, d, e = l.m.acotar(h.title, (a, b, d, e))
    return [(h, f, k) for f in range(a, d + 1) for k in range(b, e + 1) if not (f in h.row_dimensions and h.row_dimensions[f].hidden)][:2000]


def datos(l, h, g):
    """(tipo, título, categorías, [(nombre, valores)], formato) o None si es de un tipo que no dibujamos."""
    n = type(g).__name__; tipo = {'BarChart': 'barras', 'LineChart': 'lineas', 'AreaChart': 'lineas', 'PieChart': 'pastel', 'DoughnutChart': 'pastel'}.get(n)
    if not tipo or len(getattr(g, '_charts', [g])) > 1 or getattr(g, 'grouping', None) in ('stacked', 'percentStacked') or tipo == 'barras' and g.barDir == 'bar': return None
    sr, cat, fmt = [], [], 'General'
    for i, s in enumerate(g.series):
        ref = s.val.numRef.f if s.val is not None and s.val.numRef is not None else None; cs = _celdas(l, h, ref); v = [l.valor(*q)[0] for q in cs]; v = [x if isinstance(x, (int, float)) and not isinstance(x, bool) else None for x in v]
        if cs and fmt == 'General' and cs[0][1:] in cs[0][0]._cells: fmt = cs[0][0]._cells[cs[0][1:]].number_format
        t = s.tx; nom = ' '.join(l.texto(*q) for q in _celdas(l, h, t.strRef.f)) if t is not None and t.strRef is not None else t.v if t is not None and t.v else 'Serie %d' % (i + 1); sr.append((nom, v))
        if s.cat is not None and not cat: r = s.cat.strRef or s.cat.numRef; cat = [l.texto(*q) for q in _celdas(l, h, r.f)] if r is not None else []
    n = max((len(v) for _, v in sr), default=0); cat = (cat + [str(i + 1) for i in range(len(cat), n)])[:n]; ti = ''
    try: ti = ''.join(r.t for p in g.title.tx.rich.p for r in p.r or ())
    except (AttributeError, TypeError): pass
    return tipo, ti or (sr[0][0] if len(sr) == 1 else ''), cat, sr, fmt


def _marcas(a, z, n=5):
    if a == z: z = a + 1
    p = 10 ** math.floor(math.log10((z - a) / n)); p = next(p * k for k in (1, 2, 2.5, 5, 10) if (z - a) / (p * k) <= n); i = math.floor(a / p + 1e-9); r = [i * p]
    while r[-1] < z - 1e-9 * p: i += 1; r.append(i * p)
    return r


def _corto(v, fmt, gran):
    m = '$' if '$' in (fmt or '') else ''
    if '%' in (fmt or ''): return '%g%%' % round(v * 100, 6)
    s, v = '-' if v < 0 else '', abs(v)
    if gran >= 1e6: return s + m + '%gM' % round(v / 1e6, 3) if v else m + '0'
    if gran >= 1e4: return s + m + '%gK' % round(v / 1e3, 3) if v else m + '0'
    return s + m + ('{:,.0f}'.format(v) if v == int(v) else '%g' % round(v, 6))


def dibujar(v, sn, g, caja_, elegida):
    """Dibuja la gráfica en caja_=(x, y, w, h). Devuelve [(rectángulo, texto de ayuda)]."""
    x, y, w, h = caja_; papel = getattr(v, 'papel', False); osc = oscuro() and not papel; sup = rgba('26262A' if osc else 'FFFFFF'); tinta, suave, raya = rgba('EFEFEF' if osc else '191919'), rgba('A8A8A8' if osc else '666666'), rgba('FFFFFF' if osc else '000000'); raya.alpha = .12
    pal = [rgba(c) for c in (OSCURO if osc else CLARO)]; ac = acento('.xlsx'); q = Gsk.RoundedRect(); q.init_from_rect(R(x, y, w, h), 8); som = rgba('000000'); som.alpha = .12
    if not papel: sn.append_outset_shadow(q, som, 0, 1, 0, 4)
    sn.push_rounded_clip(q); sn.append_color(sup, R(x, y, w, h)); ay = []
    def txt(t, px, py, al=0, c=suave, tam=9, neg=False, ancho=None):
        l = v.create_pango_layout(t); d = v.get_pango_context().get_font_description().copy(); d.set_size(int(tam * Pango.SCALE)); d.set_weight(Pango.Weight.BOLD if neg else Pango.Weight.NORMAL); l.set_font_description(d)
        if ancho: l.set_width(int(max(ancho, 10) * Pango.SCALE)); l.set_ellipsize(Pango.EllipsizeMode.END); l.set_height(-1)
        a, b = l.get_pixel_size()
        if px is not None: sn.save(); sn.translate(P(int(px - a * al), int(py))); sn.append_layout(l, c); sn.restore()
        return a, b
    d = datos(v.l, v.h, g); col = lambda n, i: pal[i] if i < 8 else suave
    if not d or not d[3] or not any(z is not None for _, s in d[3] for z in s): txt('Gráfica sin datos' if d else 'Esta gráfica se ve en Excel o LibreOffice', x + w / 2, y + h / 2 - 8, .5)
    elif w > 90 and h > 70:
        tipo, ti, cat, sr, fmt = d; top = y + 12
        if ti: top += txt(ti, x + 14, top, c=tinta, tam=10.5, neg=True, ancho=w - 28)[1] + 8
        nf = fmt if fmt not in ('General', '@') else '#,##0.##'; bien = lambda z: F.formatear(z, nf).rstrip('.') if z is not None else '—'; bot = y + h - 12
        if tipo == 'pastel':
            ps = [(c, z) for c, z in zip(cat, sr[0][1]) if z and z > 0]
            if len(ps) > 8: ps = ps[:7] + [('Otros', sum(z for _, z in ps[7:]))]
            tot = sum(z for _, z in ps); lado = min(bot - top, w * .5); r = lado / 2; cx, cy = x + 16 + r, (top + bot) / 2; a = -math.pi / 2
            for i, (c, z) in enumerate(ps):
                b = a + 2 * math.pi * z / tot; pb = Gsk.PathBuilder.new(); pb.move_to(cx, cy); n = max(int((b - a) / .05), 2); [pb.line_to(cx + r * math.cos(a + (b - a) * j / n), cy + r * math.sin(a + (b - a) * j / n)) for j in range(n + 1)]; pb.close(); cam = pb.to_path()
                sn.append_fill(cam, Gsk.FillRule.WINDING, col(len(ps), i) if c != 'Otros' else suave)
                if len(ps) > 1: sn.append_stroke(cam, Gsk.Stroke.new(2), sup)
                a = b
            lx = cx + r + 18; alto = 20; ly = cy - min(len(ps), int((bot - top) / alto)) * alto / 2; ay.append((R(cx - r, cy - r, 2 * r, 2 * r), '\n'.join('%s: %s (%.0f%%)' % (c, bien(z), z / tot * 100) for c, z in ps)))
            for i, (c, z) in enumerate(ps):
                if ly + alto > bot + 4: break
                k = Gsk.RoundedRect(); k.init_from_rect(R(lx, ly + 4, 9, 9), 2); sn.push_rounded_clip(k); sn.append_color(col(len(ps), i) if c != 'Otros' else suave, R(lx, ly + 4, 9, 9)); sn.pop(); pw = txt('%.0f%%' % (z / tot * 100), x + w - 14, ly, 1, tinta)[0]; txt(c, lx + 15, ly, ancho=x + w - 14 - pw - 8 - lx - 15); ly += alto
        else:
            if len(sr) > 1:
                lx = x + 14
                for i, (n, _) in enumerate(sr[:8]):
                    a = txt(n, None, 0)[0]
                    if lx + a + 14 > x + w - 14 and lx > x + 14: lx = x + 14; top += 17
                    k = Gsk.RoundedRect(); k.init_from_rect(R(lx, top + 4, 9, 9), 2); sn.push_rounded_clip(k); sn.append_color(pal[i], R(lx, top + 4, 9, 9)); sn.pop(); txt(n, lx + 13, top, ancho=w - 40); lx += a + 28
                top += 24
            todos = [z for _, s in sr for z in s if z is not None]; mn, mx = min(todos), max(todos); mn = min(mn, 0) if tipo == 'barras' or mn > 0 and mn < mx * .6 else mn; mx = max(mx, 0) if tipo == 'barras' else mx; ms = _marcas(mn, mx, max(int((bot - top) / 38), 2)); mn, mx = ms[0], ms[-1]; gran = max(abs(mn), abs(mx)); et = [_corto(m, fmt, gran) for m in ms]
            izq = x + 14 + max(txt(e, None, 0)[0] for e in et) + 8; der = x + w - 14; pie = bot - 18; Y = lambda z: pie - (z - mn) / (mx - mn) * (pie - top - 4); n = max(len(cat), 1); banda = (der - izq) / n
            for m, e in zip(ms, et): txt(e, izq - 8, Y(m) - 8, 1); g_ = raya.copy(); g_.alpha = .3 if m == 0 else .12; sn.append_color(g_, R(izq, int(Y(m)), der - izq, 1))
            an = max((txt(c, None, 0)[0] for c in cat[:60]), default=10) + 10; salto = 1 if an <= banda or banda > 46 else max(math.ceil(an / banda), 1)
            for i in range(0, n, salto): txt(cat[i], None, 0); a = min(txt(cat[i], None, 0)[0], banda * salto - 6); txt(cat[i], izq + banda * (i + .5) - a / 2, pie + 3, ancho=a + 1)
            for i in range(n): ay.append((R(izq + banda * i, top, banda, pie - top + 18), cat[i] + '\n' + '\n'.join(('%s: %s' % (m, bien(s[i] if i < len(s) else None)) if len(sr) > 1 else bien(s[i] if i < len(s) else None)) for m, s in sr)))
            if tipo == 'barras':
                k = min(len(sr), 8); gr = max(min((banda * .72 - 2 * (k - 1)) / k, 24), 1)
                for j, (_, s) in enumerate(sr[:8]):
                    for i, z in enumerate(s[:n]):
                        if not z: continue
                        bx = izq + banda * (i + .5) - (k * gr + 2 * (k - 1)) / 2 + j * (gr + 2); a, b = sorted((Y(z), Y(0))); rr = Graphene.Size().init(*[min(4, gr / 2, (b - a))] * 2); ce = Graphene.Size().init(0, 0); q2 = Gsk.RoundedRect(); q2.init(R(bx, a, gr, max(b - a, 1)), *((rr, rr, ce, ce) if z > 0 else (ce, ce, rr, rr)))
                        sn.push_rounded_clip(q2); sn.append_color(pal[j], R(bx, a, gr, max(b - a, 1))); sn.pop()
            else:
                for j, (_, s) in enumerate(sr[:8]):
                    pb, dentro, pts = Gsk.PathBuilder.new(), False, []
                    for i, z in enumerate(s[:n]):
                        if z is None: dentro = False; continue
                        px, py = izq + banda * (i + .5), Y(z); (pb.line_to if dentro else pb.move_to)(px, py); dentro = True; pts.append((px, py))
                    st = Gsk.Stroke.new(2); st.set_line_join(Gsk.LineJoin.ROUND); st.set_line_cap(Gsk.LineCap.ROUND); sn.append_stroke(pb.to_path(), st, pal[j])
                    for px, py in (pts if n <= 12 else pts[-1:]):
                        for ra, c in ((6, sup), (4, pal[j])): k = Gsk.RoundedRect(); k.init_from_rect(R(px - ra, py - ra, 2 * ra, 2 * ra), ra); sn.push_rounded_clip(k); sn.append_color(c, R(px - ra, py - ra, 2 * ra, 2 * ra)); sn.pop()
    sn.pop(); k = raya.copy(); k.alpha = .15; sn.append_border(q, [1] * 4, [k] * 4)
    if elegida:
        q.init_from_rect(R(x - 1, y - 1, w + 2, h + 2), 9); sn.append_border(q, [2] * 4, [ac] * 4); k = Gsk.RoundedRect(); k.init_from_rect(R(x + w - 6, y + h - 6, 12, 12), 6); sn.push_rounded_clip(k); sn.append_color(rgba('FFFFFF'), R(x + w - 6, y + h - 6, 12, 12)); sn.pop(); sn.append_border(k, [2] * 4, [ac] * 4)
    return ay
