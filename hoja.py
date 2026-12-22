"""Página de hoja de cálculo (.xlsx): cuadrícula dibujada con GtkSnapshot."""
import bisect, csv, io, math, re
from weakref import ref
from comun import *
from gi.repository import Gio, GLib, Pango
import formulas as F
import ayuda_formulas as A
import estructura as E
import graficas as G
import reglas as Q
import dialogos_hoja as DH
import csv_oficina
from openpyxl.comments import Comment
from libro import MAXC, MAXF, Libro, MergedCell, NoSePuede, copy, letra, num_col, openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

FORMATOS = [('General', 'General'), ('Número', '#,##0.00'), ('Moneda', '"$"#,##0.00'), ('Porcentaje', '0%'), ('Fecha', 'dd/mm/yyyy'), ('Texto', '@')]
BORDES = [('Todos', 'todos'), ('Contorno', 'contorno'), ('Solo abajo', 'abajo'), ('Sin bordes', None)]


def R(x, y, w, h): return Graphene.Rect().init(x, y, w, h)
def P(x, y): return Graphene.Point().init(x, y)


class Eje:
    """Posiciones de filas o columnas: tamaño normal más excepciones."""
    def __init__(s, base, esp, n):
        s.base, s.n = base, n; s.k = sorted(esp); s.t = [esp[k] for k in s.k]; s.ac = [0]
        for t in s.t: s.ac.append(s.ac[-1] + t - base)
    def pos(s, i): return (i - 1) * s.base + s.ac[bisect.bisect_left(s.k, i)]
    def tam(s, i):
        j = bisect.bisect_left(s.k, i); return s.t[j] if j < len(s.k) and s.k[j] == i else s.base
    def en(s, p):
        a, z = 1, s.n
        while a < z:
            m = (a + z + 1) // 2
            if s.pos(m) <= p: a = m
            else: z = m - 1
        while a < s.n and s.tam(a) == 0: a += 1
        return a


class Rejilla(Gtk.Widget, Gtk.Scrollable):
    __gtype_name__ = 'OficinaRejilla'
    hadjustment = GObject.Property(type=Gtk.Adjustment); vadjustment = GObject.Property(type=Gtk.Adjustment)
    hscroll_policy = GObject.Property(type=Gtk.ScrollablePolicy, default=Gtk.ScrollablePolicy.MINIMUM)
    vscroll_policy = GObject.Property(type=Gtk.ScrollablePolicy, default=Gtk.ScrollablePolicy.MINIMUM)

    def __init__(s, pag):
        super().__init__(focusable=True, hexpand=True, vexpand=True, overflow=Gtk.Overflow.HIDDEN)
        s.pag = pag; s.sel = (1, 1, 1, 1); s.act = (1, 1); s.ancla = (1, 1); s.memo = {}; s.arrastre = None; s.graf = None; s.fotos = {}; s.ayudas = []; s.brocha = None; s.medir(); s.adj = []; s.set_has_tooltip(True); s.connect('query-tooltip', s._ayuda)
        s.update_property([Gtk.AccessibleProperty.LABEL], ['Hoja de cálculo'])
        s.ed = Gtk.Text(visible=False); s.ed.add_css_class('editor-celda'); s.ed.set_parent(s)
        s.ed.connect('changed', lambda e: s._ed_cambio()); s.ed.connect('activate', lambda e: s.terminar(1, 0))
        k = Gtk.EventControllerKey(propagation_phase=Gtk.PropagationPhase.CAPTURE); k.connect('key-pressed', s._tecla_ed); s.ed.add_controller(k)
        s.connect('notify::hadjustment', s._ajustes); s.connect('notify::vadjustment', s._ajustes)
        k = Gtk.EventControllerKey(); s.im = Gtk.IMMulticontext(); k.set_im_context(s.im); s.im.set_client_widget(s)
        s.im.connect('commit', lambda i, t: s.editar(t)); k.connect('key-pressed', s._tecla); s.add_controller(k)
        if MAC: s._menu_edicion()
        g = Gtk.GestureDrag(button=1); g.connect('drag-begin', s._baja); g.connect('drag-update', s._mueve); g.connect('drag-end', s._sube); s.add_controller(g)
        g = Gtk.GestureClick(button=1); g.connect('pressed', s._doble); s.add_controller(g)
        g = Gtk.GestureClick(button=3); g.connect('pressed', s._menu); s.add_controller(g)
        m = Gtk.EventControllerMotion(); m.connect('motion', s._cursor); s.add_controller(m)
        f = Gtk.EventControllerFocus(); f.connect('enter', lambda *_: (s.im.focus_in(), s.queue_draw())); f.connect('leave', lambda *_: (s.im.focus_out(), s.queue_draw())); s.add_controller(f)
        al_cambiar_tema(s, s.refrescar)

    # ----- medidas -----
    @property
    def h(s): return s.pag.h
    @property
    def l(s): return s.pag.l

    def medir(s):
        z, h = s.pag.escala, s.pag.h; d = h.sheet_format; s.memo.clear(); s.unidas = {}
        for m in h.merged_cells.ranges:
            if m.max_row - m.min_row < 2000:
                for f in range(m.min_row, m.max_row + 1):
                    for c in range(m.min_col, min(m.max_col, m.min_col + 300) + 1): s.unidas[f, c] = (m.min_row, m.min_col, m.max_row, m.max_col)
        px = lambda w: int((w * 7 + 5) * z)
        cols, grupo = {}, None
        for k, x in h.column_dimensions.items():
            w = 0 if x.hidden else px(x.width) if x.width else None
            if w is None: continue
            if x.min and x.max and x.max - x.min >= 300: grupo = (x.min, w); continue
            cols[num_col(k)] = w
        filas = {k: 0 if x.hidden else int(x.height * 4 / 3 * z) for k, x in h.row_dimensions.items() if x.hidden or x.height}
        s.nf = min(MAXF, max(h.max_row + 60, s.sel[2] + 40, 200)); s.nc = min(MAXC, max(h.max_column + 12, s.sel[3] + 6, 30))
        s.C = Eje(px(d.defaultColWidth) if d.defaultColWidth else int(104 * z), cols, s.nc); s.F = Eje(int((d.defaultRowHeight or 15) * 4 / 3 * z) + 8, filas, s.nf)
        s.mf = max(38, int((len(str(s.nf)) * 8 + 18))); s.mc = 28
        p = h.freeze_panes; s.ff = s.fc = 1
        if p:
            m = re.match(r'([A-Z]+)(\d+)', p); s.ff, s.fc = int(m[2]), num_col(m[1])
        s.hf, s.wc = s.F.pos(s.ff), s.C.pos(s.fc)

    def refrescar(s):
        s.medir(); s.queue_allocate(); s.queue_draw()

    def _ajustes(s, *_):
        for a, i in s.adj: a.disconnect(i)
        s.adj = [(a, a.connect('value-changed', lambda *_: (s.queue_allocate(), s.queue_draw()))) for a in (s.hadjustment, s.vadjustment) if a]
        s.queue_allocate()

    def do_measure(s, o, f): return 120, 400, -1, -1

    def do_size_allocate(s, w, h, b):
        for a, t, v in ((s.hadjustment, s.C.pos(s.nc + 1), w - s.mf), (s.vadjustment, s.F.pos(s.nf + 1), h - s.mc)):
            if a: v = max(v, 1); a.configure(min(a.get_value(), max(t - v, 0)), 0, max(t, v), 60, v * .9, v)
        if s.ed.get_visible():
            x, y, cw, ch = s.rect(*s.act); n = s.ed.measure(Gtk.Orientation.HORIZONTAL, -1)[1]; cw = max(cw + 1, min(n + 12, w - x))
            m = s.ed.measure(Gtk.Orientation.VERTICAL, -1)[0]; s.ed.allocate(int(cw), int(max(ch + 1, m)), -1, Gsk.Transform().translate(P(x, y)))

    def sx(s): return s.hadjustment.get_value() if s.hadjustment else 0
    def sy(s): return s.vadjustment.get_value() if s.vadjustment else 0
    def x(s, c): return s.mf + s.C.pos(c) - (s.sx() if c >= s.fc else 0)
    def y(s, f): return s.mc + s.F.pos(f) - (s.sy() if f >= s.ff else 0)

    def rect(s, f, c):
        a, b, d, e = s.unidas.get((f, c), (f, c, f, c)); x, y = s.x(b), s.y(a)
        return x, y, s.C.pos(e + 1) - s.C.pos(b), s.F.pos(d + 1) - s.F.pos(a)

    def celda_en(s, x, y):
        px, py = x - s.mf, y - s.mc
        c = s.C.en(max(px, 0) if px < s.wc else px + s.sx()); f = s.F.en(max(py, 0) if py < s.hf else py + s.sy()); return f, c

    # ----- dibujo -----
    def _trazo(s, f, c):
        """(layout, ancho, alto, color, alineación, fondo) de una celda, con memoria."""
        k = (f, c)
        if k in s.memo: return s.memo[k]
        x = s.h._cells.get(k); r = None; regla = s.l.formato_de(s.h, f, c) or {}
        if x is None and regla.get('fondo'): r = (None, 0, 0, None, 'left', regla['fondo'], None, None, None, 0, False)
        if x is not None and not isinstance(x, MergedCell):
            t = s.l.texto(s.h, f, c); fon = s.l.color(x.fill.fgColor) if x.has_style and x.fill.patternType not in (None, 'none') else None
            fon = regla.get('fondo') or fon
            v, err, aqui = s.l.valor(s.h, f, c); l = w = h = col = None; al = 'left'
            if t:
                d = s.get_pango_context().get_font_description().copy(); q = x.font
                d.set_size(int((q.sz or 11) * s.pag.escala * Pango.SCALE))
                if (fam := familia(q.name, s.pag.familias)): d.set_family(fam)
                if regla.get('b', q.b): d.set_weight(Pango.Weight.BOLD)
                if regla.get('i', q.i) or not aqui: d.set_style(Pango.Style.ITALIC)
                l = s.create_pango_layout(t if len(t) < 2000 else t[:2000]); l.set_font_description(d); at = Pango.AttrList()
                if regla.get('u', q.u): at.insert(Pango.attr_underline_new(Pango.Underline.SINGLE))
                if regla.get('strike', q.strike): at.insert(Pango.attr_strikethrough_new(True))
                num = isinstance(v, (int, float)) and not isinstance(v, bool) or not isinstance(v, (str, bool, type(None)))
                if num: at.insert(Pango.attr_font_features_new('tnum'))
                l.set_attributes(at); a = x.alignment; al = a.horizontal if a.horizontal not in (None, 'general') else 'center' if isinstance(v, bool) or err else 'right' if num else 'left'
                cw = s.rect(f, c)[2] - 8
                if a.wrap_text or '\n' in t:
                    if a.wrap_text: l.set_width(int(max(cw, 8) * Pango.SCALE)); l.set_wrap(Pango.WrapMode.WORD_CHAR)
                    l.set_alignment({'center': Pango.Alignment.CENTER, 'right': Pango.Alignment.RIGHT}.get(al, Pango.Alignment.LEFT))
                w, h = l.get_pixel_size()
                if num and w > cw + 4:
                    if isinstance(v, float) and x.number_format == 'General':
                        for p in range(9, 0, -1):
                            l.set_text(F.general(float('%.*g' % (p, v))), -1); w, h = l.get_pixel_size()
                            if w <= cw + 4: break
                    if w > cw + 4: l.set_text('#' * max(int(cw / 9), 1), -1); w, h = l.get_pixel_size()
                col = s.l.color(q.color); col = None if col in ('000000', 'FFFFFF') and not fon else col
                col = regla.get('color') or col
                col = rgba(col, not fon) if col else rgba('241F31') if fon else None
                if err: col = rgba('C01C28', True)
            b = x.border; borde = [(l_, rgba(s.l.color(l_.color) or '000000') if s.l.color(l_.color) not in (None, '000000') else None) if l_ is not None and l_.style else None for l_ in (b.top, b.right, b.bottom, b.left)] if x.has_style else None
            r = (l, w, h, col, al, fon, borde if borde and any(borde) else None, x.alignment.vertical if x.has_style else None, x.alignment.wrap_text, x.alignment.textRotation or 0, x._comment is not None)
        if len(s.memo) > 12000: s.memo.clear()
        s.memo[k] = r; return r

    def _visibles(s, eje, a, z, n): 
        r = []; i = eje.en(a)
        while i <= n and eje.pos(i) < z:
            if eje.tam(i): r.append(i)
            i += 1
        return r

    def do_snapshot(s, sn):
        W, H = s.get_width(), s.get_height(); fg = s.get_color(); linea = fg.copy(); linea.alpha = .1; s.suave = fg.copy(); s.suave.alpha = .6
        sx, sy = s.sx(), s.sy(); ac = acento('.xlsx')
        fijas = [r for r in range(1, s.ff) if s.F.tam(r)]; cfijas = [c for c in range(1, s.fc) if s.C.tam(c)]
        fm = s._visibles(s.F, s.hf + sy, sy + H - s.mc, s.nf); cm = s._visibles(s.C, s.wc + sx, sx + W - s.mf, s.nc)
        for fs, cs, x0, y0, x1, y1 in ((fm, cm, s.mf + s.wc, s.mc + s.hf, W, H), (fijas, cm, s.mf + s.wc, s.mc, W, s.mc + s.hf),
                                       (fm, cfijas, s.mf, s.mc + s.hf, s.mf + s.wc, H), (fijas, cfijas, s.mf, s.mc, s.mf + s.wc, s.mc + s.hf)):
            if not fs or not cs or x1 <= x0 or y1 <= y0: continue
            sn.push_clip(R(x0, y0, x1 - x0, y1 - y0)); s._zona(sn, fs, cs, x0, y0, x1, y1, linea, fg, ac); sn.pop()
        for t, (x, y, w, h) in ((1, (s.mf + s.wc - 1, s.mc, 1, H)), (2, (s.mf, s.mc + s.hf - 1, W, 1))):
            if (s.fc if t == 1 else s.ff) > 1: g = fg.copy(); g.alpha = .3; sn.append_color(g, R(x, y, w, h))
        s.ayudas = []; sn.push_clip(R(s.mf, s.mc, max(W - s.mf, 0), max(H - s.mc, 0)))
        for o in [*s.h._images, *s.h._charts]:
            c = s.caja_de(o)
            if not c or c[0] > W or c[1] > H or c[0] + c[2] < s.mf or c[1] + c[3] < s.mc: continue
            if o in s.h._charts: s.ayudas += G.dibujar(s, sn, o, c, o is s.graf)
            elif (t := s.textura(o)): sn.append_scaled_texture(t, Gsk.ScalingFilter.TRILINEAR, R(*c))
        sn.pop()
        # encabezados
        d = s.get_pango_context().get_font_description().copy(); d.set_size(int(9 * Pango.SCALE)); a, b, c_, e = s.sel; l = s.create_pango_layout(''); l.set_font_description(d)
        def cab(t, x, y, w, h, on):
            if on: k = ac.copy(); k.alpha = .16; sn.append_color(k, R(x, y, w, h))
            l.set_text(t, -1); lw, lh = l.get_pixel_size(); sn.save(); sn.translate(P(int(x + (w - lw) / 2), int(y + (h - lh) / 2))); sn.append_layout(l, fg if on else s.suave); sn.restore()
        sn.push_clip(R(s.mf, 0, max(W - s.mf, 0), s.mc))
        for zona, x0 in ((cm, s.mf + s.wc), (cfijas, s.mf)):
            sn.push_clip(R(x0, 0, max(W - x0, 0), s.mc))
            for c in zona: cab(letra(c), s.x(c), 0, s.C.tam(c), s.mc, b <= c <= e); sn.append_color(linea, R(s.x(c) + s.C.tam(c) - 1, 5, 1, s.mc - 10))
            sn.pop()
        sn.pop()
        for zona, y0 in ((fm, s.mc + s.hf), (fijas, s.mc)):
            sn.push_clip(R(0, y0, s.mf, max(H - y0, 0)))
            for f in zona: cab(str(f), 0, s.y(f), s.mf, s.F.tam(f), a <= f <= c_)
            sn.pop()
        sn.append_color(linea, R(0, s.mc - 1, W, 1)); sn.append_color(linea, R(s.mf - 1, 0, 1, H))
        t = Gsk.PathBuilder.new(); t.move_to(s.mf - 6, s.mc - 16); t.line_to(s.mf - 6, s.mc - 6); t.line_to(s.mf - 16, s.mc - 6); t.close(); g = fg.copy(); g.alpha = .25; sn.append_fill(t.to_path(), Gsk.FillRule.WINDING, g)
        if s.ed.get_visible(): s.snapshot_child(s.ed, sn)

    def boton_filtro(s, f, c): x, y, w, h = s.x(c), s.y(f), s.C.tam(c), s.F.tam(f); return x + w - 21, y + max((h - 17) / 2, 0), 17, 17

    def boton_lista(s):
        """Zona de la flecha de la lista desplegable de la celda activa, o None."""
        d = Q.lista_en(s.h, *s.act)
        if d is None or d.showDropDown: return None
        x, y, w, h = s.rect(*s.act); n = min(17, w, h)
        return x + w - n - 2, y + h - n - max((min(h, 28) - n) / 2, 0), n, n

    def caja_de(s, o):
        a = o.anchor
        if isinstance(a, str): m = re.match(r'([A-Z]+)(\d+)', a); a = o.anchor = G.OneCellAnchor(_from=G.AnchorMarker(col=num_col(m[1]) - 1, row=int(m[2]) - 1), ext=G.XDRPositiveSize2D(int(o.width * 360000) if o in s.h._charts else int(o.width * 9525), int(o.height * 360000) if o in s.h._charts else int(o.height * 9525)))
        return (s.arrastre[1] if s.arrastre and s.arrastre[0] == 'graf' and o is s.graf and s.arrastre[1] else G.rect(s, a)) if hasattr(a, '_from') else None

    def textura(s, o):
        if id(o) not in s.fotos:
            try: s.fotos[id(o)] = Gdk.Texture.new_from_bytes(GLib.Bytes.new(o._data()))
            except Exception: s.fotos[id(o)] = None
        return s.fotos[id(o)]

    def graf_en(s, x, y):
        """(gráfica, en la esquina) bajo el puntero."""
        if x < s.mf or y < s.mc: return None, False
        for g in reversed(s.h._charts):
            c = s.caja_de(g)
            if c and g is s.graf and abs(c[0] + c[2] - x) < 10 and abs(c[1] + c[3] - y) < 10: return g, True
            if c and c[0] <= x <= c[0] + c[2] and c[1] <= y <= c[1] + c[3]: return g, False
        return None, False

    def _ayuda(s, w, x, y, tec, t):
        g = s.graf_en(x, y)[0]
        if g:
            m = next((a for r, a in reversed(s.ayudas) if r.contains_point(P(x, y))), None)
            if m: t.set_text(m)
            return bool(m)
        if x < s.mf or y < s.mc or tec: return False
        f, c = s.celda_en(x, y); q = s.h._cells.get((f, c)); m = [] if q is None or isinstance(q, MergedCell) else [z for z in (q._comment.text if q._comment else '', (q._hyperlink.target or '') + atajo('\nCtrl+clic para abrir') if q._hyperlink and q._hyperlink.target else '') if z]
        if not m: return False
        a = Gdk.Rectangle(); a.x, a.y, a.width, a.height = map(int, s.rect(f, c)); t.set_tip_area(a); t.set_text('\n\n'.join(m)); return True

    def _zona(s, sn, fs, cs, x0, y0, x1, y1, linea, fg, ac):
        for c in cs: sn.append_color(linea, R(s.x(c) + s.C.tam(c) - 1, y0, 1, y1 - y0))
        for f in fs: sn.append_color(linea, R(x0, s.y(f) + s.F.tam(f) - 1, x1 - x0, 1))
        base = s._base; textos, bordes, notas, vistas = [], [], [], set()
        izq = cs[0]
        for f in fs:
            lista = list(cs)
            for c in range(izq - 1, max(izq - 12, 0), -1):         # texto largo que viene de una columna oculta a la izquierda
                t = s._trazo(f, c)
                if t is not None and t[0]: lista.insert(0, c); break
            for c in lista:
                u = s.unidas.get((f, c)); k = u[:2] if u else (f, c)
                if u and k in vistas: continue
                t = s._trazo(*k)
                if u: vistas.add(k); x, y, w, h = s.rect(f, c); sn.append_color(base, R(x, y, w - 1, h - 1))
                elif t is None: continue
                else: x, y, w, h = s.x(c), s.y(f), s.C.tam(c), s.F.tam(f)
                if t is None: continue
                if t[5]: sn.append_color(rgba(t[5]), R(x, y, w, h))
                if t[10]: notas.append((x + w, y))
                if t[0]: textos.append((t, x, y, w, h, u, f, c))
                if t[6]: bordes.append((t[6], x, y, w, h))
        for t, x, y, w, h, u, f, c in textos:
            l, lw, lh, col, al, _, _, vert, wrap, rot, _ = t; cx, cw = x, w
            if 0 < rot <= 180:
                g = rot if rot <= 90 else 90 - rot; q = math.radians(abs(g)); bw, bh = lw * math.cos(q) + lh * math.sin(q), lw * math.sin(q) + lh * math.cos(q); ox = {'center': w / 2, 'right': w - bw / 2 - 4}.get(al, bw / 2 + 4); oy = {'top': bh / 2 + 2, 'center': h / 2}.get(vert, h - bh / 2 - 2)
                sn.push_clip(R(x, y, w, h)); sn.save(); sn.translate(P(x + ox, y + oy)); sn.rotate(-g); sn.translate(P(-lw / 2, -lh / 2)); sn.append_layout(l, col or fg); sn.restore(); sn.pop(); continue
            if lw > w - 8 and not u and not wrap:
                if al in ('left', 'center'):
                    j = c + 1
                    while cx + cw < x + lw + 8 and j <= s.nc and not (s._trazo(f, j) or (None,))[0] and (f, j) not in s.unidas: cw += s.C.tam(j); j += 1
                if al in ('right', 'center'):
                    j = c - 1
                    while cx > x + w - lw - 8 and j >= 1 and not (s._trazo(f, j) or (None,))[0] and (f, j) not in s.unidas: cx -= s.C.tam(j); cw += s.C.tam(j); j -= 1
                sn.append_color(base, R(x + w - 1, y, max(min(cx + cw, x + lw + 5) - x - w, 0), h - 1)) if al == 'left' and not t[5] else None
            tx = x + (w - lw) / 2 if al in ('center', 'centerContinuous') else x + w - lw - 5 if al == 'right' else x + 4
            if wrap: tx = x + 4
            ty = y + 2 if vert == 'top' else y + (h - lh) / 2 if vert == 'center' or lh <= h else y + h - lh - 1
            sn.push_clip(R(cx, y, cw, h)); sn.save(); sn.translate(P(int(tx), int(ty))); sn.append_layout(l, col or fg); sn.restore(); sn.pop()
        ft = s.l.rango_filtro(s.h)
        if ft and ft[0] in fs:
            act = s.l.filtros(s.h)
            for c in cs:
                if ft[1] <= c <= ft[3]:
                    x, y, w, h = s.boton_filtro(ft[0], c); q = Gsk.RoundedRect(); q.init_from_rect(R(x, y, w, h), 4); on = c in act; sn.push_rounded_clip(q); sn.append_color(ac if on else base, R(x, y, w, h)); sn.pop()
                    k = rgba('FFFFFF') if on else fg.copy(); k.alpha = .9 if on else .65
                    for i, l in enumerate((10, 6, 2)): sn.append_color(k, R(x + (w - l) / 2, y + 5 + i * 3, l, 1.5))
        for b, x, y, w, h in bordes:
            for q, r in zip(b, ((x - 1, y - 1, w + 1, 0), (x + w - 1, y - 1, 0, h + 1), (x - 1, y + h - 1, w + 1, 0), (x - 1, y - 1, 0, h + 1))):
                if q: g = {'medium': 2, 'thick': 3}.get(q[0].style, 1); sn.append_color(q[1] or fg, R(r[0], r[1], r[2] or g, r[3] or g))
        for x, y in notas: t = Gsk.PathBuilder.new(); t.move_to(x - 8, y); t.line_to(x - 1, y); t.line_to(x - 1, y + 7); t.close(); sn.append_fill(t.to_path(), Gsk.FillRule.WINDING, rgba('F2A600'))
        # selección
        a, b, c, d = s.sel; x, y = s.x(b), s.y(a); w, h = s.C.pos(min(d, s.nc) + 1) - s.C.pos(b), s.F.pos(min(c, s.nf) + 1) - s.F.pos(a)
        if b < s.fc <= d: w -= s.sx()
        if a < s.ff <= c: h -= s.sy()
        if (a, b) != (c, d) and (a, b, c, d) != s.unidas.get((a, b)):
            k = ac.copy(); k.alpha = .12; sn.append_color(k, R(x, y, w, h))
        r = Gsk.RoundedRect(); r.init_from_rect(R(x - 1, y - 1, w + 1, h + 1), 0); k = ac.copy(); k.alpha = 1 if s.has_focus() or s.ed.get_visible() else .6; sn.append_border(r, [2] * 4, [k] * 4)
        if (a, b) != (c, d): ax, ay, aw, ah = s.rect(*s.act); r.init_from_rect(R(ax, ay, aw - 1, ah - 1), 0); sn.append_border(r, [1] * 4, [k] * 4)
        z = s.boton_lista() if s.act[0] in fs and s.act[1] in cs else None
        if z:
            r.init_from_rect(R(*z), 4); sn.push_rounded_clip(r); sn.append_color(ac, R(*z)); sn.pop()
            mx, my = z[0] + z[2] / 2, z[1] + z[3] / 2
            t = Gsk.PathBuilder.new()
            t.move_to(mx - 4, my - 2)
            t.line_to(mx + 4, my - 2)
            t.line_to(mx, my + 3)
            t.close()
            sn.append_fill(t.to_path(), Gsk.FillRule.WINDING, rgba('FFFFFF'))
        sn.append_color(base, R(x + w - 4, y + h - 4, 8, 8)); sn.append_color(k, R(x + w - 3, y + h - 3, 6, 6))
        if s.arrastre and s.arrastre[0] == 'llenar' and s.arrastre[1]:
            a, b, c, d = s.arrastre[1]; r.init_from_rect(R(s.x(b) - 1, s.y(a) - 1, s.C.pos(d + 1) - s.C.pos(b) + 1, s.F.pos(c + 1) - s.F.pos(a) + 1), 0); k.alpha = .5; sn.append_border(r, [1] * 4, [k] * 4)

    @property
    def _base(s): return rgba('1D1D20' if oscuro() else 'FFFFFF')

    # ----- selección -----
    def ir(s, f, c, extender=False):
        f, c = max(1, min(f, MAXF)), max(1, min(c, MAXC))
        if not extender: s.act = s.ancla = (f, c)
        a = s.ancla; r = [min(a[0], f), min(a[1], c), max(a[0], f), max(a[1], c)]; s.cabo = (f, c)
        while True:
            q = list(r)
            for m in {s.unidas.get((i, j)) for i in (r[0], r[2]) for j in (r[1], r[3])} - {None}: r = [min(r[0], m[0]), min(r[1], m[1]), max(r[2], m[2]), max(r[3], m[3])]
            if q == r: break
        if not extender and (f, c) in s.unidas: s.act = s.ancla = s.unidas[f, c][:2]
        s.poner_sel(tuple(r)); s.ver(f, c)

    def poner_sel(s, r):
        s.sel = r
        if r[2] > s.nf - 5 and r[2] < MAXF and r[0] > 1 or r[3] > s.nc - 2 and r[3] < MAXC and r[1] > 1: s.medir(); s.queue_allocate()
        s.queue_draw(); s.pag.seleccion()

    def ver(s, f, c):
        for a, e, i, fijo, n in ((s.vadjustment, s.F, f, s.ff, s.hf), (s.hadjustment, s.C, c, s.fc, s.wc)):
            if not a or i < fijo or a.get_page_size() <= 1: continue
            p, t, v = e.pos(i), e.tam(i), a.get_value(); tope = max(a.get_upper(), e.pos(e.n + 1)); pg = a.get_page_size()
            if p - n < v: a.set_value(max(p - n, 0))
            elif p + t > v + pg: a.configure(p + t - pg, 0, tope, 60, pg * .9, pg)

    def _salto(s, f, c, df, dc):
        """Ctrl+flecha: orilla del bloque de datos."""
        lleno = lambda f, c: (x := s.h._cells.get((f, c))) is not None and x.value is not None
        mf, mc = s.h.max_row, s.h.max_column; dentro = lambda f, c: 1 <= f <= mf and 1 <= c <= mc
        busca = not (lleno(f, c) and lleno(f + df, c + dc)); g, k = f + df, c + dc
        while dentro(g, k):
            if busca and lleno(g, k): return g, k
            if not busca and not lleno(g + df, k + dc): return g, k
            g, k = g + df, k + dc
        return (max(f if df == 0 else 1 if df < 0 else max(mf, f), 1), max(c if dc == 0 else 1 if dc < 0 else max(mc, c), 1))

    def _menu_edicion(s):
        """En Mac, el menú Edición de arriba busca estas acciones en lo que tiene el foco."""
        for g, l in (('clipboard', (('cut', lambda: s.pag.cortar()), ('copy', lambda: s.pag.copiar()), ('paste', lambda: s.pag.pegar()))), ('selection', (('select-all', s.todo),)), ('text', (('undo', lambda: s.pag.deshacer()), ('redo', lambda: s.pag.rehacer())))):
            q = Gio.SimpleActionGroup()
            for n, f in l: a = Gio.SimpleAction.new(n, None); a.connect('activate', lambda *_, f=f: f()); q.add_action(a)
            s.insert_action_group(g, q)

    def _tecla(s, ctl, k, cod, m):
        C, S = bool(m & MANDO), bool(m & Gdk.ModifierType.SHIFT_MASK); n = Gdk.keyval_name(k) or ''; n = n.replace('KP_', '')
        if m & Gdk.ModifierType.ALT_MASK: return n == 'Down' and not C and not S and s.pag.elegir_de_lista()
        if n == 'Escape' and (s.graf or s.brocha): s.graf = s.brocha = None; s.queue_draw(); s.pag.sincronizar(); return True
        if s.graf and n in ('Delete', 'BackSpace'): s.pag.quitar_grafica(); return True
        if s.graf and not n.startswith(('Control', 'Shift', 'Alt', 'Super', 'Meta')) and not C: s.graf = None
        d = {'Up': (-1, 0), 'Down': (1, 0), 'Left': (0, -1), 'Right': (0, 1)}.get(n); f, c = s.cabo if S and hasattr(s, 'cabo') else s.act
        pg = max(int((s.get_height() - s.mc - s.hf) / s.F.base) - 1, 1)
        if d:
            if C: s.ir(*s._salto(f, c, *d), S)
            else:
                u = s.unidas.get((f, c)) if not S else None
                if u: f, c = (u[2] if d[0] > 0 else f, u[3] if d[1] > 0 else c)
                f, c = f + d[0], c + d[1]
                while 1 < f < s.nf and s.F.tam(f) == 0: f += d[0] or 1
                while 1 < c < s.nc and s.C.tam(c) == 0: c += d[1] or 1
                s.ir(f, c, S)
        elif n in ('Page_Up', 'Page_Down'):
            if C: return s.pag.cambiar_hoja(1 if n == 'Page_Down' else -1)
            s.ir(f + (pg if n == 'Page_Down' else -pg), c, S)
        elif n == 'Home': s.ir(1 if C else f, 1, S)
        elif n == 'End': s.ir(*((s.h.max_row, s.h.max_column) if C else (f, s._salto(f, c, 0, 1)[1])), S)
        elif n in ('Return', 'Enter') and not C: s.avanzar(-1 if S else 1, 0)
        elif n in ('Tab', 'ISO_Left_Tab') and not C: s.avanzar(0, -1 if n[0] == 'I' or S else 1)
        elif n in ('Delete', 'BackSpace'): s.pag.borrar()
        elif n == 'F2': s.editar()
        elif C and not S and n in 'acvxdrACVXDR': {'a': s.todo, 'c': s.pag.copiar, 'v': s.pag.pegar, 'x': s.pag.cortar, 'd': s.pag.rellenar_abajo, 'r': s.pag.rellenar_derecha}[n.lower()]()
        elif C and n == 'space': a = s.sel; s.poner_sel((1, a[1], MAXF, a[3]))
        elif S and n == 'space': a = s.sel; s.poner_sel((a[0], 1, a[2], MAXC))
        else: return False
        return True

    def todo(s): s.poner_sel((1, 1, max(s.h.max_row, 1), max(s.h.max_column, 1)))

    def avanzar(s, df, dc):
        a, b, c, d = s.sel; f, k = s.act
        if (a, b) == (c, d) or s.unidas.get((a, b)) == s.sel:
            u = s.unidas.get((f, k)); s.ir((u[2] if u and df > 0 else f) + df, (u[3] if u and dc > 0 else k) + dc); return
        f, k = f + df, k + dc
        if f > c: f, k = a, k + 1 if k < d else b
        elif f < a: f, k = c, k - 1 if k > b else d
        elif k > d: k, f = b, f + 1 if f < c else a
        elif k < b: k, f = d, f - 1 if f > a else c
        s.act = s.ancla = (f, k); s.ver(f, k); s.queue_draw(); s.pag.seleccion()

    # ----- editar -----
    def editar(s, t=None):
        f, c = s.act; x = s.h._cells.get((f, c)); s.ver(f, c); d = s.get_pango_context().get_font_description().copy(); d.set_size(int((x.font.sz or 11) * s.pag.escala * Pango.SCALE) if x is not None and x.font else int(11 * s.pag.escala * Pango.SCALE))
        a = Pango.AttrList(); a.insert(Pango.attr_font_desc_new(d)); s.ed.set_attributes(a)
        s.ed.set_text(s.l.editable(s.h, f, c) if t is None else t); s.ed.set_visible(True); s.ed.grab_focus_without_selecting(); s.ed.set_position(-1); s.queue_allocate(); s.queue_draw()

    def _ed_cambio(s):
        if s.ed.get_visible() or s.ed.has_focus(): s.pag.barra_texto(s.ed.get_text()); s.queue_allocate()

    def terminar(s, df=0, dc=0, cancelar=False):
        if not s.ed.get_visible(): return True
        t = s.ed.get_text(); s.ed.set_visible(False); s.grab_focus(); ok = True
        if not cancelar and t != s.l.editable(s.h, *s.act): ok = s.pag.escribir(s.act, t)
        if df or dc: s.avanzar(df, dc)
        s.queue_draw(); s.pag.seleccion(); return ok

    def _tecla_ed(s, ctl, k, cod, m):
        n = Gdk.keyval_name(k) or ''
        if n == 'Escape': s.terminar(cancelar=True)
        elif n in ('Tab', 'ISO_Left_Tab'): s.terminar(0, -1 if n[0] == 'I' else 1)
        elif n in ('Return', 'KP_Enter') and m & Gdk.ModifierType.SHIFT_MASK: s.terminar(-1, 0)
        elif n in ('Up', 'Down') and not s._pide_ref(): s.terminar(1 if n == 'Down' else -1, 0)
        else: return False
        return True

    def _pide_ref(s):
        t = s.ed.get_text()[:s.ed.get_position()]; return s.ed.get_visible() and t[:1] == '=' and t.rstrip()[-1:] in '=+-*/^&(,;<>:'

    # ----- ratón -----
    def _borde(s, x, y):
        """Orilla de encabezado que se puede arrastrar: ('c'|'f', índice)."""
        if y < s.mc and x > s.mf:
            c = s.celda_en(x, 99)[1]
            for i in (c, c - 1):
                if i > 0 and abs(s.x(i) + s.C.tam(i) - x) < 5: return 'c', i
        if x < s.mf and y > s.mc:
            f = s.celda_en(99, y)[0]
            for i in (f, f - 1):
                if i > 0 and abs(s.y(i) + s.F.tam(i) - y) < 4: return 'f', i

    def _asa(s, x, y):
        a, b, c, d = s.sel; return c <= s.nf and d <= s.nc and abs(s.x(d) + s.C.tam(d) - x) < 6 and abs(s.y(c) + s.F.tam(c) - y) < 6

    def _cursor(s, m, x, y):
        b = s._borde(x, y); s.set_cursor_from_name('col-resize' if b and b[0] == 'c' else 'row-resize' if b else 'crosshair' if s._asa(x, y) else 'default' if x < s.mf or y < s.mc else 'cell')

    def _baja(s, g, x, y):
        S = bool(g.get_current_event_state() & Gdk.ModifierType.SHIFT_MASK); f, c = s.celda_en(x, y); b = s._borde(x, y); s.ini = (x, y)
        if x > s.mf and y > s.mc and s._pide_ref():
            s.ref = (s.ed.get_text(), s.ed.get_position(), (f, c)); s.arrastre = ('ref', None); s._pon_ref(f, c); return
        if not s.terminar(): return
        p = s.boton_lista() if x > s.mf and y > s.mc else None
        if p and p[0] <= x <= p[0] + p[2] and p[1] <= y <= p[1] + p[3]: s.arrastre = None; s.grab_focus(); s.pag.elegir_de_lista(); return
        g_, esq = s.graf_en(x, y); s.graf = g_; s.queue_draw()
        if g_: s.grab_focus(); s.arrastre = ('graf', None, s.caja_de(g_), esq); return
        if b is None and x > s.mf and y > s.mc and g.get_current_event_state() & MANDO:
            q = s.h._cells.get((f, c)); q = q._hyperlink.target if q is not None and not isinstance(q, MergedCell) and q._hyperlink else None
            if q and q.split(':')[0].lower() in ('http', 'https', 'mailto'): s.arrastre = None; Gtk.UriLauncher(uri=q).launch(s.get_root(), None, None); return
        s.grab_focus(); ft = s.l.rango_filtro(s.h)
        if ft and x > s.mf and y > s.mc and f == ft[0] and ft[1] <= c <= ft[3]:
            p = s.boton_filtro(f, c)
            if p[0] <= x <= p[0] + p[2] and p[1] <= y <= p[1] + p[3]: s.arrastre = None; s.ir(f, c); s.pag.menu_filtro(c, p); return
        if b: s.arrastre = ('ancho', b, (s.C if b[0] == 'c' else s.F).tam(b[1]))
        elif s._asa(x, y): s.arrastre = ('llenar', None)
        elif x < s.mf and y < s.mc: s.todo(); s.arrastre = None
        elif y < s.mc: s.act = (1, c); s.ancla = (1, s.ancla[1] if S else c); s.poner_sel((1, min(c, s.ancla[1]), MAXF, max(c, s.ancla[1]))); s.arrastre = ('cols', s.ancla[1])
        elif x < s.mf: s.act = (f, 1); s.ancla = (s.ancla[0] if S else f, 1); s.poner_sel((min(f, s.ancla[0]), 1, max(f, s.ancla[0]), MAXC)); s.arrastre = ('filas', s.ancla[0])
        else: s.ir(f, c, S); s.arrastre = ('sel', None)

    def _pon_ref(s, f, c):
        t, p, (a, b) = s.ref; r = '%s%d' % (letra(min(b, c)), min(a, f)) + (':%s%d' % (letra(max(b, c)), max(a, f)) if (a, b) != (f, c) else '')
        s.ed.set_text(t[:p] + r + t[p:]); s.ed.grab_focus_without_selecting(); s.ed.set_position(p + len(r))

    def _mueve(s, g, dx, dy):
        if not s.arrastre or abs(dx) + abs(dy) < 4: return
        x, y = s.ini[0] + dx, s.ini[1] + dy; f, c = s.celda_en(x, y); k = s.arrastre[0]
        if k == 'graf':
            _, _, (cx, cy, cw, ch), esq = s.arrastre; r = (cx, cy, max(cw + dx, 160), max(ch + dy, 120)) if esq else (max(cx + dx, s.mf), max(cy + dy, s.mc), cw, ch); s.arrastre = ('graf', r, (cx, cy, cw, ch), esq); s.queue_draw()
        elif k == 'sel': s.ir(f, c, True)
        elif k == 'ref': s._pon_ref(f, c)
        elif k == 'cols': a = s.arrastre[1]; s.poner_sel((1, min(a, c), MAXF, max(a, c)))
        elif k == 'filas': a = s.arrastre[1]; s.poner_sel((min(a, f), 1, max(a, f), MAXC))
        elif k == 'ancho':
            e, i = s.arrastre[1]; n = max(s.arrastre[2] + (dx if e == 'c' else dy), 12); eje = s.C if e == 'c' else s.F; esp = dict(zip(eje.k, eje.t)); esp[i] = int(n); s.arrastre = (*s.arrastre[:3], n)
            if e == 'c': s.C = Eje(eje.base, esp, s.nc)
            else: s.F = Eje(eje.base, esp, s.nf)
            s.memo.clear(); s.queue_allocate(); s.queue_draw()
        else:
            a, b, p, q = s.sel
            if max(f - p, a - f) >= max(c - q, b - c): r = (min(a, f), b, max(p, f), q)
            else: r = (a, min(b, c), p, max(q, c))
            s.arrastre = ('llenar', r if r != s.sel else None); s.ver(f, c); s.queue_draw()

    def _sube(s, g, dx, dy):
        a, s.arrastre = s.arrastre, None
        if a and a[0] == 'graf' and a[1]: g_ = s.graf; s.l.lista(s.h._charts, lambda: setattr(g_, 'anchor', G.ancla(s, *a[1]))); s.pag.cambiado(); return
        if a and a[0] in ('sel', 'cols', 'filas') and s.brocha: s.pag.aplicar_brocha()
        if a and a[0] == 'ancho' and len(a) > 3:
            e, i = a[1]; s.l.ancho(s.h, e, i, (a[3] / s.pag.escala - 5) / 7 if e == 'c' else a[3] / s.pag.escala * .75); s.pag.cambiado()
        elif a and a[0] == 'llenar' and a[1] and a[1][2] - a[1][0] < 100000: s.pag.intentar(lambda: s.pag.visibles(a[1]) or s.l.rellenar(s.h, s.sel, a[1])); s.poner_sel(a[1])
        s.queue_draw()

    def _doble(s, g, n, x, y):
        if n != 2 or s.graf: return
        b = s._borde(x, y)
        if b and b[0] == 'c': s.autoajuste(b[1])
        elif s._asa(x, y):                 # doble clic en el asa: rellena hasta donde llegue la columna vecina
            a, c, d, e = s.sel; f = d
            while any((z := s.h._cells.get((f + 1, v))) is not None and z.value is not None for v in (c - 1, e + 1)): f += 1
            if f > d: s.pag.intentar(lambda: s.pag.visibles((a, c, f, e)) or s.l.rellenar(s.h, s.sel, (a, c, f, e))); s.poner_sel((a, c, f, e))
        elif x > s.mf and y > s.mc: s.editar()

    def autoajuste(s, c):
        w = 0
        for (f, k), x in list(s.h._cells.items()):
            if k == c and x.value is not None and (f, k) not in s.unidas:
                l = s.create_pango_layout(s.l.texto(s.h, f, k)); d = s.get_pango_context().get_font_description().copy(); d.set_size(int((x.font.sz or 11) * Pango.SCALE))
                if x.font.b: d.set_weight(Pango.Weight.BOLD)
                l.set_font_description(d); w = max(w, l.get_pixel_size()[0])
        s.l.ancho(s.h, 'c', c, (w + 12 - 5) / 7 if w else None); s.pag.cambiado()

    def _menu(s, g, n, x, y):
        f, c = s.celda_en(x, y); a, b, p, q = s.sel
        if not s.terminar(): return
        if not (a <= f <= p and b <= c <= q): s.ir(f, c)
        m = Gio.Menu(); t = Gio.Menu(); e = Gio.Menu(); u = Gio.Menu()
        for l, k in (('Cortar', 'cortar'), ('Copiar', 'copiar'), ('Pegar', 'pegar')): t.append(l, 'hoja.' + k)
        a, b, p, q = s.sel
        if q - b < 1000:
            for l, k in (('Insertar columna', 'mascol'), ('Quitar columna' + ('s' if q > b else ''), 'quitacol')): e.append(l, 'hoja.' + k)
        if p - a < 100000:
            for l, k in (('Insertar fila', 'masfila'), ('Quitar fila' + ('s' if p > a else ''), 'quitafila')): e.append(l, 'hoja.' + k)
        for l, k in (('Ordenar A → Z', 'az'), ('Ordenar Z → A', 'za'), ('Unir o separar celdas', 'unir'), ('Fijar hasta aquí', 'fijar')): u.append(l, 'hoja.' + k)
        for l, k in (('Formato condicional…', 'reglas'), ('Lista desplegable…', 'lista')): u.append(l, 'hoja.' + k)
        for z in (t, e, u): m.append_section(None, z)
        p = Gtk.PopoverMenu.new_from_model(m); p.set_parent(s.pag.scroll); p.set_has_arrow(False); p.set_halign(Gtk.Align.START); r = Gdk.Rectangle(); r.x, r.y, r.width, r.height = int(x), int(y), 1, 1; p.set_pointing_to(r)
        p.connect('closed', lambda p: GLib.idle_add(lambda: p.unparent() and False)); p.popup()


class Hoja(Pagina):
    ext, nombre, icono = '.xlsx', 'Hoja de cálculo', 'oficina-hoja-symbolic'
    copiado = None                        # (texto, estados, rango, referencia débil al libro, cortado)

    def __init__(s, ruta=None, libro=None):
        super().__init__(); s.busca_op = {'mayus': False, 'palabra': False}; s.cuantos = None; s._indice = None; s.l = libro or Libro(ruta); s.h = s.l.w.active if s.l.w.active in s.l.w.worksheets and s.l.w.active.sheet_state == 'visible' else s.l.w.worksheets[0]
        s.ref = Gtk.Text(text='A1', width_chars=9, max_width_chars=9, tooltip_text='Celda; escribe otra y Enter para ir'); s.ref.add_css_class('numeric'); s.ref.add_css_class('nombre-celda'); s.ref.update_property([Gtk.AccessibleProperty.LABEL], ['Celda']); s.ref.connect('activate', lambda e: s.ir_a(e.get_text()))
        s.barra = Gtk.Text(hexpand=True, placeholder_text='Escribe un dato o una fórmula, p. ej. =SUMA(A1:A5)'); s.barra.update_property([Gtk.AccessibleProperty.LABEL], ['Contenido de la celda'])
        s.barra.connect('activate', lambda e: s._de_barra(1)); k = Gtk.EventControllerKey(); k.connect('key-pressed', s._tecla_barra); s.barra.add_controller(k)
        f = Gtk.EventControllerFocus(); f.connect('leave', lambda *_: s._de_barra(0, False)); s.barra.add_controller(f)
        fx = Gtk.Label(label='<i>fx</i>', use_markup=True); fx.add_css_class('dim-label'); s.renglon = caja(s.ref, Gtk.Separator(orientation=Gtk.Orientation.VERTICAL), fx, s.barra, esp=10); s.renglon.add_css_class('renglon-formula'); cuerpo = caja(vertical=True, esp=0); cuerpo.set_vexpand(True)
        s.familias = {f.get_name().lower(): f.get_name() for f in s.get_pango_context().get_font_map().list_families()}
        s.r = Rejilla(s); s.scroll = Gtk.ScrolledWindow(vexpand=True, child=s.r); cuerpo.append(s.scroll)
        s.firma_funcion = Gtk.Label(xalign=0, wrap=True, wrap_mode=Pango.WrapMode.WORD_CHAR)
        s.firma_funcion.add_css_class('heading')
        s.descripcion_funcion = Gtk.Label(xalign=0, wrap=True, wrap_mode=Pango.WrapMode.WORD_CHAR)
        s.descripcion_funcion.add_css_class('dim-label')
        s.ayuda_funcion = caja(s.firma_funcion, s.descripcion_funcion, vertical=True, esp=2, visible=False,
                              margin_start=22, margin_end=22, margin_top=5, margin_bottom=7)
        for editor in (s.barra, s.r.ed):
            for senal in ('changed', 'notify::cursor-position', 'notify::has-focus', 'notify::visible'):
                editor.connect(senal, s._mostrar_ayuda_funcion)
        s.hojas = caja(esp=2); s.info = Gtk.Label(xalign=1, hexpand=True, selectable=False, ellipsize=Pango.EllipsizeMode.END); s.info.add_css_class('dim-label'); s.info.add_css_class('caption'); s.info.add_css_class('numeric')
        pie = caja(Gtk.ScrolledWindow(child=s.hojas, vscrollbar_policy=Gtk.PolicyType.NEVER, hscrollbar_policy=Gtk.PolicyType.EXTERNAL, propagate_natural_width=True), s.info); pie.add_css_class('pie'); cuerpo.append(pie)
        g = Gio.SimpleActionGroup()
        for n, f in {'cortar': s.cortar, 'copiar': s.copiar, 'pegar': s.pegar, 'mascol': lambda: s.filas('c', 1), 'quitacol': lambda: s.filas('c', -1), 'masfila': lambda: s.filas('f', 1), 'quitafila': lambda: s.filas('f', -1),
                     'az': lambda: s.ordenar(False), 'za': lambda: s.ordenar(True), 'unir': s.unir, 'fijar': s.fijar,
                     'masfila-abajo': lambda: s.filas('f', 1, despues=True), 'mascol-der': lambda: s.filas('c', 1, despues=True), 'hoja-nueva': s.hoja_nueva, 'filtro': s.filtro, 'ajustar': s.envolver,
                     'suma': lambda: s.funcion('SUMA'), 'funcion': s.buscar_funcion, 'moneda': lambda: s.formato_num('"$"#,##0.00'), 'porcentaje': lambda: s.formato_num('0%'), 'menosd': lambda: s.decimales(-1), 'masd': lambda: s.decimales(1),
                     'bordes': lambda: s.borde('todos'), 'sinbordes': lambda: s.borde(None), 'valores': s.convertir_en_valores, 'grafica': lambda: s.insertar_grafica('barras'),
                     'comentar': lambda: GLib.timeout_add(150, lambda: s.comentar() and False), 'enlace': lambda: s.pedir_enlace(), 'limpiar': s.limpiar_formato, 'revisar-ortografia': s.revisar_ortografia,
                     'reglas': s.ver_reglas, 'quitareglas': s.quitar_reglas, 'lista': s.crear_lista,
                     'quitalista': s.quitar_lista, 'elegir': s.elegir_de_lista, 'csv': s.exportar_csv, 'ods': s.exportar_ods}.items():
            a = Gio.SimpleAction.new(n, None); a.connect('activate', lambda *_, f=f: (f(), s.sincronizar())); g.add_action(a)
        for n, f in {'alinear': s.alinear, 'menu': s.abrir_menu, 'regla': s.nueva_regla}.items():
            a = Gio.SimpleAction.new(n, GLib.VariantType('s')); a.connect('activate', lambda _, v, f=f: (f(v.get_string()), s.sincronizar())); g.add_action(a)
        s.insert_action_group('hoja', g); s._pestanas(); s.con_barra(cuerpo, tarjeta=s._tarjeta); s.seleccion()

    def revisar_ortografia(s):
        import revisor
        revisor.abrir(s)

    def _tarjeta(s, b): return caja(b, s.renglon, s.ayuda_funcion, vertical=True, esp=0)

    def ir_a(s, t):
        m = re.fullmatch(r'\s*\$?([A-Za-z]{1,3})\$?(\d{1,7})(?::\$?([A-Za-z]{1,3})\$?(\d{1,7}))?\s*', t)
        if not m or num_col(m[1].upper()) > MAXC or not 1 <= int(m[2]) <= MAXF: s.avisar('Escribe una celda, por ejemplo B20'); s.seleccion(); return
        s.r.ir(int(m[2]), num_col(m[1].upper()))
        if m[3] and num_col(m[3].upper()) <= MAXC and int(m[4]) >= 1: s.r.ir(int(m[4]), num_col(m[3].upper()), True)
        s.r.grab_focus()

    def riesgos(s): return s.l.riesgos
    def guardar(s, ruta): s.l.w.active = s.l.w.index(s.h); guardar_atomico(ruta, s.l.guardar)
    def pasos_pdf(s, ruta):
        """El PDF por partes: todas las hojas visibles con contenido, desde el libro y no desde la vista."""
        import pdf_hoja
        return pdf_hoja.pasos(s.l, ruta, s.r.get_pango_context().get_font_map(), s.ruta or s.propuesto)

    def a_pdf(s, ruta):
        for _ in s.pasos_pdf(ruta):
            pass

    def confirmar(s):
        if s.barra.has_focus(): return s._de_barra(0)
        return s.r.terminar()
    def editando(s): return bool(s.r.arrastre or s.barra.has_focus() or s.r.ed.get_visible())
    def enfocar(s): s.r.grab_focus()
    def repintar_acento(s): s.r.queue_draw()
    def zoom(s, d): s.escala = 1.0 if d == 0 else min(max(round(s.escala + d * .1, 2), .5), 3); s.r.refrescar(); s.sincronizar()

    # ----- barra y pie -----
    def barra_texto(s, t):
        if not s.barra.has_focus(): s.barra.set_text(t)

    def _mostrar_ayuda_funcion(s, *_):
        editor = s.r.ed if s.r.ed.get_visible() else s.barra
        ficha = A.sugerir(editor.get_text(), editor.get_position()) if editor is s.r.ed or editor.has_focus() else None
        if ficha:
            s.firma_funcion.set_label(ficha[0])
            s.descripcion_funcion.set_label(ficha[1])
        s.ayuda_funcion.set_visible(ficha is not None)

    def _de_barra(s, df, foco=True):
        if s.barra.get_text() != s.l.editable(s.h, *s.r.act) and not s.r.ed.get_visible(): s.escribir(s.r.act, s.barra.get_text())
        if foco: s.r.grab_focus()
        if df: s.r.avanzar(df, 0)
        return True

    def _tecla_barra(s, c, k, cod, m):
        if k == Gdk.KEY_Escape: s.barra.set_text(s.l.editable(s.h, *s.r.act)); s.r.grab_focus(); return True
        return False

    def _rango(s):
        """Selección recortada a las celdas usadas cuando abarca filas o columnas completas."""
        a, b, c, d = s.r.sel
        if c == MAXF: c = max(s.h.max_row, a)
        if d == MAXC: d = max(s.h.max_column, b)
        return a, b, c, d

    def seleccion(s):
        if not hasattr(s, 'info'): return
        a, b, c, d = s.r.sel; f, k = s.r.act; s.sincronizar()
        s.ref.set_text('%s%d' % (letra(k), f) if (a, b) == (c, d) or s.r.unidas.get((a, b)) == s.r.sel else '%s:%s' % (letra(b), letra(d)) if c == MAXF else '%d:%d' % (a, c) if d == MAXC else '%s%d:%s%d' % (letra(b), a, letra(d), c))
        if not s.r.ed.get_visible(): s.barra_texto(s.l.editable(s.h, f, k))
        a, b, c, d = s._rango(); t = ''
        if (a, b) == (c, d):
            if not s.l.valor(s.h, a, b)[2]: t = 'Esta fórmula no se calcula aquí; se muestra el último valor guardado'
        elif (c - a + 1) * (d - b + 1) <= 200000:
            n, vals, fmt = 0, [], 'General'
            for i in range(a, c + 1):
                for j in range(b, d + 1):
                    x = s.h._cells.get((i, j))
                    if x is None or x.value is None: continue
                    n += 1; v = s.l.valor(s.h, i, j)[0]
                    if isinstance(v, (int, float)) and not isinstance(v, bool): vals.append(v); fmt = x.number_format if fmt == 'General' else fmt
            g = lambda v: F.formatear(round(v, 10), fmt if fmt not in ('General', '@') and not F.es_fecha(fmt) else '#,##0.##')
            if len(vals) > 1: t = 'Suma %s   Promedio %s   Cuenta %d' % (g(sum(vals)).rstrip('.'), g(sum(vals) / len(vals)).rstrip('.'), n)
            elif n > 1: t = 'Cuenta %d' % n
        s.info.set_label(t)

    def _pestanas(s):
        while (c := s.hojas.get_first_child()): s.hojas.remove(c)
        for h in s.l.w.worksheets:
            if h.sheet_state != 'visible': continue
            b = boton(None, '', lambda h=h: s.ir_hoja(h), GLib.markup_escape_text(h.title)); b.add_css_class('hoja')
            if h is s.h: b.add_css_class('elegido')
            g = Gtk.GestureClick(button=3); g.connect('pressed', lambda g, n, x, y, h=h, b=b: s._menu_hoja(h, b)); b.add_controller(g)
            g = Gtk.GestureClick(button=1, propagation_phase=Gtk.PropagationPhase.CAPTURE); g.connect('pressed', lambda g, n, x, y, h=h, b=b: s._menu_hoja(h, b) if n == 2 else None); b.add_controller(g); s.hojas.append(b)
        s.hojas.append(boton('oficina-mas-symbolic', 'Hoja nueva', s.hoja_nueva))

    def ir_hoja(s, h):
        s.confirmar(); s.vistas = getattr(s, 'vistas', {}); s.vistas[id(s.h)] = s.r.act; s.h = h; s.r.sel = (1, 1, 1, 1); s.r.graf = None; s.r.medir(); s.r.ir(*s.vistas.get(id(h), (1, 1))); s.r.refrescar(); s._pestanas(); s.r.grab_focus()

    def cambiar_hoja(s, d):
        v = [h for h in s.l.w.worksheets if h.sheet_state == 'visible']; s.ir_hoja(v[(v.index(s.h) + d) % len(v)]); return True

    def hoja_nueva(s):
        n = 1; t = {h.title.lower() for h in s.l.w.worksheets}
        while 'hoja %d' % n in t: n += 1
        h = s.l.w.create_sheet('Hoja %d' % n); s.l.hechos.clear(); s.l.deshechos.clear(); s.l.recalcular(); s.ir_hoja(h); s.modificado = True

    def _menu_hoja(s, h, b):
        e = Gtk.Entry(text=h.title); p = Gtk.Popover(); p.set_parent(b)
        def nombre(*_):
            t = e.get_text().strip()
            if t == h.title: p.popdown(); return
            if not t or len(t) > 31 or re.search(r'[\\/*?:\[\]]', t) or t[0] == "'" or t.lower() in {x.title.lower() for x in s.l.w.worksheets if x is not h}: e.add_css_class('error'); return
            s.renombrar(h, t); p.popdown()
        def quitar():
            p.popdown(); usada = any(x.data_type == 'f' and isinstance(x.value, str) and re.search(r"(?i)(?<![\w'])%s!|'%s'!" % (re.escape(h.title), re.escape(h.title.replace("'", "''"))), x.value) for w in s.l.w.worksheets if w is not h for x in w._cells.values())
            if usada: return s.avisar('Otras hojas tienen fórmulas que usan «%s»' % h.title)
            d = Adw.AlertDialog(heading='¿Quitar «%s»?' % h.title, body='Se borra todo su contenido. No se puede deshacer.'); d.add_response('no', 'Cancelar'); d.add_response('si', 'Quitar'); d.set_response_appearance('si', Adw.ResponseAppearance.DESTRUCTIVE); d.set_close_response('no')
            d.connect('response', lambda d, r: s.quitar_hoja(h) if r == 'si' else None); d.present(s)
        e.connect('activate', nombre); x = boton('oficina-quitar-symbolic', 'Quitar hoja', quitar); x.set_sensitive(len([w for w in s.l.w.worksheets if w.sheet_state == 'visible']) > 1)
        p.set_child(caja(e, x)); p.connect('closed', lambda p: GLib.idle_add(lambda: p.unparent() and False)); p.popup()

    def renombrar(s, h, t):
        E.renombrar(s.l, h, t)
        s.l.hechos.clear(); s.l.deshechos.clear(); s.cambiado(); s._pestanas()

    def quitar_hoja(s, h):
        s.l.w.remove(h); s.l.hechos.clear(); s.l.deshechos.clear(); s.l.recalcular(); s.modificado = True
        if h is s.h: s.h = next(x for x in s.l.w.worksheets if x.sheet_state == 'visible')
        s.ir_hoja(s.h)

    # ----- acciones -----
    def cambiado(s):
        s.modificado = True; s.l.recalcular(); s.r.refrescar(); s.seleccion()

    def intentar(s, f):
        try: f()
        except NoSePuede as e: s.avisar(str(e)); return False
        finally: s.l.recalcular(); s.r.refrescar(); s.seleccion()
        s.modificado = True; return True

    def escribir(s, k, t):
        aviso = []

        def poner():
            s.l.poner(s.h, *k, t)
            if not t or Q.lista_en(s.h, *k) is None: return
            s.l.m.limpiar(); q = Q.rechazo(s.l, s.h, *k)
            if q and q[1]: raise NoSePuede(q[0])
            if q: aviso.append(q[0])
        ok = s.intentar(lambda: s.l.cambio(s.h, [k], poner)); d = s.h.column_dimensions
        if ok and aviso: s.avisar(aviso[0])
        if ok and (letra(k[1]) not in d or not d[letra(k[1])].width or d[letra(k[1])].width == 13):      # como Excel: ensancha para números y fechas
            z = s.r._trazo(*k)
            if z and z[0] and z[0].get_text().startswith('#') and not s.l.valor(s.h, *k)[1]:
                l = s.create_pango_layout(s.l.texto(s.h, *k)); w = l.get_pixel_size()[0]; d[letra(k[1])].width = min((w * 1.06 + 14 - 5) / 7, 60); s.r.refrescar()
        return ok

    def celdas(s, existentes=False):
        a, b, c, d = s._rango(); oc = s.l.ocultas(s.h, a, c)
        if oc: return [(f, k) for f in range(a, c + 1) if f not in oc for k in range(b, d + 1) if not existentes or (f, k) in s.h._cells]
        if existentes or (c - a + 1) * (d - b + 1) > 100000: return [k for k in s.h._cells if a <= k[0] <= c and b <= k[1] <= d]
        return [(f, k) for f in range(a, c + 1) for k in range(b, d + 1)]

    def borrar(s):
        ks = s.celdas(True)
        def f():
            for k in ks:
                if not isinstance(s.h._cells[k], MergedCell): s.h._cells[k].value = None
        if ks: s.intentar(lambda: s.l.cambio(s.h, ks, f))

    def visibles(s, r):
        if s.l.ocultas(s.h, r[0], r[2]): raise NoSePuede('Hay filas escondidas por el filtro en medio; muéstralas primero')

    def copiar(s, cortado=False):
        r = s._rango(); oc = s.l.ocultas(s.h, r[0], r[2])
        if oc: Hoja.copiado = None; s.get_clipboard().set(''.join(s.l.a_tsv(s.h, (f, r[1], f, r[3])) for f in range(r[0], r[2] + 1) if f not in oc).rstrip('\n')); return
        t = s.l.a_tsv(s.h, r).removesuffix('\n'); Hoja.copiado = (t, s.l.copiar(s.h, r), r, ref(s.l), cortado); s.get_clipboard().set(t)

    def cortar(s): s.copiar(True); s.borrar()

    def pegar(s):
        def listo(c, r):
            try: t = c.read_text_finish(r)
            except GLib.Error: return
            if t: s.pegar_texto(t)
        s.get_clipboard().read_text_async(None, listo)

    def pegar_texto(s, t):
        a, b, c, d = s._rango(); z = Hoja.copiado
        t = t.replace('\r\n', '\n')
        propio = z and z[3]() is s.l and z[0].rstrip('\n') == t.rstrip('\n')
        if propio:
            m = z[1]
            f1, c1, f2, c2 = z[2]
            nf, nc = f2 - f1 + 1, c2 - c1 + 1
        else:
            m = list(csv.reader(io.StringIO(t), 'excel-tab'))
            if not m: return
            nf, nc = len(m), max(map(len, m))
        ta, tc = c - a + 1, d - b + 1
        if nf * nc > 500000: return s.avisar('Es demasiado para pegar de una vez')
        vf, vc = (ta, tc) if ta % nf == 0 and tc % nc == 0 and ta * tc <= 100000 else (nf, nc); dest = [(a + i, b + j) for i in range(vf) for j in range(vc) if a + i <= MAXF and b + j <= MAXC]
        def f():
            if dest: s.visibles((a, b, dest[-1][0], d))
            for (i, j) in dest:
                p, q = (i - a) % nf, (j - b) % nc
                if propio: o = (f1 + p, c1 + q); s.l.trasladar(s.h, m.get((p, q)), (i, j) if z[4] else o, (i, j))
                elif q < len(m[p]): s.l.poner(s.h, i, j, m[p][q])
        if s.intentar(lambda: s.l.cambio(s.h, dest, f)): s.r.act = s.r.ancla = (a, b); s.r.poner_sel((a, b, a + vf - 1, b + vc - 1))

    def rellenar_abajo(s):
        s.rellenar_borde(True)

    def rellenar_derecha(s):
        s.rellenar_borde(False)

    def rellenar_borde(s, vertical):
        r = s._rango()
        primero, ultimo = (r[0], r[2]) if vertical else (r[1], r[3])
        if primero != ultimo:
            s.intentar(lambda: s.l.rellenar_borde(s.h, r, vertical))

    def convertir_en_valores(s):
        try:
            n = s.l.convertir_en_valores(s.h, s._rango())
        except NoSePuede as e:
            s.avisar(str(e))
            return
        if n:
            s.cambiado()
            s.avisar('Se convirtió 1 fórmula en valor' if n == 1 else 'Se convirtieron %d fórmulas en valores' % n)
        else:
            s.avisar('No hay fórmulas en las celdas seleccionadas')

    def filas(s, eje, q, despues=False):
        if not s.confirmar():
            return
        a, b, c, d = s.r.sel
        en, n = (a, c - a + 1) if eje == 'f' else (b, d - b + 1)
        if despues:
            en += n

        def cambiar():
            if eje == 'f':
                s.visibles((a, b, min(c, s.h.max_row), d))
            s.l.mover(s.h, eje, en, q * n)

        if s.intentar(cambiar):
            f, k = s.r.act
            s.r.ir(en if despues and eje == 'f' else f, en if despues and eje == 'c' else k)

    def ordenar(s, desc): s.intentar(lambda: s.l.ordenar(s.h, s._rango(), s.r.act[1], desc))
    def unir(s): s.intentar(lambda: s.l.unir(s.h, s._rango()))

    def fijar(s):
        v = s.h.freeze_panes; f, c = s.r.act; n = None if v or (f, c) == (1, 1) else '%s%d' % (letra(c), f)
        def p(x): s.h.freeze_panes = x
        p(n); s.l.anotar(lambda: p(v), lambda: p(n), s.h); s.cambiado(); s.avisar('Filas y columnas fijas' if n else 'Ya no hay filas ni columnas fijas' if v else 'Elige la celda debajo y a la derecha de lo que quieres fijar')

    def con_estilo(s, f):
        ks = s.celdas()
        def g():
            for k in ks:
                x = s.h.cell(*k)
                if not isinstance(x, MergedCell): f(x)
        s.intentar(lambda: s.l.cambio(s.h, ks, g))

    def letra_(s, **q):
        def f(x): n = copy.copy(x.font); x.font = Font(**{**{k: getattr(n, k) for k in ('name', 'sz', 'b', 'i', 'u', 'strike', 'color', 'vertAlign', 'family', 'scheme', 'charset')}, **q})
        s.con_estilo(f)

    def alternar(s, n):
        x = s.h._cells.get(s.r.act); on = bool(getattr(x.font, n)) if x is not None else False; s.letra_(**{n: None if on else 'single' if n == 'u' else True})

    def alinear(s, h=None, wrap=None):
        def f(x):
            a = copy.copy(x.alignment)
            if h: a.horizontal = h if a.horizontal != h else None
            if wrap is not None: a.wrap_text = wrap
            x.alignment = a
        s.con_estilo(f)

    def formato_num(s, n): s.con_estilo(lambda x: setattr(x, 'number_format', n))

    def decimales(s, d):
        def f(x):
            n = x.number_format; n = '0' if n == 'General' else n
            def g(m):
                k = max(len(m[2] or '') + d, 0); return m[1] + ('.' + '0' * k if k else '')
            x.number_format = ';'.join(re.sub(r'([#0](?:[#0,]*[0#])?)(?:\.(0+))?', g, p, count=1) for p in n.split(';')) if n != '@' and not F.es_fecha(n) else n
        s.con_estilo(f)

    def deshacer(s, rehacer=False):
        if s.r.ed.get_visible(): s.r.terminar(cancelar=True); return True
        o = s.l.deshacer(rehacer)
        if not o: return False
        if o[2] is not None and o[2] is not s.h and o[2] in s.l.w.worksheets: s.ir_hoja(o[2])
        s.cambiado()
        if o[3]: s.r.ir(*o[3])
        return True
    def rehacer(s): return s.deshacer(True)

    def tecla(s, a):
        if a in ('b', 'i', 'u', 'strike'): s.alternar(a); return True
        if a in ('mas', 'menos'): s.tam(1 if a == 'mas' else -1); return True
        return False

    def _hallazgos(s, t):
        """Celdas donde está el texto, en orden: en lo que se ve, en el dato guardado o en la fórmula."""
        if s._indice is None or s._indice[0] != (s.h, s.l.rev):
            l, h, textos = s.l, s.h, {}
            for k, x in h._cells.items():
                v = x.value
                if v is None: continue
                if x.data_type == 's' and isinstance(v, str): textos[k] = v
                else:
                    a, b = l.texto(h, *k), str(v)
                    textos[k] = a if a == b else a + '\0' + b
                    if x.data_type == 'f': textos[k] += '\0' + l.editable(h, *k)
            orden = sorted(textos)
            s._indice = (h, l.rev), orden, [textos[k] for k in orden]
        p = s._patron(t).search
        return [k for k, x in zip(s._indice[1], s._indice[2]) if p(x)]

    def _patron(s, t):
        e = re.escape(t)
        return re.compile(r'(?<!\w)%s(?!\w)' % e if s.busca_op['palabra'] else e, 0 if s.busca_op['mayus'] else re.I)

    def limpiar_busqueda(s): s._indice = None

    def buscar(s, t, d=1):
        s.cuantos = (0, 0)
        if not t: return None
        ks = s._hallazgos(t); n = len(ks)
        if not n: return False
        i = bisect.bisect_left(ks, s.r.act) if d <= 0 else bisect.bisect_right(ks, s.r.act)
        if d < 0: i -= 1
        i %= n; s.cuantos = (i + 1, n); s.r.ir(*ks[i]); return True

    def reemplazar(s, t, nuevo, todo=False):
        """Cambia la celda hallada que está elegida y pasa a la siguiente, o todas. Devuelve cuántas celdas cambió.

        Las fórmulas y las celdas escondidas no cambian; se avisa cuántas quedaron igual (ver Libro.reemplazar)."""
        if not t or not s.confirmar(): return 0
        ks = s._hallazgos(t)
        if not todo: ks = [k for k in ks if k == s.r.act]
        r = [0, {}]

        def cambiar(): r[:] = s.l.reemplazar(s.h, ks, s._patron(t), nuevo)
        if ks:
            antes = s.modificado
            bien = s.intentar(cambiar)
            if not r[0]: s.modificado = antes
            q = {k: v for k, v in r[1].items() if v}
            if bien and q:
                if todo:
                    partes = {'fórmula': 'con fórmula', 'escondida': 'escondidas', 'formato': 'donde solo está en el formato'}
                    s.avisar('Sin cambiar: ' + ', '.join('%d %s' % (v, partes[k]) for k, v in q.items()))
                else:
                    s.avisar({'fórmula': 'Es una fórmula: cámbiala en la celda',
                              'escondida': 'La celda está escondida: muéstrala para cambiarla',
                              'formato': 'Eso es parte del formato, no del dato'}[next(iter(q))])
        if not todo: s.buscar(t, 1 if ks else 0)
        return r[0]

    def _celda(s): return s.h._cells.get(s.r.act)

    def borde(s, t):
        a, b, c, d = s._rango(); l = Side('thin', color='FF9A9996'); n = Side()
        def f(x):
            i, j = x.row, x.column; v = x.border
            if t == 'todos': x.border = Border(left=l, right=l, top=l, bottom=l)
            elif t is None: x.border = Border()
            elif t == 'abajo': x.border = Border(left=v.left, right=v.right, top=v.top, bottom=l if i == c else v.bottom)
            else: x.border = Border(left=l if j == b else v.left, right=l if j == d else v.right, top=l if i == a else v.top, bottom=l if i == c else v.bottom)
        s.con_estilo(f)

    def vertical(s, v):
        def f(x): a = copy.copy(x.alignment); a.vertical = v; x.alignment = a
        s.con_estilo(f)

    def limpiar_formato(s):
        def f(x): x.font, x.fill, x.border, x.alignment, x.number_format = Font(name='Arial', sz=11), PatternFill(), Border(), Alignment(), x.number_format if F.es_fecha(x.number_format) else 'General'
        s.con_estilo(f)

    def envolver(s): s.alinear(wrap=not (s._celda() is not None and s._celda().alignment.wrap_text))

    def girar(s, g):
        def f(x): a = copy.copy(x.alignment); a.textRotation = g; x.alignment = a
        s.con_estilo(f); a, b, c, d = s._rango()
        for i in range(a, min(c, a + 200) + 1):            # la fila crece para que quepa el texto girado
            ls = [s.r._trazo(i, k) for k in range(b, d + 1)] if g else []; h = max((t[1] * abs(math.sin(math.radians(g if g <= 90 else g - 90))) + t[2] for t in ls if t and t[0]), default=0) / s.escala
            if h > 26 and not (i in s.h.row_dimensions and s.h.row_dimensions[i].height): s.h.row_dimensions[i].height = min((h + 8) * .75, 200)
        s.r.refrescar()

    # ----- copiar formato -----
    def tomar_formato(s):
        if s.r.brocha: s.r.brocha = None; return
        a, b, c, d = s._rango(); c, d = min(c, a + 99), min(d, b + 99); s.r.brocha = [[copy.copy(s.h._cells[f, k]._style) if (f, k) in s.h._cells else None for k in range(b, d + 1)] for f in range(a, c + 1)]; s.avisar('Elige las celdas que tendrán este formato')

    def aplicar_brocha(s):
        m, s.r.brocha = s.r.brocha, None; a, b, c, d = s._rango()
        if (a, b) == (c, d): c, d = a + len(m) - 1, b + len(m[0]) - 1; s.r.poner_sel((a, b, c, d))
        vacio = copy.copy(openpyxl.styles.cell_style.StyleArray())
        def f(x): e = m[(x.row - a) % len(m)][(x.column - b) % len(m[0])]; x._style = copy.copy(e if e is not None else vacio)
        s.con_estilo(f)

    # ----- formato condicional, listas y CSV -----
    def nueva_regla(s, tipo): s.d_regla = DH.regla(s, tipo)
    def ver_reglas(s): s.d_reglas = DH.reglas(s)

    def quitar_reglas(s):
        if Q.limpiar(s.l, s.h, s.r.sel): s.cambiado()
        else: s.avisar('Las celdas elegidas no tienen formato condicional')

    def crear_lista(s): s.d_lista = DH.lista(s)

    def quitar_lista(s):
        if Q.quitar_lista(s.l, s.h, s.r.sel): s.cambiado()
        else: s.avisar('Las celdas elegidas no tienen lista')

    def elegir_de_lista(s):
        """Muestra las opciones de la celda activa (Alt+↓ o su flecha)."""
        k = s.r.act
        if Q.lista_en(s.h, *k) is None: s.avisar('Esta celda no tiene lista desplegable'); return True
        ops = Q.opciones(s.l, s.h, *k)
        if not ops: s.avisar('La lista está vacía' if ops == [] else 'Esta lista no se puede calcular aquí; escribe el valor'); return True
        s.r.ver(*k); s.p_lista = DH.elegir(s, ops, s.r.rect(*k), lambda t, v: s.poner_de_lista(k, t, v)); return True

    def poner_de_lista(s, k, t, v):
        if isinstance(v, str): return s.escribir(k, t if Q.lista_en(s.h, *k).formula1[:1] == '"' and not re.match(r'0\d', t) else "'" + t)

        def f():
            x = s.h.cell(*k); n = x.number_format; x.value = v
            if n != 'General' and F.es_fecha(n) == F.es_fecha(x.number_format): x.number_format = n
        s.intentar(lambda: s.l.cambio(s.h, [k], f))

    def exportar_csv(s): s.get_root().exportar_csv()

    def exportar_ods(s): s.get_root().exportar_ods()

    def a_ods(s, ruta):
        """Guarda todo el libro como .ods. Devuelve los avisos de lo que no se conserva."""
        import ods_escribir
        s.l.w.active = s.l.w.index(s.h)
        r = []
        guardar_atomico(ruta, lambda x: r.extend(ods_escribir.escribir(s.l, x)))
        return r

    def a_csv(s, ruta):
        """Guarda la hoja activa como CSV. Devuelve cuántas fórmulas no se pudieron calcular."""
        r = []; guardar_atomico(ruta, lambda x: r.append(csv_oficina.escribir(s.h, x, valor=lambda f, c: s.l.valor(s.h, f, c)[0]))); return r[0]

    # ----- enlace y comentario -----
    def enlace(s, url):
        if '://' not in url and not url.startswith('mailto:'): url = ('mailto:' if '@' in url else 'https://') + url
        k = s.r.act
        def f():
            x = s.h.cell(*k)
            if x.value is None: x.value = url; x.data_type = 's'
            x.hyperlink = url; n = x.font; x.font = Font(name=n.name, sz=n.sz, b=n.b, i=n.i, strike=n.strike, u='single', color='FF1A5FB4')
        s.intentar(lambda: s.l.cambio(s.h, [k], f))

    def poner_comentario(s, k, t):
        def f(): x = s.h.cell(*k); x.comment = None; x.comment = Comment(t, 'Oficina') if t else None
        s.intentar(lambda: s.l.cambio(s.h, [k], f))

    def comentar(s):
        k = s.r.act; x = s.h._cells.get(k); v = x._comment.text if x is not None and not isinstance(x, MergedCell) and x._comment else ''; s.r.ver(*k)
        s.p_nota = nota_flotante(s.r, s.r.rect(*k), 'Comentario en %s%d' % (letra(k[1]), k[0]), v, lambda t: s.poner_comentario(k, t), s.r.grab_focus)

    # ----- gráficas y funciones -----
    def insertar_grafica(s, tipo):
        a, b, c, d = s._rango()
        if a == c and b == d: a, b, c, d = s.l.region(s.h, *s.r.act)
        g = G.crear(s.l, s.h, (a, b, c, d), tipo)
        if not g: return s.avisar('Elige una lista con números para hacer la gráfica')
        x, y = s.r.x(d + 1) + 24, s.r.y(a) + 12; W = s.r.get_width() if s.r.get_width() > 200 else 1e6
        if x + 300 > W: x = max(s.r.mf + 24, min(x, W - 460))
        y = max(y, s.r.mc + 12); g.anchor = G.ancla(s.r, x, y, 440 * s.escala, 270 * s.escala); s.l.lista(s.h._charts, lambda: s.h._charts.append(g)); s.r.graf = g; s.cambiado()

    def quitar_grafica(s):
        g = s.r.graf; s.r.graf = None
        if g in s.h._charts: s.l.lista(s.h._charts, lambda: s.h._charts.remove(g)); s.cambiado()

    def funcion(s, n):
        """Σ: pone =SUMA(...) debajo de lo seleccionado o con los números de arriba o de la izquierda."""
        a, b, c, d = s._rango(); num = lambda f, k: f > 0 and k > 0 and isinstance(s.l.valor(s.h, f, k)[0], (int, float)) and not isinstance(s.l.valor(s.h, f, k)[0], bool); F_ = lambda p, q: '=%s(%s)' % (n, '%s%d:%s%d' % (letra(p[1]), p[0], letra(q[1]), q[0]))
        if (a, b) != (c, d):
            ds = [((c + 1, k), F_((a, k), (c, k))) for k in range(b, d + 1)] if c > a else [((a, d + 1), F_((a, b), (a, d)))]
            if any(k in s.h._cells and s.h._cells[k].value is not None for k, _ in ds): return s.avisar('La celda donde iría el resultado ya tiene algo')
            s.intentar(lambda: s.l.cambio(s.h, [k for k, _ in ds], lambda: [s.l.poner(s.h, *k, t) for k, t in ds])); s.r.ir(*ds[0][0]); return
        f = a - 1
        while num(f, b): f -= 1
        if f < a - 1: return s.r.editar(F_((f + 1, b), (a - 1, b)))
        k = b - 1
        while num(a, k): k -= 1
        s.r.editar(F_((a, k + 1), (a, b - 1)) if k < b - 1 else '=%s(' % n)

    def buscar_funcion(s):
        entrada = Gtk.SearchEntry(placeholder_text='Nombre en español o en inglés')
        lista = Gtk.ListBox(selection_mode=Gtk.SelectionMode.SINGLE, activate_on_single_click=False)
        lista.set_placeholder(Gtk.Label(label='Sin coincidencias'))
        dialogo = Adw.AlertDialog(heading='Insertar función')
        dialogo.add_response('no', 'Cancelar')
        dialogo.add_response('si', 'Insertar')
        dialogo.set_close_response('no')
        dialogo.set_default_response('si')
        dialogo.set_response_appearance('si', Adw.ResponseAppearance.SUGGESTED)

        filas = []
        consulta = ''
        for esp, ing in sorted((F.EN.get(n, n), n) for n in A.FUNCIONES):
            etiqueta = esp if esp == ing else '%s (%s)' % (esp, ing)
            fila = Gtk.ListBoxRow(child=Gtk.Label(label=etiqueta, xalign=0, margin_top=5, margin_bottom=5, margin_start=8))
            fila.funcion = esp
            fila.busqueda = A.normalizar(etiqueta)
            fila.ficha = A.ficha(ing)
            lista.append(fila)
            filas.append(fila)

        def filtrar(*_):
            nonlocal consulta
            consulta = A.normalizar(entrada.get_text().strip())
            lista.invalidate_filter()
            lista.select_row(next((fila for fila in filas if consulta in fila.busqueda), None))
            dialogo.set_response_enabled('si', lista.get_selected_row() is not None)

        def insertar(fila):
            if fila is not None:
                GLib.idle_add(lambda: s.r.editar('=%s(' % fila.funcion) and False)

        def activar(fila):
            if fila is not None:
                dialogo.close()
                insertar(fila)

        ayuda = Gtk.Label(xalign=0, wrap=True, wrap_mode=Pango.WrapMode.WORD_CHAR)
        ayuda.add_css_class('dim-label')

        def seleccionada(_, fila):
            dialogo.set_response_enabled('si', fila is not None)
            ayuda.set_label('\n'.join(fila.ficha) if fila else '')
            ayuda.set_visible(fila is not None)

        lista.set_filter_func(lambda fila: consulta in fila.busqueda)
        entrada.connect('notify::text', filtrar)
        entrada.connect('activate', lambda *_: activar(lista.get_selected_row()))
        lista.connect('row-activated', lambda _, fila: activar(fila))
        lista.connect('row-selected', seleccionada)
        dialogo.connect('response', lambda _, r: insertar(lista.get_selected_row()) if r == 'si' else None)
        scroll = Gtk.ScrolledWindow(child=lista, min_content_height=220, hscrollbar_policy=Gtk.PolicyType.NEVER)
        dialogo.set_extra_child(caja(entrada, scroll, ayuda, vertical=True))
        filtrar()
        dialogo.present(s)
        entrada.grab_focus()

    def tam(s, d): x = s._celda(); s.letra_(sz=min(max(((x.font.sz if x is not None else 11) or 11) + d, 6), 96))

    # ----- filtros -----
    def _ref_datos(s):
        a, b, c, d = s._rango()
        if a == c: a, b, c, d = s.l.region(s.h, *s.r.act)
        if a == c: raise NoSePuede('Ponte dentro de una lista con encabezados para filtrarla')
        return a, b, c, d

    def _cabe_encabezado(s):
        """Ensancha las columnas sin ancho propio para que el botón de filtro no tape el título."""
        r = s.l.rango_filtro(s.h); d = s.h.column_dimensions
        for c in range(r[1], min(r[3], r[1] + 200) + 1) if r else ():
            if letra(c) in d and d[letra(c)].width not in (None, 13): continue
            l = s.create_pango_layout(''); l.set_markup('<b>%s</b>' % GLib.markup_escape_text(s.l.texto(s.h, r[0], c))); w = l.get_pixel_size()[0] * 1.06 + 34
            if w > s.r.C.base / s.escala: d[letra(c)].width = min((w - 5) / 7, 60)

    def filtro(s):
        def f():
            if s.l.rango_filtro(s.h): return s.l.filtrar(s.h, None, {})
            a, b, c, d = s._ref_datos(); s.l.filtrar(s.h, '%s%d:%s%d' % (letra(b), a, letra(d), c), {}); s._cabe_encabezado()
        s.intentar(f)

    def como_tabla(s):
        """Encabezado de color con filtros, como en la mayoría de las plantillas."""
        def f():
            a, b, c, d = s._ref_datos(); ks = [(a, k) for k in range(b, d + 1)]
            def g():
                for k in ks:
                    x = s.h.cell(*k)
                    if not isinstance(x, MergedCell): x.font = Font(name=x.font.name, sz=x.font.sz, b=True, color='FF1E3B2C'); x.fill = PatternFill('solid', fgColor='FF63C794')
            s.l.cambio(s.h, ks, g)
            if not s.l.rango_filtro(s.h): s.l.filtrar(s.h, '%s%d:%s%d' % (letra(b), a, letra(d), c), {}); s._cabe_encabezado()
        s.intentar(f)

    def poner_filtro(s, c, textos):
        """textos None = mostrar todos los de esa columna."""
        def f():
            d = {k: v for k, v in s.l.filtros(s.h).items() if k != c}
            if textos is not None: d[c] = set(textos)
            s.l.filtrar(s.h, s.h.auto_filter.ref, d)
        return s.intentar(f)

    def menu_filtro(s, c, pos):
        r = s.l.rango_filtro(s.h); fs = s.l.filtros(s.h); otros = {k: v for k, v in fs.items() if k != c and v}; vals = {}
        for f in range(r[0] + 1, r[2] + 1):
            if all(s.l.texto(s.h, f, k) in v for k, v in otros.items()): vals.setdefault(s.l.texto(s.h, f, c), s.l.valor(s.h, f, c)[0])
        orden = sorted(vals, key=lambda t: (t == '', isinstance(vals[t], str), vals[t] if isinstance(vals[t], (int, float)) else F.to_excel(vals[t]) if not isinstance(vals[t], (str, type(None))) else 0, t.lower()))
        p = Gtk.Popover(); p.add_css_class('formato'); p.set_parent(s.r); q = Gdk.Rectangle(); q.x, q.y, q.width, q.height = map(int, pos); p.set_pointing_to(q); act = fs.get(c); cs = []
        lista = caja(vertical=True, esp=0); todos = Gtk.CheckButton(label='Todos', active=act is None)
        for t in orden[:1000]: k = Gtk.CheckButton(label=t if t else '(vacías)', active=act is None or t in act); k.t = t; cs.append(k); lista.append(k)
        def cambia(*_):
            if not cs: return
            for k in cs:
                if k.get_visible(): k.set_active(todos.get_active())
        todos.connect('toggled', cambia); e = Gtk.SearchEntry(placeholder_text='Buscar')
        e.connect('search-changed', lambda e: [k.set_visible(e.get_text().lower() in k.t.lower()) for k in cs])
        def aplicar(*_):
            p.popdown(); sel = [k.t for k in cs if k.get_active() and k.get_visible()]
            if not sel: return s.avisar('Deja marcado al menos un valor')
            s.poner_filtro(c, None if len(sel) == len(orden) else sel)
        def ordena(d): p.popdown(); s.intentar(lambda: s.l.ordenar(s.h, (r[0] + 1, r[1], r[2], r[3]), c, d))
        ok = Gtk.Button(label='Aplicar'); ok.add_css_class('suggested-action'); ok.connect('clicked', aplicar); e.connect('activate', aplicar)
        p.set_child(caja(fila(boton(None, 'Ordenar de menor a mayor', lambda: ordena(False), 'A → Z'), boton(None, 'Ordenar de mayor a menor', lambda: ordena(True), 'Z → A')), e, todos, Gtk.ScrolledWindow(child=lista, hscrollbar_policy=Gtk.PolicyType.NEVER, propagate_natural_height=True, max_content_height=240, min_content_width=190), *([titulo('Se muestran los primeros 1000')] if len(orden) > 1000 else []), ok, vertical=True))
        p.connect('closed', lambda p: GLib.idle_add(lambda: (p.unparent(), s.r.grab_focus()) and False)); p.popup(); s.p_filtro = p; p.cs, p.aplicar = cs, aplicar

    def herramientas(s, b):
        f = lambda: s._celda().font if s._celda() is not None else Font(sz=11)
        pal = lambda c, g, col: paleta(col, lambda x: (c(), g(x)))
        def tres(n, ay, ic, ops, al): b.menu(n, ay, lambda c: fila(*[boton('oficina-%s-symbolic' % i, t, lambda k=k: (c(), al(k))) for k, i, t in ops]), ic)
        giros = [('Sin girar', 0), ('Inclinar hacia arriba', 45), ('Inclinar hacia abajo', 135), ('Vertical hacia arriba', 90), ('Vertical hacia abajo', 180)]; B = b.boton
        B('buscar', 'oficina-buscar-symbolic', 'Buscar (Ctrl+F)', lambda: s.activate_action('win.buscar', None)); B('des', 'oficina-deshacer-symbolic', 'Deshacer (Ctrl+Z)', s.deshacer); B('reh', 'oficina-rehacer-symbolic', 'Rehacer (Ctrl+Shift+Z)', s.rehacer)
        editar = [('Cortar', s.cortar), ('Copiar', s.copiar), ('Pegar', s.pegar), ('Borrar contenido', s.borrar)]
        b.menu('editar', 'Editar celdas', lambda c: opciones(editar, None, lambda f: f(), c), ancho=5).l.set_text('Editar')
        B('imprimir', 'oficina-imprimir-symbolic', 'Imprimir (Ctrl+P)', lambda: s.activate_action('win.imprimir', None)); B('brocha', 'oficina-brocha-symbolic', 'Copiar formato', s.tomar_formato, True); b.menu('zoom', 'Zoom', lambda c: menu_zoom(s, c), ancho=5); b.separar()
        B('peso', 'oficina-moneda-symbolic', 'Moneda', lambda: s.formato_num('"$"#,##0.00')); B('por', 'oficina-porcentaje-symbolic', 'Porcentaje', lambda: s.formato_num('0%')); B('menosd', 'oficina-menosdec-symbolic', 'Menos decimales', lambda: s.decimales(-1)); B('masd', 'oficina-masdec-symbolic', 'Más decimales', lambda: s.decimales(1))
        b.menu('num', 'Más formatos de número', lambda c: opciones(FORMATOS, s._celda().number_format if s._celda() is not None else 'General', s.formato_num, c), 'oficina-n123-symbolic').set_always_show_arrow(False); b.separar()
        b.menu('letra', 'Letra', lambda c: menu_letra(s.familias, f().name, lambda n: s.letra_(name=n, scheme=None), c), ancho=8); b.separar()
        B('menos', 'oficina-menos-symbolic', 'Letra más chica (Ctrl+[)', lambda: s.tam(-1)); b.menu('tam', 'Tamaño', lambda c: menu_tam(f().sz, lambda t: s.letra_(sz=t), c), ancho=2).set_always_show_arrow(False); b.p['tam'].add_css_class('numero'); B('mast', 'oficina-mas-symbolic', 'Letra más grande (Ctrl+])', lambda: s.tam(1)); b.separar()
        for n, i, t in (('b', 'bold', 'Negrita (Ctrl+B)'), ('i', 'italic', 'Cursiva (Ctrl+I)'), ('u', 'underline', 'Subrayado (Ctrl+U)'), ('strike', 'strikethrough', 'Tachado')): B(n, 'oficina-%s-symbolic' % i, t, lambda n=n: s.alternar(n), True)
        b.tinte('color', 'Color del texto', lambda c: pal(c, lambda x: s.letra_(color='FF' + x if x else None), COLORES), 'oficina-letra-symbolic'); b.separar()
        b.tinte('fondo', 'Color de relleno', lambda c: pal(c, lambda x: s.con_estilo(lambda y: setattr(y, 'fill', PatternFill('solid', fgColor='FF' + x) if x else PatternFill())), FONDOS), 'oficina-relleno-symbolic')
        b.menu('borde', 'Bordes', lambda c: opciones(BORDES, 0, s.borde, c), 'oficina-bordes-symbolic').set_always_show_arrow(False); B('unir', 'oficina-unir-symbolic', 'Unir o separar celdas', s.unir); b.separar()
        tres('alinear', 'Alineación', 'oficina-left-symbolic', (('left', 'left', 'Izquierda'), ('center', 'center', 'Centro'), ('right', 'right', 'Derecha')), s.alinear); tres('vert', 'Alineación vertical', 'oficina-abajo-symbolic', (('top', 'arriba', 'Arriba'), ('center', 'medio', 'En medio'), ('bottom', 'abajo', 'Abajo')), s.vertical)
        B('ajustar', 'oficina-ajustar-symbolic', 'Ajustar texto a la celda', s.envolver, True); b.menu('girar', 'Girar texto', lambda c: opciones(giros, (s._celda().alignment.textRotation if s._celda() is not None else 0), s.girar, c), 'oficina-girar-symbolic'); b.separar()
        B('enlace', 'oficina-enlace-symbolic', 'Poner enlace', lambda: s.pedir_enlace()); B('nota', 'oficina-comentario-symbolic', 'Comentario', s.comentar); gr = lambda c: fila(*[boton('oficina-%s-symbolic' % k, t, lambda k=k: (c(), s.insertar_grafica(k))) for k, t in (('barras', 'Gráfica de barras'), ('lineas', 'Gráfica de líneas'), ('pastel', 'Gráfica de pastel'))])
        b.menu('grafica', 'Insertar gráfica', gr, 'oficina-grafica-symbolic').set_always_show_arrow(False); B('filtro', 'oficina-filtro-symbolic', 'Poner o quitar filtros', s.filtro, True); B('tabla', 'oficina-vistatabla-symbolic', 'Dar formato de tabla', s.como_tabla)

        insertar = [
            ('Filas arriba', lambda: s.filas('f', 1)),
            ('Filas abajo', lambda: s.filas('f', 1, despues=True)),
            ('Columnas a la izquierda', lambda: s.filas('c', 1)),
            ('Columnas a la derecha', lambda: s.filas('c', 1, despues=True)),
            ('Hoja nueva', s.hoja_nueva),
        ]
        b.menu('insertar', 'Insertar filas, columnas u hojas', lambda c: opciones(insertar, None, lambda f: f(), c), ancho=8).l.set_text('Insertar')

        def funciones(cerrar):
            rapidas = [('Suma', 'SUMA'), ('Promedio', 'PROMEDIO'), ('Contar', 'CONTAR'), ('Máximo', 'MAX'), ('Mínimo', 'MIN')]
            acciones = [(nombre, lambda n=n: s.funcion(n)) for nombre, n in rapidas]
            acciones.append(('Buscar función…', s.buscar_funcion))
            return opciones(acciones, None, lambda f: GLib.idle_add(lambda: f() and False), cerrar)
        b.menu('sigma', 'Funciones', funciones, 'oficina-sigma-symbolic').set_always_show_arrow(False)
        rellenar = [('Rellenar hacia abajo', s.rellenar_abajo), ('Rellenar a la derecha', s.rellenar_derecha)]
        ordenar = [('Ordenar A → Z', lambda: s.ordenar(False)), ('Ordenar Z → A', lambda: s.ordenar(True))]
        b.separar()
        b.menu('rellenar', 'Rellenar celdas', lambda c: opciones(rellenar, None, lambda f: f(), c), 'oficina-abajo-symbolic').set_always_show_arrow(False)
        b.menu('ordenar', 'Ordenar la selección por la columna activa', lambda c: opciones(ordenar, None, lambda f: f(), c), 'oficina-lista-symbolic').set_always_show_arrow(False)
        B('fijar', 'oficina-tabla-symbolic', 'Fijar o liberar filas y columnas', s.fijar, True)
        B('valores', 'oficina-n123-symbolic', 'Convertir fórmulas en valores', s.convertir_en_valores)
        quitar = [('Quitar filas', lambda: s.filas('f', -1)), ('Quitar columnas', lambda: s.filas('c', -1))]
        b.menu('quitar', 'Quitar filas o columnas', lambda c: opciones(quitar, None, lambda f: f(), c), 'oficina-quitar-symbolic').set_always_show_arrow(False)
        luego = lambda f: GLib.idle_add(lambda: f() and False)               # deja cerrar el menú antes de abrir otra cosa
        condicional = [(n + '…', lambda k=k: s.nueva_regla(k)) for k, n in Q.TIPOS]
        condicional += [('Ver y cambiar reglas…', s.ver_reglas), ('Quitar de lo elegido', s.quitar_reglas)]
        b.menu('reglas', 'Formato condicional', lambda c: opciones(condicional, None, luego, c, 400), 'oficina-paleta-symbolic').set_always_show_arrow(False)
        desplegable = [('Elegir de la lista (Alt+↓)', s.elegir_de_lista), ('Crear o cambiar lista…', s.crear_lista), ('Quitar lista', s.quitar_lista)]
        b.menu('lista', 'Lista desplegable', lambda c: opciones(desplegable, None, luego, c), 'oficina-casillas-symbolic').set_always_show_arrow(False)
        en_mas = [('Formato condicional…', s.ver_reglas), ('Quitar formato condicional', s.quitar_reglas), *desplegable, ('Exportar esta hoja a CSV…', s.exportar_csv), ('Exportar el libro a .ods…', s.exportar_ods)]
        b.menu('mas', 'Más', lambda c: opciones([('Revisar ortografía…', s.revisar_ortografia), ('Fijar hasta esta celda', s.fijar), ('Dar formato de tabla', s.como_tabla), ('Unir o separar celdas', s.unir), ('Ajustar texto a la celda', s.envolver), ('Quitar formato', s.limpiar_formato), ('Poner enlace…', lambda: s.pedir_enlace()), ('Comentario…', lambda: GLib.timeout_add(150, lambda: s.comentar() and False)), ('Imprimir…', lambda: s.activate_action('win.imprimir', None)),
               ('Tachado', lambda: s.alternar('strike')), ('Todos los bordes', lambda: s.borde('todos')), ('Menos decimales', lambda: s.decimales(-1)), ('Más decimales', lambda: s.decimales(1)), ('Centrar en vertical', lambda: s.vertical('center')), ('Inclinar texto', lambda: s.girar(45)), *ordenar,
               ('Buscar función…', s.buscar_funcion), *rellenar, ('Convertir fórmulas en valores', s.convertir_en_valores),
               *[(n, lambda f=f: luego(f)) for n, f in en_mas], *insertar, *quitar, *editar], None, lambda f: f(), c), 'oficina-puntos-symbolic').set_always_show_arrow(False)
        B('plegar', 'oficina-plegar-symbolic', 'Ocultar la barra (F10)', lambda: s.activate_action('win.formato', None))
        b.adaptar('u', 'girar', 'ajustar', 'tabla', 'unir', 'vert', 'strike', 'menosd', 'masd', 'imprimir', 'buscar', 'nota', 'enlace', 'letra', 'borde', 'brocha', 'zoom', 'num', 'menos', 'mast', 'por', 'peso', 'valores', 'quitar', 'fijar', 'lista', 'reglas', 'ordenar', 'rellenar', 'filtro', 'grafica', 'sigma', 'editar', 'insertar')
        for control in b.p.values():
            control.set_hexpand(True)

    def estado(s, b):
        x = s._celda(); f = x.font if x is not None else None; b.texto('zoom', '%d%%' % round(s.escala * 100)); b.texto('letra', (f.name if f else None) or 'Arial'); b.texto('tam', '%g' % ((f.sz if f else 11) or 11)); al = x.alignment if x is not None else None
        for k in ('b', 'i', 'u', 'strike'): b.marcar(k, f and getattr(f, k))
        b.marcar('fijar', s.h.freeze_panes)
        b.marcar('filtro', s.h.auto_filter.ref); b.marcar('brocha', s.r.brocha); b.p['color'].raya.poner(s.l.color(f.color) if f and s.l.color(f.color) != '000000' else None); b.p['fondo'].raya.poner((s.l.color(x.fill.fgColor) if x is not None and x.fill.patternType not in (None, 'none') else None) or ('5E5C64' if oscuro() else 'DEDDDA')); b.marcar('ajustar', al and al.wrap_text)
        b.p['alinear'].set_icon_name('oficina-%s-symbolic' % {'center': 'center', 'right': 'right'}.get(al.horizontal if al else None, 'left')); b.p['vert'].set_icon_name('oficina-%s-symbolic' % {'top': 'arriba', 'center': 'medio'}.get(al.vertical if al else None, 'abajo'))
        b.p['des'].set_sensitive(bool(s.l.hechos)); b.p['reh'].set_sensitive(bool(s.l.deshechos))
