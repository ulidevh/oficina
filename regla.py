"""Reglas del documento, en centímetros. La horizontal mueve las sangrías del párrafo."""
from comun import *
CM = 96 / 2.54
def R(x, y, w, h): return Graphene.Rect().init(x, y, w, h)


class Regla(Gtk.Widget):
    def __init__(s, pag, vertical=False):
        super().__init__(); s.p, s.vert, s.mueve, s.ancho = pag, vertical, None, 0; s.set_overflow(Gtk.Overflow.HIDDEN); s.add_css_class('regla')
        s.set_size_request(*((20, -1) if vertical else (-1, 24)))
        s.update_property([Gtk.AccessibleProperty.LABEL], ['Regla vertical' if vertical else 'Regla'])
        if vertical or not hasattr(pag, 'sangria'): return
        g = Gtk.GestureDrag(); g.connect('drag-begin', s._toma); g.connect('drag-update', s._va); g.connect('drag-end', s._suelta); s.add_controller(g)
        m = Gtk.EventControllerMotion(); m.connect('motion', lambda c, x, y: s.set_cursor_from_name('col-resize' if s.cerca(x, y) else None)); s.add_controller(m)
    def do_size_allocate(s, w, h, b):
        if not s.vert and w != s.ancho and hasattr(s.p, 'acomodar'): s.ancho = w; GLib.idle_add(lambda: s.p.acomodar(w) and False)

    def medidas(s):
        """(inicio del papel, inicio del texto, fin del texto, fin del papel) en pixeles de esta regla."""
        v, z, g = s.p.v, s.p.escala, s.p.hoja_px
        if s.vert:
            a, alto = s.p.paginas.actual(); y = v.buffer_to_window_coords(Gtk.TextWindowType.WIDGET, 0, int(a))[1]; return y - g['top'] * z, y, y + alto, y + alto + g['bottom'] * z      # la hoja del cursor
        ok, r = v.compute_bounds(s)
        if not ok: return 0, 0, 0, 0
        x, w = r.get_x(), r.get_width(); return x, x + v.get_left_margin(), x + w - v.get_right_margin(), x + w

    def cm(s): return CM * s.p.escala

    def marcas(s):
        """Posición de primera línea, sangría izquierda y derecha."""
        _, a, z, _ = s.medidas(); k = 96 / 1440 * s.p.escala; e = {**s.p.sangria(), **(s.mueve or {})}
        return {'pri': a + (e['izq'] + e['pri']) * k, 'izq': a + e['izq'] * k, 'der': z - e['der'] * k}

    def cerca(s, x, y):
        m = s.marcas(); orden = ('pri', 'izq', 'der') if y < 13 else ('izq', 'der', 'pri')
        return next((n for n in orden if abs(m[n] - x) < 8), None)

    def _toma(s, g, x, y):
        n = s.cerca(x, y)
        if not n or s.p.solo: g.set_state(Gtk.EventSequenceState.DENIED); return
        s.cual, s.mueve, s.antes = n, {}, s.p.sangria()
    def _va(s, g, dx, dy):
        if s.mueve is None: return
        d = dx / (96 / 1440 * s.p.escala); e = s.antes; paso = 1440 / 2.54 / 4; a = {'pri': e['izq'] + e['pri'], 'izq': e['izq'], 'der': e['der']}[s.cual]
        v = max(round((a + (-d if s.cual == 'der' else d)) / paso) * paso, 0); s.mueve = {s.cual: v - e['izq'] if s.cual == 'pri' else v}
        if s.cual == 'izq': s.mueve['pri'] = max(e['pri'], -v)
        s.queue_draw()
    def _suelta(s, g, dx, dy):
        m, s.mueve = s.mueve, None
        if m and any(abs(m[k] - s.antes[k]) > 1 for k in m): s.p.poner_sangria(**m)
        s.queue_draw()

    def do_snapshot(s, sn):
        W, H = s.get_width(), s.get_height(); a, b, c, d = s.medidas(); u = s.cm(); largo = H if s.vert else W; gris = s.get_color(); gris.alpha = .7; raya = s.get_color(); raya.alpha = .35
        if d <= a: return
        cada = 1 if u > 24 else 2 if u > 14 else 5; f = s.get_pango_context().get_font_description().copy(); f.set_absolute_size(11 * Pango.SCALE); i = int((max(a, 0) - b) / u * 4) - 1
        while (p := b + i * u / 4) <= min(d, largo):
            if p >= a - 1 and i:
                if i % 4 == 0 and (i // 4) % cada == 0:
                    l = s.create_pango_layout(str(abs(i // 4))); l.set_font_description(f); w, h = l.get_pixel_size(); sn.save()
                    if s.vert: sn.translate(Graphene.Point().init((W - h) / 2 - 1, p + w / 2)); sn.rotate(-90)
                    else: sn.translate(Graphene.Point().init(p - w / 2, 2))
                    sn.append_layout(l, gris); sn.restore()
                elif u > 24 or i % 4 == 0: t = 6 if i % 2 == 0 else 3; sn.append_color(raya, R(W - t, int(p), t, 1) if s.vert else R(int(p), H - t, 1, t))
            i += 1
        if s.vert: return
        az = acento('.docx')
        for n, x in s.marcas().items():
            if n == 'pri': sn.append_color(az, R(x - 5, 9, 10, 4)); continue
            t = Gsk.PathBuilder.new(); t.move_to(x - 5, 14); t.line_to(x + 5, 14); t.line_to(x, 20); t.close(); sn.append_fill(t.to_path(), Gsk.FillRule.WINDING, az)


class ReglaLienzo(Regla):
    """Regla de una diapositiva: cuenta desde su orilla."""
    def medidas(s):
        l = s.p.lz; k, x, y = l.geo(); a, n = (y, s.p.pin.alto * k) if s.vert else (x, s.p.pin.ancho * k); return a, a, a + n, a + n
    def cm(s): return s.p.lz.geo()[0] * 72 / 2.54
    def marcas(s): return {}
