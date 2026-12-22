"""Imágenes del documento: elegirlas, cambiar su tamaño con los tiradores, recortar, girar, borde y descripción."""
import copy, io, os
import elegir
from comun import *
from gi.repository import Gio
from documento import NS, Obj, etree, parse_xml, qn

EMU = 9525            # por pixel
CM = 96 / 2.54
A = NS['a']
TIRADORES = [(0, 0), (.5, 0), (1, 0), (1, .5), (1, 1), (.5, 1), (0, 1), (0, .5)]
CURSORES = ['nw-resize', 'n-resize', 'ne-resize', 'e-resize', 'se-resize', 's-resize', 'sw-resize', 'w-resize']
EXT = ('.png', '.jpg', '.jpeg', '.gif', '.bmp', '.tif', '.tiff')


# ----- el dibujo dentro del archivo -----
def copia(o): return Obj('imagen', [copy.deepcopy(e) for e in o.elems], o.etiqueta, o.datos, o.tam)
def _uno(o, ruta): return next((x for e in o.elems for x in e.iterfind('.//' + ruta, NS)), None)
def _sp(o): return next((x for e in o.elems for x in e.iter('{http://schemas.openxmlformats.org/drawingml/2006/picture}spPr')), None)


def medir(o, w, h):
    """Pone el tamaño en pixeles."""
    w, h = max(w, 8), max(h, 8); o.tam = (w, h); sp = _sp(o)
    for e in [_uno(o, 'wp:extent')] + ([sp.find('a:xfrm/a:ext', NS)] if sp is not None else []):
        if e is not None: e.set('cx', str(int(round(w * EMU)))); e.set('cy', str(int(round(h * EMU))))


def recorte(o):
    """Partes escondidas (izquierda, arriba, derecha, abajo), de 0 a 1."""
    e = _uno(o, 'a:srcRect')
    try: return tuple(min(max(int(e.get(k, 0)) / 100000, 0), .95) for k in 'ltrb') if e is not None else (0, 0, 0, 0)
    except ValueError: return 0, 0, 0, 0


def recortar(o, r):
    """Cambia el recorte sin estirar la imagen."""
    a = recorte(o); w, h = o.tam; W, H = w / max(1 - a[0] - a[2], .05), h / max(1 - a[1] - a[3], .05); e = _uno(o, 'a:srcRect')
    if e is not None: e.getparent().remove(e)
    if any(x > .001 for x in r):
        e = etree.Element('{%s}srcRect' % A); [e.set(k, str(int(x * 100000))) for k, x in zip('ltrb', r)]; _uno(o, 'a:blip').addnext(e)
    medir(o, W * (1 - r[0] - r[2]), H * (1 - r[1] - r[3]))


def borde(o):
    """(color, grosor en puntos) o None."""
    sp = _sp(o); e = sp.find('a:ln', NS) if sp is not None else None; c = e.find('a:solidFill/a:srgbClr', NS) if e is not None else None
    return (c.get('val'), int(e.get('w', 9525)) / 12700) if c is not None else None


def bordear(o, color, grosor=1.5):
    sp = _sp(o)
    if sp is None: return
    for e in sp.findall('a:ln', NS): sp.remove(e)
    if not color: return
    e = parse_xml('<a:ln xmlns:a="%s" w="%d"><a:solidFill><a:srgbClr val="%s"/></a:solidFill></a:ln>' % (A, int(grosor * 12700), color))
    i = next((i for i, x in enumerate(sp) if etree.QName(x).localname in ('effectLst', 'effectDag', 'scene3d', 'sp3d', 'extLst')), len(sp)); sp.insert(i, e)


def descripcion(o): e = _uno(o, 'wp:docPr'); return (e.get('descr') or '') if e is not None else ''
def describir(o, t): e = _uno(o, 'wp:docPr'); e.set('descr', t) if e is not None else None


def cambiar_datos(doc, o, datos, tam=None):
    """Pone otra imagen en el mismo lugar; conserva el ancho si no se pide otro tamaño."""
    rid, im = doc.parte.get_or_add_image(io.BytesIO(datos)); _uno(o, 'a:blip').set(qn('r:embed'), rid); e = _uno(o, 'a:srcRect')
    if e is not None: e.getparent().remove(e)
    o.datos = datos; w = o.tam[0]; medir(o, *(tam or (w, w * im.px_height / max(im.px_width, 1))))


def girar(doc, o, como):
    """'der', 'izq', 'h' (espejo) o 'v' (de cabeza). Deja aplicado el recorte."""
    from PIL import Image
    im = Image.open(io.BytesIO(o.datos)); f = im.format if im.format in ('JPEG', 'PNG') else 'PNG'; w, h = im.size; a = recorte(o); tam = o.tam
    im = im.crop((int(w * a[0]), int(h * a[1]), max(int(w * (1 - a[2])), int(w * a[0]) + 1), max(int(h * (1 - a[3])), int(h * a[1]) + 1)))
    im = im.transpose({'der': Image.Transpose.ROTATE_270, 'izq': Image.Transpose.ROTATE_90, 'h': Image.Transpose.FLIP_LEFT_RIGHT, 'v': Image.Transpose.FLIP_TOP_BOTTOM}[como])
    if f == 'PNG' and im.mode not in ('1', 'L', 'LA', 'P', 'RGB', 'RGBA'): im = im.convert('RGBA')
    b = io.BytesIO(); im.save(b, f, **({'quality': 95} if f == 'JPEG' else {})); cambiar_datos(doc, o, b.getvalue(), tam[::-1] if como in ('der', 'izq') else tam)


# ----- en pantalla -----
class Foto(GObject.Object, Gdk.Paintable):
    """Imagen dentro del texto. Si está elegida dibuja su marco y sus tiradores."""
    def __init__(s, textura, o, ed):
        super().__init__(); s.t, s.p, s.elegida, s.letrero = textura, ed, False, ''; s.w, s.h = o.tam; s.rec, s.borde = recorte(o), borde(o)
    def _k(s): return min(1, s.p.ancho_util() / max(s.w, 1)) * s.p.escala
    def do_get_intrinsic_width(s): return max(int(s.w * s._k()), 1)
    def do_get_intrinsic_height(s): return max(int(s.h * s._k()), 1)
    def do_get_flags(s): return Gdk.PaintableFlags(0)
    def poner(s, w, h): s.w, s.h = w, h; s.invalidate_size()
    def elegir(s, si): s.elegida = si; s.letrero = ''; s.invalidate_contents()
    def do_snapshot(s, sn, w, h):
        l, t, r, b = s.rec; W, H = w / max(1 - l - r, .05), h / max(1 - t - b, .05); todo = Graphene.Rect().init(0, 0, w, h)
        sn.push_clip(todo); sn.append_texture(s.t, Graphene.Rect().init(-l * W, -t * H, W, H)); sn.pop()
        def marco(g, c): q = Gsk.RoundedRect(); q.init_from_rect(todo, 0); sn.append_border(q, [g] * 4, [c] * 4)
        if s.borde: marco(max(s.borde[1] * 96 / 72 * s._k(), 1), rgba(s.borde[0]))
        if not s.elegida: return
        az = acento('.docx'); marco(2, az); blanco = rgba('FFFFFF')
        for fx, fy in TIRADORES:
            x, y = fx * (w - 10), fy * (h - 10); q = Gsk.RoundedRect(); q.init_from_rect(Graphene.Rect().init(x, y, 10, 10), 5)
            sn.push_rounded_clip(q); sn.append_color(blanco, Graphene.Rect().init(x, y, 10, 10)); sn.pop(); sn.append_border(q, [2] * 4, [az] * 4)
        if s.letrero:
            c = s.p.v.create_pango_layout(s.letrero); a, z = c.get_pixel_size(); q = Graphene.Rect().init(w / 2 - a / 2 - 8, h / 2 - z / 2 - 4, a + 16, z + 8); e = Gsk.RoundedRect(); e.init_from_rect(q, 6)
            sn.push_rounded_clip(e); sn.append_color(rgba('241F31'), q); sn.pop(); sn.save(); sn.translate(Graphene.Point().init(w / 2 - a / 2, h / 2 - z / 2)); sn.append_layout(c, blanco); sn.restore()


class ConImagenes:
    """Lo que un editor (el cuerpo o una celda) sabe hacer con sus imágenes."""
    _foto = None; _tira = None

    def preparar_imagenes(s):
        g = Gtk.GestureDrag(button=1, propagation_phase=Gtk.PropagationPhase.CAPTURE); g.connect('drag-begin', s._tira_de); g.connect('drag-update', s._tirando); g.connect('drag-end', s._tiro); s.v.add_controller(g)
        m = Gtk.EventControllerMotion(); m.connect('motion', s._sobre); s.v.add_controller(m)

    def imagen_en(s, it):
        K = s.tag_de(it, 'K'); return K.obj if K and K.obj.tipo == 'imagen' and it.get_paintable() else None

    def imagen(s):
        """(posición, objeto, dibujo) de la imagen elegida, o None."""
        a, z = s._sel()
        if z != a + 1: return None
        it = s.b.get_iter_at_offset(a); o = s.imagen_en(it); return (a, o, it.get_paintable()) if o and isinstance(it.get_paintable(), Foto) else None

    def marcar_imagen(s):
        """Muestra los tiradores solo en la imagen elegida."""
        i = s.imagen(); f = i[2] if i else None
        if f is s._foto: return
        if s._foto: s._foto.elegir(False)
        s._foto = f
        if f and not s.solo: f.elegir(True)

    def elegir_imagen(s, pos):
        # Sin pasar por el portapapeles del clic central: en X11 un aviso atrasado de ese portapapeles quita la selección recién hecha.
        c = s.v.get_primary_clipboard() if s.v.get_realized() else None
        if c: s.b.remove_selection_clipboard(c)
        s.b.select_range(s.b.get_iter_at_offset(pos), s.b.get_iter_at_offset(pos + 1))
        if c: s.b.add_selection_clipboard(c)
        s.v.grab_focus(); s.marcar_imagen(); s.sincronizar()

    def lugar_imagen(s, pos, f):
        """Rectángulo de la imagen en coordenadas de la vista."""
        it = s.b.get_iter_at_offset(pos); z = s.v.get_iter_location(it); w, h = f.do_get_intrinsic_width(), f.do_get_intrinsic_height(); R = s.tag_de(it, 'R'); P = s.tag_de(it, 'P'); e = {**(P.efectivo if P else {}), **(R.efectivo if R else {})}
        d = Pango.FontDescription.from_string(familia(e.get('fuente'), s.familias) or 'Sans'); d.set_size(int(e.get('sz', 11) * s.escala * Pango.SCALE)); m = s.v.get_pango_context().get_metrics(d, None); baja = m.get_descent() / Pango.SCALE
        x, y = s.v.buffer_to_window_coords(Gtk.TextWindowType.WIDGET, z.x, z.y); return x, y + max((z.height - h - baja) / 2, 0), w, h

    def _tirador(s, x, y):
        i = s.imagen()
        if not i or s.solo: return None
        a, b, w, h = s.lugar_imagen(i[0], i[2])
        n = [(abs(a + 5 + fx * (w - 10) - x) + abs(b + 5 + fy * (h - 10) - y), k) for k, (fx, fy) in enumerate(TIRADORES) if abs(a + 5 + fx * (w - 10) - x) < 11 and abs(b + 5 + fy * (h - 10) - y) < 11]
        return min(n)[1] if n else None

    def _sobre(s, c, x, y):
        k = s._tira[0] if s._tira else s._tirador(x, y); n = CURSORES[k] if k is not None else 'text'
        if n != getattr(s, '_cursor_img', 'text'): s._cursor_img = n; s.v.set_cursor_from_name(n)

    def _tira_de(s, g, x, y):
        k = s._tirador(x, y)
        if k is None: g.set_state(Gtk.EventSequenceState.DENIED); return
        g.set_state(Gtk.EventSequenceState.CLAIMED); i = s.imagen(); s._tira = (k, i, i[2].w, i[2].h, i[2]._k())

    def _tirando(s, g, dx, dy):
        if not s._tira: return
        k, (_, _, f), w, h, z = s._tira; fx, fy = TIRADORES[k]; w0 = w * z / s.escala; h0 = h * z / s.escala      # tamaño con el que se ve
        a = w0 + (dx if fx == 1 else -dx if fx == 0 else 0) / s.escala; b = h0 + (dy if fy == 1 else -dy if fy == 0 else 0) / s.escala; libre = bool(g.get_current_event_state() & Gdk.ModifierType.SHIFT_MASK)
        if fx != .5 and fy != .5 and not libre: q = max(a / w0, b / h0, 16 / min(w0, h0)); a, b = w0 * q, h0 * q
        tope = s.ancho_util()
        if a > tope: b = b * tope / a if fx != .5 and fy != .5 and not libre else b; a = tope
        f.letrero = '%.1f × %.1f cm' % (max(a, 16) / CM, max(b, 16) / CM); f.poner(max(a, 16), max(b, 16)); s.v.queue_resize()

    def _tiro(s, g, dx, dy):
        if not s._tira: return
        _, (pos, o, f), w, h, _ = s._tira; s._tira = None; a, b = f.w, f.h; f.letrero = ''
        if abs(a - w) > .5 or abs(b - h) > .5: f.poner(w, h); s.con_imagen(lambda n: medir(n, a, b))
        else: f.invalidate_contents()

    def con_imagen(s, f):
        """Cambia la imagen elegida con f(copia del objeto) y la deja elegida. Se puede deshacer."""
        i = s.imagen()
        if not i or s.solo: return
        pos, o, _ = i; n = copia(o)
        try: f(n); s.que_quepa(n)
        except Exception as e: return s.avisar('Con esta imagen no se puede: ' + (str(e) or type(e).__name__))
        def g():
            it = s.b.get_iter_at_offset(pos); tags = [t for t in it.get_tags() if getattr(t, 'clase', '') in ('R', 'L')]; s.b.delete(it, s.b.get_iter_at_offset(pos + 1)); s.poner_obj(s.b.get_iter_at_offset(pos), n)
            for t in tags: s.poner(t, pos, pos + 1)
        s.accion(g); s.elegir_imagen(pos)

    def que_quepa(s, o):
        """Una imagen nunca es más alta que el espacio de la hoja."""
        g = getattr(s, 'pag', s).hoja_px; alto = g['h'] - g['top'] - g['bottom'] - 30; w, h = o.tam
        if h > alto > 50: medir(o, w * alto / h, alto)

    def tam_imagen(s, w=None, h=None):
        """Cambia el ancho o el alto (pixeles) sin deformarla."""
        def f(o): a, b = o.tam; k = w / a if w else h / b; medir(o, a * k, b * k)
        s.con_imagen(f)

    def original_imagen(s):
        def f(o): recortar(o, (0, 0, 0, 0)); bordear(o, None); t = Gdk.Texture.new_from_bytes(GLib.Bytes.new(o.datos)); w, h = t.get_width(), t.get_height(); k = min(1, s.ancho_util() / w); medir(o, w * k, h * k)
        s.con_imagen(f)

    def girar_imagen(s, como): s.con_imagen(lambda o: girar(s.doc, o, como))
    def bordear_imagen(s, c): s.con_imagen(lambda o: bordear(o, c))
    def reemplazar_imagen(s, ruta): s.con_imagen(lambda o: cambiar_datos(s.doc, o, open(ruta, 'rb').read()))
    def recortar_imagen(s):
        i = s.imagen()
        if i: Recorte(s, i[1]).present(s.v.get_root())
    def quitar_imagen(s):
        i = s.imagen()
        if i: s.accion(lambda: s.b.delete(s.b.get_iter_at_offset(i[0]), s.b.get_iter_at_offset(i[0] + 1)))

    def guardar_imagen(s):
        i = s.imagen()
        if not i: return
        from PIL import Image
        try: e = {'JPEG': '.jpg', 'GIF': '.gif', 'BMP': '.bmp', 'TIFF': '.tif'}.get(Image.open(io.BytesIO(i[1].datos)).format, '.png')
        except Exception: e = '.png'
        def listo(f):
            try: guardar_atomico(f, lambda t: open(t, 'wb').write(i[1].datos)); s.avisar('Imagen guardada')
            except (OSError, TypeError): s.avisar('No se pudo guardar la imagen')
        elegir.guardar(s.v.get_root(), 'Guardar imagen', 'imagen' + e, listo)


class Marco(Gtk.Widget):
    """La imagen completa con un rectángulo que se arrastra para elegir qué parte queda."""
    def __init__(s, o):
        super().__init__(hexpand=True, vexpand=True, height_request=320); s.t = Gdk.Texture.new_from_bytes(GLib.Bytes.new(o.datos)); s.r = list(recorte(o)); s.k = None
        g = Gtk.GestureDrag(); g.connect('drag-begin', s._baja); g.connect('drag-update', s._va); g.connect('drag-end', lambda *_: setattr(s, 'k', None)); s.add_controller(g)
    def geo(s): W, H = s.get_width() - 24, s.get_height() - 24; w, h = s.t.get_width(), s.t.get_height(); k = min(W / w, H / h); return 12 + (W - w * k) / 2, 12 + (H - h * k) / 2, w * k, h * k
    def caja(s): x, y, w, h = s.geo(); l, t, r, b = s.r; return x + l * w, y + t * h, w * (1 - l - r), h * (1 - t - b)
    def _baja(s, g, x, y):
        a, b, w, h = s.caja(); c = [(abs(a + fx * w - x) + abs(b + fy * h - y), (fx, fy)) for fx, fy in TIRADORES if abs(a + fx * w - x) < 16 and abs(b + fy * h - y) < 16]
        s.k = min(c)[1] if c else 'todo' if a < x < a + w and b < y < b + h else None; s.ini = list(s.r)
    def _va(s, g, dx, dy):
        if not s.k: return
        _, _, w, h = s.geo(); l, t, r, b = s.ini; u, v = dx / w, dy / h
        if s.k == 'todo': u = min(max(u, -l), r); v = min(max(v, -t), b); s.r = [l + u, t + v, r - u, b - v]
        else:
            fx, fy = s.k
            if fx == 0: l = min(max(l + u, 0), .95 - r)
            if fx == 1: r = min(max(r - u, 0), .95 - l)
            if fy == 0: t = min(max(t + v, 0), .95 - b)
            if fy == 1: b = min(max(b - v, 0), .95 - t)
            s.r = [l, t, r, b]
        s.queue_draw()
    def do_snapshot(s, sn):
        R = lambda *a: Graphene.Rect().init(*a); x, y, w, h = s.geo(); sn.append_texture(s.t, R(x, y, w, h)); a, b, c, d = s.caja(); som = rgba('000000'); som.alpha = .55
        for q in (R(x, y, w, b - y), R(x, b + d, w, y + h - b - d), R(x, b, a - x, d), R(a + c, b, x + w - a - c, d)): sn.append_color(som, q)
        az = acento('.docx'); q = Gsk.RoundedRect(); q.init_from_rect(R(a, b, c, d), 0); sn.append_border(q, [2] * 4, [az] * 4)
        for fx, fy in TIRADORES: e = R(a + fx * c - 6, b + fy * d - 6, 12, 12); q = Gsk.RoundedRect(); q.init_from_rect(e, 6); sn.push_rounded_clip(q); sn.append_color(rgba('FFFFFF'), e); sn.pop(); sn.append_border(q, [2] * 4, [az] * 4)


class Recorte(Adw.Dialog):
    def __init__(s, ed, o):
        super().__init__(title='Recortar imagen', content_width=560, content_height=480); s.m = Marco(o); s.ed = ed; ok = Gtk.Button(label='Recortar', css_classes=['suggested-action']); ok.connect('clicked', lambda *_: s.listo())
        no = Gtk.Button(label='Cancelar'); no.connect('clicked', lambda *_: s.close()); todo = Gtk.Button(label='Imagen completa', margin_bottom=12, halign=Gtk.Align.CENTER, css_classes=['flat']); todo.connect('clicked', lambda *_: (setattr(s.m, 'r', [0, 0, 0, 0]), s.m.queue_draw()))
        h = Adw.HeaderBar(show_end_title_buttons=False, show_start_title_buttons=False); h.pack_start(no); h.pack_end(ok); v = Adw.ToolbarView(content=caja(s.m, todo, vertical=True)); v.add_top_bar(h); s.set_child(v)
    def listo(s): r = tuple(s.m.r); s.close(); s.ed.con_imagen(lambda o: recortar(o, r))
