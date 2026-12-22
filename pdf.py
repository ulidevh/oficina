"""PDF en vectores con cairo. PyGObject solo entrega un cairo_t si está pycairo; con ctypes no hace falta.
`escribir` pasa nodos de dibujo de GTK (diapositivas); `Lienzo` dibuja directo: letras de Pango con su texto, rayas, imágenes y enlaces (documentos y hojas)."""
import ctypes
import io
import re
import uuid
from sistema import MAC
from gi.repository import Pango, PangoCairo


class SinVectores(Exception):
    """Este equipo no puede hacer el PDF en vectores."""


_lista = None


def _biblioteca():
    global _lista
    if _lista is not None:
        return _lista
    nombres = ['libgtk-4.so.1']
    if MAC:
        nombres = ['libgtk-4.1.dylib', '/opt/homebrew/lib/libgtk-4.1.dylib', '/usr/local/lib/libgtk-4.1.dylib']
    for n in nombres:
        try:
            g = ctypes.CDLL(n)          # GTK ya trae cairo: sus funciones se encuentran desde aquí
            break
        except OSError:
            continue
    else:
        raise SinVectores('no se encontró GTK')
    puntero, doble = ctypes.c_void_p, ctypes.c_double
    firmas = {
        'cairo_pdf_surface_create': (puntero, [ctypes.c_char_p, doble, doble]),
        'cairo_create': (puntero, [puntero]),
        'cairo_show_page': (None, [puntero]),
        'cairo_status': (ctypes.c_int, [puntero]),
        'cairo_destroy': (None, [puntero]),
        'cairo_surface_finish': (None, [puntero]),
        'cairo_surface_status': (ctypes.c_int, [puntero]),
        'cairo_surface_destroy': (None, [puntero]),
        'gsk_render_node_draw': (None, [puntero, puntero]),
        'cairo_pdf_surface_set_size': (None, [puntero, doble, doble]),
        'cairo_pdf_surface_set_metadata': (None, [puntero, ctypes.c_int, ctypes.c_char_p]),
        'cairo_pdf_surface_add_outline': (ctypes.c_int, [puntero, ctypes.c_int, ctypes.c_char_p, ctypes.c_char_p, ctypes.c_int]),
        'cairo_tag_begin': (None, [puntero, ctypes.c_char_p, ctypes.c_char_p]),
        'cairo_tag_end': (None, [puntero, ctypes.c_char_p]),
        'cairo_save': (None, [puntero]),
        'cairo_restore': (None, [puntero]),
        'cairo_translate': (None, [puntero, doble, doble]),
        'cairo_scale': (None, [puntero, doble, doble]),
        'cairo_rotate': (None, [puntero, doble]),
        'cairo_new_path': (None, [puntero]),
        'cairo_rectangle': (None, [puntero, doble, doble, doble, doble]),
        'cairo_clip': (None, [puntero]),
        'cairo_fill': (None, [puntero]),
        'cairo_stroke': (None, [puntero]),
        'cairo_paint_with_alpha': (None, [puntero, doble]),
        'cairo_move_to': (None, [puntero, doble, doble]),
        'cairo_line_to': (None, [puntero, doble, doble]),
        'cairo_curve_to': (None, [puntero] + [doble] * 6),
        'cairo_set_line_width': (None, [puntero, doble]),
        'cairo_set_line_cap': (None, [puntero, ctypes.c_int]),
        'cairo_set_dash': (None, [puntero, ctypes.POINTER(doble), ctypes.c_int, doble]),
        'cairo_set_source_rgba': (None, [puntero, doble, doble, doble, doble]),
        'cairo_set_source_surface': (None, [puntero, puntero, doble, doble]),
        'cairo_image_surface_create_for_data': (puntero, [puntero, ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int]),
        'cairo_surface_set_mime_data': (ctypes.c_int, [puntero, ctypes.c_char_p, puntero, ctypes.c_ulong, puntero, puntero]),
        'pango_cairo_update_context': (None, [puntero, puntero]),
        'pango_cairo_show_layout_line': (None, [puntero, puntero]),
        'pango_cairo_show_layout': (None, [puntero, puntero]),
        'pango_layout_get_line_readonly': (puntero, [puntero, ctypes.c_int]),
    }
    try:
        for n, (vuelve, recibe) in firmas.items():
            f = getattr(g, n)
            f.restype, f.argtypes = vuelve, recibe
    except AttributeError as e:
        raise SinVectores(str(e)) from e
    _lista = g
    return g


def _puntero(nodo):
    """Dirección del objeto de C (un nodo de dibujo, un texto de Pango): PyGObject la usa como hash. Se confirma con repr, porque una dirección equivocada cerraría la app."""
    p = hash(nodo)
    if p <= 0 or (str(p) not in repr(nodo) and '%x' % p not in repr(nodo)):
        raise SinVectores('no se conoce la dirección del dibujo')
    return p


def escribir(ruta, nodos, ancho, alto):
    """Un nodo (o None si la hoja está vacía) por página, en puntos."""
    g = _biblioteca()
    sup = g.cairo_pdf_surface_create(ruta.encode(), ancho, alto)
    cr = g.cairo_create(sup)
    try:
        for n in nodos:
            if n is not None:
                g.gsk_render_node_draw(_puntero(n), cr)
            g.cairo_show_page(cr)
        estado = g.cairo_status(cr)
    finally:
        g.cairo_destroy(cr)
        g.cairo_surface_finish(sup)
        estado_sup = g.cairo_surface_status(sup)
        g.cairo_surface_destroy(sup)
    if estado or estado_sup:
        raise SinVectores('cairo falló (%d, %d)' % (estado, estado_sup))


# ----- lienzo -----
PUNTO = 1 / Pango.SCALE
_FIG = '[\U0001F000-\U0001F1E5\U0001F200-\U0001FAFF\u231A\u231B\u23E9-\u23EC\u23F0\u23F3\u25FD\u25FE\u2614\u2615\u2648-\u2653\u267F\u2693\u26A1\u26AA\u26AB\u26BD\u26BE\u26C4\u26C5\u26CE\u26D4\u26EA\u26F2\u26F3\u26F5\u26FA\u26FD' \
       '\u2705\u270A\u270B\u2728\u274C\u274E\u2753-\u2755\u2757\u2795-\u2797\u27B0\u27BF\u2B1B\u2B1C\u2B50\u2B55]\uFE0F?|[\u00A9\u00AE\u203C-\u3299]\uFE0F'
_TONO = '[\U0001F3FB-\U0001F3FF]?'
EMOJI = re.compile('[0-9#*]\uFE0F?\u20E3|[\U0001F1E6-\U0001F1FF]{2}|(?:%s)%s(?:\u200D(?:%s|[\u2600-\u27BF])%s)*' % (_FIG, _TONO, _FIG, _TONO))
RAYAS = {'dashed': (3, 2), 'dotted': (1, 1), 'dash-dot': (4, 2, 1, 2), 'dash-dot-dot': (4, 2, 1, 2, 1, 2)}


def _rgb(c):
    c = c[-6:]
    return tuple(int(c[i:i + 2], 16) / 255 for i in (0, 2, 4))


class Imagen:
    """Una foto lista para dibujarse: se guarda una sola vez en el PDF aunque salga en todas las hojas. Las JPEG van tal cual."""
    def __init__(s, datos, max_px=4000):
        from PIL import Image
        g = _biblioteca()
        with Image.open(io.BytesIO(datos)) as im:
            jpeg = im.format == 'JPEG' and im.mode in ('RGB', 'L')
            if max(im.size) > max_px and not jpeg:
                im.thumbnail((max_px, max_px))
            s.w, s.h = im.size
            r, v, a, alfa = im.convert('RGBA').split()
        if alfa.getextrema() == (255, 255):
            r, v, a = (x.tobytes() for x in (r, v, a))
        else:                       # cairo quiere los colores ya multiplicados por la transparencia
            from PIL import ImageChops
            r, v, a = (ImageChops.multiply(x, alfa).tobytes() for x in (r, v, a))
        b = bytearray(s.w * s.h * 4)
        b[0::4], b[1::4], b[2::4], b[3::4] = a, v, r, alfa.tobytes()
        s.px = (ctypes.c_char * len(b)).from_buffer(b)
        s.sup = g.cairo_image_surface_create_for_data(ctypes.addressof(s.px), 0, s.w, s.h, s.w * 4)
        s.vivos = []
        s._adjuntar('application/x-cairo.uuid', uuid.uuid4().hex.encode())
        if jpeg:
            s._adjuntar('image/jpeg', datos)

    @classmethod
    def de_letras(cls, l, w, h, k=4):
        """Un texto de Pango hecho imagen: cairo no sabe pasar a PDF las letras de color. None si no traía color."""
        g, s = _biblioteca(), cls.__new__(cls)
        s.w, s.h, s.vivos = max(round(w * k), 1), max(round(h * k), 1), []
        s.px = (ctypes.c_char * (s.w * s.h * 4))()
        s.sup = g.cairo_image_surface_create_for_data(ctypes.addressof(s.px), 0, s.w, s.h, s.w * 4)
        cr = g.cairo_create(s.sup)
        g.cairo_scale(cr, k, k)
        g.pango_cairo_show_layout(cr, _puntero(l))
        g.cairo_destroy(cr)
        b = s.px.raw
        if b[0::4] == b[1::4] == b[2::4]:
            s.soltar()
            return None
        s._adjuntar('application/x-cairo.uuid', uuid.uuid4().hex.encode())
        return s

    def _adjuntar(s, tipo, datos):
        c = ctypes.create_string_buffer(datos, len(datos))
        s.vivos.append(c)           # cairo no la copia
        _biblioteca().cairo_surface_set_mime_data(s.sup, tipo.encode(), ctypes.addressof(c), len(datos), None, None)

    def soltar(s):
        if s.sup:
            _biblioteca().cairo_surface_destroy(s.sup)
            s.sup = None


class Lienzo:
    """PDF que se escribe hoja por hoja. Todo se mide en puntos desde la esquina de arriba a la izquierda."""
    def __init__(s, ruta, mapa=None):
        s.g = _biblioteca()
        s.sup = s.g.cairo_pdf_surface_create(ruta.encode() if ruta else None, 612, 792)
        s.cr = s.g.cairo_create(s.sup)
        s.hojas, s.abierta, s.fotos = 0, False, {}
        s.ctx = (mapa or PangoCairo.FontMap.get_default()).create_context()
        s.ctx.set_round_glyph_positions(False)
        s.g.pango_cairo_update_context(s.cr, _puntero(s.ctx))         # sin ajustar las letras a los pixeles
        PangoCairo.context_set_resolution(s.ctx, 72)

    # hojas
    def pagina(s, w, h):
        if s.abierta:
            s.g.cairo_show_page(s.cr)
        s.g.cairo_pdf_surface_set_size(s.sup, w, h)
        s.w, s.h, s.abierta = w, h, True
        s.hojas += 1
        e = s.g.cairo_status(s.cr)
        if e:
            raise OSError('cairo falló al escribir el PDF (%d)' % e)

    def titulo(s, t):
        if t:
            s.g.cairo_pdf_surface_set_metadata(s.sup, 0, t.encode())

    def cerrar(s, bien=True):
        """Termina el archivo; si cairo no pudo escribirlo, lanza OSError."""
        if not s.cr:
            return
        if s.abierta:
            s.g.cairo_show_page(s.cr)
        e = s.g.cairo_status(s.cr)
        s.g.cairo_destroy(s.cr)
        s.g.cairo_surface_finish(s.sup)
        e = e or s.g.cairo_surface_status(s.sup)
        s.g.cairo_surface_destroy(s.sup)
        s.cr = s.sup = None
        for f in s.fotos.values():
            if f:
                f.soltar()
        s.fotos.clear()
        if e and bien:
            raise OSError('cairo falló al escribir el PDF (%d)' % e)

    def __enter__(s):
        return s

    def __exit__(s, tipo, *_):
        s.cerrar(tipo is None)

    # dibujo
    def color(s, c, alfa=1):
        s.g.cairo_set_source_rgba(s.cr, *_rgb(c), alfa)

    def rect(s, x, y, w, h, c, alfa=1):
        if w <= 0 or h <= 0:
            return
        s.color(c, alfa)
        s.g.cairo_new_path(s.cr)
        s.g.cairo_rectangle(s.cr, x, y, w, h)
        s.g.cairo_fill(s.cr)

    def raya(s, x0, y0, x1, y1, grueso, c, estilo=None):
        s.color(c)
        guion = RAYAS.get(estilo)
        if guion:
            s.g.cairo_set_dash(s.cr, (ctypes.c_double * len(guion))(*(max(grueso, .75) * k for k in guion)), len(guion), 0)
        s.g.cairo_set_line_width(s.cr, grueso)
        s.g.cairo_set_line_cap(s.cr, 0 if guion else 2)
        s.g.cairo_new_path(s.cr)
        s.g.cairo_move_to(s.cr, x0, y0)
        s.g.cairo_line_to(s.cr, x1, y1)
        s.g.cairo_stroke(s.cr)
        if guion:
            s.g.cairo_set_dash(s.cr, None, 0, 0)

    def figura(s, x, y, w, h, forma, relleno=None, borde=None, grueso=.75):
        """Rectángulo, elipse o línea."""
        g, cr = s.g, s.cr

        def camino():
            g.cairo_new_path(cr)
            if forma == 'ellipse':
                k, rx, ry = .5523, w / 2, h / 2
                cx, cy = x + rx, y + ry
                g.cairo_move_to(cr, cx + rx, cy)
                for a, b in ((1, 0), (0, 1), (-1, 0), (0, -1)):
                    p, q = -b, a            # cuarto de vuelta hacia (p, q)
                    g.cairo_curve_to(cr, cx + rx * (a + k * p), cy + ry * (b + k * q), cx + rx * (p + k * a), cy + ry * (q + k * b), cx + rx * p, cy + ry * q)
            elif forma == 'line':
                g.cairo_move_to(cr, x, y)
                g.cairo_line_to(cr, x + w, y + h)
            else:
                g.cairo_rectangle(cr, x, y, w, h)
        if relleno and forma != 'line':
            s.color(relleno)
            camino()
            g.cairo_fill(cr)
        if borde:
            s.color(borde)
            g.cairo_set_line_width(cr, grueso)
            camino()
            g.cairo_stroke(cr)

    def guardar(s):
        s.g.cairo_save(s.cr)

    def soltar(s):
        s.g.cairo_restore(s.cr)

    def recortar(s, x, y, w, h):
        """Desde aquí y hasta soltar() solo se ve lo que cae dentro."""
        s.guardar()
        s.g.cairo_new_path(s.cr)
        s.g.cairo_rectangle(s.cr, x, y, max(w, 0), max(h, 0))
        s.g.cairo_clip(s.cr)

    def mover(s, x, y, escala=1, giro=0):
        s.g.cairo_translate(s.cr, x, y)
        if giro:
            s.g.cairo_rotate(s.cr, giro * 3.141592653589793 / 180)
        if escala != 1:
            s.g.cairo_scale(s.cr, escala, escala)

    # letras
    def composicion(s, t=''):
        l = Pango.Layout.new(s.ctx)
        l.set_text(t, -1)
        return l

    def texto(s, l, x, y, c='000000', alfa=1):
        """Un texto de Pango completo, con su esquina en (x, y)."""
        s.color(c, alfa)
        s.g.cairo_new_path(s.cr)
        s.g.cairo_move_to(s.cr, x, y)
        s.g.pango_cairo_show_layout(s.cr, _puntero(l))
        for i, _, w, e in s._emojis(l):
            r, it = l.index_to_pos(i), l.get_iter()
            while it.get_index() + it.get_line_readonly().length <= i and it.next_line():
                pass
            s._emoji(e, x + min(r.x, r.x + r.width) * PUNTO, y + it.get_baseline() * PUNTO, w)

    def _emojis(s, l):
        """[(byte, renglón, ancho, texto)] de los emojis del texto. Se busca una sola vez."""
        t = l.get_text()
        if t.isascii():
            return ()
        r = []
        for m in EMOJI.finditer(t):
            i = len(t[:m.start()].encode())
            r.append((i, l.index_to_line_x(i, False)[0], abs(l.index_to_pos(i).width) * PUNTO, m[0]))
        return r

    def _emoji(s, t, x, base, ancho):
        q = Pango.Layout.new(s.ctx.get_font_map().create_context())         # el del PDF no deja usar color
        q.set_text(t, -1)
        q.set_font_description(Pango.FontDescription.from_string('Sans 24'))
        w, h = (v * PUNTO for v in q.get_size())
        if ancho <= 0 or w <= 0:
            return
        if t not in s.fotos:
            s.fotos[t] = Imagen.de_letras(q, w, h)
        if s.fotos[t]:
            k = ancho / w
            s.imagen(s.fotos[t], x, base - q.get_baseline() * PUNTO * k, ancho, h * k)

    def renglon(s, l, i, x, base, c='000000'):
        """El renglón i de un texto de Pango, con su línea de base en `base`."""
        s.color(c)
        s.g.cairo_new_path(s.cr)
        s.g.cairo_move_to(s.cr, x, base)
        s.g.pango_cairo_show_layout_line(s.cr, s.g.pango_layout_get_line_readonly(_puntero(l), i))
        if not hasattr(l, 'emojis'):
            l.emojis = s._emojis(l)
        for b, j, w, e in l.emojis:
            if i == j:
                s._emoji(e, x + min(l.index_to_line_x(b, False)[1], l.index_to_line_x(b, True)[1]) * PUNTO, base, w)

    # imágenes y nodos de GTK
    def foto(s, datos):
        """Imagen (se recuerda) o None si no se sabe leer."""
        k = id(datos)
        if k not in s.fotos:
            try:
                s.fotos[k] = Imagen(datos)
                s.fotos[k].datos = datos            # que nadie más use esa dirección
            except Exception:
                s.fotos[k] = None
        return s.fotos[k]

    def imagen(s, f, x, y, w, h, recorte=(0, 0, 0, 0), alfa=1):
        """La foto en la caja, sin las partes escondidas (izquierda, arriba, derecha, abajo, de 0 a 1)."""
        a, b, c, d = recorte
        W, H = w / max(1 - a - c, .05), h / max(1 - b - d, .05)
        s.recortar(x, y, w, h)
        s.g.cairo_translate(s.cr, x - a * W, y - b * H)
        s.g.cairo_scale(s.cr, W / f.w, H / f.h)
        s.g.cairo_set_source_surface(s.cr, f.sup, 0, 0)
        s.g.cairo_paint_with_alpha(s.cr, alfa)
        s.soltar()

    def nodo(s, n, x=0, y=0, escala=1):
        """Un nodo de dibujo de GTK (las gráficas)."""
        if n is None:
            return
        s.guardar()
        s.mover(x, y, escala)
        s.g.cairo_new_path(s.cr)            # si queda un punto, el texto del nodo sale corrido
        s.g.gsk_render_node_draw(_puntero(n), s.cr)
        s.soltar()

    # enlaces
    @staticmethod
    def _cita(t):
        return "'" + t.replace('\\', '\\\\').replace("'", "\\'") + "'"

    def enlace(s, x, y, w, h, uri=None, destino=None):
        a = 'uri=' + s._cita(uri) if uri else 'dest=' + s._cita(destino)
        s.g.cairo_tag_begin(s.cr, b'Link', ('rect=[%.2f %.2f %.2f %.2f] %s' % (x, y, w, h, a)).encode())
        s.g.cairo_tag_end(s.cr, b'Link')

    def destino(s, nombre, x, y):
        s.g.cairo_tag_begin(s.cr, b'cairo.dest', ('name=%s x=%.2f y=%.2f' % (s._cita(nombre), x, y)).encode())
        s.g.cairo_tag_end(s.cr, b'cairo.dest')

    def indice(s, t, y, padre=0):
        """Entrada del índice lateral que lleva a esta hoja; devuelve su número para colgarle otras."""
        return s.g.cairo_pdf_surface_add_outline(s.sup, padre, t.encode(), ('page=%d pos=[0 %.2f]' % (s.hojas, y)).encode(), 0)
