"""PDF en vectores: pasa nodos de dibujo de GTK a cairo. PyGObject solo entrega un cairo_t si está pycairo; con ctypes no hace falta."""
import ctypes
from sistema import MAC


class SinVectores(Exception):
    """Este equipo no puede hacer el PDF en vectores."""


def _biblioteca():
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
    }
    try:
        for n, (vuelve, recibe) in firmas.items():
            f = getattr(g, n)
            f.restype, f.argtypes = vuelve, recibe
    except AttributeError as e:
        raise SinVectores(str(e)) from e
    return g


def _puntero(nodo):
    """Dirección del GskRenderNode: PyGObject la usa como hash. Se confirma con repr, porque una dirección equivocada cerraría la app."""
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
