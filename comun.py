"""Lo que comparten las tres clases de página."""
import os, shutil, tempfile
from weakref import WeakMethod
import gi
gi.require_version('Gtk', '4.0'); gi.require_version('Adw', '1')
from gi.repository import Adw, Gdk, GLib, GObject, Graphene, Gsk, Gtk, Pango
from sistema import MAC, MANDO, SUBINDICE, atajo

COLORES = [('Automático', None), ('Gris', '5E5C64'), ('Rojo', 'C01C28'), ('Naranja', 'C64600'), ('Verde', '26A269'), ('Azul', '1A5FB4'), ('Morado', '813D9C')]
FONDOS = [('Sin color', None), ('Gris', 'DEDDDA'), ('Rojo', 'F9D4D6'), ('Amarillo', 'F9F06B'), ('Verde', 'C6F0D3'), ('Azul', 'CFE3FB'), ('Morado', 'E6D5EE')]

# Atajos de las acciones del documento (doc.*)
ATAJOS_DOC = {'enlace': '<Ctrl>k', 'pegar-simple': '<Ctrl><Shift>v', 'limpiar': '<Ctrl>backslash', 'salto': '<Ctrl>Return', 'comentar': ['<Ctrl><Alt>m', '<Ctrl><Alt><Shift>m'], 'nota-pie': ['<Ctrl><Alt>f', '<Ctrl><Alt><Shift>f'], 'contar': '<Ctrl><Shift>c', 'revisar-ortografia': 'F7', 'tachado': ['<Alt><Shift>5', '<Ctrl><Shift>x'], 'super': '<Ctrl>period', 'sub': SUBINDICE,
          "alinear('left')": '<Ctrl><Shift>l', "alinear('center')": '<Ctrl><Shift>e', "alinear('right')": '<Ctrl><Shift>r', "alinear('both')": '<Ctrl><Shift>j', "lista('decimal')": ['<Ctrl><Shift>F7', '<Ctrl><Shift>7', '<Ctrl><Shift>ampersand', '<Ctrl><Shift>slash'], "lista('bullet')": ['<Ctrl><Shift>F8', '<Ctrl><Shift>8', '<Ctrl><Shift>asterisk', '<Ctrl><Shift>parenleft'], "lista('casilla')": ['<Ctrl><Shift>F9', '<Ctrl><Shift>9', '<Ctrl><Shift>parenright'], 'subir': '<Alt><Shift>Up', 'bajar': '<Alt><Shift>Down'}

# Cutefish usa Ctrl+Super (lo que la app recibe como Ctrl+Alt) para escritorios y ventanas: con flechas, A, F, M, V y 1-8 se usa Ctrl+Alt+Shift.
# Atajos de la hoja de cálculo (hoja.*) y de las diapositivas (dia.*). menu('x') abre el menú x de la barra de formato.
ATAJOS_HOJA = {'revisar-ortografia': 'F7', 'masfila': '<Ctrl><Alt><Shift>Up', 'masfila-abajo': '<Ctrl><Alt><Shift>Down', 'mascol': '<Ctrl><Alt><Shift>Left', 'mascol-der': '<Ctrl><Alt><Shift>Right', 'quitafila': '<Ctrl><Alt>BackSpace', 'quitacol': '<Ctrl><Alt>Delete',
               'hoja-nueva': '<Shift>F11', 'az': '<Ctrl><Alt><Shift>a', 'za': '<Ctrl><Alt><Shift>z', 'unir': '<Ctrl><Alt>u', 'fijar': '<Ctrl><Alt>i', 'filtro': '<Ctrl><Shift>f', 'ajustar': '<Ctrl><Alt>w', 'suma': '<Alt>equal', 'funcion': '<Shift>F3',
               'moneda': ['<Ctrl><Shift>4', '<Ctrl><Shift>dollar'], 'porcentaje': ['<Ctrl><Shift>5', '<Ctrl><Shift>percent'], 'menosd': '<Ctrl><Alt>comma', 'masd': '<Ctrl><Alt>period', 'bordes': ['<Ctrl><Shift>7', '<Ctrl><Shift>ampersand'], 'sinbordes': ['<Ctrl><Shift>minus', '<Ctrl><Shift>underscore'], 'valores': '<Ctrl><Alt><Shift>v',
               "alinear('left')": '<Ctrl><Shift>l', "alinear('center')": '<Ctrl><Shift>e', "alinear('right')": '<Ctrl><Shift>r', 'grafica': '<Ctrl><Alt>g', 'comentar': '<Ctrl><Alt><Shift>m', 'enlace': '<Ctrl>k', 'limpiar': '<Ctrl>backslash',
               "menu('fondo')": '<Ctrl><Alt>b', "menu('color')": '<Ctrl><Alt>c', "menu('num')": '<Ctrl><Alt>n', "menu('borde')": '<Ctrl><Alt><Shift>b'}
ATAJOS_DIA = {'revisar-ortografia': 'F7', 'agregar': '<Ctrl>m', 'duplicar': '<Ctrl>d', 'subir': '<Alt><Shift>Up', 'bajar': '<Alt><Shift>Down', 'quitar': '<Ctrl><Alt>BackSpace', 'texto': '<Ctrl><Alt>x', 'tabla': '<Ctrl><Alt>t', 'imagen': '<Ctrl><Alt>i',
              'comentar': '<Ctrl><Alt><Shift>m', "menu('forma')": '<Ctrl><Alt>s', "menu('fondo')": '<Ctrl><Alt>b', "menu('diseno')": '<Ctrl><Alt>d', "menu('tema')": '<Ctrl><Alt>e', "menu('trans')": '<Ctrl><Alt>r', "menu('organizar')": '<Ctrl><Alt>o',
              "alinear('l')": '<Ctrl><Shift>l', "alinear('ctr')": '<Ctrl><Shift>e', "alinear('r')": '<Ctrl><Shift>r', 'notas': '<Ctrl><Alt>n', 'presentador': '<Shift>F5'}


_UMASK = os.umask(0)          # se lee una sola vez: cambiarla afecta a todos los hilos
os.umask(_UMASK)


def guardar_atomico(ruta, escribir):
    """Escribe en un archivo temporal de la misma carpeta y lo cambia de lugar al final: si algo falla, el original queda intacto."""
    real = os.path.realpath(ruta)
    fd, tmp = tempfile.mkstemp(prefix='.oficina-', suffix=os.path.splitext(real)[1], dir=os.path.dirname(real) or '.')
    os.close(fd)
    try:
        escribir(tmp)
        if os.path.exists(real): shutil.copymode(real, tmp)
        else:
            os.chmod(tmp, 0o666 & ~_UMASK)
        with open(tmp, 'rb') as f: os.fsync(f.fileno())
        os.replace(tmp, real)
    except BaseException:
        if os.path.exists(tmp): os.unlink(tmp)
        raise


# Color propio de cada programa: (fuerte, texto en claro, texto en oscuro)
COLORES_ORIGINALES = {'.docx': ('6C5FC7', '5546B0', 'BDB3FF'), '.xlsx': ('12876F', '0B6B57', '7ADCC3'), '.pptx': ('C4532F', 'A8431F', 'FFB199')}
COLOR = COLORES_ORIGINALES.copy()
def acento(ext): return rgba(COLOR[ext][0])


def oscuro(): return Adw.StyleManager.get_default().get_dark()


def al_cambiar_tema(widget, actualizar):
    """Observa el tema mientras el editor está realizado, sin retener pestañas cerradas."""
    gestor = Adw.StyleManager.get_default()
    llamada = WeakMethod(actualizar)
    conexion = None

    def cambio(*_):
        if funcion := llamada():
            funcion()

    def conectar(*_):
        nonlocal conexion
        conexion = gestor.connect('notify::dark', cambio)
        cambio()

    def desconectar(*_):
        nonlocal conexion
        if conexion is not None:
            gestor.disconnect(conexion)
            conexion = None

    widget.connect('realize', conectar)
    widget.connect('unrealize', desconectar)


def rgba(h, adaptar=False):
    """Color hexadecimal -> Gdk.RGBA. Con `adaptar`, aclara los colores de texto que no se leerían en modo oscuro."""
    c = Gdk.RGBA(); c.parse('#' + h[-6:])
    if adaptar and oscuro():
        l = .3 * c.red + .59 * c.green + .11 * c.blue
        if l < .5:
            k = .62 - l * .5
            c.red, c.green, c.blue = (x + (1 - x) * k for x in (c.red, c.green, c.blue))
    return c


class Pagina(Gtk.Box):
    """Base: modificado, guardar(ruta), deshacer/rehacer, buscar(texto, sentido), formato() -> widget para el menú Aa."""
    modificado = GObject.Property(type=bool, default=False)
    ext = nombre = icono = ''

    def __init__(s):
        super().__init__(orientation=Gtk.Orientation.VERTICAL); s.escala = 1.0
        s.avisar = lambda t: None            # la ventana lo conecta a sus avisos
        s.pedir_imagen = s.pedir_enlace = lambda: None
        s.barra_f = None; s._sinc = 0; s.grupos = {}; s.add_css_class('color-' + s.ext[1:])
    def insert_action_group(s, n, g):
        """Guarda los grupos (doc, hoja, dia) para que la ventana los publique: los atajos de la app se buscan desde la ventana, no desde la pestaña."""
        s.grupos[n] = g; Gtk.Widget.insert_action_group(s, n, g)
    def con_barra(s, contenido, encima=False, tarjeta=None):
        """Pone la barra flotante: encima del contenido o en su propio renglón."""
        s.barra_f = Barra(s); s.herramientas(s.barra_f)
        if tarjeta: s.append(tarjeta(s.barra_f)); s.append(contenido)
        elif encima:
            o = Gtk.Overlay(child=contenido, vexpand=True); s.barra_f.set_valign(Gtk.Align.START); o.add_overlay(s.barra_f); s.append(o)
        else: s.append(s.barra_f); s.append(contenido)
        s.sincronizar()
    def abrir_menu(s, n):
        """Abre el menú n de la barra de formato, como si se pulsara (lo usan los atajos y la Touch Bar)."""
        b = s.barra_f.p.get(n) if s.barra_f else None
        if b is None: return
        if n in s.barra_f.fuera: return s.avisar('«%s» no se usa con lo que está elegido' % b.get_tooltip_text())
        if not s.barra_f.get_mapped(): return s.avisar('Muestra la barra de formato (F10) para usar «%s»' % b.get_tooltip_text())
        s.barra_f.abrir(b)
    def ver_barra(s, v):
        if s.barra_f: s.barra_f.set_visible(v)
    def sincronizar(s):
        if s.barra_f and not s._sinc: s._sinc = GLib.idle_add(s._sincroniza)
    def _sincroniza(s): s._sinc = 0; s.estado(s.barra_f); return False
    def riesgos(s): return []
    def repintar_acento(s): pass
    def zoom(s, d): pass
    def limpiar_busqueda(s): pass
    def tecla(s, accion): return False
    def editando(s): return False            # hay algo a medio escribir o arrastrar
    def confirmar(s): pass                   # termina la edición en curso antes de guardar


# ----- piezas del menú de formato -----
def caja(*hijos, vertical=False, esp=6, **k):
    b = Gtk.Box(orientation=Gtk.Orientation.VERTICAL if vertical else Gtk.Orientation.HORIZONTAL, spacing=esp, **k)
    for h in hijos: b.append(h)
    return b


def boton(icono=None, ayuda='', al=None, texto=None, palanca=False, clases=('flat',)):
    b = (Gtk.ToggleButton if palanca else Gtk.Button)(tooltip_text=atajo(ayuda) or None)
    if texto is not None: b.set_child(Gtk.Label(label=texto, use_markup=True))
    else: b.set_icon_name(icono)
    for c in clases: b.add_css_class(c)
    if ayuda: b.update_property([Gtk.AccessibleProperty.LABEL], [ayuda])
    b.set_focus_on_click(False)
    if al: b.connect('clicked', lambda *_: al())
    return b


def fila(*botones):
    b = caja(*botones, esp=3); b.set_homogeneous(True); return b


def titulo(t):
    l = Gtk.Label(label=t, xalign=0); l.add_css_class('caption'); l.add_css_class('dim-label'); return l


def paleta(colores, al):
    b = caja(esp=3); b.set_homogeneous(True)
    for n, c in colores:
        x = Gtk.Button(child=Punto(c), tooltip_text=n); x.add_css_class('flat'); x.add_css_class('punto'); x.set_focus_on_click(False)
        x.update_property([Gtk.AccessibleProperty.LABEL], [n]); x.connect('clicked', lambda _, c=c: al(c)); b.append(x)
    return b


GRANDE = ('000000 434343 666666 999999 B7B7B7 CCCCCC D9D9D9 EFEFEF F3F3F3 FFFFFF 8E1B1B C01C28 C64600 E5A50A 26A269 12876F 1A5FB4 3B4CC0 6C5FC7 A0408C '
          'F4CFCB F9D4D6 FCE3CC FFF4C2 DFF2DC CFEDE6 DCEAF7 D9DDF8 E6E0FA F7E1EA E39A93 EF9BA0 F7BE8F F9E27D A8DBA8 8FD3C3 9FC5EA A9B3EE BDB3F0 E3A5CC').split()


def paleta_grande(al, ninguno, ventana):
    """Cuadro de colores con «ninguno» arriba y «Otro color…» abajo."""
    g = Gtk.Grid(row_spacing=1, column_spacing=1)
    for i, c in enumerate(GRANDE):
        x = Gtk.Button(child=Punto(c), tooltip_text='#' + c, focus_on_click=False, css_classes=['flat', 'punto']); x.connect('clicked', lambda _, c=c: al(c)); g.attach(x, i % 10, i // 10, 1, 1)
    def otro():
        d = Gtk.ColorDialog(title='Otro color', with_alpha=False); w = ventana.get_root()
        def listo(d, r):
            try: c = d.choose_rgba_finish(r)
            except GLib.Error: return
            al('%02X%02X%02X' % tuple(round(v * 255) for v in (c.red, c.green, c.blue)))
        d.choose_rgba(w, None, None, listo)
    a, b = boton(None, '', lambda: al(None), ninguno), boton(None, '', otro, 'Otro color…'); [x.get_child().set_xalign(0) for x in (a, b)]; return caja(a, g, b, vertical=True, esp=4)


class Punto(Gtk.Widget):
    def __init__(s, color):
        super().__init__(width_request=18, height_request=18, halign=Gtk.Align.CENTER, valign=Gtk.Align.CENTER); s.color = color
    def do_snapshot(s, sn):
        r = Gsk.RoundedRect(); r.init_from_rect(Graphene.Rect().init(1, 1, 16, 16), 8)
        if s.color:
            sn.push_rounded_clip(r); sn.append_color(rgba(s.color), Graphene.Rect().init(1, 1, 16, 16)); sn.pop()
        c = s.get_color(); c.alpha = .25 if s.color else .6
        sn.append_border(r, [1.2] * 4, [c] * 4)


TAMANOS = (8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 32, 40, 48, 60, 72)
# Letras de Office que casi nunca están en Linux -> la instalada que mide igual. El archivo siempre guarda el nombre original.
EQUIVALE = {'arial': 'Liberation Sans', 'helvetica': 'Liberation Sans', 'times new roman': 'Liberation Serif', 'times': 'Liberation Serif', 'courier new': 'Liberation Mono', 'calibri': 'Carlito', 'cambria': 'Caladea', 'arial narrow': 'Liberation Sans Narrow'}
LETRAS = ('Arial', 'Times New Roman', 'Courier New', 'Calibri', 'Cambria', 'Adwaita Sans', 'Cantarell', 'DejaVu Sans', 'DejaVu Serif', 'Georgia', 'Noto Sans', 'Noto Serif', 'Verdana')


def familia(n, familias):
    """Letra con la que se puede mostrar `n` en este equipo, o None."""
    if not n: return None
    if n.lower() in familias: return n
    e = EQUIVALE.get(n.lower()); return e if e and e.lower() in familias else None



class Raya(Gtk.Widget):
    def __init__(s): super().__init__(width_request=18, height_request=4, halign=Gtk.Align.CENTER); s.color = None
    def poner(s, c):
        if c != s.color: s.color = c; s.queue_draw()
    def do_snapshot(s, sn):
        c = rgba(s.color) if s.color else s.get_color(); r = Graphene.Rect().init(0, 0, s.get_width(), s.get_height()); sn.append_color(c, r)


class Barra(Gtk.ScrolledWindow):
    """Barra de formato flotante. Guarda sus piezas en .p para que la página las ponga al día."""
    def __init__(s, pag):
        super().__init__(vscrollbar_policy=Gtk.PolicyType.NEVER, hscrollbar_policy=Gtk.PolicyType.EXTERNAL, propagate_natural_width=True, propagate_natural_height=True, halign=Gtk.Align.CENTER)
        s.temporal = None; s.pag, s.p, s.fuera, s.sobran = pag, {}, set(), (); s.c = caja(esp=2); s.c.add_css_class('flotante'); s.set_child(s.c); s.add_css_class('marco-flotante')
    def adaptar(s, *sobran):
        """Ocupa todo el ancho y esconde piezas, en ese orden, cuando no caben."""
        [s.p[n].set_visible(False) for n in s.fuera]; s.sobran = sobran; s.set_halign(Gtk.Align.FILL); s.set_hexpand(True); s.c.remove_css_class('flotante'); s.c.add_css_class('en-tarjeta'); s.add_css_class('pildora'); s.get_hadjustment().connect('notify::page-size', lambda a, _: GLib.idle_add(s._cabe, priority=GLib.PRIORITY_HIGH)); s.connect('map', lambda *_: GLib.idle_add(s._cabe, priority=GLib.PRIORITY_HIGH))
    def _cabe(s):
        w = s.get_width()
        if w < 2: return False
        if s.temporal: return False
        for n, b in s.p.items(): b.set_visible(n not in s.fuera)
        s._separadores()
        for n in s.sobran:
            if s.c.measure(Gtk.Orientation.HORIZONTAL, -1)[1] <= w: break
            s.p[n].set_visible(False)
            s._separadores()          # también ocupan lugar: sin esto, lo que cabe cambia de una vez a otra
        return False
    def _separadores(s):
        """Deja visibles solo los separadores que separan algo."""
        h, hay, ult = s.c.get_first_child(), False, None            # sin separadores dobles ni sueltos
        while h:
            if isinstance(h, Gtk.Separator): h.set_visible(hay); ult, hay = (h if hay else ult), False
            elif h.get_visible() and not isinstance(h, Gtk.Box): hay = True
            h = h.get_next_sibling()
    def abrir(s, b):
        """Abre el menú de un botón. Si no cabía en la barra, lo muestra mientras el menú esté abierto."""
        if s.temporal and s.temporal is not b: s._recoger()
        if not b.get_visible():
            s.temporal = b
            b.set_visible(True)
        intentos = 0

        def listo():
            nonlocal intentos
            intentos += 1
            ok, r = b.compute_bounds(s.c)
            if not b.get_mapped() or not ok or r.get_width() < 1:
                if intentos < 30 and s.get_mapped():
                    return True
                s._recoger()
                return False
            s.get_hadjustment().clamp_page(r.get_x(), r.get_x() + r.get_width())
            b.popup()
            return False
        if b is s.temporal: GLib.timeout_add(16, listo)
        else: listo()
    def _recoger(s, b=None):
        if s.temporal and b in (None, s.temporal):
            s.temporal = None
            s.get_hadjustment().set_value(0)
            s._cabe()
        return False
    def contexto(s, fuera):
        """Esconde las piezas que no sirven para lo que está elegido."""
        if set(fuera) != s.fuera: s.fuera = set(fuera); s._cabe()
    def separar(s): x = Gtk.Separator(orientation=Gtk.Orientation.VERTICAL); s.c.append(x)
    def boton(s, n, icono, ayuda, al, palanca=False):
        b = boton(icono, ayuda, lambda: (al(), s.pag.sincronizar()), palanca=palanca); s.p[n] = b; s.c.append(b); return b
    def signo(s, n, marcado, ayuda, al):
        b = boton(None, ayuda, lambda: (al(), s.pag.sincronizar()), marcado); s.p[n] = b; s.c.append(b); return b
    def menu(s, n, ayuda, armar, icono=None, ancho=0):
        """Botón con flecha; armar(cerrar) devuelve el contenido al abrirse."""
        b = Gtk.MenuButton(tooltip_text=ayuda, always_show_arrow=True, focus_on_click=False); b.add_css_class('flat'); b.update_property([Gtk.AccessibleProperty.LABEL], [ayuda])
        if icono: b.set_icon_name(icono)
        else: b.l = Gtk.Label(xalign=0, ellipsize=Pango.EllipsizeMode.END, width_chars=ancho, max_width_chars=ancho); b.set_child(b.l)
        q = Gtk.Popover(); q.add_css_class('formato'); b.set_popover(q); s.p[n] = b; s.c.append(b)
        def abre(*_):
            w = armar(q.popdown)
            q.set_child(w)
        q.connect('show', abre); q.connect('closed', lambda *_: (s.pag.enfocar(), s.pag.sincronizar(), GLib.idle_add(s._recoger, b))); return b
    def tinte(s, n, ayuda, armar, icono):
        """Menú de color: ícono con una raya del color actual debajo."""
        b = s.menu(n, ayuda, armar); b.raya = Raya(); b.set_child(caja(Gtk.Image(icon_name=icono), b.raya, vertical=True, esp=0, valign=Gtk.Align.CENTER)); b.set_always_show_arrow(False); return b
    def texto(s, n, t):
        if s.p[n].l.get_label() != t: s.p[n].l.set_label(t)
    def marcar(s, n, on):
        if s.p[n].get_active() != bool(on): s.p[n].set_active(bool(on))


def opciones(pares, elegido, al, cerrar, alto=320):
    """Lista vertical de [(texto con marcado, valor)]."""
    c = caja(vertical=True, esp=0)
    for t, v in pares:
        b = boton(None, '', lambda v=v: (cerrar(), al(v)), t); b.get_child().set_xalign(0); c.append(b)
        if v == elegido: b.add_css_class('elegido')
    return Gtk.ScrolledWindow(child=c, hscrollbar_policy=Gtk.PolicyType.NEVER, propagate_natural_height=True, propagate_natural_width=True, max_content_height=alto)


def menu_letra(familias, actual, al, cerrar):
    """Letras de siempre; al escribir arriba se busca entre todas las instaladas."""
    l = [x for x in LETRAS if familia(x, familias)]
    if actual and actual not in l: l.insert(0, actual)
    todas = sorted(set(l) | set(familias.values()), key=str.lower); e = Gtk.SearchEntry(placeholder_text='Buscar en %d letras' % len(todas)); hueco = Gtk.Box()
    def llena(*_):
        while hueco.get_first_child(): hueco.remove(hueco.get_first_child())
        t = e.get_text().strip().lower(); v = [x for x in todas if t in x.lower()][:60] if t else l
        hueco.append(opciones([('<span font_family="%s">%s</span>' % (GLib.markup_escape_text(familia(x, familias) or 'Sans'), GLib.markup_escape_text(x)), x) for x in v], actual, al, cerrar) if v else titulo('No hay letras con ese nombre'))
    e.connect('search-changed', llena); e.connect('stop-search', lambda *_: cerrar()); e.connect('activate', lambda *_: next(((cerrar(), al(x)) for x in todas if e.get_text().strip().lower() in x.lower()), None)); llena(); return caja(e, hueco, vertical=True)
def menu_tam(actual, al, cerrar): return opciones([(str(t), t) for t in TAMANOS], actual, al, cerrar)
def menu_zoom(pag, cerrar): return opciones([('%d%%' % z, z) for z in (50, 75, 90, 100, 110, 125, 150, 200, 300)], round(pag.escala * 100), lambda z: pag.zoom((z / 100 - pag.escala) * 10), cerrar)


def nota_flotante(padre, zona, nombre, texto, al, cerrar):
    """Globo para escribir un comentario; al(texto) solo si cambió ('' lo quita)."""
    p = Gtk.Popover(); p.add_css_class('formato'); p.set_parent(padre); q = Gdk.Rectangle(); q.x, q.y, q.width, q.height = map(int, zona); p.set_pointing_to(q)
    e = Gtk.TextView(wrap_mode=Gtk.WrapMode.WORD_CHAR, left_margin=8, right_margin=8, top_margin=8, bottom_margin=8, accepts_tab=False); e.get_buffer().set_text(texto); e.add_css_class('nota'); sw = Gtk.ScrolledWindow(child=e, width_request=240, height_request=90)
    def guardar(t): p.popdown(); al(t) if t != texto else None
    ok = Gtk.Button(label='Guardar', hexpand=True); ok.add_css_class('suggested-action'); ok.connect('clicked', lambda b: guardar(e.get_buffer().get_text(*e.get_buffer().get_bounds(), False).strip()))
    p.set_child(caja(titulo(nombre), sw, caja(ok, *([boton('oficina-quitar-symbolic', 'Quitar ' + nombre.lower(), lambda: guardar(''))] if texto else [])), vertical=True)); p.connect('closed', lambda p: GLib.idle_add(lambda: (p.unparent(), cerrar()) and False)); p.popup(); e.grab_focus(); return p
