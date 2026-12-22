"""Vista del presentador: diapositiva actual, la que sigue, notas, reloj y cronómetro. Maneja la ventana que ve el público."""
import time
import laminas as L
from comun import *


def monitores(w):
    """Monitores conectados, primero el de la ventana de w: ahí se queda el presentador y el público ve el siguiente."""
    l = w.get_display().get_monitors()
    l = [l.get_item(i) for i in range(l.get_n_items())]
    n = w.get_native()
    m = w.get_display().get_monitor_at_surface(n.get_surface()) if n and n.get_surface() else None
    return sorted(l, key=lambda x: x is not m)


def duracion(seg):
    h, m, s = int(seg) // 3600, int(seg) // 60 % 60, int(seg) % 60
    return '%d:%02d:%02d' % (h, m, s) if h else '%02d:%02d' % (m, s)


class Vista(Gtk.Widget):
    """La diapositiva número cual(), tan grande como quepa. Sin diapositiva muestra el aviso."""
    def __init__(s, pag, cual, aviso):
        super().__init__(hexpand=True, vexpand=True, overflow=Gtk.Overflow.HIDDEN)
        s.pag, s.cual, s.aviso = pag, cual, aviso
        s.alto = 270          # el que prefiere, si sobra lugar

    def do_measure(s, o, f):
        return (120, 480, -1, -1) if o == Gtk.Orientation.HORIZONTAL else (70, s.alto, -1, -1)

    def do_snapshot(s, sn):
        W, H, p = s.get_width(), s.get_height(), s.pag.pin
        k = min(W / p.ancho, H / p.alto)
        w, h = p.ancho * k, p.alto * k
        caja_ = Graphene.Rect().init((W - w) / 2, (H - h) / 2, w, h)
        i, ds = s.cual(), s.pag.p.slides
        if i < len(ds):
            sn.save()
            sn.translate(Graphene.Point().init((W - w) / 2, (H - h) / 2))
            sn.scale(k, k)
            p.dibujar(sn, ds[i], marcas=False)
            sn.restore()
        else:
            sn.append_color(rgba('000000'), caja_)
            l = s.create_pango_layout(s.aviso)
            a, b = l.get_pixel_size()
            sn.save()
            sn.translate(Graphene.Point().init((W - a) / 2, (H - b) / 2))
            sn.append_layout(l, rgba('FFFFFF'))
            sn.restore()
        c = s.get_color()
        c.alpha = .2
        q = Gsk.RoundedRect()
        q.init_from_rect(caja_, 0)
        sn.append_border(q, [1] * 4, [c] * 4)


class Presentador(Gtk.Window):
    """`publico` es el Proyector. Con dos monitores cada ventana llena el suyo; con uno, las dos son ventanas normales."""
    def __init__(s, pag, publico, lista):
        super().__init__(title='Vista del presentador', transient_for=pag.get_root(), default_width=1100, default_height=680)
        s.pag, s.publico, s.lista = pag, publico, list(lista)
        s.add_css_class('color-pptx')
        s.empezo, s.juntado = time.monotonic(), 0          # empezo es None en pausa
        s.puntos = 16
        s.set_child(s._armar())
        if len(s.lista) > 1:
            s._repartir()
        k = Gtk.EventControllerKey(propagation_phase=Gtk.PropagationPhase.CAPTURE)
        k.connect('key-pressed', s._tecla)
        s.add_controller(k)
        publico.oyentes.append(s)
        s.connect('close-request', s._cierra)
        s.pulso = GLib.timeout_add(250, s._pulso)
        s._letra(0)
        s.al_cambiar()

    def _armar(s):
        n = lambda: s.publico.i
        s.actual, s.sigue = Vista(s.pag, n, 'Fin de la presentación'), Vista(s.pag, lambda: n() + 1, 'Fin')
        s.sigue.set_vexpand(False)
        s.notas = Gtk.Label(wrap=True, wrap_mode=Pango.WrapMode.WORD_CHAR, xalign=0, yalign=0, selectable=True, focusable=False)
        s.css = Gtk.CssProvider()
        s.notas.get_style_context().add_provider(s.css, 800)
        s.desliza = Gtk.ScrolledWindow(child=s.notas, vexpand=True, hscrollbar_policy=Gtk.PolicyType.NEVER, min_content_height=80)
        letra = caja(titulo('Notas'), Gtk.Box(hexpand=True), boton('oficina-menos-symbolic', 'Notas más chicas (Ctrl+-)', lambda: s._letra(-2)), boton('oficina-mas-symbolic', 'Notas más grandes (Ctrl++)', lambda: s._letra(2)), esp=0)
        s.lado = caja(titulo('Siguiente'), s.sigue, letra, s.desliza, vertical=True)
        s.cuerpo = Gtk.Grid(column_homogeneous=True, column_spacing=18, row_spacing=10, vexpand=True)
        s._acomodar(False)
        s.cuenta, s.reloj, s.crono = (Gtk.Label(css_classes=['numeric']) for _ in range(3))
        s.crono.add_css_class('title-3')
        s.reloj.add_css_class('title-3')
        s.reloj.set_tooltip_text('Hora')
        s.crono.set_tooltip_text('Tiempo de la presentación')
        s.pausa = Gtk.Button(label='Pausar', focus_on_click=False)
        s.pausa.connect('clicked', lambda *_: s.pausar())
        cero = Gtk.Button(label='Reiniciar', focus_on_click=False, tooltip_text='Poner el cronómetro en cero')
        cero.connect('clicked', lambda *_: s.reiniciar())
        fin = Gtk.Button(label='Terminar', focus_on_click=False, tooltip_text='Terminar (Esc)')
        fin.add_css_class('destructive-action')
        fin.connect('clicked', lambda *_: s.close())
        s.pantalla = Gtk.Button(label='Intercambiar pantallas' if len(s.lista) > 1 else 'Público a pantalla completa', focus_on_click=False)
        s.pantalla.connect('clicked', lambda *_: s.cambiar_pantalla())
        s.antes_b = boton('oficina-volver-symbolic', 'Anterior (←)', lambda: s.publico.ir(-1), clases=())
        s.sigue_b = boton('oficina-flechalarga-symbolic', 'Siguiente (→)', lambda: s.publico.ir(1), clases=('suggested-action',))
        s.sigue_b.set_size_request(64, -1)
        a = caja(s.antes_b, s.sigue_b, s.cuenta, Gtk.Box(hexpand=True), s.crono, s.pausa, cero, hexpand=True, esp=8)
        b = caja(Gtk.Box(hexpand=True), s.reloj, s.pantalla, fin, esp=8)
        s.pie = caja(a, b, esp=18)
        todo = caja(s.cuerpo, s.pie, vertical=True, esp=12, margin_top=14, margin_bottom=14, margin_start=16, margin_end=16)
        r = Adw.BreakpointBin(child=todo, width_request=340, height_request=360)
        q = Adw.Breakpoint.new(Adw.BreakpointCondition.parse('max-width: 860sp'))          # angosta: todo hacia abajo
        q.connect('apply', lambda *_: s._acomodar(True))
        q.connect('unapply', lambda *_: s._acomodar(False))
        q.add_setter(s.pie, 'orientation', Gtk.Orientation.VERTICAL)
        r.add_breakpoint(q)
        return r

    def _acomodar(s, angosta):
        for w in (s.actual, s.lado):
            if w.get_parent():
                s.cuerpo.remove(w)
        s.cuerpo.attach(s.actual, 0, 0, 3 if angosta else 2, 1)          # ancha: dos tercios para la diapositiva actual
        s.cuerpo.attach(s.lado, 0 if angosta else 2, int(angosta), 3 if angosta else 1, 1)
        s.sigue.alto = 110 if angosta else 270
        s.sigue.queue_resize()

    def _repartir(s):
        s.fullscreen_on_monitor(s.lista[0])
        s.publico.fullscreen_on_monitor(s.lista[1])

    def cambiar_pantalla(s):
        if len(s.lista) > 1:
            s.lista[:2] = s.lista[1::-1]
            s._repartir()
        else:
            s.publico.alternar_completa()
            if not s.publico.is_fullscreen():
                s.present()

    def al_cambiar(s):
        """La diapositiva del público cambió."""
        i, ds = s.publico.i, s.pag.p.slides
        s.cuenta.set_label('%d de %d' % (i + 1, len(ds)) if i < len(ds) else 'Fin')
        t = L.leer_orador(ds[i]).strip() if i < len(ds) else ''
        s.notas.set_label(t or ('Esta diapositiva no tiene notas' if i < len(ds) else ''))
        (s.notas.remove_css_class if t else s.notas.add_css_class)('dim-label')
        s.desliza.get_vadjustment().set_value(0)
        s.antes_b.set_sensitive(i > 0)
        s.actual.queue_draw()
        s.sigue.queue_draw()

    def tiempo(s):
        return s.juntado + (time.monotonic() - s.empezo if s.empezo is not None else 0)

    def pausar(s):
        s.juntado, s.empezo = s.tiempo(), time.monotonic() if s.empezo is None else None
        s.pausa.set_label('Seguir' if s.empezo is None else 'Pausar')
        s._pulso()

    def reiniciar(s):
        s.juntado = 0
        s.empezo = time.monotonic() if s.empezo is not None else None
        s._pulso()

    def _pulso(s):
        for l, t in ((s.reloj, time.strftime('%H:%M')), (s.crono, duracion(s.tiempo()))):
            if l.get_label() != t:
                l.set_label(t)
        return True

    def _letra(s, d):
        s.puntos = min(max(s.puntos + d, 10), 48)
        s.css.load_from_string('label { font-size: %dpt; }' % s.puntos)

    def _tecla(s, c, k, cod, m):
        n = Gdk.keyval_name(k) or ''
        if m & MANDO:
            d = {'plus': 2, 'equal': 2, 'KP_Add': 2, 'minus': -2, 'KP_Subtract': -2}.get(n)
            if d:
                s._letra(d)
            return bool(d)
        if n in ('space', 'Return', 'KP_Enter') and isinstance(s.get_focus(), Gtk.Button) and s.get_focus_visible():
            return False          # quien llegó a un botón con Tab lo está pulsando
        return s.publico._tecla(c, k, cod, m)

    def _cierra(s, *_):
        if s.pulso:
            GLib.source_remove(s.pulso)
            s.pulso = 0
        s.publico.close()          # si ya se está cerrando no hace nada: Proyector lleva la cuenta
        return False
