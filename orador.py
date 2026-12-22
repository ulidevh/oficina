"""Panel con las notas del orador de la diapositiva actual."""
import laminas as L
from comun import *


class PanelNotas(Gtk.Box):
    """Lo escrito pasa a la diapositiva, en un solo paso de deshacer, al salir del panel, cambiar de diapositiva o guardar."""
    def __init__(s, pag):
        super().__init__(orientation=Gtk.Orientation.VERTICAL, spacing=3, margin_start=14, margin_end=14, margin_top=6, margin_bottom=8)
        s.pag, s.dia = pag, None
        s.visto = ''          # lo que ya está en la diapositiva
        s.usado = False       # el cursor se quedó aquí la última vez
        s.cargando = False
        s.v = Gtk.TextView(wrap_mode=Gtk.WrapMode.WORD_CHAR, accepts_tab=False, left_margin=8, right_margin=8, top_margin=6, bottom_margin=6)
        s.v.add_css_class('nota')
        s.v.update_property([Gtk.AccessibleProperty.LABEL], ['Notas del orador'])
        s.b = s.v.get_buffer()
        s.b.connect('changed', s._cambio)
        s.hallado = s.b.create_tag('hallado', background_rgba=rgba('F9F06B'), foreground_rgba=rgba('241F31'))
        s.este = s.b.create_tag('este', background_rgba=rgba('FFA43B'), foreground_rgba=rgba('241F31'))
        f = Gtk.EventControllerFocus()
        f.connect('enter', lambda *_: setattr(s, 'usado', True))
        f.connect('leave', s._sale)
        s.v.add_controller(f)
        k = Gtk.EventControllerKey(propagation_phase=Gtk.PropagationPhase.CAPTURE)
        k.connect('key-pressed', lambda c, k, *_: k == Gdk.KEY_Escape and s._deja())
        s.v.add_controller(k)
        s.append(titulo('Notas del orador'))
        s.append(Gtk.ScrolledWindow(child=s.v, vexpand=True, min_content_height=84, hscrollbar_policy=Gtk.PolicyType.NEVER))

    def _deja(s):
        s.usado = False
        s.pag.lz.grab_focus()
        return True

    def _sale(s, *_):
        s.guardar()
        v = s.get_root()
        if v and v.is_active():          # cambiar de ventana no cuenta como irse a otra parte
            s.usado = False

    def con_foco(s):
        return s.v.has_focus()

    def texto(s):
        return s.b.get_text(*s.b.get_bounds(), False)

    def pendiente(s):
        return s.texto() != s.visto

    def _cambio(s, *_):
        if not s.cargando:
            s.pag.modificado = True
            s.pag.sincronizar()

    def _olvidar(s):
        """Empieza de nuevo el deshacer del panel: lo anterior ya es un paso de la presentación."""
        s.b.set_enable_undo(False)
        s.b.set_enable_undo(True)

    def cargar(s):
        """Muestra las notas de la diapositiva actual, si cambiaron."""
        t = L.leer_orador(s.pag.dia)
        if s.dia is s.pag.dia and (t == s.visto or s.pendiente()):
            return
        s.dia = s.pag.dia
        if t != s.texto():
            s.cargando = True
            s.b.set_text(t)
            s.cargando = False
        s.visto = t
        s._olvidar()

    def guardar(s):
        t = s.texto()
        if t == s.visto or s.dia is None:
            return
        s.visto = t
        if t.strip() or L.leer_orador(s.dia):
            s.pag.antes([s.dia])
            L.poner_orador(s.dia, t)
            s.visto = L.leer_orador(s.dia)
            if s.visto != t:          # espacios sueltos o signos que el archivo no admite
                s.cargando = True
                s.b.set_text(s.visto)
                s.cargando = False
            s.pag.despues()
        s._olvidar()

    def deshacer(s):
        """Deshace lo que se está escribiendo; False si no hay nada a medias."""
        if not s.pendiente():
            return False
        if s.b.get_can_undo():
            s.b.undo()
            return True
        s.guardar()
        return False

    def puede_rehacer(s):
        return s.con_foco() and s.b.get_can_redo()

    def rehacer(s):
        if not s.puede_rehacer():
            return False
        s.b.redo()
        return True

    def marcar(s, hallados, este=None):
        """Resalta los hallazgos de la búsqueda y lleva la vista al elegido."""
        for g in (s.hallado, s.este):
            s.b.remove_tag(g, *s.b.get_bounds())
        if not hallados:
            return
        inicios = [0]
        for l in s.texto().split('\n'):
            inicios.append(inicios[-1] + len(l) + 1)
        for h in hallados:
            a, z = (s.b.get_iter_at_offset(inicios[h.p] + n) for n in (h.a, h.z))
            s.b.apply_tag(s.este if h is este else s.hallado, a, z)
            if h is este:
                s.b.select_range(a, z)
                s.v.scroll_to_mark(s.b.get_insert(), .1, False, 0, 0)
