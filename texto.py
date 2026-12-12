"""Página de documento (.docx): un GtkTextView donde cada carácter lleva su formato original de Word."""
import os, tempfile, time
from comun import *
from gi.repository import Gio, GLib, Graphene, Pango
import documento as D
import ortografia as O
import sistema
from membrete import membrete
from paginas import Paginas
import encabezado as E
import indice as I
import notas as N
from regla import Regla
from documento import cambiar, qn

ESTILOS = [('Texto', None), ('Título', 'title'), ('Título 1', 'heading 1'), ('Título 2', 'heading 2'), ('Título 3', 'heading 3')]
RESALTE = {'yellow': 'F9F06B', 'green': '8FF0A4', 'cyan': '93DDEB', 'magenta': 'F0A6E8', 'blue': '99C1F1', 'red': 'F66151', 'lightGray': 'DEDDDA', 'darkGray': '9A9996'}
PX = 96 / 1440
AIRE = 22            # espacio alrededor del papel
FONDOS = [('Sin fondo', None), ('Gris', 'EDEDED'), ('Amarillo', 'FFF4C2'), ('Verde', 'DFF2DC'), ('Azul', 'DCEAF7'), ('Rosa', 'F7E1EA')]
MARCAS = [('Sin resaltar', None, None), ('Amarillo', 'yellow', 'F9F06B'), ('Verde', 'green', '8FF0A4'), ('Celeste', 'cyan', '93DDEB'), ('Rosa', 'magenta', 'F0A6E8'), ('Gris', 'lightGray', 'DEDDDA')]


class Ficha(GObject.Object, Gdk.Paintable):
    """Etiqueta gris que representa contenido que no se edita aquí."""
    def __init__(s, vista, texto):
        super().__init__(); s.v, s.texto = vista, None; s.poner(texto)
    def poner(s, texto):
        """Cambia lo que dice (el número de una llamada a nota al pie, por ejemplo)."""
        if texto == s.texto: return
        s.texto = texto; s.l = s.v.create_pango_layout(texto if len(texto) < 60 else texto[:59] + '…'); s.w, s.h = s.l.get_pixel_size(); s.invalidate_size()
    def do_get_intrinsic_width(s): return s.w + 14
    def do_get_intrinsic_height(s): return s.h + 4
    def do_get_flags(s): return Gdk.PaintableFlags(0)      # puede cambiar de texto y de tamaño
    def do_snapshot(s, sn, w, h):
        r = Gsk.RoundedRect(); r.init_from_rect(Graphene.Rect().init(0, 0, w, h), 6); c = s.v.get_color(); f = c.copy(); f.alpha = .1
        sn.push_rounded_clip(r); sn.append_color(f, Graphene.Rect().init(0, 0, w, h)); sn.pop()
        c.alpha = .75; sn.save(); sn.translate(Graphene.Point().init(7, 2)); sn.append_layout(s.l, c); sn.restore()


class Foto(GObject.Object, Gdk.Paintable):
    def __init__(s, textura, w, h, pag): super().__init__(); s.t, s.w, s.h, s.p = textura, w, h, pag
    def _k(s): return min(1, s.p.ancho_util() / max(s.w, 1)) * s.p.escala
    def do_get_intrinsic_width(s): return max(int(s.w * s._k()), 1)
    def do_get_intrinsic_height(s): return max(int(s.h * s._k()), 1)
    def do_get_flags(s): return Gdk.PaintableFlags.CONTENTS
    def do_snapshot(s, sn, w, h): s.t.snapshot(sn, w, h)


class Globo(GObject.Object, Gdk.Paintable):
    """Marca amarilla de un comentario."""
    def __init__(s, vista): super().__init__(); s.i = Gtk.IconTheme.get_for_display(vista.get_display()).lookup_icon('oficina-comentario-symbolic', None, 18, 1, Gtk.TextDirection.NONE, 0)
    def do_get_intrinsic_width(s): return 18
    def do_get_intrinsic_height(s): return 18
    def do_snapshot(s, sn, w, h): s.i.snapshot_symbolic(sn, w, h, [rgba('E5A50A' if oscuro() else 'B5780B')])


class Vista(Gtk.TextView):
    """TextView que además dibuja viñetas y números de lista."""
    pag = None
    def do_snapshot_layer(s, capa, sn):
        if capa != Gtk.TextViewLayer.BELOW_TEXT or not s.pag: return
        b, r = s.pag.b, s.get_visible_rect(); s.pag.papel(sn, r); m = s.pag.marcas()
        if not m: return
        it = s.get_line_at_y(r.y)[0]; n = it.get_line(); color = s.get_color()
        while n < len(m):
            if m[n]:
                it = b.get_iter_at_line(n)[1]; z = s.get_iter_location(it)
                if z.y > r.y + r.height: break
                t = s.pag.tag_de(it, 'P'); e = t.efectivo
                l = s.create_pango_layout(m[n]); f = s.get_pango_context().get_font_description().copy()
                f.set_size(int(e.get('sz', 11) * s.pag.escala * Pango.SCALE)); f.set_family(familia(e.get('fuente'), s.pag.familias) or f.get_family()); l.set_font_description(f)
                w, h = l.get_pixel_size(); izq = e.get('izq', 0) * PX * s.pag.escala; col = max(-e.get('pri', 0) * PX, 18) * s.pag.escala
                sn.save(); sn.translate(Graphene.Point().init(s.get_left_margin() + min(izq - col, izq - w - 5), z.y + max(0, z.height - h)))
                sn.append_layout(l, color); sn.restore()
            elif n % 8 == 0 and s.get_iter_location(b.get_iter_at_line(n)[1]).y > r.y + r.height: break
            n += 1


class Historial:
    """Deshacer/rehacer que recuerda texto, formato y objetos."""
    def __init__(s, pag):
        s.p, s.b = pag, pag.b; s.hechos, s.deshechos, s.act = [], [], None; s.activo = False; s.hora = 0
        b = s.b
        b.connect_after('insert-text', lambda b, it, t, n: s.nota('ins', it.get_offset() - len(t), len(t), t))
        b.connect_after('insert-paintable', lambda b, it, p: s.nota('ins', it.get_offset() - 1, 1, ''))
        b.connect_after('insert-child-anchor', lambda b, it, a: s.nota('ins', it.get_offset() - 1, 1, ''))
        b.connect('delete-range', lambda b, i, f: s.nota('del', min(i.get_offset(), f.get_offset()), s.copiar(i, f)) if s.activo else None)
        b.connect('apply-tag', s._tag, True); b.connect('remove-tag', s._tag, False)

    def nota(s, *op):
        if not s.activo: return
        if s.act is None: s.hechos.append([op])
        else: s.act.append(op)
        s.deshechos.clear(); s.p.tocado(op)

    def _tag(s, b, t, i, f, pon):
        if not s.activo or not hasattr(t, 'clase'): return
        i, f = i.copy(), f.copy()
        if i.compare(f) > 0: i, f = f, i
        while i.compare(f) < 0:
            e = i.copy()
            if not e.forward_to_tag_toggle(t) or e.compare(f) > 0: e = f.copy()
            if i.has_tag(t) != pon: s.nota('tag+' if pon else 'tag-', i.get_offset(), e.get_offset() - i.get_offset(), t)
            i = e

    def copiar(s, i, f):
        """Trozo entre dos iters -> [(texto u Obj, [tags])]."""
        i, f = i.copy(), f.copy(); r = []
        if i.compare(f) > 0: i, f = f, i
        while i.compare(f) < 0:
            e = i.copy(); tags = [t for t in i.get_tags() if hasattr(t, 'clase')]
            o = next((t.obj for t in tags if t.clase == 'K'), None)
            if o: e.forward_char()
            elif not e.forward_to_tag_toggle(None) or e.compare(f) > 0: e = f.copy()
            r.append((o or s.b.get_slice(i, e, True), tags)); i = e
        return r

    def pegar(s, pos, trozos):
        for x, tags in trozos:
            it = s.b.get_iter_at_offset(pos)
            if isinstance(x, D.Obj): s.p.poner_obj(it, x, False); n = 1
            else: s.b.insert(it, x); n = len(x)
            a, z = s.b.get_iter_at_offset(pos), s.b.get_iter_at_offset(pos + n)
            for t in a.get_tags():
                if hasattr(t, 'clase'): s.b.remove_tag(t, a, z)
            for t in tags: s.b.apply_tag(t, a, z)
            pos += n
        return pos

    def abrir(s):
        if s.activo and s.act is None: s.act = []

    def cerrar(s):
        if s.act is None: return
        g, s.act = s.act, None
        if not g: return
        ahora = time.monotonic(); h = s.hechos
        letra = g[0][0] == 'ins' and g[0][2] == 1 and g[0][3] not in ('\n', '') and not any(o[0] in ('del', 'ins') for o in g[1:])
        if letra and h and getattr(s, 'sigue', None) == g[0][1] and ahora - s.hora < 1.5 and not (g[0][3] == ' '): h[-1].extend(g)
        else: h.append(g)
        s.sigue = g[0][1] + 1 if letra else None; s.hora = ahora

    def mover(s, de, a):
        if not de: return False
        g = de.pop(); s.activo = False; inv = []; pos = None
        for op in reversed(g):
            k, i, n = op[:3]
            if k == 'ins':
                x, y = s.b.get_iter_at_offset(i), s.b.get_iter_at_offset(i + n); inv.append(('del', i, s.copiar(x, y))); s.b.delete(x, y); pos = i
            elif k == 'del': f = s.pegar(i, n); inv.append(('ins', i, f - i, '')); pos = f
            else:
                x, y = s.b.get_iter_at_offset(i), s.b.get_iter_at_offset(i + n)
                (s.b.remove_tag if k == 'tag+' else s.b.apply_tag)(op[3], x, y); inv.append(('tag-' if k == 'tag+' else 'tag+', i, n, op[3]))
                if pos is None: pos = i + n
        a.append(inv); s.activo = True; s.sigue = None
        s.p.sincronizar(); s.p.tocado(None); s.b.place_cursor(s.b.get_iter_at_offset(pos or 0)); s.p.v.scroll_mark_onscreen(s.b.get_insert())
        return True


class Texto(Pagina):
    ext, nombre, icono = '.docx', 'Documento', 'oficina-documento-symbolic'

    def __init__(s, ruta=None):
        super().__init__()
        s.doc = D.Documento(ruta); s.tags = {}; s._marcas = None; s.pend = None; s.sucio = None; s._enter = False; s._guardia = False
        s.hoja_px = s.doc.medidas(); s.solo = False; s.brocha = None; s.estrecho = None; s.panel_on = True; s._ortog = s._esq = 0; s.orto_on = True; s.orto = O.Corrector(O.del_equipo(), s.doc.idioma() or ''); s._fondo = AIRE
        s.b = Gtk.TextBuffer(enable_undo=False)
        s.v = Vista(buffer=s.b, wrap_mode=Gtk.WrapMode.WORD_CHAR, accepts_tab=True)
        s.v.pag = s; s.v.add_css_class('documento'); s.v.update_property([Gtk.AccessibleProperty.LABEL], ['Documento'])
        s.scroll = Gtk.ScrolledWindow(vexpand=True, hscrollbar_policy=Gtk.PolicyType.NEVER)
        s.cl = Adw.ClampScrollable(child=s.v, unit=Adw.LengthUnit.PX); s.scroll.set_child(s.cl); s.scroll.add_css_class('escritorio')
        s.membrete1, s.membrete = s._membrete(True), s._membrete(False); s.notas_txt = N.textos(s.doc); s.paginas = Paginas(s); s.al_paginar = None; s._indice_hasta = 0; s.encabezados()
        m = sistema.registrar_letras(s.doc.letras())
        if m: s.v.set_font_map(m)
        s.familias = {f.get_name().lower() for f in s.v.get_pango_context().get_font_map().list_families()}
        s.rh, s.rv = Regla(s), Regla(s, True); s._hoja()
        s.h = Historial(s)
        s._cargar()
        s.b.connect('begin-user-action', lambda b: s.h.abrir()); s.b.connect('end-user-action', lambda b: s._fin())
        s.b.connect('mark-set', s._marca); s.b.connect('changed', lambda b: s.paginas.pedir())
        s.v.connect('paste-clipboard', s._pegar)
        g = Gtk.GestureClick(button=1); g.connect('released', s._clic); s.v.add_controller(g)
        g = Gtk.GestureClick(button=1, propagation_phase=Gtk.PropagationPhase.CAPTURE); g.connect('pressed', s._margen); s.v.add_controller(g)
        tecla = Gtk.EventControllerKey(propagation_phase=Gtk.PropagationPhase.CAPTURE); tecla.connect('key-pressed', s._tecla); s.v.add_controller(tecla)
        s.h.activo = True
        lg = Gtk.EventControllerLegacy(propagation_phase=Gtk.PropagationPhase.CAPTURE); lg.connect('event', lambda c, _: s._suelta(c.get_current_event()))       # PyGObject entrega vacío el evento de la señal
        s.v.add_controller(lg)
        d = Gtk.GestureClick(button=3, propagation_phase=Gtk.PropagationPhase.CAPTURE); d.connect('pressed', s._derecho); s.v.add_controller(d)
        ac = Gio.SimpleActionGroup(); s.insert_action_group('orto', ac)
        for n, f in (('cambiar', s._corregir), ('aprender', lambda t: s._aceptar(t, True)), ('ignorar', lambda t: s._aceptar(t, False))): x = Gio.SimpleAction.new(n, GLib.VariantType('s')); x.connect('activate', lambda a, v, f=f: f(v.get_string())); ac.add_action(x)
        s.v.set_has_tooltip(True); s.v.connect('query-tooltip', s._ayuda)
        s.lista_t = Gtk.ListBox(selection_mode=Gtk.SelectionMode.NONE); s.lista_t.add_css_class('esquema'); s.lista_t.connect('row-activated', lambda l, r: s.ir_a(r.linea))
        s.panel = caja(caja(boton('oficina-volver-symbolic', 'Ocultar el esquema', lambda: s.ver_panel(False))), Gtk.Label(label='Esquema del documento', xalign=0, wrap=True, css_classes=['esquema-titulo']), Gtk.ScrolledWindow(child=s.lista_t, vexpand=True, hscrollbar_policy=Gtk.PolicyType.NEVER), vertical=True, width_request=232); s.panel.add_css_class('panel-esquema')
        s.abre_p = boton('oficina-esquema-symbolic', 'Mostrar el esquema', lambda: s.ver_panel(True)); s.abre_p.set_halign(Gtk.Align.START); s.abre_p.set_valign(Gtk.Align.START); s.abre_p.add_css_class('abre-esquema'); s.abre_p.add_css_class('circular')
        o = Gtk.Overlay(child=s.scroll, hexpand=True); o.add_overlay(s.abre_p); m = caja(s.rv, s.panel, o, esp=0, vexpand=True); m.add_css_class('escritorio'); s.con_barra(caja(s.rh, m, vertical=True, esp=0), tarjeta=lambda b: b)
        va = s.scroll.get_vadjustment(); va.connect('value-changed', lambda *_: (s.rv.queue_draw(), s.revisar())); va.connect('changed', lambda *_: (s.rv.queue_draw(), s.rh.queue_draw(), s.paginas.pedir())); s.ver_panel(True); s.revisar(); s._esquema(); s.paginas.pedir()
        s._tema = Adw.StyleManager.get_default().connect('notify::dark', lambda *_: s.repintar())

    # ----- etiquetas -----
    def tag(s, clase, clave):
        """Etiqueta única para un pPr (P), un rPr (R), un objeto (K), un enlace (L) o un párrafo original (O)."""
        k = (clase, clave if isinstance(clave, (str, int)) else id(clave))
        if k not in s.tags:
            t = s.b.create_tag(None); t.clase, t.clave = clase, clave; s.tags[k] = t
            if clase == 'K': t.obj = clave
            if clase == 'P': t.set_priority(0)
            s._pintar(t)
        return s.tags[k]

    def _fuente(s, t, e):
        f = familia(e.get('fuente'), s.familias)
        if f: t.props.family = f
        if 'sz' in e: t.props.size_points = max(e['sz'], 1) * s.escala

    def _pintar(s, t):
        E = s.doc.estilos
        if t.clase == 'P':
            e = t.efectivo = E.parrafo(t.clave); z = s.escala; n = E.nombre(t.clave); t.titulo = int(n[8:]) if n.startswith('heading ') and n[8:].isdigit() else 1 if n == 'title' else 0; e.setdefault('sz', 10)
            s._fuente(t, e); t.props.weight = 700 if e.get('b') else 400; t.props.style = Pango.Style.ITALIC if e.get('i') else Pango.Style.NORMAL
            if e.get('color'): t.props.foreground_rgba = rgba(e['color'], True)
            if e.get('sombra'): t.props.paragraph_background_rgba = rgba(e['sombra']); t.props.foreground_rgba = rgba(e.get('color') or '241F31')
            t.props.justification = {'center': Gtk.Justification.CENTER, 'right': Gtk.Justification.RIGHT, 'end': Gtk.Justification.RIGHT,
                                     'both': Gtk.Justification.FILL}.get(e.get('jc'), Gtk.Justification.LEFT)
            t.props.accumulative_margin = True
            lista = E.nivel(e.get('num'), e.get('nivel', 0)) is not None
            t.props.left_margin = int(max(e.get('izq', 0), 0) * PX * z); t.props.right_margin = int(max(e.get('der', 0), 0) * PX * z)
            t.props.indent = 0 if lista else int(e.get('pri', 0) * PX * z)
            t.props.pixels_above_lines = int(e.get('before', 0) * PX * z); t.props.pixels_below_lines = int(e.get('after', 0) * PX * z)
            if e.get('lineRule', 'auto') == 'auto' and e.get('line'): t.props.line_height = min(max(e['line'] / 240, .8), 4)
        elif t.clase == 'R':
            e = t.efectivo = E.corrida(t.clave); s._fuente(t, e)
            if 'b' in e: t.props.weight = 700 if e['b'] else 400
            if 'i' in e: t.props.style = Pango.Style.ITALIC if e['i'] else Pango.Style.NORMAL
            if 'u' in e: t.props.underline = Pango.Underline.SINGLE if e['u'] else Pango.Underline.NONE
            if 'strike' in e: t.props.strikethrough = e['strike']
            if e.get('color'): t.props.foreground_rgba = rgba(e['color'], True)
            f = RESALTE.get(e.get('hl')) or (e.get('hl') and 'F9F06B') or e.get('fondo')
            if f: t.props.background_rgba = rgba(f); t.props.foreground_rgba = rgba(e.get('color') or '241F31')
            if e.get('vert') in ('superscript', 'subscript'): t.props.rise = int((4 if e['vert'][1] == 'u' and e['vert'][2] == 'p' else -2) * Pango.SCALE); t.props.scale = .7
        elif t.clase == 'L': t.props.underline = Pango.Underline.SINGLE; t.props.foreground_rgba = rgba('1A5FB4', True)

    def repintar(s):
        for t in list(s.tags.values()): s._pintar(t)
        s.v.queue_draw(); s.rh.queue_draw(); s.rv.queue_draw()

    def zoom(s, d):
        s.escala = 1.0 if d == 0 else min(max(round(s.escala + d * .1, 2), .5), 3); s.repintar(); s._hoja()
        for t in list(s.tags.values()):
            if t.clase == 'K' and t.obj.tipo == 'imagen':
                i = s.b.get_start_iter()
                if (i.starts_tag(t) or i.forward_to_tag_toggle(t)) and i.get_paintable(): i.get_paintable().invalidate_size()
        for w in s.tablas(): w.armar()
        s.sincronizar()

    # ----- hoja, regla y esquema -----
    def ancho_util(s): g = s.hoja_px; return g['w'] - g['left'] - g['right']
    def tablas(s):
        w = s.v.get_first_child()
        while w:
            if isinstance(w, (Tabla, I.Indice)): yield w
            w = w.get_next_sibling()

    def _hoja(s, ancho=None):
        """Pone el ancho del papel y sus márgenes; si la ventana es angosta, los márgenes se encogen."""
        g, z = s.hoja_px, s.escala; w = int(g['w'] * z); s.cl.set_maximum_size(w); s.cl.set_tightening_threshold(w); real = min(w, ancho or s.v.get_width() or w); k = 1 if real > w * .95 else max(real / w, .3) ** 2
        s.v.set_left_margin(int(g['left'] * z * k)); s.v.set_right_margin(int(g['right'] * z * k)); s.v.set_top_margin(int(g['top'] * z) + AIRE); s._pie(); s.paginas.pedir()

    def alto_texto(s):
        """Alto desde el inicio del texto hasta el final de la última hoja."""
        y, h = s.v.get_line_yrange(s.b.get_end_iter()); a, alto = s.paginas.hojas[-1] if s.paginas.hojas else (0, s.paginas.area()); return max(y + h, a + alto)

    def encabezados(s):
        """Lee el texto del encabezado y del pie (de la primera hoja y de las demás) y sus distancias a la orilla."""
        x = s.doc.d.sections[0]; s.distancias = ((x.header_distance or 457200) / 9525, (x.footer_distance or 457200) / 9525)
        s.hf = {(c, k): E.lineas(s.doc, c, k) for c in ('header', 'footer') for k in (True, False)}; s.v.queue_draw()

    def _margen(s, g, n, x, y):
        """Doble clic en el margen de arriba o de abajo de una hoja: editar el encabezado o el pie."""
        if n != 2 or s.solo: return
        z = s.paginas.zona(s.v.window_to_buffer_coords(Gtk.TextWindowType.WIDGET, int(x), int(y))[1])
        if z: g.set_state(Gtk.EventSequenceState.CLAIMED); E.dialogo(s, z)

    def tabla_contenido(s, auto=False):
        """Inserta la tabla de contenido donde está el cursor o, si ya hay una, la pone al día con los títulos y sus hojas.
        Después se revisa sola unos segundos, mientras GTK termina de medir el texto y las hojas se acomodan."""
        if auto and time.monotonic() > s._indice_hasta: return
        tit, it = [], s.b.get_start_iter()
        while True:
            P = s.tag_de(it, 'P'); n = s.doc.estilos.nombre(P.clave) if P else ''
            if n in ('heading 1', 'heading 2', 'heading 3'):
                f = it.copy(); f.forward_to_line_end() if not f.ends_line() else None; t = s.b.get_text(it, f, False).replace('\ufffc', '').strip()
                if t: tit.append((int(n[-1]), t, s.paginas.numero(it)))
            if not it.forward_line(): break
        x = I.armar(s.doc, tit); hay = s._indice()
        if not auto: s._indice_hasta = time.monotonic() + 3
        s.al_paginar = lambda: s._indice() is not None and s.tabla_contenido(True)
        if not auto: s.paginas.pedir()
        if hay is not None and I.entradas(x) == I.entradas(s.tag_de(hay, 'K').obj.elems[0]): return      # ya está al día
        o = D.Obj('bloque', [x], 'Tabla de contenido')
        if hay is None: s.insertar(o, True)
        else: s.b.select_range(hay, s.b.get_iter_at_offset(hay.get_offset() + 1)); s.insertar(o)

    def _indice(s):
        """Iter donde está la tabla de contenido del documento, o None."""
        for t in list(s.tags.values()):
            if t.clase == 'K' and t.obj.tipo == 'bloque' and I.es_indice(t.obj.elems[0]):
                i = s.b.get_start_iter()
                if i.has_tag(t) or i.forward_to_tag_toggle(t): return i
        return None

    def ir_titulo(s, t):
        for _, x, n in s.esquema():
            if x.strip() == t.strip(): return s.ir_a(n)

    def columnas(s, n): s.doc.poner_columnas(n); s.modificado = True; s.v.queue_draw()

    def pie_numero(s, donde): E.numerar(s.doc, donde); s.modificado = True; s.encabezados()

    def _membrete(s, primera):
        r = []
        for datos, *lugar in membrete(s.doc, primera):
            try: r.append((Gdk.Texture.new_from_bytes(GLib.Bytes.new(datos)), *lugar))
            except GLib.Error: pass      # EMF, WMF y otros formatos que GTK no dibuja
        return r

    def _pie(s):
        y, h = s.v.get_line_yrange(s.b.get_end_iter()); m = int(s.alto_texto() - y - h + s.hoja_px['bottom'] * s.escala) + AIRE
        if m != s.v.get_bottom_margin(): s.v.set_bottom_margin(m)

    def papel(s, sn, r): s.paginas.dibujar(sn, r)

    def acomodar(s, w):
        e = w < s.hoja_px['w'] * s.escala + 270
        if e != s.estrecho: s.estrecho = e; s.ver_panel(not e and s.panel_on, False)
        s._hoja(w - 20 - (232 if s.panel.get_visible() else 0)); s.rh.queue_draw(); return False

    def ver_panel(s, v, quiso=True):
        if quiso: s.panel_on = v
        s.panel.set_visible(v); s.abre_p.set_visible(not v); GLib.idle_add(lambda: s.rh.ancho and s._hoja(s.rh.ancho - 20 - (232 if v else 0)) and False); s.rh.queue_draw()

    def esquema(s):
        """[(nivel, texto, línea)] de los títulos."""
        r, it = [], s.b.get_start_iter()
        for n in range(s.b.get_line_count()):
            P = s.tag_de(it, 'P')
            if P and P.titulo:
                f = it.copy(); f.forward_to_line_end() if not f.ends_line() else None; t = s.b.get_text(it, f, False).strip()
                if t: r.append((P.titulo, t, n))
            if not it.forward_line(): break
        return r

    def _esquema(s):
        def arma():
            s._esq = 0; l = s.esquema()
            if l == getattr(s, '_esq_v', None): return False
            s._esq_v = l; s.lista_t.remove_all()
            for niv, t, n in l or [(0, 'Los títulos que agregues al documento se mostrarán aquí.', None)]:
                x = Gtk.Label(label=t, xalign=0, margin_start=max(niv - 1, 0) * 14, wrap=n is None, ellipsize=Pango.EllipsizeMode.NONE if n is None else Pango.EllipsizeMode.END, tooltip_text=t if n is not None else None); f = Gtk.ListBoxRow(child=x, activatable=n is not None); f.linea = n; f.add_css_class('vacio' if n is None else 'nivel%d' % min(niv, 2)); s.lista_t.append(f)
            s._aqui(); return False
        if not s._esq: s._esq = GLib.timeout_add(250, arma)

    def _aqui(s):
        """Marca en el esquema el título donde está el cursor."""
        n = s.b.get_iter_at_mark(s.b.get_insert()).get_line(); k = None; f = s.lista_t.get_first_child(); fs = []
        while f: fs.append(f); k = f if f.linea is not None and f.linea <= n else k; f = f.get_next_sibling()
        for f in fs: (f.add_css_class if f is k else f.remove_css_class)('aqui')

    def ir_a(s, n):
        i = s.b.get_iter_at_line(n)[1]; s.b.place_cursor(i); s.v.scroll_to_mark(s.b.get_insert(), 0, True, 0, .05); s.v.grab_focus()

    def sangria(s):
        P = s.tag_de(s.b.get_iter_at_offset(s._sel()[0]), 'P'); e = P.efectivo if P else {}; return {k: e.get(k, 0) for k in ('izq', 'pri', 'der')}

    def poner_sangria(s, **c):
        def f(p, e):
            v = {k: e.get(k, 0) for k in ('izq', 'pri', 'der')}; v.update(c); n = lambda x: str(int(round(x))); pri = v['pri']
            return D.ajustar(p, 'p', 'ind', left=n(v['izq']), right=n(v['der']), start=None, end=None, firstLine=n(pri) if pri >= 0 else None, hanging=n(-pri) if pri < 0 else None)
        s._cada_parrafo(f)

    def mover_sangria(s, d):
        P = s.tag_de(s.b.get_iter_at_offset(s._sel()[0]), 'P')
        if P and s._tipo_lista(P.efectivo): return s._nivel(d)
        s._cada_parrafo(lambda p, e: D.ajustar(p, 'p', 'ind', left=str(int(max(e.get('izq', 0) + 720 * d, 0))), start=None))

    def interlineado(s, v):
        if isinstance(v, tuple): return s._cada_parrafo(lambda p, e: D.ajustar(p, 'p', 'spacing', **{v[0]: 0 if e.get(v[0], 0) > 0 else 160}))
        s._cada_parrafo(lambda p, e: D.ajustar(p, 'p', 'spacing', line=int(v * 240), lineRule='auto'))

    # ----- ortografía -----
    def revisar(s):
        """Subraya en rojo las palabras mal escritas de la parte visible, un momento después de escribir."""
        if not s._ortog: s._ortog = GLib.timeout_add(350, s._revisa)

    def _revisa(s):
        s._ortog = 0; b = s.b; t = b.get_tag_table().lookup('orto') or b.create_tag('orto', underline=Pango.Underline.ERROR, underline_rgba=rgba('E01B24')); t.set_priority(b.get_tag_table().get_size() - 1)
        if not s.orto_on or not s.orto.ds: b.remove_tag(t, *b.get_bounds()); return False
        r = s.v.get_visible_rect(); i = s.v.get_line_at_y(r.y)[0]; f = s.v.get_line_at_y(r.y + r.height)[0]; f.forward_line(); b.remove_tag(t, i, f); o = i.get_offset(); cur = b.get_iter_at_mark(b.get_insert()).get_offset() if s.v.has_focus() else -1
        for m in O.PALABRA.finditer(b.get_slice(i, f, True)):
            a, z = o + m.start(), o + m.end()
            if not s.orto.bien(m[0]) and not (z == cur and s._tecleo) and not s.tag_de(b.get_iter_at_offset(a), 'L'): b.apply_tag(t, b.get_iter_at_offset(a), b.get_iter_at_offset(z))
        s._tecleo = False; return False

    def ortografia(s):
        s.orto_on = not s.orto_on; s.revisar()
        if s.orto_on and not s.orto.ds: s.avisar('Falta el diccionario: sudo apt install hunspell-es')

    def _derecho(s, g, n, x, y):
        ok, i = s.v.get_iter_at_location(*s.v.window_to_buffer_coords(Gtk.TextWindowType.WIDGET, int(x), int(y))); t = s.b.get_tag_table().lookup('orto'); s.v.set_extra_menu(s.menu_orto(i) if ok and t and i.has_tag(t) else None)

    def menu_orto(s, i):
        t = s.b.get_tag_table().lookup('orto'); a, z = i.copy(), i.copy()
        if not a.starts_tag(t): a.backward_to_tag_toggle(t)
        z.forward_to_tag_toggle(t); s._mala = (a.get_offset(), z.get_offset()); p = s.b.get_text(a, z, False); m, u, v = Gio.Menu(), Gio.Menu(), Gio.Menu()
        def pon(d, tx, ac, val): x = Gio.MenuItem.new(tx.replace('_', '__'), None); x.set_action_and_target_value('orto.' + ac, GLib.Variant('s', val)); d.append_item(x)
        for c in s.orto.sugerir(p): pon(u, c, 'cambiar', c)
        pon(v, 'Ignorar «%s»' % p, 'ignorar', p); pon(v, 'Agregar al diccionario', 'aprender', p); m.append_section(None, u); m.append_section(None, v); return m

    def _corregir(s, t):
        a, z = s._mala
        def f():
            R = s.tag_de(s.b.get_iter_at_offset(a), 'R'); L = s.tag_de(s.b.get_iter_at_offset(a), 'L'); s.b.delete(s.b.get_iter_at_offset(a), s.b.get_iter_at_offset(z)); s.b.insert(s.b.get_iter_at_offset(a), t)
            for g in (R, L): s.poner(g, a, a + len(t)) if g else None
            s.b.place_cursor(s.b.get_iter_at_offset(a + len(t)))
        s.accion(f)
    def _aceptar(s, p, siempre): s.orto.aceptar(p, siempre); s.revisar()

    # ----- copiar formato, comentarios, casillas y modo -----
    def tomar_formato(s):
        if s.brocha: s.brocha = None; return
        P = s.tag_de(s.b.get_iter_at_offset(s._sel()[0]), 'P'); s.brocha = (s._actual()[0], P.clave if P else ''); s.avisar('Selecciona el texto que tendrá este formato')

    def aplicar_brocha(s):
        (r, p), s.brocha = s.brocha, None; a, z = s._sel()
        if a == z:
            i = s.b.get_iter_at_offset(a); f = i.copy()
            if not i.inside_word() and not i.ends_word(): return s.sincronizar()
            if not i.starts_word(): i.backward_word_start()
            if not f.ends_word(): f.forward_word_end()
            s.b.select_range(i, f); a, z = i.get_offset(), f.get_offset()
        i, f = s.b.get_iter_at_offset(a), s.b.get_iter_at_offset(z); todo = i.starts_line() and (f.ends_line() or f.starts_line()); s.accion(lambda: s.poner(s.tag('R', r), a, z))
        if todo:
            def g(x, e):
                for n in ('pStyle', 'spacing', 'ind', 'jc'):
                    v = D.elem(p, 'p').find(qn('w:' + n)); x = cambiar(x, 'p', n, {D.etree.QName(k).localname: w for k, w in v.attrib.items()} if v is not None else None)
                return x
            s._cada_parrafo(g)
        s.sincronizar()

    def _suelta(s, e):
        if s.brocha and e is not None and e.get_event_type() == Gdk.EventType.BUTTON_RELEASE: GLib.idle_add(lambda: s.brocha and s.aplicar_brocha() and False)
        return False

    def _lugar(s, i): z = s.v.get_iter_location(i); x, y = s.v.buffer_to_window_coords(Gtk.TextWindowType.WIDGET, z.x, z.y); return x, y, max(z.width, 1), z.height

    def comentar(s, o=None):
        z = s._sel()[1]; i = s.b.get_iter_at_offset(z)
        if o: s.p_nota = nota_flotante(s.v, s._lugar(i), 'Comentario', s.doc.nota(o), lambda t: s._nota_lista(o, t), s.v.grab_focus); return
        def nueva(t):
            if not t: return
            def f(): i = s.b.get_iter_at_offset(z); k = s.doc.comentar(t); s.poner_obj(i, k); s.b.place_cursor(s.b.get_iter_at_offset(z + 1))
            s.accion(f)
        s.p_nota = nota_flotante(s.v, s._lugar(i), 'Comentario', '', nueva, s.v.grab_focus)

    def nota_pie(s, o=None):
        """Escribir una nota al pie nueva donde está el cursor, o cambiar la de la llamada `o` (vacía la quita)."""
        z = s._sel()[1]; i = s.b.get_iter_at_offset(z)
        if o:
            k = N.ident(o)
            def listo(t):
                if not t: return s._nota_lista(o, '')
                N.cambiar(s.doc, k, t); s.notas_txt = N.textos(s.doc); s.modificado = True; s.paginas.pedir()
            s.p_nota = nota_flotante(s.v, s._lugar(i), 'Nota al pie', s.notas_txt.get(k, ''), listo, s.v.grab_focus); return
        def nueva(t):
            if not t: return
            def f(): o = N.nueva(s.doc, t); s.notas_txt = N.textos(s.doc); s.poner_obj(s.b.get_iter_at_offset(z), o); s.b.place_cursor(s.b.get_iter_at_offset(z + 1))
            s.accion(f)
        s.p_nota = nota_flotante(s.v, s._lugar(i), 'Nota al pie', '', nueva, s.v.grab_focus)

    def _nota_lista(s, o, t):
        if t: s.doc.editar_nota(o, t); s.modificado = True; return
        i = s.b.get_start_iter(); k = s.tag('K', o)
        if i.starts_tag(k) or i.forward_to_tag_toggle(k): a = i.get_offset(); s.accion(lambda: s.b.delete(s.b.get_iter_at_offset(a), s.b.get_iter_at_offset(a + 1)))

    def _ayuda(s, w, x, y, tec, t):
        ok, i = s.v.get_iter_at_location(*s.v.window_to_buffer_coords(Gtk.TextWindowType.WIDGET, x, y)); K, L = (s.tag_de(i, 'K'), s.tag_de(i, 'L')) if ok else (None, None)
        m = s.doc.nota(K.obj) if K and K.obj.tipo == 'comentario' else L.clave.url + atajo('\nCtrl+clic para abrir') if L and L.clave.url else ''
        if m: t.set_text(m)
        return bool(m)

    def palomear(s, n):
        """Marca o desmarca la casilla de la línea n."""
        i = s.b.get_iter_at_line(n)[1]; P = s.tag_de(i, 'P'); t = s._tipo_lista(P.efectivo) if P else None
        if t not in D.CASILLA or s.solo: return False
        k = s.doc.nueva_lista('hecha' if t == 'casilla' else 'casilla'); a = i.get_offset(); f = i.copy(); f.forward_line(); z = f.get_offset(); p = cambiar(P.clave, 'p', 'numPr', {}, {'ilvl': P.efectivo.get('nivel', 0), 'numId': k}); s.accion(lambda: s.poner(s.tag('P', p), a, z)); return True

    def modo(s, solo):
        s.solo = solo; s.v.set_editable(not solo); s.v.set_cursor_visible(not solo)
        for w in s.tablas(): w.set_can_target(not solo); w.set_can_focus(not solo)
        for n, w in s.barra_f.p.items():
            if n not in ('buscar', 'imprimir', 'zoom', 'modo', 'plegar'): w.set_sensitive(not solo)
        s.sincronizar()

    def tag_de(s, it, clase): return next((t for t in it.get_tags() if getattr(t, 'clase', '') == clase), None)

    def poner(s, t, a, z):
        """Aplica una etiqueta y quita las demás de su clase entre dos posiciones."""
        if a >= z: return
        i, f = s.b.get_iter_at_offset(a), s.b.get_iter_at_offset(z); viejas = set(i.get_tags()); x = i.copy()
        while x.forward_to_tag_toggle(None) and x.compare(f) < 0: viejas.update(x.get_tags())
        for v in viejas:
            if v is not t and getattr(v, 'clase', '') == t.clase: s.b.remove_tag(v, i, f)
        s.b.apply_tag(t, i, f)

    # ----- cargar y guardar -----
    def _cargar(s):
        for l in s.doc.lineas or [D.Linea()]:
            a = s.b.get_char_count()
            for t, f, o, e in l.segs:
                i = s.b.get_char_count()
                if o: s.poner_obj(s.b.get_end_iter(), o, False)
                else: s.b.insert(s.b.get_end_iter(), t)
                x, y = s.b.get_iter_at_offset(i), s.b.get_end_iter()
                for g in ([s.tag('K', o)] if o else []) + ([s.tag('L', e)] if e else []) + [s.tag('R', f)]: s.b.apply_tag(g, x, y)
            i = s.b.get_char_count(); s.b.insert(s.b.get_end_iter(), '\n')
            x, y = s.b.get_iter_at_offset(a), s.b.get_end_iter()
            s.b.apply_tag(s.tag('R', l.segs[-1][1] if l.segs else ''), s.b.get_iter_at_offset(i), y); s.b.apply_tag(s.tag('P', l.ppr), x, y)
            if l.origen is not None: s.b.apply_tag(s.tag('O', l.origen), x, y)
        s.b.place_cursor(s.b.get_start_iter()); s._marcas = None

    def lineas(s):
        r = []; it = s.b.get_start_iter()
        while not it.is_end():
            fin = it.copy(); fin.forward_line(); P, O = s.tag_de(it, 'P'), s.tag_de(it, 'O'); l = D.Linea(P.clave if P else '', [], O.clave if O else None)
            while it.compare(fin) < 0:
                e = it.copy()
                if not e.forward_to_tag_toggle(None) or e.compare(fin) > 0: e = fin.copy()
                R, K, L = (s.tag_de(it, c) for c in 'RKL'); t = s.b.get_slice(it, e, True)
                t = t.rstrip('\r\n ') if e.compare(fin) == 0 else t
                if t: l.segs.append((t, R.clave if R else '', K.obj if K else None, L.clave if L else None))
                it = e
            r.append(l); it = fin
        return r

    def guardar(s, ruta): guardar_atomico(ruta, lambda f: s.doc.escribir(s.lineas(), f))

    # ----- edición -----
    def tocado(s, op):
        s._marcas = None; s._tecleo = bool(op) and op[0] == 'ins'; s.revisar(); s._esquema()
        if op and op[0] in ('ins', 'del'):
            i = op[1]; n = op[2] if op[0] == 'ins' else 0
            a, z = s.sucio or (i, i)
            z = z + n if op[0] == 'ins' else max(z - sum(1 if isinstance(x[0], D.Obj) else len(x[0]) for x in op[2]), i)
            s.sucio = (min(a, i), max(z, i + n))
            if op[0] == 'ins' and op[3] == '\n' and not s._guardia: s._enter = True
        if not s.modificado: s.modificado = True
        s.v.queue_draw()

    def _fin(s):
        if s._guardia or not s.h.activo: return
        s._guardia = True
        try:
            if s.sucio: s._normalizar()
        finally: s.sucio = None; s._enter = False; s._guardia = False
        s.h.cerrar(); s.sincronizar()

    def _normalizar(s):
        b = s.b; a, z = s.sucio; fin = b.get_end_iter(); u = fin.copy()
        if not u.backward_char() or u.get_char() != '\n': 
            al_final = b.get_iter_at_mark(b.get_insert()).is_end(); b.insert(fin, '\n'); z = b.get_char_count()
            if al_final: i = b.get_end_iter(); i.backward_char(); b.place_cursor(i)      # el cursor va antes del salto, no después
        if s.pend and z > a: s.poner(s.pend, a, min(z, b.get_char_count()))
        it = b.get_iter_at_offset(min(a, b.get_char_count() - 1)); it.set_line_offset(0); pos = it.get_offset()
        while True:                                    # objetos copiados sin su contenido
            it = b.get_iter_at_offset(pos); f = it.copy(); f.forward_line(); m = it.copy()
            while m.compare(f) < 0:
                if m.get_char() == '￼' and not m.get_paintable() and not m.get_child_anchor():
                    e = m.copy(); e.forward_char(); o = m.get_offset(); b.delete(m, e); m = b.get_iter_at_offset(o); f = m.copy()
                    if not f.ends_line(): f.forward_to_line_end()
                elif not m.forward_char(): break
            it = b.get_iter_at_offset(pos); f = it.copy(); f.forward_line(); fo = f.get_offset()
            P = O = None; x = it.copy()
            while not x.is_end() and not P:         # lo pegado en varios renglones toma el estilo del párrafo donde cayó
                P = s.tag_de(x, 'P'); O = s.tag_de(x, 'O')
                if not x.forward_char(): break
            P = P or s.tag('P', ''); s.poner(P, pos, fo)
            if O: s.poner(O, pos, fo)
            i = pos
            while i < fo:
                x = b.get_iter_at_offset(i)
                if s.tag_de(x, 'R'): x.forward_to_tag_toggle(None); i = max(x.get_offset(), i + 1); continue
                y = x.copy()
                while y.compare(f) < 0 and not s.tag_de(y, 'R'):
                    if not y.forward_char(): break
                sig = s.tag_de(y, 'R') if y.compare(f) < 0 else None
                ant = None
                if i > pos: q = x.copy(); q.backward_char(); ant = s.tag_de(q, 'R')
                s.poner(s.pend or ant or sig or s.tag('R', ''), i, y.get_offset()); i = max(y.get_offset(), i + 1)
            if fo >= min(z, b.get_char_count()): break
            pos = fo
        s.pend = None
        if s._enter: s._tras_enter()

    def _tras_enter(s):
        b = s.b; it = b.get_iter_at_mark(b.get_insert())
        if it.get_line_offset() != 0 or it.get_line() == 0: return
        ant = it.copy(); ant.backward_line(); P = s.tag_de(ant, 'P')
        vacia = ant.get_chars_in_line() == 1
        if vacia and it.ends_line() and s.doc.estilos.nivel(P.efectivo.get('num'), P.efectivo.get('nivel', 0)) is not None:
            o = ant.get_offset(); b.delete(b.get_iter_at_offset(o), b.get_iter_at_offset(o + 1))      # Enter en un punto vacío sale de la lista
            s.poner(s.tag('P', s._sin_lista(P.clave)), o, o + 1)
        elif it.ends_line():
            o = it.get_offset()
            if P and s._tipo_lista(P.efectivo) == 'hecha': s.poner(s.tag('P', cambiar(P.clave, 'p', 'numPr', {}, {'ilvl': P.efectivo.get('nivel', 0), 'numId': s.doc.nueva_lista('casilla')})), o, o + 1)
            if s.doc.estilos.nombre(P.clave).startswith(('heading', 'title', 'subtitle')): s.poner(s.tag('P', ''), o, o + 1); s.poner(s.tag('R', ''), o, o + 1)
            elif 'pageBreakBefore' in P.clave: s.poner(s.tag('P', cambiar(P.clave, 'p', 'pageBreakBefore')), o, o + 1)

    def _marca(s, b, it, m):
        if m.get_name() not in ('insert', 'selection_bound') or s._guardia: return
        if m.get_name() == 'insert': s.pend = None; s.sincronizar()
        if it.is_end() and b.get_char_count() and not b.get_has_selection():       # el último salto es la marca final del párrafo
            s._guardia = True; i = it.copy(); i.backward_char(); b.place_cursor(i); s._guardia = False

    def accion(s, f):
        if s.solo: return
        s.b.begin_user_action()
        try: return f()
        finally: s.b.end_user_action(); s.v.grab_focus()

    def _sel(s):
        r = s.b.get_selection_bounds()
        if r: return r[0].get_offset(), min(r[1].get_offset(), s.b.get_char_count())
        i = s.b.get_iter_at_mark(s.b.get_insert()).get_offset(); return i, i

    def _cada_parrafo(s, f):
        """Cambia el pPr de los párrafos seleccionados con f(ppr, efectivo)."""
        a, z = s._sel()
        def g():
            it = s.b.get_iter_at_offset(a); it.set_line_offset(0)
            while True:
                i = it.get_offset(); P = s.tag_de(it, 'P'); e = it.copy(); e.forward_line(); fin = e.get_offset()
                s.poner(s.tag('P', f(P.clave if P else '', P.efectivo if P else {})), i, fin)
                if fin >= z or e.is_end(): break
                it = s.b.get_iter_at_offset(fin)
        s.accion(g)

    def _cada_corrida(s, f):
        a, z = s._sel()
        if a == z:
            R, e = s._actual(); s.pend = s.tag('R', f(R, e)); s.v.grab_focus(); return
        def g():
            i = a
            while i < z:
                x = s.b.get_iter_at_offset(i); R, P = s.tag_de(x, 'R'), s.tag_de(x, 'P')
                y = x.copy(); y.forward_to_tag_toggle(None); n = min(y.get_offset(), z)
                r = R.clave if R else ''; s.poner(s.tag('R', f(r, {**P.efectivo, **s.tag('R', r).efectivo} if P else {})), i, n); i = n
        s.accion(g)

    def _actual(s):
        """(rPr, formato efectivo) donde se va a escribir."""
        a, z = s._sel(); x = s.b.get_iter_at_offset(a); P = s.tag_de(x, 'P')
        if a == z and not x.starts_line(): x.backward_char()
        R = s.pend or s.tag_de(x, 'R') or s.tag('R', '')
        return R.clave, {**(P.efectivo if P else {}), **R.efectivo}

    def alternar(s, n):
        s.sincronizar(); w = s.v.get_root().get_focus() if s.v.get_root() else None
        if isinstance(w, Celda): return w.alternar(n)
        x = s._actual()[1].get(n, False); on = {'val': 'single'} if n == 'u' else {}; off = {'val': 'none' if n == 'u' else '0'}
        def f(r, e):
            r = cambiar(r, 'r', n)
            if x: return cambiar(r, 'r', n, off) if {**{k: v for k, v in e.items() if k != n}, **s.tag('R', r).efectivo}.get(n) or s._de_estilo(n) else r
            return cambiar(r, 'r', n, on)
        s._cada_corrida(f)

    def _de_estilo(s, n):
        a = s._sel()[0]; P = s.tag_de(s.b.get_iter_at_offset(a), 'P'); return bool(P and P.efectivo.get(n))

    def tam(s, d=0, fijo=None):
        def f(r, e):
            v = fijo or max(6, min(e.get('sz', 11) + d, 96)); return cambiar(cambiar(r, 'r', 'sz', {'val': int(v * 2)}), 'r', 'szCs', {'val': int(v * 2)})
        s._cada_corrida(f)

    def letra(s, n): s._cada_corrida(lambda r, e: cambiar(r, 'r', 'rFonts', {'ascii': n, 'hAnsi': n, 'cs': n}))
    def color(s, c): s._cada_corrida(lambda r, e: cambiar(r, 'r', 'color', {'val': c} if c else None))
    def resaltar(s, c): s._cada_corrida(lambda r, e: cambiar(cambiar(r, 'r', 'shd'), 'r', 'highlight', {'val': c} if c else None))
    def limpiar_formato(s): s._cada_corrida(lambda r, e: '')
    def alinear(s, j): s._cada_parrafo(lambda p, e: cambiar(p, 'p', 'jc', {'val': j} if j != 'left' else None))
    def sombrear(s, c): s._cada_parrafo(lambda p, e: cambiar(p, 'p', 'shd', {'val': 'clear', 'color': 'auto', 'fill': c} if c else None))

    def vertical(s, v):
        """Superíndice o subíndice; si ya lo tiene, lo quita."""
        x = s._actual()[1].get('vert') == v; s._cada_corrida(lambda r, e: cambiar(r, 'r', 'vertAlign', None if x else {'val': v}))

    def ver_regla(s): v = not s.rh.get_visible(); s.rh.set_visible(v); s.rv.set_visible(v)

    def estilo(s, n):
        i = s.doc.estilo(n) if n else None
        s._cada_parrafo(lambda p, e: cambiar(s._sin_lista(p) if n else p, 'p', 'pStyle', {'val': i} if i else None))

    def _sin_lista(s, p):
        p = cambiar(p, 'p', 'numPr')
        if s.doc.estilos.parrafo(p).get('num', '0') != '0': p = cambiar(p, 'p', 'pStyle')
        return cambiar(p, 'p', 'ind') if 'w:hanging' in p else p

    def _tipo_lista(s, e):
        l = s.doc.estilos.nivel(e.get('num'), e.get('nivel', 0))
        t = D.val(l.find(qn('w:lvlText'))) if l is not None else None
        return None if l is None else {'☐': 'casilla', '☑': 'hecha', '☒': 'hecha'}.get(t, 'bullet') if D.val(l.find(qn('w:numFmt'))) == 'bullet' else 'decimal'

    def lista(s, tipo):
        it = s.b.get_iter_at_offset(s._sel()[0]); P = s.tag_de(it, 'P')
        if P and s._tipo_lista(P.efectivo) in (tipo, 'hecha' if tipo == 'casilla' else tipo): return s._cada_parrafo(lambda p, e: s._sin_lista(p))
        n = None; it.set_line_offset(0)
        if it.backward_line():
            A = s.tag_de(it, 'P')
            if A and s._tipo_lista(A.efectivo) == tipo: n = A.efectivo['num']          # continúa la lista de arriba
        n = n or s.doc.nueva_lista(tipo)
        s._cada_parrafo(lambda p, e: cambiar(s._sin_lista(p), 'p', 'numPr', {}, {'ilvl': 0, 'numId': n}))

    def _nivel(s, d):
        def f(p, e):
            if s._tipo_lista(e) is None: return p
            return cambiar(cambiar(p, 'p', 'ind'), 'p', 'numPr', {}, {'ilvl': min(max(e.get('nivel', 0) + d, 0), 8), 'numId': e['num']})
        s._cada_parrafo(f)

    def _tecla(s, c, k, cod, m):
        if k in (Gdk.KEY_Tab, Gdk.KEY_ISO_Left_Tab) and s.v.has_focus() and not m & MANDO:
            it = s.b.get_iter_at_offset(s._sel()[0]); P = s.tag_de(it, 'P')
            if P and s._tipo_lista(P.efectivo) and (it.starts_line() or s.b.get_has_selection()): s._nivel(-1 if k == Gdk.KEY_ISO_Left_Tab else 1); return True
        if k in (Gdk.KEY_Return, Gdk.KEY_KP_Enter) and m & Gdk.ModifierType.SHIFT_MASK and s.v.has_focus():
            s.accion(lambda: (s.b.delete_selection(False, True), s.b.insert_at_cursor(' '))); return True
        return False

    def marcas(s):
        if s._marcas is None:
            ps, it = [], s.b.get_start_iter()
            for _ in range(s.b.get_line_count() - 1):
                P = s.tag_de(it, 'P'); ps.append(P.efectivo if P else {}); it.forward_line()
            s._marcas = s.doc.estilos.marcas(ps) if any('num' in p for p in ps) else []
        return s._marcas

    # ----- objetos -----
    def poner_obj(s, it, o, etiquetar=True):
        i = it.get_offset()
        if o.tipo == 'tabla':
            s.v.add_child_at_anchor(Tabla(s, o.elems[0]), s.b.create_child_anchor(it))
        elif o.tipo == 'bloque' and I.es_indice(o.elems[0]):
            s.v.add_child_at_anchor(I.Indice(s, o), s.b.create_child_anchor(it))
        else:
            p = None
            if o.tipo == 'imagen':
                try: p = Foto(Gdk.Texture.new_from_bytes(GLib.Bytes.new(o.datos)), *o.tam, s)
                except (GLib.Error, TypeError): pass
            elif o.tipo == 'comentario': p = Globo(s.v)
            s.b.insert_paintable(it, p or Ficha(s.v, o.etiqueta or {'bloque': 'Contenido protegido', 'invisible': ' '}.get(o.tipo, '…')))
        if etiquetar: s.poner(s.tag('K', o), i, i + 1)

    def insertar(s, o, aparte=False):
        def f():
            s.b.delete_selection(False, True); it = s.b.get_iter_at_mark(s.b.get_insert())
            if aparte and not it.starts_line(): s.b.insert(it, '\n'); it = s.b.get_iter_at_mark(s.b.get_insert())
            i = it.get_offset(); s.poner_obj(it, o)
            if aparte:
                s.b.insert(s.b.get_iter_at_offset(i + 1), '\n'); s.poner(s.tag('P', ''), i, i + 2); s.b.place_cursor(s.b.get_iter_at_offset(i + 2))
            s._enter = False
        s.accion(f)

    def insertar_imagen(s, ruta):
        try: s.insertar(s.doc.imagen(ruta))
        except Exception: s.avisar('Esa imagen no se puede usar (prueba con PNG o JPG)')

    def insertar_tabla(s, f=3, c=3): s.insertar(s.doc.tabla(f, c), True)
    def insertar_salto(s): s.insertar(s.doc.salto(), True)

    def enlace(s, url):
        if '://' not in url and not url.startswith('mailto:'): url = ('mailto:' if '@' in url else 'https://') + url
        e = s.doc.enlace(url); a, z = s._sel()
        def f():
            i, j = a, z
            if i == j: s.b.insert_at_cursor(url); j = i + len(url)
            s.poner(s.tag('L', e), i, j)
        s.accion(f)

    def _clic(s, g, n, x, y):
        bx, by = s.v.window_to_buffer_coords(Gtk.TextWindowType.WIDGET, int(x), int(y)); li = s.v.get_line_at_y(by)[0]
        if li.get_line() < len(s.marcas()) and s.marcas()[li.get_line()] in ('☐', '☑', '☒') and 0 < s.v.get_iter_location(li).x - bx < 30 * s.escala and s.palomear(li.get_line()): return
        ok, it = s.v.get_iter_at_location(bx, by); K = s.tag_de(it, 'K') if ok else None
        if K and K.obj.tipo == 'comentario' and not s.solo: s.b.place_cursor(it); return s.comentar(K.obj)
        if K and N.ident(K.obj) and not s.solo: s.b.place_cursor(it); return s.nota_pie(K.obj)
        if not g.get_current_event_state() & MANDO: return
        ok, it = s.v.get_iter_at_location(*s.v.window_to_buffer_coords(Gtk.TextWindowType.WIDGET, int(x), int(y))); L = s.tag_de(it, 'L') if ok else None
        if L and L.clave.url.split(':')[0].lower() in ('http', 'https', 'mailto'): Gtk.UriLauncher(uri=L.clave.url).launch(s.get_root(), None, None)

    def _pegar(s, v):
        c = v.get_clipboard(); f = c.get_formats()
        if f.contain_gtype(Gdk.Texture) and not f.contain_gtype(GObject.TYPE_STRING) and not f.contain_gtype(Gtk.TextBuffer):
            v.stop_emission_by_name('paste-clipboard')
            def listo(c, r):
                try: t = c.read_texture_finish(r)
                except GLib.Error: return
                with tempfile.NamedTemporaryFile(suffix='.png') as a: t.save_to_png(a.name); s.insertar_imagen(a.name)
            c.read_texture_async(None, listo)

    # ----- interfaz común -----
    def deshacer(s): return not s.solo and s.h.mover(s.h.hechos, s.h.deshechos)
    def rehacer(s): return not s.solo and s.h.mover(s.h.deshechos, s.h.hechos)
    def enfocar(s): s.v.grab_focus()

    def tecla(s, a):
        if a in ('b', 'i', 'u', 'strike'): s.alternar(a)
        elif a in ('mas', 'menos'): s.tam(1 if a == 'mas' else -1)
        elif a.startswith('estilo'): s.estilo(ESTILOS[int(a[6:])][1] if int(a[6:]) < 1 else ESTILOS[int(a[6:]) + 1][1])
        else: return False
        return True

    def buscar(s, t, d=1):
        if not t: return None
        F = Gtk.TextSearchFlags.CASE_INSENSITIVE | Gtk.TextSearchFlags.TEXT_ONLY; a, z = s._sel()
        it = s.b.get_iter_at_offset(a if d == 0 else z if d > 0 else a)
        r = it.backward_search(t, F, None) if d < 0 else it.forward_search(t, F, None)
        if not r: r = s.b.get_end_iter().backward_search(t, F, None) if d < 0 else s.b.get_start_iter().forward_search(t, F, None)
        if not r: return False
        s.b.select_range(r[-2], r[-1]); s.v.scroll_to_mark(s.b.get_insert(), .15, False, 0, 0); return True

    def palabras(s):
        a, z = s._sel(); i, f = (s.b.get_bounds() if a == z else (s.b.get_iter_at_offset(a), s.b.get_iter_at_offset(z)))
        n = sum(any(c.isalnum() for c in p) for p in s.b.get_text(i, f, False).split()); return '{:,} palabra{}{}'.format(n, '' if n == 1 else 's', '' if a == z else ' en la selección')

    def herramientas(s, b):
        e = lambda: s._actual()[1]; B = b.boton
        B('buscar', 'oficina-buscar-symbolic', 'Buscar (Ctrl+F)', lambda: s.activate_action('win.buscar', None)); B('des', 'oficina-deshacer-symbolic', 'Deshacer (Ctrl+Z)', s.deshacer); B('reh', 'oficina-rehacer-symbolic', 'Rehacer (Ctrl+Shift+Z)', s.rehacer); B('imprimir', 'oficina-imprimir-symbolic', 'Imprimir (Ctrl+P)', lambda: s.activate_action('win.imprimir', None))
        B('orto', 'oficina-ortografia-symbolic', 'Revisar ortografía', s.ortografia, True); B('brocha', 'oficina-brocha-symbolic', 'Copiar formato', s.tomar_formato, True); b.menu('zoom', 'Zoom', lambda c: menu_zoom(s, c), ancho=5); b.separar()
        b.menu('estilo', 'Estilo', lambda c: opciones([('<span weight="%s" size="%s">%s</span>' % ('bold' if i else 'normal', ['medium', 'x-large', 'large', 'medium', 'small'][i], t), k) for i, (t, k) in enumerate(ESTILOS)], s._estilo_actual(), s.estilo, c), ancho=9); b.separar()
        b.menu('letra', 'Letra', lambda c: menu_letra(s.familias, e().get('fuente'), s.letra, c), ancho=8); b.separar()
        B('menos', 'oficina-menos-symbolic', 'Letra más chica (Ctrl+[)', lambda: s.tam(-1)); b.menu('tam', 'Tamaño', lambda c: menu_tam(e().get('sz'), lambda t: s.tam(fijo=t), c), ancho=2).set_always_show_arrow(False); b.p['tam'].add_css_class('numero'); B('mast', 'oficina-mas-symbolic', 'Letra más grande (Ctrl+])', lambda: s.tam(1)); b.separar()
        for n, i, t in (('b', 'bold', 'Negrita (Ctrl+B)'), ('i', 'italic', 'Cursiva (Ctrl+I)'), ('u', 'underline', 'Subrayado (Ctrl+U)'), ('strike', 'strikethrough', 'Tachado')): B(n, 'oficina-%s-symbolic' % i, t, lambda n=n: s.alternar(n), True)
        B('super', 'oficina-superindice-symbolic', 'Superíndice', lambda: s.vertical('superscript'), True); B('sub', 'oficina-subindice-symbolic', 'Subíndice', lambda: s.vertical('subscript'), True)
        b.tinte('color', 'Color del texto', lambda c: paleta(COLORES, lambda x: (c(), s.color(x))), 'oficina-letra-symbolic'); hl = {v: k for _, k, v in MARCAS}; b.tinte('marca', 'Resaltar', lambda c: paleta([(n, v) for n, _, v in MARCAS], lambda x: (c(), s.resaltar(hl[x]))), 'oficina-resaltador-symbolic'); b.separar()
        B('enlace', 'oficina-enlace-symbolic', 'Poner enlace', lambda: s.pedir_enlace()); B('nota', 'oficina-comentario-symbolic', 'Comentario', s.comentar); B('notapie', 'oficina-notapie-symbolic', 'Nota al pie', lambda: s.nota_pie()); B('imagen', 'oficina-imagen-symbolic', 'Insertar imagen', lambda: s.pedir_imagen()); B('tabla', 'oficina-tabla-symbolic', 'Insertar tabla', s.insertar_tabla); B('salto', 'oficina-salto-symbolic', 'Salto de página', s.insertar_salto)
        B('indice', 'oficina-indice-symbolic', 'Insertar o poner al día la tabla de contenido', s.tabla_contenido)
        b.menu('columnas', 'Columnas', lambda c: opciones([('Una columna', 1), ('Dos columnas', 2), ('Tres columnas', 3)], s.doc.columnas(), s.columnas, c), 'oficina-columnas-symbolic').set_always_show_arrow(False)
        b.menu('pie', 'Número de página, encabezado y pie', lambda c: opciones([('Número de página abajo al centro', 'center'), ('Número de página abajo a la derecha', 'right'), ('Encabezado y pie de página…', 'editar')], None, lambda k: s.pie_numero(k) if k != 'editar' else GLib.timeout_add(150, lambda: E.dialogo(s) and False), c), 'oficina-numeropagina-symbolic').set_always_show_arrow(False); b.separar()
        b.menu('alinear', 'Alineación', lambda c: fila(*[boton('oficina-%s-symbolic' % i, t, lambda k=k: (c(), s.alinear(k))) for k, i, t in (('left', 'left', 'Izquierda'), ('center', 'center', 'Centro'), ('right', 'right', 'Derecha'), ('both', 'fill', 'Justificado'))]), 'oficina-left-symbolic')
        b.menu('interlinea', 'Interlineado', lambda c: opciones([('Sencillo', 1.0), ('1.15', 1.15), ('1.5', 1.5), ('Doble', 2.0), ('Espacio antes del párrafo', ('before',)), ('Espacio después del párrafo', ('after',))], round(e().get('line', 240) / 240, 2) if e().get('lineRule', 'auto') == 'auto' else None, s.interlineado, c), 'oficina-interlineado-symbolic').set_always_show_arrow(False)
        b.tinte('fondo', 'Fondo del párrafo', lambda c: paleta(FONDOS, lambda x: (c(), s.sombrear(x))), 'oficina-relleno-symbolic')
        for n, i, t, k in (('casillas', 'casillas', 'Lista de tareas', 'casilla'), ('puntos', 'lista', 'Lista con puntos', 'bullet'), ('numeros', 'numeros', 'Lista numerada', 'decimal')): B(n, 'oficina-%s-symbolic' % i, t, lambda k=k: s.lista(k), True)
        B('msan', 'oficina-menossangria-symbolic', 'Reducir sangría', lambda: s.mover_sangria(-1)); B('psan', 'oficina-massangria-symbolic', 'Aumentar sangría', lambda: s.mover_sangria(1)); B('limpiar', 'oficina-sinformato-symbolic', 'Quitar formato', s.limpiar_formato)
        luego = lambda f: lambda: GLib.timeout_add(150, lambda: f() and False)
        b.menu('mas', 'Más', lambda c: caja(opciones([('Insertar tabla', s.insertar_tabla), ('Insertar imagen…', lambda: s.pedir_imagen()), ('Poner enlace…', lambda: s.pedir_enlace()), ('Comentario…', luego(s.comentar)), ('Salto de página', s.insertar_salto), ('Encabezado y pie de página…', luego(lambda: E.dialogo(s))), ('Tabla de contenido', s.tabla_contenido), ('Nota al pie…', luego(lambda: s.nota_pie())), ('Tachado', lambda: s.alternar('strike')), ('Superíndice', lambda: s.vertical('superscript')), ('Subíndice', lambda: s.vertical('subscript')), ('Lista de tareas', lambda: s.lista('casilla')), ('Lista numerada', lambda: s.lista('decimal')),
            ('Aumentar sangría', lambda: s.mover_sangria(1)), ('Reducir sangría', lambda: s.mover_sangria(-1)), ('Interlineado 1.5', lambda: s.interlineado(1.5)), ('Quitar formato', s.limpiar_formato), ('Mostrar u ocultar la regla', s.ver_regla)], None, lambda f: f(), c), titulo(s.palabras()), vertical=True), 'oficina-puntos-symbolic').set_always_show_arrow(False)
        b.c.append(Gtk.Box(hexpand=True)); B('regla', 'oficina-regla-symbolic', 'Mostrar u ocultar la regla', s.ver_regla, True); B('esquema', 'oficina-esquema-symbolic', 'Mostrar u ocultar el esquema', lambda: s.ver_panel(not s.panel.get_visible()), True); b.menu('modo', 'Modo', lambda c: opciones([('Editar', False), ('Solo ver', True)], s.solo, s.modo, c), 'oficina-editar-symbolic'); B('plegar', 'oficina-plegar-symbolic', 'Ocultar la barra (F10)', lambda: s.activate_action('win.formato', None))
        b.adaptar('esquema', 'regla', 'columnas', 'indice', 'notapie', 'pie', 'salto', 'tabla', 'sub', 'super', 'strike', 'fondo', 'limpiar', 'modo', 'msan', 'psan', 'buscar', 'imprimir', 'interlinea', 'nota', 'brocha', 'imagen', 'numeros', 'orto', 'casillas', 'letra', 'enlace', 'menos', 'mast', 'marca', 'zoom', 'puntos', 'alinear', 'u', 'estilo', 'color')

    def _estilo_actual(s):
        P = s.tag_de(s.b.get_iter_at_offset(s._sel()[0]), 'P'); n = s.doc.estilos.nombre(P.clave) if P else 'normal'; return n if n in dict((k, t) for t, k in ESTILOS) else None

    def estado(s, b):
        e = s._actual()[1]; n = s._estilo_actual(); P = s.tag_de(s.b.get_iter_at_offset(s._sel()[0]), 'P')
        b.texto('zoom', '%d%%' % round(s.escala * 100)); b.texto('estilo', dict((k, t) for t, k in ESTILOS).get(n, 'Texto')); b.texto('letra', e.get('fuente') or 'Letra'); b.texto('tam', '%g' % e.get('sz', 11))
        for k in ('b', 'i', 'u', 'strike'): b.marcar(k, e.get(k))
        b.marcar('super', e.get('vert') == 'superscript'); b.marcar('sub', e.get('vert') == 'subscript'); b.marcar('regla', s.rh.get_visible()); b.marcar('esquema', s.panel.get_visible())
        b.p['fondo'].raya.poner((P.efectivo.get('sombra') if P else None) or ('5E5C64' if oscuro() else 'DEDDDA'))
        b.p['alinear'].set_icon_name('oficina-%s-symbolic' % {'center': 'center', 'right': 'right', 'end': 'right', 'both': 'fill'}.get(e.get('jc'), 'left')); t = s._tipo_lista(P.efectivo) if P else None
        for k, v in (('casillas', ('casilla', 'hecha')), ('puntos', ('bullet',)), ('numeros', ('decimal',))): b.marcar(k, t in v)
        b.marcar('orto', s.orto_on); b.marcar('brocha', s.brocha); b.p['color'].raya.poner(e.get('color')); b.p['marca'].raya.poner(RESALTE.get(e.get('hl')) or e.get('fondo') or ('5E5C64' if oscuro() else 'DEDDDA')); b.p['modo'].set_icon_name('oficina-%s-symbolic' % ('ver' if s.solo else 'editar'))
        b.p['des'].set_sensitive(bool(s.h.hechos) and not s.solo); b.p['reh'].set_sensitive(bool(s.h.deshechos) and not s.solo); s._pie(); s._aqui(); s.rh.queue_draw(); s.rv.queue_draw()


class Celda(Gtk.TextView):
    def __init__(s, tabla, tc, ancho):
        super().__init__(wrap_mode=Gtk.WrapMode.WORD_CHAR, hexpand=True, vexpand=True, accepts_tab=False, left_margin=7, right_margin=7, top_margin=5, bottom_margin=5, width_request=ancho)
        s.t, s.tc = tabla, tc; b = s.get_buffer(); b.set_enable_undo(False); b.set_text(D.celda_texto(tc)); b.set_enable_undo(True); s.pintar()
        s.update_property([Gtk.AccessibleProperty.LABEL], ['Celda de tabla'])
        b.connect('changed', s._cambio)
        g = Gio.Menu(); ac = Gio.SimpleActionGroup()
        for n, t, f in (('fila', 'Agregar fila', tabla.agregar_fila), ('col', 'Agregar columna', tabla.agregar_col), ('xfila', 'Quitar fila', tabla.quitar_fila), ('xcol', 'Quitar columna', tabla.quitar_col)):
            a = Gio.SimpleAction.new(n, None); a.connect('activate', lambda *_, f=f: f(tc)); a.set_enabled('col' not in n or tabla.regular); ac.add_action(a); g.append(t, 'tabla.' + n)
        s.insert_action_group('tabla', ac); m = Gio.Menu(); m.append_section(None, g); s.set_extra_menu(m)
        k = Gtk.EventControllerKey(propagation_phase=Gtk.PropagationPhase.CAPTURE); k.connect('key-pressed', s._tecla); s.add_controller(k)

    def _cambio(s, b):
        D.celda_poner(s.tc, b.get_text(*b.get_bounds(), False)); s.pintar(); s.t.pag.modificado = True

    def pintar(s):
        r = s.tc.find('.//' + qn('w:r')); rp = r.find(qn('w:rPr')) if r is not None else None
        e = s.t.pag.doc.estilos.corrida(D.xml(rp)); b = s.get_buffer(); t = b.get_tag_table().lookup('f') or b.create_tag('f')
        p = s.tc.find(qn('w:p')); pe = s.t.pag.doc.estilos.parrafo(D.xml(p.find(qn('w:pPr')))) if p is not None else {}
        t.props.weight = 700 if e.get('b', pe.get('b')) else 400; t.props.style = Pango.Style.ITALIC if e.get('i') else Pango.Style.NORMAL
        fam = familia(e.get('fuente') or pe.get('fuente'), s.t.pag.familias)
        if fam: t.props.family = fam
        t.props.size_points = e.get('sz', pe.get('sz', 11)) * s.t.pag.escala
        s.set_justification({'center': Gtk.Justification.CENTER, 'right': Gtk.Justification.RIGHT}.get(pe.get('jc'), Gtk.Justification.LEFT))
        f = s.tc.find(qn('w:tcPr') + '/' + qn('w:shd')); f = D.val(f, 'w:fill') if f is not None else None
        if f and f != 'auto': t.props.foreground_rgba = rgba(e.get('color') or '241F31'); s.t.fondo(s, f)
        elif e.get('color'): t.props.foreground_rgba = rgba(e['color'], True)
        b.apply_tag(t, *b.get_bounds())

    def alternar(s, n):
        if n not in ('b', 'i', 'strike') or s.t.pag.solo: return
        hay = s.tc.find('.//' + qn('w:r') + '/' + qn('w:rPr') + '/' + qn('w:' + n)) is not None
        D.celda_formato(s.tc, n, hay); s.pintar(); s.t.pag.modificado = True

    def _tecla(s, c, k, cod, m):
        if k in (Gdk.KEY_Tab, Gdk.KEY_ISO_Left_Tab):
            l = s.t.celdas; i = l.index(s) + (1 if k == Gdk.KEY_Tab else -1)
            if i >= len(l): s.t.agregar_fila(s.tc); l = s.t.celdas
            if 0 <= i < len(l): l[i].grab_focus()
            return True
        return False


class Tabla(Gtk.Grid):
    MAX = 600
    def __init__(s, pag, e): super().__init__(); s.pag, s.e = pag, e; s.add_css_class('tabla'); s.armar()

    def armar(s):
        while (h := s.get_first_child()): s.remove(h)
        s.celdas = []; s.regular = True; fs = s.e.findall(qn('w:tr')); g = [D.ancho(x) for x in s.e.findall(qn('w:tblGrid') + '/' + qn('w:gridCol'))]
        tot = sum(g) or 1; util = s.pag.ancho_util(); ancho = min(util, tot * PX if sum(g) else util) * s.pag.escala; arriba = {}; n = 0
        for i, f in enumerate(fs):
            c = 0
            for tc in f.findall(qn('w:tc')):
                pr = tc.find(qn('w:tcPr')); sp = vm = None
                if pr is not None: sp, vm = pr.find(qn('w:gridSpan')), pr.find(qn('w:vMerge'))
                k = int(D.val(sp, d='1')); n += 1
                if sp is not None or vm is not None: s.regular = False
                if vm is not None and D.val(vm) != 'restart' and c in arriba:
                    w, fila0 = arriba[c]; s.remove(w); s.attach(w, c, fila0, k, i - fila0 + 1); c += k; continue
                a = int(ancho * sum(g[c:c + k]) / tot) if sum(g[c:c + k]) else int(ancho / max(len(g), 1) * k)
                if n <= s.MAX and D.celda_editable(tc): w = Celda(s, tc, max(a, 30)); s.celdas.append(w)
                else: w = Gtk.Label(label='\n'.join(D.texto_de(p) for p in tc.findall(qn('w:p'))) or ('(contenido protegido)' if len(tc) > 2 else ''), wrap=True, xalign=0, yalign=0, width_request=max(a, 30)); w.add_css_class('fija')
                w.add_css_class('celda'); s.attach(w, c, i, k, 1); arriba[c] = (w, i); c += k

    def fondo(s, w, f):
        p = Gtk.CssProvider(); p.load_from_string('textview, textview > text { background: #%s; }' % f[-6:])
        for c in (w,): c.get_style_context().add_provider(p, 800)

    def _hecho(s, foco=None):
        s.armar(); s.pag.modificado = True
        if foco is not None:
            for c in s.celdas:
                if c.tc is foco: c.grab_focus()

    def _vaciar(s, tc):
        D.celda_poner(tc, '') if D.celda_editable(tc) else None
        pr = tc.find(qn('w:tcPr')); v = pr.find(qn('w:vMerge')) if pr is not None else None
        if v is not None: pr.remove(v)

    def agregar_fila(s, tc):
        f = tc.getparent(); n = D.copy.deepcopy(f)
        for k in list(n.attrib): del n.attrib[k]
        for t in n.findall(qn('w:tc')):
            if not D.celda_editable(t):
                for p in [x for x in t if x.tag != qn('w:tcPr')]: t.remove(p)
                t.append(D.parse_xml('<w:p xmlns:w="%s"/>' % D.W))
            s._vaciar(t)
        f.addnext(n); s._hecho(n.find(qn('w:tc')))

    def agregar_col(s, tc):
        i = tc.getparent().findall(qn('w:tc')).index(tc); nueva = None
        for f in s.e.findall(qn('w:tr')):
            t = f.findall(qn('w:tc')); t = t[min(i, len(t) - 1)]; n = D.copy.deepcopy(t)
            for p in [x for x in n if x.tag != qn('w:tcPr')]: n.remove(p)
            n.append(D.parse_xml('<w:p xmlns:w="%s"/>' % D.W)); t.addnext(n)
            if t is tc: nueva = n
        g = s.e.findall(qn('w:tblGrid') + '/' + qn('w:gridCol'))
        if g: g[min(i, len(g) - 1)].addnext(D.copy.deepcopy(g[min(i, len(g) - 1)])); s._reajustar(sum(D.ancho(x) for x in g))
        s._hecho(nueva)

    def _reajustar(s, total):
        g = s.e.findall(qn('w:tblGrid') + '/' + qn('w:gridCol')); t = sum(D.ancho(x) for x in g) or 1
        for x in g: x.set(qn('w:w'), str(int(D.ancho(x) * total / t)))
        for f in s.e.findall(qn('w:tr')):
            for x, c in zip(g, f.findall(qn('w:tc'))):
                w = c.find(qn('w:tcPr') + '/' + qn('w:tcW'))
                if w is not None: w.set(qn('w:w'), D.val(x, 'w:w')); w.set(qn('w:type'), 'dxa')

    def quitar_fila(s, tc):
        f = tc.getparent()
        if len(s.e.findall(qn('w:tr'))) < 2: return s.pag.avisar('Para quitar la tabla, bórrala desde el renglón de abajo')
        s.e.remove(f); s._hecho(); s.pag.v.grab_focus()

    def quitar_col(s, tc):
        i = tc.getparent().findall(qn('w:tc')).index(tc)
        if len(tc.getparent().findall(qn('w:tc'))) < 2: return
        g = s.e.findall(qn('w:tblGrid') + '/' + qn('w:gridCol')); tot = sum(D.ancho(x) for x in g)
        for f in s.e.findall(qn('w:tr')):
            t = f.findall(qn('w:tc'))
            if i < len(t): f.remove(t[i])
        if i < len(g): g[i].getparent().remove(g[i]); s._reajustar(tot)
        s._hecho(); s.pag.v.grab_focus()
