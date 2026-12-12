"""Edición de texto con formato de Word. Lo usan el cuerpo del documento y cada celda de una tabla.
Cada carácter lleva etiquetas: P (pPr del párrafo), R (rPr de la letra), K (objeto), L (enlace) y O (párrafo original)."""
import re, tempfile
from comun import *
from gi.repository import Gio, GLib, Graphene, Pango
import documento as D
import indice as I
import notas as N
import ortografia as O
from documento import cambiar, qn
from imagenes import ConImagenes, Foto

PX = 96 / 1440
RESALTE = {'yellow': 'F9F06B', 'green': '8FF0A4', 'cyan': '93DDEB', 'magenta': 'F0A6E8', 'blue': '99C1F1', 'red': 'F66151', 'lightGray': 'DEDDDA', 'darkGray': '9A9996'}
AUTO = {'*': 'bullet', '-': 'bullet', '1.': 'decimal', '1)': 'decimal', '[]': 'casilla', '[ ]': 'casilla', '#': 'heading 1', '##': 'heading 2', '###': 'heading 3'}
URL = re.compile(r'(?:^|(?<=\s))((?:https?://|www\.)\S*[^\s.,;:)\]!?]|[\w.+-]+@[\w-]+\.[\w.-]*\w)$')
WEB = ('http', 'https', 'mailto')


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


class Globo(GObject.Object, Gdk.Paintable):
    """Marca amarilla de un comentario."""
    def __init__(s, vista): super().__init__(); s.i = Gtk.IconTheme.get_for_display(vista.get_display()).lookup_icon('oficina-comentario-symbolic', None, 18, 1, Gtk.TextDirection.NONE, 0)
    def do_get_intrinsic_width(s): return 18
    def do_get_intrinsic_height(s): return 18
    def do_snapshot(s, sn, w, h): s.i.snapshot_symbolic(sn, w, h, [rgba('E5A50A' if oscuro() else 'B5780B')])


class Vista(Gtk.TextView):
    """TextView que además dibuja viñetas y números de lista."""
    ed = None
    def do_snapshot_layer(s, capa, sn):
        if capa != Gtk.TextViewLayer.BELOW_TEXT or not s.ed: return
        b, r = s.ed.b, s.get_visible_rect(); s.ed.papel(sn, r); m = s.ed.marcas()
        s.ed.rayas(sn, r)
        if not m: return
        it = s.get_line_at_y(r.y)[0]; n = it.get_line(); color = s.get_color()
        while n < len(m):
            if m[n]:
                it = b.get_iter_at_line(n)[1]; z = s.get_iter_location(it)
                if z.y > r.y + r.height: break
                t = s.ed.tag_de(it, 'P'); e = t.efectivo
                l = s.create_pango_layout(m[n]); f = s.get_pango_context().get_font_description().copy()
                f.set_size(int(e.get('sz', 11) * s.ed.escala * Pango.SCALE)); f.set_family(familia(e.get('fuente'), s.ed.familias) or f.get_family()); l.set_font_description(f)
                w, h = l.get_pixel_size(); izq = e.get('izq', 0) * PX * s.ed.escala; col = max(-e.get('pri', 0) * PX, 18) * s.ed.escala
                sn.save(); sn.translate(Graphene.Point().init(s.get_left_margin() + min(izq - col, izq - w - 5), z.y + max(0, z.height - h)))
                sn.append_layout(l, color); sn.restore()
            elif n % 8 == 0 and s.get_iter_location(b.get_iter_at_line(n)[1]).y > r.y + r.height: break
            n += 1


class Edicion(ConImagenes):
    """Necesita: b (buffer), v (vista), doc, escala, familias, solo, orto, tag(), revisar(), avisar() y ancho_util()."""
    pend = None; sucio = None; _enter = False; _guardia = False; _marcas = None; _ult = None; brocha = None; auto_on = True; _globo = None; _tecleo = False

    def conectar(s):
        """Teclado y ratón de la vista."""
        v = s.v; s.b.connect('mark-set', s._marca); s.b.connect('insert-text', lambda b, i, t, n: setattr(s, '_ult', t)); v.connect('paste-clipboard', s._pegar); s.preparar_imagenes()
        g = Gtk.GestureClick(button=1); g.connect('released', s._clic); v.add_controller(g)
        k = Gtk.EventControllerKey(propagation_phase=Gtk.PropagationPhase.CAPTURE); k.connect('key-pressed', s._tecla); v.add_controller(k)
        d = Gtk.GestureClick(button=3, propagation_phase=Gtk.PropagationPhase.CAPTURE); d.connect('pressed', s._derecho); v.add_controller(d)
        lg = Gtk.EventControllerLegacy(propagation_phase=Gtk.PropagationPhase.CAPTURE); lg.connect('event', lambda c, _: s._suelta(c.get_current_event()))       # PyGObject entrega vacío el evento de la señal
        v.add_controller(lg); ac = Gio.SimpleActionGroup(); v.insert_action_group('orto', ac)
        for n, f in (('cambiar', s._corregir), ('aprender', lambda t: s._aceptar(t, True)), ('ignorar', lambda t: s._aceptar(t, False))): x = Gio.SimpleAction.new(n, GLib.VariantType('s')); x.connect('activate', lambda a, q, f=f: f(q.get_string())); ac.add_action(x)
        v.set_has_tooltip(True); v.connect('query-tooltip', s._ayuda)

    def rayas(s, sn, r):
        """Líneas horizontales: párrafos con borde abajo."""
        ts = [t for t in list(s.tags.values()) if t.clase == 'P' and t.efectivo.get('raya')]
        for t in ts:
            i = s.b.get_start_iter()
            while i.has_tag(t) or i.forward_to_tag_toggle(t):
                if not i.has_tag(t): break
                while i.has_tag(t):
                    y, h = s.v.get_line_yrange(i)
                    if y + h >= r.y and y <= r.y + r.height:
                        c = rgba(t.efectivo['raya']) if t.efectivo['raya'] != 'auto' else s.v.get_color(); x = s.v.get_left_margin() + max(t.efectivo.get('izq', 0), 0) * PX * s.escala
                        sn.append_color(c, Graphene.Rect().init(x, y + h - t.props.pixels_below_lines - 2, s.v.get_width() - s.v.get_right_margin() - x, max(1, round(s.escala))))
                    if not i.forward_line(): return

    def interlineado(s, v):
        if isinstance(v, tuple): return s._cada_parrafo(lambda p, e: D.ajustar(p, 'p', 'spacing', **{v[0]: 0 if e.get(v[0], 0) > 0 else 160}))
        s._cada_parrafo(lambda p, e: D.ajustar(p, 'p', 'spacing', line=int(v * 240), lineRule='auto'))

    def poner_sangria(s, **c):
        def f(p, e):
            v = {k: e.get(k, 0) for k in ('izq', 'pri', 'der')}; v.update(c); n = lambda x: str(int(round(x))); pri = v['pri']
            return D.ajustar(p, 'p', 'ind', left=n(v['izq']), right=n(v['der']), start=None, end=None, firstLine=n(pri) if pri >= 0 else None, hanging=n(-pri) if pri < 0 else None)
        s._cada_parrafo(f)

    def mover_sangria(s, d):
        P = s.tag_de(s.b.get_iter_at_offset(s._sel()[0]), 'P')
        if P and s._tipo_lista(P.efectivo): return s._nivel(d)
        s._cada_parrafo(lambda p, e: D.ajustar(p, 'p', 'ind', left=str(int(max(e.get('izq', 0) + 720 * d, 0))), start=None))

    def _derecho(s, g, n, x, y):
        """Arma el menú del botón derecho según lo que hay debajo."""
        ok, i = s.v.get_iter_at_location(*s.v.window_to_buffer_coords(Gtk.TextWindowType.WIDGET, int(x), int(y))); t = s.b.get_tag_table().lookup('orto'); m = Gio.Menu()
        if ok and s.imagen_en(i) and not s.solo: s.elegir_imagen(i.get_offset()); m.append_section(None, s.menu_imagen())
        elif ok and t and i.has_tag(t): m.append_section(None, s.menu_orto(i))
        if ok and not s.solo:
            l = s.enlace_en(i.get_offset())
            if l and not s.imagen_en(i): s.b.place_cursor(i); q = Gio.Menu(); q.append('Cambiar el enlace…', 'doc.enlace'); q.append('Quitar el enlace', 'doc.quitar-enlace'); m.append_section(None, q)
        e = s.menu_propio()
        if e: m.append_section(None, e)
        s.v.set_extra_menu(m)

    def menu_propio(s):
        m = Gio.Menu(); [m.append(t, 'doc.' + a) for t, a in (('Pegar sin formato', 'pegar-simple'), ('Comentario…', 'comentar'), ('Párrafo…', 'parrafo'))]; return None if s.solo else m

    @staticmethod
    def menu_imagen():
        m, g = Gio.Menu(), Gio.Menu()
        for t, a in (('Recortar…', 'im-recortar'), ('Tamaño…', 'im-tam'), ('Cambiar imagen…', 'im-cambiar'), ('Descripción…', 'im-alt'), ('Tamaño original', 'im-original'), ('Guardar imagen…', 'im-guardar')): m.append(t, 'doc.' + a)
        for t, a in (('A la derecha', 'der'), ('A la izquierda', 'izq'), ('Voltear horizontalmente', 'h'), ('Voltear verticalmente', 'v')): g.append(t, "doc.im-girar('%s')" % a)
        m.append_submenu('Girar', g); return m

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

    def tag_de(s, it, clase): return next((t for t in it.get_tags() if getattr(t, 'clase', '') == clase), None)

    def poner(s, t, a, z):
        """Aplica una etiqueta y quita las demás de su clase entre dos posiciones."""
        if a >= z: return
        i, f = s.b.get_iter_at_offset(a), s.b.get_iter_at_offset(z); viejas = set(i.get_tags()); x = i.copy()
        while x.forward_to_tag_toggle(None) and x.compare(f) < 0: viejas.update(x.get_tags())
        for v in viejas:
            if v is not t and getattr(v, 'clase', '') == t.clase: s.b.remove_tag(v, i, f)
        s.b.apply_tag(t, i, f)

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
            if P and P.efectivo.get('raya'): s.poner(s.tag('P', cambiar(P.clave, 'p', 'pBdr')), o, o + 1); return
            if P and s._tipo_lista(P.efectivo) == 'hecha': s.poner(s.tag('P', cambiar(P.clave, 'p', 'numPr', {}, {'ilvl': P.efectivo.get('nivel', 0), 'numId': s.doc.nueva_lista('casilla')})), o, o + 1)
            if s.doc.estilos.nombre(P.clave).startswith(('heading', 'title', 'subtitle')): s.poner(s.tag('P', ''), o, o + 1); s.poner(s.tag('R', ''), o, o + 1)
            elif 'pageBreakBefore' in P.clave: s.poner(s.tag('P', cambiar(P.clave, 'p', 'pageBreakBefore')), o, o + 1)

    def _marca(s, b, it, m):
        if m.get_name() not in ('insert', 'selection_bound') or s._guardia: return
        if m.get_name() == 'insert': s.pend = None; s.sincronizar(); s.cerrar_globo()
        s.marcar_imagen()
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

    def alternar(s, n, x=None):
        x = s._actual()[1].get(n, False) if x is None else x; on = {'val': 'single'} if n == 'u' else {}; off = {'val': 'none' if n == 'u' else '0'}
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

    def resaltar(s, c): s._cada_corrida(lambda r, e: s._resalte(r, c))
    def _resalte(s, r, c):
        """c es un nombre de Word ('yellow'), un color o None."""
        c = next((k for k, v in RESALTE.items() if v == c), c); r = cambiar(cambiar(r, 'r', 'shd'), 'r', 'highlight')
        return r if not c else cambiar(r, 'r', 'highlight', {'val': c}) if c in RESALTE else cambiar(r, 'r', 'shd', {'val': 'clear', 'color': 'auto', 'fill': c})

    def limpiar_formato(s): s._cada_corrida(lambda r, e: '')

    def alinear(s, j): s._cada_parrafo(lambda p, e: cambiar(p, 'p', 'jc', {'val': j} if j != 'left' else None))

    def sombrear(s, c): s._cada_parrafo(lambda p, e: cambiar(p, 'p', 'shd', {'val': 'clear', 'color': 'auto', 'fill': c} if c else None))

    def vertical(s, v):
        """Superíndice o subíndice; si ya lo tiene, lo quita."""
        x = s._actual()[1].get('vert') == v; s._cada_corrida(lambda r, e: cambiar(r, 'r', 'vertAlign', None if x else {'val': v}))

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

    def poner_obj(s, it, o, etiquetar=True):
        i = it.get_offset()
        if o.tipo == 'tabla':
            from tablas import Tabla
            s.v.add_child_at_anchor(Tabla(s, o.elems[0]), s.b.create_child_anchor(it))
        elif o.tipo == 'bloque' and I.es_indice(o.elems[0]):
            s.v.add_child_at_anchor(I.Indice(s, o), s.b.create_child_anchor(it))
        else:
            p = None
            if o.tipo == 'imagen':
                try: p = Foto(Gdk.Texture.new_from_bytes(GLib.Bytes.new(o.datos)), o, s)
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
        try: o = s.doc.imagen(ruta, min(s.ancho_util(), 600)); s.que_quepa(o); s.insertar(o); GLib.idle_add(lambda: s._sel()[0] and s.elegir_imagen(s._sel()[0] - 1) and False)      # queda elegida, lista para cambiar su tamaño
        except Exception: s.avisar('Esa imagen no se puede usar (prueba con PNG o JPG)')

    def insertar_salto(s): s.insertar(s.doc.salto(), True)

    def enlace(s, url, texto=None):
        url = s.completa(url); e = s.doc.enlace(url); a, z = s._sel()
        def f():
            i, j = a, z
            if texto is not None and texto != s.b.get_text(s.b.get_iter_at_offset(i), s.b.get_iter_at_offset(j), False): s.b.delete_selection(False, True); s.b.insert(s.b.get_iter_at_offset(i), texto); j = i + len(texto)
            elif i == j: s.b.insert_at_cursor(url); j = i + len(url)
            s.poner(s.tag('L', e), i, j)
        s.accion(f)

    @staticmethod
    def completa(url): return url if '://' in url or url.startswith('mailto:') else ('mailto:' if '@' in url else 'https://') + url

    def enlace_en(s, pos):
        """(inicio, fin, Enlace) del enlace en esa posición, o None."""
        for p in (pos, pos - 1):
            if p < 0: continue
            i = s.b.get_iter_at_offset(p); t = s.tag_de(i, 'L')
            if not t: continue
            a, z = i.copy(), i.copy(); a.starts_tag(t) or a.backward_to_tag_toggle(t); z.forward_to_tag_toggle(t); return a.get_offset(), z.get_offset(), t.clave
        return None

    def quitar_enlace(s):
        l = s.enlace_en(s._sel()[0])
        if l: s.accion(lambda: s.b.remove_tag(s.tag('L', l[2]), s.b.get_iter_at_offset(l[0]), s.b.get_iter_at_offset(l[1])))

    def abrir_enlace(s, url):
        if url.split(':')[0].lower() in WEB: Gtk.UriLauncher(uri=url).launch(s.v.get_root(), None, None)

    def globo_enlace(s, l):
        """Burbuja con la dirección: abrir, copiar, cambiar o quitar."""
        s.cerrar_globo(); p = Gtk.Popover(autohide=False, can_focus=False); p.add_css_class('formato'); p.set_parent(s.v); q = Gdk.Rectangle(); q.x, q.y, q.width, q.height = map(int, s._lugar(s.b.get_iter_at_offset(l[0]))); p.set_pointing_to(q); url = l[2].url
        t = Gtk.Button(label=url if len(url) < 44 else url[:43] + '…', tooltip_text='Abrir el enlace', css_classes=['flat'], focus_on_click=False); t.connect('clicked', lambda *_: (s.cerrar_globo(), s.abrir_enlace(url)))
        p.set_child(caja(t, boton('oficina-duplicar-symbolic', 'Copiar la dirección', lambda: (s.v.get_clipboard().set(url), s.cerrar_globo())), boton('oficina-editar-symbolic', 'Cambiar el enlace', lambda: (s.cerrar_globo(), s.pedir_enlace())), boton('oficina-quitar-symbolic', 'Quitar el enlace', lambda: (s.cerrar_globo(), s.quitar_enlace())), esp=2))
        s._globo = p; p.popup()

    def cerrar_globo(s):
        p, s._globo = s._globo, None
        if p: p.popdown(); GLib.idle_add(lambda: p.unparent() and False)

    def _clic(s, g, n, x, y):
        bx, by = s.v.window_to_buffer_coords(Gtk.TextWindowType.WIDGET, int(x), int(y)); li = s.v.get_line_at_y(by)[0]
        if li.get_line() < len(s.marcas()) and s.marcas()[li.get_line()] in ('☐', '☑', '☒') and 0 < s.v.get_iter_location(li).x - bx < 30 * s.escala and s.palomear(li.get_line()): return
        ok, it = s.v.get_iter_at_location(bx, by); K = s.tag_de(it, 'K') if ok else None
        if K and K.obj.tipo == 'comentario' and not s.solo: s.b.place_cursor(it); return s.comentar(K.obj)
        if K and N.ident(K.obj) and not s.solo: s.b.place_cursor(it); return s.nota_pie(K.obj)
        o = s.imagen_en(it) if ok else None
        if o and n == 1 and s._sel()[1] - s._sel()[0] <= 1: return s.elegir_imagen(it.get_offset())
        if o and n == 2 and not s.solo: s.elegir_imagen(it.get_offset()); return s.recortar_imagen()
        L = s.tag_de(it, 'L') if ok else None
        if not L or not L.clave.url: return
        if g.get_current_event_state() & MANDO or s.solo: s.abrir_enlace(L.clave.url)
        elif n == 1 and s._sel()[0] == s._sel()[1]: s.globo_enlace(s.enlace_en(it.get_offset()))

    def _pegar(s, v):
        """Pega imágenes y texto con formato de otras apps. Lo copiado aquí ya trae el suyo."""
        c = v.get_clipboard(); f = c.get_formats(); texto = f.contain_gtype(GObject.TYPE_STRING); propio = f.contain_gtype(Gtk.TextBuffer)
        if s.solo or propio: return
        if f.contain_gtype(Gdk.Texture) and not texto:
            v.stop_emission_by_name('paste-clipboard')
            def listo(c, r):
                try: t = c.read_texture_finish(r)
                except GLib.Error: return
                with tempfile.NamedTemporaryFile(suffix='.png') as a: t.save_to_png(a.name); s.insertar_imagen(a.name)
            c.read_texture_async(None, listo)
        elif f.contain_mime_type('text/html'):
            v.stop_emission_by_name('paste-clipboard'); sal = Gio.MemoryOutputStream.new_resizable()
            def fin(o, r):
                try: o.splice_finish(r); s.pegar_html(sal.steal_as_bytes().get_data())
                except Exception: s.pegar_simple()
            def lee(c, r):
                try: e, _ = c.read_finish(r)
                except GLib.Error: return s.pegar_simple()
                sal.splice_async(e, Gio.OutputStreamSpliceFlags.CLOSE_SOURCE | Gio.OutputStreamSpliceFlags.CLOSE_TARGET, 0, None, fin)
            c.read_async(['text/html'], 0, None, lee)

    def pegar_simple(s):
        def listo(c, r):
            try: t = c.read_text_finish(r)
            except GLib.Error: return
            if t: s.escribir(t.replace('\r\n', '\n').replace('\r', '\n'))
        s.v.get_clipboard().read_text_async(None, listo)

    def pegar_html(s, datos):
        from pegado import leer
        ls = leer(s.doc, datos)
        if not ls: return s.pegar_simple()
        def f():
            s.b.delete_selection(False, True); it = s.b.get_iter_at_mark(s.b.get_insert()); vacia = it.starts_line() and it.ends_line(); s._enter = False
            for n, (ppr, segs) in enumerate(ls):
                if n: s.b.insert_at_cursor('\n')
                for t, r, e in segs:
                    a = s.b.get_iter_at_mark(s.b.get_insert()).get_offset(); s.b.insert_at_cursor(t); s.poner(s.tag('R', r), a, a + len(t)); viejo = s.tag_de(s.b.get_iter_at_offset(a), 'L')
                    if viejo: s.b.remove_tag(viejo, s.b.get_iter_at_offset(a), s.b.get_iter_at_offset(a + len(t)))
                    if e: s.poner(s.tag('L', e), a, a + len(t))
                if vacia or n:
                    i = s.b.get_iter_at_mark(s.b.get_insert()); i.set_line_offset(0); a = i.get_offset(); i.forward_line(); s.poner(s.tag('P', ppr), a, i.get_offset())
            s._enter = False
        s.accion(f); s.v.scroll_mark_onscreen(s.b.get_insert())

    # ----- escribir más cosas -----
    def escribir(s, t): s.accion(lambda: (s.b.delete_selection(False, True), s.b.insert_at_cursor(t)))

    def linea_horizontal(s):
        def f():
            i = s.b.get_iter_at_mark(s.b.get_insert())
            if i.get_chars_in_line() > 1: (None if i.ends_line() else i.forward_to_line_end()); s.b.place_cursor(i); s.b.insert_at_cursor('\n')
            a = s.b.get_iter_at_mark(s.b.get_insert()).get_offset(); s.b.insert_at_cursor('\n'); s.poner(s.tag('P', s.doc.con_raya('')), a, a + 1); s.poner(s.tag('P', ''), a + 1, a + 2); s._enter = False
        s.accion(f)

    def mayus(s, como):
        """'may', 'min' o 'tit' en la selección o en la palabra del cursor, sin perder el formato."""
        a, z = s._sel()
        if a == z:
            i = s.b.get_iter_at_offset(a); j = i.copy(); i.starts_word() or i.backward_word_start(); j.ends_word() or j.forward_word_end(); a, z = i.get_offset(), j.get_offset()
        if a >= z: return
        t = s.b.get_slice(s.b.get_iter_at_offset(a), s.b.get_iter_at_offset(z), True); n = t.upper() if como == 'may' else t.lower() if como == 'min' else re.sub(r"[^\W\d_]+", lambda m: m[0][0].upper() + m[0][1:].lower(), t)
        if len(n) != len(t): return
        def f():
            i = 0
            while i < len(t):
                if t[i] == n[i] or t[i] == '\ufffc': i += 1; continue
                x = s.b.get_iter_at_offset(a + i); y = x.copy(); y.forward_to_tag_toggle(None); k = i + 1; tope = min(y.get_offset() - a, len(t))
                while k < tope and t[k] != n[k]: k += 1
                tags = [g for g in x.get_tags() if hasattr(g, 'clase')]; s.b.delete(x, s.b.get_iter_at_offset(a + k)); s.b.insert(s.b.get_iter_at_offset(a + i), n[i:k])
                for g in tags: s.poner(g, a + i, a + k)
                i = k
            s.b.select_range(s.b.get_iter_at_offset(a), s.b.get_iter_at_offset(z))
        s.accion(f)

    def parrafo(s, **k):
        """Cambia espacio (antes, despues en puntos; linea en renglones) y saltos (junto, entero, aparte) del párrafo."""
        def f(p, e):
            c = {n: int(k[o] * 20) for n, o in (('before', 'antes'), ('after', 'despues')) if o in k}
            if 'linea' in k: c.update(line=int(k['linea'] * 240), lineRule='auto')
            if c: p = D.ajustar(p, 'p', 'spacing', **c)
            for n, o in (('keepNext', 'junto'), ('keepLines', 'entero'), ('pageBreakBefore', 'aparte')):
                if o in k: p = cambiar(p, 'p', n, {} if k[o] else None)
            return p
        s._cada_parrafo(f)

    def estilo_lista(s, v, desde_aqui=False):
        """Cambia el tipo de toda la lista donde está el cursor, o la hace lista. Con desde_aqui, la numeración empieza de nuevo en este párrafo."""
        i = s.b.get_iter_at_offset(s._sel()[0]); P = s.tag_de(i, 'P')
        if not P or s._tipo_lista(P.efectivo) is None: return s.lista(v) if not desde_aqui else None
        num = P.efectivo.get('num'); n = s.doc.nueva_lista(v if v else s.doc.tipo_de(num)); i.set_line_offset(0)
        if not desde_aqui: i = s.b.get_start_iter()
        o = i.get_offset()
        def f():
            x = s.b.get_iter_at_offset(o)
            while True:
                T = s.tag_de(x, 'P'); a = x.get_offset(); y = x.copy(); sigue = y.forward_line(); z = y.get_offset()
                if T and T.efectivo.get('num') == num: s.poner(s.tag('P', cambiar(cambiar(T.clave, 'p', 'ind'), 'p', 'numPr', {}, {'ilvl': T.efectivo.get('nivel', 0), 'numId': n})), a, z)
                if not sigue or y.is_end(): break
                x = s.b.get_iter_at_offset(z)
        s.accion(f)

    def estilo_igual(s):
        """El estilo del párrafo toma el formato del texto donde está el cursor."""
        e = s._actual()[1]; P = s.tag_de(s.b.get_iter_at_offset(s._sel()[0]), 'P'); s.doc.igualar_estilo(P.clave if P else '', e); s.repintar(); s.modificado = True; s.avisar('Estilo actualizado en todo el documento')

    def automatico(s):
        """Formato al escribir: «* », «1. », «[] », «# », «---» y direcciones web. Deshacer lo quita."""
        t, s._ult = s._ult, None
        if not s.auto_on or t not in (' ', '\n') or s.solo: return
        i = s.b.get_iter_at_mark(s.b.get_insert()); l = i.copy()
        if t == '\n':
            if not l.backward_line(): return
            f = l.copy(); f.ends_line() or f.forward_to_line_end(); tx = s.b.get_slice(l, f, True)
            if tx == '---':
                a = l.get_offset()
                def g(): s.b.delete(s.b.get_iter_at_offset(a), s.b.get_iter_at_offset(a + 3)); s.poner(s.tag('P', s.doc.con_raya('')), a, a + 1)
                return s.accion(g)
        else:
            l.set_line_offset(0); tx = s.b.get_slice(l, i, True)[:-1]; P = s.tag_de(l, 'P'); que = AUTO.get(tx)
            if que and P and s._tipo_lista(P.efectivo) is None and not P.titulo:
                a = l.get_offset()
                def g(): s.b.delete(s.b.get_iter_at_offset(a), s.b.get_iter_at_offset(a + len(tx) + 1)); (Edicion.estilo if que[0] == 'h' else Edicion.lista)(s, que); s._enter = False
                return s.accion(g)
        m = URL.search(tx); a = l.get_offset() + m.start(1) if m else 0
        if m and not s.tag_de(s.b.get_iter_at_offset(a), 'L'): s.accion(lambda: s.poner(s.tag('L', s.doc.enlace(s.completa(m[1]))), a, a + len(m[1])))
