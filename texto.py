"""Página de documento (.docx): hojas, barra, esquema, historial y búsqueda. Lo que es escribir y dar formato está en edicion.py."""
import re, time
from comun import *
from gi.repository import Gio, GLib, Pango
import dialogos as V
import documento as D
import ortografia as O
import revisor
import sistema
from edicion import PX, RESALTE, Edicion, Vista
from membrete import membrete
from paginas import Paginas
import encabezado as E
import indice as I
import notas as N
from regla import Regla
from tablas import Cuadricula, Tabla

ESTILOS = [('Texto', None), ('Título', 'title'), ('Subtítulo', 'subtitle')] + [('Título %d' % i, 'heading %d' % i) for i in range(1, 7)] + [('Cita', 'quote')]
VISTA_ESTILO = {None: 'size="medium"', 'title': 'size="x-large" weight="bold"', 'subtitle': 'size="large" alpha="70%"', 'heading 1': 'size="large" weight="bold"', 'heading 2': 'size="medium" weight="bold"', 'quote': 'size="medium" style="italic"'}
AIRE = 22            # espacio alrededor del papel
LISTAS = [('•  Punto', 'bullet'), ('◦  Círculo', 'bullet:◦'), ('▪  Cuadro', 'bullet:▪'), ('–  Guion', 'bullet:–'), ('➢  Flecha', 'bullet:➢'), ('✓  Palomita', 'bullet:✓'), ('1.  2.  3.', 'decimal'), ('1)  2)  3)', 'decimal:decimal:)'), ('a.  b.  c.', 'decimal:lowerLetter'), ('A.  B.  C.', 'decimal:upperLetter'), ('i.  ii.  iii.', 'decimal:lowerRoman'), ('I.  II.  III.', 'decimal:upperRoman')]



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
        if not s.activo or getattr(t, 'clase', 'K') == 'K': return           # la marca de un objeto va y viene con el objeto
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

    def tabla(s, e, antes, despues, foco, letra):
        """Cambio dentro de una tabla: se guarda cómo era antes y cómo quedó. Teclear seguido cuenta como un solo paso."""
        if not s.activo: return
        ahora = time.monotonic(); s.deshechos.clear(); h = s.hechos
        if letra and h and s.act is None and len(h[-1]) == 1 and h[-1][0][0] == 'tbl' and h[-1][0][1] is e and getattr(s, 'sigue', None) == ('tbl', foco) and ahora - s.hora < 1.5: h[-1] = [('tbl', e, (h[-1][0][2][0], despues), foco)]
        elif s.act is not None: s.act.append(('tbl', e, (antes, despues), foco))
        else: h.append([('tbl', e, (antes, despues), foco)])
        s.sigue = ('tbl', foco) if letra else None; s.hora = ahora; s.p.tocado(None)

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
        g = de.pop(); s.activo = False; inv = []; pos = None; auto = None
        for op in reversed(g):
            k, i, n = op[:3]
            if k == 'auto': auto = op; inv.append((k, n, i, op[3]))         # corrección automática: lleva el lugar del cursor antes y después
            elif k == 'tbl':
                w = next((w for w in s.p.tablas() if getattr(w, 'e', None) is i), None); inv.append(('tbl', i, n[::-1], op[3])); s.p.celda = None
                if w: w.poner_xml(n[0], op[3])
            elif k == 'ins':
                x, y = s.b.get_iter_at_offset(i), s.b.get_iter_at_offset(i + n); inv.append(('del', i, s.copiar(x, y))); s.b.delete(x, y); pos = i
            elif k == 'del': f = s.pegar(i, n); inv.append(('ins', i, f - i, '')); pos = f
            else:
                x, y = s.b.get_iter_at_offset(i), s.b.get_iter_at_offset(i + n)
                (s.b.remove_tag if k == 'tag+' else s.b.apply_tag)(op[3], x, y); inv.append(('tag-' if k == 'tag+' else 'tag+', i, n, op[3]))
                if pos is None: pos = i + n
        a.append(inv); s.activo = True; s.sigue = None
        s.p._ult = None; s.p.sincronizar(); s.p.tocado(None)
        if auto: pos = revisor.deshecha(s.p, auto, a is s.deshechos)
        if pos is not None: s.b.place_cursor(s.b.get_iter_at_offset(pos)); s.p.v.scroll_mark_onscreen(s.b.get_insert()); s.p.v.grab_focus()
        return True


class Texto(Edicion, Pagina):
    ext, nombre, icono = '.docx', 'Documento', 'oficina-documento-symbolic'

    celda = None; _tecleo = False; _ortog = 0
    def __init__(s, ruta=None):
        Pagina.__init__(s); s.busca_op = {'mayus': False, 'palabra': False}; s._rev = 0
        s.doc = D.Documento(ruta); s.tags = {}
        s.hoja_px = s.doc.medidas(); s.solo = False; s.estrecho = None; s.panel_on = False; s._ortog = s._esq = 0; s.orto_on = True; s.orto = O.Corrector(O.del_equipo(), s.doc.idioma() or ''); s._fondo = AIRE
        s.b = Gtk.TextBuffer(enable_undo=False)
        s.v = Vista(buffer=s.b, wrap_mode=Gtk.WrapMode.WORD_CHAR, accepts_tab=True)
        s.v.ed = s; s.v.add_css_class('documento'); s.v.update_property([Gtk.AccessibleProperty.LABEL], ['Documento'])
        s.scroll = Gtk.ScrolledWindow(vexpand=True, hscrollbar_policy=Gtk.PolicyType.NEVER)
        s.cl = Adw.ClampScrollable(child=s.v, unit=Adw.LengthUnit.PX); s.scroll.set_child(s.cl); s.scroll.add_css_class('escritorio')
        s.membrete1, s.membrete = s._membrete(True), s._membrete(False); s.notas_txt = N.textos(s.doc); s.paginas = Paginas(s); s.al_paginar = None; s._indice_hasta = 0; s.encabezados()
        m = sistema.registrar_letras(s.doc.letras())
        if m: s.v.set_font_map(m)
        s.familias = {f.get_name().lower(): f.get_name() for f in s.v.get_pango_context().get_font_map().list_families()}
        s.rh, s.rv = Regla(s), Regla(s, True); s._hoja()
        s.h = Historial(s)
        s._cargar()
        s.b.connect('begin-user-action', lambda b: s.h.abrir()); s.b.connect('end-user-action', lambda b: s._fin())
        s.b.connect('changed', lambda b: s.paginas.pedir())
        g = Gtk.GestureClick(button=1, propagation_phase=Gtk.PropagationPhase.CAPTURE); g.connect('pressed', s._margen); s.v.add_controller(g)
        s.conectar(); s.h.activo = True; s.acciones(); f = Gtk.EventControllerFocus(); f.connect('notify::is-focus', lambda c, _: s._foco() if c.is_focus() else None); s.v.add_controller(f)
        s.lista_t = Gtk.ListBox(selection_mode=Gtk.SelectionMode.NONE); s.lista_t.add_css_class('esquema'); s.lista_t.connect('row-activated', lambda l, r: s.ir_a(r.linea))
        s.panel = caja(caja(boton('oficina-volver-symbolic', 'Ocultar el esquema', lambda: s.ver_panel(False))), Gtk.ScrolledWindow(child=s.lista_t, vexpand=True, hscrollbar_policy=Gtk.PolicyType.NEVER), vertical=True, width_request=232); s.panel.add_css_class('panel-esquema')
        s.abre_p = boton('oficina-esquema-symbolic', 'Mostrar el esquema', lambda: s.ver_panel(True)); s.abre_p.set_halign(Gtk.Align.START); s.abre_p.set_valign(Gtk.Align.START); s.abre_p.add_css_class('abre-esquema'); s.abre_p.add_css_class('circular')
        o = Gtk.Overlay(child=s.scroll, hexpand=True); o.add_overlay(s.abre_p); m = caja(s.rv, s.panel, o, esp=0, vexpand=True); m.add_css_class('escritorio'); s.con_barra(caja(s.rh, m, vertical=True, esp=0), tarjeta=lambda b: b)
        va = s.scroll.get_vadjustment(); va.connect('value-changed', lambda *_: (s.rv.queue_draw(), s.revisar())); va.connect('changed', lambda *_: (s.rv.queue_draw(), s.rh.queue_draw(), s.paginas.pedir())); s.ver_panel(False); s.revisar(); s._esquema(); s.paginas.pedir()
        al_cambiar_tema(s, s.repintar)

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
        s.celda = None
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
        s.celda = None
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
            for niv, t, n in l:
                x = Gtk.Label(label=t, xalign=0, margin_start=max(niv - 1, 0) * 14, ellipsize=Pango.EllipsizeMode.END, tooltip_text=t); f = Gtk.ListBoxRow(child=x, activatable=True); f.linea = n; f.add_css_class('nivel%d' % min(niv, 2)); s.lista_t.append(f)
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




    # ----- ortografía -----
    def revisar(s):
        """Subraya en rojo las palabras mal escritas de la parte visible, un momento después de escribir."""
        if not s._ortog: s._ortog = GLib.timeout_add(350, s._revisa)

    def _revisa(s):
        s._ortog = 0; r = s.v.get_visible_rect(); i = s.v.get_line_at_y(r.y)[0]; f = s.v.get_line_at_y(r.y + r.height)[0]; f.forward_line()
        s.orto.mirar(s.b.get_slice(i, f, True)); como = (s.orto_on, s._rev, s.orto.general)
        if s.orto_on: revisor.avisar_falta(s, s.orto, s.b.get_text(i, f, False))
        for w in s.tablas():
            if isinstance(w, Tabla) and len(w.celdas) < 200 and getattr(w, '_rev', None) != como: w._rev = como; [s.subrayar(c, *c.b.get_bounds()) for c in w.celdas]
        s.subrayar(s, i, f); return False

    def subrayar(s, ed, i, f):
        b = ed.b; t = b.get_tag_table().lookup('orto') or s.b.create_tag('orto', underline=Pango.Underline.ERROR, underline_rgba=rgba('E01B24')); t.set_priority(b.get_tag_table().get_size() - 1)
        if not s.orto_on or not s.orto.ds: b.remove_tag(t, *b.get_bounds()); return
        b.remove_tag(t, i, f); o = i.get_offset(); cur = b.get_iter_at_mark(b.get_insert()).get_offset() if ed.v.has_focus() else -1
        for linea in b.get_slice(i, f, True).split('\n'):
            for x, y, _ in s.orto.errores(linea):
                a, z = o + x, o + y
                if not (z == cur and ed._tecleo) and not s.tag_de(b.get_iter_at_offset(a), 'L'): b.apply_tag(t, b.get_iter_at_offset(a), b.get_iter_at_offset(z))
            o += len(linea) + 1
        ed._tecleo = False

    def ortografia(s):
        s.orto_on = not s.orto_on; s._rev += 1; s.revisar()
        falta = s.orto.falta(s.b.get_text(*s.b.get_bounds(), False)) if s.orto_on else None
        if falta: s.avisar(O.mensaje_falta(falta))




    # ----- copiar formato, comentarios, casillas y modo -----









    def modo(s, solo):
        s.solo = solo; s.v.set_editable(not solo); s.v.set_cursor_visible(not solo)
        for w in s.tablas(): w.set_can_target(not solo); w.set_can_focus(not solo)
        for n, w in s.barra_f.p.items():
            if n not in ('buscar', 'imprimir', 'zoom', 'modo', 'plegar'): w.set_sensitive(not solo)
        s.sincronizar()



    # ----- cargar y guardar -----
    def _cargar(s):
        for l in s.doc.lineas or [D.Linea()]: s.volcar(s, l)
        s.b.place_cursor(s.b.get_start_iter()); s._marcas = None

    def volcar(s, ed, l):
        """Pone un párrafo al final del editor, con sus etiquetas."""
        b = ed.b; a = b.get_char_count()
        for t, f, o, e in l.segs:
            i = b.get_char_count()
            if o: ed.poner_obj(b.get_end_iter(), o, False)
            else: b.insert(b.get_end_iter(), t)
            x, y = b.get_iter_at_offset(i), b.get_end_iter()
            for g in ([s.tag('K', o)] if o else []) + ([s.tag('L', e)] if e else []) + [s.tag('R', f)]: b.apply_tag(g, x, y)
        i = b.get_char_count(); b.insert(b.get_end_iter(), '\n'); x, y = b.get_iter_at_offset(a), b.get_end_iter()
        b.apply_tag(s.tag('R', l.segs[-1][1] if l.segs else ''), b.get_iter_at_offset(i), y); b.apply_tag(s.tag('P', l.ppr), x, y)
        if l.origen is not None: b.apply_tag(s.tag('O', l.origen), x, y)

    def guardar(s, ruta): guardar_atomico(ruta, lambda f: s.doc.escribir(s.lineas(), f))

    def pasos_pdf(s, ruta):
        """El PDF por partes, desde el documento y no desde la vista: no importan el zoom, la ventana ni el tema."""
        import pdf_texto
        return pdf_texto.pasos(s.doc, s.lineas(), ruta, s.v.get_pango_context().get_font_map())

    def a_pdf(s, ruta):
        for _ in s.pasos_pdf(ruta):
            pass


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
        s.h.cerrar(); s.sincronizar(); s.automatico()














    def ver_regla(s): v = not s.rh.get_visible(); s.rh.set_visible(v); s.rv.set_visible(v)








    # ----- objetos -----



    def insertar_tabla(s, f=3, c=3):
        if s.celda: return s.avisar('No se puede poner una tabla dentro de otra')
        o = s.doc.tabla(f, c); s.insertar(o, True); w = next((w for w in s.tablas() if getattr(w, 'e', None) is o.elems[0]), None)
        if w and w.celdas: GLib.idle_add(lambda: w.celdas and w.celdas[0].grab_focus() and False)

    def _foco(s):
        if s.celda: s.celda.t.elegir([]); s.celda = None
        s.sincronizar()

    def donde(s, e):
        """Posición en el texto de la tabla con ese elemento."""
        for t in list(s.tags.values()):
            if t.clase == 'K' and t.obj.elems and t.obj.elems[0] is e:
                i = s.b.get_start_iter()
                if i.has_tag(t) or i.forward_to_tag_toggle(t): return i.get_offset()
        return None

    def salir_de_tabla(s, t, d):
        o = s.donde(t.e)
        if o is None: return
        i = s.b.get_iter_at_offset(o)
        if not (i.forward_line() and not i.is_end() if d > 0 else i.backward_line()): return
        if d < 0 and not i.ends_line(): i.forward_to_line_end()
        s.b.place_cursor(i); s.v.grab_focus(); s.v.scroll_mark_onscreen(s.b.get_insert())

    def quitar_tabla(s, t):
        o = s.donde(t.e); s.celda = None
        if o is not None: s.accion(lambda: (s.b.delete(s.b.get_iter_at_offset(o), s.b.get_iter_at_offset(o + 1)), s.b.place_cursor(s.b.get_iter_at_offset(o))))

    def con_tabla(s, f):
        """f(tabla, celda) si el cursor está en una tabla."""
        c = s.celda
        if c and not s.solo and c.get_root(): f(c.t, c.tc)
        else: s.avisar('Pon el cursor en una celda')

    def mover_parrafo(s, d):
        """Sube (-1) o baja (1) los párrafos elegidos."""
        if s.celda: return
        a, z = s._sel(); i, f = s.b.get_iter_at_offset(a), s.b.get_iter_at_offset(z); i.set_line_offset(0)
        if f.starts_line() and z > a: f.backward_char()
        f.forward_line(); v = i.copy() if d < 0 else f.copy()
        if not (v.backward_line() if d < 0 else not v.is_end()): return
        w = v.copy(); w.forward_line(); x, y, n = v.get_offset(), w.get_offset(), w.get_offset() - v.get_offset(); ini, fin = i.get_offset(), f.get_offset(); largo = s.b.get_iter_at_offset(z).get_offset() - a
        def g():
            tr = s.h.copiar(s.b.get_iter_at_offset(x), s.b.get_iter_at_offset(y)); s.b.delete(s.b.get_iter_at_offset(x), s.b.get_iter_at_offset(y)); s.h.pegar(fin - n if d < 0 else ini, tr)
            q = a - n if d < 0 else a + n; s.b.select_range(s.b.get_iter_at_offset(q + largo), s.b.get_iter_at_offset(q)); s._enter = False
        s.accion(g)

    def poner_hoja(s, w, h, margenes, color):
        s.doc.poner_hoja(w, h, margenes); s.doc.pintar_pagina(color); s.hoja_px = s.doc.medidas(); s.celda = None; s.encabezados(); s.membrete1, s.membrete = s._membrete(True), s._membrete(False); s._hoja()
        for t in s.tablas(): t.armar()
        s.repintar(); s.modificado = True
        if s.rh.ancho: s.estrecho = None; s.acomodar(s.rh.ancho)

    def dialogo_enlace(s): V.enlace(s, s.celda or s)

    # ----- acciones y menús -----
    def acciones(s):
        g = Gio.SimpleActionGroup(); s.insert_action_group('doc', g); s.ac = {}; ed = lambda: s.celda or s; T = s.con_tabla
        def pon(n, f, tipo=None, libre=False):
            x = Gio.SimpleAction.new(n, GLib.VariantType('s') if tipo else None); x.connect('activate', lambda _, v: f(v.get_string()) if tipo else f()) if libre else x.connect('activate', lambda _, v: None if s.solo else f(v.get_string()) if tipo else f()); g.add_action(x); s.ac[n] = x
        luego = lambda f: lambda: GLib.timeout_add(150, lambda: f() and False) and None
        for n, f in {'imagen': lambda: s.pedir_imagen(), 'enlace': s.dialogo_enlace, 'quitar-enlace': lambda: ed().quitar_enlace(), 'linea': lambda: ed().linea_horizontal(), 'salto': s.insertar_salto, 'simbolos': lambda: V.simbolos(s), 'emoji': luego(lambda: ed().v.emit('insert-emoji')), 'fecha': s.fecha, 'nota-pie': luego(lambda: s.nota_pie()), 'comentar': luego(lambda: s.comentar()), 'indice': s.tabla_contenido,
                     'encabezado': luego(lambda: E.dialogo(s)), 'tachado': lambda: s.alternar('strike'), 'super': lambda: s.vertical('superscript'), 'sub': lambda: s.vertical('subscript'), 'parrafo': lambda: V.parrafo(s, ed()), 'reiniciar': lambda: ed().estilo_lista(None, True), 'estilo-igual': lambda: ed().estilo_igual(), 'limpiar': s.limpiar_formato, 'pegar-simple': lambda: ed().pegar_simple(), 'subir': lambda: s.mover_parrafo(-1), 'bajar': lambda: s.mover_parrafo(1),
                     'hoja': lambda: V.hoja(s), 'im-recortar': lambda: ed().recortar_imagen(), 'im-tam': lambda: V.tam_imagen(s, ed()), 'im-cambiar': lambda: s.get_root().pedir_imagen(ed().reemplazar_imagen, 'Cambiar imagen'), 'im-alt': lambda: V.descripcion(s, ed()), 'im-original': lambda: ed().original_imagen(),
                     'tb-arriba': lambda: T(lambda t, c: t.agregar_fila(c, True)), 'tb-abajo': lambda: T(lambda t, c: t.agregar_fila(c)), 'tb-izq': lambda: T(lambda t, c: t.agregar_col(c, True)), 'tb-der': lambda: T(lambda t, c: t.agregar_col(c)), 'tb-xfila': lambda: T(lambda t, c: t.quitar_fila(c)), 'tb-xcol': lambda: T(lambda t, c: t.quitar_col(c)), 'tb-quitar': lambda: T(lambda t, c: t.quitar()),
                     'tb-unir': lambda: T(lambda t, c: t.combinar()), 'tb-separar': lambda: T(lambda t, c: t.separar(c)), 'tb-igualar': lambda: T(lambda t, c: t.igualar()), 'tb-az': lambda: T(lambda t, c: t.ordenar(c)), 'tb-za': lambda: T(lambda t, c: t.ordenar(c, True)), 'tb-titulo': lambda: T(lambda t, c: (t.titulo(not t.titulo()), s.avisar('La primera fila se repetirá en cada hoja' if t.titulo() else 'La primera fila ya no se repite')))}.items(): pon(n, (lambda f=f: s.avisar('Eso no se puede dentro de una tabla') if s.celda else f()) if n in ('salto', 'nota-pie', 'indice', 'subir', 'bajar') else f)
        for n, f in {'im-guardar': lambda: ed().guardar_imagen(), 'reemplazar': lambda: s.get_root().abrir_busqueda(True), 'contar': lambda: V.contar(s), 'orto': s.ortografia, 'revisar-ortografia': lambda: revisor.abrir(s), 'regla': s.ver_regla, 'esquema': lambda: s.ver_panel(not s.panel.get_visible())}.items(): pon(n, f, libre=True)
        for n, f in {'alinear': s.alinear, 'lista': s.lista, 'lista-como': lambda v: ed().estilo_lista(v), 'mayus': lambda v: ed().mayus(v), 'im-girar': lambda v: ed().girar_imagen(v), 'tb-vertical': lambda v: T(lambda t, c: t.vertical(c, v)), 'columnas': lambda v: s.columnas(int(v))}.items(): pon(n, f, True)
        revisor.acciones(s, g)
        pon('exportar', lambda v: s.get_root().exportar(v), True, True)

    @staticmethod
    def _menu(*secciones):
        m = Gio.Menu()
        for l in secciones:
            q = Gio.Menu()
            for t, a in l: q.append_submenu(t, a) if isinstance(a, Gio.Menu) else q.append(t, a if a.startswith('win.') else 'doc.' + a)
            m.append_section(None, q)
        return m

    def menu_tabla(s):
        M = s._menu; return M([('Filas y columnas', M([('Fila arriba', 'tb-arriba'), ('Fila abajo', 'tb-abajo')], [('Columna a la izquierda', 'tb-izq'), ('Columna a la derecha', 'tb-der')])), ('Eliminar', M([('Fila', 'tb-xfila'), ('Columna', 'tb-xcol'), ('Tabla', 'tb-quitar')]))],
            [('Combinar celdas', 'tb-unir'), ('Separar celdas', 'tb-separar')], [('Texto en la celda', M([('Arriba', "tb-vertical('top')"), ('Al centro', "tb-vertical('center')"), ('Abajo', "tb-vertical('bottom')")])), ('Ordenar por esta columna', M([('De la A a la Z', 'tb-az'), ('De la Z a la A', 'tb-za')])), ('Columnas del mismo ancho', 'tb-igualar'), ('Repetir la primera fila en cada hoja', 'tb-titulo')])

    def menu_mas(s):
        M = s._menu; return M(
            [('Insertar', M([('Imagen…', 'imagen'), ('Enlace…', 'enlace'), ('Comentario…', 'comentar'), ('Nota al pie…', 'nota-pie')], [('Línea horizontal', 'linea'), ('Salto de página', 'salto'), ('Tabla de contenido', 'indice'), ('Encabezado y pie…', 'encabezado')], [('Símbolos…', 'simbolos'), ('Emoji', 'emoji'), ('Fecha de hoy', 'fecha')])),
             ('Formato', M([('Texto', M([('Tachado', 'tachado'), ('Superíndice', 'super'), ('Subíndice', 'sub')], [('MAYÚSCULAS', "mayus('may')"), ('minúsculas', "mayus('min')"), ('Cada Palabra', "mayus('tit')")])), ('Párrafo…', 'parrafo'), ('Estilo de lista', M([(t, "lista-como('%s')" % v) for t, v in LISTAS], [('Empezar la numeración aquí', 'reiniciar')]))], [('Subir párrafo', 'subir'), ('Bajar párrafo', 'bajar')], [('Actualizar el estilo con este formato', 'estilo-igual'), ('Pegar sin formato', 'pegar-simple'), ('Quitar formato', 'limpiar')])),
             ('Tabla', s.menu_tabla()), ('Página', M([('Configurar página…', 'hoja'), ('Columnas', M([('Una', "columnas('1')"), ('Dos', "columnas('2')"), ('Tres', "columnas('3')")]))]))],
            [('Buscar y reemplazar…', 'win.reemplazar'), ('Revisar ortografía…', 'revisar-ortografia'), ('Contar palabras', 'contar')],
            [('Formato automático al escribir', 'auto'), *((revisor.AJUSTES[n][0], 'auto-' + n) for n in revisor.AJUSTES)], [('Regla', 'regla'), ('Esquema', 'esquema')],
            [('Exportar como', M([(t, "exportar('%s')" % e) for t, e in (('OpenDocument (.odt)', 'odt'), ('Texto enriquecido (.rtf)', 'rtf'), ('Texto simple (.txt)', 'txt'), ('Página web (.html)', 'html'), ('Libro electrónico (.epub)', 'epub'))]))])

    def alternar_auto(s): s.auto_on = not s.auto_on; s.avisar('Formato automático ' + ('activado' if s.auto_on else 'desactivado'))

    def fecha(s):
        t = time.localtime(); s.escribir('%d de %s de %d' % (t.tm_mday, 'enero febrero marzo abril mayo junio julio agosto septiembre octubre noviembre diciembre'.split()[t.tm_mon - 1], t.tm_year))

    # ----- interfaz común -----
    def deshacer(s): return not s.solo and s.h.mover(s.h.hechos, s.h.deshechos)
    def rehacer(s): return not s.solo and s.h.mover(s.h.deshechos, s.h.hechos)
    def enfocar(s): s.v.grab_focus()
    def repintar_acento(s): s.rh.queue_draw()

    def tecla(s, a):
        if a in ('b', 'i', 'u', 'strike'): s.alternar(a)
        elif a in ('mas', 'menos'): s.tam(1 if a == 'mas' else -1)
        elif a.startswith('estilo'): s.estilo('heading ' + a[6:] if a != 'estilo0' else None)
        else: return False
        return True

    def editores(s):
        """El cuerpo y las celdas, con su lugar en el texto."""
        yield (), s
        for w in s.tablas():
            if isinstance(w, Tabla):
                o = s.donde(w.e)
                if o is not None:
                    for k, c in enumerate(w.celdas): yield (o, k), c

    def hallazgos(s, t):
        o = s.busca_op; e = re.escape(t); e = r'(?<!\w)%s(?!\w)' % e if o['palabra'] else e; e = re.compile(e, 0 if o['mayus'] else re.I)
        return sorted(((*k, m.start()), n, ed, m.start(), m.end()) for n, (k, ed) in enumerate(s.editores()) for m in e.finditer(ed.b.get_slice(*ed.b.get_bounds(), True)))

    def _clave(s):
        ed = s.celda or s; a, z = ed._sel(); k = next((k for k, e in s.editores() if e is ed), ()); return (*k, a), (*k, z)

    def limpiar_busqueda(s):
        t = s.b.get_tag_table().lookup('hallado')
        if t: [e.b.remove_tag(t, *e.b.get_bounds()) for _, e in s.editores()]

    def buscar(s, t, d=1):
        s.limpiar_busqueda(); s.cuantos = (0, 0)
        if not t: return None
        l = s.hallazgos(t)
        if not l: return False
        g = s.b.get_tag_table().lookup('hallado') or s.b.create_tag('hallado', background_rgba=rgba('F9F06B'), foreground_rgba=rgba('241F31')); g.set_priority(s.b.get_tag_table().get_size() - 1)
        for _, _, ed, a, z in l[:2000]: ed.b.apply_tag(g, ed.b.get_iter_at_offset(a), ed.b.get_iter_at_offset(z))
        a, z = s._clave(); n = next((i for i, x in enumerate(l) if x[0] >= (a if d == 0 else z)), 0) if d >= 0 else next((i for i in reversed(range(len(l))) if l[i][0] < a), len(l) - 1); _, _, ed, i, f = l[n]; s.cuantos = (n + 1, len(l))
        s.celda = ed if ed is not s else None; ed.b.select_range(ed.b.get_iter_at_offset(i), ed.b.get_iter_at_offset(f))
        if ed is s: s.v.scroll_to_mark(s.b.get_insert(), .15, False, 0, 0)
        else: s.v.scroll_to_iter(s.b.get_iter_at_offset(s.donde(ed.t.e)), .15, False, 0, 0); s._a_la_vista(ed)
        return True

    def _a_la_vista(s, w):
        def f():
            ok, r = w.compute_bounds(s.scroll); va = s.scroll.get_vadjustment()
            if ok and not 0 <= r.get_y() <= s.scroll.get_height() - 40: va.set_value(va.get_value() + r.get_y() - 80)
            return False
        GLib.timeout_add(80, f)

    @staticmethod
    def _cambia(ed, a, z, t):
        x = ed.b.get_iter_at_offset(a); tags = [g for g in x.get_tags() if getattr(g, 'clase', '') in ('R', 'L')]; ed.b.delete(x, ed.b.get_iter_at_offset(z)); ed.b.insert(ed.b.get_iter_at_offset(a), t)
        for g in tags: ed.poner(g, a, a + len(t))

    def reemplazar(s, t, nuevo, todo=False):
        """Cambia el hallazgo elegido y pasa al siguiente, o todos. Devuelve cuántos cambió."""
        if not t or s.solo: return 0
        l = s.hallazgos(t); w = s.get_root().get_focus() if s.get_root() else None; s.limpiar_busqueda()
        if not todo:
            ed = s.celda or s; a, z = ed._sel(); l = [x for x in l if x[2] is ed and (x[3], x[4]) == (a, z)]
        for ed in {id(x[2]): x[2] for x in l}.values():
            def f(ed=ed):
                for _, _, e, a, z in reversed(l):
                    if e is ed: s._cambia(e, a, z, nuevo)
                if not todo: ed.b.place_cursor(ed.b.get_iter_at_offset(l[0][3] + len(nuevo)))
            ed._ult = None; auto, s.auto_on = s.auto_on, False; ed.accion(f); s.auto_on = auto
        if w: w.grab_focus()
        if not todo: s.buscar(t)
        return len(l)

    def todo_texto(s): return '\n'.join(e.b.get_text(*e.b.get_bounds(), False) for _, e in s.editores())

    def herramientas(s, b):
        ed = lambda: s.celda or s; e = lambda: ed()._actual()[1]; B = b.boton; T = s.con_tabla; hl = lambda c: s.resaltar(c)
        B('buscar', 'oficina-buscar-symbolic', 'Buscar (Ctrl+F)', lambda: s.activate_action('win.buscar', None)); B('des', 'oficina-deshacer-symbolic', 'Deshacer (Ctrl+Z)', s.deshacer); B('reh', 'oficina-rehacer-symbolic', 'Rehacer (Ctrl+Shift+Z)', s.rehacer); B('imprimir', 'oficina-imprimir-symbolic', 'Imprimir (Ctrl+P)', lambda: s.activate_action('win.imprimir', None))
        B('orto', 'oficina-ortografia-symbolic', 'Subrayar errores de ortografía', s.ortografia, True); B('brocha', 'oficina-brocha-symbolic', 'Copiar formato', lambda: ed().tomar_formato(), True); b.menu('zoom', 'Zoom', lambda c: menu_zoom(s, c), ancho=5); b.separar()
        b.menu('estilo', 'Estilo', lambda c: opciones([('<span %s>%s</span>' % (VISTA_ESTILO.get(k, 'size="small" weight="bold"'), t), k) for t, k in ESTILOS], s._estilo_actual(), s.estilo, c, 420), ancho=9); b.separar()
        b.menu('letra', 'Letra', lambda c: menu_letra(s.familias, e().get('fuente'), s.letra, c), ancho=8); b.separar()
        B('menos', 'oficina-menos-symbolic', 'Letra más chica (Ctrl+[)', lambda: s.tam(-1)); b.menu('tam', 'Tamaño', s._menu_tam, ancho=2).set_always_show_arrow(False); b.p['tam'].add_css_class('numero'); B('mast', 'oficina-mas-symbolic', 'Letra más grande (Ctrl+])', lambda: s.tam(1)); b.separar()
        for n, i, t in (('b', 'bold', 'Negrita (Ctrl+B)'), ('i', 'italic', 'Cursiva (Ctrl+I)'), ('u', 'underline', 'Subrayado (Ctrl+U)'), ('strike', 'strikethrough', 'Tachado (Alt+Shift+5)')): B(n, 'oficina-%s-symbolic' % i, t, lambda n=n: s.alternar(n), True)
        B('super', 'oficina-superindice-symbolic', 'Superíndice (Ctrl+.)', lambda: s.vertical('superscript'), True); B('sub', 'oficina-subindice-symbolic', 'Subíndice (%s)' % sistema.TEXTO_SUBINDICE, lambda: s.vertical('subscript'), True)
        b.tinte('color', 'Color del texto', lambda c: paleta_grande(lambda x: (c(), s.color(x)), 'Automático', s), 'oficina-letra-symbolic'); b.tinte('marca', 'Resaltar', lambda c: paleta_grande(lambda x: (c(), hl(x)), 'Sin resaltar', s), 'oficina-resaltador-symbolic'); b.separar()
        B('enlace', 'oficina-enlace-symbolic', 'Enlace (Ctrl+K)', s.dialogo_enlace); B('nota', 'oficina-comentario-symbolic', 'Comentario (Ctrl+Alt+M)', lambda: ed().comentar()); B('notapie', 'oficina-notapie-symbolic', 'Nota al pie (Ctrl+Alt+F)', lambda: s.nota_pie()); B('imagen', 'oficina-imagen-symbolic', 'Insertar imagen', lambda: s.pedir_imagen())
        def cuadro(c): q = Cuadricula(lambda f, k: (c(), s.insertar_tabla(f, k))); return caja(q, q.letrero, vertical=True)
        b.menu('tabla', 'Insertar tabla', cuadro, 'oficina-tabla-symbolic').set_always_show_arrow(False); B('salto', 'oficina-salto-symbolic', 'Salto de página (Ctrl+Intro)', s.insertar_salto)
        B('indice', 'oficina-indice-symbolic', 'Insertar o poner al día la tabla de contenido', s.tabla_contenido)
        b.menu('columnas', 'Columnas', lambda c: opciones([('Una columna', 1), ('Dos columnas', 2), ('Tres columnas', 3)], s.doc.columnas(), s.columnas, c), 'oficina-columnas-symbolic').set_always_show_arrow(False)
        b.menu('pie', 'Número de página, encabezado y pie', lambda c: opciones([('Número de página abajo al centro', 'center'), ('Número de página abajo a la derecha', 'right'), ('Encabezado y pie de página…', 'editar')], None, lambda k: s.pie_numero(k) if k != 'editar' else GLib.timeout_add(150, lambda: E.dialogo(s) and False), c), 'oficina-numeropagina-symbolic').set_always_show_arrow(False); b.separar()
        # solo con una imagen elegida
        med = lambda c: opciones([('%d %% del ancho' % p, p) for p in (25, 50, 75, 100)] + [('Tamaño original', 0), ('Otro tamaño…', -1)], None, lambda p: s.ac['im-tam'].activate(None) if p < 0 else ed().original_imagen() if not p else ed().tam_imagen(w=ed().ancho_util() * p / 100), c)
        B('im-recortar', 'oficina-recortar-symbolic', 'Recortar', lambda: ed().recortar_imagen()); b.menu('im-tam', 'Tamaño de la imagen', med, 'oficina-tamimagen-symbolic')
        b.menu('im-girar', 'Girar', lambda c: opciones([('A la derecha', 'der'), ('A la izquierda', 'izq'), ('Voltear horizontalmente', 'h'), ('Voltear verticalmente', 'v')], None, lambda k: ed().girar_imagen(k), c), 'oficina-rotar-symbolic')
        b.tinte('im-borde', 'Borde de la imagen', lambda c: paleta_grande(lambda x: (c(), ed().bordear_imagen(x)), 'Sin borde', s), 'oficina-borde-symbolic'); B('im-cambiar', 'oficina-cambiarimagen-symbolic', 'Cambiar por otra imagen', lambda: s.ac['im-cambiar'].activate(None)); B('im-quitar', 'oficina-quitar-symbolic', 'Quitar la imagen', lambda: ed().quitar_imagen())
        # solo dentro de una tabla
        F = lambda n: lambda: s.ac[n].activate(None)
        b.menu('tb-filas', 'Filas y columnas', lambda c: opciones([('Fila arriba', F('tb-arriba')), ('Fila abajo', F('tb-abajo')), ('Columna a la izquierda', F('tb-izq')), ('Columna a la derecha', F('tb-der')), ('Quitar fila', F('tb-xfila')), ('Quitar columna', F('tb-xcol')), ('Quitar tabla', F('tb-quitar'))], None, lambda f: f(), c), 'oficina-celdas-symbolic')
        B('tb-unir', 'oficina-unir-symbolic', 'Combinar o separar celdas', lambda: T(lambda t, c: t.combinar() if len(t.rango) > 1 else t.separar(c))); b.tinte('tb-fondo', 'Color de la celda', lambda c: paleta_grande(lambda x: (c(), T(lambda t, k: t.colorear(k, x))), 'Sin color', s), 'oficina-relleno-symbolic')
        b.tinte('tb-borde', 'Bordes de la tabla', lambda c: paleta_grande(lambda x: (c(), T(lambda t, k: t.rayar(x, .75))), 'Sin bordes', s), 'oficina-bordes-symbolic'); b.menu('tb-vertical', 'Texto en la celda', lambda c: opciones([('Arriba', 'top'), ('Al centro', 'center'), ('Abajo', 'bottom')], s.celda.alto if s.celda else None, lambda v: T(lambda t, k: t.vertical(k, v)), c), 'oficina-medio-symbolic').set_always_show_arrow(False); b.separar()
        b.menu('alinear', 'Alineación', lambda c: fila(*[boton('oficina-%s-symbolic' % i, t, lambda k=k: (c(), s.alinear(k))) for k, i, t in (('left', 'left', 'Izquierda (Ctrl+Shift+L)'), ('center', 'center', 'Centro (Ctrl+Shift+E)'), ('right', 'right', 'Derecha (Ctrl+Shift+R)'), ('both', 'fill', 'Justificado (Ctrl+Shift+J)'))]), 'oficina-left-symbolic')
        b.menu('interlinea', 'Interlineado', lambda c: opciones([('Sencillo', 1.0), ('1.15', 1.15), ('1.5', 1.5), ('Doble', 2.0), ('Espacio antes del párrafo', ('before',)), ('Espacio después del párrafo', ('after',)), ('Más opciones…', 'mas')], round(e().get('line', 240) / 240, 2) if e().get('lineRule', 'auto') == 'auto' else None, lambda v: V.parrafo(s, ed()) if v == 'mas' else s.interlineado(v), c), 'oficina-interlineado-symbolic').set_always_show_arrow(False)
        b.tinte('fondo', 'Fondo del párrafo', lambda c: paleta_grande(lambda x: (c(), s.sombrear(x)), 'Sin fondo', s), 'oficina-relleno-symbolic')
        for n, i, t, k in (('casillas', 'casillas', 'Lista de tareas', 'casilla'), ('puntos', 'lista', 'Lista con puntos', 'bullet'), ('numeros', 'numeros', 'Lista numerada', 'decimal')): B(n, 'oficina-%s-symbolic' % i, t, lambda k=k: s.lista(k), True)
        B('msan', 'oficina-menossangria-symbolic', 'Reducir sangría', lambda: s.mover_sangria(-1)); B('psan', 'oficina-massangria-symbolic', 'Aumentar sangría', lambda: s.mover_sangria(1)); B('limpiar', 'oficina-sinformato-symbolic', 'Quitar formato (Ctrl+\\)', s.limpiar_formato)
        m = Gtk.MenuButton(icon_name='oficina-puntos-symbolic', tooltip_text='Más', menu_model=s.menu_mas(), focus_on_click=False, css_classes=['flat']); m.update_property([Gtk.AccessibleProperty.LABEL], ['Más']); b.p['mas'] = m; b.c.append(m)
        b.c.append(Gtk.Box(hexpand=True)); B('regla', 'oficina-regla-symbolic', 'Mostrar u ocultar la regla', s.ver_regla, True); B('esquema', 'oficina-esquema-symbolic', 'Mostrar u ocultar el esquema', lambda: s.ver_panel(not s.panel.get_visible()), True); b.menu('modo', 'Modo', lambda c: opciones([('Editar', False), ('Solo ver', True)], s.solo, s.modo, c), 'oficina-editar-symbolic'); B('plegar', 'oficina-plegar-symbolic', 'Ocultar la barra (F10)', lambda: s.activate_action('win.formato', None))
        b.adaptar('esquema', 'regla', 'columnas', 'indice', 'notapie', 'pie', 'salto', 'sub', 'super', 'strike', 'fondo', 'limpiar', 'modo', 'msan', 'psan', 'buscar', 'imprimir', 'nota', 'interlinea', 'brocha', 'orto', 'numeros', 'casillas', 'letra', 'tb-vertical', 'enlace', 'menos', 'mast', 'marca', 'zoom', 'imagen', 'tabla', 'puntos', 'alinear', 'u', 'estilo', 'color')

    def _menu_tam(s, c):
        """Tamaños de siempre y una casilla para escribir otro."""
        ed = s.celda or s; v = ed._actual()[1].get('sz'); e = Gtk.Entry(text='%g' % (v or 11), width_chars=4, max_width_chars=4, input_purpose=Gtk.InputPurpose.NUMBER)
        def listo(*_):
            try: n = min(max(round(float(e.get_text().replace(',', '.')) * 2) / 2, 1), 400)
            except ValueError: return
            c(); s.tam(fijo=n)
        e.connect('activate', listo); return caja(e, menu_tam(v, lambda t: s.tam(fijo=t), c), vertical=True)

    def _estilo_actual(s):
        ed = s.celda or s; P = s.tag_de(ed.b.get_iter_at_offset(ed._sel()[0]), 'P'); n = s.doc.estilos.nombre(P.clave) if P else 'normal'; return n if n in dict((k, t) for t, k in ESTILOS) else None

    def estado(s, b):
        if s.celda and not s.celda.get_root(): s.celda = None
        ed = s.celda or s; e = ed._actual()[1]; n = s._estilo_actual(); P = s.tag_de(ed.b.get_iter_at_offset(ed._sel()[0]), 'P'); im = ed.imagen()
        ims, tbs = [{k for k in b.p if k.startswith(x)} for x in ('im-', 'tb-')]
        b.contexto(set(b.p) - ims - {'des', 'reh', 'zoom', 'alinear', 'enlace', 'nota', 'mas', 'plegar', 'im-borde'} if im else ims | {'columnas', 'indice', 'pie', 'salto', 'tabla', 'notapie', 'regla', 'esquema', 'fondo'} if s.celda else ims | tbs)
        if im: x = im[2].borde; b.p['im-borde'].raya.poner(x[0] if x else ('5E5C64' if oscuro() else 'DEDDDA'))
        if s.celda: x = s.celda.tc.find(D.qn('w:tcPr') + '/' + D.qn('w:shd')); x = D.val(x, 'w:fill') if x is not None else None; b.p['tb-fondo'].raya.poner(x if x and x != 'auto' else '5E5C64' if oscuro() else 'DEDDDA')
        b.texto('zoom', '%d%%' % round(s.escala * 100)); b.texto('estilo', dict((k, t) for t, k in ESTILOS).get(n, 'Texto')); b.texto('letra', e.get('fuente') or 'Letra'); b.texto('tam', '%g' % e.get('sz', 11))
        for k in ('b', 'i', 'u', 'strike'): b.marcar(k, e.get(k))
        b.marcar('super', e.get('vert') == 'superscript'); b.marcar('sub', e.get('vert') == 'subscript'); b.marcar('regla', s.rh.get_visible()); b.marcar('esquema', s.panel.get_visible())
        b.p['fondo'].raya.poner((P.efectivo.get('sombra') if P else None) or ('5E5C64' if oscuro() else 'DEDDDA'))
        b.p['alinear'].set_icon_name('oficina-%s-symbolic' % {'center': 'center', 'right': 'right', 'end': 'right', 'both': 'fill'}.get(e.get('jc'), 'left')); t = s._tipo_lista(P.efectivo) if P else None
        for k, v in (('casillas', ('casilla', 'hecha')), ('puntos', ('bullet',)), ('numeros', ('decimal',))): b.marcar(k, t in v)
        revisor.poner_estados(s); b.marcar('orto', s.orto_on); b.marcar('brocha', s.brocha); b.p['color'].raya.poner(e.get('color')); b.p['marca'].raya.poner(RESALTE.get(e.get('hl')) or e.get('fondo') or ('5E5C64' if oscuro() else 'DEDDDA')); b.p['modo'].set_icon_name('oficina-%s-symbolic' % ('ver' if s.solo else 'editar'))
        b.p['des'].set_sensitive(bool(s.h.hechos) and not s.solo); b.p['reh'].set_sensitive(bool(s.h.deshechos) and not s.solo); s._pie(); s._aqui(); s.rh.queue_draw(); s.rv.queue_draw()


def _repartir(n, formato):
    """Versión de la página: lo hace la celda activa (o todas las elegidas) o, si no hay, el cuerpo."""
    f = getattr(Edicion, n)
    def g(s, *a, **k):
        c = s.celda
        if not c or not c.get_root(): return f(s, *a, **k)
        if not formato or len(c.t.rango) < 2: return f(c, *a, **k)
        if n == 'alternar': c.t.rango[0].b.select_range(*c.t.rango[0].b.get_bounds()); k['x'] = c.t.rango[0]._actual()[1].get(a[0], False)
        with c.t.grupo():
            for w in list(c.t.rango):
                if w.b.get_char_count() > 1 or n not in ('alternar',): w.b.select_range(w.b.get_start_iter(), w.b.get_end_iter()); f(w, *a, **k); w.b.place_cursor(w.b.get_start_iter())
    return g


for _n in ('alternar', 'tam', 'letra', 'color', 'resaltar', 'limpiar_formato', 'alinear', 'sombrear', 'vertical', 'estilo', 'lista', 'mover_sangria', 'interlineado', 'parrafo'): setattr(Texto, _n, _repartir(_n, True))
for _n in ('insertar_imagen', 'enlace', 'escribir', 'comentar'): setattr(Texto, _n, _repartir(_n, False))
