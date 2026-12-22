"""Ortografía en pantalla: autocorrección del documento, revisión guiada (documento, hoja y presentación) y subrayado en los cuadros de texto."""
import copy
from collections import namedtuple
from comun import *
from gi.repository import Gio
import correccion as K
import ortografia as O

AJUSTES = {'corregir': ('Corregir errores al escribir', 'autocorregir'), 'oracion': ('Mayúscula al empezar oración', 'mayuscula_oracion')}
_vistos = {}         # ajustes ya leídos: valen para todos los archivos abiertos


# ----- ajustes -----
def _app():
    a = Gio.Application.get_default()
    return a if hasattr(a, 'ajustes') else None


def activo(n):
    if n not in _vistos: _vistos[n] = bool(_app().ajustes().get(AJUSTES[n][1], True)) if _app() else True
    return _vistos[n]


def poner_ajuste(n, v):
    _vistos[n] = v
    if _app(): _app().ajustes(**{AJUSTES[n][1]: v})


def acciones(pag, grupo):
    """Los interruptores del menú ⋮, con su palomita."""
    pag.ac_orto = {}
    def alternar(a, _, n):
        poner_ajuste(n, not activo(n))
        a.set_state(GLib.Variant('b', activo(n)))
        pag.avisar(AJUSTES[n][0] + (': activado' if activo(n) else ': desactivado'))
    formato = Gio.SimpleAction.new_stateful('auto', None, GLib.Variant('b', pag.auto_on))      # el de siempre, ahora también con palomita
    formato.connect('activate', lambda a, _: (pag.alternar_auto(), a.set_state(GLib.Variant('b', pag.auto_on))))
    grupo.add_action(formato)
    pag.ac['auto'] = formato
    for n in AJUSTES:
        a = Gio.SimpleAction.new_stateful('auto-' + n, None, GLib.Variant('b', activo(n)))
        a.connect('activate', alternar, n)
        grupo.add_action(a)
        pag.ac_orto[n] = a


def poner_estados(pag):
    """Otro documento pudo cambiar los interruptores."""
    for n, a in pag.ac_orto.items():
        if a.get_state().get_boolean() != activo(n): a.set_state(GLib.Variant('b', activo(n)))


# ----- diccionario que falta -----
def avisar_falta(pag, orto, texto):
    """Dice una sola vez (se recuerda) cómo instalar el diccionario del idioma del texto."""
    if not pag.get_root() or len(texto.split()) < 3: return
    i = orto.falta(texto)
    if not i or not _app(): return
    dichos = _app().ajustes().get('sin_diccionario')
    dichos = dichos if isinstance(dichos, list) else []
    if i in dichos or i in _vistos.setdefault('dichos', set()): return
    _vistos['dichos'].add(i)
    _app().ajustes(sin_diccionario=dichos + [i])
    pag.avisar(O.mensaje_falta(i))


# ----- autocorrección del documento -----
def _monoespaciada(ed, i):
    e = {**getattr(ed.tag_de(i, 'P'), 'efectivo', {}), **getattr(ed.tag_de(i, 'R'), 'efectivo', {})}
    return any(x in (e.get('fuente') or '').lower() for x in ('mono', 'courier', 'consolas', 'code', 'menlo', 'terminal'))


def cambiar_texto(ed, a, z, nuevo):
    """Cambia un trozo de un editor de documento tocando solo las letras distintas. Va dentro de una acción de usuario."""
    b = ed.b
    x, y, t = K.minimo(b.get_slice(b.get_iter_at_offset(a), b.get_iter_at_offset(z), True), nuevo)
    muestra = b.get_iter_at_offset(a + x if x < y or not x else a + x - 1)      # la letra que se cambia o, al agregar, la de antes
    tags = [g for g in muestra.get_tags() if getattr(g, 'clase', '') in ('R', 'L')]
    if x < y: b.delete(b.get_iter_at_offset(a + x), b.get_iter_at_offset(a + y))
    if t:
        b.insert(b.get_iter_at_offset(a + x), t)
        for g in tags: ed.poner(g, a + x, a + x + len(t))


def _pagina(ed): return getattr(ed, 'pag', ed)


def al_escribir(ed, separador):
    """Corrige la palabra que terminó con `separador`, recién escrito. Es un paso aparte al deshacer."""
    pag = _pagina(ed)
    if separador not in K.SEPARADORES or not (activo('corregir') or activo('oracion')) or not pag.orto.espanol(): return
    b = ed.b
    cur = b.get_iter_at_mark(b.get_insert()).get_offset()
    fin = b.get_iter_at_offset(cur - 1)
    if cur < 1 or b.get_slice(fin, b.get_iter_at_offset(cur), True) != separador: return
    ini = fin.copy()
    ini.set_line_offset(0)
    previo = ''
    ant = ini.copy()
    while not previo.strip() and ant.backward_line():
        f = ant.copy()
        f.forward_line()
        previo = b.get_slice(ant, f, True)
    texto = b.get_slice(ini, fin, True)
    rechazo = pag.__dict__.setdefault('_rechazo', (set(), set()))
    c = K.corregir(texto, previo, activo('corregir'), activo('oracion'), *rechazo)
    if not c: return
    pos, vieja, nueva = c
    a = ini.get_offset() + pos
    i = b.get_iter_at_offset(a)
    if ed.tag_de(i, 'L') or _monoespaciada(ed, i): return
    h = pag.h
    n = len(h.hechos)
    def f():
        cambiar_texto(ed, a, a + len(vieja), nueva)
        ed._ult = None          # en una tabla, que no se junte con lo tecleado
    ed.accion(f)
    if len(h.hechos) > n:       # para que deshacer deje el cursor donde estaba y no se vuelva a corregir
        lugar = (ed.t.e, ed.t.celdas.index(ed)) if ed is not pag else None
        h.hechos[-1].insert(0, ('auto', cur, cur + len(nueva) - len(vieja), (lugar, vieja, texto[:pos], nueva)))


def deshecha(pag, op, deshacer):
    """El historial pasó por una corrección automática: si se deshizo, se respeta lo que se escribió. Devuelve el lugar del cursor en el cuerpo."""
    _, cur, _, (lugar, vieja, antes, nueva) = op
    palabras, mayus = pag.__dict__.setdefault('_rechazo', (set(), set()))
    quita = (lambda s, x: s.add(x)) if deshacer else (lambda s, x: s.discard(x))
    if vieja.lower() != nueva.lower(): quita(palabras, vieja.lower())
    if vieja[0] != nueva[0]: quita(mayus, (vieja, antes.rstrip(K.ABRE)))
    if lugar is None: return cur
    w = next((w for w in pag.tablas() if getattr(w, 'e', None) is lugar[0]), None)
    if w and lugar[1] < len(w.celdas):
        c = w.celdas[lugar[1]]
        c.b.place_cursor(c.b.get_iter_at_offset(cur))
    return None


# ----- revisión guiada: de dónde salen los textos y cómo se cambian -----
Trozo = namedtuple('Trozo', 'texto lugar donde')      # donde: lo que se le dice a la persona («Celda B3»)


class DeTexto:
    """El documento, párrafo por párrafo, con las celdas de cada tabla en su lugar."""
    def __init__(s, pag): s.p = pag

    def trozos(s):
        celdas = {}
        for k, ed in s.p.editores():
            if k: celdas.setdefault(k[0], []).append(ed)
        for a, t in s._parrafos(s.p):
            yield Trozo(t, (s.p, a), 'Documento')
            for o in sorted(x for x in celdas if a <= x <= a + len(t)):
                for ed in celdas[o]:
                    for i, x in s._parrafos(ed): yield Trozo(x, (ed, i), 'Tabla')

    @staticmethod
    def _parrafos(ed):
        o = 0
        for t in ed.b.get_slice(*ed.b.get_bounds(), True).split('\n'):
            yield o, t
            o += len(t) + 1

    def omite(s, lugar, a):
        ed, o = lugar
        return bool(ed.tag_de(ed.b.get_iter_at_offset(o + a), 'L'))

    def mostrar(s, lugar, a, z):
        ed, o = lugar
        ed.b.select_range(ed.b.get_iter_at_offset(o + a), ed.b.get_iter_at_offset(o + z))
        s.p.celda = ed if ed is not s.p else None
        i = ed.b.get_insert() if ed is s.p else None
        if i: s.p.v.scroll_to_mark(i, .15, True, 0, .2)
        else: s.p.v.scroll_to_iter(s.p.b.get_iter_at_offset(s.p.donde(ed.t.e)), .15, True, 0, .2); s.p._a_la_vista(ed)

    def cambiar(s, l):
        """l: [(lugar, a, z, nuevo)]. Todo en un solo paso del historial, también si hay tablas."""
        s.p.b.begin_user_action()
        try:
            for (ed, o), a, z, n in reversed(l):
                if ed is s.p: cambiar_texto(ed, o + a, o + z, n)
                else:
                    ed.b.begin_user_action()
                    cambiar_texto(ed, o + a, o + z, n)
                    ed._ult = None
                    ed.b.end_user_action()
            s.p._ult = None
        finally: s.p.b.end_user_action()


class DeHoja:
    """Las celdas de texto de las hojas visibles, empezando por la que se ve. Ni fórmulas ni números."""
    def __init__(s, pag): s.p = pag

    def trozos(s):
        from openpyxl.utils import get_column_letter as letra
        hs = [h for h in s.p.l.w.worksheets if h.sheet_state == 'visible']
        i = hs.index(s.p.h) if s.p.h in hs else 0
        if not hasattr(s, 'orden'): s.orden = hs[i:] + hs[:i]       # al cambiar de hoja durante la revisión el orden sigue igual
        for h in s.orden:
            titulos = s._titulos(h)
            for k in sorted(h._cells):
                x = h._cells[k]
                if getattr(x, 'data_type', '') != 's' or not isinstance(x.value, (str, list)) or k in titulos: continue
                yield Trozo(str(x.value), (h, k), 'Celda %s%d' % (letra(k[1]), k[0]) + (' de «%s»' % h.title if len(s.orden) > 1 else ''))

    @staticmethod
    def _titulos(h):
        """Encabezados de tablas de Excel: su nombre también está en la tabla y en las fórmulas que la usan."""
        from openpyxl.utils import range_boundaries
        r = set()
        for t in h.tables.values():
            a, f, z, _ = range_boundaries(t.ref)
            r.update((f, c) for c in range(a, z + 1))
        return r

    def omite(s, lugar, a): return False

    def mostrar(s, lugar, a, z):
        h, k = lugar
        if h is not s.p.h: s.p.ir_hoja(h)
        s.p.r.ir(*k)

    def cambiar(s, l):
        celdas = {}
        for (h, k), a, z, n in l: celdas.setdefault(h, {}).setdefault(k, []).append((a, z, n))
        libro, antes = s.p.l, len(s.p.l.hechos)
        for h, ks in celdas.items(): libro.cambio(h, list(ks), lambda h=h, ks=ks: [s._celda(h._cells[k], c) for k, c in ks.items()])
        pasos = libro.hechos[antes:]
        if len(pasos) > 1:         # varias hojas: un solo paso al deshacer
            libro.hechos[antes:] = [(lambda: [p[0]() for p in reversed(pasos)], lambda: [p[1]() for p in pasos], *pasos[0][2:])]
        s.p.cambiado()

    @staticmethod
    def _celda(x, cambios):
        rico = isinstance(x._value, list)
        ps = [getattr(q, 'text', q) for q in x._value] if rico else [x._value]
        for a, z, n in reversed(cambios): ps = K.en_trozos(ps, a, z, n)
        if not rico: x._value = ps[0]; return
        nuevo = []
        for q, t in zip(x._value, ps):
            if isinstance(q, str): nuevo.append(t); continue
            q = copy.copy(q)
            q.text = t
            nuevo.append(q)
        x._value = type(x._value)(nuevo)


class DePresentacion:
    """Los cuadros de texto y las tablas de todas las diapositivas."""
    def __init__(s, pag): s.p = pag

    def trozos(s):
        from diapositivas import qn, texto_p
        for i, d in enumerate(s.p.p.slides):
            for f in d.shapes:
                for c in f._element.iter(qn('p:txBody'), qn('a:txBody')):
                    for p in c.findall(qn('a:p')): yield Trozo(texto_p(p), (i, f.shape_id, p), 'Diapositiva %d' % (i + 1))

    def omite(s, lugar, a): return False

    def mostrar(s, lugar, a, z):
        i, f, _ = lugar
        s.p.ir(i)
        s.p.lz.sel = f
        s.p.lz.queue_draw()
        s.p.sincronizar()

    def cambiar(s, l):
        from diapositivas import qn
        s.p.antes(len({x[0][0] for x in l}) > 1 or l[0][0][0] != s.p.i)
        for (_, _, p), a, z, n in reversed(l):
            hs = [h for h in p if h.tag in (qn('a:r'), qn('a:br'), qn('a:fld'))]
            ts = [' ' if h.tag == qn('a:br') else h.findtext(qn('a:t')) or '' for h in hs]
            for h, t in zip(hs, K.en_trozos(ts, a, z, n)):
                e = h.find(qn('a:t'))
                if e is not None and e.text != t: e.text = t
        s.p.despues()


class Revision:
    """Recorre los errores uno por uno. No depende del diálogo: `actual` es (Trozo, inicio, fin, palabra) o None al terminar."""
    def __init__(s, pag, fuente):
        s.p, s.f, s.orto = pag, fuente, pag.orto
        s.n, s.o, s.omitidas, s.cambios, s.sin_revisar = 0, 0, set(), 0, None
        s.orto.mirar('\n'.join(t.texto for t in fuente.trozos()))
        s.siguiente()

    def _errores(s, t):
        falta = s.orto.falta(t.texto) if any(True for _ in O.palabras(t.texto)) else None
        if falta: s.sin_revisar = falta; return []
        return [e for e in s.orto.errores(t.texto) if e[2] not in s.omitidas and not s.f.omite(t.lugar, e[0])]

    def siguiente(s):
        s.actual = None
        for n, t in enumerate(s.f.trozos()):
            if n < s.n: continue
            if n > s.n: s.n, s.o = n, 0
            e = next((e for e in s._errores(t) if e[0] >= s.o), None)
            if e: s.actual = (t, *e); s.f.mostrar(t.lugar, e[0], e[1]); return

    def sugerencias(s): return s.orto.sugerir(s.actual[3], 6)

    def omitir(s): s.o = s.actual[2]; s.siguiente()
    def omitir_todas(s): s.omitidas.add(s.actual[3]); s.siguiente()

    def agregar(s):
        s.orto.aceptar(s.actual[3], True)
        s._repintar()
        s.siguiente()

    def cambiar(s, nuevo):
        t, a, z, p = s.actual
        if nuevo != p: s.f.cambiar([(t.lugar, a, z, nuevo)]); s.cambios += 1
        s.o = a + len(nuevo)
        s.siguiente()

    def cambiar_todas(s, nuevo):
        """La misma palabra en todo el archivo, con las mayúsculas de cada una."""
        t, a, z, p = s.actual
        l = []
        for x in s.f.trozos():
            for i, j, q in s._errores(x):
                if q == p: l.append((x.lugar, i, j, nuevo))
                elif q.lower() == p.lower(): l.append((x.lugar, i, j, K._como(q, nuevo.lower() if p[0].isupper() else nuevo)))
        antes = sum(1 for x in l if x[0] == t.lugar and x[1] < a)
        if l and nuevo != p: s.f.cambiar(l); s.cambios += len(l)
        s.o = max(a + (len(nuevo) - len(p)) * antes, 0) + len(nuevo)
        s.siguiente()

    def _repintar(s):
        if hasattr(s.p, '_rev'): s.p._rev += 1; s.p.revisar()


def revisar(pag):
    """Abre la revisión guiada (F7). Es la única entrada para documento, hoja y presentación."""
    if getattr(pag, '_dialogo_orto', None): return pag._dialogo_orto
    if getattr(pag, 'solo', False): pag.avisar('En «Solo ver» no se puede corregir; cambia a «Editar»'); return None
    pag.confirmar()
    if not hasattr(pag, 'orto'): pag.orto = O.Corrector(O.del_equipo())
    r = Revision(pag, {'.docx': DeTexto, '.xlsx': DeHoja, '.pptx': DePresentacion}[pag.ext](pag))
    if not r.actual and r.sin_revisar: pag.avisar(O.mensaje_falta(r.sin_revisar)); return None
    return Dialogo(pag, r)


def abrir(pag):
    """Desde un menú: espera a que se cierre, para que no le quite el foco al diálogo."""
    GLib.timeout_add(150, lambda: revisar(pag) and False)


class Dialogo(Adw.Dialog):
    def __init__(s, pag, r):
        super().__init__(title='Revisar ortografía', content_width=480)
        s.p, s.r = pag, r
        s.donde = titulo('')
        s.texto = Gtk.Label(xalign=0, wrap=True, wrap_mode=Pango.WrapMode.WORD_CHAR, lines=5, ellipsize=Pango.EllipsizeMode.END, css_classes=['card', 'contexto-orto'])
        s.entrada = Adw.EntryRow(title='Cambiar por')
        s.entrada.connect('entry-activated', lambda *_: s.hacer('cambiar'))
        s.entrada.connect('changed', lambda *_: s._puede())
        grupo = Gtk.ListBox(selection_mode=Gtk.SelectionMode.NONE, css_classes=['boxed-list'])
        grupo.append(s.entrada)
        s.sugeridas = Gtk.FlowBox(selection_mode=Gtk.SelectionMode.NONE, max_children_per_line=3, min_children_per_line=2, homogeneous=True, column_spacing=6, row_spacing=6)
        s.sin = Gtk.Label(label='Sin sugerencias', xalign=0, css_classes=['dim-label'])
        s.b = {}
        def B(n, t, *clases):
            s.b[n] = Gtk.Button(label=t, use_underline=True, hexpand=True, css_classes=list(clases))
            s.b[n].connect('clicked', lambda *_: s.hacer(n))
            return s.b[n]
        f1 = caja(B('cambiar', '_Cambiar', 'suggested-action'), B('cambiar_todas', 'Cambiar _todas'), homogeneous=True)
        f2 = caja(B('omitir', '_Omitir'), B('omitir_todas', 'Omitir to_das'), homogeneous=True)
        f3 = B('agregar', '_Agregar al diccionario', 'flat')
        s.error = caja(s.donde, s.texto, grupo, s.sugeridas, s.sin, f1, f2, f3, vertical=True, esp=10, margin_start=18, margin_end=18, margin_top=6, margin_bottom=18)
        s.resumen = Gtk.Label(wrap=True, justify=Gtk.Justification.CENTER)
        cerrar = Gtk.Button(label='Cerrar', halign=Gtk.Align.CENTER, margin_top=12, css_classes=['pill', 'suggested-action'])
        cerrar.connect('clicked', lambda *_: s.close())
        hecho = Gtk.Image(icon_name='oficina-ortografia-symbolic', pixel_size=64, css_classes=['dim-label'])
        s.fin = caja(hecho, Gtk.Label(label='Revisión terminada', css_classes=['title-2']), s.resumen, cerrar, vertical=True, esp=10, valign=Gtk.Align.CENTER, margin_top=12, margin_bottom=24, margin_start=18, margin_end=18)
        s.cerrar = cerrar
        s.pila = Gtk.Stack(vhomogeneous=False)
        s.pila.add_child(s.error)
        s.pila.add_child(s.fin)
        v = Adw.ToolbarView(content=s.pila)
        v.add_top_bar(Adw.HeaderBar())
        s.set_child(v)
        def cerrado(*_): pag._dialogo_orto = None; pag.enfocar()
        s.connect('closed', cerrado)
        pag._dialogo_orto = s
        s.llenar()
        s.present(pag.get_root())

    def _puede(s):
        t = s.entrada.get_text()
        for n in ('cambiar', 'cambiar_todas'): s.b[n].set_sensitive(bool(t.strip()) and bool(s.r.actual) and t != s.r.actual[3])

    def hacer(s, n):
        if not s.r.actual: return
        t = s.entrada.get_text().strip()
        if n.startswith('cambiar'):
            if not s.b[n].get_sensitive(): return
            getattr(s.r, n)(t)
        else: getattr(s.r, n)()
        s.llenar()

    def llenar(s):
        r = s.r
        if not r.actual:
            n = r.cambios
            t = 'No quedan errores por revisar.' if n or r.omitidas else 'No se encontraron errores.'
            if n: t = ('Se cambió 1 palabra. ' if n == 1 else 'Se cambiaron %d palabras. ' % n) + t
            if r.sin_revisar: t += '\nUna parte no se revisó. ' + O.mensaje_falta(r.sin_revisar)
            s.resumen.set_text(t)
            s.pila.set_visible_child(s.fin)
            s.cerrar.grab_focus()
            return
        t, a, z, p = r.actual
        s.donde.set_text(t.donde)
        s.texto.set_markup(contexto(t.texto, a, z))
        l = r.sugerencias()
        s.sugeridas.remove_all()
        for x in l:
            b = Gtk.Button(label=x, tooltip_text='Cambiar por «%s»' % x)
            b.get_child().set_ellipsize(Pango.EllipsizeMode.END)
            b.connect('clicked', lambda _, x=x: (s.entrada.set_text(x), s.hacer('cambiar')))
            s.sugeridas.append(b)
        s.sugeridas.set_visible(bool(l))
        s.sin.set_visible(not l)
        s.entrada.set_text(l[0] if l else p)
        s._puede()
        s.pila.set_visible_child(s.error)
        s.entrada.grab_focus()


def contexto(t, a, z, lado=90):
    """El error resaltado dentro de su oración, con marcado de Pango."""
    i, f = max(a - lado, 0), min(z + lado, len(t))
    if i: i = t.find(' ', i, a) + 1 or i
    if f < len(t): f = t.rfind(' ', z, f) if t.rfind(' ', z, f) > 0 else f
    e = lambda x: GLib.markup_escape_text(x.replace('\ufffc', ' '))
    return '%s%s<b><span foreground="%s">%s</span></b>%s%s' % ('…' if i else '', e(t[i:a]), '#FF7B63' if oscuro() else '#C01C28', e(t[a:z]), e(t[z:f]), '…' if f < len(t) else '')


# ----- subrayado en un cuadro de texto suelto (presentaciones) -----
class Subrayado:
    """Subraya los errores de un GtkTextView mientras se escribe y da sugerencias con el botón derecho."""
    def __init__(s, pag, vista):
        s.p, s.v, s.b, s._espera, s._mala = pag, vista, vista.get_buffer(), 0, None
        s.t = s.b.create_tag('orto', underline=Pango.Underline.ERROR, underline_rgba=rgba('E01B24'))
        s.b.connect('changed', lambda *_: s.pedir(True))
        s._tecleo = False
        g = Gtk.GestureClick(button=3, propagation_phase=Gtk.PropagationPhase.CAPTURE)
        g.connect('pressed', s._derecho)
        vista.add_controller(g)
        ac = Gio.SimpleActionGroup()
        for n, f in (('cambiar', s.corregir), ('aprender', lambda t: s.aceptar(t, True)), ('ignorar', lambda t: s.aceptar(t, False))):
            x = Gio.SimpleAction.new(n, GLib.VariantType('s'))
            x.connect('activate', lambda a, q, f=f: f(q.get_string()))
            ac.add_action(x)
        vista.insert_action_group('orto', ac)
        s.pedir()

    def pedir(s, tecleo=False):
        s._tecleo = tecleo
        if not s._espera: s._espera = GLib.timeout_add(350, s.revisar)

    def revisar(s):
        s._espera = 0
        if not s.v.get_parent(): return False
        b, o = s.b, 0
        b.remove_tag(s.t, *b.get_bounds())
        cur = b.get_iter_at_mark(b.get_insert()).get_offset() if s._tecleo else -1
        todo = b.get_slice(*b.get_bounds(), True)
        s.p.orto.mirar(todo)
        for linea in todo.split('\n'):
            for a, z, _ in s.p.orto.errores(linea):
                if o + z != cur: b.apply_tag(s.t, b.get_iter_at_offset(o + a), b.get_iter_at_offset(o + z))
            o += len(linea) + 1
        avisar_falta(s.p, s.p.orto, todo)
        s._tecleo = False
        return False

    def _derecho(s, g, n, x, y):
        ok, i = s.v.get_iter_at_location(*s.v.window_to_buffer_coords(Gtk.TextWindowType.WIDGET, int(x), int(y)))
        s.v.set_extra_menu(s.menu(i) if ok and i.has_tag(s.t) else None)

    def menu(s, i):
        a, z = i.copy(), i.copy()
        if not a.starts_tag(s.t): a.backward_to_tag_toggle(s.t)
        z.forward_to_tag_toggle(s.t)
        s._mala = (a.get_offset(), z.get_offset())
        return menu_sugerencias(s.p.orto, s.b.get_text(a, z, False))

    def corregir(s, t):
        a, z = s._mala
        s.b.begin_user_action()
        s.b.delete(s.b.get_iter_at_offset(a), s.b.get_iter_at_offset(z))
        s.b.insert(s.b.get_iter_at_offset(a), t)
        s.b.end_user_action()

    def aceptar(s, p, siempre): s.p.orto.aceptar(p, siempre); s.pedir()


def menu_sugerencias(orto, p):
    """Menú del botón derecho sobre una palabra mal escrita."""
    m, u, v = Gio.Menu(), Gio.Menu(), Gio.Menu()
    def pon(d, tx, ac, val):
        x = Gio.MenuItem.new(tx.replace('_', '__'), None)
        x.set_action_and_target_value('orto.' + ac, GLib.Variant('s', val))
        d.append_item(x)
    for c in orto.sugerir(p): pon(u, c, 'cambiar', c)
    pon(v, 'Ignorar «%s»' % p, 'ignorar', p)
    pon(v, 'Agregar al diccionario', 'aprender', p)
    m.append_section(None, u)
    m.append_section(None, v)
    return m
