"""Tablas del documento. Cada celda es un editor completo; los cambios se guardan en el XML de la tabla y en el historial del documento."""
import copy, time
from comun import *
from gi.repository import Gio
import documento as D
import notas as N
from documento import W, etree, parse_xml, qn, val
from edicion import PX, Edicion, Vista

BORDES = ('top', 'left', 'bottom', 'right', 'insideH', 'insideV')
TCPR = 'cnfStyle tcW gridSpan hMerge vMerge tcBorders shd noWrap tcMar textDirection tcFitText vAlign hideMark'.split()
TBLPR = 'tblStyle tblpPr tblOverlap bidiVisual tblStyleRowBandSize tblStyleColBandSize tblW jc tblCellSpacing tblInd tblBorders shd tblLayout tblCellMar tblLook'.split()


def poner_hijo(padre, orden, nombre, at=None):
    """Pone (o quita, con at=None) w:nombre en su lugar dentro de un tcPr o tblPr."""
    for x in padre.findall(qn('w:' + nombre)): padre.remove(x)
    if at is None: return None
    e = etree.Element(qn('w:' + nombre)); [e.set(qn('w:' + k), str(v)) for k, v in at.items()]; n = orden.index(nombre)
    padre.insert(next((i for i, h in enumerate(padre) if etree.QName(h).localname in orden and orden.index(etree.QName(h).localname) > n or etree.QName(h).localname not in orden), len(padre)), e); return e


def props(tc):
    p = tc.find(qn('w:tcPr'))
    if p is None: p = etree.Element(qn('w:tcPr')); tc.insert(0, p)
    return p
def _pr(tc, n, d=None): e = tc.find(qn('w:tcPr') + '/' + qn('w:' + n)); return d if e is None else val(e, d=d)
def ancho_de(tc):
    try: return max(int(_pr(tc, 'gridSpan', '1') or 1), 1)
    except ValueError: return 1
def sigue(tc): e = tc.find(qn('w:tcPr') + '/' + qn('w:vMerge')); return e is not None and val(e) != 'restart'
def vacia(): return parse_xml('<w:p xmlns:w="%s"/>' % W)


class Celda(Vista, Edicion):
    serie = 0
    doc = property(lambda s: s.pag.doc); escala = property(lambda s: s.pag.escala); familias = property(lambda s: s.pag.familias); solo = property(lambda s: s.pag.solo)
    orto = property(lambda s: s.pag.orto); orto_on = property(lambda s: s.pag.orto_on); auto_on = property(lambda s: s.pag.auto_on); tags = property(lambda s: s.pag.tags); notas_txt = property(lambda s: s.pag.notas_txt)
    modificado = property(lambda s: s.pag.modificado, lambda s, v: setattr(s.pag, 'modificado', v))
    @property
    def brocha(s): return s.pag.brocha
    @brocha.setter
    def brocha(s, v): s.pag.brocha = v

    def __init__(s, tabla, tc, ancho):
        z = tabla.pag.escala; m = int(7 * z)
        super().__init__(wrap_mode=Gtk.WrapMode.WORD_CHAR, hexpand=True, vexpand=True, accepts_tab=False, left_margin=m, right_margin=m, top_margin=int(5 * z), bottom_margin=int(4 * z), width_request=ancho)
        s.t, s.tc, s.pag, s.v, s.ed, s.ancho = tabla, tc, tabla.pag, s, s, ancho; s.b = Gtk.TextBuffer(tag_table=s.pag.b.get_tag_table(), enable_undo=False); s.set_buffer(s.b); s._listo = False; s._ortog = 0
        s.add_css_class('rica'); s.update_property([Gtk.AccessibleProperty.LABEL], ['Celda de tabla']); Celda.serie += 1; s.serie = Celda.serie; s.cargar(); s.adornar(); s.conectar(); s._listo = True
        s.b.connect('end-user-action', lambda b: s._fin()); s.b.connect('changed', lambda b: setattr(s, 'sucio', (0, b.get_char_count())) if s._listo else None)
        s.b.connect('insert-text', lambda b, i, t, n: setattr(s, '_enter', True) if t == '\n' and not s._guardia else None)
        f = Gtk.EventControllerFocus(); f.connect('enter', lambda *_: s._foco()); f.connect('leave', lambda *_: s.cerrar_globo()); s.add_controller(f)

    def _foco(s):
        s.pag.celda = s; s.pag.cerrar_globo()
        if s.t.rango and s not in s.t.rango: s.t.elegir([])
        s.pag.sincronizar()

    # ----- lo que pide Edicion -----
    def tag(s, clase, clave): return s.pag.tag(clase, clave)
    def avisar(s, t): s.pag.avisar(t)
    def pedir_enlace(s): s.pag.pedir_enlace()
    def ancho_util(s): return max((s.get_width() if s.get_width() > 20 else s.ancho - 2) / s.escala - 14, 20)
    def papel(s, sn, r): pass
    def repintar(s): s.pag.repintar()
    def sincronizar(s): s.pag.sincronizar()
    def menu_propio(s): return s.pag.menu_tabla() if not s.solo else None
    def revisar(s):
        if not s._ortog and s.orto_on: s._ortog = GLib.timeout_add(350, s._revisa)

    def _revisa(s):
        s._ortog = 0; s.pag.subrayar(s, *s.b.get_bounds()); return False

    # ----- XML <-> texto -----
    def cargar(s):
        s.ps = [p for p in s.tc if p.tag == qn('w:p')]; s.firmas = []
        for i, p in enumerate(s.ps):
            l = s.doc._parrafo(p); s.firmas.append(l.firma()); l.origen = 'c%d:%d' % (s.serie, i); s.pag.volcar(s, l)
        s.b.place_cursor(s.b.get_start_iter())

    def escribir_xml(s):
        usados, r = set(), []
        for l in s.lineas():
            i = int(l.origen.split(':')[1]) if isinstance(l.origen, str) and l.origen.startswith('c%d:' % s.serie) else None
            if i in usados: i = None
            if i is not None: usados.add(i)
            r.append(s.ps[i] if i is not None and l.firma() == s.firmas[i] else s.doc._armar(l.ppr, l.segs, s.ps[i] if i is not None else None))
        for x in [x for x in s.tc if x.tag != qn('w:tcPr')]: s.tc.remove(x)
        for p in r: s.tc.append(p)

    def _fin(s):
        if s._guardia or not s._listo: return
        tocado = s.sucio is not None; letra = s._ult is not None and len(s._ult) == 1 and s._ult != '\n'; s._guardia = True
        try:
            if tocado: s._normalizar()
        finally: s.sucio = None; s._enter = False; s._guardia = False
        s._tecleo = letra; s._marcas = None; s.escribir_xml(); s.t.anotar(s, letra and tocado); s.queue_draw(); s.revisar(); s.automatico()

    def _tecla(s, c, k, cod, m):
        if k in (Gdk.KEY_Tab, Gdk.KEY_ISO_Left_Tab) and not m & MANDO:
            l = s.t.celdas; i = l.index(s) + (1 if k == Gdk.KEY_Tab else -1)
            if i >= len(l): s.t.agregar_fila(s.tc); return True
            if i >= 0: l[i].grab_focus(); l[i].b.select_range(*l[i].b.get_bounds())
            return True
        if k in (Gdk.KEY_Delete, Gdk.KEY_BackSpace) and len(s.t.rango) > 1:
            with s.t.grupo():
                for c in s.t.rango: c.accion(lambda c=c: c.b.delete(*c.b.get_bounds()))
            return True
        b = s.b.get_iter_at_mark(s.b.get_insert())
        if k in (Gdk.KEY_Up, Gdk.KEY_Down) and not m & (MANDO | Gdk.ModifierType.SHIFT_MASK):      # pasar a la celda de arriba o de abajo, o salir de la tabla
            d = 1 if k == Gdk.KEY_Down else -1; y, a = s.get_iter_location(b).y, b.copy()
            orilla = b.get_line() >= s.b.get_line_count() - 2 and y + s.get_iter_location(b).height >= s.get_iter_location(s.b.get_iter_at_offset(max(s.b.get_char_count() - 1, 0))).y + 1 if d > 0 else y <= s.get_iter_location(s.b.get_start_iter()).y
            if orilla: s.t.vecina(s, d); return True
        return Edicion._tecla(s, c, k, cod, m)

    def adornar(s):
        """Color de fondo y lugar del texto dentro de la celda."""
        f = s.tc.find(qn('w:tcPr') + '/' + qn('w:shd')); f = val(f, 'w:fill') if f is not None else None; f = None if f in (None, 'auto') else f[-6:]
        if getattr(s, '_css', None): s.get_style_context().remove_provider(s._css); s._css = None
        if f: s._css = Gtk.CssProvider(); s._css.load_from_string('textview, textview > text { background: #%s; color: #%s; }' % (f, '241F31' if claro(f) else 'FFFFFF')); s.get_style_context().add_provider(s._css, 800)
        s.alto = _pr(s.tc, 'vAlign', 'top')
    def do_size_allocate(s, w, h, b):
        if s.alto != 'top':            # centrar o bajar el texto
            z = s.b.get_iter_at_offset(max(s.b.get_char_count() - 1, 0)); y, a = s.get_line_yrange(z); sobra = max(h - (y + a) - int(9 * s.escala), 0); m = int(5 * s.escala) + (sobra // 2 if s.alto == 'center' else sobra)
            if abs(m - s.get_top_margin()) > 1: GLib.idle_add(lambda: s.set_top_margin(m) and False)
        Vista.do_size_allocate(s, w, h, b)


def claro(c): return sum(int(c[i:i + 2], 16) * k for i, k in ((0, .3), (2, .59), (4, .11))) > 140


class Tabla(Gtk.Grid):
    MAX = 600
    def __init__(s, pag, e):
        super().__init__(); s.pag, s.e, s.rango, s._grupo = pag, e, [], None; s.add_css_class('tabla'); s.armar(); s.foto = etree.tostring(e)
        g = Gtk.GestureDrag(button=1, propagation_phase=Gtk.PropagationPhase.CAPTURE); g.connect('drag-begin', s._baja); g.connect('drag-update', s._mueve); g.connect('drag-end', s._sube); s.add_controller(g)
        m = Gtk.EventControllerMotion(propagation_phase=Gtk.PropagationPhase.CAPTURE); m.connect('motion', s._sobre); s.add_controller(m); s._tira = s._desde = None

    # ----- mapa de la cuadrícula -----
    def filas(s): return s.e.findall(qn('w:tr'))
    def cols(s): return s.e.findall(qn('w:tblGrid') + '/' + qn('w:gridCol'))
    @staticmethod
    def antes_de(f):
        e = f.find(qn('w:trPr') + '/' + qn('w:gridBefore'))
        try: return int(val(e, d='0') or 0)
        except ValueError: return 0
    def mapa(s):
        """Por cada fila, [(celda, columna, cuántas columnas ocupa)]."""
        r = []
        for f in s.filas():
            c, l = s.antes_de(f), []
            for tc in f.findall(qn('w:tc')): n = ancho_de(tc); l.append((tc, c, n)); c += n
            r.append(l)
        return r
    def lugar(s, tc): return next(((i, c, n) for i, f in enumerate(s.mapa()) for t, c, n in f if t is tc), None)

    def armar(s):
        while (h := s.get_first_child()): s.remove(h)
        s.celdas, s.rango = [], []; g = [D.ancho(x) for x in s.cols()]; mapa = s.mapa(); n = max([len(g)] + [c + k for f in mapa for _, c, k in f[-1:]] + [1]); g += [0] * (n - len(g)); tot = sum(g)
        util = s.pag.ancho_util(); total = (min(util, tot * PX) if tot else util) * s.pag.escala; s.px = [total * x / tot if tot else total / n for x in g]; arriba = {}; cuenta = 0
        for i, f in enumerate(mapa):
            for tc, c, k in f:
                cuenta += 1
                if sigue(tc) and c in arriba:
                    w, f0 = arriba[c]; s.remove(w); s.attach(w, c, f0, k, i - f0 + 1); continue
                a = max(int(sum(s.px[c:c + k])), 24)
                hijos = [x for x in tc if x.tag != qn('w:tcPr')]
                if cuenta <= s.MAX and all(x.tag == qn('w:p') for x in hijos) and hijos and all(s.pag.doc._parrafo(p) is not None for p in hijos): w = Celda(s, tc, a); s.celdas.append(w)
                else: w = Gtk.Label(label='\n'.join(D.texto_de(p) for p in tc.iter(qn('w:p'))) or ('(contenido protegido)' if len(tc) > 2 else ''), wrap=True, xalign=0, yalign=0, width_request=a); w.add_css_class('fija')
                w.add_css_class('celda'); s.attach(w, c, i, k, 1); arriba[c] = (w, i)
        s.bordear()

    def bordear(s):
        """Dibuja los bordes de la tabla con su color; si no tiene, una guía tenue."""
        b = s.e.find(qn('w:tblPr') + '/' + qn('w:tblBorders')); x = b.find(qn('w:insideH')) if b is not None else None; x = x if x is not None else b.find(qn('w:top')) if b is not None else None
        c = val(x, 'w:color') if x is not None else None; tipo = val(x) if x is not None else None
        if getattr(s, '_css', None): Gtk.StyleContext.remove_provider_for_display(Gdk.Display.get_default(), s._css); s._css = None
        for k in list(s.get_css_classes()):
            if k.startswith('b-') or k == 'sin-borde': s.remove_css_class(k)
        if tipo in ('none', 'nil'): s.add_css_class('sin-borde')
        elif c and c != 'auto' and c.upper() != 'BFBFBF' and len(c) == 6:
            try: g = max(round(int(val(x, 'w:sz', '4')) / 6), 1)
            except ValueError: g = 1
            k = 'b-%s-%d' % (c.lower(), g); s.add_css_class(k)
            if k not in _hechos: _hechos.add(k); p = Gtk.CssProvider(); p.load_from_string('.tabla.%s, .tabla.%s .celda { border-color: #%s; border-width: %dpx; }\n.tabla.%s { border-right: none; border-bottom: none; }\n.tabla.%s .celda { border-left: none; border-top: none; }' % (k, k, c, g, k, k)); Gtk.StyleContext.add_provider_for_display(Gdk.Display.get_default(), p, 700)

    # ----- historial -----
    def grupo(s): return _Grupo(s)
    def anotar(s, celda=None, letra=False, foco=None):
        """Apunta en el historial del documento lo que cambió desde la última vez."""
        if s._grupo is not None: return
        n = etree.tostring(s.e)
        if n == s.foto: return
        i = s.celdas.index(celda) if celda in s.celdas else foco or 0; s.pag.h.tabla(s.e, s.foto, n, i, letra); s.foto = n

    def poner_xml(s, t, i):
        n = parse_xml(t); s.e[:] = n[:]; s.armar(); s.foto = etree.tostring(s.e)
        if s.celdas: w = s.celdas[min(i, len(s.celdas) - 1)]; w.grab_focus(); w.b.place_cursor(w.b.get_iter_at_offset(max(w.b.get_char_count() - 1, 0)))

    def cambio(s, foco=None):
        """Después de mover filas, columnas o celdas: vuelve a armar y apunta."""
        s.pag.celda = None; s.armar(); i = next((k for k, c in enumerate(s.celdas) if c.tc is foco), 0); s.anotar(foco=i)
        if foco is not None and s.celdas: s.celdas[i].grab_focus()
        s.pag.sincronizar()

    # ----- ratón: elegir varias celdas y mover orillas -----
    def _orilla(s, x):
        """Número de la columna cuya orilla derecha está en x."""
        for w in s.celdas:
            ok, r = w.compute_bounds(s)
            if ok and abs(r.get_x() + r.get_width() - x) < 5: i, c, n = s.lugar(w.tc); return c + n - 1
        return None
    def _sobre(s, c, x, y):
        q = 'col-resize' if not s.pag.solo and (s._tira or s._orilla(x) is not None) else None
        if q != getattr(s, '_cur', None):
            s._cur = q; s.set_cursor_from_name(q)
            for w in s.celdas: w.set_cursor_from_name(q or 'text')
    def celda_en(s, x, y):
        w = s.pick(x, y, Gtk.PickFlags.DEFAULT)
        while w is not None and w is not s:
            if isinstance(w, Celda): return w
            w = w.get_parent()
        return None
    def _baja(s, g, x, y):
        s._desde = s._tira = None
        if s.pag.solo: return
        c = s._orilla(x)
        if c is not None: g.set_state(Gtk.EventSequenceState.CLAIMED); s._tira = (c, list(s.px)); return
        s._desde = s.celda_en(x, y)
        if s._desde and g.get_current_event_state() & Gdk.ModifierType.SHIFT_MASK and s.pag.celda in s.celdas and s.pag.celda is not s._desde: g.set_state(Gtk.EventSequenceState.CLAIMED); s.elegir(s.entre(s.pag.celda, s._desde)); s._desde = None
        elif s.rango: s.elegir([])
    def _mueve(s, g, dx, dy):
        ok, x, y = g.get_start_point()
        if s._tira: s.repartir(*s._tira, dx); return
        if not s._desde: return
        w = s.celda_en(x + dx, y + dy)
        if w and (w is not s._desde or s.rango): g.set_state(Gtk.EventSequenceState.CLAIMED); s._desde.grab_focus(); s.elegir(s.entre(s._desde, w))
    def _sube(s, g, dx, dy):
        if s._tira:
            t, s._tira = s._tira, None
            if abs(dx) > 1: s.fijar_anchos(s.repartir(*t, dx))
        s._desde = None

    def repartir(s, c, px, dx):
        """Mueve la orilla derecha de la columna c; la siguiente cede el espacio. La última cambia el ancho de la tabla."""
        p = list(px); m = 24 * s.pag.escala
        if c + 1 < len(p): d = min(max(dx, m - p[c]), p[c + 1] - m); p[c] += d; p[c + 1] -= d
        else: p[c] = max(min(p[c] + dx, p[c] + s.pag.ancho_util() * s.pag.escala - sum(p)), m)
        for w in s.celdas: _, a, n = s.lugar(w.tc); w.ancho = max(int(sum(p[a:a + n])), 24); w.set_size_request(w.ancho, -1)
        return p

    def fijar_anchos(s, px):
        """Guarda los anchos (pixeles de pantalla) en la cuadrícula y en cada celda."""
        t = [max(int(x / s.pag.escala / PX), 60) for x in px]; g = s.e.find(qn('w:tblGrid'))
        if g is None: g = etree.Element(qn('w:tblGrid')); s.e.find(qn('w:tblPr')).addnext(g)
        for x in list(g): g.remove(x)
        for w in t: etree.SubElement(g, qn('w:gridCol')).set(qn('w:w'), str(w))
        for f in s.mapa():
            for tc, c, n in f: poner_hijo(props(tc), TCPR, 'tcW', {'w': sum(t[c:c + n]), 'type': 'dxa'})
        pr = s.e.find(qn('w:tblPr')); poner_hijo(pr, TBLPR, 'tblW', {'w': sum(t), 'type': 'dxa'}); poner_hijo(pr, TBLPR, 'tblLayout', {'type': 'fixed'})
        f = s.pag.celda; s.cambio(f.tc if f in s.celdas else None)

    def entre(s, a, b):
        """Celdas del rectángulo entre dos celdas, contando completas las combinadas."""
        def caja(w): i, c, n = s.lugar(w.tc); _, _, _, h = s.query_child(w); return i, c, i + h - 1, c + n - 1
        q = caja(a); r = caja(b); r = (min(q[0], r[0]), min(q[1], r[1]), max(q[2], r[2]), max(q[3], r[3]))
        while True:
            d = [(w, caja(w)) for w in s.celdas]; d = [(w, k) for w, k in d if k[0] <= r[2] and k[2] >= r[0] and k[1] <= r[3] and k[3] >= r[1]]
            n = (min([r[0]] + [k[0] for _, k in d]), min([r[1]] + [k[1] for _, k in d]), max([r[2]] + [k[2] for _, k in d]), max([r[3]] + [k[3] for _, k in d]))
            if n == r: s.zona = r; return [w for w, _ in d]
            r = n
    def elegir(s, ws):
        ws = ws if len(ws) > 1 else []
        for w in s.rango:
            if w not in ws: w.remove_css_class('elegida')
        for w in ws: w.add_css_class('elegida')
        s.rango = ws; s.pag.sincronizar()
    def vecina(s, w, d):
        i, c, n = s.lugar(w.tc); _, _, _, h = s.query_child(w); f = i + h if d > 0 else i - 1; o = s.get_child_at(c, f) if f >= 0 else None
        if isinstance(o, Celda): o.grab_focus(); o.b.place_cursor(o.b.get_start_iter() if d > 0 else o.b.get_iter_at_offset(max(o.b.get_char_count() - 1, 0))); return
        s.pag.salir_de_tabla(s, d)

    # ----- filas y columnas -----
    def _nueva(s, t, rayas=True):
        """Copia vacía de una celda, con el formato de su texto."""
        n = copy.deepcopy(t); p = next((x for x in n if x.tag == qn('w:p')), None); r = p.find(qn('w:r') + '/' + qn('w:rPr')) if p is not None else None; ppr = p.find(qn('w:pPr')) if p is not None else None
        for x in [x for x in n if x.tag != qn('w:tcPr')]: n.remove(x)
        q = vacia()
        if ppr is not None: q.append(ppr)
        if r is not None:
            if q.find(qn('w:pPr')) is None: q.insert(0, etree.Element(qn('w:pPr')))
            [q[0].remove(x) for x in q[0].findall(qn('w:rPr'))]; q[0].append(r)
        n.append(q); return n

    def agregar_fila(s, tc, arriba=False):
        fs = s.filas(); i = s.lugar(tc)[0]
        if not arriba: w = next((w for w in s.celdas if w.tc is tc), None); i += (s.query_child(w)[3] - 1) if w else 0
        f = fs[i]; n = copy.deepcopy(f)
        for k in list(n.attrib): del n.attrib[k]
        for x in n.findall(qn('w:trPr') + '/' + qn('w:tblHeader')): x.getparent().remove(x)
        sig = fs[i + 1] if i + 1 < len(fs) else None; abajo = {c: t for t, c, _ in s.mapa()[i + 1]} if sig is not None else {}
        for (t, c, _), v in zip(s.mapa()[i], n.findall(qn('w:tc'))):
            q = s._nueva(v); n.replace(v, q); m = q.find(qn('w:tcPr') + '/' + qn('w:vMerge'))
            if m is not None: 
                if (arriba and sigue(t)) or (not arriba and c in abajo and sigue(abajo[c])): poner_hijo(props(q), TCPR, 'vMerge', {})      # queda dentro de la combinada
                else: m.getparent().remove(m)
        (f.addprevious if arriba else f.addnext)(n); c0 = s.lugar(tc)[1]; s.cambio(next((t for t, c, k in next(l for l, g in zip(s.mapa(), s.filas()) if g is n) if c <= c0 < c + k), None))

    def agregar_col(s, tc, izq=False):
        _, c, n = s.lugar(tc); c = c if izq else c + n - 1; foco = None; g = s.cols()      # nueva columna antes o después de c
        for f, l in zip(s.filas(), s.mapa()):
            for t, a, k in l:
                if not a <= c < a + k: continue
                if (a < c if izq else a + k - 1 > c): poner_hijo(props(t), TCPR, 'gridSpan', {'val': k + 1})
                else:
                    q = s._nueva(t); poner_hijo(props(q), TCPR, 'gridSpan'); (t.addprevious if izq else t.addnext)(q)
                    if t is tc: foco = q
        if c < len(g): tot = sum(D.ancho(x) for x in g); (g[c].addprevious if izq else g[c].addnext)(copy.deepcopy(g[c])); s._reajustar(tot)
        s.cambio(foco if foco is not None else tc)

    def _reajustar(s, total):
        g = s.cols(); t = sum(D.ancho(x) for x in g) or 1
        for x in g: x.set(qn('w:w'), str(int(D.ancho(x) * total / t)))
        for f in s.mapa():
            for tc, c, n in f: poner_hijo(props(tc), TCPR, 'tcW', {'w': sum(D.ancho(x) for x in g[c:c + n]), 'type': 'dxa'})

    def _zona(s, tc):
        """(fila, columna, última fila, última columna) de lo elegido o de la celda."""
        w = next((w for w in s.celdas if w.tc is tc), None)
        if s.rango and w in s.rango: return s.zona
        i, c, n = s.lugar(tc); return i, c, i + (s.query_child(w)[3] if w else 1) - 1, c + n - 1

    def quitar_fila(s, tc):
        a, _, b, _ = s._zona(tc); fs = s.filas()
        if b - a + 1 >= len(fs): return s.quitar()
        m = s.mapa()
        if b + 1 < len(fs):
            for t, c, _ in m[b + 1]:            # lo combinado que empezaba arriba sigue desde aquí
                if sigue(t) and any(c2 == c and not sigue(t2) for l in m[a:b + 1] for t2, c2, _ in l): poner_hijo(props(t), TCPR, 'vMerge', {'val': 'restart'})
        for f in fs[a:b + 1]: s.e.remove(f)
        l = s.mapa()[min(a, len(s.filas()) - 1)]; s.cambio(l[0][0] if l else None)

    def quitar_col(s, tc):
        i, a, _, b = s._zona(tc); g = s.cols(); n = max(c + k for f in s.mapa() for _, c, k in f)
        if b - a + 1 >= n: return s.quitar()
        tot = sum(D.ancho(x) for x in g)
        for f, l in zip(s.filas(), s.mapa()):
            for t, c, k in l:
                d = min(b, c + k - 1) - max(a, c) + 1
                if d <= 0: continue
                if d >= k: f.remove(t)
                else: poner_hijo(props(t), TCPR, 'gridSpan', {'val': k - d} if k - d > 1 else None)
            if f.find(qn('w:tc')) is None: s.e.remove(f)
        for x in g[a:b + 1]: x.getparent().remove(x)
        s._reajustar(tot); l = s.mapa()[min(i, len(s.filas()) - 1)]; s.cambio(l[min(a, len(l) - 1)][0] if l else None)

    def quitar(s): s.pag.quitar_tabla(s)

    # ----- combinar, color, bordes, orden -----
    def combinar(s):
        if len(s.rango) < 2: return s.pag.avisar('Elige varias celdas arrastrando el ratón sobre ellas')
        a, c0, b, c1 = s.zona; m = s.mapa(); primera = next(t for t, c, _ in m[a] if c == c0); textos = []
        for i in range(a, b + 1):
            l = [(t, c, k) for t, c, k in m[i] if c0 <= c <= c1]
            for t, _, _ in l:
                ps = [p for p in t.findall(qn('w:p')) if D.texto_de(p).strip() or p.find('.//' + qn('w:drawing')) is not None]
                if t is not primera and not sigue(t): textos += ps
            t = l[0][0]
            for x, _, _ in l[1:]: x.getparent().remove(x)
            poner_hijo(props(t), TCPR, 'gridSpan', {'val': c1 - c0 + 1} if c1 > c0 else None); poner_hijo(props(t), TCPR, 'vMerge', None if a == b else {'val': 'restart'} if i == a else {})
            poner_hijo(props(t), TCPR, 'tcW', {'w': sum(D.ancho(x) for x in s.cols()[c0:c1 + 1]), 'type': 'dxa'})
            if t is not primera: [t.remove(x) for x in list(t) if x.tag != qn('w:tcPr')]; t.append(vacia())
        if textos and not D.texto_de(primera).strip() and primera.find('.//' + qn('w:drawing')) is None: [primera.remove(x) for x in primera.findall(qn('w:p'))]
        for p in textos: primera.append(p)
        s.cambio(primera)

    def separar(s, tc):
        i, c, n = s.lugar(tc); w = next(w for w in s.celdas if w.tc is tc); h = s.query_child(w)[3]
        if n == h == 1: return s.pag.avisar('Esta celda no está combinada')
        for l in s.mapa()[i:i + h]:
            t = next((t for t, a, _ in l if a == c), None)
            if t is None: continue
            poner_hijo(props(t), TCPR, 'gridSpan'); poner_hijo(props(t), TCPR, 'vMerge'); poner_hijo(props(t), TCPR, 'tcW', {'w': D.ancho(s.cols()[c]), 'type': 'dxa'}); u = t
            for k in range(1, n): q = s._nueva(t); poner_hijo(props(q), TCPR, 'tcW', {'w': D.ancho(s.cols()[c + k]), 'type': 'dxa'}); u.addnext(q); u = q
        s.cambio(tc)

    def _cada(s, tc, f):
        for w in s.rango or [w for w in s.celdas if w.tc is tc]: f(w.tc); w.adornar(); w.queue_resize()
        s.anotar(next((w for w in s.celdas if w.tc is tc), None))
    def colorear(s, tc, c): s._cada(tc, lambda t: poner_hijo(props(t), TCPR, 'shd', {'val': 'clear', 'color': 'auto', 'fill': c} if c else None))
    def vertical(s, tc, v): s._cada(tc, lambda t: poner_hijo(props(t), TCPR, 'vAlign', {'val': v} if v != 'top' else None)); [w.set_top_margin(int(5 * s.pag.escala)) for w in s.celdas if w.alto == 'top']

    def rayar(s, color, grosor=None):
        """Bordes de toda la tabla; None los quita."""
        pr = s.e.find(qn('w:tblPr')); b = poner_hijo(pr, TBLPR, 'tblBorders', {})
        for l in BORDES:
            x = etree.SubElement(b, qn('w:' + l))
            for k, v in (('val', 'single' if color else 'nil'), ('sz', str(int((grosor or .5) * 8)) if color else '0'), ('space', '0'), ('color', color or 'auto')): x.set(qn('w:' + k), v)
        for x in list(s.e.iter(qn('w:tcBorders'))): x.getparent().remove(x)
        s.bordear(); s.anotar()

    def igualar(s): n = len(s.px); s.fijar_anchos([sum(s.px) / n] * n)

    def titulo(s, si=None):
        """La primera fila se repite en cada hoja."""
        f = s.filas()[0]; pr = f.find(qn('w:trPr')); hay = pr is not None and pr.find(qn('w:tblHeader')) is not None
        if si is None: return hay
        if pr is None: pr = etree.Element(qn('w:trPr')); f.insert(1 if f.find(qn('w:tblPrEx')) is not None else 0, pr)
        for x in pr.findall(qn('w:tblHeader')): pr.remove(x)
        if si: etree.SubElement(pr, qn('w:tblHeader'))
        s.anotar()

    def ordenar(s, tc, al_reves=False):
        """Ordena las filas por la columna de la celda; la primera se queda si parece encabezado."""
        m = s.mapa(); c0 = s.lugar(tc)[1]
        if any(k > 1 or t.find(qn('w:tcPr') + '/' + qn('w:vMerge')) is not None for f in m for t, _, k in f): return s.pag.avisar('No se puede ordenar una tabla con celdas combinadas')
        def clave(l):
            t = D.texto_de(next((t for t, c, _ in l if c == c0), l[-1][0])).strip()
            try: return 0, float(t.replace('$', '').replace('%', '').replace(',', '').strip()), ''
            except ValueError: return (1, 0, t.lower()) if t else (2, 0, '')
        fs = s.filas(); d = [(clave(l), f) for l, f in zip(m, fs)]; enc = 1 if len(d) > 2 and (s.titulo() or d[0][0][0] == 1 and all(k[0] != 1 for k, _ in d[1:]) or _negritas(fs[0]) and not _negritas(fs[1])) else 0
        llenas = [x for x in d[enc:] if x[0][0] < 2]; llenas.sort(key=lambda x: x[0], reverse=al_reves); orden = llenas + [x for x in d[enc:] if x[0][0] == 2]
        for _, f in orden: s.e.remove(f)
        s.e.extend(f for _, f in orden); s.cambio(tc)


_hechos = set()
def _negritas(f): return f.find('.//' + qn('w:rPr') + '/' + qn('w:b')) is not None


class _Grupo:
    """Junta en un solo paso de deshacer lo que se haga a varias celdas."""
    def __init__(s, t): s.t = t
    def __enter__(s): s.t._grupo = s
    def __exit__(s, *_): s.t._grupo = None; s.t.anotar()


class Cuadricula(Gtk.Widget):
    """Para elegir el tamaño de una tabla nueva pasando el ratón."""
    N, F, L = 10, 8, 20
    def __init__(s, al):
        super().__init__(width_request=s.N * s.L, height_request=s.F * s.L); s.en = (0, 0); s.al = al; s.letrero = Gtk.Label(label='Elige el tamaño'); m = Gtk.EventControllerMotion(); m.connect('motion', s._va); s.add_controller(m)
        g = Gtk.GestureClick(); g.connect('released', lambda g, n, x, y: (s._va(None, x, y), al(s.en[1], s.en[0]))); s.add_controller(g); s.update_property([Gtk.AccessibleProperty.LABEL], ['Tamaño de la tabla'])
    def _va(s, c, x, y): s.en = (min(int(x / s.L) + 1, s.N), min(int(y / s.L) + 1, s.F)); s.letrero.set_label('%d × %d' % s.en); s.queue_draw()
    def do_snapshot(s, sn):
        raya = s.get_color(); raya.alpha = .3; az = acento('.docx'); suave = acento('.docx'); suave.alpha = .25
        for i in range(s.N):
            for j in range(s.F):
                d = i < s.en[0] and j < s.en[1]; q = Graphene.Rect().init(i * s.L + 2, j * s.L + 2, s.L - 4, s.L - 4); r = Gsk.RoundedRect(); r.init_from_rect(q, 3)
                if d: sn.push_rounded_clip(r); sn.append_color(suave, q); sn.pop()
                sn.append_border(r, [1] * 4, [az if d else raya] * 4)
