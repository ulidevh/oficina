"""Diálogos de la hoja de cálculo: formato condicional y listas desplegables."""
import re
from comun import *
import dialogos as D
import reglas as Q
from estructura import NoSePuede, a_texto
import formulas as F


def rango(pag):
    """Selección completa como texto; las filas o columnas enteras se quedan enteras."""
    return a_texto(pag.r.sel)


def leer_rangos(t):
    """«A1:B5 D1:D9» -> [(fila1, col1, fila2, col2)]"""
    zs = []
    for p in t.replace(',', ' ').replace(';', ' ').replace('$', '').upper().split():
        if not re_rango(p): raise NoSePuede('Escribe las celdas como A1:B10')
        a, b, c, d = F.limites(p)
        z = a or 1, b or 1, c or F.MAXF, d or F.MAXC
        if z[2] > F.MAXF or z[3] > F.MAXC: raise NoSePuede('Ese rango no cabe en la hoja')
        zs.append(z)
    if not zs: raise NoSePuede('Escribe las celdas como A1:B10')
    return zs


def re_rango(p):
    return re.fullmatch(r'[A-Z]{1,3}[1-9]\d{0,6}(?::[A-Z]{1,3}[1-9]\d{0,6})?|[A-Z]{1,3}:[A-Z]{1,3}|[1-9]\d{0,6}:[1-9]\d{0,6}', p)


def regla(pag, tipo='mayor', i=None, al=None):
    """Nueva regla para la selección o, con i, cambiar la que está en esa posición."""
    lista = Q.todas(pag.h)
    valores, color, donde = [], 0, rango(pag)
    if i is not None:
        zs = lista[i][0]
        tipo, valores, color = Q.desarmar(pag.l, lista[i][1])
        donde = ' '.join(a_texto(z) for z in zs)
    claves = [k for k, _ in Q.TIPOS]
    t = D.lista('Regla', [n for _, n in Q.TIPOS], claves.index(tipo))
    a, b = D.campo('Valor', valores[0] if valores else ''), D.campo('Hasta', valores[1] if len(valores) > 1 else '')
    c = D.lista('Color', [n for n, *_ in Q.COLORES], 0 if tipo == 'escala' else color)
    e = D.lista('Colores', [n for n, _ in Q.ESCALAS], color if tipo == 'escala' else 0)
    r = D.campo('Celdas', donde)

    def cambia(*_):
        k = claves[t.get_selected()]
        a.set_visible(k not in ('duplicados', 'escala'))
        a.set_title({'entre': 'Desde', 'contiene': 'Texto'}.get(k, 'Valor, texto o fórmula con ='))
        b.set_visible(k == 'entre')
        c.set_visible(k != 'escala')
        e.set_visible(k == 'escala')

    def listo():
        k = claves[t.get_selected()]
        valores = [x.get_text() for x in (a, b) if x.get_visible()]
        color = (e if k == 'escala' else c).get_selected()
        try: Q.poner(pag.l, pag.h, leer_rangos(r.get_text()), k, valores, color, i)
        except NoSePuede as x:
            pag.avisar(str(x))
            return False
        pag.cambiado()
        if al: al()
    t.connect('notify::selected', cambia)
    cambia()
    d = D.formulario(pag.get_root(), 'Formato condicional', [(None, [t, a, b, c, e, r])], listo, 'Guardar')
    if a.get_visible(): GLib.idle_add(lambda: a.grab_focus() and False)
    return d


def reglas(pag):
    """Todas las reglas de la hoja, en el orden en que mandan."""
    d = Adw.Dialog(title='Reglas de «%s»' % pag.h.title, content_width=480, content_height=420)
    nueva = Gtk.Button(label='Nueva regla…')
    nueva.connect('clicked', lambda *_: d.nueva())
    h = Adw.HeaderBar()
    h.pack_start(nueva)
    v = Adw.ToolbarView()
    v.add_top_bar(h)
    d.set_child(v)
    d.nueva = lambda: regla(pag, al=lambda: llena())

    def quitar(i):
        Q.quitar(pag.l, pag.h, i)
        pag.cambiado()
        llena()

    def llena():
        lista = Q.todas(pag.h)
        if not lista:
            v.set_content(Adw.StatusPage(title='Sin reglas', description='Elige celdas y crea una para resaltarlas según su valor'))
            return
        g = Adw.PreferencesGroup(description='Si dos reglas dan formato a la misma celda, manda la de arriba.')
        d.filas = []
        for i, (zs, r, _) in enumerate(lista):
            f = Adw.ActionRow(title=GLib.markup_escape_text(Q.describir(r)), subtitle=' '.join(a_texto(z) for z in zs[:6]) + ('…' if len(zs) > 6 else ''))
            muestra = Q.estilo(pag.l, r.dxf).get('fondo') or (pag.l.color(r.colorScale.color[-1]) if r.colorScale is not None else None)
            p = Punto(muestra)
            f.add_prefix(p)
            if Q.desarmar(pag.l, r): f.add_suffix(boton('oficina-editar-symbolic', 'Cambiar regla', lambda i=i: regla(pag, i=i, al=llena)))
            f.add_suffix(boton('oficina-quitar-symbolic', 'Quitar regla', lambda i=i: quitar(i)))
            g.add(f)
            d.filas.append(f)
        p = Adw.PreferencesPage()
        p.add(g)
        v.set_content(p)
    llena()
    d.quitar = quitar
    d.present(pag.get_root())
    return d


def lista(pag):
    """Crea o cambia la lista desplegable de la selección."""
    d = Q.lista_en(pag.h, *pag.r.act)
    o = D.campo('Valores separados por comas, o un rango como A1:A5', Q.origen_visible(d) if d is not None else '')
    s = D.palanca('Impedir otros valores', d is None or d.errorStyle in (None, 'stop'), 'Si se apaga, solo avisa')
    r = D.campo('Celdas', rango(pag))

    def listo():
        try:
            zs = leer_rangos(r.get_text())
            if len(zs) > 1: raise NoSePuede('Escribe un solo rango para la lista')
            Q.poner_lista(pag.l, pag.h, zs[0], o.get_text(), s.get_active())
        except NoSePuede as x:
            pag.avisar(str(x))
            return False
        pag.cambiado()
    f = D.formulario(pag.get_root(), 'Lista desplegable', [(None, [o, s, r])], listo, 'Guardar')
    GLib.idle_add(lambda: o.grab_focus() and False)
    return f


def elegir(pag, ops, zona, al):
    """Globo con las opciones de la lista; al(texto, valor)."""
    p = Gtk.Popover(position=Gtk.PositionType.BOTTOM)
    p.add_css_class('formato')
    p.set_parent(pag.r)
    q = Gdk.Rectangle()
    q.x, q.y, q.width, q.height = map(int, zona)
    p.set_pointing_to(q)
    l = Gtk.ListBox(selection_mode=Gtk.SelectionMode.BROWSE)
    l.add_css_class('navigation-sidebar')
    actual = pag.l.texto(pag.h, *pag.r.act)
    for t, v in ops[:1000]:
        f = Gtk.ListBoxRow(child=Gtk.Label(label=t, xalign=0, ellipsize=Pango.EllipsizeMode.END, max_width_chars=40))
        f.dato = t, v
        l.append(f)
        if t == actual: l.select_row(f)
    e = Gtk.SearchEntry(placeholder_text='Buscar', visible=len(ops) > 10)
    l.set_filter_func(lambda f: e.get_text().lower() in f.dato[0].lower())
    e.connect('search-changed', lambda *_: l.invalidate_filter())
    e.connect('activate', lambda *_: next((elige(l.get_row_at_index(i)) for i in range(len(ops[:1000])) if e.get_text().lower() in ops[i][0].lower()), None))

    def elige(f):
        p.popdown()
        al(*f.dato)
    l.connect('row-activated', lambda _, f: elige(f))
    sw = Gtk.ScrolledWindow(child=l, hscrollbar_policy=Gtk.PolicyType.NEVER, propagate_natural_height=True,
                            propagate_natural_width=True, max_content_height=260, min_content_width=130)
    p.set_child(caja(e, sw, *([titulo('Se muestran los primeros 1000')] if len(ops) > 1000 else []), vertical=True))
    p.connect('closed', lambda p: GLib.idle_add(lambda: (p.unparent(), pag.r.grab_focus()) and False))
    p.popup()
    p.l, p.elige = l, elige
    if not e.get_visible(): (l.get_selected_row() or l.get_row_at_index(0)).grab_focus()
    return p
