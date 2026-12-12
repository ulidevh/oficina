"""Diálogos del documento: hoja, párrafo, enlace, tamaño de imagen, símbolos, conteo y descripción."""
from comun import *
from gi.repository import Gio
import imagenes as M

CM = 96 / 2.54
HOJAS = [('Carta', 816, 1056), ('Oficio', 816, 1344), ('Oficio (México, 34 cm)', 816, 1285), ('A4', 794, 1123), ('A5', 559, 794), ('A3', 1123, 1587), ('Ejecutivo', 696, 1008), ('Tabloide', 1056, 1632)]
SIMBOLOS = ('¿¡«»“”‘’—–…•·°ºª§¶©®™†‡' '€£¥¢¤‰№' '±×÷≠≈≤≥∞√∑∏∫∂∆πµΩαβγδεθλσφω∈∉∩∪⊂∀∃∅' '½⅓¼¾⅔⅛' '←↑→↓↔⇐⇒⇔↩↗↘' '✓✗★☆♥♦♣♠●○■□▲△▼▽◆☎✉✎☀☂⚠')


def num(titulo, v, a, z, paso=.5, dec=1, al=None):
    r = Adw.SpinRow.new_with_range(a, z, paso); r.set_title(titulo); r.set_digits(dec); r.set_value(v)
    if al: r.connect('notify::value', lambda *_: al())
    return r
def palanca(titulo, v, sub=''): return Adw.SwitchRow(title=titulo, subtitle=sub, active=bool(v))
def lista(titulo, textos, i): return Adw.ComboRow(title=titulo, model=Gtk.StringList.new(list(textos)), selected=i)
def campo(titulo, v): return Adw.EntryRow(title=titulo, text=v or '')


def formulario(ventana, titulo, grupos, al, boton_='Aplicar', ancho=440):
    """grupos = [(título o None, [filas])]. al() se llama al aceptar; si devuelve False el diálogo sigue abierto."""
    d = Adw.Dialog(title=titulo, content_width=ancho); p = Adw.PreferencesPage()
    for t, fs in grupos:
        g = Adw.PreferencesGroup(title=t or ''); [g.add(f) for f in fs]; p.add(g)
    no, ok = Gtk.Button(label='Cancelar'), Gtk.Button(label=boton_, css_classes=['suggested-action']); no.connect('clicked', lambda *_: d.close())
    def listo(*_):
        if al() is not False: d.close()
    ok.connect('clicked', listo); d.listo = listo
    for _, fs in grupos:
        for f in fs:
            if isinstance(f, Adw.EntryRow): f.connect('entry-activated', listo)
    h = Adw.HeaderBar(show_end_title_buttons=False, show_start_title_buttons=False); h.pack_start(no); h.pack_end(ok); p.set_vexpand(True); v = Adw.ToolbarView(content=p); v.add_top_bar(h); d.set_child(v); d.set_content_height(min(130 + sum(len(fs) * 58 + 40 for _, fs in grupos), 640)); d.filas = [f for _, fs in grupos for f in fs]; d.present(ventana); return d


def hoja(pag):
    g = pag.hoja_px; w, h = min(g['w'], g['h']), max(g['w'], g['h']); i = next((k for k, (_, a, b) in enumerate(HOJAS) if abs(a - w) < 4 and abs(b - h) < 4), len(HOJAS)); propio = i == len(HOJAS)
    t = lista('Tamaño', [n for n, _, _ in HOJAS] + ([ 'El del documento (%.1f × %.1f cm)' % (w / CM, h / CM)] if propio else []), i); o = lista('Orientación', ('Vertical', 'Horizontal'), int(g['w'] > g['h']))
    ms = [num(n, g[k] / CM, 0, 12, .25, 2) for n, k in (('Arriba (cm)', 'top'), ('Abajo (cm)', 'bottom'), ('Izquierda (cm)', 'left'), ('Derecha (cm)', 'right'))]; c = Adw.ActionRow(title='Color de la página'); col = [pag.doc.color_pagina()]; raya = Punto(col[0]); raya.set_valign(Gtk.Align.CENTER)
    b = Gtk.MenuButton(child=raya, valign=Gtk.Align.CENTER, css_classes=['flat']); q = Gtk.Popover(); q.add_css_class('formato'); b.set_popover(q)
    def elige(x): q.popdown(); col[0] = None if x == 'FFFFFF' else x; raya.color = col[0]; raya.queue_draw()
    q.set_child(paleta_grande(elige, 'Sin color', pag.v)); c.add_suffix(b); c.set_activatable_widget(b)
    def al():
        a, z = (w, h) if t.get_selected() >= len(HOJAS) else HOJAS[t.get_selected()][1:]
        if o.get_selected(): a, z = z, a
        m = dict(zip(('top', 'bottom', 'left', 'right'), (x.get_value() * CM for x in ms)))
        if a - m['left'] - m['right'] < 100 or z - m['top'] - m['bottom'] < 100: pag.avisar('Los márgenes no dejan espacio para el texto'); return False
        pag.poner_hoja(a, z, m, col[0])
    return formulario(pag.get_root(), 'Configurar página', [(None, [t, o, c]), ('Márgenes', ms)], al)


def parrafo(pag, ed):
    P = ed.tag_de(ed.b.get_iter_at_offset(ed._sel()[0]), 'P'); e = P.efectivo if P else {}; x = P.clave if P else ''; auto = e.get('lineRule', 'auto') == 'auto'
    l = num('Interlineado (renglones)', e.get('line', 240) / 240 if auto else 1, .5, 5, .05, 2); a = num('Espacio antes (puntos)', e.get('before', 0) / 20, 0, 200, 1, 0); z = num('Espacio después (puntos)', e.get('after', 0) / 20, 0, 200, 1, 0)
    j, en, ap = palanca('Junto con el siguiente', 'keepNext' in x, 'No deja un título solo al final de la hoja'), palanca('Sin dividir entre hojas', 'keepLines' in x), palanca('Empezar en hoja nueva', 'pageBreakBefore' in x); ini = [f.get_value() for f in (l, a, z)] + [f.get_active() for f in (j, en, ap)]
    def al():
        k = {n: v for n, v, v0 in zip(('linea', 'antes', 'despues', 'junto', 'entero', 'aparte'), [f.get_value() for f in (l, a, z)] + [f.get_active() for f in (j, en, ap)], ini) if v != v0}
        if k: pag.parrafo(**k)
    return formulario(pag.get_root(), 'Párrafo', [('Espacio', [l, a, z]), ('Saltos', [j, en, ap])], al)


def enlace(pag, ed):
    a, z = ed._sel(); l = ed.enlace_en(a); url = l[2].url if l else ''
    if l and a == z: a, z = l[0], l[1]; ed.b.select_range(ed.b.get_iter_at_offset(a), ed.b.get_iter_at_offset(z))
    viejo = ed.b.get_text(ed.b.get_iter_at_offset(a), ed.b.get_iter_at_offset(z), False); simple = '￼' not in ed.b.get_slice(ed.b.get_iter_at_offset(a), ed.b.get_iter_at_offset(z), True) and '\n' not in viejo; t, u = campo('Texto', viejo), campo('Dirección (https://…)', url)
    def al():
        d = u.get_text().strip()
        if not d: u.grab_focus(); return False
        tx = t.get_text(); ed.enlace(d, (tx or d) if simple else None)
    d = formulario(pag.get_root(), 'Enlace', [(None, [t, u] if simple else [u])], al, 'Guardar'); GLib.idle_add(lambda: u.grab_focus() and False); return d


def tam_imagen(pag, ed):
    i = ed.imagen()
    if not i: return
    o = i[1]; w, h = o.tam; w0 = min(w, ed.ancho_util()); h0 = h * w0 / w; q = [False]; p = palanca('Conservar proporción', True)
    def par(otro, k):
        if p.get_active() and not q[0]: q[0] = True; otro.set_value(k()); q[0] = False
    a = num('Ancho (cm)', w0 / CM, .3, 60, .1, 2, lambda: par(b, lambda: a.get_value() * h0 / w0)); b = num('Alto (cm)', h0 / CM, .3, 60, .1, 2, lambda: par(a, lambda: b.get_value() * w0 / h0))
    return formulario(pag.get_root(), 'Tamaño de la imagen', [(None, [a, b, p])], lambda: ed.con_imagen(lambda n: M.medir(n, a.get_value() * CM, b.get_value() * CM)))


def descripcion(pag, ed):
    i = ed.imagen()
    if not i: return
    t = campo('Qué muestra la imagen', M.descripcion(i[1])); return formulario(pag.get_root(), 'Descripción para lectores de pantalla', [(None, [t])], lambda: ed.con_imagen(lambda n: M.describir(n, t.get_text().strip())), 'Guardar')


def contar(pag):
    def cuenta(t): return len([p for p in t.split() if any(c.isalnum() for c in p)]), len(t.replace('\n', '').replace('￼', '')), len([c for c in t if not c.isspace() and c != '￼'])
    ed = pag.celda or pag; a, z = ed._sel(); todo = cuenta(pag.todo_texto()); sel = cuenta(ed.b.get_text(ed.b.get_iter_at_offset(a), ed.b.get_iter_at_offset(z), False)) if a != z else None; g = Adw.PreferencesGroup(margin_top=12, margin_bottom=24, margin_start=18, margin_end=18)
    for n, i in (('Páginas', None), ('Palabras', 0), ('Caracteres', 1), ('Caracteres sin espacios', 2)):
        r = Adw.ActionRow(title=n); r.add_suffix(Gtk.Label(label='{:,}'.format(len(pag.paginas.hojas) or 1) if i is None else '{:,}'.format(todo[i]) if not sel else '{:,} de {:,}'.format(sel[i], todo[i]), css_classes=['numeric'])); g.add(r)
    v = Adw.ToolbarView(content=g); v.add_top_bar(Adw.HeaderBar()); d = Adw.Dialog(title='Contar palabras', child=v, content_width=340); d.present(pag.get_root()); return d


def simbolos(pag):
    f = Gtk.FlowBox(max_children_per_line=12, min_children_per_line=8, selection_mode=Gtk.SelectionMode.NONE, margin_start=12, margin_end=12, margin_bottom=12, valign=Gtk.Align.START); d = Adw.Dialog(title='Símbolos', content_width=460, content_height=420)
    for c in dict.fromkeys(SIMBOLOS): b = Gtk.Button(label=c, css_classes=['flat']); b.connect('clicked', lambda _, c=c: pag.escribir(c)); f.append(b)
    v = Adw.ToolbarView(content=Gtk.ScrolledWindow(child=f, vexpand=True)); v.add_top_bar(Adw.HeaderBar()); d.set_child(v); d.present(pag.get_root()); return d
