"""Genera las capturas del README con datos inventados. Uso: python3 herramientas/capturas.py CARPETA"""
import os, sys, tempfile
AQUI = os.path.dirname(os.path.dirname(os.path.realpath(__file__))); sys.path.insert(0, AQUI); os.environ['XDG_DATA_HOME'] = tempfile.mkdtemp()
import oficina as O
from comun import *
from gi.repository import Gio
salida = sys.argv[1]; os.makedirs(salida, exist_ok=True); app = O.App(Gio.ApplicationFlags.NON_UNIQUE); O.App.do_activate = lambda s: None


def word(v):
    v.nuevo('docx'); p = v.pag; b = p.b
    def e(t):
        for c in t: b.begin_user_action(); b.insert_at_cursor(c); b.end_user_action()
    p.estilo('title'); e('Huerto comunitario\n'); p.estilo('heading 1'); e('Objetivo\n'); e('Sembrar hortalizas en el parque y repartir la cosecha entre las familias que participan cada semana.\n'); p.estilo('heading 1'); e('Pendientes\n'); p.lista('casilla'); e('Comprar semillas\nPreparar la tierra\nInvitar a los vecinos\n\n'); p.estilo('heading 2'); e('Materiales\n'); p.lista('bullet'); e('Palas y guantes\nManguera\n\n'); p.palomear(4)
    i = b.get_start_iter().forward_search('repartir la cosecha', 0, None); b.select_range(*i); p.resaltar('yellow'); b.place_cursor(b.get_iter_at_line(2)[1]); p.ver_panel(True)


def excel(v):
    v.nuevo('xlsx'); p = v.pag; r = p.r
    for i, f in enumerate([['Mes', 'Ingresos', 'Gastos'], ['Enero', '$52,000', '$31,500'], ['Febrero', '$48,500', '$35,200'], ['Marzo', '$61,000', '$33,900'], ['Abril', '$58,300', '$40,100'], ['Mayo', '$66,700', '$38,400']], 1):
        for j, t in enumerate(f, 1): p.escribir((i, j), t)
    r.ir(1, 1); p.como_tabla(); r.ir(3, 2); p.insertar_grafica('barras'); r.graf = None; p.escribir((8, 1), 'Total'); p.escribir((8, 2), '=SUMA(B2:B6)'); p.escribir((8, 3), '=SUMA(C2:C6)'); r.ir(8, 2)


def powerpoint(v):
    v.nuevo('pptx'); p = v.pag; l = p.lz
    def t(i, x): l.sel = p.dia.shapes[i].shape_id; l.escribir(x); l.terminar()
    p.tematizar('Durazno'); t(0, 'Huerto comunitario'); t(1, 'Primer año'); p.agregar(5); t(0, 'Cómo empezamos')
    for i, (k, x) in enumerate((('roundRect', 'Tierra'), ('ellipse', 'Semillas'), ('star5', 'Cosecha'))):
        p.crear_figura(('forma', k), (90 + i * 300, 210), (270 + i * 300, 360)); p.pintar('fill', ('6C5FC7', '12876F', 'D9A400')[i]); p.pintar('line', None); t(-1, x) if i < 2 else None
        if i < 2: p.crear_figura(('linea', 'flecha'), (285 + i * 300, 285), (375 + i * 300, 285))
    l.sel = None; p.ir(1)


def inicio(a):
    Gtk.Settings.get_default().props.gtk_enable_animations = False; v = O.Ventana(app); v.present(); cola = [('word', word), ('excel', excel), ('powerpoint', powerpoint), ('guardado', lambda v: (word(v), v.tiempo_guardado()))]
    def foto(n):
        p = Gtk.WidgetPaintable.new(v); nodo = None
        while nodo is None: GLib.MainContext.default().iteration(False); s = Gtk.Snapshot.new(); p.snapshot(s, v.get_width(), v.get_height()); nodo = s.to_node()
        v.get_renderer().render_texture(nodo, None).save_to_png(os.path.join(salida, n + '.png')); v.pag.modificado = False; v.tabs.close_page(v.tabs.get_selected_page())
    def sig():
        if not cola: app.quit(); return False
        n, f = cola.pop(0); f(v); GLib.timeout_add(2500, lambda: (foto(n), GLib.timeout_add(700, sig)) and False); return False
    GLib.timeout_add(1200, sig)


app.connect('activate', inicio); app.run([])
