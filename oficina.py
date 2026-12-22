#!/usr/bin/python3
"""Oficina: documentos, hojas y presentaciones con la sencillez del Editor de texto de GNOME."""
import io, json, os, shutil, subprocess, sys, tempfile, threading, time, traceback, uuid
AQUI = os.path.dirname(os.path.realpath(__file__)); sys.path[:0] = [AQUI, os.path.join(AQUI, 'lib')]
from comun import *
import borradores, elegir, guardado, sistema
from gi.repository import Gio, GLib, Pango

ID = 'io.github.ulidevh.Oficina'
VERSION = '0.1'
PROYECTO = 'https://github.com/ulidevh/oficina'
DATOS = os.path.join(GLib.get_user_data_dir(), 'oficina')
OTROS = ('.doc', '.odt', '.rtf')          # se abren como documento nuevo
HOJAS_AJENAS = ('.ods', '.xls')          # las lee hojas_ajenas.py y se abren como hoja nueva
MODO_INTERFAZ = {
    'sistema': ('Del sistema', Adw.ColorScheme.DEFAULT),
    'claro': ('Claro', Adw.ColorScheme.FORCE_LIGHT),
    'oscuro': ('Oscuro', Adw.ColorScheme.FORCE_DARK),
}
ACENTOS = {
    'original': ('Predeterminado', None),
    'azul': ('Azul', ('3874BE', '154D93', '99C1F1')),
    'verde': ('Verde', ('2A7F64', '0B6247', '88D9BB')),
    'violeta': ('Violeta', ('7A63B8', '594298', 'CEBCFF')),
    'terracota': ('Terracota', ('B05839', '943C20', 'FFB199')),
    'rosa': ('Rosa', ('AF5282', '902D60', 'F6A9CD')),
    'grafito': ('Grafito', ('70727A', '454750', 'C5C7D0')),
}

CSS = '''
.documento, .documento text { background: transparent; }
.pagina-fondo { background: @view_bg_color; color: @view_fg_color; }
.tabla { border-top: 1px solid alpha(currentColor,.2); border-left: 1px solid alpha(currentColor,.2); margin: 4px 0; }
.tabla .celda { border-right: 1px solid alpha(currentColor,.2); border-bottom: 1px solid alpha(currentColor,.2); background: transparent; }
.tabla textview.celda > text { background: transparent; }
.tabla .celda:focus-within { box-shadow: inset 0 0 0 2px var(--accent-color); }
.tabla .fija { padding: 5px 7px; }
.tabla .rica { font-size: 1px; }
.tabla .celda.elegida { box-shadow: inset 0 0 0 200px alpha(var(--accent-bg-color), .2); }
.tabla .celda.elegida:focus-within { box-shadow: inset 0 0 0 2px var(--accent-color), inset 0 0 0 200px alpha(var(--accent-bg-color), .2); }
.tabla.sin-borde, .tabla.sin-borde .celda { border-color: alpha(currentColor,.08); border-style: dashed; }
.barra-formula { padding: 6px 12px; border-bottom: 1px solid alpha(currentColor,.1); }
.pie { padding: 3px 12px 3px 6px; border-top: 1px solid alpha(currentColor,.1); }
.pie button.hoja { padding: 2px 10px; min-height: 22px; font-weight: normal; }
.pie button { min-height: 22px; min-width: 22px; padding: 2px 4px; }
.elegido { background: alpha(currentColor,.1); }
.editor-celda { background: @view_bg_color; color: @view_fg_color; padding: 0 4px; box-shadow: 0 0 0 2px var(--accent-bg-color), 0 3px 8px alpha(black,.3); }
.formato button { min-height: 28px; min-width: 28px; padding: 2px 6px; font-weight: normal; }
.formato button.punto { padding: 2px; min-width: 24px; }
scrolledwindow.marco-flotante { background: none; }
.flotante { margin: 8px 12px 12px 12px; padding: 5px 7px; border-radius: 10px; background: @popover_bg_color; color: @popover_fg_color; box-shadow: 0 0 0 1px alpha(black,.06), 0 2px 8px alpha(black,.14); }
.flotante button { min-height: 28px; min-width: 24px; padding: 2px 5px; font-weight: normal; }
.flotante menubutton > button { padding: 2px 4px; }
.flotante button image, .en-tarjeta button image, .pie button image, headerbar menubutton image { -gtk-icon-size: 20px; }
.flotante menubutton arrow, .en-tarjeta menubutton arrow { -gtk-icon-source: -gtk-icontheme('oficina-flecha-symbolic'); -gtk-icon-size: 18px; min-width: 14px; margin: 0 -3px; }
.flotante separator { margin: 5px 4px; }
scrolledwindow.pildora { margin: 2px 10px 6px 10px; border-radius: 22px; background: mix(@window_bg_color, var(--accent-bg-color), .15); }
.en-tarjeta { padding: 4px 12px; }
.en-tarjeta button { min-height: 30px; min-width: 22px; padding: 2px 5px; font-weight: normal; }
.en-tarjeta menubutton > button { padding: 2px 4px; }
.en-tarjeta separator { margin: 7px 4px; }
.en-tarjeta button.flat:checked { background: alpha(var(--accent-bg-color), .25); }
.en-tarjeta .numero > button { border: 1px solid alpha(currentColor,.5); border-radius: 5px; min-width: 24px; min-height: 24px; margin: 3px 0; }
.escritorio { background: mix(@view_bg_color, var(--accent-bg-color), .035); }
.regla { background: mix(@view_bg_color, var(--accent-bg-color), .035); color: @view_fg_color; }
.panel-esquema { padding: 12px 8px 12px 14px; }
.esquema { background: none; }
.esquema row { border-radius: 16px; padding: 6px 12px; margin: 1px 0; }
.esquema row.nivel2 { opacity: .8; }
.esquema row.aqui { background: alpha(var(--accent-bg-color), .18); color: var(--accent-color); font-weight: 600; opacity: 1; }
.abre-esquema { margin: 10px; }
.nota { border-radius: 8px; }
.renglon-formula { padding: 0 22px; min-height: 32px; border-bottom: 1px solid alpha(currentColor,.1); }
.renglon-formula separator { margin: 7px 0; }
.renglon-formula text > placeholder { opacity: .45; }
.nombre-celda { color: alpha(currentColor,.65); }
.diapositivas { background: transparent; }
.diapositivas row { border-radius: 9px; margin: 3px 8px; padding: 5px; }
.texto-diapositiva, .texto-diapositiva text { background: transparent; }
.contexto-orto { padding: 10px 12px; }
.negro { background: black; }
.diapositivas row:selected { background: none; }
.diapositivas row .card { border-radius: 9px; }
.diapositivas row:selected .card { box-shadow: 0 0 0 3px var(--accent-bg-color); }
.inicio-app image { color: var(--accent-color); -gtk-icon-size: 20px; }
.mini-opcion { padding: 4px; }
.indice { margin: 4px 0; }
.indice-titulo { font-weight: bold; font-size: 1.25em; margin-bottom: 4px; }
.indice button { padding: 2px 4px; min-height: 0; font-weight: normal; }
'''


def colores(paleta, modo_oscuro):
    """Cada programa con su color: barra, selección, botones y encabezado de la ventana."""
    reglas = []
    for ext, (fuerte, claro, oscuro_) in paleta.items():
        clase = 'color-' + ext[1:]
        texto = oscuro_ if modo_oscuro else claro
        reglas.append(f'.{clase} {{ --accent-bg-color: #{fuerte}; --accent-fg-color: #ffffff; --accent-color: #{texto}; }}')
        reglas.append(f'window.{clase} headerbar, window.{clase} tabbar .box {{ background: mix(@window_bg_color, #{fuerte}, .06); }}')
    return '\n'.join(reglas)


def crear(ext, ruta=None, libro=None):
    """Página nueva o del archivo `ruta`; `libro` es una hoja ya leída en otro hilo."""
    if libro is not None:
        from hoja import Hoja
        return Hoja(ruta, libro)
    if ext in ('.docx',): from texto import Texto as C
    elif ext in ('.xlsx', '.xlsm'): from hoja import Hoja as C
    elif ext == '.pptx': from diapositivas import Diapositivas as C
    else: raise ValueError('No sé abrir archivos ' + (ext or 'sin extensión'))
    return C(ruta)


def corta(r): return r.replace(GLib.get_home_dir(), '~', 1) if r.startswith(GLib.get_home_dir()) else r


class Ventana(Adw.ApplicationWindow):
    cerrada = False

    def __init__(s, app):
        super().__init__(application=app, default_width=1180, default_height=780, title='Oficina'); s.app = app; s.set_size_request(360, 300)
        s.abrir_b = Adw.SplitButton(label='Abrir', tooltip_text=atajo('Abrir un archivo (Ctrl+O)'), action_name='win.abrir', dropdown_tooltip='Recientes')
        s.rec = Gtk.Popover(); s.rec.connect('show', lambda *_: s._recientes()); s.abrir_b.set_popover(s.rec)
        nuevo = Gio.Menu()
        for t, a in (('Documento', 'docx'), ('Hoja de cálculo', 'xlsx'), ('Presentación', 'pptx')): nuevo.append(t, "win.nuevo('%s')" % a)
        s.titulo = Adw.WindowTitle(title='Oficina')
        s.fb = Gtk.ToggleButton(label='Aa', tooltip_text='Mostrar u ocultar la barra de formato (F10)', visible=False, active=app.ajustes().get('barra', True), focus_on_click=False); s.fb.add_css_class('flat'); s.fb.connect('toggled', lambda *_: s._ver_barra())
        m = Gio.Menu(); a, b, c, d = (Gio.Menu() for _ in range(4))
        a.append('Guardar', 'win.guardar'); a.append('Guardar como…', 'win.guardar-como'); a.append('Guardado automático…', 'win.autoguardado'); a.append('Exportar a PDF…', 'win.pdf'); a.append('Imprimir…', 'win.imprimir')
        x = Gio.MenuItem.new('Exportar hoja a CSV…', 'hoja.csv')
        x.set_attribute_value('hidden-when', GLib.Variant('s', 'action-missing'))          # solo sale en hojas
        a.insert_item(4, x)
        x = Gio.MenuItem.new('Exportar libro a .ods…', 'hoja.ods')
        x.set_attribute_value('hidden-when', GLib.Variant('s', 'action-missing'))
        a.insert_item(5, x)
        b.append('Buscar…', 'win.buscar'); b.append('Presentar', 'win.presentar'); b.append('Acercar', 'win.acercar'); b.append('Alejar', 'win.alejar')
        c.append('Configuración…', 'win.configuracion')
        d.append('Atajos de teclado', 'win.atajos'); d.append('Acerca de Oficina', 'win.acerca')
        for x in (a, b, c, d): m.append_section(None, x)
        barra = Adw.HeaderBar(title_widget=s.titulo); barra.pack_start(s.abrir_b)
        barra.pack_start(Gtk.MenuButton(icon_name='oficina-nuevo-symbolic', tooltip_text='Nuevo', menu_model=nuevo))
        barra.pack_end(Gtk.MenuButton(icon_name='oficina-menu-symbolic', tooltip_text='Menú principal', menu_model=m, primary=True)); barra.pack_end(s.fb)
        s.tabs = Adw.TabView(); s.tabs.connect('close-page', s._cerrar_pagina); s.tabs.connect('notify::selected-page', lambda *_: s._cambio()); s.tabs.connect('create-window', lambda v: s.app.ventana().tabs)
        s.busca = Gtk.SearchEntry(hexpand=True, placeholder_text='Buscar'); s.busca.connect('search-changed', lambda e: s._buscar(0)); s.busca.connect('activate', lambda e: s._buscar(1)); s.busca.connect('next-match', lambda e: s._buscar(1)); s.busca.connect('previous-match', lambda e: s._buscar(-1))
        s.busca.connect('stop-search', lambda e: s.barra_b.set_search_mode(False))
        s.cuenta = Gtk.Label(css_classes=['dim-label', 'numeric']); s.mayus = Gtk.ToggleButton(label='Aa', tooltip_text='Distinguir mayúsculas', css_classes=['flat'], visible=False); s.palabra = Gtk.ToggleButton(label='“ ”', tooltip_text='Solo palabras completas', css_classes=['flat'], visible=False)
        s.cambia = Gtk.Entry(hexpand=True, placeholder_text='Reemplazar con'); s.cambia.connect('activate', lambda *_: s._reemplazar(False)); uno, todos = Gtk.Button(label='Reemplazar'), Gtk.Button(label='Todos'); uno.connect('clicked', lambda *_: s._reemplazar(False)); todos.connect('clicked', lambda *_: s._reemplazar(True))
        s.fila_r = caja(s.cambia, uno, todos, visible=False); s.ver_r = boton('oficina-reemplazar-symbolic', 'Reemplazar (Ctrl+H)', palanca=True); s.ver_r.connect('toggled', lambda b: s.fila_r.set_visible(b.get_active() and b.get_visible()))
        for b_ in (s.mayus, s.palabra): b_.connect('toggled', lambda *_: s._buscar(0))
        s.barra_b = Gtk.SearchBar(child=Adw.Clamp(child=caja(caja(s.busca, s.cuenta, s.mayus, s.palabra, boton('oficina-subir-symbolic', 'Anterior', lambda: s._buscar(-1)), boton('oficina-bajar-symbolic', 'Siguiente', lambda: s._buscar(1)), s.ver_r), s.fila_r, vertical=True), maximum_size=520))
        s.barra_b.connect('notify::search-mode-enabled', lambda *_: None if s.barra_b.get_search_mode() or not s.pag else (s.pag.limpiar_busqueda(), s.pag.enfocar()))
        ini = caja(vertical=True, esp=10, halign=Gtk.Align.CENTER)
        for t, ic, e in (('Documento', 'oficina-documento-symbolic', 'docx'), ('Hoja de cálculo', 'oficina-hoja-symbolic', 'xlsx'), ('Presentación', 'oficina-presentar-symbolic', 'pptx')):
            b_ = Gtk.Button(child=Adw.ButtonContent(icon_name=ic, label=t, halign=Gtk.Align.START), action_name='win.nuevo', action_target=GLib.Variant('s', e), width_request=220); b_.add_css_class('flat'); b_.add_css_class('inicio-app'); b_.add_css_class('color-' + e); ini.append(b_)
        s.pila = Gtk.Stack(); s.pila.add_css_class('pagina-fondo'); s.pila.add_named(Adw.StatusPage(title='Empieza algo', description='o arrastra aquí un archivo', child=ini), 'inicio'); s.pila.add_named(s.tabs, 'tabs')
        tb = Adw.ToolbarView(top_bar_style=Adw.ToolbarStyle.FLAT); tb.add_top_bar(barra); tb.add_top_bar(Adw.TabBar(view=s.tabs)); tb.add_top_bar(s.barra_b)
        s.avisos = Adw.ToastOverlay(child=s.pila); tb.set_content(s.avisos); s.set_content(tb)
        for n, f in {'abrir': s.abrir, 'guardar': s.guardar, 'guardar-como': s.guardar_como, 'autoguardado': s.tiempo_guardado, 'pdf': s.pdf, 'imprimir': s.imprimir, 'buscar': s.abrir_busqueda, 'reemplazar': lambda: s.abrir_busqueda(True), 'deshacer': lambda: s.pag and s.pag.deshacer(), 'rehacer': lambda: s.pag and s.pag.rehacer(), 'cerrar': s.cerrar_pestana,
                     'acercar': lambda: s.pag and s.pag.zoom(1), 'alejar': lambda: s.pag and s.pag.zoom(-1), 'zoom0': lambda: s.pag and s.pag.zoom(0), 'presentar': s.presentar, 'atajos': s.atajos, 'acerca': s.acerca, 'configuracion': s.configuracion, 'formato': lambda: s.pag and s.fb.set_active(not s.fb.get_active()),
                     'ventana': lambda: s.app.ventana().present(), 'nueva-pestana': lambda: s.nuevo((s.pag.ext if s.pag else '.docx')[1:]), **{'f-' + k: (lambda k=k: s.pag and s.pag.tecla(k)) for k in ('b', 'i', 'u', 'mas', 'menos', 'estilo0', 'estilo1', 'estilo2', 'estilo3')}}.items():
            x = Gio.SimpleAction.new(n, None); x.connect('activate', lambda *_, f=f: f()); s.add_action(x)
        x = Gio.SimpleAction.new('nuevo', GLib.VariantType('s')); x.connect('activate', lambda a, v: s.nuevo(v.get_string())); s.add_action(x)
        t = Gtk.DropTarget.new(Gdk.FileList, Gdk.DragAction.COPY); t.connect('drop', lambda t, v, x, y: s.soltar([f.get_path() for f in v.get_files()])); s.add_controller(t)
        e = Gtk.EventControllerLegacy(propagation_phase=Gtk.PropagationPhase.CAPTURE); e.connect('event', lambda c, _: s.app.toque(c.get_current_event())); s.add_controller(e)
        s.connect('close-request', s._cerrar_ventana); s._cambio()

    # ----- páginas -----
    @property
    def pag(s): p = s.tabs.get_selected_page(); return p.get_child() if p else None

    def paginas(s): return [s.tabs.get_nth_page(i) for i in range(s.tabs.get_n_pages())]

    def avisar(s, t): s.avisos.add_toast(Adw.Toast(title=GLib.markup_escape_text(t), timeout=5))

    def agregar(s, p, ruta=None, nombre=None):
        p.ruta, p.sello, p.propuesto, p.avisado = ruta, s._sello(ruta), nombre, False; p.avisar = s._avisar_de(p); p.pedir_imagen = lambda: p.get_root().pedir_imagen(); p.pedir_enlace = lambda: p.get_root().pedir_enlace(); p.ver_barra(s.fb.get_active())
        s._preparar(p)
        p._auto = 0; p.pausa = False; p.tardo = 0; p.hora = None; t = s.tabs.append(p); p.connect('notify::modificado', lambda p, _: (p.get_root()._titulos() if isinstance(p.get_root(), Ventana) else None, s.app.programar(p), s.app.vigilar(p))); s.tabs.set_selected_page(t); s._titulos(); GLib.idle_add(lambda: p.enfocar() and False); return p

    @staticmethod
    def _avisar_de(p): return lambda t: p.get_root().avisar(t) if p.get_root() else None

    @staticmethod
    def _preparar(p):
        """Lo que la ventana anota en cada página para guardar en otro hilo y para las copias de respaldo."""
        p.trabajo = None                 # 'guardar' o 'borrador' mientras otro hilo escribe
        p.luego = {}                     # lo que espera a que termine
        p.clave = uuid.uuid4().hex       # nombre de su copia de respaldo
        p.respaldo, p.con_copia, p.tocada, p.tardo_copia = 0, False, 0, 0
        p._vigila, p._falla_copia = 0, False
        p.origen, p.sello_origen, p.riesgos_origen = None, None, []      # de un archivo recuperado
        if isinstance(getattr(p, 'b', None), Gtk.TextBuffer):
            p.b.connect('changed', lambda _: setattr(p, 'tocada', time.monotonic()))

    _sello = staticmethod(guardado.sello)

    def _nombre(s, p): return os.path.basename(p.ruta) if p.ruta else (p.propuesto or {'.docx': 'Documento nuevo', '.xlsx': 'Hoja nueva', '.pptx': 'Presentación nueva'}[p.ext])

    def _titulos(s):
        for t in s.paginas():
            p = t.get_child(); t.set_title(('• ' if p.modificado or p.trabajo == 'guardar' else '') + s._nombre(p))
        p = s.pag
        s.titulo.set_title((('• ' if p.modificado or p.trabajo == 'guardar' else '') + s._nombre(p)) if p else 'Oficina'); s.titulo.set_subtitle('Guardando…' if p and p.trabajo == 'guardar' else 'Recuperado · Sin guardar' if p and p.origen else corta(os.path.dirname(p.ruta)) + (' · Guardado a las ' + p.hora if p.hora and not p.modificado else '') if p and p.ruta else 'Sin guardar' if p else ''); s.set_title(s._nombre(p) if p else 'Oficina')

    def _cambio(s):
        p = s.pag; s.pila.set_visible_child_name('tabs' if p else 'inicio'); s.fb.set_visible(bool(p)); s._titulos()
        for e in COLOR: (s.add_css_class if p and p.ext == e else s.remove_css_class)('color-' + e[1:])
        for n in ('guardar', 'guardar-como', 'pdf', 'imprimir', 'buscar', 'acercar', 'alejar', 'deshacer', 'rehacer', 'formato'): s.lookup_action(n).set_enabled(bool(p))
        s.lookup_action('presentar').set_enabled(bool(p) and p.ext == '.pptx')
        s.lookup_action('reemplazar').set_enabled(hasattr(p, 'reemplazar'))
        s._controles_busqueda()
        for n in ('doc', 'hoja', 'dia'): s.insert_action_group(n, p.grupos.get(n) if p else None)
        if p: GLib.idle_add(lambda: (p.enfocar() if p.get_root() else None) and False)

    def nuevo(s, e):
        try: s.agregar(crear('.' + e))
        except ImportError: s.avisar('Las presentaciones todavía no están listas')

    # ----- abrir -----
    def abrir(s):
        carpeta = os.path.dirname(s.pag.ruta) if s.pag and s.pag.ruta else None
        elegir.abrir(s, 'Abrir', ('Documentos, hojas y presentaciones', ['docx', 'xlsx', 'xlsm', 'pptx', 'csv', *(x[1:] for x in (*HOJAS_AJENAS, *OTROS))]),
                     lambda rutas: [s.abrir_ruta(r) for r in rutas], carpeta, varios=True)

    def abrir_ruta(s, ruta):
        if not ruta: return s.avisar('Solo se abren archivos de este equipo')
        ruta = os.path.abspath(ruta); ext = os.path.splitext(ruta)[1].lower()
        for w in s.app.get_windows():
            for t in (w.paginas() if isinstance(w, Ventana) else []):
                if t.get_child().ruta and os.path.realpath(t.get_child().ruta) == os.path.realpath(ruta): w.tabs.set_selected_page(t); w.present(); return
        if ext in OTROS: return s._abrir_otro(ruta, os.path.basename(ruta))
        if ext == '.csv': return s._abrir_csv(ruta)
        if ext in HOJAS_AJENAS: return s._abrir_ajena(ruta)
        real = os.path.realpath(ruta)
        if real in s.app.abriendo: return
        s.app.abriendo.add(real)
        sello = s._sello(ruta)          # de antes de leer: si cambia mientras se lee, se nota al guardar

        def bien(v, p):
            s.app.abriendo.discard(real)
            v.agregar(p, ruta)
            p.sello = sello
            s.app.recordar(ruta)

        def mal(v, e):
            s.app.abriendo.discard(real)
            v.avisar(s._por_que_no_abre(e, os.path.basename(ruta)))
        s._leer(ext, ruta, os.path.basename(ruta), bien, mal)

    @staticmethod
    def _por_que_no_abre(e, nombre):
        if isinstance(e, ValueError) and 'No sé' in str(e): return str(e)
        if isinstance(e, FileNotFoundError): return 'Ya no existe «%s»' % nombre
        if isinstance(e, PermissionError): return 'No tienes permiso para abrir «%s»' % nombre
        if not isinstance(e, ValueError): traceback.print_exception(e)
        return 'No se pudo abrir «%s»: el archivo está dañado o tiene contraseña' % nombre

    def _leer(s, ext, ruta, nombre, bien, mal):
        """Arma la página de un archivo y llama bien(ventana, página) o mal(ventana, error). Las hojas grandes se leen en otro hilo."""
        if ext not in ('.xlsx', '.xlsm') or not guardado.es_grande(ruta):
            try: p = crear(ext, ruta)
            except Exception as e: return mal(s, e)
            return bien(s, p)
        from libro import Libro
        s._leer_aparte(ext, ruta, nombre, lambda: Libro(ruta), bien, mal)

    def _leer_aparte(s, ext, ruta, nombre, leer, bien, mal, avisar=True):
        """Como `_leer`, con el libro que da leer() en otro hilo."""
        aviso = Adw.Toast(timeout=0, custom_title=caja(Gtk.Spinner(spinning=True), Gtk.Label(label='Abriendo «%s»…' % nombre, ellipsize=Pango.EllipsizeMode.MIDDLE), esp=10))
        if avisar: s.avisos.add_toast(aviso)

        def fin(libro, error):
            aviso.dismiss()
            v = s.app.ventana() if s.cerrada else s          # la cerraron mientras se leía
            if error is None:
                try: p = crear(ext, ruta, libro)
                except Exception as e: error = e
            if error is not None: return mal(v, error)
            bien(v, p)
        guardado.en_otro_hilo(leer, fin)

    def _abrir_csv(s, ruta):
        """El CSV se abre como hoja nueva sin ruta: guardar pregunta dónde y no pisa el original."""
        import csv_oficina
        nombre = os.path.basename(ruta)
        try:
            libro = csv_oficina.leer(ruta)
            p = crear('.xlsx', libro)
        except FileNotFoundError: return s.avisar('Ya no existe «%s»' % nombre)
        except PermissionError: return s.avisar('No tienes permiso para abrir «%s»' % nombre)
        except ValueError as e: return s.avisar(str(e))
        except Exception:
            traceback.print_exc()
            return s.avisar('No se pudo abrir «%s»' % nombre)
        s.agregar(p, None, os.path.splitext(nombre)[0] + '.xlsx')
        p.modificado = True
        for t in libro.avisos: s.avisar(t)

    def _abrir_ajena(s, ruta):
        """Una hoja .ods o .xls se abre como hoja nueva sin ruta, igual que un CSV."""
        import hojas_ajenas
        from libro import Libro
        nombre, real = os.path.basename(ruta), os.path.realpath(ruta)
        if real in s.app.abriendo: return
        s.app.abriendo.add(real)

        def bien(v, p):
            s.app.abriendo.discard(real)
            v.agregar(p, None, os.path.splitext(nombre)[0] + '.xlsx')
            p.modificado = True
            for t in p.l.w.avisos: v.avisar(t)

        def mal(v, e):
            s.app.abriendo.discard(real)
            if not isinstance(e, ValueError): return v.avisar(s._por_que_no_abre(e, nombre))
            if e.__cause__: traceback.print_exception(e.__cause__)
            v.avisar(str(e))
        tarda = os.path.exists(ruta) and os.path.getsize(ruta) > 100_000
        s._leer_aparte('.xlsx', None, nombre, lambda: Libro(hojas_ajenas.leer(ruta)), bien, mal, tarda)

    def exportar_ods(s):
        """Guarda todo el libro como .ods. La página sigue siendo la misma, con su archivo."""
        p = s.pag
        p.confirmar()

        def fin(destino, faltan, error):
            v = s._ventana(p)
            if isinstance(error, OSError): return v.avisar('No se pudo guardar: ' + (error.strerror or str(error)))
            if error:
                traceback.print_exception(error)
                return v.avisar('No se pudo exportar a .ods (%s)' % type(error).__name__)
            v.avisar('Se exportó el libro a «%s»' % os.path.basename(destino))
            for t in faltan: v.avisar(t)

        def aqui(destino):
            try: fin(destino, p.a_ods(destino), None)
            except Exception as e: fin(destino, [], e)

        def escribir(destino):
            try: foto = guardado.foto(p, 'libro.xlsx')          # solo si es grande
            except Exception as e: return fin(destino, [], e)
            if foto is None: return aqui(destino)
            import ods_escribir
            s.avisar('Exportando «%s»…' % os.path.basename(destino))
            guardado.en_otro_hilo(lambda: ods_escribir.de_foto(foto, destino),
                                  lambda r, e: aqui(destino) if isinstance(e, guardado.SoloAqui) else fin(destino, r, e), esperar=True)
        s._elegir(os.path.splitext(s._nombre(p))[0] + '.ods', '.ods', escribir, p)

    def exportar_csv(s):
        """Guarda la hoja activa como CSV; avisa que las demás no van."""
        p = s.pag
        p.confirmar()
        hojas = len(p.l.w.worksheets)

        def escribir(destino):
            try: faltan = p.a_csv(destino)
            except ValueError as e: return s.avisar(str(e))
            except OSError as e: return s.avisar('No se pudo guardar: ' + (e.strerror or str(e)))
            s.avisar('Se guardó solo la hoja «%s» en «%s»' % (p.h.title, os.path.basename(destino)) + (' (%d fórmulas sin resultado)' % faltan if faltan else ''))

        def elegir(r='si'):
            b = os.path.splitext(s._nombre(p))[0]
            if r == 'si': s._elegir(b + (' - ' + p.h.title if hojas > 1 else '') + '.csv', '.csv', escribir, p)
        if hojas == 1: return elegir()
        return s._preguntar('Solo se exporta «%s»' % p.h.title, 'Un CSV guarda una sola hoja, con los valores y sin formato ni fórmulas. Para otra hoja, ábrela y exporta de nuevo.', [('si', 'Exportar…', 1)], elegir)

    def _abrir_otro(s, ruta, nombre):
        """Abre .doc, .odt y .rtf en otro hilo, como documento nuevo sin ruta: guardar pregunta dónde y no pisa el original."""
        import convertir
        s.avisar('Convirtiendo «%s»…' % nombre)

        def fin(r, error):
            v = s.app.ventana() if s.cerrada else s          # la cerraron mientras se leía
            if error is None:
                try: p = crear('.docx', io.BytesIO(r[0]))
                except Exception as e: error = e
            if isinstance(error, convertir.NoSeAbre): return v.avisar('No se pudo abrir «%s». %s' % (nombre, error))
            if error is not None: return v.avisar(s._por_que_no_abre(error, nombre))
            v.agregar(p, None, os.path.splitext(nombre)[0] + '.docx')
            p.modificado = True
            v._no_se_conserva('Algunas cosas no se conservaron', 'Al abrir «%s» no se pudo conservar:' % nombre, r[1])
        guardado.en_otro_hilo(lambda: convertir.abrir(ruta), fin)

    def _no_se_conserva(s, titulo, texto, perdidas):
        if not perdidas: return
        d = Adw.AlertDialog(heading=titulo, body=texto + '\n\n• ' + '\n• '.join(perdidas))
        d.add_response('no', 'Entendido')
        d.present(s)

    def _recientes(s):
        l = Gtk.ListBox(selection_mode=Gtk.SelectionMode.NONE); l.add_css_class('navigation-sidebar'); rs = s.app.recientes(); l.set_placeholder(Gtk.Label(label='Sin archivos recientes', margin_top=18, margin_bottom=18))
        for r in rs:
            a, b = Gtk.Label(label=os.path.basename(r), xalign=0, ellipsize=Pango.EllipsizeMode.MIDDLE), Gtk.Label(label=corta(os.path.dirname(r)), xalign=0, ellipsize=Pango.EllipsizeMode.START); b.add_css_class('caption'); b.add_css_class('dim-label')
            f = Gtk.ListBoxRow(child=caja(a, b, vertical=True, esp=1)); f.ruta = r; l.append(f)
        l.connect('row-activated', lambda l, f: (s.rec.popdown(), s.abrir_ruta(f.ruta))); s.rec.set_child(Gtk.ScrolledWindow(child=l, hscrollbar_policy=Gtk.PolicyType.NEVER, propagate_natural_height=True, max_content_height=420, width_request=300))

    # ----- guardar -----
    def guardar(s, al=None, p=None):
        p = p or s.pag
        if not p: return
        p.confirmar()
        if p.trabajo: p.luego['guardar', al] = lambda: s._ventana(p).guardar(al, p); return
        if not p.ruta: return s._guardar_recuperado(al, p) if p.origen else s.guardar_como(al, p)
        if p.sello and s._sello(p.ruta) != p.sello and s._sello(p.ruta):
            return s._preguntar('El archivo cambió en el disco', 'Otro programa modificó «%s» después de abrirlo aquí. Si guardas, esos cambios se pierden.' % s._nombre(p), [('como', 'Guardar como…', 0), ('si', 'Reemplazar', 2)],
                                lambda r: s.guardar_como(al, p) if r == 'como' else s._escribir(p, p.ruta, al) if r == 'si' else None)
        r = p.riesgos()
        if r and not p.avisado:
            return s._preguntar('Algunas cosas no se conservan', 'Este archivo tiene contenido que Oficina no puede guardar:\n\n• ' + '\n• '.join(r) + '\n\nGuarda una copia para no perderlo en el original.',
                                [('si', 'Guardar de todos modos', 2), ('como', 'Guardar una copia…', 1)], lambda x: s.guardar_como(al, p, True) if x == 'como' else (setattr(p, 'avisado', True), s._escribir(p, p.ruta, al)) if x == 'si' else None)
        s._escribir(p, p.ruta, al)

    def _preguntar(s, t, c, rs, al):
        d = Adw.AlertDialog(heading=t, body=c); d.add_response('no', 'Cancelar'); d.set_close_response('no')
        for k, e, n in rs:
            d.add_response(k, e)
            if n: d.set_response_appearance(k, Adw.ResponseAppearance.SUGGESTED if n == 1 else Adw.ResponseAppearance.DESTRUCTIVE)
        d.connect('response', lambda d, r: al(r)); d.present(s); return d

    def _guardar_recuperado(s, al, p):
        """Lo recuperado de un cierre anormal solo reemplaza a su archivo si el usuario lo decide aquí."""
        if not os.path.exists(p.origen): return s.guardar_como(al, p)
        t = 'Esto se recuperó de un cierre inesperado. El archivo original sigue como estaba en «%s».' % corta(p.origen)
        if s._sello(p.origen) != p.sello_origen: t += '\n\nEse archivo cambió después de abrirlo; si lo reemplazas, esos cambios se pierden.'
        if p.riesgos_origen: t += '\n\nEl original tiene contenido que no está en lo recuperado:\n\n• ' + '\n• '.join(p.riesgos_origen)
        s._preguntar('¿Reemplazar el original?', t, [('si', 'Reemplazar', 2), ('como', 'Guardar como…', 1)],
                     lambda r: s.guardar_como(al, p) if r == 'como' else s._escribir(p, p.origen, al) if r == 'si' else None)

    def _ventana(s, p):
        """La ventana donde está ahora la página: se pudo mover mientras otro hilo escribía."""
        v = p.get_root()
        return v if isinstance(v, Ventana) else s

    def _escribir(s, p, ruta, al=None):
        if p.trabajo: p.luego['escribir', ruta, al] = lambda: s._ventana(p)._escribir(p, ruta, al); return

        def bien():
            p.pausa = False
            s.app.recordar(ruta)
            s._ventana(p)._titulos()
            if al: al()

        def mal(e):
            v = s._ventana(p)
            if isinstance(e, guardado.CambioEnDisco):
                if ruta == p.ruta: v.guardar(al, p)          # pregunta qué hacer
                else: v.avisar('«%s» cambió mientras se guardaba. Guárdalo otra vez' % os.path.basename(ruta))
            elif isinstance(e, PermissionError): v.avisar('No tienes permiso para guardar ahí; usa «Guardar como»')
            elif isinstance(e, OSError): v.avisar('No se pudo guardar: ' + (e.strerror or str(e)))
            else: traceback.print_exception(e); v.avisar('No se pudo guardar (%s). El archivo anterior sigue intacto.' % type(e).__name__)
        s._grabar(p, ruta, bien, mal)

    def _grabar(s, p, ruta, bien, mal):
        """Guarda la página en `ruta`. Las hojas grandes se congelan aquí y se escriben en otro hilo."""
        antes, t = s._sello(ruta), time.monotonic()
        try:
            foto = guardado.foto(p, ruta)
            if foto is None: p.guardar(ruta)
        except Exception as e: return mal(e)
        p.tardo = time.monotonic() - t

        def guardada(sello):
            p.ruta, p.sello, p.hora, p.origen = ruta, sello, time.strftime('%H:%M'), None
            s.app.quitar_copia(p)
        if foto is None:
            guardada(s._sello(ruta))
            p.modificado = False
            return bien()

        def comprobar():
            if guardado.sello(ruta) != antes: raise guardado.CambioEnDisco()

        def escribir():
            guardar_atomico(ruta, lambda f: (foto.escribir(f), comprobar()))
            return guardado.sello(ruta)

        def fin(sello, error):
            p.trabajo = None
            if isinstance(error, guardado.SoloAqui):
                try:
                    comprobar()
                    t = time.monotonic()
                    p.guardar(ruta)
                    p.tardo, sello, error = time.monotonic() - t, guardado.sello(ruta), None
                    p.modificado = False
                except Exception as e: error = e
            if error is None:
                guardada(sello)
                bien()
                s.app.programar(p)          # lo que se cambió mientras se escribía
            else:
                p.modificado = True
                mal(error)
            s._sigue(p)
        p.trabajo = 'guardar'
        p.modificado = False                # lo que cambie desde aquí ya no va en la foto
        s._ventana(p)._titulos()
        guardado.en_otro_hilo(escribir, fin, esperar=True)

    def _sigue(s, p):
        """Atiende lo que esperaba a que el otro hilo terminara."""
        s._ventana(p)._titulos()
        espera, p.luego = p.luego, {}
        for f in espera.values(): f()

    def autoguardar(s, p):
        """Guarda sin preguntar. Si hay algo que decidir, avisa una vez y espera a que se guarde a mano."""
        def alto(t): p.pausa = True; s._ventana(p).avisar('Guardado automático en pausa en «%s»: %s' % (s._nombre(p), t))
        if s._sello(p.ruta) != p.sello: return alto('el archivo cambió o se movió. Guárdalo con ' + atajo('Ctrl+S'))
        if p.riesgos() and not p.avisado: return alto('tiene contenido que se perdería. Revísalo con ' + atajo('Ctrl+S'))

        def mal(e):
            if isinstance(e, guardado.CambioEnDisco): return alto('el archivo cambió o se movió. Guárdalo con ' + atajo('Ctrl+S'))
            traceback.print_exception(e)
            alto(getattr(e, 'strerror', None) or 'no se pudo guardar')
        s._grabar(p, p.ruta, s._titulos, mal)

    def respaldar(s, p):
        """Deja una copia para recuperarla si la app se cierra de golpe. No cambia la página: ni su archivo, ni su estado, ni su título."""
        nombre = s._nombre(p)
        ext = '.xlsm' if nombre.lower().endswith('.xlsm') else p.ext
        datos = {'nombre': nombre if p.ruta or p.propuesto else None, 'ruta': p.ruta or p.origen, 'sello': p.sello if p.ruta else p.sello_origen,
                 'riesgos': list(p.riesgos()) if p.ruta else p.riesgos_origen}
        t = p.respaldo = time.monotonic()

        def fin(_, error):
            p.trabajo = None
            if isinstance(error, guardado.SoloAqui):
                try: guardar(p.guardar)
                except Exception as e: error = e
                else: error = None
            if error is None: p.con_copia, p._falla_copia = True, False
            else:
                traceback.print_exception(error)
                if not p._falla_copia: s._ventana(p).avisar('No se pudo hacer la copia de respaldo de «%s»: guárdalo para no perderlo' % nombre)
                p._falla_copia = True
            s._sigue(p)
        try:
            guardar = s.app.borradores.preparar(p.clave, ext, datos)
            foto = guardado.foto(p, 'copia' + ext)
            if foto is None: guardar(p.guardar)
        except Exception as e: return fin(None, e)
        finally: p.tardo_copia = time.monotonic() - t
        if foto is None: return fin(None, None)
        p.trabajo = 'borrador'
        guardado.en_otro_hilo(lambda: guardar(lambda f: guardar_atomico(f, foto.escribir)), fin, esperar=True)

    # ----- recuperar -----
    def ofrecer_borradores(s, bs):
        """Pregunta qué hacer con las copias de un cierre anormal. Lo que no se elige se conserva."""
        filas = []
        g = Adw.PreferencesGroup()
        for b in bs:
            f = Adw.SwitchRow(title=GLib.markup_escape_text(s._nombre_copia(b)), active=True)
            cuando = time.strftime('%d/%m/%Y a las %H:%M', time.localtime(b.hora))
            f.set_subtitle(GLib.markup_escape_text('Copia del %s\n%s' % (cuando, 'De ' + corta(b.ruta) if b.ruta else 'Nunca se guardó con nombre')))
            g.add(f)
            filas.append((f, b))
        d = Adw.AlertDialog(heading='Oficina se cerró sin guardar',
                            body='Estas copias tienen cambios que no se guardaron. Recuperarlas no toca los archivos originales. Lo que apagues se conserva para la próxima vez.')
        d.set_extra_child(Gtk.ScrolledWindow(child=g, hscrollbar_policy=Gtk.PolicyType.NEVER, propagate_natural_height=True, max_content_height=300))
        if hasattr(d, 'set_prefer_wide_layout'): d.set_prefer_wide_layout(True)          # libadwaita 1.6
        d.filas = [f for f, _ in filas]
        for k, t in (('no', 'Más tarde'), ('tirar', 'Descartar'), ('si', 'Recuperar')): d.add_response(k, t)
        d.set_close_response('no')
        d.set_default_response('si')
        d.set_response_appearance('tirar', Adw.ResponseAppearance.DESTRUCTIVE)
        d.set_response_appearance('si', Adw.ResponseAppearance.SUGGESTED)

        def activas(*_):
            for k in ('tirar', 'si'): d.set_response_enabled(k, any(f.get_active() for f, _ in filas))
        for f, _ in filas: f.connect('notify::active', activas)

        def listo(_, r):
            for f, b in filas:
                if r == 'no' or not f.get_active(): continue
                if r == 'si': s.recuperar(b)
                else: s.app.borradores.descartar(b)
        d.connect('response', listo)
        d.present(s)
        return d

    @staticmethod
    def _nombre_copia(b): return b.nombre or {'.docx': 'Documento nuevo', '.pptx': 'Presentación nueva'}.get(b.ext, 'Hoja nueva')

    def recuperar(s, b):
        """Abre una copia como página sin guardar. Si no se puede, la conserva."""
        nombre = s._nombre_copia(b)

        def bien(v, p):
            v.agregar(p, None, b.nombre)
            p.origen, p.sello_origen, p.riesgos_origen = b.ruta, b.sello, b.riesgos
            try: s.app.borradores.adoptar(b)
            except OSError: traceback.print_exc()          # se queda donde estaba; esta sesión hará otra
            else: p.clave, p.con_copia = b.clave, True
            p.modificado = True
            v._titulos()

        def mal(v, e):
            traceback.print_exception(e)
            v._preguntar('No se pudo recuperar «%s»' % nombre, 'La copia no se borró. Está en:\n\n%s' % corta(b.archivo), [], lambda r: None).set_response_label('no', 'Entendido')
        s._leer(b.ext, b.archivo, nombre, bien, mal)

    def tiempo_guardado(s):
        a = s.app; on, seg = a.auto(); enmin = seg >= 60 and seg % 60 == 0; g = Adw.PreferencesGroup(description='Se guardan solos los archivos que ya tienen nombre. Los nuevos, desde la primera vez que los guardes; antes de eso, y si lo apagas, solo se hace una copia de respaldo por si la app se cierra de golpe.')
        sw = Adw.SwitchRow(title='Guardar automáticamente', active=on); n = Adw.SpinRow.new_with_range(1, 60, 1); n.set_title('Guardar cada'); u = Adw.ComboRow(title='Unidad', model=Gtk.StringList.new(['segundos', 'minutos']))
        def limites(): m = u.get_selected() == 1; x = n.get_adjustment(); x.set_lower(1 if m else 5); x.set_upper(60 if m else 300); x.set_step_increment(1 if m else 5)
        def cambia(*_): limites(); n.set_sensitive(sw.get_active()); u.set_sensitive(sw.get_active()); a.poner_auto(sw.get_active(), int(n.get_value()) * (60 if u.get_selected() else 1))
        u.set_selected(1 if enmin else 0); limites(); n.set_value(seg // 60 if enmin else seg); n.set_sensitive(on); u.set_sensitive(on); sw.connect('notify::active', cambia); n.connect('notify::value', cambia); u.connect('notify::selected', cambia)
        for x in (sw, n, u): g.add(x)
        p = Adw.PreferencesPage(); p.add(g); d = Adw.PreferencesDialog(title='Guardado automático', content_width=420, content_height=340); d.add(p); d.filas = sw, n, u; d.present(s); return d

    def _elegir(s, nombre, ext, al, p):
        carpeta = os.path.dirname(p.ruta or p.origen or '')
        if not os.path.isdir(carpeta): carpeta = GLib.get_user_special_dir(GLib.UserDirectory.DIRECTORY_DOCUMENTS)
        def listo(f):
            if not f: return s.avisar('Elige una carpeta de este equipo')
            if os.path.splitext(f)[1].lower() != ext:
                f += ext
                if os.path.exists(f): return s._preguntar('Ya existe «%s»' % os.path.basename(f), '¿Quieres reemplazarlo?', [('si', 'Reemplazar', 2)], lambda r: al(f) if r == 'si' else None)
            al(f)
        return elegir.guardar(s, 'Guardar como', nombre, listo, carpeta)

    def guardar_como(s, al=None, p=None, copia=False):
        p = p or s.pag; p.confirmar(); b, e = os.path.splitext(s._nombre(p)) if p.ruta or p.propuesto else (p.nombre, ''); e = e if e.lower() in ('.xlsm', p.ext) else p.ext
        s._elegir(b + (' (copia)' if copia else '') + e, e.lower(), lambda f: s._escribir(p, f, al), p)

    def _a_pdf(s, p, al):
        """Deja la página como PDF en un archivo temporal y llama al(ruta); si algo falla o se cancela, lo dice aquí.
        Lo largo se hace por partes, con el avance a la vista: mientras tanto la ventana responde pero no deja editar."""
        p.confirmar()
        t = tempfile.mkdtemp(prefix='oficina-'); f = os.path.join(t, 'doc.pdf')
        dialogo = None
        apagadas = [a for a in s.list_actions() if s.get_action_enabled(a)]

        def acabar(error=None, cancelado=False):
            if dialogo:
                for a in apagadas: s.lookup_action(a).set_enabled(True)
                s._titulos(); dialogo.force_close()
            try:
                if cancelado: s.avisar('PDF cancelado')
                elif error is not None: s._mal_pdf(error)
                else: al(f)
            finally: shutil.rmtree(t, ignore_errors=True)

        def avanza(hasta):
            """Trabaja hasta esa hora. Devuelve (sigue, avance)."""
            n = None
            while time.monotonic() < hasta:
                try: n = next(pasos)
                except StopIteration: acabar(); return False, n
                except Exception as e: traceback.print_exc(); acabar(e); return False, n
            return True, n
        try: pasos = p.pasos_pdf(f) if hasattr(p, 'pasos_pdf') else iter([p.a_pdf(f)])
        except Exception as e: traceback.print_exc(); return acabar(e)
        if not avanza(time.monotonic() + .4)[0]: return
        barra = Gtk.ProgressBar(show_text=True, text='Acomodando…')
        dialogo = Adw.AlertDialog(heading='Creando el PDF', extra_child=barra); dialogo.add_response('no', 'Cancelar'); dialogo.set_close_response('no')
        cancelado = []; dialogo.connect('response', lambda *_: cancelado.append(True)); dialogo.present(s)
        for a in apagadas: s.lookup_action(a).set_enabled(False)          # los atajos no pasan por el diálogo

        turno = {'cuadro': True, 'hora': 0}
        barra.add_tick_callback(lambda *_: turno.update(cuadro=True) or True)

        def tanda():
            if not turno['cuadro'] and time.monotonic() < turno['hora'] + .12: return True        # primero que se dibuje; minimizada no hay cuadros
            if s.cerrada: pasos.close(); shutil.rmtree(t, ignore_errors=True); return False
            if cancelado: pasos.close(); acabar(cancelado=True); return False
            sigue, n = avanza(time.monotonic() + .03)
            if not sigue: return False
            turno.update(cuadro=False, hora=time.monotonic())
            if n and n[1]: barra.set_fraction(n[0] / n[1]); barra.set_text('Página %d de %d' % n)
            elif n and n[0]: barra.pulse(); barra.set_text('Acomodando… %d páginas' % n[0])
            else: barra.pulse()
            return True
        GLib.timeout_add(4, tanda)

    def _mal_pdf(s, e):
        import pdf
        t = (e.strerror or str(e)) if isinstance(e, OSError) else 'A este equipo le falta una parte de GTK: %s.' % e if isinstance(e, pdf.SinVectores) else 'Algo de este archivo no se pudo dibujar (%s).' % type(e).__name__
        s._preguntar('No se pudo crear el PDF', t, [], lambda r: None)

    def pdf(s):
        p = s.pag; p.confirmar(); b = os.path.splitext(s._nombre(p))[0]
        def al(destino):
            def fin(r):
                try: guardar_atomico(destino, lambda x: shutil.copyfile(r, x)); s.avisar('PDF guardado')
                except OSError as e: s.avisar('No se pudo guardar: ' + (e.strerror or str(e)))
            s._a_pdf(p, fin)
        s._elegir(b + '.pdf', '.pdf', al, p)

    def imprimir(s):
        p = s.pag
        def fin(r):
            fd, f = tempfile.mkstemp(prefix='oficina-', suffix='.pdf'); os.close(fd); shutil.copyfile(r, f)      # el diálogo lo lee después
            def quitar(segundos): GLib.timeout_add_seconds(segundos, lambda: (os.path.exists(f) and os.unlink(f)) and False)
            if MAC:
                if sistema.abrir_vista_previa(f): s.avisar('Imprime desde Vista Previa con ⌘P')
                else: s.avisar('No se pudo abrir Vista Previa')
                return quitar(3600)
            def al(como, motivo):
                quitar(60)
                if como == 'listo': s.avisar('Enviado a imprimir')
                elif como == 'error': s._preguntar('No se pudo imprimir', (motivo + '\n\n' if motivo else '') + 'Puedes guardarlo como PDF e imprimirlo desde otro programa.', [('pdf', 'Guardar como PDF…', 1)], lambda r: s.pdf() if r == 'pdf' and s.pag else None)
            try: elegir.imprimir(s, 'Imprimir «%s»' % s._nombre(p), f, al)
            except Exception as e: traceback.print_exc(); al('error', str(e))
        s._a_pdf(p, fin)

    # ----- cerrar -----
    def _preguntar_cierre(s, p, seguir, no=lambda: None):
        def r(x):
            if x == 'tirar': p.cerrando = True; seguir()
            elif x == 'guardar':
                marcadas = s._desmarcar()          # si no se llega a guardar, nada queda dado por descartado
                no(); s.guardar(lambda: ([setattr(q, 'cerrando', True) for q in marcadas], seguir()), p)
            else: s._desmarcar(); no()
        s._preguntar('¿Guardar los cambios?', '«%s» tiene cambios sin guardar. Si no los guardas, se pierden.' % s._nombre(p), [('tirar', 'Descartar', 2), ('guardar', 'Guardar', 1)], r)

    def _desmarcar(s):
        """Olvida qué pestañas se aceptó descartar en un cierre que no siguió."""
        l = [t.get_child() for t in s.paginas() if getattr(t.get_child(), 'cerrando', False)]
        for p in l: p.cerrando = False
        return l

    def _espera(s, p, clave, f):
        """Si otro hilo está escribiendo la página, deja f() para cuando termine."""
        if not p.trabajo: return False
        if clave not in p.luego: s.avisar('Terminando de guardar «%s»…' % s._nombre(p))
        p.luego[clave] = f
        return True

    def _cerrar_pagina(s, v, t):
        p = t.get_child(); p.confirmar()

        def otra_vez():
            w = p.get_root()
            if isinstance(w, Ventana): w.tabs.close_page(w.tabs.get_page(p))
        if s._espera(p, 'cerrar', otra_vez): v.close_page_finish(t, False); return True
        if not p.modificado or getattr(p, 'cerrando', False): s.app.quitar_copia(p); v.close_page_finish(t, True); return True
        v.close_page_finish(t, False); s._preguntar_cierre(p, lambda: v.close_page(t)); return True

    def cerrar_pestana(s):
        t = s.tabs.get_selected_page()
        if t: s.tabs.close_page(t)
        else: s.close()

    def _cerrar_ventana(s, *_):
        for t in s.paginas():
            p = t.get_child(); p.confirmar()
            if s._espera(p, 'cerrar-ventana', s.close): return True
            if p.modificado and not getattr(p, 'cerrando', False): s.tabs.set_selected_page(t); s._preguntar_cierre(p, s.close); return True
        for t in s.paginas(): s.app.quitar_copia(t.get_child())
        s.cerrada = True
        return False

    # ----- varios -----
    def _buscar(s, d):
        p = s.pag
        if not p or not s.barra_b.get_search_mode(): return
        if hasattr(p, 'busca_op'): p.busca_op = {'mayus': s.mayus.get_active(), 'palabra': s.palabra.get_active()}
        r = p.buscar(s.busca.get_text(), d); (s.busca.add_css_class if r is False else s.busca.remove_css_class)('error'); c = getattr(p, 'cuantos', None); s.cuenta.set_label('%d de %d' % c if c and s.busca.get_text() else '')

    def _reemplazar(s, todo):
        if not hasattr(s.pag, 'reemplazar'): return
        n = s.pag.reemplazar(s.busca.get_text(), s.cambia.get_text(), todo); s._buscar(0)
        if todo: s.avisar('1 cambio hecho' if n == 1 else '%d cambios hechos' % n)

    def _controles_busqueda(s):
        """Mayúsculas, palabra completa y reemplazar solo salen en las páginas que los usan."""
        si = hasattr(s.pag, 'reemplazar')
        for w in (s.ver_r, s.mayus, s.palabra): w.set_visible(si)
        s.fila_r.set_visible(si and s.ver_r.get_active())
        return si

    def abrir_busqueda(s, reemplazar=False):
        if not s.pag: return
        si = s._controles_busqueda(); s.ver_r.set_active(si and (reemplazar or s.ver_r.get_active() and s.barra_b.get_search_mode())); s.cuenta.set_label(''); s.barra_b.set_search_mode(True); s.busca.grab_focus(); s.busca.select_region(0, -1)

    def _ver_barra(s):
        v = s.fb.get_active(); s.app.ajustes(barra=v)
        for t in s.paginas(): t.get_child().ver_barra(v)
        if s.pag: s.pag.enfocar()

    def pedir_imagen(s, al=None, titulo='Insertar imagen'):
        p = s.pag
        elegir.abrir(s, titulo, ('Imágenes', ['png', 'jpg', 'jpeg', 'gif', 'bmp', 'tif', 'tiff']), lambda r: (al or p.insertar_imagen)(r[0]) if r[0] else None)

    def pedir_enlace(s):
        p = s.pag
        if hasattr(p, 'dialogo_enlace'): return p.dialogo_enlace()
        e = Gtk.Entry(placeholder_text='https://', activates_default=True, input_purpose=Gtk.InputPurpose.URL); d = Adw.AlertDialog(heading='Poner enlace', extra_child=e); d.add_response('no', 'Cancelar'); d.add_response('si', 'Poner'); d.set_default_response('si'); d.set_close_response('no'); d.set_response_appearance('si', Adw.ResponseAppearance.SUGGESTED)
        d.connect('response', lambda d, r: p.enlace(e.get_text().strip()) if r == 'si' and e.get_text().strip() else None); d.present(s); e.grab_focus()

    def exportar(s, e):
        """Guarda una copia del documento en otro formato, sin cambiar el que está abierto."""
        import convertir
        p = s.pag
        p.confirmar()
        b = os.path.splitext(s._nombre(p))[0]

        def al(destino):
            nombre, copia = os.path.basename(destino), io.BytesIO()
            try: p.doc.escribir(p.lineas(), copia)
            except Exception:
                traceback.print_exc()
                return s.avisar('No se pudo exportar')
            s.avisar('Exportando…')

            def trabajo():
                datos, perdidas = convertir.exportar(copia.getvalue(), e, b)
                def escribir(tmp):
                    with open(tmp, 'wb') as f: f.write(datos)
                guardar_atomico(destino, escribir)
                return perdidas

            def fin(perdidas, error):
                if s.cerrada and error is None: return
                v = s.app.ventana() if s.cerrada else s
                if isinstance(error, PermissionError): return v.avisar('No tienes permiso para guardar ahí')
                if isinstance(error, OSError): return v.avisar('No se pudo guardar: ' + (error.strerror or str(error)))
                if error is not None:
                    traceback.print_exception(error)
                    return v.avisar('No se pudo exportar')
                v.avisar('Copia guardada en «%s»' % nombre)
                v._no_se_conserva('La copia no lleva todo', 'El documento abierto sigue igual, pero en «%s» no se conservan:' % nombre, perdidas)
            guardado.en_otro_hilo(trabajo, fin, esperar=True)
        s._elegir(b + '.' + e, '.' + e, al, p)

    def soltar(s, rutas):
        """Archivos arrastrados a la ventana: las imágenes entran al documento abierto; lo demás se abre."""
        for r in rutas:
            if r and os.path.splitext(r)[1].lower() in ('.png', '.jpg', '.jpeg', '.gif', '.bmp', '.tif', '.tiff') and s.pag and hasattr(s.pag, 'insertar_imagen'): s.pag.insertar_imagen(r)
            elif r: s.abrir_ruta(r)
        return True

    def presentar(s):
        if s.pag and s.pag.ext == '.pptx': s.pag.confirmar(); s.pag.presentar()

    def atajos(s):
        g = Gtk.Grid(column_spacing=24, row_spacing=8, margin_top=18, margin_bottom=24, margin_start=24, margin_end=24)
        for i, (a, t) in enumerate((('Ctrl+O', 'Abrir'), ('Ctrl+S', 'Guardar'), ('Ctrl+Shift+S', 'Guardar como'), ('Ctrl+T', 'Pestaña nueva del mismo tipo'), ('Ctrl+N', 'Ventana nueva'), ('Ctrl+W · Ctrl+Q', 'Cerrar pestaña · Salir'), ('Ctrl+Z · Ctrl+Shift+Z', 'Deshacer · Rehacer'), ('Ctrl+F · Ctrl+H', 'Buscar · Buscar y reemplazar'), ('Ctrl+P', 'Imprimir'), ('F7', 'Revisar ortografía'), ('F10', 'Mostrar u ocultar la barra de formato'), (sistema.TEXTO_CONFIGURACION, 'Configuración'),
                ('Ctrl+B · I · U', 'Negrita · Cursiva · Subrayado'), ('Ctrl+Alt+0 a 3', 'Texto normal o título 1 a 3'), ('Ctrl+K', 'Documento y hoja: enlace'), ('Ctrl+. · ' + sistema.TEXTO_SUBINDICE, 'Documento: superíndice · subíndice'), ('Ctrl+Shift+L · E · R · J', 'Documento: alinear'), ('Ctrl+Shift+7 · 8 · 9', 'Documento: listas'), ('Ctrl+Shift+V', 'Documento: pegar sin formato'), ('Ctrl+] · Ctrl+[', 'Letra más grande · más chica'), ('Ctrl++ · Ctrl+−', 'Acercar · Alejar'), ('F2 · Ctrl+D', 'Hoja: editar celda · rellenar hacia abajo'), ('F5', 'Presentar'))):
            l = Gtk.Label(label=atajo(a), xalign=0); l.add_css_class('dim-label'); g.attach(l, 0, i, 1, 1); g.attach(Gtk.Label(label=t, xalign=0), 1, i, 1, 1)
        g = Gtk.ScrolledWindow(child=g, hscrollbar_policy=Gtk.PolicyType.NEVER, propagate_natural_height=True, propagate_natural_width=True)
        v = Adw.ToolbarView(content=g); v.add_top_bar(Adw.HeaderBar()); Adw.Dialog(title='Atajos de teclado', child=v).present(s)

    def configuracion(s):
        modo, acentos = s.app.apariencia()
        modos = tuple(MODO_INTERFAZ)
        temas = Adw.PreferencesGroup(title='Apariencia')
        tema = Adw.ComboRow(title='Tema', model=Gtk.StringList.new([MODO_INTERFAZ[k][0] for k in modos]))
        tema.set_selected(modos.index(modo))

        def cambiar_tema(fila, _):
            i = fila.get_selected()
            if i < len(modos) and not s.app.poner_modo_interfaz(modos[i]):
                fila.set_selected(modos.index(s.app.apariencia()[0]))
                s.avisar('No se pudo guardar el tema')

        tema.connect('notify::selected', cambiar_tema)
        temas.add(tema)

        opciones = tuple(ACENTOS)
        modelo = Gtk.StringList.new([ACENTOS[k][0] for k in opciones])
        grupo = Adw.PreferencesGroup(title='Colores de los editores', description='Cambian la interfaz, incluida la selección y la barra de herramientas.')
        for ext, titulo in (('.docx', 'Documentos'), ('.xlsx', 'Hojas de cálculo'), ('.pptx', 'Presentaciones')):
            fila = Adw.ComboRow(title=titulo, model=modelo)
            raya = Raya()
            raya.set_valign(Gtk.Align.CENTER)
            raya.set_size_request(18, 10)
            raya.poner(COLOR[ext][0])
            fila.add_prefix(raya)
            fila.set_selected(opciones.index(acentos[ext]))

            def cambiar(fila, _, ext=ext, raya=raya):
                i = fila.get_selected()
                if i < len(opciones) and not s.app.poner_acento(ext, opciones[i]):
                    fila.set_selected(opciones.index(s.app.apariencia()[1][ext]))
                    s.avisar('No se pudo guardar el color')
                raya.poner(COLOR[ext][0])

            fila.connect('notify::selected', cambiar)
            grupo.add(fila)

        pagina = Adw.PreferencesPage(title='Apariencia')
        pagina.add(temas)
        pagina.add(grupo)
        dialogo = Adw.PreferencesDialog(title='Configuración', content_width=460, content_height=380)
        dialogo.add(pagina)
        dialogo.present(s)
        return dialogo

    def acerca(s):
        dialogo = Adw.AboutDialog(
            application_name='Oficina', application_icon=ID, version=VERSION,
            developer_name='ulidevh', developers=['ulidevh https://github.com/ulidevh'],
            comments='Editor de documentos (.docx), hojas de cálculo (.xlsx) y presentaciones (.pptx) para Linux y macOS.',
            website=PROYECTO, issue_url=PROYECTO + '/issues',
            copyright='© 2026 ulidevh', license_type=Gtk.License.MIT_X11,
        )
        dialogo.present(s)
        return dialogo


class App(Adw.Application):
    def __init__(s, flags=Gio.ApplicationFlags.HANDLES_OPEN):
        super().__init__(application_id=ID, flags=flags); s.archivo_rec = os.path.join(DATOS, 'recientes.json')
        s.abriendo = set(); s.borradores = borradores.Borradores(os.path.join(DATOS, 'borradores')); s._ofrecido = False

    def do_startup(s):
        Adw.Application.do_startup(s)
        sistema.igualar_puntos(Gtk.Settings.get_default())
        pantalla = Gdk.Display.get_default()
        p = Gtk.CssProvider(); p.load_from_string(CSS)
        Gtk.StyleContext.add_provider_for_display(pantalla, p, Gtk.STYLE_PROVIDER_PRIORITY_APPLICATION)
        s.css_acentos = Gtk.CssProvider()
        estilo = s.get_style_manager()
        estilo.set_color_scheme(MODO_INTERFAZ[s.apariencia()[0]][1])
        s._actualizar_acentos()
        Gtk.StyleContext.add_provider_for_display(pantalla, s.css_acentos, Gtk.STYLE_PROVIDER_PRIORITY_APPLICATION + 1)
        estilo.connect('notify::dark', lambda *_: s._actualizar_acentos())
        Gtk.Window.set_default_icon_name(ID)
        Gtk.IconTheme.get_for_display(pantalla).add_search_path(os.path.join(AQUI, 'iconos'))
        for a, k in {'abrir': '<Ctrl>o', 'guardar': '<Ctrl>s', 'guardar-como': '<Ctrl><Shift>s', 'nueva-pestana': '<Ctrl>t', 'ventana': '<Ctrl>n', 'cerrar': '<Ctrl>w', 'deshacer': '<Ctrl>z', 'rehacer': ['<Ctrl><Shift>z', '<Ctrl>y'], 'buscar': '<Ctrl>f', 'reemplazar': '<Ctrl>h', 'imprimir': '<Ctrl>p', 'formato': 'F10', 'presentar': 'F5', 'acercar': ['<Ctrl>plus', '<Ctrl>equal', '<Ctrl>KP_Add'],
                     'alejar': ['<Ctrl>minus', '<Ctrl>KP_Subtract'], 'zoom0': '<Ctrl>0', 'f-b': '<Ctrl>b', 'f-i': '<Ctrl>i', 'f-u': '<Ctrl>u', 'f-mas': '<Ctrl>bracketright', 'f-menos': '<Ctrl>bracketleft', **{'f-estilo%d' % i: ['<Ctrl><Alt>%d' % i, '<Ctrl><Shift>F%d' % (i + 1)] for i in range(4)}}.items(): s.set_accels_for_action('win.' + a, [sistema.tecla(x) for x in (k if isinstance(k, list) else [k])])
        for g, l in (('doc', ATAJOS_DOC), ('hoja', ATAJOS_HOJA), ('dia', ATAJOS_DIA)):
            for a, k in l.items(): s.set_accels_for_action(g + '.' + a, [sistema.tecla(x) for x in (k if isinstance(k, list) else [k])])
        s.set_accels_for_action('app.quit', [sistema.tecla('<Ctrl>q')])
        s.set_accels_for_action('win.configuracion', [sistema.tecla(sistema.CONFIGURACION)])
        for n, f in (('quit', s.salir), ('about', lambda: isinstance(s.get_active_window(), Ventana) and s.get_active_window().acerca())): x = Gio.SimpleAction.new(n, None); x.connect('activate', lambda *_, f=f: f()); s.add_action(x)

    def salir(s):
        """Cierra las ventanas; las que tengan cambios preguntan y se quedan."""
        for w in s.get_windows(): w.close()

    def ventana(s): w = Ventana(s); w.present(); return w
    def do_activate(s): s._ofrecer(s.ventana())

    def _ofrecer(s, v):
        """Una vez por arranque, muestra lo que quedó de un cierre anormal."""
        if s._ofrecido or not v: return
        s._ofrecido = True
        try: bs = s.borradores.huerfanos()
        except OSError: traceback.print_exc(); return
        if bs: v.ofrecer_borradores(bs)

    def do_shutdown(s):
        s.borradores.cerrar()
        Adw.Application.do_shutdown(s)

    def do_open(s, fs, n, h):
        w = s.get_active_window(); w = w if isinstance(w, Ventana) else s.ventana(); w.present()
        for f in fs: w.abrir_ruta(f.get_path())
        s._ofrecer(w)

    def apariencia(s):
        ajustes = s.ajustes()
        modo = ajustes.get('modo_interfaz')
        if not isinstance(modo, str) or modo not in MODO_INTERFAZ:
            modo = 'sistema'
        guardados = ajustes.get('acentos')
        guardados = guardados if isinstance(guardados, dict) else {}
        acentos = {ext: tono if isinstance(tono := guardados.get(ext), str) and tono in ACENTOS else 'original'
                   for ext in COLORES_ORIGINALES}
        return modo, acentos

    def poner_modo_interfaz(s, modo):
        if s.apariencia()[0] != modo and s.ajustes(modo_interfaz=modo).get('modo_interfaz') != modo:
            return False
        s.get_style_manager().set_color_scheme(MODO_INTERFAZ[modo][1])
        return True

    def poner_acento(s, ext, tono):
        _, acentos = s.apariencia()
        if acentos[ext] == tono:
            return True
        acentos[ext] = tono
        if s.ajustes(acentos=acentos).get('acentos') != acentos:
            return False
        s._actualizar_acentos()
        return True

    def _actualizar_acentos(s):
        _, acentos = s.apariencia()
        COLOR.update({ext: ACENTOS[tono][1] or COLORES_ORIGINALES[ext] for ext, tono in acentos.items()})
        s.css_acentos.load_from_string(colores(COLOR, s.get_style_manager().get_dark()))
        for ventana in s.get_windows():
            if isinstance(ventana, Ventana):
                for pestana in ventana.paginas():
                    pestana.get_child().repintar_acento()

    # ----- guardado automático -----
    ultimo = 0
    def toque(s, e):
        if e is not None and e.get_event_type() in (Gdk.EventType.KEY_PRESS, Gdk.EventType.BUTTON_PRESS, Gdk.EventType.TOUCH_BEGIN): s.ultimo = time.monotonic()
        return False

    def auto(s):
        """(activo, segundos)"""
        d = s.ajustes()
        try: return bool(d.get('auto', True)), min(max(int(d.get('auto_seg', 30)), 5), 3600)
        except (TypeError, ValueError): return True, 30

    def poner_auto(s, on, seg):
        s.ajustes(auto=on, auto_seg=seg)
        for w in s.get_windows():
            for t in w.paginas() if isinstance(w, Ventana) else ():
                p = t.get_child()
                if p._auto: GLib.source_remove(p._auto); p._auto = 0
                s.programar(p)

    def programar(s, p):
        """Cuenta el tiempo desde el primer cambio sin guardar. Si guardar detiene la interfaz, lo espacia para que no pase de un 5 % del tiempo."""
        on, seg = s.auto() if p.modificado and not p._auto and not p.pausa and p.ruta else (False, 0)
        seg = max(seg, round(p.tardo * 20))
        if on: p._vence = time.monotonic() + seg; p._auto = GLib.timeout_add(seg * 1000, s._toca, p)

    def _toca(s, p):
        p._auto = 0; v = p.get_root()
        if not isinstance(v, Ventana) or not p.modificado or not p.ruta or p.pausa: return False
        if p.trabajo: p._auto = GLib.timeout_add(1000, s._toca, p); return False
        ahora = time.monotonic(); quieto = ahora - s.ultimo; pausa = 5 if p.tardo > .7 else 1.2
        if p.editando() and p.ext == '.pptx' and quieto > 10: p.confirmar()          # texto de diapositiva abierto y olvidado
        if p.editando() or quieto < pausa and ahora - p._vence < 60: p._auto = GLib.timeout_add(1000, s._toca, p)      # espera una pausa al escribir
        else: v.autoguardar(p)
        return False

    # ----- copias de respaldo -----
    CADA = 15            # segundos entre copias de una misma página

    def vigilar(s, p):
        """Revisa la página cada par de segundos mientras tenga cambios sin guardar."""
        p.tocada = time.monotonic()
        if not p.modificado: return
        p.respaldo = p.respaldo or p.tocada
        if not p._vigila: p._vigila = GLib.timeout_add_seconds(2, s._vigila, p)

    def _vigila(s, p):
        if not p.modificado or getattr(p, 'cerrando', False):
            p._vigila = 0
            return False
        v = p.get_root()
        if isinstance(v, Ventana) and not p.trabajo and (not p.ruta or p.pausa or not s.auto()[0]) and s._toca_copia(p):
            v.respaldar(p)
        return True

    def _toca_copia(s, p):
        ahora = time.monotonic()
        desde = ahora - p.respaldo
        if desde < max(s.CADA, p.tardo_copia * 20): return False
        quieto = ahora - s.ultimo
        if p.con_copia and max(p.tocada, s.ultimo) < p.respaldo - 5 and desde < 300: return False      # no ha cambiado
        if quieto < (5 if p.tardo_copia > .7 else 1.2) and desde < 60: return False                   # espera una pausa al escribir
        if p.editando() and p.ext == '.pptx':          # el texto abierto en una diapositiva no está en el archivo hasta que se cierra
            if quieto > 10: p.confirmar()
            elif desde < 60: return False
        return True

    def quitar_copia(s, p):
        """La página ya se guardó, o se cerró descartando sus cambios."""
        s.borradores.borrar(p.clave)
        p.con_copia, p.respaldo = False, 0

    def ajustes(s, **k):
        f = os.path.join(DATOS, 'ajustes.json')
        try:
            with open(f, encoding='utf-8') as archivo:
                d = json.load(archivo)
        except (OSError, ValueError):
            d = {}
        if not isinstance(d, dict):
            d = {}
        if k:
            nuevos = {**d, **k}
            def escribir(ruta):
                with open(ruta, 'w', encoding='utf-8') as archivo:
                    json.dump(nuevos, archivo)

            try:
                os.makedirs(DATOS, exist_ok=True)
                guardar_atomico(f, escribir)
            except OSError:
                pass
            else:
                return nuevos
        return d

    def recientes(s):
        try: return [r for r in json.load(open(s.archivo_rec)) if os.path.exists(r)][:12]
        except (OSError, ValueError): return []

    def recordar(s, r):
        l = [r] + [x for x in s.recientes() if x != r]; os.makedirs(os.path.dirname(s.archivo_rec), exist_ok=True)
        try: json.dump(l[:12], open(s.archivo_rec, 'w'))
        except OSError: pass


if __name__ == '__main__': sys.exit(App().run(sys.argv))
