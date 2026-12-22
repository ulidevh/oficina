"""Diálogos para elegir archivos. En Cutefish se usa el de GTK: el del escritorio puede fallar y responder «cancelado» sin avisar."""
import os, warnings
from gi.repository import Gio, GLib, Gtk

PROPIO = 'cutefish' in os.environ.get('XDG_CURRENT_DESKTOP', '').lower()
_abiertos = set()       # GTK no conserva el diálogo por su cuenta


def _filtro(nombre, extensiones):
    f = Gtk.FileFilter(name=nombre)
    for e in extensiones: f.add_suffix(e)
    return f


def _cancelado(e):
    return any(e.matches(Gtk.dialog_error_quark(), c) for c in (Gtk.DialogError.DISMISSED, Gtk.DialogError.CANCELLED))


def _propio(ventana, titulo, accion, boton, al, carpeta, preparar):
    with warnings.catch_warnings():
        warnings.simplefilter('ignore')         # FileChooserDialog está en retirada, pero es el único que no pasa por el escritorio
        d = Gtk.FileChooserDialog(title=titulo, transient_for=ventana, modal=True, action=accion)
        d.add_button('Cancelar', Gtk.ResponseType.CANCEL)
        d.add_button(boton, Gtk.ResponseType.ACCEPT).add_css_class('suggested-action')
        d.set_default_response(Gtk.ResponseType.ACCEPT)
        if carpeta and os.path.isdir(carpeta): d.set_current_folder(Gio.File.new_for_path(carpeta))
        preparar(d)

    def listo(d, r):
        fs = d.get_files() if r == Gtk.ResponseType.ACCEPT else None
        rutas = [fs.get_item(i).get_path() for i in range(fs.get_n_items())] if fs else []
        if r == Gtk.ResponseType.ACCEPT and not rutas and accion == Gtk.FileChooserAction.SAVE:
            c, n = d.get_current_folder(), (d.get_current_name() or '').strip()          # aún cargaba la carpeta
            if c and c.get_path() and n: rutas = [os.path.join(c.get_path(), n)]
        _abiertos.discard(d)
        d.destroy()
        if rutas: al(rutas)
        elif r == Gtk.ResponseType.ACCEPT: ventana.avisar('No se pudo leer qué archivo elegiste. Inténtalo otra vez')
    d.connect('response', listo)
    _abiertos.add(d)
    d.present()
    return d


def guardar(ventana, titulo, nombre, al, carpeta=None):
    """Pregunta dónde guardar y llama al(ruta); ruta es None si no es una carpeta de este equipo."""
    if PROPIO:
        return _propio(ventana, titulo, Gtk.FileChooserAction.SAVE, 'Guardar', lambda r: al(r[0]), carpeta, lambda d: d.set_current_name(nombre))
    d = Gtk.FileDialog(title=titulo, initial_name=nombre)
    if carpeta: d.set_initial_folder(Gio.File.new_for_path(carpeta))

    def listo(d, r):
        try: f = d.save_finish(r).get_path()
        except GLib.Error as e: return None if _cancelado(e) else ventana.avisar('No se pudo elegir dónde guardar: ' + e.message)
        al(f)
    d.save(ventana, None, listo)


def abrir(ventana, titulo, filtro, al, carpeta=None, varios=False):
    """Pregunta qué abrir y llama al([rutas]). filtro es (nombre, [extensiones])."""
    f = _filtro(*filtro)
    if PROPIO:
        def preparar(d): d.set_select_multiple(varios); d.add_filter(f)
        return _propio(ventana, titulo, Gtk.FileChooserAction.OPEN, 'Abrir', al, carpeta, preparar)
    d = Gtk.FileDialog(title=titulo)
    l = Gio.ListStore.new(Gtk.FileFilter)
    l.append(f)
    d.set_filters(l)
    if carpeta: d.set_initial_folder(Gio.File.new_for_path(carpeta))

    def listo(d, r):
        try: fs = d.open_multiple_finish(r) if varios else [d.open_finish(r)]
        except GLib.Error as e: return None if _cancelado(e) else ventana.avisar('No se pudo elegir el archivo: ' + e.message)
        al([x.get_path() for x in fs])
    (d.open_multiple if varios else d.open)(ventana, None, listo)


# ----- imprimir -----
def _imprimir_propio(ventana, titulo, ruta, al):
    """El diálogo de GTK: habla directo con las impresoras y también imprime a un archivo."""
    d = Gtk.PrintUnixDialog(title=titulo, transient_for=ventana, modal=True)
    C = Gtk.PrintCapabilities
    d.set_manual_capabilities(C.GENERATE_PDF | C.PAGE_SET | C.COPIES | C.COLLATE | C.REVERSE | C.NUMBER_UP | C.NUMBER_UP_LAYOUT)

    def enviado(trabajo, _, error):
        _abiertos.discard(trabajo)
        al('error' if error else 'listo', error.message if error else '')

    def listo(d, r):
        impresora, ajustes, hoja = d.get_selected_printer(), d.get_settings(), d.get_page_setup()
        _abiertos.discard(d)
        d.destroy()
        if r != Gtk.ResponseType.OK: return al('cancelado', '')
        if not impresora: return al('error', 'No se eligió ninguna impresora.')
        if not impresora.accepts_pdf(): return al('error', 'La impresora «%s» no recibe archivos PDF.' % impresora.get_name())
        try:
            t = Gtk.PrintJob.new(titulo, impresora, ajustes, hoja)
            t.set_source_file(ruta)
            _abiertos.add(t)
            t.send(enviado, None)
        except GLib.Error as e: al('error', e.message)
    d.connect('response', listo)
    _abiertos.add(d)
    d.present()
    return d


def imprimir(ventana, titulo, ruta, al):
    """Muestra el diálogo de impresión para un PDF. Al final llama al('listo', 'cancelado' o 'error', explicación).
    Gtk.PrintDialog lo pide al portal del escritorio: en Cutefish puede quedarse callado, así que allá se usa el de GTK; en los demás, solo si el portal falla."""
    propio = hasattr(Gtk, 'PrintUnixDialog')
    if PROPIO and propio: return _imprimir_propio(ventana, titulo, ruta, al)

    def listo(d, r):
        try: d.print_file_finish(r)
        except GLib.Error as e:
            if _cancelado(e): return al('cancelado', '')
            if propio: return _imprimir_propio(ventana, titulo, ruta, al)
            return al('error', e.message)
        al('listo', '')
    Gtk.PrintDialog(title=titulo).print_file(ventana, None, Gio.File.new_for_path(ruta), None, listo)
