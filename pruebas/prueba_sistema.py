import os, sys, tempfile, unittest
from unittest.mock import patch
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.realpath(__file__)))); sys.path.insert(1, os.path.join(sys.path[0], 'lib'))
import comun, oficina, ortografia, sistema


class Sistema(unittest.TestCase):
    def test_atajos(s):
        for a, b in (('Guardar (Ctrl+S)', 'Guardar (⌘S)'), ('Ctrl+Z · Ctrl+Shift+Z', '⌘Z · ⇧⌘Z'), ('Ctrl+Alt+0 a 3', '⌥⌘0 a 3'), ('Ctrl++ · Ctrl+−', '⌘+ · ⌘−'), ('Ctrl+clic para abrir', '⌘+clic para abrir'), ('F5', 'F5'), (None, None)):
            s.assertEqual(sistema.atajo(a, True), b); s.assertEqual(sistema.atajo(a, False), a)

    def test_teclas(s):
        s.assertEqual(sistema.tecla('<Ctrl><Shift>s', True), '<Meta><Shift>s'); s.assertEqual(sistema.tecla('<Ctrl>s', False), '<Ctrl>s')

    def test_puntos(s):
        class A: pass
        a = A(); a.props = A(); a.props.gtk_font_name = 'Sans 12'; a.props.gtk_xft_dpi = 72 * 1024
        sistema.igualar_puntos(a, True); s.assertEqual((a.props.gtk_font_name, a.props.gtk_xft_dpi), ('Sans 9', 96 * 1024))

    def test_idioma(s): s.assertRegex(sistema.idioma(), r'^[a-z]{2}(_[A-Z]{2})?$')

    def test_preferencias_de_apariencia(s):
        with tempfile.TemporaryDirectory() as carpeta, patch.object(oficina, 'DATOS', carpeta):
            app = oficina.App()
            defecto = {ext: 'original' for ext in comun.COLORES_ORIGINALES}
            s.assertEqual(app.apariencia(), ('sistema', defecto))
            app.ajustes(auto=False, modo_interfaz='oscuro', acentos={'.docx': 'rosa', '.xlsx': [], '.pptx': 'azul'})
            otra = oficina.App()
            s.assertEqual(otra.apariencia(), ('oscuro', {**defecto, '.docx': 'rosa', '.pptx': 'azul'}))
            s.assertEqual(otra.auto(), (False, 30))
            otra.ajustes(modo_interfaz=['nulo'])
            s.assertEqual(otra.apariencia()[0], 'sistema')
            with patch.object(oficina, 'guardar_atomico', side_effect=OSError):
                s.assertFalse(otra.poner_acento('.docx', 'grafito'))
            s.assertEqual(otra.apariencia()[1]['.docx'], 'rosa')

    def test_css_de_acentos(s):
        paleta = {**comun.COLORES_ORIGINALES, '.xlsx': oficina.ACENTOS['rosa'][1]}
        fuerte, claro, oscuro = paleta['.xlsx']
        proveedor = comun.Gtk.CssProvider()
        errores = []
        proveedor.connect('parsing-error', lambda *args: errores.append(args[-1]))
        for modo, tono in ((False, claro), (True, oscuro)):
            css = oficina.colores(paleta, modo)
            proveedor.load_from_string(css)
            s.assertIn(f'.color-xlsx {{ --accent-bg-color: #{fuerte}; --accent-fg-color: #ffffff; --accent-color: #{tono}; }}', css)
        s.assertEqual(errores, [])

    def test_observar_tema_solo_durante_el_editor(s):
        class Gestor(comun.GObject.Object):
            dark = comun.GObject.Property(type=bool, default=False)

        class Editor(comun.GObject.Object):
            __gsignals__ = {'realize': (comun.GObject.SignalFlags.RUN_LAST, None, ()),
                            'unrealize': (comun.GObject.SignalFlags.RUN_LAST, None, ())}

            def actualizar(e):
                actualizaciones.append(gestor.props.dark)

        gestor, editor, actualizaciones = Gestor(), Editor(), []
        with patch.object(comun.Adw.StyleManager, 'get_default', return_value=gestor):
            comun.al_cambiar_tema(editor, editor.actualizar)
        editor.emit('realize')
        gestor.props.dark = True
        editor.emit('unrealize')
        gestor.props.dark = False
        s.assertEqual(actualizaciones, [False, True])
        editor.emit('realize')
        s.assertEqual(actualizaciones, [False, True, False])

    def test_ortografia(s):
        c = ortografia.Corrector('es_MX')
        if not c.ds: s.skipTest('sin diccionario de español')
        s.assertTrue(c.bien('casa')); s.assertFalse(c.bien('cazza')); s.assertTrue(c.sugerir('cazza'))


if __name__ == '__main__': unittest.main()
