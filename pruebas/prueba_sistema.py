import os, sys, unittest
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.realpath(__file__)))); sys.path.insert(1, os.path.join(sys.path[0], 'lib'))
import comun, ortografia, sistema


class Sistema(unittest.TestCase):
    def test_atajos(s):
        for a, b in (('Guardar (Ctrl+S)', 'Guardar (⌘S)'), ('Ctrl+Z · Ctrl+Shift+Z', '⌘Z · ⇧⌘Z'), ('Ctrl+Alt+0 a 3', '⌥⌘0 a 3'), ('Ctrl++ · Ctrl+−', '⌘+ · ⌘−'), ('Ctrl+clic para abrir', '⌘+clic para abrir'), ('F5', 'F5'), (None, None)):
            s.assertEqual(sistema.atajo(a, True), b); s.assertEqual(sistema.atajo(a, False), a)

    def test_teclas(s):
        s.assertEqual(sistema.tecla('<Ctrl><Shift>s', True), '<Meta><Shift>s'); s.assertEqual(sistema.tecla('<Ctrl>s', False), '<Ctrl>s')

    def test_idioma(s): s.assertRegex(sistema.idioma(), r'^[a-z]{2}(_[A-Z]{2})?$')

    def test_ortografia(s):
        c = ortografia.Corrector('es_MX')
        if not c.ds: s.skipTest('sin diccionario de español')
        s.assertTrue(c.bien('casa')); s.assertFalse(c.bien('cazza')); s.assertTrue(c.sugerir('cazza'))


if __name__ == '__main__': unittest.main()
