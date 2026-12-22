"""Copias de respaldo: qué pertenece a un cierre anormal, qué a una instancia viva, y que nada se borre solo."""
import os, stat, subprocess, sys, tempfile, unittest
AQUI = os.path.dirname(os.path.dirname(os.path.realpath(__file__)))
sys.path.insert(0, AQUI)
from borradores import Borradores

HIJO = '''
import os, sys
sys.path.insert(0, %r)
from borradores import Borradores
b = Borradores(sys.argv[1])
def escribir(f):
    with open(f, 'w') as a: a.write('contenido')
b.preparar('clave1', '.docx', {'nombre': 'carta.docx', 'ruta': '/x/carta.docx', 'sello': [1, 2], 'riesgos': ['formas']})(escribir)
print('listo', flush=True)
sys.stdin.readline()
os._exit(9)
''' % AQUI


def pon(texto):
    def escribir(f):
        with open(f, 'w') as a: a.write(texto)
    return escribir


class Sesion(unittest.TestCase):
    def setUp(s):
        t = tempfile.TemporaryDirectory()
        s.addCleanup(t.cleanup)
        s.raiz = os.path.join(t.name, 'borradores')

    def hijo(s):
        """Otra instancia, viva y con una copia hecha."""
        p = subprocess.Popen([sys.executable, '-c', HIJO, s.raiz], stdin=subprocess.PIPE, stdout=subprocess.PIPE, text=True)
        s.addCleanup(lambda: (p.kill(), p.wait(), p.stdin.close(), p.stdout.close()))
        s.assertEqual(p.stdout.readline().strip(), 'listo')
        return p

    def matar(s, p): p.kill(); p.wait()

    def test_viva_y_muerta(s):
        p, b = s.hijo(), Borradores(s.raiz)
        s.assertEqual(b.huerfanos(), [], 'ofreció lo de una instancia viva')
        s.matar(p)
        l = b.huerfanos()
        s.assertEqual([(x.nombre, x.ruta, x.sello, x.riesgos, x.ext) for x in l], [('carta.docx', '/x/carta.docx', (1, 2), ['formas'], '.docx')])
        otra = Borradores(s.raiz)
        s.assertEqual(otra.huerfanos(), [], 'dos instancias ofrecieron la misma copia')
        s.assertEqual(len(b.huerfanos()), 1, 'mirar no debe borrarla')

    def test_adoptar_y_volver_a_caer(s):
        s.matar(s.hijo())
        b = Borradores(s.raiz)
        x = b.huerfanos()[0]
        vieja = os.path.dirname(x.archivo)
        b.adoptar(x)
        s.assertFalse(os.path.exists(vieja))
        s.assertTrue(os.path.exists(x.archivo))
        s.assertEqual(b.huerfanos(), [])
        b.cerrar()                                  # con copias pendientes no se borra nada
        s.assertEqual([y.nombre for y in Borradores(s.raiz).huerfanos()], ['carta.docx'])

    def test_descartar(s):
        s.matar(s.hijo())
        b = Borradores(s.raiz)
        b.descartar(b.huerfanos()[0])
        s.assertEqual(Borradores(s.raiz).huerfanos(), [])
        s.assertEqual([n for n in os.listdir(s.raiz) if n[0] != '.'], [])

    def test_permisos_y_escritura_atomica(s):
        b = Borradores(s.raiz)
        b.preparar('k', '.xlsx', {'nombre': None})(pon('uno'))
        for c, _, fs in os.walk(s.raiz):
            s.assertEqual(stat.S_IMODE(os.stat(c).st_mode), 0o700)
            for f in fs: s.assertEqual(stat.S_IMODE(os.stat(os.path.join(c, f)).st_mode), 0o600, f)

        def falla(f):
            pon('a medias')(f)
            raise OSError('disco lleno')
        with s.assertRaises(OSError): b.preparar('k', '.xlsx', {})(falla)
        with open(os.path.join(b.propia, 'k.xlsx')) as f: s.assertEqual(f.read(), 'uno')
        s.assertEqual(sorted(os.listdir(b.propia)), ['k.json', 'k.xlsx', 'vivo'])
        b.borrar('k')
        s.assertEqual(os.listdir(b.propia), ['vivo'])
        b.cerrar()
        s.assertEqual([n for n in os.listdir(s.raiz) if n[0] != '.'], [])

    def test_datos_danados(s):
        """Sin sus datos, o con datos rotos, la copia se ofrece igual."""
        for t in ('{roto', '[]', '{"nombre": 5, "sello": "x", "riesgos": 3}', None):
            p = s.hijo()
            s.matar(p)
            c = next(os.path.join(s.raiz, n) for n in os.listdir(s.raiz) if n[0] != '.')
            os.unlink(os.path.join(c, 'clave1.json'))
            if t: pon(t)(os.path.join(c, 'clave1.json'))
            b = Borradores(s.raiz)
            l = b.huerfanos()
            s.assertEqual([(x.nombre, x.ruta, x.sello, x.riesgos) for x in l], [(None, None, None, [])])
            b.descartar(l[0])


if __name__ == '__main__': unittest.main()
