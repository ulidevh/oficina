"""Autocorrección por lista, idioma del texto y qué pasa sin diccionario. Sin ventana."""
import os, sys, tempfile, unittest
from unittest.mock import patch
AQUI = os.path.dirname(os.path.realpath(__file__)); sys.path[:0] = [AQUI, os.path.dirname(AQUI)]
os.environ['ENCHANT_CONFIG_DIR'] = os.environ.get('ENCHANT_CONFIG_DIR') or tempfile.mkdtemp()
import comun
import correccion as K, ortografia as O, sistema


def c(t, *a, **k):
    r = K.corregir(t, *a, **k)
    return t if r is None else t[:r[0]] + r[2] + t[r[0] + len(r[1]):]


class Autocorreccion(unittest.TestCase):
    def test_corrige(s):
        for t, r in (('y tambien', 'y también'), ('la informacion', 'la información'), ('lo qeu', 'lo que'), ('hay aveces', 'hay a veces'), ('las informaciónes', 'las informaciones'),
                     ('la SOLUCION', 'la SOLUCIÓN'), ('dijo «tambien', 'dijo «también'), ('(tambien)', '(También)'), ('la version', 'la versión'), ('manana', 'manana'), ('una manana', 'una mañana')):
            s.assertEqual(c(t, oracion=t[0] == '('), r)

    def test_no_toca(s):
        for t in ('esta', 'mas', 'solo', 'si', 'el', 'publico', 'practica', 'numero', 'ingles', 'hacia', 'papa', 'seria', 'tenia', 'sabia', 'termino', 'continuo', 'linea', 'ultimo'):
            s.assertEqual(c('y ' + t), 'y ' + t)
        for t in ('ver tambien.com', 'www.informacion', 'a@informacion', 'x_informacion', 'informacion()=', 'C:\\informacion', 'la Informacion', 'el QEU', 'infoRmacion', 'the version', 'new version of the region', 'informacion2'):
            s.assertEqual(c(t), t)

    def test_oracion(s):
        for t, r in (('hola', 'Hola'), ('¿tambien', '¿También'), ('Ya fui. luego', 'Ya fui. Luego'), ('¡Hola! como', '¡Hola! Como')): s.assertEqual(c(t), r)
        for t in ('el Sr. juan', 'pan, etc. luego', 'EE. UU. luego', 'Bueno... luego', 'art. 5. luego', 'iPhone', 'a)', 'Ya.luego', '«¿Vienes?» dijo', 'www.a.mx'): s.assertEqual(c(t), t)
        s.assertEqual(c('dos', 'uno'), 'dos'); s.assertEqual(c('dos', 'Traer:'), 'dos'); s.assertEqual(c('dos', 'Uno'), 'Dos')

    def test_interruptores_y_rechazos(s):
        s.assertEqual(c('tambien', lista=False), 'Tambien'); s.assertEqual(c('tambien', oracion=False), 'también')
        s.assertEqual(c('y tambien', rechazadas={'tambien'}), 'y tambien'); s.assertEqual(c('hola', no_mayus={('hola', '')}), 'hola')

    def test_trozos(s):
        s.assertEqual(K.en_trozos(['la in', 'formacion', ' x'], 3, 14, 'información'), ['la in', 'formación', ' x'])
        s.assertEqual(K.en_trozos(['pru', 'eva'], 0, 6, 'prueba'), ['pru', 'eba']); s.assertEqual(K.en_trozos(['ho', 'la'], 0, 4, 'holas'), ['ho', 'las'])
        for t, a, z, n in ((['ab', '', 'cd'], 1, 3, 'xyz'), (['a'], 0, 1, ''), (['ab', 'cd'], 2, 4, 'q')): s.assertEqual(''.join(K.en_trozos(t, a, z, n)), ''.join(t)[:a] + n + ''.join(t)[z:])

    def test_lista_con_diccionario(s):
        """Toda corrección lleva a palabras que existen."""
        d = O.Corrector('es_ES')
        if d.faltan: s.skipTest('sin diccionario de español')
        s.assertEqual([x for x in K.LISTA.values() if not all(map(d.bien, x.split())) and x not in ('hagámoslo', 'permítame')], [])


class Diccionario(unittest.TestCase):
    ES, EN = 'Esto es una carta con los datos de la reunión', 'This is the letter with all of the data'

    def solo(s, *hay):
        real = O.Corrector._abrir
        return patch.object(O.Corrector, '_abrir', lambda d, k: real(d, k) if k[:2] in hay else None)

    def test_sin_espanol(s):
        with s.solo('en'):
            for idiomas in (('es_MX',), ('es_MX', 'en_US'), ('en_US', 'es_MX'), ('en_US',)):
                d = O.Corrector(*idiomas); s.assertEqual(d.errores(s.ES), [], idiomas); s.assertEqual(d.falta(s.ES), 'es')
            d = O.Corrector('es_MX', 'en_US'); s.assertEqual(d.errores('cazza'), [])
            if 'en' not in d.faltan: s.assertEqual([x[2] for x in d.errores(s.EN + ' tset')], ['tset'])

    def test_con_espanol_sin_ingles(s):
        with s.solo('es'):
            d = O.Corrector('es_MX', 'en_US')
            if 'es' in d.faltan: s.skipTest('sin diccionario de español')
            s.assertEqual([x[2] for x in d.errores(s.ES + ' cazza')], ['cazza']); s.assertEqual([x[2] for x in d.errores('cazza')], ['cazza']); s.assertEqual(d.errores(s.EN), [])

    def test_sin_enchant(s):
        with patch.object(sistema, 'enchant', return_value=[]): d = O.Corrector('es_MX'); s.assertEqual((d.errores('cazza'), d.falta('cazza')), ([], 'es'))

    def test_instrucciones(s):
        f = sistema.instalar_diccionario
        s.assertEqual(f('es', False, 'ID=debian\n'), 'sudo apt install hunspell-es'); s.assertEqual(f('es', False, 'ID=linuxmint\nID_LIKE="ubuntu debian"\n'), 'sudo apt install hunspell-es')
        s.assertIn('dnf', f('es', False, 'ID=fedora\n')); s.assertIn('brew', f('es', True)); s.assertIn('hunspell-es', f('es', False, ''))

    def test_palabras(s): s.assertEqual([x[2] for x in O.palabras('Ve a https://prueva.mx, a@b.mx o x_y; ¿y «esto»? v2 f.txt iPhone')], ['Ve', 'a', 'o', 'y', 'esto'])


if __name__ == '__main__': unittest.main()
