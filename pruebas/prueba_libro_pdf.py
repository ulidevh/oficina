"""El PDF de las hojas de cálculo, hecho desde la app y sin ningún programa externo."""
import os
import re
import sys
import tempfile
import unittest
R = os.path.dirname(os.path.dirname(os.path.realpath(__file__)))
sys.path[:0] = [R, os.path.join(R, 'lib'), os.path.join(R, 'pruebas')]
import gi
gi.require_version('Gtk', '4.0')
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.pagebreak import Break
import leer_pdf
import libro
import muestra_pdf as M
import pdf_hoja


def hacer(l, nombre=None):
    """(texto de cada página, tamaños, enlaces, imágenes, avance) del PDF de un Libro."""
    f = tempfile.NamedTemporaryFile(suffix='.pdf', delete=False).name
    try:
        avance = list(pdf_hoja.pasos(l, f, None, nombre))
        return leer_pdf.paginas(f), leer_pdf.tamanos(f), leer_pdf.enlaces(f), leer_pdf.imagenes(f), avance
    finally:
        os.unlink(f)


def renglones(t):
    return t.split('\n')


def guardado(l):
    """Lo que quedaría en el archivo."""
    import zipfile
    f = tempfile.NamedTemporaryFile(suffix='.xlsx', delete=False).name
    try:
        l.guardar(f)
        with zipfile.ZipFile(f) as z:
            return {n: z.read(n) for n in z.namelist() if n != 'docProps/core.xml'}
    finally:
        os.unlink(f)


class Muestra(unittest.TestCase):
    @classmethod
    def setUpClass(c):
        f = tempfile.NamedTemporaryFile(suffix='.xlsx', delete=False).name
        M.libro().guardar(f)
        c.l = libro.Libro(f)
        os.unlink(f)
        guardado(c.l)                       # la primera vez openpyxl anota los niveles de esquema
        c.antes = guardado(c.l)
        c.p, c.t, c.enl, c.im, c.avance = hacer(c.l)
        c.ventas = [t for t in c.p if 'Producto' in t]

    def test_todas_las_filas_una_vez(s):
        l = [int(x) for t in s.ventas for x in re.findall(r'^Prod(\d+)$', t, re.M)]
        s.assertEqual(l, [i for i in range(2, 122) if i != 5])          # la 5 está escondida

    def test_titulo_repetido_y_salto_manual(s):
        s.assertGreater(len(s.ventas), 2)
        s.assertTrue(all(renglones(t).count('Producto') == 1 for t in s.ventas))
        s.assertIn('Prod30', renglones(s.ventas[0]))
        s.assertIn('Prod31', renglones(s.ventas[1]))

    def test_encabezado_y_pie(s):
        n = len(s.p)
        for i, t in enumerate(s.ventas):
            s.assertIn('Página %d de %d' % (i + 1, n), t.replace('\n', ''))
            s.assertIn('Ventas', renglones(t))
        s.assertEqual(s.avance[-1], (n, n))

    def test_formulas_y_formatos(s):
        t = renglones(s.ventas[0])
        s.assertIn('$15.00', t)         # D10
        s.assertTrue(any(x.startswith('450.00') for x in t))         # E10 = C10*D10
        s.assertIn('11/01/2026', t)

    def test_hoja_ancha_y_acostada(s):
        l = [i for i, t in enumerate(s.p) if re.search(r'^a1x\d+$', t, re.M)]
        s.assertEqual([int(x) for i in l for x in re.findall(r'^a1x(\d+)$', s.p[i], re.M)], list(range(1, 31)))
        for i in l:
            s.assertAlmostEqual(s.t[i][0], 841.9, delta=.5)
            s.assertAlmostEqual(s.t[i][1], 595.3, delta=.5)

    def test_solo_las_visibles_con_algo(s):
        s.assertFalse(any('NOSALE' in t for t in s.p))
        s.assertTrue(all(t.strip() or i for i, t in enumerate(s.p)))

    def test_textos_enlaces_graficas_e_imagen(s):
        t = next(t for t in s.p if 'Título combinado' in t)
        for x in ('Este texto largo se sale de su celda hacia la derecha', 'girado', 'VERDADERO', 'Barras acostadas', 'ene', 'Serie 1'):
            s.assertIn(x, t)
        s.assertNotIn('#', t)
        s.assertEqual(s.enl, ['https://ejemplo.mx/hoja'])
        s.assertIn((200, 100), s.im)

    def test_ajustada_al_ancho(s):
        l = [t for t in s.p if '1500' in renglones(t) or '15' in renglones(t) and 'O' in renglones(t)]
        s.assertEqual(len(l), 2)
        for t in l:
            s.assertIn('O', renglones(t))           # todas las columnas caben, con sus letras

    def test_el_libro_no_cambia(s):
        d = guardado(s.l)
        s.assertEqual([n for n in {**d, **s.antes} if d.get(n) != s.antes.get(n)], [])


class Casos(unittest.TestCase):
    def setUp(s):
        s.l = libro.Libro()
        s.h = s.l.w.active

    def llenar(s, f, c):
        for i in range(1, f + 1):
            s.h.append(['c%dx%d' % (i, k) for k in range(1, c + 1)])

    def celdas(s, t):
        return [tuple(map(int, x)) for x in re.findall(r'^c(\d+)x(\d+)$', t, re.M)]

    def test_vacio(s):
        s.assertEqual(len(hacer(s.l)[0]), 1)

    def test_area_de_impresion(s):
        s.llenar(20, 10)
        s.h.print_area = 'B2:C4,E10:E12'
        p = hacer(s.l)[0]
        s.assertEqual([s.celdas(t) for t in p], [[(f, c) for f in range(2, 5) for c in (2, 3)], [(f, 5) for f in range(10, 13)]])

    def test_salto_de_columna_y_orden(s):
        s.llenar(100, 4)
        s.h.col_breaks.append(Break(id=2))
        p = [s.celdas(t) for t in hacer(s.l)[0]]
        s.assertEqual(len({x for q in p for x in q}), 400)
        s.assertEqual({c for _, c in p[1]}, {1, 2})
        s.h.page_setup.pageOrder = 'overThenDown'
        p = [s.celdas(t) for t in hacer(s.l)[0]]
        s.assertEqual({c for _, c in p[1]}, {3, 4})

    def test_escala_y_una_sola_pagina(s):
        s.llenar(100, 12)
        n = len(hacer(s.l)[0])
        s.h.page_setup.scale = 50
        s.assertLess(len(hacer(s.l)[0]), n)
        s.h.sheet_properties.pageSetUpPr.fitToPage = True
        p = hacer(s.l)[0]
        s.assertEqual(len(p), 1)
        s.assertEqual(len(s.celdas(p[0])), 1200)

    def test_celda_mas_grande_que_la_hoja(s):
        s.h['A1'], s.h['A1'].alignment = M.palabras(400, 'w'), Alignment(wrap_text=True, vertical='top')
        s.h.column_dimensions['A'].width = 250
        s.h.row_dimensions[1].height = 400
        s.h['A2'] = 'fin'
        p = hacer(s.l)[0]
        s.assertGreater(len(p), 1)
        s.assertIn('fin', '\n'.join(p))

    def test_paginas_en_blanco_no_salen(s):
        s.h['A1'], s.h['A300'] = 'uno', 'dos'
        s.assertEqual(len(hacer(s.l)[0]), 2)

    def test_numero_que_no_cabe(s):
        s.h['A1'], s.h['A1'].number_format = 1234567.891, '#,##0.00'
        s.h.column_dimensions['A'].width = 4
        s.h['B1'] = 123456789012345
        s.h.column_dimensions['B'].width = 9
        t = hacer(s.l)[0][0]
        s.assertIn('###', t)
        s.assertRegex(t, r'1\.\d+E\+14')

    def test_condicional_combinadas_y_relleno_raro(s):
        s.h['A1'], s.h['A1'].fill = 'gris', PatternFill('gray125')
        s.h['B2'], s.h['B2'].font = 'rojo', Font(color='FF0000', u='double', vertAlign='superscript')
        s.h.merge_cells('A3:D90')
        s.h['A3'] = 'combinada larga'
        p = hacer(s.l)[0]
        s.assertEqual(sum('combinada larga' in t for t in p), 1)

    def test_dispersion_y_centrado_en_varias(s):
        from openpyxl.chart import Reference, ScatterChart, Series
        for x, y in ((1, 20), (2, 50), (3, 30)):
            s.h.append([x, y])
        g = ScatterChart()
        g.title = 'Puntos'
        g.series.append(Series(Reference(s.h, min_col=2, min_row=1, max_row=3), Reference(s.h, min_col=1, min_row=1, max_row=3), title='s'))
        s.h.add_chart(g, 'D2')
        s.h['A6'] = 'centrado en varias columnas'
        for c in 'ABCD':
            s.h[c + '6'].alignment = Alignment(horizontal='centerContinuous')
        t = '\n'.join(hacer(s.l)[0])
        for x in ('Puntos', 'centrado en varias columnas'):
            s.assertIn(x, t)
        s.assertNotIn('Excel', t)

    def test_numeracion_y_codigos(s):
        s.llenar(3, 1)
        s.h.page_setup.useFirstPageNumber, s.h.page_setup.firstPageNumber = True, 7
        s.h.oddHeader.left.text = '&F && &A'
        s.h.oddFooter.center.text = '&P+1 &"Arial,Bold"&14x&Uy'
        t = hacer(s.l, '/tmp/mi libro.xlsx')[0][0].replace('\n', '')
        s.assertIn('mi libro.xlsx & Hoja 1', t)
        s.assertIn('8 xy', t)

    def test_no_se_puede_escribir(s):
        with s.assertRaises(OSError):
            list(pdf_hoja.pasos(s.l, '/no/existe/x.pdf'))


if __name__ == '__main__':
    unittest.main()
