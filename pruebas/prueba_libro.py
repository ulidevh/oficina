import datetime as dt, io, os, sys, tempfile, unittest, zipfile
R = os.path.dirname(os.path.dirname(os.path.realpath(__file__))); sys.path[:0] = [R, os.path.join(R, 'lib')]
import libro as L, openpyxl


class P(unittest.TestCase):
    def setUp(s):
        s.l = L.Libro(); s.h = s.l.w.active
        for i, f in enumerate([['Concepto', 'Monto'], ['Renta', '$5,000'], ['Luz', '$350.50'], ['Total', '=SUMA(B2:B3)']], 1):
            for j, t in enumerate(f, 1): s.p(i, j, t)

    def p(s, f, c, t): s.l.cambio(s.h, [(f, c)], lambda: s.l.poner(s.h, f, c, t))
    def foto(s): return {k: (x.value, x.number_format, x.font.b) for k, x in s.h._cells.items()}, sorted(map(str, s.h.merged_cells.ranges)), {k: d.height for k, d in s.h.row_dimensions.items()}

    def test_captura(s):
        s.assertEqual(s.l.texto(s.h, 4, 2), '$5,351'); s.assertEqual(s.l.editable(s.h, 4, 2), '=SUMA(B2:B3)')
        s.p(5, 1, "'007"); s.assertEqual(s.h['A5'].value, '007'); s.assertEqual(s.l.editable(s.h, 5, 1), "'007")
        s.p(5, 1, '01/02/2026'); s.assertEqual([s.l.editable(s.h, 5, 1), s.l.texto(s.h, 5, 1)], ['01/02/2026'] * 2)

    def test_filas_y_deshacer(s):
        s.h.row_dimensions[3].height = 40; s.h.merge_cells('D2:E3'); s.h['B3'].font = openpyxl.styles.Font(b=True); a = s.foto()
        for eje, en, n in (('f', 3, 1), ('f', 3, -1), ('f', 2, -2), ('c', 2, 1), ('c', 1, -1), ('f', 1, 2), ('c', 4, -1)):
            s.l.mover(s.h, eje, en, n); z = s.foto(); s.l.deshacer(); s.assertEqual(s.foto(), a, (eje, en, n)); s.l.deshacer(True); s.assertEqual(s.foto(), z); s.l.deshacer()
        s.l.mover(s.h, 'f', 3, 1); s.assertEqual(s.h['B5'].value, '=SUM(B2:B4)'); s.assertEqual(s.h.row_dimensions[4].height, 40)
        s.l.mover(s.h, 'f', 2, -3); s.assertEqual(s.h['B2'].value, '=SUM(#REF!)')

    def test_rellenar(s):
        s.p(1, 4, '1'); s.p(2, 4, '3'); s.l.rellenar(s.h, (1, 4, 2, 4), (1, 4, 5, 4)); s.assertEqual([s.h.cell(i, 4).value for i in range(1, 6)], [1, 3, 5, 7, 9])
        s.p(1, 5, '=D1*2'); s.l.rellenar(s.h, (1, 5, 1, 5), (1, 5, 3, 5)); s.assertEqual(s.h['E3'].value, '=D3*2')
        s.p(1, 6, '31/01/2026'); s.l.rellenar(s.h, (1, 6, 1, 6), (1, 6, 1, 7)); s.assertEqual(s.h['G1'].value, dt.datetime(2026, 2, 1))

    def test_insertar_sin_desbordar_la_hoja(s):
        s.p(L.MAXF, 2, 'Última fila')
        s.p(1, L.MAXC, 'Última columna')
        antes = s.foto()
        for eje in ('f', 'c'):
            with s.assertRaisesRegex(L.NoSePuede, 'rebasa el límite'):
                s.l.mover(s.h, eje, 2, 1)
            s.assertEqual(s.foto(), antes)

    def test_copia_dispersa(s):
        s.p(150000, 2, '20'); celda = s.h['B150000']; celda.comment = openpyxl.comments.Comment('Nota', 'Oficina')
        celda.number_format = '0.00'
        copia = s.l.copiar(s.h, (5, 2, 150000, 3))
        s.assertEqual(set(copia), {(149995, 0)})
        s.assertEqual(copia[149995, 0], (20, 'n', celda._style, None, None))
        s.assertIsNot(copia[149995, 0][2], celda._style)

    def test_rellenar_borde(s):
        s.p(1, 4, '=$A1+B$2'); s.p(1, 5, 'anterior'); s.p(2, 4, '=D1'); s.p(3, 4, 'texto')
        s.h['D1'].number_format = '0.00'
        s.l.rellenar_borde(s.h, (1, 4, 2, 6), False)
        s.assertEqual([s.h[k].value for k in ('E1', 'F1', 'E2', 'F2')], ['=$A1+C$2', '=$A1+D$2', '=E1', '=F1'])
        s.assertEqual(s.h['E1'].number_format, '0.00')
        s.l.deshacer()
        s.assertEqual(s.h['E1'].value, 'anterior')
        s.assertNotIn((1, 6), s.h._cells)
        s.l.deshacer(True)
        s.assertEqual(s.h['F2'].value, '=F1')
        s.l.rellenar_borde(s.h, (2, 4, 3, 5), True)
        s.assertEqual([s.h['D3'].value, s.h['E3'].value], ['=D2', '=E2'])
        s.h.merge_cells('E7:F7')
        with s.assertRaises(L.NoSePuede):
            s.l.rellenar_borde(s.h, (7, 4, 7, 6), False)

    def test_convertir_en_valores(s):
        for i, t in enumerate(('=B4', '=D1+50', '="=texto"', '="#N/A"', '=NOD()', '=OFFSET(B1,0,0)'), 1):
            s.p(i, 4, t)
        antes = s.foto()
        with s.assertRaisesRegex(L.NoSePuede, 'D6'):
            s.l.convertir_en_valores(s.h, (1, 4, 6, 4))
        s.assertEqual(s.foto(), antes)
        s.assertEqual(s.l.convertir_en_valores(s.h, (1, 4, 5, 4)), 5)
        s.assertEqual([s.h[f'D{i}'].value for i in range(1, 6)], [5350.5, 5400.5, '=texto', '#N/A', '#N/A'])
        s.assertEqual([s.h[f'D{i}'].data_type for i in range(1, 6)], ['n', 'n', 's', 's', 'e'])
        s.assertEqual(s.h['D1'].number_format, s.h['B4'].number_format)
        s.l.deshacer()
        s.assertEqual(s.foto(), antes)
        s.l.deshacer(True)
        s.assertEqual(s.h['D2'].value, 5400.5)

    def test_guardar_funciones_nuevas(s):
        s.p(2, 4, '=MAX.SI.CONJUNTO(B2:B3;A2:A3;"Luz")')
        s.p(3, 4, '=DIA.LAB(FECHA(2024;1;5);1)')
        s.p(4, 4, '=NSHORA(13;30;0)')
        s.p(5, 4, '=TEXTOANTES("abc-def";"-")')
        with tempfile.TemporaryDirectory() as carpeta:
            ruta = os.path.join(carpeta, 'nuevo.xlsx')
            s.l.guardar(ruta)
            l = L.Libro(ruta)
            h = l.w.active
            s.assertEqual(h['D2'].value, '=_xlfn.MAXIFS(B2:B3,A2:A3,"Luz")')
            s.assertEqual(l.editable(h, 5, 4), '=TEXTOANTES("abc-def","-")')
            s.assertEqual(l.texto(h, 3, 4), '08/01/2024')
            s.assertEqual(l.texto(h, 4, 4), '13:30:00')
            v = openpyxl.load_workbook(ruta, data_only=True).active
            s.assertEqual([v[f'D{i}'].value for i in range(2, 6)], [350.5, dt.datetime(2024, 1, 8), dt.time(13, 30), 'abc'])

    def test_ordenar(s):
        s.l.ordenar(s.h, (2, 1, 3, 2), 1, False); s.assertEqual([s.h['A2'].value, s.h['B2'].value], ['Luz', 350.5])
        with s.assertRaises(L.NoSePuede): s.l.ordenar(s.h, (2, 1, 4, 2), 2, False)

    def test_guardar_con_resultados(s):
        s.p(6, 1, '="a"&"<b>"'); s.p(7, 1, '=1/0'); s.p(8, 1, '=LAMBDA(1)'); s.p(9, 1, '=1=1')
        f = tempfile.mktemp('.xlsx'); s.l.guardar(f); v = openpyxl.load_workbook(f, data_only=True).active; w = openpyxl.load_workbook(f).active
        s.assertEqual([v[c].value for c in ('B4', 'A6', 'A7', 'A8', 'A9')], [5350.5, 'a<b>', '#DIV/0!', None, True]); s.assertEqual(w['B4'].value, '=SUM(B2:B3)')
        l = L.Libro(f); s.assertEqual(l.texto(l.w.active, 4, 2), '$5,351'); s.assertEqual(l.riesgos, [])

    def test_no_soportada_conserva_valor(s):
        w = openpyxl.Workbook(); w.active['A1'] = '=OFFSET(B1,0,0)'; f = tempfile.mktemp('.xlsx'); w.save(f)
        z = zipfile.ZipFile(f); n = {x: z.read(x) for x in z.namelist()}; n['xl/worksheets/sheet1.xml'] = n['xl/worksheets/sheet1.xml'].replace(b'<v></v>', b'<v>99</v>').replace(b'<v/>', b'<v>99</v>').replace(b'<v />', b'<v>99</v>')
        with zipfile.ZipFile(f, 'w') as z: [z.writestr(k, v) for k, v in n.items()]
        l = L.Libro(f); s.assertEqual(l.valor(l.w.active, 1, 1), (99, False, False)); l.guardar(f)
        s.assertEqual(openpyxl.load_workbook(f, data_only=True).active['A1'].value, 99)

    def test_filtro(s):
        for i, t in enumerate(('Luz', 'Agua', '')): s.p(5 + i, 1, t); s.p(5 + i, 2, str(i + 1))
        s.assertEqual(s.l.region(s.h, 3, 1), (1, 1, 7, 2)); oc = lambda: sorted(k for k, d in s.h.row_dimensions.items() if d.hidden)
        s.l.filtrar(s.h, 'A1:B7', {}); s.l.filtrar(s.h, 'A1:B7', {1: {'Luz', ''}}); s.assertEqual(oc(), [2, 4, 6]); s.assertEqual(s.l.filtros(s.h), {1: {'Luz', ''}})
        with s.assertRaises(L.NoSePuede): s.l.ordenar(s.h, (2, 1, 7, 2), 1, False)
        with s.assertRaisesRegex(L.NoSePuede, 'encabezado de un filtro'): s.l.mover(s.h, 'f', 1, -1)
        s.l.mover(s.h, 'f', 3, 1); s.assertEqual((s.h.auto_filter.ref, s.l.filtros(s.h), oc()), ('A1:B8', {1: {'Luz', ''}}, [2, 5, 7])); s.l.deshacer(); s.assertEqual(oc(), [2, 4, 6])
        f = tempfile.mktemp('.xlsx'); s.l.guardar(f); l = L.Libro(f); h = l.w.active; s.assertEqual(l.filtros(h), {1: {'Luz', ''}}); s.assertTrue(h.row_dimensions[2].hidden)
        s.l.deshacer(); s.assertEqual(oc(), []); s.l.deshacer(True); s.assertEqual(oc(), [2, 4, 6]); s.l.filtrar(s.h, 'A1:B7', {}); s.assertEqual(oc(), [])
        s.l.mover(s.h, 'f', 2, 1); s.assertEqual(s.h.auto_filter.ref, 'A1:B8'); s.l.deshacer(); s.assertEqual(s.h.auto_filter.ref, 'A1:B7')
        s.l.guardar(f); l = L.Libro(f); l.mover(l.w.active, 'f', 2, 1); s.assertEqual(l.w.active.auto_filter.ref, 'A1:B8')
        s.l.filtrar(s.h, None, {}); s.assertIsNone(s.h.auto_filter.ref)

    def test_unir(s):
        s.l.unir(s.h, (6, 1, 6, 3)); s.assertEqual(str(s.h.merged_cells.ranges[0] if isinstance(s.h.merged_cells.ranges, list) else list(s.h.merged_cells.ranges)[0]), 'A6:C6')
        s.l.deshacer(); s.assertFalse(s.h.merged_cells.ranges)
        with s.assertRaises(L.NoSePuede): s.l.unir(s.h, (1, 1, 1, 2))


if __name__ == '__main__': unittest.main()
