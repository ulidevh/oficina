"""CSV sin LibreOffice: codificación, separador, tipos y vuelta completa."""
import datetime as dt, os, sys, tempfile, unittest
R = os.path.dirname(os.path.dirname(os.path.realpath(__file__))); sys.path[:0] = [R, os.path.join(R, 'lib')]
import csv_oficina as C, libro as L, openpyxl


class Csv(unittest.TestCase):
    def setUp(s):
        t = tempfile.TemporaryDirectory()
        s.addCleanup(t.cleanup)
        s.f = os.path.join(t.name, 'Ventas 2026.csv')

    def lee(s, b):
        with open(s.f, 'wb') as f: f.write(b if isinstance(b, bytes) else b.encode())
        return [[c.value for c in f] for f in C.leer(s.f).active.iter_rows()]

    def test_codificacion_y_separador(s):
        for cod in ('utf-8', 'utf-8-sig', 'cp1252', 'utf-16'):
            for sep in ',;\t':
                s.assertEqual(s.lee('Año{0}Niño\r\n1{0}"a{0} ""b""\nc"\r\n'.format(sep).encode(cod)), [['Año', 'Niño'], [1, 'a%s "b"\nc' % sep]], (cod, sep))
        s.assertEqual(s.lee('sep=;\r\na,b;c\n'), [['a,b', 'c']])
        s.assertEqual(s.lee('uno, dos y tres; cuatro\ncinco; seis\n'), [['uno, dos y tres', ' cuatro'], ['cinco', ' seis']])
        s.assertEqual(s.lee('Nombre\nAna\n'), [['Nombre'], ['Ana']])
        s.assertEqual((s.lee(''), C.leer(s.f).active.title), ([], 'Ventas 2026'))

    def test_nada_se_pierde(s):
        t = ['007', '12345678901234567', '+525512345678', '1E5', '=1+1', '55-1234', '1/2', '-', '00:61', '@x', ' con espacios ', "'comilla"]
        s.assertEqual(s.lee(','.join(t))[0], t)
        h = C.leer(s.f).active
        s.assertEqual({c.data_type for c in h[1]}, {'s'})
        l = L.Libro(C.leer(s.f))
        s.assertEqual([l.texto(l.w.active, 1, c) for c in range(1, 6)], t[:5])

    def test_tipos(s):
        s.assertEqual(s.lee('12,-3.5,1.50,"1,234.5","$5,000",50%,31/12/2026,2026-12-31,10:30,VERDADERO,0.1234567890123456789')[0],
                      [12, -3.5, 1.5, 1234.5, 5000, .5, dt.datetime(2026, 12, 31), dt.datetime(2026, 12, 31), dt.time(10, 30), True, 0.12345678901234568])
        h = C.leer(s.f).active
        s.assertEqual([h.cell(1, c).number_format for c in (3, 4, 5, 6, 7, 8)], ['0.00', '#,##0.0', '"$"#,##0', '0%', 'dd/mm/yyyy', 'yyyy-mm-dd'])
        s.assertEqual(s.lee('a;12,5;1.234,56\nb;3,25;7\n'), [['a', 12.5, 1234.56], ['b', 3.25, 7]])
        s.assertEqual(s.lee('a;1,234;5\nb;2,345;7\n'), [['a', '1,234', 5], ['b', '2,345', 7]], 'no se sabe si es coma decimal')
        s.assertEqual(s.lee('a,03/04/2026\nb,12/31/2026\n'), [['a', '03/04/2026'], ['b', '12/31/2026']], 'mes/día: no se adivina')

    def test_escribir(s):
        l = L.Libro()
        h = l.w.active
        for k, t in {(1, 1): 'Año', (1, 2): "'007", (2, 1): '$5,350.50', (2, 2): '=A2*2', (3, 1): '1/12/2026', (3, 2): '=A3+1', (4, 1): 'a, "b"', (4, 2): '=1/0', (5, 1): '50%', (5, 2): '=1=1', (6, 2): '=OFFSET(A1,0,0)', (7, 3): '=1/3'}.items():
            l.cambio(h, [k], lambda: l.poner(h, *k, t))
        h['C1'] = 42
        h['C1'].number_format = '00000'
        s.assertEqual(C.escribir(h, s.f), 1)
        with open(s.f, 'rb') as f: b = f.read()
        s.assertTrue(b.startswith(b'\xef\xbb\xbf'))
        s.assertEqual(b.decode('utf-8-sig').split('\r\n'), ['Año,007,00042', '5350.5,10701,', '01/12/2026,02/12/2026,', '"a, ""b""",#DIV/0!,', '0.5,VERDADERO,', ',,', ',,0.3333333333333333', ''])
        w = C.leer(s.f).active
        s.assertEqual([w['B1'].value, w['A2'].value, w['B3'].value, w['C7'].value], ['007', 5350.5, dt.datetime(2026, 12, 2), 1 / 3])

    def test_vacia(s):
        C.escribir(openpyxl.Workbook().active, s.f)
        s.assertEqual(C.leer(s.f).active._cells, {})


if __name__ == '__main__': unittest.main()
