"""Lectura de .xls: la muestra que hizo LibreOffice y casos armados a mano (muestra_xls.py)."""
import datetime as dt, io, os, random, sys, tempfile, time, unittest
from struct import pack
A = os.path.dirname(os.path.realpath(__file__)); R = os.path.dirname(A); sys.path[:0] = [A, R, os.path.join(R, 'lib')]
import hojas_ajenas as H, libro as L, muestra_xls as M, ole, openpyxl
from muestra_xls import formula, numero, reg

MUESTRA = open(os.path.join(A, 'muestra_hojas.xls'), 'rb').read()


class Base(unittest.TestCase):
    def setUp(s):
        s.tmp = tempfile.TemporaryDirectory()
        s.addCleanup(s.tmp.cleanup)

    def leer(s, datos, nombre='prueba.xls'):
        ruta = os.path.join(s.tmp.name, nombre)
        with open(ruta, 'wb') as f: f.write(datos)
        return H.leer(ruta)

    def hoja(s, registros, **d):
        s.w = s.leer(M.ole(M.libro([('Hoja', registros, 0)], **d)))
        return s.w.worksheets[0]

    def falla(s, datos, dice, nombre='prueba.xls'):
        with s.assertRaises(ValueError) as e: s.leer(datos, nombre)
        s.assertIn('No se pudo abrir «%s»' % nombre, str(e.exception))
        s.assertIn(dice, str(e.exception))


def revisar_muestra(s, w, ancho=30):
    """Lo que debe salir igual de la muestra en .xls y en .ods (ahí LibreOffice escribe el ancho en pulgadas, con la letra que tenía)."""
    h, l = w['Datos'], L.Libro(w)
    s.assertEqual(w.sheetnames, ['Datos', 'Hoja dos', "Oculta d'or"])
    s.assertEqual([x.sheet_state for x in w], ['visible', 'visible', 'hidden'])
    s.assertEqual([h.cell(2, c).value for c in range(1, 10)], ['Año ñandú 2', 2.5, dt.datetime(2026, 2, 15), dt.time(10, 30), True, .02, 2469,
                                                               dt.datetime(2026, 1, 2, 13, 45, 10), dt.timedelta(hours=22, minutes=5)])
    s.assertEqual([l.texto(h, 2, c).replace('\xa0', '') for c in range(2, 10)],
                  ['2.5', '15/02/2026', '10:30', 'VERDADERO', '2.00%', '$2,469.00', '2026-01-02 13:45:10', '22:05:00'])
    s.assertEqual([h.cell(10, c).value.replace('FALSE()', 'FALSE').replace('TRUE()', 'TRUE') for c in range(1, 18)], [
        '=SUM(B2:B7)', "='Hoja dos'!A1*2", '=IF(B2>1,"sí ""x""","no")', '=1/0', '=VLOOKUP("b",\'Hoja dos\'!$A$3:$B$5,2,FALSE)', '=B2&" kg"', '=SUM(B:B)',
        '=_xlfn.TEXTJOIN(", ",TRUE,A2:A4)', '=TasaIVA*100', '=-2^2+10%', '=EDATE(C2,1)', '=NOT(TRUE)', '=_xlfn.IFS(B2>5,"a",TRUE,"b")', '=ROUND(AVERAGE(B2:B7,B2),2)',
        '=SUM((B2:B3,B5))', '=SUM({1,2;3,4})', '=INDEX(B2:B7,2)'])
    s.assertEqual([l.texto(h, 10, c) for c in (1, 2, 3, 4, 5, 7, 9, 11, 17)], ['33.75', '42', 'sí "x"', '#DIV/0!', '2', '75.75', '2100', '15/03/2026', '3.75'])
    s.assertEqual((h['A12'].value.ref, h['A12'].value.text), ('A12:A12', '=SUM(B2:B4*2)'))
    s.assertEqual(w.viejos['Datos', 10, 1], 33.75)
    s.assertEqual([str(x) for x in h.merged_cells.ranges], ['A14:C15'])
    s.assertEqual((h['A17'].value, h['A18'].value, str(h['A19'].value), h['A23'].value), ('dos\nlíneas  y   espacios', '  sangría', 'uno dos tres', '007'))
    s.assertEqual((h['A19'].value[1].font.b, h['A19'].value[1].font.color.rgb), (True, 'FF00FF00'))
    s.assertEqual((h['A20'].hyperlink.target, h['A21'].hyperlink.location), ('https://ejemplo.mx/a?b=1&c=2', "'Hoja dos'!B2"))
    s.assertEqual((h['B3'].comment.text, h['A22'].value, h['A22'].data_type), ('Revisar\ncon Ana', '#N/A', 'e'))
    s.assertEqual([l.texto(h, f, 1) for f in (25, 26, 28, 29, 30, 32)], ['(1,234.57)', '1.23E+07', '005', '3 kg', '5 de marzo de 2026', 'cero'])
    x = h['A1'].font
    s.assertEqual((x.name, x.sz, x.b, x.i, x.strike, x.u, l.color(x.color)), ('Arial', 14, True, True, True, 'single', 'FF0000'))
    s.assertEqual((h['B1'].fill.fill_type, l.color(h['B1'].fill.fgColor)), ('solid', 'FFFF00'))
    b = h['C1'].border
    s.assertEqual((b.left.style, b.right.style, b.top.style, b.bottom.style, l.color(b.left.color)), ('thin', 'medium', 'thick', 'double', '0000FF'))
    a = h['D1'].alignment
    s.assertEqual((a.horizontal, a.vertical, a.wrap_text, a.textRotation, int(h['E1'].alignment.indent)), ('center', 'top', True, 45, 2))
    s.assertAlmostEqual(h.column_dimensions['A'].width, ancho, delta=.2)
    s.assertAlmostEqual(h.row_dimensions[3].height, 40, delta=.5)
    s.assertTrue(h.column_dimensions['M'].hidden and h.row_dimensions[5].hidden)
    s.assertEqual(w["Oculta d'or"]['A1'].value, '=Datos!A10')
    s.assertEqual(w.defined_names['TasaIVA'].attr_text, "'Hoja dos'!$A$1")


class Xls(Base):
    def test_muestra(s):
        w = s.leer(MUESTRA)
        s.assertEqual(w.avisos, [])
        revisar_muestra(s, w)

    def test_guardar_y_reabrir(s):
        l = L.Libro(s.leer(MUESTRA))
        ruta = os.path.join(s.tmp.name, 'x.xlsx')
        l.guardar(ruta)
        w = openpyxl.load_workbook(ruta, rich_text=True)
        w.viejos = L.Libro(ruta).viejos
        revisar_muestra(s, w)

    def test_numeros(s):
        rk = lambda v, x100=0: pack('<i', int(v) << 2 | 2 | x100)
        doble = lambda v, x100=0: pack('<I', int.from_bytes(pack('<d', v)[4:], 'little') & ~3 | x100)
        h = s.hoja(reg(0x27E, pack('<HHH', 0, 0, 0) + rk(-7)) + reg(0x27E, pack('<HHH', 0, 1, 0) + rk(12345, 1)) + numero(0, 2, 1e300) +
                   reg(0xBD, pack('<HH', 1, 0) + b''.join(pack('<H', 0) + x for x in (rk(5), doble(1.5), doble(250, 1), rk(-1, 1))) + pack('<H', 3)))
        s.assertEqual([h.cell(1, c).value for c in (1, 2, 3)], [-7, 123.45, 1e300])
        s.assertEqual([h.cell(2, c).value for c in (1, 2, 3, 4)], [5, 1.5, 2.5, -.01])

    def test_fechas_1900_y_1904(s):
        d = dict(estilos=M.xf() + M.xf(formato=14) + M.xf(formato=22) + M.xf(formato=20))
        registros = numero(0, 0, 45000, 1) + numero(1, 0, 45000.5, 2) + numero(2, 0, .25, 3)
        h = s.hoja(registros, **d)
        s.assertEqual([h.cell(f, 1).value for f in (1, 2, 3)], [dt.datetime(2023, 3, 15), dt.datetime(2023, 3, 15, 12), dt.time(6)])
        h = s.hoja(registros, base1904=True, **d)
        s.assertEqual([h.cell(f, 1).value for f in (1, 2, 3)], [dt.datetime(2027, 3, 16), dt.datetime(2027, 3, 16, 12), dt.time(6)])

    def test_cadenas_partidas(s):
        """Un texto puede seguir en CONTINUE, y ahí cambiar de una a dos posiciones por letra."""
        a, b = 'x' * 10 + 'ñandú', 'corto'
        sst = reg(0xFC, pack('<II', 3, 3) + pack('<HB', 15, 0) + b'x' * 10) + reg(0x3C, b'\1' + 'ñandú'.encode('utf-16-le') + pack('<HB', 5, 0)) + reg(0x3C, b'\0' + b'corto')
        sst += reg(0x3C, pack('<HBHI', 4, 0x0D, 1, 3) + 'día!'.encode('utf-16-le') + pack('<HH', 0, 0) + b'\1\2\3')
        h = s.hoja(b''.join(reg(0xFD, pack('<HHHI', i, 0, 0, i)) for i in range(4)), globales=sst)
        s.assertEqual([str(h.cell(i, 1).value) for i in (1, 2, 3)], [a, b, 'día!'])
        s.assertIsNone(h['A4'].value)          # apunta a un texto que no existe
        largos = ['a' * 9000, 'é' * 20000, 'Ж' * 9000]
        cuerpo, partes, hueco = b'', [], 8224 - 8
        for t in largos:                       # como lo escribe Excel: cada trozo repite el ancho
            ancho = 2 if 'Ж' in t else 1
            q = t.encode('utf-16-le' if ancha(t) else 'latin-1')
            cuerpo += pack('<HB', len(t), ancho - 1)
            hueco -= 3
            while q:
                n = min(hueco // ancho * ancho, len(q))
                cuerpo, q, hueco = cuerpo + q[:n], q[n:], hueco - n
                if q: partes.append(cuerpo); cuerpo, hueco = bytes([ancho - 1]), 8223
        partes.append(cuerpo)
        sst = reg(0xFC, pack('<II', 3, 3) + partes[0]) + b''.join(reg(0x3C, p) for p in partes[1:])
        h = s.hoja(b''.join(reg(0xFD, pack('<HHHI', i, 0, 0, i)) for i in range(3)), globales=sst)
        s.assertEqual([h.cell(i, 1).value for i in (1, 2, 3)], largos)
        s.assertEqual(s.w.avisos, [])

    def test_formulas_compartidas_y_de_matriz(s):
        exp = b'\1' + pack('<HH', 0, 1)
        r = numero(0, 0, 2.0) + numero(1, 0, 3.0)
        r += formula(0, 1, exp, 4.0) + reg(0x4BC, pack('<HHBBBB', 0, 1, 1, 1, 0, 2) + pack('<H', 11) + b'\x4C' + pack('<HH', 0, 0xC0FF) + b'\x1E\2\0\5\x1E\1')
        h = s.hoja(r)
        s.assertEqual(h['B1'].value, 4.0)          # fichas cortadas: queda el valor
        s.assertEqual(s.w.avisos, ['1 fórmulas no se pudieron leer y se quedaron con su resultado'])
        f = b'\x4C' + pack('<HH', 0, 0xC0FF) + b'\x1E\2\0\5'          # la celda de la izquierda * 2
        r = numero(0, 0, 2.0) + numero(1, 0, 3.0) + formula(0, 1, exp, 4.0) + reg(0x4BC, pack('<HHBBBBH', 0, 1, 1, 1, 0, 2, len(f)) + f) + formula(1, 1, exp, 6.0)
        f = b'\x25' + pack('<HHHH', 0, 1, 0xC000, 0xC000) + b'\x1E\2\0\5'
        r += formula(0, 2, b'\1' + pack('<HH', 0, 2), 4.0) + reg(0x221, pack('<HHBBHIH', 0, 1, 2, 2, 0, 0, len(f)) + f) + formula(1, 2, b'\1' + pack('<HH', 0, 2), 6.0)
        h = s.hoja(r)
        s.assertEqual((h['B1'].value, h['B2'].value), ('=A1*2', '=A2*2'))
        s.assertEqual((h['C1'].value.ref, h['C1'].value.text, h['C2'].value), ('C1:C2', '=A1:A2*2', 6))
        s.assertEqual((s.w.viejos['Hoja', 2, 2], s.w.avisos), (6, []))
        l = L.Libro(s.w)
        s.assertEqual(l.texto(h, 2, 2), '6')

    def test_resultados_guardados(s):
        r = formula(0, 0, b'\x17\2\0ab', b'\0' + bytes(5) + b'\xff\xff') + reg(0x207, M.texto('sí'))
        r += formula(1, 0, b'\x7F', b'\1\0\1\0\0\0\xff\xff') + formula(2, 0, b'\x7F', b'\2\0\7\0\0\0\xff\xff') + formula(3, 0, b'\x1D\1', b'\1\0\1\0\0\0\xff\xff')
        r += reg(0x205, pack('<HHHBB', 4, 0, 0, 1, 0)) + reg(0x205, pack('<HHHBB', 5, 0, 0, 42, 1))
        h = s.hoja(r)
        s.assertEqual([h.cell(f, 1).value for f in range(1, 7)], ['="ab"', True, '#DIV/0!', True, True, '#N/A'])
        s.assertEqual([h.cell(f, 1).data_type for f in range(1, 7)], ['f', 'b', 'e', 'b', 'b', 'e'])
        s.assertEqual(s.w.viejos, {('Hoja', 1, 1): 'sí'})
        s.assertEqual(s.w.avisos, ['2 fórmulas no se pudieron leer y se quedaron con su resultado'])

    def test_vista_medidas_y_notas(s):
        r = reg(0x55, pack('<H', 12)) + reg(0x7D, pack('<HHHHHH', 1, 2, 20 * 256, 0, 1, 0)) + reg(0x208, pack('<HHHHHHI', 4, 0, 1, 600, 0, 0, 0x40))
        r += numero(0, 0, 1) + reg(0xE5, pack('<HHHHH', 1, 2, 3, 0, 1)) + reg(0x23E, pack('<H', 0x0C) + bytes(16)) + reg(0x41, pack('<HHHHH', 1, 2, 2, 1, 0))
        r += reg(0x5D, pack('<HHHHH', 0x15, 18, 0x19, 7, 0) + bytes(12)) + reg(0x1B6, pack('<HHIHHI', 0, 0, 0, 0, 4, 16).ljust(18, b'\0')) + reg(0x3C, b'\0nota') + reg(0x3C, bytes(16))
        r += reg(0x1C, pack('<HHHH', 0, 0, 0, 7) + M.texto('Ana') + b'\0')
        h = s.hoja(r)
        s.assertEqual((h.freeze_panes, h.sheet_view.showGridLines), ('B3', False))
        s.assertEqual([str(x) for x in h.merged_cells.ranges], ['A3:B4'])
        s.assertEqual((h.column_dimensions['B'].width, h.column_dimensions['C'].hidden, h.row_dimensions[5].height), (20, True, 30))
        s.assertEqual((h['A1'].comment.text, h['A1'].comment.author), ('nota', 'Ana'))

    def test_excel_5(s):
        r = numero(0, 0, 2.5) + reg(0x204, pack('<HHHH', 1, 0, 0, 3) + 'año'.encode('cp1252'))
        r += formula(0, 1, b'\x44' + pack('<HB', 0xC000, 0) + b'\x1E\2\0\5', 5.0) + formula(1, 1, b'\x25' + pack('<HHBB', 0xC000, 0xC001, 0, 0) + b'\x42\1\4\0', 2.5)
        b = M.libro([('Uno', r, 0), ('Dos', numero(3, 3, 9.0), 1)], biff8=False)
        for datos in (M.ole(b, 'Book'), b):          # Excel 5 también podía guardar sin contenedor
            w = s.leer(datos)
            h = w['Uno']
            s.assertEqual((h['A1'].value, h['A2'].value, h['B1'].value, h['B2'].value), (2.5, 'año', '=A1*2', '=SUM(A1:A2)'))
            s.assertEqual((w['Dos']['D4'].value, w['Dos'].sheet_state, w.avisos), (9, 'hidden', []))


def ancha(t): return any(ord(x) > 255 for x in t)


class Rechazos(Base):
    def test_con_clave(s):
        b = M.libro([('Hoja', numero(0, 0, 1.0), 0)], globales=reg(0x2F, pack('<HHHH', 1, 1, 1, 1)))
        s.falla(M.ole(b), 'tiene contraseña')
        s.falla(M.ole({'EncryptedPackage': b'x' * 5000, 'EncryptionInfo': b'x'}), 'tiene contraseña')

    def test_no_es_una_hoja(s):
        s.falla(M.ole(b'x' * 5000, 'WordDocument'), 'es un documento de Word')
        s.falla(M.ole(b'x' * 5000, 'Otra'), 'no es una hoja de cálculo')
        s.falla(b'', 'está vacío')
        s.falla(b'%PDF-1.4 cosas', 'está dañado o no es una hoja')
        s.falla(bytes(range(256)) * 9, 'está dañado o no es una hoja')
        s.falla(b'\x09\x04\x06\0\0\0\x10\0\0\0', 'anterior a la 5')
        s.falla(b'<?xml version="1.0"?><Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"/>', 'Excel 2003 en XML')
        with s.assertRaises(FileNotFoundError): H.leer(os.path.join(s.tmp.name, 'no.xls'))

    def test_pagina_web(s):
        t = '<html><head><meta charset="iso-8859-1"></head><body><table><tr><th colspan=2>Año</th></tr><tr><td rowspan="2">a<br>b</td><td>1,250.50</td></tr><tr><td>007</td></tr></table>'
        w = s.leer(t.encode('latin-1'))
        h = w.active
        s.assertEqual([h['A1'].value, h['A2'].value, h['B2'].value, h['B3'].value], ['Año', 'a\nb', 1250.5, '007'])
        s.assertEqual(sorted(str(x) for x in h.merged_cells.ranges), ['A1:B1', 'A2:A3'])
        s.assertEqual(w.avisos, ['El archivo es en realidad una página web: se abrieron sus tablas'])
        s.falla(b'<html><body>Nada</body></html>', 'página web sin tablas')

    def test_texto_separado(s):
        w = s.leer('Código\tPrecio\r\n007\t2.5\r\n'.encode('cp1252'))
        s.assertEqual([[x.value for x in f] for f in w.active.iter_rows()], [['Código', 'Precio'], ['007', 2.5]])
        s.assertEqual(w.avisos[0], '«prueba.xls» es en realidad texto separado, como un CSV')

    def test_xlsx_con_otra_extension(s):
        w, b = openpyxl.Workbook(), io.BytesIO()
        w.active['A1'] = '=1+1'
        w.save(b)
        w = s.leer(b.getvalue())
        s.assertEqual((w.active['A1'].value, w.avisos), ('=1+1', ['«prueba.xls» es en realidad un archivo .xlsx']))


class Danados(Base):
    def test_ole_con_vueltas(s):
        b = bytearray(M.ole(b'x' * 5000))
        fat = b.rindex(pack('<I', 1) + pack('<I', 2) + pack('<I', 3))
        b[fat + 4:fat + 8] = pack('<I', 0)          # el sector 1 regresa al 0
        o = ole.Ole(bytes(b))
        s.assertEqual(o.nombres(), ['Workbook'])
        with s.assertRaises(ValueError):
            o.b, o.dir[1] = o.b, (*o.dir[1][:3], 10 ** 9, *o.dir[1][4:])
            o.leer('Workbook')
        with s.assertRaises(KeyError): o.leer('nada')
        for n in (0, 8, 100, 511, 600): s.assertRaises(ValueError, ole.Ole, bytes(b)[:n])

    def test_cortado(s):
        """Un archivo incompleto da lo que se pudo leer, o un error claro; nunca otra excepción ni un bucle."""
        abiertos = 0
        for n in range(0, len(MUESTRA), 397):
            try: abiertos += bool(s.leer(MUESTRA[:n]).avisos)
            except ValueError as e: s.assertIn('No se pudo abrir', str(e))
        b = M.libro([('Hoja', numero(0, 0, 1.0) + numero(1, 0, 2.0), 0)])
        w = s.leer(M.ole(b[:-10]))          # el relleno de ceros no es un registro
        s.assertEqual((w.active['A1'].value, w.avisos), (1, ['El archivo está incompleto: se abrió lo que se pudo leer']))

    def test_bytes_cambiados(s):
        azar, t = random.Random(7), time.monotonic()
        libro = ole.Ole(MUESTRA).leer('Workbook')
        for k in range(250):
            b = bytearray(MUESTRA if k % 2 else libro)
            for _ in range(azar.choice((1, 3, 20))): b[azar.randrange(len(b))] = azar.choice((0, 1, 127, 255, azar.randrange(256)))
            try: L.Libro(s.leer(bytes(b) if k % 2 else M.ole(bytes(b))))
            except ValueError as e: s.assertIn('No se pudo abrir', str(e))
        s.assertLess(time.monotonic() - t, 60)

    def test_demasiado_grande(s):
        una = reg(0xBE, pack('<HH', 0, 0) + bytes(2 * 256) + pack('<H', 255))
        estilo = M.xf() + M.xf(formato=14)
        muchas = b''.join(reg(0xBE, pack('<HH', f, 0) + b'\1\0' * 256 + pack('<H', 255)) for f in range(1500))
        s.assertEqual(s.hoja(una + numero(0, 0, 1.0)).max_row, 1)
        w = s.leer(M.ole(M.libro([('Hoja', muchas, 0)], estilos=estilo)))
        s.assertLessEqual(len(w.active._cells), H.TOPE_VACIAS)


if __name__ == '__main__': unittest.main()
