"""Lectura y exportación de .ods, sin LibreOffice."""
import datetime as dt, io, os, random, re, sys, tempfile, time, unittest, zipfile
from unittest import mock
A = os.path.dirname(os.path.realpath(__file__)); R = os.path.dirname(A); sys.path[:0] = [A, R, os.path.join(R, 'lib')]
import guardado, hojas_ajenas as H, libro as L, ods_escribir as E, ods_oficina as D, openformula as O, openpyxl, sistema
from lxml import etree
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.table import Table
from prueba_libro_xls import Base, revisar_muestra

MUESTRA = open(os.path.join(A, 'muestra_hojas.ods'), 'rb').read()
RAIZ = ' '.join('xmlns:%s="%s"' % x for x in D.NS.items()) + ' xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2"'


def cambiar(datos, **partes):
    """El mismo zip con otras partes; None la quita."""
    b = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(datos)) as z, zipfile.ZipFile(b, 'w', zipfile.ZIP_DEFLATED) as r:
        nuevas = {k.replace('__', '/').replace('_xml', '.xml'): v for k, v in partes.items()}
        for n in {*z.namelist(), *nuevas}:
            v = nuevas[n] if n in nuevas else z.read(n)
            if v is not None: r.writestr(n, v)
    return b.getvalue()


def ods(tablas, estilos='', antes=''):
    """Un .ods mínimo con esas tablas."""
    b = io.BytesIO()
    with zipfile.ZipFile(b, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('mimetype', E.MIME)
        z.writestr('content.xml', '<?xml version="1.0"?>%s<office:document-content %s><office:automatic-styles>%s</office:automatic-styles><office:body><office:spreadsheet>%s'
                   '</office:spreadsheet></office:body></office:document-content>' % (antes, RAIZ, estilos, tablas))
    return b.getvalue()


def tabla(filas, nombre='Hoja'): return '<table:table table:name="%s">%s</table:table>' % (nombre, filas)


def fila(celdas, n=1): return '<table:table-row table:number-rows-repeated="%d">%s</table:table-row>' % (n, celdas)


def num(v, n=1, mas=''): return '<table:table-cell office:value-type="float" office:value="%s" table:number-columns-repeated="%d"%s/>' % (v, n, mas)


class Leer(Base):
    def leer(s, datos, nombre='prueba.ods'): return super().leer(datos, nombre)

    def test_muestra(s):
        w = s.leer(MUESTRA)
        s.assertEqual(w.avisos, [])
        revisar_muestra(s, w, 39.86)

    def test_repetidas(s):
        """Las vacías del final no ocupan memoria y las que traen dato se repiten."""
        w = s.leer(ods(tabla(fila(num(1, 3) + '<table:table-cell table:number-columns-repeated="16381"/>', 2) + fila('<table:table-cell table:number-columns-repeated="16384"/>', 1048574))))
        h = w.active
        s.assertEqual((len(h._cells), h.max_row, h.max_column, h['C2'].value), (6, 2, 3, 1))
        estilo = '<style:style style:name="c" style:family="table-cell"><style:table-cell-properties fo:background-color="#ff0000"/></style:style>'
        t = time.monotonic()
        w = s.leer(ods(tabla(fila('<table:table-cell table:style-name="c" table:number-columns-repeated="16384"/>', 1048576)), estilo))
        s.assertLessEqual(len(w.active._cells), H.TOPE_VACIAS)
        s.assertLess(time.monotonic() - t, 20)

    def test_bombas(s):
        for f in (fila(num(1, 16384), 1048576), fila(num(1, 16384)) * 200, fila('<table:table-cell table:number-columns-repeated="99999999999999999999" office:value-type="float" office:value="1"/>', 10 ** 15)):
            with mock.patch.object(H, 'TOPE_CELDAS', 100_000):
                try: w = s.leer(ods(tabla(f)))
                except ValueError as e: s.assertIn('demasiado grande', str(e))
                else: s.assertLessEqual(sum(len(h._cells) for h in w), 100_000)
        with mock.patch.object(D, 'TOPE_XML', 2 ** 20): s.falla(ods(tabla(fila('<table:table-cell/>') + ' ' * 2 ** 21)), 'demasiada memoria', 'prueba.ods')
        s.falla(cambiar(MUESTRA, styles_xml=b'<a>' + b' ' * (D.TOPE_PARTE + 1) + b'</a>'), 'demasiada memoria', 'prueba.ods')

    def test_entidades(s):
        """Ni se leen archivos ajenos ni se multiplican entidades."""
        secreto = os.path.join(s.tmp.name, 'secreto.txt')
        with open(secreto, 'w') as f: f.write('SECRETO')
        celda = '<table:table-cell office:value-type="string"><text:p>a&x;b</text:p></table:table-cell>'
        for doctype in ('<!DOCTYPE a [<!ENTITY x SYSTEM "file://%s">]>' % secreto, '<!DOCTYPE a [<!ENTITY y "zzzz"><!ENTITY x "&y;&y;&y;">]>'):
            try: w = s.leer(ods(tabla(fila(celda)), antes=doctype))
            except ValueError: continue
            t = str(w.active['A1'].value)
            s.assertNotIn('SECRETO', t)
            s.assertNotIn('zzzz', t)
        risas = '<!DOCTYPE a [<!ENTITY a0 "ja">%s<!ENTITY x "&a19;">]>' % ''.join('<!ENTITY a%d "&a%d;&a%d;&a%d;&a%d;">' % (i, *[i - 1] * 4) for i in range(1, 20))
        t = time.monotonic()
        try: s.leer(ods(tabla(fila(celda)), antes=risas))
        except ValueError: pass
        s.assertLess(time.monotonic() - t, 5)

    def test_con_clave(s):
        m = '<manifest:manifest xmlns:manifest="%s"><manifest:file-entry manifest:full-path="content.xml"><manifest:encryption-data/></manifest:file-entry></manifest:manifest>' % D.NS['manifest']
        s.falla(cambiar(MUESTRA, **{'META-INF__manifest_xml': m, 'content_xml': b'\1\2\3'}), 'tiene contraseña', 'prueba.ods')
        s.falla(cambiar(MUESTRA, **{'encrypted-package': b'x'}), 'tiene contraseña', 'prueba.ods')

    def test_no_es_una_hoja(s):
        s.falla(cambiar(MUESTRA, content_xml=None), 'no es una hoja de cálculo', 'prueba.ods')
        s.falla(cambiar(MUESTRA, content_xml='<office:document-content %s><office:body><office:text/></office:body></office:document-content>' % RAIZ), 'no es una hoja de cálculo', 'prueba.ods')
        s.falla(MUESTRA[:3000], 'está dañado', 'prueba.ods')
        s.falla(b'cualquier cosa', 'está dañado', 'prueba.ods')

    def test_danado(s):
        """Con XML roto o disparatado hay libro o un error claro."""
        azar = random.Random(3)
        with zipfile.ZipFile(io.BytesIO(MUESTRA)) as z: c = z.read('content.xml').decode()
        valores = [m.span(1) for m in re.finditer('="([^"]*)"', c)]
        for k in range(120):
            x = c
            if k % 4 == 0: x = x[:azar.randrange(len(x))]
            else:
                for _ in range(6):
                    a, z = azar.choice(valores)
                    if len(x) == len(c): x = x[:a] + azar.choice(('-1', '', '1e999', 'nan', '99999999999', 'x', "of:=[.A1", '0001-01-01', 'PT9H', '%')).ljust(z - a)[:z - a] + x[z:]
            try: L.Libro(s.leer(cambiar(MUESTRA, content_xml=x)))
            except ValueError as e: s.assertIn('No se pudo abrir', str(e))

    def test_enlace_sin_red(s):
        """Una fórmula de otro archivo conserva su valor y no se consulta nada."""
        x = '<table:table-cell table:formula="of:=[\'file:///tmp/otro.ods\'#$Hoja.A1]" office:value-type="float" office:value="8"/>'
        w = s.leer(ods(tabla(fila(x))))
        s.assertEqual((w.active['A1'].value, len(w.avisos)), (8, 1))


class Traducir(unittest.TestCase):
    CASOS = (('=SUM(A1:B2,$C$3)', 'of:=SUM([.A1:.B2];[.$C$3])'), ("='Hoja 1'!A1*2", "of:=[$'Hoja 1'.A1]*2"), ('=IF(A1>1,"a;b","c,""d""")', 'of:=IF([.A1]>1;"a;b";"c,""d""")'),
             ('=SUM(B:B)', 'of:=SUM([.B$1:.B$1048576])'), ('=SUM(2:3)', 'of:=SUM([.$A2:.$XFD3])'), ('=SUM({1,2;3,4})', 'of:=SUM({1;2|3;4})'), ('=SUM((A1:A2,C1))', 'of:=SUM(([.A1:.A2]~[.C1]))'),
             ('=SUM(A1:C3 B2:D4)', 'of:=SUM([.A1:.C3]![.B2:.D4])'), ('=_xlfn.STDEV.S(A1:A3)', 'of:=COM.MICROSOFT.STDEV.S([.A1:.A3])'), ('=-A1%^2', 'of:=-[.A1]%^2'),
             ('=NETWORKDAYS(A1,A2)', 'of:=NETWORKDAYS([.A1];[.A2])'), ('=Tasa*1.5E+20', 'of:=Tasa*1.5E+20'), ('=ROW()', 'of:=ROW()'), ('=IF(A1,,5)', 'of:=IF([.A1];;5)'),
             ('=A1&"x"', 'of:=[.A1]&"x"'), ("=SUM(Uno:Tres!B2)", 'of:=SUM([$Uno.B2:$Tres.B2])'))

    def test_ida_y_vuelta(s):
        for excel, ods_ in s.CASOS:
            with s.subTest(excel):
                s.assertEqual(O.a_ods(excel), ods_)
                s.assertEqual(O.a_excel(ods_), excel)

    def test_formatos(s):
        """Un formato de número exportado y vuelto a leer debe mostrar lo mismo."""
        valores = 0, 1, -1, 1234.567, -9876.5, .125, 45000.75, 1e6
        for f in ('0', '0.00', '#,##0', '#,##0.00', '0%', '0.0%', '0.00E+00', '# ?/?', '000', '0" kg"', '#,##0.00;[Red]-#,##0.00', '0.0;-0.0;"cero";@', '0;-0;;@', '[>100]"mucho";[<0]"menos";0',
                  '"$"#,##0.00', '[$€-2] #,##0', '#,##0,', '000-00-0000', 'dd/mm/yyyy', 'd "de" mmmm "de" yyyy', 'ddd d mmm yy', 'hh:mm', 'h:mm:ss AM/PM', '[h]:mm:ss', 'mm:ss.00', 'yyyy-mm-dd hh:mm', '@'):
            w = openpyxl.Workbook()
            for i, v in enumerate(valores, 1): w.active.cell(i, 1, v).number_format = f
            l = L.Libro(w)
            b = io.BytesIO()
            E.escribir(l, b)
            v = D.leer_bytes(b.getvalue())
            r = L.Libro(v)
            for i in range(1, len(valores) + 1):
                with s.subTest(f, valor=valores[i - 1]): s.assertEqual(r.texto(v.active, i, 1), l.texto(w.active, i, 1), v.active.cell(i, 1).number_format)


def libro_completo():
    w = openpyxl.Workbook()
    h = w.active
    h.title = 'Año 2026.v1'
    for f in (['Nombre', 'Valor', 'Fecha'], ['  con  espacios ', 1.5, dt.datetime(2026, 1, 2, 3, 4, 5)], ['<b> & "ñ" 😀', -7, dt.datetime(2025, 2, 3)],
              ['dos\nlíneas\ty tab', 1e-9, dt.time(4, 5, 6)], [True, 123456789012, dt.timedelta(hours=30)], ['#N/A', .1 + .2, False]): h.append(f)
    h['D1'] = CellRichText('normal ', TextBlock(InlineFont(b=True, color='FF1A5FB4', sz=14), 'negrita'), ' fin')
    h['D2'] = ArrayFormula('D2:D3', '=B2:B3*2')
    for i, f in enumerate(('=SUM(B2:B6)', '=A3&"<x>"', '=B2>1', '=1/0', "='Otra; hoja'!A1*2", '=IF(A2="","",5)', '=TODAY()>0', '=EDATE(C3,1)', '=_xlfn.XLOOKUP(-7,B2:B3,A2:A3)', '=Tasa*2', '=[1]Hoja!A1',
                           '=SUM(Tabla1[Monto])'), 1):
        h.cell(i, 5, f)
    h['E8'].number_format = 'dd/mm/yyyy'
    h['A1'].font = Font(name='Cambria', sz=16, b=True, i=True, u='double', strike=True, color='FFAA0000')
    h['B1'].fill = PatternFill('solid', fgColor='FF00FF00')
    h['C1'].border = Border(left=Side('dashed', color='FF123456'), bottom=Side('thick'))
    h['B2'].alignment = Alignment(horizontal='right', vertical='center', wrap_text=True, indent=1, textRotation=30)
    h['B2'].comment = Comment('Dos\nrenglones', 'Ana')
    h['B3'].hyperlink = 'https://ejemplo.mx/?a=1&b=2'
    h.merge_cells('F1:G2')
    h['F1'] = 'unidas'
    h.column_dimensions['A'].width, h.column_dimensions['C'].hidden = 33, True
    h.row_dimensions[2].height, h.row_dimensions[4].hidden = 44, True
    h.freeze_panes = 'B3'
    h.sheet_view.showGridLines = False
    o = w.create_sheet('Otra; hoja')
    o['A1'], o['Z90'] = 3, 'lejos'
    o.sheet_state = 'hidden'
    t = w.create_sheet('Tabla')
    for f in (['Mes', 'Monto', 'Doble'], ['ene', 5, '=[@Monto]*2'], ['feb', 6, '=Tabla1[[#This Row],[Monto]]*2']): t.append(f)
    t.add_table(Table(displayName='Tabla1', ref='A1:C3'))
    t.auto_filter.ref = 'A1:C3'
    w.defined_names['Tasa'] = DefinedName('Tasa', attr_text="'Otra; hoja'!$A$1")
    return w


class Escribir(Base):
    def exportar(s, w, viejos=None):
        w.viejos = viejos or {}
        s.l, s.ruta = L.Libro(w), os.path.join(s.tmp.name, 'salida.ods')
        s.avisos = E.escribir(s.l, s.ruta)
        return H.leer(s.ruta)

    def sin_calcular(s): return sum(x.data_type == 'f' and s.l.valor(h, *k)[0] == '#¿?' for h in s.l.w for k, x in h._cells.items())

    def test_ida_y_vuelta(s):
        a = libro_completo()
        z = s.exportar(a, {('Año 2026.v1', 11, 5): 77})
        l = L.Libro(z)
        s.assertEqual([(h.title, h.sheet_state) for h in z], [(h.title, h.sheet_state) for h in a])
        distintas = {('Año 2026.v1', 'E11'): 77, ('Año 2026.v1', 'E12'): '=SUM(Tabla!$B$2:$B$3)',          # otro archivo deja su valor; las tablas pasan a rangos
                     ('Tabla', 'C2'): '=Tabla!$B$2*2', ('Tabla', 'C3'): '=Tabla!$B$3*2'}
        for ha, hz in zip(a, z):
            for k, x in ha._cells.items():
                y = hz._cells.get(k)
                if type(x).__name__ == 'MergedCell': continue
                if x.value is None and y is None: continue
                v = getattr(x.value, 'text', x.value)
                w = getattr(y.value, 'text', y.value)
                v = distintas.get((ha.title, x.coordinate), v)
                with s.subTest(x.coordinate, hoja=ha.title):
                    s.assertEqual(str(w) if isinstance(v, CellRichText) else w, str(v) if isinstance(v, CellRichText) else v)
                    if x.data_type != 'f': s.assertEqual(l.texto(hz, *k), s.l.texto(ha, *k))
                    elif 'Tabla' not in str(w): s.assertEqual(l.valor(hz, *k)[0], s.l.valor(ha, *k)[0])
        x, y = a.worksheets[0], z.worksheets[0]
        s.assertEqual((y.freeze_panes, y.sheet_view.showGridLines, [str(r) for r in y.merged_cells.ranges]), ('B3', False, ['F1:G2']))
        for p in ('name', 'sz', 'b', 'i', 'u', 'strike'): s.assertEqual(getattr(y['A1'].font, p), getattr(x['A1'].font, p), p)
        s.assertEqual((l.color(y['A1'].font.color), l.color(y['B1'].fill.fgColor), l.color(y['C1'].border.left.color)), ('AA0000', '00FF00', '123456'))
        s.assertEqual((y['C1'].border.left.style, y['C1'].border.bottom.style, y['C1'].border.top), ('dashed', 'thick', None))
        q = y['B2'].alignment
        s.assertEqual((q.horizontal, q.vertical, q.wrap_text, q.textRotation), ('right', 'center', True, 30))
        s.assertEqual((y['B2'].comment.text, y['B2'].comment.author, y['B3'].hyperlink.target), ('Dos\nrenglones', 'Ana', 'https://ejemplo.mx/?a=1&b=2'))
        s.assertAlmostEqual(y.column_dimensions['A'].width, 33, delta=.1)
        s.assertTrue(y.column_dimensions['C'].hidden and y.row_dimensions[4].hidden and y.row_dimensions[2].height == 44)
        s.assertEqual((y['D2'].value.ref, y['D1'].value[1].font.color.rgb, y['D1'].value[1].font.sz), ('D2:D3', 'FF1A5FB4', 14))
        s.assertEqual((z['Tabla'].auto_filter.ref, z.defined_names['Tasa'].attr_text), ('A1:C3', "'Otra; hoja'!$A$1"))
        s.assertEqual(s.avisos, ['1 fórmulas no existen en .ods y se guardaron con su resultado', '%d fórmulas van sin resultado: se calcularán al abrir el archivo' % s.sin_calcular()])

    def test_estructura(s):
        """mimetype va primero y sin comprimir, y todas las partes son XML válido."""
        s.exportar(libro_completo())
        with zipfile.ZipFile(s.ruta) as z:
            i = z.infolist()[0]
            s.assertEqual((i.filename, i.compress_type, z.read(i)), ('mimetype', zipfile.ZIP_STORED, E.MIME.encode()))
            for n in z.namelist()[1:]: etree.fromstring(z.read(n))
            s.assertEqual(set(re.findall('full-path="([^"/][^"]*)"', z.read('META-INF/manifest.xml').decode())) | {'mimetype', 'META-INF/manifest.xml'}, set(z.namelist()))

    def test_muestra_de_ida_y_vuelta(s):
        for n, ancho in (('muestra_hojas.ods', 39.86), ('muestra_hojas.xls', 30)):
            with s.subTest(n):
                w = H.leer(os.path.join(A, n))
                revisar_muestra(s, s.exportar(w, w.viejos), ancho)

    def test_lo_que_no_va(s):
        w = openpyxl.Workbook()
        v = DataValidation(type='list', formula1='"a,b"')
        w.active.add_data_validation(v)
        v.add('A1')
        s.exportar(w)
        s.assertEqual(s.avisos, ['No van en el .ods: listas y validaciones'])

    def test_no_toca_el_libro(s):
        w = libro_completo()
        antes = {(h.title, k): (str(x.value), x.style_id) for h in w for k, x in h._cells.items() if type(x).__name__ != 'MergedCell'}
        s.exportar(w)
        s.assertEqual(antes, {(h.title, k): (str(x.value), x.style_id) for h in w for k, x in h._cells.items() if type(x).__name__ != 'MergedCell'})

    def test_desde_otro_hilo(s):
        """La foto de un libro grande da el mismo contenido que exportarlo directo."""
        directo = s.exportar(libro_completo())
        ruta = os.path.join(s.tmp.name, 'foto.ods')
        E.de_foto(guardado.congelar(s.l), ruta)
        z = H.leer(ruta)
        todo = lambda h: {k: str(getattr(x.value, 'text', x.value)).replace('0.30000000000000004', '0.3') for k, x in h._cells.items()}          # .xlsx guarda 15 cifras
        for a, b in zip(directo, z): s.assertEqual(todo(a), todo(b))

    def test_sin_libreoffice(s):
        """Nada de esto llama a otro programa."""
        with mock.patch.object(sistema, 'soffice', lambda: None), mock.patch('subprocess.Popen', side_effect=AssertionError('llamó a otro programa')), \
                mock.patch.dict(os.environ, PATH=''):
            for n in ('muestra_hojas.ods', 'muestra_hojas.xls'):
                w = H.leer(os.path.join(A, n))
                s.assertEqual(s.exportar(w, w.viejos)['Datos']['A10'].value, '=SUM(B2:B7)')


if __name__ == '__main__': unittest.main()
