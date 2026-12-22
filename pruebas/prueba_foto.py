"""Guardar una hoja desde su copia congelada debe dar el mismo archivo que guardarla directamente."""
import datetime as dt, os, sys, tempfile, unittest, zipfile
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.realpath(__file__)))); sys.path.insert(1, os.path.join(sys.path[0], 'lib'))
import openpyxl
from lxml import etree
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment
from openpyxl.drawing.image import Image
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.table import Table
from PIL import Image as Foto
import guardado, libro as L


def libro_completo(carpeta):
    """Un archivo con una de cada cosa que pasa por la escritura de celdas o de la hoja."""
    w = openpyxl.Workbook()
    h = w.active
    h.title = 'Datos & más'
    for f in (['Nombre', 'Valor', 'Fecha'], ['  con espacios ', 1.5, dt.datetime(2026, 1, 2, 3, 4, 5)], ['<b> & "ñ" 😀', -7, dt.date(2025, 2, 3)],
              ['dos\nlíneas\rretorno', 1e-9, dt.time(4, 5, 6)], [True, 123456789012345678, dt.timedelta(hours=30)], ['#N/A', 0.1 + 0.2, None]):
        h.append(f)
    h['D1'] = CellRichText('normal ', TextBlock(InlineFont(b=True), 'negrita'))
    h['D2'] = ArrayFormula('D2:D3', '=B2:B3*2')
    for i, f in enumerate(('=SUM(B2:B6)', '=A3&"<x>"', '=B2>1', '=1/0', '=FUNCION.RARA(B2)', "='Otra hoja'!A1*2", '=LEN(D1)', '=IF(A2="","",5)', '=NOTIENE'), 1):
        h.cell(i, 5, f)
    h['F1'] = 'enlace'
    h['F1'].hyperlink = 'https://ejemplo.mx/?a=1&b=2'
    h['F2'] = '=1+1'
    h['F2'].hyperlink = 'https://ejemplo.mx'
    h['F3'].comment = Comment('Nota', 'Ana')
    h['F4'].fill = PatternFill('solid', fgColor='FFFF00')
    h['A1'].font = Font(b=True)
    h['B2'].number_format = '0.00%'
    h.row_dimensions[2].height = 40
    h.row_dimensions[30].height = 50
    h.column_dimensions['B'].width = 25
    h.merge_cells('A12:C13')
    h.freeze_panes = 'B2'
    h.conditional_formatting.add('B2:B6', CellIsRule(operator='lessThan', formula=['0'], font=Font(color='FF0000')))
    v = DataValidation(type='whole', operator='greaterThan', formula1='0')
    h.add_data_validation(v)
    v.add('B2:B6')
    g = BarChart()
    g.add_data(Reference(h, min_col=2, min_row=1, max_row=5))
    h.add_chart(g, 'H2')
    i = os.path.join(carpeta, 'i.png')
    Foto.new('RGB', (30, 20), (9, 90, 200)).save(i)
    h.add_image(Image(i), 'H20')
    o = w.create_sheet('Otra hoja')
    for x in ([1, 2], [3, 4]): o.append(x)
    t = w.create_sheet('Tabla')
    for x in (['a', 'b'], [1, 2]): t.append(x)
    t.add_table(Table(displayName='T1', ref='A1:B2'))
    w.create_sheet('Vacía')
    r = os.path.join(carpeta, 'todo.xlsx')
    w.save(r)
    return r


def partes(ruta):
    with zipfile.ZipFile(ruta) as z:
        assert z.testzip() is None
        return {n: etree.tostring(etree.fromstring(z.read(n)), method='c14n') if n.endswith(('.xml', '.rels', '.vml')) else z.read(n)
                for n in z.namelist() if n != 'docProps/core.xml'}


class Fotos(unittest.TestCase):
    def setUp(s):
        s.t = tempfile.TemporaryDirectory()
        s.addCleanup(s.t.cleanup)
        s.a, s.b = (os.path.join(s.t.name, n) for n in ('a.xlsx', 'b.xlsx'))

    def comparar(s, l, otro=None):
        """`otro` es el mismo libro leído aparte: guardar una vez cambia detalles internos de openpyxl."""
        if otro is None: l.guardar(s.b)
        guardado.congelar(l).escribir(s.a)
        (otro or l).guardar(s.b)
        a, b = partes(s.a), partes(s.b)
        s.assertEqual(list(a), list(b))
        for n in a: s.assertEqual(a[n], b[n], n)

    def test_mismo_archivo(s):
        ruta = libro_completo(s.t.name)
        s.comparar(L.Libro(ruta), L.Libro(ruta))
        l = L.Libro(ruta)                          # con cambios, los resultados viejos ya no valen
        h = l.w.active
        l.cambio(h, [(2, 2)], lambda: l.poner(h, 2, 2, '9'))
        s.comparar(l)
        l2 = L.Libro(s.a)
        s.assertEqual(l2.w.active['B2'].value, l.w.active['B2'].value)
        s.assertEqual(l2.w.active['A2'].value, '  con espacios ')

    def test_imagen_se_guarda_varias_veces(s):
        l = L.Libro(libro_completo(s.t.name))
        antes = l.w.active._images[0]._data()          # verla en pantalla la lee
        for _ in range(3): l.guardar(s.b)
        s.assertEqual(L.Libro(s.b).w.active._images[0]._data(), antes)

    def test_libro_nuevo(s): s.comparar(L.Libro())

    def test_resultados_en_el_archivo(s):
        l = L.Libro(libro_completo(s.t.name))
        guardado.congelar(l).escribir(s.a)
        h = openpyxl.load_workbook(s.a, data_only=True).active
        s.assertEqual([h.cell(f, 5).value for f in (2, 3, 4, 6)], ['<b> & "ñ" 😀<x>', True, '#DIV/0!', 2])

    def test_no_ve_cambios_posteriores(s):
        l = L.Libro(libro_completo(s.t.name))
        h = l.w.active
        l.guardar(s.b)
        foto = guardado.congelar(l)
        l.guardar(s.b)
        h['A3'], h['E1'], h['D1'].value[0] = 'otro', '=1', 'tocado'
        h['A1'].font = Font(i=True)
        l.w.remove(l.w['Otra hoja'])
        l.w.create_sheet('Nueva')
        foto.escribir(s.a)
        s.assertEqual(partes(s.a), partes(s.b))

    def test_caracteres_que_no_van(s):
        l = L.Libro()
        l.w.active.cell(1, 1)._value, l.w.active.cell(1, 1).data_type = 'a\x01b', 's'
        with s.assertRaises(ValueError): guardado.congelar(l).escribir(s.a)
        with s.assertRaises(ValueError): l.guardar(s.b)

    def test_si_el_motor_pide_de_mas_se_nota(s):
        libro = guardado._Libro([('Hoja', [(1, {}, [(1, '', 'n', 5, None)])])])
        for x in (libro, libro['Hoja'], libro['Hoja']._cells[1, 1]):
            with s.assertRaises(guardado.SoloAqui): x.defined_names

    def test_grande(s):
        chico, grande = os.path.join(s.t.name, 'c.xlsx'), os.path.join(s.t.name, 'g.xlsx')
        openpyxl.Workbook().save(chico)
        w = openpyxl.Workbook()
        for i in range(3000): w.active.append([i, 'texto de prueba %d' % i] * 5)
        w.save(grande)
        s.assertFalse(guardado.es_grande(chico))
        s.assertTrue(guardado.es_grande(grande))
        s.assertFalse(guardado.es_grande(os.path.join(s.t.name, 'no-existe.xlsx')))


if __name__ == '__main__': unittest.main()
