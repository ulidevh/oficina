"""Insertar y quitar filas y columnas en hojas con tablas, reglas, listas, filtros, gráficas, imágenes y nombres."""
import io, os, random, sys, tempfile, unittest
R = os.path.dirname(os.path.dirname(os.path.realpath(__file__))); sys.path[:0] = [R, os.path.join(R, 'lib')]
import estructura as E, formulas as F, libro as L, openpyxl
from openpyxl.chart import BarChart, LineChart, Reference, ScatterChart, Series
from openpyxl.comments import Comment
from openpyxl.drawing.image import Image
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor, TwoCellAnchor
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, FormulaRule
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.pagebreak import Break
from openpyxl.worksheet.table import Table, TableColumn, TableFormula, TableStyleInfo

ROJO = PatternFill('solid', bgColor='FFFFC7CE')


def completo():
    """Libro con todo lo que apunta a celdas. «Datos» tiene la tabla B3:E8; «Resumen» la consulta."""
    from PIL import Image as I
    w = openpyxl.Workbook()
    h = w.active
    h.title = 'Datos'
    r = w.create_sheet('Resumen')
    for i, f in enumerate([['Mes', 'Monto', 'Gasto', 'Neto'], ['Ene', 10, 4], ['Feb', 20, 5], ['Mar', 30, 6], ['Abr', 40, 7], ['Total', '=SUBTOTAL(109,Ventas[Monto])', 1]], 3):
        for j, v in enumerate(f, 2): h.cell(i, j, v)
    for i in range(4, 8): h.cell(i, 5, '=C%d-D%d' % (i, i))
    t = Table(displayName='Ventas', ref='B3:E8', totalsRowCount=1, tableStyleInfo=TableStyleInfo(name='TableStyleMedium2', showRowStripes=True))
    t._initialise_columns()
    for c, n in zip(t.tableColumns, ('Mes', 'Monto', 'Gasto', 'Neto')): c.name = n
    t.autoFilter.ref = 'B3:E7'
    t.tableColumns[3].calculatedColumnFormula = TableFormula(attr_text='Ventas[[#This Row],[Monto]]-Ventas[[#This Row],[Gasto]]')
    h.add_table(t)
    h.conditional_formatting.add('C4:C7', CellIsRule('greaterThan', ['$H$2'], fill=ROJO))
    h.conditional_formatting.add('D4:D7 G4:G7', FormulaRule(['$C4>D3'], fill=ROJO))
    h.conditional_formatting.add('E4:E7', ColorScaleRule('min', None, 'FFFFFFFF', None, None, None, 'max', None, 'FF00FF00'))
    d = DataValidation('list', '$H$4:$H$6', allow_blank=True, showErrorMessage=True)
    d.add('G4:G7')
    h.add_data_validation(d)
    d = DataValidation('list', '"Sí,No,A5"', showErrorMessage=True)
    d.add('I2:I9')
    h.add_data_validation(d)
    for i, v in enumerate((15, None, 'Luz', 'Agua', 'Gas'), 2): h.cell(i, 8, v)
    h['K12'] = ArrayFormula('K12:K14', '=C4:C6*2')
    h.merge_cells('B10:D11')
    h['B10'] = 'Unidas'
    h['B12'] = '=SUM(C4:C7)'
    h['C12'].hyperlink = openpyxl.worksheet.hyperlink.Hyperlink(ref='C12', location="Datos!B3", display='ir')
    h['C12'] = 'ir'
    h['D12'] = 'nota'
    h['D12'].comment = Comment('Ojo', 'yo')
    h.row_dimensions[5].height = 33
    h.column_dimensions['C'].width = 22
    h.print_area = 'A1:I14'
    h.print_title_rows = '3:3'
    h.print_title_cols = 'A:B'
    h.row_breaks.append(Break(id=9))
    h.freeze_panes = 'C4'
    r['A1'] = '=SUM(Datos!C4:C7)'
    r['A2'] = '=SUM(Ventas[Monto])+Datos!$C$5'
    r['A3'] = "='Datos'!E7&\"Datos!E7\""
    r.conditional_formatting.add('A1:A3', FormulaRule(['A1>Datos!$C$5'], font=Font(b=True)))
    d = DataValidation('list', 'Datos!$H$4:$H$6')
    d.add('B1:B5')
    r.add_data_validation(d)
    w.defined_names['Montos'] = DefinedName('Montos', attr_text='Datos!$C$4:$C$7')
    h.defined_names['Local'] = DefinedName('Local', attr_text='Datos!$D$5')
    for q, tipo, ancla in ((h, BarChart, 'G16'), (r, LineChart, 'C3')):
        g = tipo()
        g.add_data(Reference(h, min_col=3, min_row=3, max_row=7), titles_from_data=True)
        g.set_categories(Reference(h, min_col=2, min_row=4, max_row=7))
        q.add_chart(g, ancla)
    g = ScatterChart()
    g.series.append(Series(Reference(h, min_col=4, min_row=4, max_row=7), Reference(h, min_col=3, min_row=4, max_row=7)))
    w.create_chartsheet('Lámina').add_chart(g)
    b = io.BytesIO()
    I.new('RGB', (40, 20), (200, 0, 0)).save(b, 'PNG')
    b.seek(0)
    x = Image(b)
    x.anchor = TwoCellAnchor(_from=AnchorMarker(9, 0, 4, 100), to=AnchorMarker(10, 0, 7, 50))
    h.add_image(x)
    return w


def ancla(a):
    if isinstance(a, str): return a
    f = lambda d: (d.row, d.rowOff, d.col, d.colOff)
    return f(a._from), f(a.to) if hasattr(a, 'to') else (a.ext.width, a.ext.height)


def foto(w):
    """Todo lo que debe volver igual al deshacer, o al guardar y abrir."""
    s = {}
    for h in w.worksheets:
        q = {k: (x.value.text, x.value.ref) if isinstance(x.value, ArrayFormula) else x.value for k, x in h._cells.items() if getattr(x, 'value', None) is not None}
        s[h.title] = dict(
            celdas=q, estilos={k: (x.font.b, x.number_format) for k, x in h._cells.items() if k in q}, unidas=sorted(str(m) for m in h.merged_cells.ranges),
            notas={k: x.comment.text for k, x in h._cells.items() if getattr(x, 'comment', None)},
            enlaces={k: (x.hyperlink.ref, x.hyperlink.location) for k, x in h._cells.items() if getattr(x, 'hyperlink', None)},
            altos={k: d.height for k, d in h.row_dimensions.items() if d.height}, ocultas={k for k, d in h.row_dimensions.items() if d.hidden},
            anchos={(d.min, d.max): d.width for k, d in h.column_dimensions.items() if d.width != 13},
            tablas={n: (t.ref, t.autoFilter and t.autoFilter.ref, [(f.colId, f.filters.filter) for f in t.autoFilter.filterColumn] if t.autoFilter else 0, t.totalsRowCount or 0,
                        [(c.name, c.calculatedColumnFormula and c.calculatedColumnFormula.attr_text) for c in t.tableColumns]) for n, t in dict(h.tables).items()},
            reglas=sorted((r.priority, str(c.sqref), r.type, r.formula) for c in h.conditional_formatting for r in c.rules),
            listas=[(str(d.sqref), d.formula1, d.formula2) for d in h.data_validations.dataValidation],
            filtro=(h.auto_filter.ref, [f.colId for f in h.auto_filter.filterColumn]), area=h.print_area, titulos=(h.print_title_rows, h.print_title_cols),
            saltos=[b.id for b in h.row_breaks.brk], fijas=h.freeze_panes, nombres={n: d.attr_text for n, d in h.defined_names.items()},
            graficas=[(ancla(g.anchor), [r.f for r in E.referencias(g)]) for g in h._charts], imagenes=[ancla(g.anchor) for g in h._images])
    s['nombres'] = {n: d.attr_text for n, d in w.defined_names.items()}
    s['láminas'] = [[r.f for r in E.referencias(g)] for h in w.chartsheets for g in h._charts]
    return s


class Base(unittest.TestCase):
    maxDiff = None

    def setUp(s):
        s.tmp = tempfile.TemporaryDirectory()
        s.addCleanup(s.tmp.cleanup)

    def abrir(s, w):
        f = os.path.join(s.tmp.name, 'a.xlsx')
        w.save(f)
        l = L.Libro(f)
        return l, l.w.worksheets[0]

    def ida_y_vuelta(s, l):
        f = os.path.join(s.tmp.name, 'b.xlsx')
        l.guardar(f)
        w = openpyxl.load_workbook(f, rich_text=True)
        s.assertEqual(foto(w), foto(l.w))
        return w


class Estructura(Base):
    def mueve(s, *mov):
        l, h = s.abrir(completo())
        a = foto(l.w)
        l.mover(h, *mov)
        z = foto(l.w)
        l.deshacer()
        s.assertEqual(foto(l.w), a, 'deshacer')
        l.deshacer(True)
        s.assertEqual(foto(l.w), z, 'rehacer')
        s.ida_y_vuelta(l)
        return z['Datos'], z['Resumen'], z

    def test_insertar_filas_en_medio(s):
        d, r, z = s.mueve('f', 6, 2)
        s.assertEqual(d['tablas']['Ventas'][:2], ('B3:E10', 'B3:E9'))
        s.assertEqual(d['listas'], [('G4:G9', '$H$4:$H$8', None), ('I2:I11', '"Sí,No,A5"', None)])
        s.assertEqual([x[1:] for x in d['reglas']], [('C4:C9', 'cellIs', ['$H$2']), ('D4:D7 D9 G4:G7 G9', 'expression', ['$C4>D3']), ('D8 G8', 'expression', ['$C8>D5']),
                                                     ('E4:E9', 'colorScale', [])])
        s.assertEqual(r['celdas'], {(1, 1): '=SUM(Datos!C4:C9)', (2, 1): '=SUM(Ventas[Monto])+Datos!$C$5', (3, 1): "='Datos'!E9&\"Datos!E7\""})
        s.assertEqual((d['area'], d['titulos'], d['saltos'], d['fijas']), ("'Datos'!$A$1:$I$16", ('$3:$3', '$A:$B'), [11], 'C4'))
        s.assertEqual((z['nombres'], d['nombres']), ({'Montos': 'Datos!$C$4:$C$9'}, {'Local': 'Datos!$D$5'}))
        s.assertEqual(r['graficas'][0][1], ["'Datos'!C3", "'Datos'!$B$4:$B$9", "'Datos'!$C$4:$C$9"])
        s.assertEqual(z['láminas'][0], ["'Datos'!$C$4:$C$9", "'Datos'!$D$4:$D$9"])
        s.assertEqual((d['graficas'][0][0][0][0], d['imagenes']), (17, [((4, 100, 9, 0), (9, 50, 10, 0))]))
        s.assertEqual((d['unidas'], d['celdas'][14, 11], d['notas'], d['enlaces']), (['B12:D13'], ('=C4:C8*2', 'K14:K16'), {(14, 4): 'Ojo'}, {(14, 3): ('C14', 'Datos!B3')}))

    def test_insertar_filas_antes(s):
        d, r, _ = s.mueve('f', 1, 1)
        s.assertEqual(d['tablas']['Ventas'][:2], ('B4:E9', 'B4:E8'))
        s.assertEqual([x[1:] for x in d['reglas']], [('C5:C8', 'cellIs', ['$H$3']), ('D5:D8 G5:G8', 'expression', ['$C5>D4']), ('E5:E8', 'colorScale', [])])
        s.assertEqual((d['fijas'], d['titulos'][0], d['altos']), ('C5', '$4:$4', {6: 33}))
        s.assertEqual((r['reglas'][0][1:], r['listas']), (('A1:A3', 'expression', ['A1>Datos!$C$6']), [('B1:B5', 'Datos!$H$5:$H$7', None)]))

    def test_quitar_filas(s):
        d, r, z = s.mueve('f', 5, -2)
        s.assertEqual((d['tablas']['Ventas'][:2], d['listas'][0][:2]), (('B3:E6', 'B3:E5'), ('G4:G5', '$H$4:$H$4')))
        s.assertEqual(r['celdas'][2, 1], '=SUM(Ventas[Monto])+#REF!')
        s.assertEqual((d['nombres'], z['nombres']), ({'Local': '#REF!'}, {'Montos': 'Datos!$C$4:$C$5'}))

    def test_columnas(s):
        d, r, z = s.mueve('c', 4, 2)
        s.assertEqual(d['tablas']['Ventas'], ('B3:G8', 'B3:G7', [], 1, [(n, None) for n in ('Mes', 'Monto', 'Columna1', 'Columna2', 'Gasto')] + [('Neto', 'Ventas[[#This Row],[Monto]]-Ventas[[#This Row],[Gasto]]')]))
        s.assertEqual([d['celdas'][3, c] for c in range(2, 8)], ['Mes', 'Monto', 'Columna1', 'Columna2', 'Gasto', 'Neto'])
        s.assertEqual((d['celdas'][4, 7], d['listas'][0]), ('=C4-F4', ('I4:I7', '$J$4:$J$6', None)))
        d, r, z = s.mueve('c', 3, -1)
        s.assertEqual((d['tablas']['Ventas'][0], [c[0] for c in d['tablas']['Ventas'][4]]), ('B3:D8', ['Mes', 'Gasto', 'Neto']))
        s.assertEqual((r['celdas'][2, 1], d['tablas']['Ventas'][4][2][1]), ('=SUM(#REF!)+#REF!', '#REF!-Ventas[[#This Row],[Gasto]]'))
        s.assertEqual((d['celdas'][4, 4], d['fijas'], d['titulos'][1], r['graficas'][0][1][1:]), ('=#REF!-C4', 'C4', '$A:$B', ["'Datos'!$B$4:$B$7", '#REF!']))

    def test_quitar_tabla_entera(s):
        d, r, _ = s.mueve('f', 2, -8)
        s.assertEqual((d['tablas'], r['celdas'][2, 1], d['titulos'][0], d['fijas']), ({}, '=SUM(#REF!)+#REF!', None, 'C2'))

    def test_rechazos(s):
        l, h = s.abrir(completo())
        a = foto(l.w)
        for mov, texto in ((('f', 3, -1), 'encabezado de la tabla «Ventas»'), (('f', 4, -4), 'se quedaría sin filas'), (('f', 13, 1), 'matriz de K12:K14'), (('f', 12, -1), 'matriz de K12:K14')):
            with s.assertRaisesRegex(L.NoSePuede, texto): l.mover(h, *mov)
            s.assertEqual(foto(l.w), a)
        h['A20'] = '=SUM(Datos:Resumen!A1)'
        with s.assertRaisesRegex(L.NoSePuede, 'varias hojas'): l.mover(h, 'f', 1, 1)
        h['A20'] = None
        l.mover(h, 'f', 12, -3)                     # la matriz completa sí
        s.assertFalse([x for x in h._cells.values() if isinstance(x.value, ArrayFormula)])
        s.assertFalse(l.hechos[1:])

    def test_filtro_puesto(s):
        l, h = s.abrir(completo())
        t = h.tables['Ventas']
        t.autoFilter.filterColumn.append(openpyxl.worksheet.filters.FilterColumn(colId=2, filters=openpyxl.worksheet.filters.Filters(filter=['4'])))
        for f in (5, 6, 7): h.row_dimensions[f].hidden = True
        s.assertEqual(l.ocultas(h, 1, 20), {5, 6, 7})
        l.mover(h, 'c', 3, 1)
        s.assertEqual(foto(l.w)['Datos']['tablas']['Ventas'][2], [(3, ['4'])])
        with s.assertRaisesRegex(L.NoSePuede, 'columna E tiene un filtro'): l.mover(h, 'c', 5, -1)
        l.mover(h, 'f', 6, 1)
        s.assertEqual(foto(l.w)['Datos']['ocultas'], {5, 7, 8})
        s.ida_y_vuelta(l)

    def test_grupo_de_columnas(s):
        w = openpyxl.Workbook()
        h = w.active
        h['A1'] = 1
        d = h.column_dimensions['E']
        d.min, d.max, d.width = 5, 16384, 30
        l, h = s.abrir(w)
        a = foto(l.w)
        for mov in (('c', 2, 1), ('c', 7, 2), ('c', 5, -2), ('c', 9, -3), ('c', 4, -3)):
            l.mover(h, *mov)
            n = foto(l.w)[h.title]['anchos']
            s.assertEqual(list(n.values()), [30])
            s.assertEqual(max(n)[1], 16384)
            l.deshacer()
            s.assertEqual(foto(l.w), a, mov)

    def test_encabezado_de_tabla(s):
        l, h = s.abrir(completo())
        a = foto(l.w)
        pon = lambda f, c, t: l.cambio(h, [(f, c)], lambda: l.poner(h, f, c, t))
        pon(3, 3, 'Ventas [neto]')
        z = foto(l.w)
        s.assertEqual((z['Datos']['tablas']['Ventas'][4][1][0], z['Resumen']['celdas'][2, 1]), ('Ventas [neto]', "=SUM(Ventas[Ventas '[neto']])+Datos!$C$5"))
        s.ida_y_vuelta(l)
        pon(3, 4, '2026')
        s.assertEqual((h['D3'].value, h['D3'].data_type), ('2026', 's'))
        for t, m in (('', 'vacío'), ('mes', 'ya tiene una columna')):
            with s.assertRaisesRegex(L.NoSePuede, m): pon(3, 4, t)
        l.mover(l.w['Resumen'], 'f', 2, -1)
        for _ in range(3): l.deshacer()
        s.assertEqual(foto(l.w), a)
        l.deshacer(True)
        s.assertEqual(foto(l.w), z)

    def test_renombrar_hoja(s):
        l, h = s.abrir(completo())
        E.renombrar(l, h, "Año '26")
        z = foto(l.w)
        s.assertEqual((z['Resumen']['listas'][0][1], z['nombres']['Montos'], z['láminas'][0][0]), ("'Año ''26'!$H$4:$H$6", "'Año ''26'!$C$4:$C$7", "'Año ''26'!$C$4:$C$7"))
        s.assertNotIn('Datos!', str({k: v for k, v in z.items()}).replace('Datos!E7', ''))
        s.ida_y_vuelta(l)

    def test_al_azar(s):
        """Muchos cambios seguidos: deshacer y rehacer devuelven cada estado y el archivo se reabre igual."""
        for semilla in range(12):
            z = random.Random(semilla)
            l, h = s.abrir(completo())
            fotos = [foto(l.w)]
            for _ in range(14):
                q = z.choice([h, h, l.w['Resumen']])
                if z.random() < .3:
                    f, c = z.randint(1, 14), z.randint(1, 11)
                    if (f, c) in {(3, k) for k in range(2, 14)}: continue
                    try: l.cambio(q, [(f, c)], lambda: l.poner(q, f, c, z.choice(['', '5', '=C5+Datos!$C$6', 'x'])))
                    except L.NoSePuede: continue
                else:
                    n = z.choice([1, 2, 3, -1, -1, -2])
                    try: l.mover(q, z.choice('fc'), z.randint(1, 15), n)
                    except L.NoSePuede:
                        s.assertEqual(foto(l.w), fotos[-1])
                        continue
                fotos.append(foto(l.w))
            s.ida_y_vuelta(l)
            for f in fotos[-2::-1]:
                l.deshacer()
                s.assertEqual(foto(l.w), f, semilla)
            for f in fotos[1:]:
                l.deshacer(True)
                s.assertEqual(foto(l.w), f, semilla)

    def test_reglas_celda_por_celda(s):
        """Cada celda conserva la condición que tenía, como si la fórmula estuviera escrita en ella."""
        def condiciones(h, sitios):
            r = {}
            for cf in h.conditional_formatting:
                zs = E.zonas(cf.sqref)
                f0, c0 = min(q[0] for q in zs), min(q[1] for q in zs)
                for x in cf.rules:
                    p = F.Plantilla(x.formula[0], f0, c0)
                    for a, b, c, d in zs:
                        for f in range(a, c + 1):
                            for k in range(b, d + 1): r.setdefault((f, k), []).append(p.texto(f, k))
            return {k: sorted(v) for k, v in r.items()}
        for semilla in range(300):
            z = random.Random(semilla)
            w = openpyxl.Workbook()
            h = w.active
            h.title = 'A'
            w.create_sheet('B')
            l = L.Libro.__new__(L.Libro)
            esq = lambda: z.choice(['', '$']) + z.choice('BCDEF') + z.choice(['', '$']) + str(z.randint(2, 9))
            for _ in range(3):
                a, b = z.randint(2, 6), z.randint(2, 5)
                sq = E.a_texto((a, b, a + z.randint(0, 6), b + z.randint(0, 3)))
                if z.random() < .4: sq += ' ' + E.a_texto((a + 8, b, a + 9, b + 1))
                h.conditional_formatting.add(sq, FormulaRule([z.choice(['', 'B!']) + esq() + '>' + z.choice([esq(), esq() + ':' + esq()])]))
            antes = condiciones(h, None)
            m = E.Mov(w, h, z.choice('fc'), z.randint(1, 10), z.choice([1, 2, -1, -2, -3]))
            h.conditional_formatting = E.ajustar_formato(m, h)
            despues = condiciones(h, None)
            for k, fs in antes.items():
                p = m.pos(k[m.i])
                if p is None: continue
                q = (p, k[1]) if m.i == 0 else (k[0], p)
                s.assertEqual(despues[q], sorted(m.formula('=' + f, 'A')[1:] for f in fs), (semilla, k, m.eje, m.en, m.n))


if __name__ == '__main__': unittest.main()
