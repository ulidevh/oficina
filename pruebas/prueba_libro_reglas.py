"""Formato condicional, listas desplegables y reemplazar, sin ventana."""
import datetime as dt, os, re, sys, tempfile, unittest
R = os.path.dirname(os.path.dirname(os.path.realpath(__file__))); sys.path[:0] = [R, os.path.join(R, 'lib')]
import libro as L, reglas as Q, openpyxl
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.formatting.rule import DataBarRule, FormulaRule, IconSetRule, Rule
from openpyxl.styles import Font, PatternFill
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

ROJO, AMARILLO, VERDE, AZUL = 'FFC7CE', 'FFEB9C', 'C6EFCE', 'CFE3FB'


class Base(unittest.TestCase):
    def setUp(s):
        s.tmp = tempfile.TemporaryDirectory()
        s.addCleanup(s.tmp.cleanup)
        s.l = L.Libro()
        s.h = s.l.w.active
        for i, f in enumerate((['Nombre', 'Monto'], ['Luz', '10'], ['Agua', '20'], ['luz', '30'], ['Gas', '=B2*4'], ['Renta', ''], ['Nota', 'texto'])):
            for j, t in enumerate(f, 1): s.p(i + 1, j, t)

    def p(s, f, c, t): s.l.cambio(s.h, [(f, c)], lambda: s.l.poner(s.h, f, c, t))
    def fondos(s, r): return [(s.l.formato_de(s.h, f, r[1]) or {}).get('fondo') for f in range(r[0], r[2] + 1)]

    def reabrir(s):
        f = os.path.join(s.tmp.name, 'a.xlsx')
        s.l.guardar(f)
        return L.Libro(f)


class Condicional(Base):
    def test_cada_tipo(s):
        z = (2, 2, 5, 2)
        for tipo, vs, espera in (('mayor', ['15'], [None, ROJO, ROJO, ROJO]), ('menor', ['=B3'], [ROJO, None, None, None]), ('entre', ['30', '15'], [None, ROJO, ROJO, None]), ('igual', ['20'], [None, ROJO, None, None])):
            Q.poner(s.l, s.h, [z], tipo, vs)
            if tipo == 'menor': Q.quitar(s.l, s.h, 0); Q.poner(s.l, s.h, [z], tipo, ['=$B$3'])
            s.assertEqual(s.fondos(z), espera, tipo)
            l = s.reabrir()
            s.assertEqual([(l.formato_de(l.w.active, f, 2) or {}).get('fondo') for f in range(2, 6)], espera)
            s.assertEqual(Q.desarmar(l, Q.todas(l.w.active)[0][1])[0], tipo)
            s.l.deshacer()
            s.assertEqual(s.fondos(z), [None] * 4)
            s.l.deshacer(True)
            s.assertEqual(s.fondos(z), espera)
            Q.quitar(s.l, s.h, 0)
        Q.poner(s.l, s.h, [(2, 1, 7, 1)], 'contiene', ['LU'], 2)
        s.assertEqual(s.fondos((2, 1, 7, 1)), [VERDE, None, VERDE, None, None, None])
        Q.poner(s.l, s.h, [(2, 1, 7, 1)], 'duplicados', [], 1, i=0)
        s.assertEqual(s.fondos((2, 1, 7, 1)), [AMARILLO, None, AMARILLO, None, None, None])
        s.p(4, 1, 'otro')
        s.assertEqual(s.fondos((2, 1, 7, 1)), [None] * 6)

    def test_escala(s):
        Q.poner(s.l, s.h, [(2, 2, 7, 2)], 'escala', color=0)
        s.assertEqual(s.fondos((2, 2, 7, 2)), ['F8696B', 'FDC07C', 'CBDC81', '63BE7B', None, None])
        s.p(5, 2, '50')
        s.assertEqual(s.fondos((5, 2, 5, 2)), ['63BE7B'])
        l = s.reabrir()
        s.assertEqual(Q.desarmar(l, Q.todas(l.w.active)[0][1]), ('escala', [], 0))

    def test_prioridad_y_estilo(s):
        Q.poner(s.l, s.h, [(2, 2, 5, 2)], 'mayor', ['5'], 0)
        Q.poner(s.l, s.h, [(3, 2, 5, 2)], 'mayor', ['25'], 2)
        s.assertEqual(s.fondos((2, 2, 5, 2)), [ROJO, ROJO, VERDE, VERDE])
        s.assertEqual([r.priority for _, r, _ in Q.todas(s.h)], [1, 2])
        s.h.conditional_formatting.add('B2:B5', FormulaRule(['$A2="Gas"'], font=Font(b=True, color='FF0000FF'), stopIfTrue=True))
        s.l.recalcular()
        e = s.l.formato_de(s.h, 5, 2)
        s.assertEqual((e['b'], e['fondo'], e['color']), (True, VERDE, '006100'))
        s.assertTrue(Q.limpiar(s.l, s.h, (1, 1, 3, 9)))
        s.assertEqual([Q.zonas(openpyxl.worksheet.cell_range.MultiCellRange([L.E.a_texto(q) for q in z])) for z, _, _ in Q.todas(s.h)], [[(4, 2, 5, 2)]] * 3)
        s.assertTrue(s.l.formato_de(s.h, 5, 2)['b'], 'la fórmula relativa sigue apuntando a su fila')

    def test_conserva_lo_que_no_dibuja(s):
        s.h.conditional_formatting.add('B2:B5', DataBarRule('min', None, 'max', None, 'FF638EC6'))
        s.h.conditional_formatting.add('B2:B5', IconSetRule('3Flags', 'percent', [0, 33, 67]))
        x = Rule('top10', rank=1, dxf=DifferentialStyle(fill=PatternFill(bgColor='FFCFE3FB')))
        s.h.conditional_formatting.add('B2:B5', x)
        x = Rule('timePeriod', timePeriod='today', formula=['FLOOR(B2,1)=TODAY()'], dxf=DifferentialStyle(font=Font(i=True)))
        s.h.conditional_formatting.add('B2:B5', x)
        Q.poner(s.l, s.h, [(2, 1, 4, 1)], 'igual', ['Luz'])
        s.l.mover(s.h, 'f', 3, 1)
        s.assertEqual(s.fondos((2, 2, 6, 2)), [None, None, None, None, AZUL])
        l = s.reabrir()
        rs = {r.type: r for _, r, _ in Q.todas(l.w.active)}
        s.assertEqual(sorted(rs), ['cellIs', 'dataBar', 'iconSet', 'timePeriod', 'top10'])
        s.assertEqual((rs['dataBar'].dataBar.color.rgb, rs['iconSet'].iconSet.iconSet, rs['timePeriod'].timePeriod, rs['timePeriod'].dxf.font.i), ('FF638EC6', '3Flags', 'today', True))
        s.assertIsNone(Q.desarmar(l, rs['iconSet']))
        for r in rs.values(): s.assertTrue(Q.describir(r))

    def test_valores_que_no_sirven(s):
        for t in ('', '=B2+', '=('):
            with s.assertRaises(L.NoSePuede): Q.poner(s.l, s.h, [(2, 2, 5, 2)], 'mayor', [t])
        s.assertEqual(Q.a_formula(s.l, '1/12/2026'), '46357')
        s.assertEqual(Q.a_escrito(Q.a_formula(s.l, 'di "hola"')), 'di "hola"')
        s.assertEqual((Q.a_formula(s.l, '=SUMA(B2;1)'), Q.a_escrito('SUM(B2,1)')), ('SUM(B2,1)', '=SUMA(B2,1)'))


class Listas(Base):
    def test_escritos(s):
        Q.poner_lista(s.l, s.h, (2, 3, 6, 3), 'Sí, No; 5, 007')
        s.assertEqual(s.h.data_validations.dataValidation[0].formula1, '"Sí,No,5,007"')
        s.assertEqual([t for t, _ in Q.opciones(s.l, s.h, 3, 3)], ['Sí', 'No', '5', '007'])
        for t, bien in (('Sí', True), ('sí', False), ('5', True), ('6', False), ("'007", True), ('', True), ('="N"&"o"', True), ('=1/0', False)):
            s.p(3, 3, t)
            s.assertEqual(Q.rechazo(s.l, s.h, 3, 3) is None, bien, t)
        s.assertTrue(Q.quitar_lista(s.l, s.h, (3, 1, 4, 9)))
        s.assertFalse(Q.quitar_lista(s.l, s.h, (3, 1, 4, 9)))
        s.assertEqual([Q.lista_en(s.h, f, 3) is not None for f in range(1, 8)], [False, True, False, False, True, True, False])
        l = s.reabrir()
        s.assertEqual(Q.origen_visible(Q.lista_en(l.w.active, 6, 3)), 'Sí, No, 5, 007')
        s.l.deshacer()
        s.assertIsNotNone(Q.lista_en(s.h, 3, 3))
        for t in ('', 'x' * 256, 'A1:B5', '=Nada!A1:A3', '=A1:'):
            with s.assertRaises(L.NoSePuede, msg=t): Q.poner_lista(s.l, s.h, (2, 3, 2, 3), t)

    def test_rango(s):
        s.p(2, 5, '1/12/2026')
        s.p(3, 5, '$5')
        s.p(4, 5, 'Gas')
        Q.poner_lista(s.l, s.h, (2, 3, 6, 3), 'E2:E9', estricta=False)
        s.assertEqual(s.h.data_validations.dataValidation[0].formula1, '$E$2:$E$9')
        s.assertEqual(Q.opciones(s.l, s.h, 2, 3), [('01/12/2026', dt.datetime(2026, 12, 1)), ('$5', 5), ('Gas', 'Gas')])
        for t, bien in (('1/12/2026', True), ('5', True), ('gas', True), ('luz', False)):
            s.p(3, 3, t)
            q = Q.rechazo(s.l, s.h, 3, 3)
            s.assertEqual(q is None, bien, t)
        s.assertFalse(q[1])
        o = s.l.w.create_sheet('Otra hoja')
        o['A1'], o['A2'] = 'uno', 'dos'
        s.l.w.defined_names['Cosas'] = DefinedName('Cosas', attr_text="'Otra hoja'!$A$1:$A$2")
        Q.poner_lista(s.l, s.h, (2, 3, 2, 3), '=Cosas')
        s.assertEqual([t for t, _ in Q.opciones(s.l, s.h, 2, 3)], ['uno', 'dos'])
        Q.poner_lista(s.l, s.h, (2, 3, 2, 3), "'Otra hoja'!A1:A2")
        L.E.renombrar(s.l, o, 'Lista')
        s.assertEqual([t for t, _ in Q.opciones(s.l, s.h, 2, 3)], ['uno', 'dos'])
        s.assertEqual([Q.origen_visible(Q.lista_en(s.h, f, 3)) for f in (2, 3)], ["='Lista'!$A$1:$A$2", '=$E$2:$E$9'])

    def test_ajenas(s):
        d = DataValidation('list', '=INDIRECT(A2)', showErrorMessage=True, error='No va', errorTitle='Ojo', allow_blank=True)
        d.add('C2:C4')
        s.h.add_data_validation(d)
        d = DataValidation('whole', '1', '5', operator='between')
        d.add('D2:D4')
        s.h.add_data_validation(d)
        s.assertIsNone(Q.opciones(s.l, s.h, 2, 3))
        s.p(2, 3, 'x')
        s.assertIsNone(Q.rechazo(s.l, s.h, 2, 3), 'si no se sabe calcular no se impide')
        Q.quitar_lista(s.l, s.h, (2, 3, 2, 3))
        l = s.reabrir()
        s.assertEqual([(str(x.sqref), x.type, x.formula1, x.error) for x in l.w.active.data_validations.dataValidation], [('C3:C4', 'list', '=INDIRECT(A3)', 'No va'), ('D2:D4', 'whole', '1', None)])


class Reemplazar(Base):
    def cambia(s, t, nuevo, **k): return s.l.reemplazar(s.h, sorted(s.h._cells), re.compile(re.escape(t), k.get('op', re.I)), nuevo)

    def test_tipos(s):
        s.p(8, 1, "'=luz")
        s.p(9, 1, '15/10/2026')
        s.p(10, 1, '$5,000')
        antes = {k: (x.value, x.data_type, x.number_format) for k, x in s.h._cells.items()}
        n, d = s.cambia('luz', '=1+1')
        s.assertEqual((n, [(s.h.cell(f, 1).value, s.h.cell(f, 1).data_type) for f in (2, 4, 8)]), (3, [('=1+1', 's'), ('=1+1', 's'), ('==1+1', 's')]))
        s.l.deshacer()
        s.assertEqual({k: (x.value, x.data_type, x.number_format) for k, x in s.h._cells.items()}, antes, 'un solo paso')
        n, d = s.cambia('10', '11')
        s.assertEqual((n, s.h['B2'].value, s.h['A9'].value, s.h['A9'].number_format), (2, 11, dt.datetime(2026, 11, 15), 'dd/mm/yyyy'))
        s.assertEqual(s.l.valor(s.h, 5, 2)[0], 44)
        n, d = s.cambia('B2', 'B3')
        s.assertEqual((n, d['fórmula'] > 0, s.h['B5'].value), (0, True, '=B2*4'))
        s.assertEqual(s.l.reemplazar(s.h, [(10, 1)], re.compile(re.escape('$')), ''), (0, {'fórmula': 0, 'escondida': 0, 'formato': 1}))
        s.cambia('5000', '')
        s.assertIsNone(s.h['A10'].value)

    def test_escondidas(s):
        s.h.row_dimensions[2].hidden = True
        n, d = s.cambia('luz', 'Sol')
        s.assertEqual((n, d['escondida'], s.h['A2'].value, s.h['A4'].value), (1, 2, 'Luz', 'Sol'))
        s.assertGreaterEqual(d['escondida'], 1)
        s.h.column_dimensions['A'].hidden = True
        s.assertEqual(s.l.reemplazar(s.h, [(4, 1)], re.compile('Sol'), 'x')[1]['escondida'], 1)

    def test_texto_con_formato(s):
        s.h['A2'] = CellRichText(['Pago de ', TextBlock(InlineFont(b=True), 'luz'), ' y ', TextBlock(InlineFont(i=True), 'luz mayor')])
        s.assertEqual(s.cambia('luz', 'agua')[0], 2)
        x = s.h['A2'].value
        s.assertEqual((str(x), x[1].font.b, x[3].font.i), ('Pago de agua y agua mayor', True, True))
        s.assertEqual(s.cambia('de agua', 'del')[0], 1)
        s.assertEqual(str(s.reabrir().w.active['A2'].value), 'Pago del y agua mayor')


if __name__ == '__main__': unittest.main()
