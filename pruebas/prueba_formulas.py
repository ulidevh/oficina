import datetime as dt, os, sys, unittest
R = os.path.dirname(os.path.dirname(os.path.realpath(__file__))); sys.path[:0] = [R, os.path.join(R, 'lib')]
import formulas as F, openpyxl


class P(unittest.TestCase):
    def setUp(s):
        s.l = openpyxl.Workbook(); s.h = s.l.active; s.h.title = 'H'
        for f in [['a', 1, 10], ['b', 2, 20], ['a', 3, 30.5], [None, 'x', True]]: s.h.append(f)
        s.l.create_sheet('Otra hoja')['A1'] = 7
        s.m = F.Motor(s.l)

    def c(s, f):
        s.h['Z9'] = F.a_interna(f); s.m.limpiar()
        try: return s.m.valor('H', 9, 26)
        except F.ErrorF as e: return str(e)

    def test_calculos(s):
        for f, v in {'=SUMA(B1:B4)': 6, '=suma(B:B)': 6, '=1+2*3^2': 19, '=-2^2': 4, '=2^3^2': 64, '=10%': .1, '=1/0': '#DIV/0!',
                     '=SI(B1>0;"sí";"no")': 'sí', '=SI.ERROR(1/0,5)': 5, '=PROMEDIO(C1:C3)': 60.5 / 3, '=SUMAR.SI(A1:A3,"a",B1:B3)': 4,
                     '=CONTAR.SI(B1:B3,">=2")': 2, '=BUSCARV("B",A1:C3,3,FALSO)': 20, "='Otra hoja'!A1*2": 14, '=Nada!A1': '#REF!',
                     '=INDICE(B1:B3,COINCIDIR(3,B1:B3,0))': 3, '=SUMAPRODUCTO((A1:A3="a")*B1:B3)': 4, '=REDONDEAR(2.675,2)': 2.68,
                     '=REDONDEAR(-2.5,0)': -3, '="a"&1.50': 'a1.5', '=CONTARA(A1:C4)': 11, '=AÑO(FECHA(2024,2,29))': 2024, '=B4+1': '#VALUE!',
                     '=UNIRCADENAS("-",VERDADERO,A1:A4)': 'a-b-a', '=TEXTO(1234.5,"$#,##0.00")': '$1,234.50', '=DIA(FIN.MES(FECHA(2024,1,31),1))': 29,
                     '=Z9': '#CIRC!', '=SUMA(Z1:Z20)': '#CIRC!', '=RESIDUO(-3,2)': 1, '=NO(B1=1)': False, '=SUMA(1,,2)': 3, '=.5+.5': 1,
                     '=0.3-0.1-0.2=0': True, '=PAGO(0.01,12,1000)': -88.84878867834166, '=LOG10(100)': 2, '=BUSCARX("z",A1:A3,B1:B3,"nada")': 'nada'}.items():
            r = s.c(f)
            if isinstance(v, float): s.assertAlmostEqual(r, v, msg=f)
            else: s.assertEqual(r, v, f)

    def test_cadena_larga(s):
        s.h['E1'] = 1
        for i in range(2, 8001): s.h[f'E{i}'] = f'=E{i-1}+1'
        s.assertEqual(s.m.valor('H', 8000, 5), 8000)

    def test_no_soportada(s):
        s.assertEqual(s.c('=SI.ERROR(LAMBDA(1),2)'), '#¿?')
        s.m.cache_archivo = lambda *q: 42
        s.assertEqual(s.c('=OFFSET(A1,1,1)'), 42); s.assertIn(('H', 9, 26), s.m.viejas)

    def test_idioma(s):
        s.assertEqual(F.a_interna('=unircadenas("SUMA(;)";1;a1)'), '=_xlfn.TEXTJOIN("SUMA(;)",1,A1)')
        s.assertEqual(F.a_visible('=_xlfn.TEXTJOIN("IF",TRUE,A1)'), '=UNIRCADENAS("IF",VERDADERO,A1)')

    def test_recorrer(s):
        r = lambda f, e, en, n: F.recorrer(f, 'H', 'H', e, en, n)
        s.assertEqual(r('=A1+$B$5+SUM(A1:A5)+Otra!A5', 'f', 3, 1), '=A1+$B$6+SUM(A1:A6)+Otra!A5')
        s.assertEqual(r('=A3+SUM(A1:A3)+SUM(A3:A9)+SUM(A3:A3)', 'f', 3, -1), '=#REF!+SUM(A1:A2)+SUM(A3:A8)+SUM(#REF!)')
        s.assertEqual(r('=C1+SUM(B:D)+SUM($3:$4)', 'c', 2, 2), '=E1+SUM(D:F)+SUM($3:$4)')

    def test_formato(s):
        for v, f, e in [(1234.567, '#,##0.00', '1,234.57'), (-5, '0.0', '-5.0'), (.256, '0%', '26%'), (-3, '#,##0;(#,##0)', '(3)'), (0, '0;0;"-"', '-'),
                        (1.5, '0.##', '1.5'), (2.0, 'General', '2'), (1e-3, 'General', '0.001'), (1234567, '"$"#,##0', '$1,234,567'), (-.001, '0.00', '0.00'),
                        (dt.datetime(2026, 12, 1, 9, 5), 'dd/mm/yyyy hh:mm', '01/12/2026 09:05'), (dt.datetime(2026, 12, 1), 'd "de" mmmm', '1 de diciembre'),
                        (dt.time(14, 30), 'h:mm AM/PM', '2:30 p. m.'), (1.5, '[h]:mm', '36:00'), (5, '[$€-x]#,##0.00_)', '€5.00 ')]:
            s.assertEqual(F.formatear(v, f), e, (v, f))

    def test_interpretar(s):
        for t, v in [('1,234.5', 1234.5), ('$5', 5), ('-3', -3), ('12%', .12), ('1/2/2026', dt.datetime(2026, 2, 1)), ('1,2', '1,2'), ("'007", '007'),
                     ('-$5', -5), ('31/02/2026', '31/02/2026'), ('1-2', '1-2')]: s.assertEqual(F.interpretar(t)[0], v, t)


if __name__ == '__main__': unittest.main()
