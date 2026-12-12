import datetime as dt, os, sys, unittest
R = os.path.dirname(os.path.dirname(os.path.realpath(__file__))); sys.path[:0] = [R, os.path.join(R, 'lib')]
import ayuda_formulas as A, formulas as F, openpyxl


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

    def test_rango_disperso(s):
        s.h['D1'] = 4
        s.h['D300000'] = '=B1+6'
        s.assertEqual(s.c('=SUMA(D1:D300000)'), 11)
        s.assertEqual(set(s.m.cache), {('H', 300000, 4), ('H', 9, 26)})
        s.assertEqual(s.c('=UNIRCADENAS("-";FALSO;D1:D3)'), '4--')
        s.assertEqual(s.c('=CONTAR.BLANCO(D1:D3)'), 2)

    def test_limite_de_arboles(s):
        for i in range(F.MAX_ARBOLES + 1):
            s.m.arbol(f'={i}+1')
        s.assertEqual(len(s.m.arboles), F.MAX_ARBOLES)
        s.assertNotIn('=0+1', s.m.arboles)
        s.assertEqual(s.c('=0+1'), 1)

    def test_no_soportada(s):
        s.assertEqual(s.c('=SI.ERROR(LAMBDA(1),2)'), '#¿?')
        s.m.cache_archivo = lambda *q: 42
        s.assertEqual(s.c('=OFFSET(A1,1,1)'), 42); s.assertIn(('H', 9, 26), s.m.viejas)

    def test_idioma(s):
        s.assertEqual(F.a_interna('=unircadenas("SUMA(;)";1;a1)'), '=_xlfn.TEXTJOIN("SUMA(;)",1,A1)')
        s.assertEqual(F.a_visible('=_xlfn.TEXTJOIN("IF",TRUE,A1)'), '=UNIRCADENAS("IF",VERDADERO,A1)')

    def test_ayuda_al_escribir(s):
        s.assertEqual(A.FUNCIONES.keys(), F.FUNC.keys() | F.PEREZOSAS.keys())
        casos = {
            '=su': 'SUMA(', '=SUM(': 'SUM(', '=raíz(': 'RAÍZ(', '=SI(1;SU': 'SUMA(',
            '=SI(SUMA(A1:A5);TEXTOANTES(': 'TEXTOANTES(', '=SI(SUMA(A1:A5);': 'SI(',
            '=SUMA("MAX(': 'SUMA(', "=SUMA('MAX('!A1;": 'SUMA(', '=SUMA(A1:VA': 'SUMA(',
            '=_xlfn.XLOOKUP(': 'XLOOKUP(', '=SUMA((A1+B1)': 'SUMA(',
        }
        for formula, inicio in casos.items():
            with s.subTest(formula=formula):
                firma, descripcion = A.sugerir(formula, len(formula))
                s.assertTrue(firma.startswith(inicio), firma)
                s.assertTrue(descripcion)
        for texto in ('SUMA', '=A1', '=SUMA(A1)', '=DESCONOCIDA(', '="SUMA("'):
            s.assertIsNone(A.sugerir(texto, len(texto)), texto)
        s.assertTrue(A.sugerir('=SI(SUMA(A1);MAX(A2))', 9)[0].startswith('SUMA('))

    def test_matematicas_y_estadistica(s):
        casos = {
            '=SUMA.CUADRADOS(B1:B4;4)': 30, '=COCIENTE(-7;2)': -3, '=QUOTIENT(1,0)': '#DIV/0!',
            '=REDOND.MULT(1.25;0.5)': 1.5, '=REDOND.MULT(-1;2)': '#NUM!', '=FACT(5.9)': 120,
            '=FACT(171)': '#NUM!', '=M.C.D(12;18;30)': 6, '=M.C.M(B1:B3;4)': 12, '=LCM(-1,2)': '#NUM!',
            '=MIN.SI.CONJUNTO(B1:B3;A1:A3;"a")': 1,
            '=MAX.SI.CONJUNTO(C1:C3;A1:A3;"a";B1:B3;">1")': 30.5,
            '=MAXIFS(B1:B3,A1:A3,"?")': 3, '=MINIFS(B1:B3,A1:A3,"z")': 0,
            '=MAXIFS(B1:B3,A1:C1,"a")': '#VALUE!', '=MINIFS(B1:B3,A1:A3)': '#VALUE!',
            '=PERCENTIL(B1:B4;0.25)': 1.5, '=_xlfn.PERCENTILE.INC(B1:B3,0.75)': 2.5,
            '=CUARTIL(B1:B3;2)': 2, '=CUARTIL.INC(B1:B3;4)': 3, '=PERCENTILE.INC(B1:B3,2)': '#NUM!',
            '=COEF.DE.CORREL(B1:B4;C1:C4)': .9999008670505873, '=CORREL(A1:A3,B1:B3)': '#DIV/0!',
            '=CORREL(B1:B2,C1:C3)': '#N/A', '=DESVEST.M(B1:B3)': 1,
            '=DESVEST.P(B1:B3)': (2 / 3) ** .5, '=VAR.M(B1:B3)': 1, '=VAR.P(B1:B3)': 2 / 3,
        }
        for formula, esperado in casos.items():
            with s.subTest(formula=formula):
                resultado = s.c(formula)
                if isinstance(esperado, float):
                    s.assertAlmostEqual(resultado, esperado)
                else:
                    s.assertEqual(resultado, esperado)

    def test_texto_y_errores(s):
        casos = {
            '=LIMPIAR("a"&UNICAR(9)&"b")': 'ab', '=REEMPLAZAR("abc";2;1;"XY")': 'aXYc',
            '=REPLACE("abc",1,-1,"x")': '#VALUE!', '=UNICAR(128578)': '🙂', '=UNICODE("🙂x")': 128578,
            '=UNICAR(55296)': '#VALUE!', '=UNICODE("")': '#VALUE!',
            '=TEXTOANTES("uno::dos::tres";"::";-1)': 'uno::dos',
            '=TEXTAFTER("casa | Luna","luna",,1)': '', '=TEXTBEFORE("a-b","-",2,0,1)': 'a-b',
            '=TEXTAFTER("a-b","-",-2,0,1)': 'a-b', '=TEXTAFTER("a","-",1,0,0,"otra")': 'otra',
            '=TEXTBEFORE("abc","x")': '#N/A', '=TEXTAFTER("abc","b",0)': '#VALUE!',
            '=TEXTBEFORE("abc","",-1)': 'abc', '=TEXTAFTER("abc","",1)': 'abc',
            '=TEXTOANTES("aaaaa";"aa";-2)': 'a',
            '=ESLOGICO(FALSO)': True, '=ESLOGICO(1)': False, '=NOD()': '#N/A',
            '=ESERR(1/0)': True, '=ESERR(NOD())': False, '=ESNOD(1/0)': False, '=ESNOD(NOD())': True,
        }
        for formula, esperado in casos.items():
            with s.subTest(formula=formula):
                s.assertEqual(s.c(formula), esperado)

    def test_dias_laborables(s):
        s.h['D1'], s.h['D2'], s.h['D3'] = dt.date(2024, 1, 8), dt.date(2024, 1, 8), dt.date(2024, 1, 7)
        casos = {
            '=NSHORA(27;30;0)': 3.5 / 24, '=TIME(0,0,-1)': '#NUM!', '=ISO.NUM.DE.SEMANA(FECHA(2021;1;1))': 53,
            '=DIAS.LAB(FECHA(2024;1;5);FECHA(2024;1;9);D1:D4)': 2,
            '=NETWORKDAYS(DATE(2024,1,9),DATE(2024,1,5),D1:D4)': -2,
            '=DIA.LAB(FECHA(2024;1;5);2;D1:D4)': F.to_excel(dt.date(2024, 1, 10)),
            '=WORKDAY(DATE(2024,1,9),-1,D1:D4)': F.to_excel(dt.date(2024, 1, 5)),
            '=WORKDAY(DATE(2024,1,6),0,D1:D4)': F.to_excel(dt.date(2024, 1, 6)),
            '=WORKDAY(DATE(2024,1,6),6)': F.to_excel(dt.date(2024, 1, 15)),
        }
        for formula, esperado in casos.items():
            with s.subTest(formula=formula):
                s.assertEqual(s.c(formula), esperado)

    def test_recorrer(s):
        r = lambda f, e, en, n: F.recorrer(f, 'H', 'H', e, en, n)
        s.assertEqual(r('=A1+$B$5+SUM(A1:A5)+Otra!A5', 'f', 3, 1), '=A1+$B$6+SUM(A1:A6)+Otra!A5')
        s.assertEqual(r('=A3+SUM(A1:A3)+SUM(A3:A9)+SUM(A3:A3)', 'f', 3, -1), '=#REF!+SUM(A1:A2)+SUM(A3:A8)+SUM(#REF!)')
        s.assertEqual(r('=C1+SUM(B:D)+SUM($3:$4)', 'c', 2, 2), '=E1+SUM(D:F)+SUM($3:$4)')
        s.assertEqual(r('=A1048576+SUM(A2:A1048576)', 'f', 2, 1), '=#REF!+SUM(A3:A1048576)')
        s.assertEqual(r('=XFD1+SUM(XFC1:XFD1)', 'c', 2, 1), '=#REF!+SUM(XFD1:XFD1)')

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
