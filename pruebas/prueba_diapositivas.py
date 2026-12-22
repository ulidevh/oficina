import io, os, sys, unittest, warnings, zipfile
R = os.path.dirname(os.path.dirname(os.path.realpath(__file__))); sys.path[:0] = [os.path.dirname(os.path.realpath(__file__)), R, os.path.join(R, 'lib')]
import buscar_dia as B
import diapositivas
import graficas_dia as G
import laminas as L
import muestra_pptx as M
import pptx
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.util import Emu

NADA = {'mayus': False, 'palabra': False}


def recargar(p):
    b = io.BytesIO()
    with warnings.catch_warnings():
        warnings.simplefilter('error')          # zipfile avisa si dos partes tienen el mismo nombre
        p.save(b)
    b.seek(0)
    return pptx.Presentation(b)


def con_textos(*textos):
    p = pptx.Presentation()
    for t in textos:
        p.slides.add_slide(p.slide_layouts[5]).shapes.title.text_frame.text = t
    return p


class Graficas(unittest.TestCase):
    def setUp(s):
        s.p = pptx.Presentation()
        s.d = s.p.slides.add_slide(s.p.slide_layouts[6])

    def leer(s, *a, **k):
        return G.leer(M.grafica(s.d, *a, caja=(0, 0, 300, 200), **k).chart._chartSpace)

    def test_barras(s):
        d = s.leer('COLUMN_CLUSTERED', [('A', (1, None, 3, 4)), ('B', (5, 6, 7, 8))], titulo='Hola')
        s.assertEqual((d['tipo'], d['horizontal'], d['titulo'], d['leyenda'], d['cat']), ('barras', False, 'Hola', 'b', list(M.MESES)))
        s.assertEqual([(q['nombre'], q['v']) for q in d['series']], [('A', [1, None, 3, 4]), ('B', [5, 6, 7, 8])])
        s.assertEqual(G.escala(d, 5)[1:], (0, 10))

    def test_apiladas(s):
        d = s.leer('BAR_STACKED', [('A', (10, -5)), ('B', (15, -5))], cat=('x', 'y'))
        s.assertTrue(d['horizontal'])
        marcas, a, z = G.escala(d, 5)
        s.assertTrue(a <= -10 and z >= 25 and 0 in [round(m, 9) for m in marcas], marcas)
        s.assertEqual(G.escala(s.leer('COLUMN_STACKED_100', [('A', (1, 2)), ('B', (3, 4))], cat=('x', 'y')), 5)[1:], (0, 1))

    def test_escala_fija(s):
        f = M.grafica(s.d, 'LINE', [('A', (100, 104))], (0, 0, 300, 200), cat=('x', 'y'))
        a = G.escala(G.leer(f.chart._chartSpace), 5)[1]
        s.assertGreaterEqual(a, 95)          # poca variación: no empieza en cero
        f.chart.value_axis.minimum_scale, f.chart.value_axis.maximum_scale, f.chart.value_axis.major_unit = 90, 110, 10
        s.assertEqual(G.escala(G.leer(f.chart._chartSpace), 5), ([90, 100, 110], 90, 110))

    def test_otras(s):
        s.assertEqual(s.leer('DOUGHNUT', [('A', (1, 2))], cat=('x', 'y'))['agujero'], .5)
        for t in ('RADAR', 'AREA'):
            s.assertIsNone(s.leer(t, [('A', (1, 2))], cat=('x', 'y')))
        s.assertIsNone(s.leer('COLUMN_CLUSTERED', [('A', (None, None))], cat=('x', 'y')))
        d = s.leer('PIE', [('Solo', (1, 2))], cat=('x', 'y'))
        s.assertEqual((d['titulo'], d['varia']), ('Solo', True))          # PowerPoint pone el nombre de la única serie

    def test_leer_no_cambia(s):
        f = M.grafica(s.d, 'COLUMN_CLUSTERED', [('A', (1, 2))], (0, 0, 300, 200), cat=('x', 'y'))
        antes = f.chart.part.blob
        G.leer(f.chart._chartSpace)
        s.assertEqual(antes, f.chart.part.blob)


class Orador(unittest.TestCase):
    def test_no_crea_vacias(s):
        p = con_textos('a', 'b')
        d = p.slides[0]
        s.assertEqual(L.leer_orador(d), '')
        L.poner_orador(d, '')
        L.poner_orador(d, '  ')
        L.foto(d)
        s.assertFalse(d.has_notes_slide)
        L.poner_orador(d, 'Saludar\nPresentarse')
        L.limpiar_notas(d)
        q = recargar(p)
        s.assertEqual([L.leer_orador(x) for x in q.slides], ['Saludar\nPresentarse', ''])
        s.assertEqual([x.has_notes_slide for x in q.slides], [True, False])
        L.poner_orador(q.slides[0], '')
        s.assertFalse(recargar(q).slides[0].has_notes_slide)

    def test_foto(s):
        p = con_textos('a')
        d = p.slides[0]
        sin = L.foto(d)
        L.poner_orador(d, 'uno')
        uno = L.foto(d)
        L.poner_orador(d, 'dos')
        dos = L.foto(d)
        for f, t in ((uno, 'uno'), (sin, ''), (dos, 'dos'), (sin, ''), (uno, 'uno')):
            L.revelar(f)
            s.assertEqual((L.leer_orador(d), d.has_notes_slide), (t, bool(t)))
            s.assertEqual(L.leer_orador(recargar(p).slides[0]), t)

    def test_conserva_formato(s):
        p = con_textos('a')
        d = p.slides[0]
        L.poner_orador(d, 'uno\ndos')
        d.notes_slide.notes_text_frame.paragraphs[0].runs[0].font.bold = True
        L.poner_orador(d, 'uno\ndos y tres')
        s.assertTrue(d.notes_slide.notes_text_frame.paragraphs[0].runs[0].font.bold)

    def test_duplicar_con_enlace(s):
        p = con_textos('a')
        d = p.slides[0]
        L.poner_orador(d, 'ver sitio')
        d.notes_slide.notes_text_frame.paragraphs[0].runs[0].hyperlink.address = 'https://ejemplo.mx'
        n = L.duplicar(p, d)
        L.poner_orador(d, 'otra cosa')
        q = recargar(p)
        r = q.slides[1].notes_slide
        s.assertEqual(L.leer_orador(q.slides[1]), 'ver sitio')
        s.assertEqual(r.notes_text_frame.paragraphs[0].runs[0].hyperlink.address, 'https://ejemplo.mx')
        s.assertIs(r.part.part_related_by(RT.SLIDE), q.slides[1].part)
        s.assertIsNot(n.notes_slide.part, d.notes_slide.part)


class Nombres(unittest.TestCase):
    def test_quitar_y_agregar(s):
        """Antes, la diapositiva nueva tapaba a otra en el archivo."""
        p = con_textos('0', '1', '2')
        for i, d in enumerate(p.slides):
            L.poner_orador(d, 'nota %d' % i)
        p.save(io.BytesIO())
        e = p.slides._sldIdLst[0]
        fuera = p.slides[0].part
        p.slides._sldIdLst.remove(e)
        p.part.rels.pop(e.rId)
        d = p.slides.add_slide(p.slide_layouts[5])
        d.shapes.title.text_frame.text = 'nueva'
        L.poner_orador(d, 'nota nueva')
        L.nombres_unicos(p)
        q = recargar(p)
        s.assertEqual([(x.shapes.title.text_frame.text, L.leer_orador(x)) for x in q.slides], [('1', 'nota 1'), ('2', 'nota 2'), ('nueva', 'nota nueva')])
        rid = p.part.relate_to(fuera, RT.SLIDE)          # deshacer: vuelve la que se quitó
        x = p.slides._sldIdLst._add_sldId()
        x.set('id', '999')
        x.set(qn('r:id'), rid)
        L.nombres_unicos(p)
        q = recargar(p)
        s.assertEqual([L.leer_orador(x) for x in q.slides], ['nota 1', 'nota 2', 'nota nueva', 'nota 0'])

    def test_ida_y_vuelta(s):
        a, b = io.BytesIO(), io.BytesIO()
        M.muestra().save(a)
        p = pptx.Presentation(a)
        L.nombres_unicos(p)
        p.save(b)
        a, b = zipfile.ZipFile(a), zipfile.ZipFile(b)
        s.assertEqual(sorted(a.namelist()), sorted(b.namelist()))
        s.assertEqual([n for n in a.namelist() if n.startswith('ppt/') and a.read(n) != b.read(n)], [])


class Buscar(unittest.TestCase):
    def corridas(s, *trozos):
        p = con_textos('')
        q = p.slides[0].shapes.title.text_frame.paragraphs[0]
        for t, negrita in trozos:
            r = q.add_run()
            r.text = t
            r.font.bold = negrita
        return p, q

    def test_partida_entre_corridas(s):
        p, q = s.corridas(('Hola mun', False), ('d', True), ('o cruel', None))
        h, = B.hallazgos(p.slides, 'MUNDO', NADA)
        s.assertEqual((h.a, h.z), (5, 10))
        s.assertEqual(B.cambiar(q._p, h.a, h.z, 'planeta'), 7)
        s.assertEqual([(r.text, r.font.bold) for r in q.runs], [('Hola planeta', False), (' cruel', None)])

    def test_quitar_todo_conserva_letra(s):
        p, q = s.corridas(('Hola', True))
        B.cambiar(q._p, 0, 4, '')
        s.assertEqual((q.text, q._p.find(qn('a:endParaRPr')).get('b')), ('', '1'))

    def test_opciones(s):
        p = con_textos('Casa casa casas c.sa')
        n = lambda t, m=False, w=False: len(B.hallazgos(p.slides, t, {'mayus': m, 'palabra': w}))
        s.assertEqual((n('casa'), n('casa', True), n('casa', False, True), n('casa', True, True), n('c.sa')), (3, 2, 2, 1, 1))

    def test_lugares(s):
        p = con_textos('rojo')
        d = p.slides[0]
        t = d.shapes.add_table(2, 2, 0, 0, Emu(9000), Emu(9000))
        t.table.cell(0, 0).merge(t.table.cell(0, 1))
        t.table.cell(1, 1).text = 'rojo'
        g = d.shapes.add_group_shape()
        g.shapes.add_shape(1, 0, 0, 9, 9).text_frame.text = 'rojo y rojo'
        L.poner_orador(d, 'nada\nrojo')
        l = B.hallazgos(p.slides, 'rojo', NADA)
        s.assertEqual([(h.figura, h.celda, h.p, h.notas) for h in l], [(d.shapes.title.shape_id, None, 0, False), (t.shape_id, (1, 1), 0, False), (g.shape_id, None, 0, False), (g.shape_id, None, 0, False), (None, None, 1, True)])
        s.assertEqual(l, sorted(l, key=lambda h: h.clave))

    def test_campos(s):
        p = con_textos('1')
        L.numerar(p, True)
        s.assertEqual(len(B.hallazgos(p.slides, '1', NADA)), 1)          # el número automático no se busca ni se cambia


if __name__ == '__main__': unittest.main()
