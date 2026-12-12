import io, os, sys, unittest
R = os.path.dirname(os.path.dirname(os.path.realpath(__file__))); sys.path[:0] = [R, os.path.join(R, 'lib')]
import laminas as L, pptx
from pptx.oxml.ns import qn
from pptx.util import Emu
from PIL import Image


def recargar(p): b = io.BytesIO(); p.save(b); b.seek(0); return pptx.Presentation(b)
def cajas(fs): return [(f.left, f.top, f.width, f.height) for f in fs]


class P(unittest.TestCase):
    def setUp(s):
        s.p = pptx.Presentation(); s.d = s.p.slides.add_slide(s.p.slide_layouts[6]); E = Emu
        s.f = [s.d.shapes.add_shape(1, E(x), E(y), E(w), E(h)) for x, y, w, h in ((100000, 200000, 400000, 300000), (900000, 600000, 200000, 200000), (1500000, 100000, 600000, 100000))]

    def test_agrupar_y_desagrupar(s):
        a = cajas(s.f); n = L.agrupar(s.d, s.f[:2]); g = next(f for f in s.d.shapes if f.shape_id == n); s.assertEqual(g._element.tag, qn('p:grpSp'))
        s.assertEqual(cajas([g]), [(100000, 200000, 1000000, 600000)]); s.assertEqual(cajas(g.shapes), a[:2]); s.assertEqual(len(s.d.shapes), 2)
        q = recargar(s.p).slides[0]; g2 = q.shapes[0]; s.assertEqual(cajas(g2.shapes), a[:2])
        g.left += 50000; ids = L.desagrupar(s.d, g); s.assertEqual(len(s.d.shapes), 3); s.assertEqual([f.shape_id for f in s.d.shapes], [s.f[0].shape_id, s.f[1].shape_id, s.f[2].shape_id]); s.assertEqual(ids, [s.f[0].shape_id, s.f[1].shape_id])
        s.assertEqual(cajas(list(s.d.shapes)[:2]), [(x + 50000, y, w, h) for x, y, w, h in a[:2]])

    def test_desagrupar_girado(s):
        n = L.agrupar(s.d, s.f[:2]); g = next(f for f in s.d.shapes if f.shape_id == n); g.rotation = 90; L.desagrupar(s.d, g); f = list(s.d.shapes)[1]
        s.assertEqual(f.rotation, 90); cx, cy = f.left + f.width / 2, f.top + f.height / 2; s.assertAlmostEqual(cx, 600000 - (700000 - 500000), delta=2); s.assertAlmostEqual(cy, 500000 + (1000000 - 600000), delta=2)

    def test_acomodar(s):
        L.acomodar(s.f, 'l', s.p.slide_width, s.p.slide_height); s.assertEqual({f.left for f in s.f}, {100000})
        L.acomodar(s.f, 'b', s.p.slide_width, s.p.slide_height); s.assertEqual({f.top + f.height for f in s.f}, {800000})
        for i, f in enumerate(s.f): f.left = Emu([0, 300000, 2000000][i])
        L.acomodar(s.f, 'h', s.p.slide_width, s.p.slide_height); l = sorted(s.f, key=lambda f: f.left); s.assertEqual([l[1].left - l[0].left - l[0].width, l[2].left - l[1].left - l[1].width], [700000, 700000])
        f = s.f[1]; L.acomodar([f], 'c', s.p.slide_width, s.p.slide_height); s.assertEqual(f.left + f.width / 2, s.p.slide_width / 2)
        f.rotation = 90; L.acomodar([f, s.f[0]], 't', s.p.slide_width, s.p.slide_height); s.assertEqual(L.limites(f)[1], L.limites(s.f[0])[1])

    def test_girar(s):
        f = s.f[0]; L.girar(f, 90); s.assertEqual(f._element.find('.//' + qn('a:xfrm')).get('rot'), '5400000'); L.girar(f, -90); s.assertIsNone(f._element.find('.//' + qn('a:xfrm')).get('rot'))
        L.girar(f, 45); L.girar(f, 0); s.assertEqual(f.rotation, 0)
        d = s.p.slides.add_slide(s.p.slide_layouts[1]); t = d.shapes.title; s.assertIsNone(t._element.find('.//' + qn('a:xfrm'))); L.girar(t, -90); x = t._element.find('.//' + qn('a:xfrm')); s.assertEqual((x.get('rot'), x.find(qn('a:ext')) is not None), ('16200000', True))
        c = s.d.shapes.add_connector(1, 0, 0, 400, 0); L.girar(c, 90); s.assertEqual(L.puntas(c), ((200, -200), (200, 200)))

    def test_tabla(s):
        f = s.d.shapes.add_table(2, 3, 0, 0, 3000, 1000); t = f.table; t.cell(0, 0).text = 'Uno'; t.cell(0, 0).text_frame.paragraphs[0].runs[0].font.bold = True
        L.meter(f, 'f', 0, False); s.assertEqual([len(t.rows), t.cell(0, 0).text, t.cell(1, 0).text], [3, '', 'Uno']); s.assertTrue(f._element.find('.//' + qn('a:tc') + '//' + qn('a:endParaRPr')).get('b') == '1')
        L.meter(f, 'c', 2, True); s.assertEqual(len(t.columns), 4); s.assertEqual(f.width, 4000); s.assertEqual(f.height, 1500)
        L.sacar(f, 'c', 0); L.sacar(f, 'f', 2); s.assertEqual((len(t.columns), len(t.rows), f.width, f.height), (3, 2, 3000, 1000)); s.assertFalse(L.unidas(f))
        t.cell(0, 0).merge(t.cell(0, 1)); s.assertTrue(L.unidas(f)); q = recargar(s.p).slides[0].shapes[-1]; s.assertEqual(len(q.table.columns), 3)

    def test_numeros(s):
        s.p.slides.add_slide(s.p.slide_layouts[1]); s.assertFalse(L.hay_numeros(s.p)); L.numerar(s.p, True); q = recargar(s.p)
        for i, d in enumerate(q.slides, 1):
            f = [f for f in d.shapes if f.is_placeholder and f.placeholder_format.type == 13]; s.assertEqual(len(f), 1); s.assertEqual(f[0]._element.find('.//' + qn('a:fld')).get('type'), 'slidenum'); s.assertEqual(f[0].text_frame.text, str(i)); s.assertIsNotNone(f[0].left)
        L.numerar(s.p, True); s.assertEqual(sum(len(L.numeros(d)) for d in s.p.slides), 2); L.numerar(s.p, False); s.assertFalse(L.hay_numeros(s.p))

    def test_duplicar(s):
        b = io.BytesIO(); Image.new('RGB', (30, 20), (200, 30, 30)).save(b, 'PNG'); b.seek(0); s.d.shapes.add_picture(b, 0, 0); s.d.notes_slide.notes_text_frame.text = 'Nota'; s.f[0].text_frame.text = 'Hola'
        n = L.duplicar(s.p, s.d); s.assertEqual(len(s.p.slides), 2); s.assertEqual([f.shape_id for f in n.shapes], [f.shape_id for f in s.d.shapes]); n.shapes[0].text_frame.text = 'Copia'; s.assertEqual(s.f[0].text_frame.text, 'Hola')
        q = recargar(s.p); a, z = q.slides; s.assertEqual(z.shapes[0].text_frame.text, 'Copia'); s.assertEqual(z.shapes[-1].image.blob, a.shapes[-1].image.blob); s.assertEqual(z.notes_slide.notes_text_frame.text, 'Nota'); s.assertEqual(z.slide_layout, q.slide_layouts[6])


if __name__ == '__main__': unittest.main()
