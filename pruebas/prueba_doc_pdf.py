"""El PDF de los documentos, hecho desde la app y sin ningún programa externo."""
import os
import re
import sys
import tempfile
import unittest
R = os.path.dirname(os.path.dirname(os.path.realpath(__file__)))
sys.path[:0] = [R, os.path.join(R, 'lib'), os.path.join(R, 'pruebas')]
import gi
gi.require_version('Gtk', '4.0')
import documento as D
import leer_pdf
import muestra_pdf as M
import notas
import pdf_texto
from docx.oxml import parse_xml
from docx.oxml.ns import qn
from docx.shared import Pt
from lxml import etree


def hacer(d, lineas=None):
    """Las páginas del PDF de un Documento, como texto."""
    f = tempfile.NamedTemporaryFile(suffix='.pdf', delete=False).name
    try:
        avance = list(pdf_texto.pasos(d, d.lineas if lineas is None else lineas, f))
        p = leer_pdf.paginas(f)
        return p, leer_pdf.tamanos(f), leer_pdf.enlaces(f), leer_pdf.imagenes(f), avance
    finally:
        os.unlink(f)


def recargar(d):
    f = tempfile.NamedTemporaryFile(suffix='.docx', delete=False).name
    try:
        d.d.save(f)
        return D.Documento(f)
    finally:
        os.unlink(f)


def junto(paginas):
    return re.sub(r'\s+', ' ', ' '.join(paginas))


class Muestra(unittest.TestCase):
    @classmethod
    def setUpClass(c):
        c.d = M.documento()
        c.antes = etree.tostring(c.d.d.element)
        c.p, c.t, c.enl, c.im, c.avance = hacer(c.d)
        c.todo = junto(c.p)

    def sale_una_vez(s, base, n):
        l = [int(x) for x in re.findall(r'\b%s(\d+)\b' % base, s.todo)]
        s.assertEqual(l, list(range(n)))

    def test_no_se_pierde_ni_repite_texto(s):
        s.sale_una_vez('largo', 1500)           # un párrafo de varias hojas
        s.sale_una_vez('alta', 1100)            # una fila más alta que la hoja
        s.sale_una_vez('col', 700)              # dos columnas
        for i in range(60):
            for j in range(3):
                s.assertEqual(len(re.findall(r'\bf%dc%d\b' % (i, j), s.todo)), 1)

    def test_encabezado_de_tabla_repetido(s):
        con = [i for i, t in enumerate(s.p) if re.search(r'\bf\d+c0\b', t)]
        s.assertGreater(len(con), 1)
        s.assertEqual([i for i, t in enumerate(s.p) if 'ColA' in t], con)

    def test_numero_y_total_de_hojas(s):
        n = len(s.p)
        for i, t in enumerate(s.p):
            s.assertIn('Página %d de %d' % (i + 1, n), re.sub(r'\s+', ' ', t))
            s.assertIn('Informe', t)
        s.assertEqual(s.avance[-1], (n, n))

    def test_marca_de_agua_en_todas(s):
        s.assertTrue(all('BORRADOR' in t for t in s.p))

    def test_notas_en_la_hoja_de_su_llamada(s):
        for llamada, nota in (('Un texto con nota', 'Nota uno al pie'), ('col699', 'Nota dos en columnas')):
            s.assertEqual([i for i, t in enumerate(s.p) if nota in t], [i for i, t in enumerate(s.p) if llamada in t])

    def test_indice_con_las_hojas_de_verdad(s):
        for t in ('Segundo título', 'Tercero'):
            donde = [i + 1 for i, p in enumerate(s.p) if t in p]
            s.assertEqual(donde[0], 1)
            s.assertRegex(re.sub(r'\s+', ' ', s.p[0]), re.escape(t) + r'[ .]*%d\b' % donde[1])

    def test_salto_y_hoja_acostada(s):
        a = next(i for i, t in enumerate(s.p) if 'Antes del salto' in t)
        s.assertIn('Tras el salto', s.p[a + 1])
        s.assertIn('Hoja acostada', s.p[a + 2])
        s.assertEqual([i for i, (w, h) in enumerate(s.t) if w > h], [a + 2])
        s.assertEqual(s.t[a + 2], (792, 612))

    def test_enlaces_e_imagen(s):
        s.assertEqual(s.enl, ['https://ejemplo.mx/a?b=1'])
        s.assertIn((200, 100), s.im)

    def test_el_documento_no_cambia(s):
        s.assertEqual(etree.tostring(s.d.d.element), s.antes)


class Casos(unittest.TestCase):
    def test_vacio(s):
        p, t, *_ = hacer(D.Documento())
        s.assertEqual((len(p), t), (1, [(612, 792)]))

    def test_nota_mas_larga_que_la_hoja(s):
        d = D.Documento()
        q = d.d.add_paragraph('Con nota')
        q._p.append(notas.nueva(d, M.palabras(1500, 'nota')).elems[0])
        d.d.add_paragraph(M.palabras(300, 'tras'))
        p = hacer(recargar(d))[0]
        for base, n in (('nota', 1500), ('tras', 300)):
            s.assertEqual([int(x) for x in re.findall(r'\b%s(\d+)\b' % base, junto(p))], list(range(n)))

    def test_columnas_continuas_y_fila_combinada(s):
        d = D.Documento()
        t = d.d.add_table(3, 2, 'Table Grid')
        t.cell(0, 0).merge(t.cell(2, 0)).text = M.palabras(60, 'izq')
        for i in range(3):
            t.cell(i, 1).text = M.palabras(400, 'der%dx' % i)
        n = t.cell(2, 1).add_table(1, 1)
        n.cell(0, 0).text = 'anidada'
        x = d.d.add_section(M.WD_SECTION.CONTINUOUS)
        x._sectPr.find(qn('w:cols')).set(qn('w:num'), '3')
        d.d.add_paragraph(M.palabras(900, 'bal'))
        todo = junto(hacer(recargar(d))[0])
        for base, n in (('izq', 60), ('der0x', 400), ('der1x', 400), ('der2x', 400), ('bal', 900)):
            s.assertEqual([int(v) for v in re.findall(r'\b%s(\d+)\b' % base, todo)], list(range(n)), base)
        s.assertIn('anidada', todo)

    def test_imagen_mas_grande_que_la_hoja(s):
        d = D.Documento()
        d.d.add_picture(M.foto(600, 1200), width=Pt(2000))
        p, *_, im, _ = hacer(recargar(d))
        s.assertLessEqual(len(p), 2)
        s.assertIn((600, 1200), im)

    def test_oculto_y_borrado_no_salen(s):
        d = D.Documento()
        q = d.d.add_paragraph('visible ')
        q.add_run('escondido').font.hidden = True
        q._p.append(parse_xml('<w:del xmlns:w="%s" w:id="2" w:author="a"><w:r><w:delText>borrado</w:delText></w:r></w:del>' % D.W))
        q._p.append(parse_xml('<w:ins xmlns:w="%s" w:id="3" w:author="a"><w:r><w:t>puesto</w:t></w:r></w:ins>' % D.W))
        t = junto(hacer(recargar(d))[0])
        s.assertIn('visible', t)
        s.assertIn('puesto', t)
        s.assertNotIn('escondido', t)
        s.assertNotIn('borrado', t)

    def test_emoji_como_imagen(s):
        import pdf
        s.assertEqual([m[0] for m in pdf.EMOJI.finditer('a 😀 1 👍🏽 ✓ ⚠️ 🇲🇽 3️⃣ 👩‍🌾')], ['😀', '👍🏽', '⚠️', '🇲🇽', '3️⃣', '👩‍🌾'])

    def test_no_se_puede_escribir(s):
        d = D.Documento()
        with s.assertRaises(OSError):
            list(pdf_texto.pasos(d, d.lineas, '/no/existe/x.pdf'))


if __name__ == '__main__':
    unittest.main()
