import copy, io, os, sys, tempfile, unittest, zipfile
R = os.path.dirname(os.path.dirname(os.path.realpath(__file__))); sys.path[:0] = [R, os.path.join(R, 'lib')]
import documento as D, docx
from docx.oxml import parse_xml
from docx.oxml.ns import qn
from lxml import etree
from PIL import Image


def muestra():
    """Documento con de todo: imagen, tabla, campo, enlace, marcador, sección, índice."""
    d = docx.Document(); d.add_heading('Título', 1)
    p = d.add_paragraph('Hola '); r = p.add_run('negrita'); r.bold = True; p.add_run(' fin\tcon tab')
    d.add_paragraph('uno', 'List Bullet'); d.add_paragraph('dos', 'List Number')
    b = io.BytesIO(); Image.new('RGB', (200, 100), (200, 80, 60)).save(b, 'PNG'); b.seek(0)
    d.add_picture(b)
    x = lambda t: parse_xml(t.replace('<w:p>', '<w:p xmlns:w="%s" xmlns:r="%s">' % (D.W, D.NS['r']), 1))
    rid = d.part.relate_to('https://ejemplo.mx', D.RT.HYPERLINK, is_external=True)
    s = d.element.body.find(qn('w:sectPr'))
    s.addprevious(x('<w:p><w:bookmarkStart w:id="1" w:name="m"/><w:r><w:t xml:space="preserve">Ver </w:t></w:r><w:hyperlink r:id="%s"><w:r><w:t>sitio</w:t></w:r></w:hyperlink><w:bookmarkEnd w:id="1"/></w:p>' % rid))
    s.addprevious(x('<w:p><w:r><w:t>Pág </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>PAGE</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>7</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'))
    s.addprevious(x('<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:t>abierto</w:t></w:r></w:p>'))
    t = d.add_table(2, 2); t.cell(0, 0).text = 'A'; t.cell(1, 1).text = 'D'
    d.add_paragraph('Antes de sección'); d.add_section(); d.add_paragraph('Final')
    b = io.BytesIO(); d.save(b); b.seek(0); return b


def cuerpo(b): return [etree.tostring(e) for e in docx.Document(b).element.body]


class P(unittest.TestCase):
    def test_sin_cambios_identico(s):
        m = muestra(); d = D.Documento(m); b = io.BytesIO(); d.escribir(d.lineas, b); s.assertEqual(cuerpo(m), cuerpo(b))

    def test_edicion_conserva_lo_demas(s):
        m = muestra(); d = D.Documento(m); antes = cuerpo(m)
        i = next(i for i, l in enumerate(d.lineas) if l.texto.startswith('Ver'))
        l = copy.copy(d.lineas[i]); l.segs = [('¡Mira! ', '', None, None)] + l.segs; ls = list(d.lineas); ls[i] = l
        b = io.BytesIO(); d.escribir(ls, b); desp = cuerpo(b)
        s.assertEqual([j for j in range(len(antes)) if antes[j] != desp[j]], [i])
        p = docx.Document(b).paragraphs[i]
        s.assertEqual(p.text, '¡Mira! Ver sitio'); s.assertEqual(p.hyperlinks[0].address, 'https://ejemplo.mx'); s.assertIn(b'bookmarkStart', desp[i])

    def test_objetos(s):
        d = D.Documento(muestra()); o = [x[2] for l in d.lineas for x in l.segs if x[2]]
        s.assertEqual([x.tipo for x in o], ['imagen', 'ficha', 'bloque', 'tabla']); s.assertEqual(o[1].etiqueta, '7'); s.assertTrue(o[0].datos)

    def test_dividir_seccion(s):
        d = D.Documento(muestra()); i = next(i for i, l in enumerate(d.lineas) if l.texto.startswith('Antes'))
        l = d.lineas[i]; n = sum('sectPr' in x.ppr for x in d.lineas); ls = list(d.lineas)
        j = next(j for j, x in enumerate(d.lineas) if 'sectPr' in x.ppr); l = d.lineas[j]
        ls[j:j+1] = [D.Linea(l.ppr, [('a', '', None, None)], l.origen), D.Linea(l.ppr, [('b', '', None, None)], l.origen)]
        b = io.BytesIO(); d.escribir(ls, b); s.assertEqual(n, 1); s.assertEqual(len(docx.Document(b).sections), 2)

    def test_listas(s):
        d = D.Documento(); n = d.nueva_lista('decimal'); m = d.nueva_lista('decimal'); v = d.nueva_lista('bullet')
        f = lambda i, k=0: d.estilos.parrafo(D.cambiar('', 'p', 'numPr', {}, {'ilvl': k, 'numId': i}))
        s.assertEqual(d.estilos.marcas([f(n), f(n, 1), f(n, 1), f(n), {}, f(m), f(v)]), ['1.', 'a.', 'b.', '2.', '', '1.', '•'])
        s.assertEqual(f(n)['izq'], 720)

    def test_orden_esquema(s):
        x = D.cambiar('', 'r', 'sz', {'val': 20}); x = D.cambiar(x, 'r', 'b', {}); x = D.cambiar(x, 'r', 'u', {'val': 'single'})
        s.assertEqual([etree.QName(h).localname for h in D.elem(x, 'r')], ['b', 'sz', 'u']); s.assertEqual(D.cambiar(D.cambiar('', 'r', 'b', {}), 'r', 'b'), '')

    def test_celdas(s):
        c = docx.Document().add_table(1, 1).cell(0, 0); c.text = 'a\nb'; c.paragraphs[0].runs[0].bold = True; t = c._tc
        D.celda_poner(t, 'x\ny\nz'); s.assertEqual(D.celda_texto(t).replace(' ', '\n'), 'x\ny\nz')
        D.celda_poner(t, 'x\nz'); s.assertEqual(D.celda_texto(t), 'x\nz'); D.celda_poner(t, ''); s.assertEqual(D.celda_texto(t), ''); s.assertEqual(len(c.paragraphs), 1)

    def test_nuevo_y_contenido(s):
        d = D.Documento(); f = tempfile.mktemp('.png'); Image.new('RGB', (3000, 1000)).save(f)
        o = d.imagen(f); e = d.enlace('https://x.mx')
        ls = [D.Linea('', [('T', '', None, None)]), D.Linea('', [('￼', '', o, None), ('x\x01', '', None, e)]), D.Linea('', [('￼', '', d.tabla(2, 3), None)]), D.Linea('', [('￼', '', d.salto(), None)])]
        b = io.BytesIO(); d.escribir(ls, b); r = docx.Document(b)
        s.assertEqual(len(r.inline_shapes), 1); s.assertEqual(len(r.tables[0].columns), 3); s.assertEqual(r.paragraphs[0].text, 'T')
        d.escribir(ls, b)      # guardar dos veces no duplica
        s.assertEqual(len(docx.Document(b).tables), 1)


if __name__ == '__main__': unittest.main()
