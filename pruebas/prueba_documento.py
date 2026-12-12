import copy, io, os, re, sys, tempfile, unittest, zipfile
R = os.path.dirname(os.path.dirname(os.path.realpath(__file__))); sys.path[:0] = [R, os.path.join(R, 'lib')]
import documento as D, docx
from docx.oxml import parse_xml
from docx.oxml.ns import qn
from docx.shared import Emu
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

    def test_ancho_de_columna(s):
        g = lambda w: parse_xml('<w:gridCol xmlns:w="%s"%s/>' % (D.W, ' w:w="%s"' % w if w else ''))
        s.assertEqual([D.ancho(g(w)) for w in ('2000', '1178.3333333333335', '', '2in')], [2000, 1178, 0, 0])

    def test_fondos(s):
        d = D.Documento(); p = lambda x: '<w:pPr xmlns:w="%s">%s</w:pPr>' % (D.W, x)
        s.assertEqual(d.estilos.parrafo(p('<w:shd w:val="clear" w:color="auto" w:fill="F4F7F1"/>')).get('sombra'), 'F4F7F1')
        s.assertIsNone(d.estilos.parrafo(p('<w:rPr><w:shd w:val="clear" w:fill="FFFF00"/></w:rPr>')).get('sombra'))
        s.assertIsNone(d.color_pagina()); d.d.element.insert(0, parse_xml('<w:background xmlns:w="%s" w:color="FDF6E3"/>' % D.W)); s.assertEqual(d.color_pagina(), 'FDF6E3')

    def test_membrete(s):
        import membrete as M
        def abrir(d): b = io.BytesIO(); d.save(b); b.seek(0); return D.Documento(b)
        d = docx.Document(); s.assertEqual(M.membrete(abrir(d)), [])
        b = io.BytesIO(); Image.new('RGB', (200, 100), (0, 128, 0)).save(b, 'PNG'); png = b.getvalue(); h = d.sections[0].header; p = h.paragraphs[0]
        def ancla(H, V):
            r = p.add_run(); r.add_picture(io.BytesIO(png), width=Emu(200 * 9525)); i = r._r.find('.//' + qn('wp:inline')); x = etree.tostring(i).decode()
            x = re.sub(r'<wp:inline[^>]*>', lambda m: m.group(0).replace('wp:inline', 'wp:anchor behindDoc="1"', 1) + '<wp:positionH relativeFrom="%s">%s</wp:positionH><wp:positionV relativeFrom="%s">%s</wp:positionV>' % (*H, *V), x, count=1)
            i.getparent().replace(i, parse_xml(x.replace('</wp:inline>', '</wp:anchor>')))
        o = lambda n: '<wp:posOffset>%d</wp:posOffset>' % (n * 9525)
        ancla(('page', o(0)), ('page', o(0))); ancla(('margin', o(-10)), ('margin', o(5))); ancla(('page', '<wp:align>center</wp:align>'), ('page', '<wp:align>bottom</wp:align>'))
        c = h.add_paragraph(); c.alignment = 1; c.add_run().add_picture(io.BytesIO(png), width=Emu(100 * 9525))
        forma = '<v:shape xmlns:v="urn:schemas-microsoft-com:vml" style="position:absolute;margin-left:0;margin-top:-75pt;width:150pt;height:75pt;mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical-relative:margin"><v:imagedata r:id="%s"/></v:shape>' % h.part.get_or_add_image(io.BytesIO(png))[0]
        w = h.add_paragraph()._p; ns = 'xmlns:w="%s" xmlns:r="%s"' % (D.W, D.NS['r'])
        w.append(parse_xml('<w:r %s><w:pict>%s</w:pict></w:r>' % (ns, forma)))      # marca de agua de Word
        w.append(parse_xml('<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" %s><mc:Fallback><w:r><w:pict>%s</w:pict></w:r></mc:Fallback></mc:AlternateContent>' % (ns, forma)))      # repetida: no cuenta
        x = abrir(d); m = M.membrete(x); g = x.medidas(); util = g['w'] - g['left'] - g['right']
        s.assertEqual([x[1:] for x in m], [(0, 0, 200, 100), (g['left'] - 10, g['top'] + 5, 200, 100), ((g['w'] - 200) / 2, g['h'] - 100, 200, 100), (g['left'] + (util - 100) / 2, 48, 100, 50), (g['left'] + (util - 200) / 2, g['top'] - 100, 200, 100)])
        s.assertEqual(m[0][0], png)

    def test_encabezado_y_pie(s):
        import encabezado as E
        def abrir(d): b = io.BytesIO(); d.save(b); b.seek(0); return D.Documento(b)
        x = abrir(docx.Document()); s.assertEqual(E.lineas(x, 'header'), []); s.assertEqual(E.editable(x, 'footer'), '')
        E.escribir(x, 'header', 'Informe anual\tConfidencial'); E.escribir(x, 'footer', 'Página {página} de {páginas}')
        b = io.BytesIO(); x.escribir(x.lineas, b); b.seek(0); y = D.Documento(b)
        s.assertEqual([l[0] for l in E.lineas(y, 'header')], ['Informe anual\tConfidencial']); s.assertEqual(E.editable(y, 'footer'), 'Página {página} de {páginas}')
        pie = y.d.sections[0].footer._element; s.assertEqual([f.get(qn('w:instr')).split()[0] for f in pie.iter(qn('w:fldSimple'))], ['PAGE', 'NUMPAGES'])
        d = docx.Document(); h = d.sections[0].header; f = io.BytesIO(); Image.new('RGB', (10, 10)).save(f, 'PNG'); f.seek(0); h.paragraphs[0].add_run().add_picture(f, width=Emu(9525 * 10))
        h.add_paragraph('Viejo'); z = abrir(d); E.escribir(z, 'header', 'Nuevo')      # el párrafo con dibujo se conserva
        e = z.d.sections[0].header._element; s.assertEqual(len(e.findall('.//' + qn('w:drawing'))), 1); s.assertEqual(E.editable(z, 'header'), 'Nuevo')
        s.assertEqual(E.poner('Pág. {página} de {páginas}', 3, 10), 'Pág. 3 de 10')

    def test_indice(s):
        import indice as I
        d = D.Documento(); x = I.armar(d, [(1, 'Introducción', 1), (2, 'Alcance', 2), (1, 'Cierre', 5)])
        s.assertTrue(I.es_indice(x)); s.assertFalse(I.es_indice(parse_xml('<w:sdt xmlns:w="%s"/>' % D.W)))
        s.assertEqual(I.entradas(x), [(0, 'Contenido', ''), (1, 'Introducción', '1'), (2, 'Alcance', '2'), (1, 'Cierre', '5')])
        s.assertEqual(''.join(t.text for t in x.iter(qn('w:instrText'))).split()[0], 'TOC'); s.assertEqual([f.get(qn('w:fldCharType')) for f in x.iter(qn('w:fldChar'))], ['begin', 'separate', 'end'])
        w = parse_xml('<w:sdt xmlns:w="%s"><w:sdtPr><w:docPartObj><w:docPartGallery w:val="Table of Contents"/></w:docPartObj></w:sdtPr><w:sdtContent>'
                      '<w:p><w:pPr><w:pStyle w:val="TDC1"/></w:pPr><w:r><w:t>1</w:t></w:r><w:r><w:tab/><w:t>Datos</w:t></w:r><w:r><w:tab/><w:t>4</w:t></w:r></w:p>'
                      '<w:p><w:pPr><w:pStyle w:val="TDC2"/></w:pPr><w:hyperlink w:anchor="x"><w:r><w:t>Fuentes</w:t></w:r><w:r><w:tab/><w:t>7</w:t></w:r></w:hyperlink></w:p></w:sdtContent></w:sdt>' % D.W)
        s.assertEqual(I.entradas(w), [(1, '1 Datos', '4'), (2, 'Fuentes', '7')])

    def test_notas_al_pie(s):
        import notas as N
        d = D.Documento(); s.assertEqual(N.textos(d), {})
        o = N.nueva(d, 'Fuente: INEGI'); i = N.ident(o); s.assertEqual(N.textos(d), {i: 'Fuente: INEGI'}); s.assertEqual(o.tipo, 'ficha')
        N.nueva(d, 'Segunda'); N.cambiar(d, i, 'Fuente: INEGI, 2020'); s.assertEqual(N.textos(d)[i], 'Fuente: INEGI, 2020'); s.assertEqual(len(N.textos(d)), 2)
        b = io.BytesIO(); d.escribir([D.Linea('', [('Dato', '', None, None), ('￼', '', o, None)])], b); b.seek(0); x = D.Documento(b)
        s.assertEqual(N.textos(x)[i], 'Fuente: INEGI, 2020'); s.assertEqual([N.ident(g[2]) for l in x.lineas for g in l.segs if g[2]], [i])

    def test_columnas(s):
        d = D.Documento(); s.assertEqual(d.columnas(), 1); d.poner_columnas(2); s.assertEqual(d.columnas(), 2)
        b = io.BytesIO(); d.escribir(d.lineas, b); b.seek(0); x = D.Documento(b); s.assertEqual(x.columnas(), 2)
        orden = [etree.QName(h).localname for h in x.cuerpo.find(qn('w:sectPr'))]; s.assertLess(orden.index('cols'), orden.index('docGrid') if 'docGrid' in orden else len(orden))
        x.poner_columnas(1); s.assertEqual(x.columnas(), 1)

    def test_letras_incrustadas(s):
        from docx.opc.part import Part
        d = docx.Document(); ft = d.part.part_related_by(D.RT.FONT_TABLE); ofuscada = bytes.fromhex('EFCDAB8967452301' * 4) + b'resto'
        rid = ft.relate_to(Part(D.PackURI('/word/fonts/font1.odttf'), 'application/vnd.openxmlformats-officedocument.obfuscatedFont', ofuscada, d.part.package), D.RT.FONT)
        x = etree.fromstring(ft.blob); f = etree.SubElement(x, qn('w:font')); f.set(qn('w:name'), 'Prueba')
        e = etree.SubElement(f, qn('w:embedRegular')); e.set(qn('r:id'), rid); e.set(qn('w:fontKey'), '{01234567-89AB-CDEF-0123-456789ABCDEF}'); ft._blob = etree.tostring(x)
        b = io.BytesIO(); d.save(b); b.seek(0)
        s.assertEqual(D.Documento(b).letras(), [bytes(32) + b'resto']); s.assertEqual(D.Documento().letras(), [])

    def test_nuevo_y_contenido(s):
        d = D.Documento(); f = tempfile.mktemp('.png'); Image.new('RGB', (3000, 1000)).save(f)
        o = d.imagen(f); e = d.enlace('https://x.mx')
        ls = [D.Linea('', [('T', '', None, None)]), D.Linea('', [('￼', '', o, None), ('x\x01', '', None, e)]), D.Linea('', [('￼', '', d.tabla(2, 3), None)]), D.Linea('', [('￼', '', d.salto(), None)])]
        b = io.BytesIO(); d.escribir(ls, b); r = docx.Document(b)
        s.assertEqual(len(r.inline_shapes), 1); s.assertEqual(len(r.tables[0].columns), 3); s.assertEqual(r.paragraphs[0].text, 'T')
        d.escribir(ls, b)      # guardar dos veces no duplica
        s.assertEqual(len(docx.Document(b).tables), 1)


if __name__ == '__main__': unittest.main()
