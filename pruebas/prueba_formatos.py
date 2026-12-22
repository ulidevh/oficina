"""Exportar y abrir ODT, RTF, HTML, EPUB, TXT y .doc sin LibreOffice: ida y vuelta, muestras hechas por otro programa y archivos hostiles."""
import base64, contextlib, io, os, re, struct, sys, tempfile, unittest, zipfile
from unittest import mock
R = os.path.dirname(os.path.dirname(os.path.realpath(__file__))); sys.path[:0] = [R, os.path.join(R, 'lib'), os.path.join(R, 'pruebas')]
from lxml import etree, html as lhtml
import convertir, docx_leer, sistema
import documento as D
import muestra_formatos as M
from intermedio import Imagen, NoSeAbre, Nota, Tabla, parrafos, todos, url_buena

MUESTRAS = os.path.join(R, 'pruebas', 'muestras')
OFFICE = 'urn:oasis:names:tc:opendocument:xmlns:office:1.0'
TEXT = 'urn:oasis:names:tc:opendocument:xmlns:text:1.0'
TABLE = 'urn:oasis:names:tc:opendocument:xmlns:table:1.0'


def muestra(n):
    with open(os.path.join(MUESTRAS, n), 'rb') as f: return f.read()


def texto(doc): return '\n'.join(p.texto for p in parrafos(doc.bloques))
def abre(d): return M.leer(convertir.desde_bytes(d)[0])


def zipea(**partes):
    b = io.BytesIO()
    with zipfile.ZipFile(b, 'w', zipfile.ZIP_DEFLATED) as z:
        for n, d in partes.items(): z.writestr(n.replace('__', '/').replace('_xml', '.xml'), d)
    return b.getvalue()


def odt(cuerpo, antes=''):
    return zipea(mimetype='application/vnd.oasis.opendocument.text',
                 content_xml='%s<office:document-content xmlns:office="%s" xmlns:text="%s" xmlns:table="%s"><office:body><office:text>%s'
                 '</office:text></office:body></office:document-content>' % (antes, OFFICE, TEXT, TABLE, cuerpo))


class Formatos(unittest.TestCase):
    @classmethod
    def setUpClass(c):
        c.t = tempfile.TemporaryDirectory()
        c.addClassCleanup(c.t.cleanup)
        with open(M.completo(c.t.name), 'rb') as f: c.docx = f.read()
        c.doc = M.leer(c.docx)
        # ningún camino puede usar LibreOffice ni otro programa
        for p in (mock.patch.object(sistema, 'soffice', lambda: None),
                  mock.patch('subprocess.Popen', side_effect=AssertionError('se llamó a otro programa'))):
            p.start()
            c.addClassCleanup(p.stop)

    def exporta(s, e): return convertir.exportar(s.docx, e, 'Mi informe')

    def no_abre(s, d, dice):
        with s.assertRaises(NoSeAbre) as e: convertir.desde_bytes(d)
        s.assertIn(dice, str(e.exception))

    # ----- ida y vuelta -----
    def test_ida_y_vuelta(s):
        for e in ('odt', 'rtf'):
            with s.subTest(e):
                b, perdidas = s.exporta(e)
                s.assertEqual(perdidas, [])
                s.assertEqual(convertir.tipo(b), e)
                difs = M.iguales(s.doc, abre(b)).split('\n')
                # en ODT un párrafo que solo tiene un salto queda como párrafo que empieza página
                s.assertLessEqual(len([x for x in difs if x]), 3 if e == 'odt' else 0, difs)
                otra, _ = convertir.exportar(convertir.desde_bytes(b)[0], e, 'Mi informe')
                s.assertEqual(M.iguales(abre(b), abre(otra)), '')

    def test_de_otro_programa(s):
        """Muestras hechas por LibreOffice con el mismo documento."""
        for n in ('libreoffice.odt', 'libreoffice.rtf', 'libreoffice.doc'):
            with s.subTest(n):
                d = abre(muestra(n))
                s.assertEqual([p.texto for p in parrafos(d.bloques) if p.texto], [p.texto for p in parrafos(s.doc.bloques) if p.texto])
                s.assertEqual([p.marca for p in parrafos(d.bloques) if p.marca], [p.marca for p in parrafos(s.doc.bloques) if p.marca])
                s.assertEqual([p.estilo.lower() for p in d.bloques if not isinstance(p, Tabla)][:2], ['title', 'heading1'])
                for clase, k in ((Imagen, 1), (Nota, 1)): s.assertEqual(sum(isinstance(x, clase) for p in parrafos(d.bloques) for x in p.partes), k, clase)
                t, = (x for x in d.bloques if isinstance(x, Tabla))
                s.assertEqual([[(c.cols, c.filas, c.fondo) for c in f.celdas] for f in t.filas],
                              [[(2, 1, 'F9F06B'), (1, 1, None)], [(1, 1, None), (1, 1, None), (1, 2, None)], [(1, 1, None), (1, 1, None)]])
                letra = {x.texto.strip(): x for p in parrafos(d.bloques) for x in p.partes if hasattr(x, 'texto')}
                s.assertTrue(letra['negrita'].f['b'] and letra['cursiva'].f['i'] and letra['subrayado'].f['u'] and letra['tachado'].f['strike'])
                s.assertEqual((letra['rojo grande'].f['color'], letra['rojo grande'].f['sz'], letra['rojo grande'].f['fuente']),
                              ('C01C28', 18, 'Courier New'))
                s.assertEqual(letra['el sitio'].url, 'https://ejemplo.mx/a?b=1&c=2')
                s.assertIn('Empresa', d.encabezados['normal'][0].texto)
                s.assertIn('Pie de prueba', d.pies['normal'][0].texto)
                h, g = d.hoja, s.doc.hoja
                for k in ('w', 'h', 'izq', 'der'): s.assertAlmostEqual(getattr(h, k), getattr(g, k), delta=1.1)

    # ----- cada formato -----
    def test_odt(s):
        z = zipfile.ZipFile(io.BytesIO(s.exporta('odt')[0]))
        i = z.infolist()[0]
        s.assertEqual((i.filename, i.compress_type, i.extra, z.read(i)), ('mimetype', zipfile.ZIP_STORED, b'', b'application/vnd.oasis.opendocument.text'))
        man = etree.fromstring(z.read('META-INF/manifest.xml'))
        dichos = {e.get('{urn:oasis:names:tc:opendocument:xmlns:manifest:1.0}full-path') for e in man}
        s.assertEqual(set(z.namelist()) - {'mimetype', 'META-INF/manifest.xml'}, dichos - {'/'})
        for n in z.namelist():
            if n.endswith('.xml'): etree.fromstring(z.read(n))

    def test_rtf_solo_ascii(s):
        b = s.exporta('rtf')[0]
        b.decode('ascii')
        s.assertIn(b'\\u-10179?\\u-8704?', b)          # 😀 en dos mitades
        s.assertEqual(len(re.findall(rb'(?<!\\)\{', b)), len(re.findall(rb'(?<!\\)\}', b)))

    def test_html(s):
        b, perdidas = s.exporta('html')
        s.assertEqual(perdidas, ['los comentarios'])
        t = b.decode()
        s.assertIn('&lt;b&gt;&amp;amp;&lt;/b&gt;', t)
        d = lhtml.fromstring(b)
        for x in d.iter('img', 'link', 'script', 'iframe'): s.assertTrue(x.tag == 'img' and x.get('src').startswith('data:image/png;base64,'))
        s.assertEqual(base64.b64decode(d.find('.//img').get('src').split(',')[1])[:4], b'\x89PNG')
        s.assertEqual([x.text_content() for x in d.iter('h1', 'h2')][-3:], ['Primer título', 'Listas', 'Segunda página'])
        s.assertEqual(d.find('.//*[@colspan]').get('colspan'), '2')

    def test_epub(s):
        z = zipfile.ZipFile(io.BytesIO(s.exporta('epub')[0]))
        i = z.infolist()[0]
        s.assertEqual((i.filename, i.compress_type, i.extra, z.read(i)), ('mimetype', zipfile.ZIP_STORED, b'', b'application/epub+zip'))
        opf = etree.fromstring(z.read('META-INF/container.xml')).find('.//{*}rootfile').get('full-path')
        p, base = etree.fromstring(z.read(opf)), os.path.dirname(opf)
        s.assertEqual(p.get('version'), '3.0')
        for k in ('identifier', 'title', 'language'): s.assertTrue(p.find('.//{http://purl.org/dc/elements/1.1/}' + k).text)
        s.assertTrue([m for m in p.iter('{*}meta') if m.get('property') == 'dcterms:modified'])
        cosas = {x.get('id'): x for x in p.find('{*}manifest')}
        archivos = {os.path.normpath(os.path.join(base, x.get('href'))) for x in cosas.values()}
        s.assertEqual(archivos | {'mimetype', 'META-INF/container.xml', opf}, set(z.namelist()))
        s.assertTrue(all(x.get('idref') in cosas for x in p.find('{*}spine')))
        nav, = (x for x in cosas.values() if x.get('properties') == 'nav')
        ids = {}
        for n in archivos:
            if n.endswith('.xhtml'): ids[os.path.basename(n)] = {e.get('id') for e in etree.fromstring(z.read(n)).iter() if e.get('id')}
        n = etree.fromstring(z.read(os.path.join(base, nav.get('href'))))
        enlaces = [(a.get('href'), a.text) for a in n.iter('{*}a')]
        s.assertIn('Segunda página', [x[1] for x in enlaces])
        for h, _ in enlaces:
            f, _, i = h.partition('#')
            s.assertTrue(f in ids and (not i or i in ids[f]), h)

    def test_txt(s):
        t = s.exporta('txt')[0].decode('utf-8-sig')
        for x in (M.RARO, 'uno a', 'I)', 'Texto de la nota al pie', 'Combinada'): s.assertIn(x, t)
        s.assertNotIn('\ufffc', t)

    def test_no_cambia_el_documento(s):
        d = D.Documento(io.BytesIO(s.docx))
        antes = etree.tostring(d.cuerpo), etree.tostring(d.parte.styles.element)
        docx_leer.leer(d)
        s.assertEqual((etree.tostring(d.cuerpo), etree.tostring(d.parte.styles.element)), antes)

    def test_vacio(s):
        b = io.BytesIO()
        D.Documento().d.save(b)
        for e in convertir.EXPORTA: s.assertIsInstance(convertir.exportar(b.getvalue(), e, '')[0], bytes, e)
        for e in ('odt', 'rtf', 'html'): s.assertEqual(texto(abre(convertir.exportar(b.getvalue(), e, '')[0])).strip(), '')

    def test_rtf_filas_con_la_misma_definicion(s):
        d = abre(b'{\\rtf1 \\trowd\\clbrdrt\\brdrs\\brdrw20\\cellx2000\\cellx4000\\intbl a\\cell b\\cell\\row\\intbl c\\cell d\\cell\\row\\pard fin}')
        t = d.bloques[0]
        s.assertEqual([[c.bloques[0].texto for c in f.celdas] for f in t.filas], [['a', 'b'], ['c', 'd']])
        s.assertEqual([f.celdas[0].bordes['arriba'][:2] for f in t.filas], [('single', 1.0)] * 2)

    # ----- .doc que no lo son, y los que no se pueden abrir -----
    def test_disfrazados(s):
        s.assertEqual(texto(abre(b'{\\rtf1\\ansi Hola \\b fuerte\\b0\\par otra}')), 'Hola fuerte\notra')
        s.assertEqual(texto(abre(s.docx)), texto(s.doc))
        s.assertEqual(texto(abre('año\r\ndos\ttab\r\n'.encode('cp1252'))), 'año\ndos\ttab')
        s.assertEqual(texto(abre('\ufeffaño\nx'.encode('utf-16-le'))), 'año\nx')
        s.assertEqual(texto(abre(b'<html><meta charset="iso-8859-1"><p>a\xf1o &lt;b&gt;<p>dos')), 'año <b>\ndos')
        w = b'<?xml version="1.0"?><w:wordDocument xmlns:w="http://schemas.microsoft.com/office/word/2003/wordml"><w:body><w:p><w:r><w:t>uno</w:t></w:r></w:p><w:p/></w:body></w:wordDocument>'
        d, perdidas = convertir.desde_bytes(w)
        s.assertEqual((texto(M.leer(d)), len(perdidas)), ('uno\n', 1))
        foto = base64.b64encode(M.foto())
        d = abre(b'MIME-Version: 1.0\nContent-Type: multipart/related; boundary="X"\n\n--X\nContent-Location: file:///C:/a/b.htm\nContent-Type: text/html; charset="utf-8"\n\n'
                 b'<html><p>hola<img src="f/1.png"></html>\n--X\nContent-Location: file:///C:/a/f/1.png\nContent-Transfer-Encoding: base64\nContent-Type: image/png\n\n' + foto + b'\n--X--\n')
        s.assertEqual((texto(d), [type(x).__name__ for x in d.bloques[0].partes]), ('hola', ['Corrida', 'Imagen']))

    def test_plantilla_y_macros(s):
        z = zipfile.ZipFile(io.BytesIO(s.docx))
        for t in ('openxmlformats-officedocument.wordprocessingml.template', 'ms-word.document.macroEnabled'):
            b = io.BytesIO()
            with zipfile.ZipFile(b, 'w') as y:
                for n in z.namelist(): y.writestr(n, z.read(n).replace(b'openxmlformats-officedocument.wordprocessingml.document.main', t.encode()
                                                                       + b'.main') if n == '[Content_Types].xml' else z.read(n))
            s.assertEqual(texto(abre(b.getvalue())), texto(s.doc))

    def test_html_de_verdad(s):
        d, perdidas = convertir.desde_bytes(b'''<html><head><style>p.x {color:red; text-align:center} @media print { p {color:blue} }</style><script>var a = "<p>no</p>"</script></head>
            <body><h1>T</h1><p class=x>a <b>b</b> <a href="javascript:x()">malo</a> <a href="https://e.mx">bien</a></p><ol start=3><li>uno<ul><li>sub</ul><li>dos</ol>
            <table border=1><tr><th colspan=2>C<tr><td rowspan=9>A<td>B<tr><td>D</table><img src="http://e.mx/x.png" alt="fuera"></body></html>''')
        d = M.leer(d)
        s.assertEqual([(p.texto, p.marca) for p in parrafos(d.bloques)],
                      [('T', ''), ('a b malo bien', ''), ('uno', '3.'), ('sub', '◦'), ('dos', '4.'), ('C', ''), ('A', ''), ('B', ''), ('D', ''),
                       ('fuera', '')])
        s.assertEqual((d.bloques[1].p['jc'], d.bloques[1].partes[0].f['color'], [x.url for x in d.bloques[1].partes if x.url]),
                      ('center', 'FF0000', ['https://e.mx']))
        s.assertEqual([c.filas for f in d.bloques[5].filas for c in f.celdas], [1, 2, 1, 1])
        s.assertEqual(perdidas, ['las imágenes que no van dentro del archivo'])

    def test_doc_con_problemas(s):
        d = muestra('libreoffice.doc')
        lugar = d.index(b'\xec\xa5')          # empieza WordDocument
        con_clave = bytearray(d)
        con_clave[lugar + 11] |= 1
        s.no_abre(bytes(con_clave), 'contraseña')
        nombre = 'WordDocument'.encode('utf-16-le')
        i, n = d.index(nombre), 'EncryptedPackage'.encode('utf-16-le')
        s.no_abre(d[:i] + n.ljust(64, b'\0') + struct.pack('<H', len(n) + 2) + d[i + 66:], 'contraseña')
        s.no_abre(d[:i] + 'Workbook'.encode('utf-16-le').ljust(64, b'\0') + struct.pack('<H', 18) + d[i + 66:], 'otro programa')
        s.no_abre(d[:4000], 'dañado')

    def test_no_son_documentos(s):
        s.no_abre(b'', 'vacío')
        s.no_abre(b'\0' * 5000, 'vacío')
        s.no_abre(bytes(range(256)) * 20, 'dañado')
        s.no_abre(b'%PDF-1.7\n', 'PDF')
        s.no_abre(b'PK\3\4' + b'x' * 100, 'dañado')
        s.no_abre(zipea(xl__workbook_xml='<a/>'), 'Excel')
        s.no_abre(zipea(mimetype='application/vnd.oasis.opendocument.spreadsheet', content_xml='<a/>'), '.ods')

    def test_estropeados(s):
        """Cortados o con bytes cambiados: se abren como se pueda o se dice que no, pero nada más."""
        import random
        azar = random.Random(7)
        for n in ('libreoffice.doc', 'libreoffice.rtf', 'libreoffice.odt'):
            d = muestra(n)
            for k in range(40):
                m = bytearray(d[:azar.randrange(len(d))] if k % 4 == 0 else d)
                for _ in range(azar.randrange(1, 60)): m[azar.randrange(len(m))] = azar.randrange(256)
                try:
                    with contextlib.redirect_stderr(io.StringIO()): convertir.desde_bytes(bytes(m))
                except NoSeAbre: pass

    # ----- archivos hostiles -----
    def test_sin_entidades_ni_archivos_de_fuera(s):
        f = os.path.join(s.t.name, 'secreto.txt')
        with open(f, 'w') as x: x.write('SECRETO')
        dtd = '<!DOCTYPE a [<!ENTITY x SYSTEM "file://%s">]>' % f
        for d in (odt('<text:p>a&x;b</text:p>', dtd), ('<html><img src="%s"><img src="file://%s"><p>a</html>' % (f, f)).encode(),
                  (dtd + '<w:wordDocument xmlns:w="http://schemas.microsoft.com/office/word/2003/wordml"><w:body><w:p><w:r><w:t>a&x;</w:t></w:r></w:p></w:body></w:wordDocument>').encode(),
                  ('{\\rtf1 a{\\field{\\*\\fldinst INCLUDEPICTURE "%s"}{\\fldrslt b}}{\\field{\\*\\fldinst INCLUDETEXT "%s"}{\\fldrslt c}}}'
                   % (f, f)).encode()):
            try: b = convertir.desde_bytes(d)[0]
            except NoSeAbre: continue
            z = zipfile.ZipFile(io.BytesIO(b))
            s.assertFalse([n for n in z.namelist() if b'SECRETO' in z.read(n) or b'secreto.txt' in z.read(n)])

    def test_mil_risas(s):
        e = '<!DOCTYPE a [<!ENTITY a0 "jajajajaja">%s]>' % ''.join('<!ENTITY a%d "%s">' % (i, '&a%d;' % (i - 1) * 10) for i in range(1, 10))
        try: b = convertir.desde_bytes(odt('<text:p>&a9;</text:p>', e))[0]
        except NoSeAbre: return
        s.assertLess(len(b), 200_000)

    def test_bomba_y_repeticiones(s):
        import intermedio
        with mock.patch.object(intermedio, 'MAX_ZIP', 1_000_000):
            s.no_abre(odt('<text:p>%s</text:p>' % ('a' * 1_500_000)), 'demasiado grande')
            s.no_abre(zipea(word__document_xml='<a>' + ' ' * 1_500_000 + '</a>'), 'demasiado grande')
        s.assertLess(len(texto(abre(odt('<text:p>a<text:s text:c="999999999"/>b</text:p>')))), 1_000_000)
        t = '<table:table><table:table-column table:number-columns-repeated="99999999"/><table:table-row table:number-rows-repeated="99999999"><table:table-cell table:number-columns-repeated="99999999"><text:p>x</text:p></table:table-cell></table:table-row></table:table>'
        for d in (odt(t), b'<html><table>' + b'<tr><td colspan=9999 rowspan=9999>x' * 3000 + b'</table></html>', b'<html>' + b'<div>' * 20000 + b'x',
                  b'{\\rtf1 ' + b'{' * 100000):
            try: convertir.desde_bytes(d)
            except NoSeAbre: pass

    def test_enlaces_peligrosos(s):
        for u in ('javascript:alert(1)', 'JaVa\tscript:x', 'file:///etc/passwd', 'data:text/html,x', 'vbscript:x', '\\\\srv\\x'): s.assertEqual(url_buena(u),
                '', u)
        for d in (odt('<text:p><text:a xmlns:xlink="http://www.w3.org/1999/xlink" xlink:href="javascript:x">a</text:a></text:p>'),
                  b'{\\rtf1 {\\field{\\*\\fldinst HYPERLINK "javascript:x"}{\\fldrslt a}}}'):
            s.assertEqual([x.url for p in todos(abre(d)) for x in p.partes], [''])


if __name__ == '__main__': unittest.main()
