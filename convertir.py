"""Abrir y exportar documentos de otros formatos sin programas externos. Sin GTK: se puede usar desde otro hilo.

El tipo se decide por el contenido, no por la extensión: hay muchos .doc que en realidad son RTF, HTML o DOCX."""
import io, os, re, traceback, zipfile
import docx_armar, docx_leer
from documento import Documento
from intermedio import LETRA, PARRAFO, Doc, Estilo, NoSeAbre, Parrafo, Salto, Zip, agrega, leer_xml, numerar

ABRE = ('.doc', '.odt', '.rtf')
EXPORTA = ('odt', 'rtf', 'txt', 'html', 'epub')
MAX_ARCHIVO = 300 * 1024 * 1024
PRINCIPAL = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'
OTRO_TIPO = (('xl/', 'una hoja de cálculo de Excel (.xlsx)'), ('ppt/', 'una presentación de PowerPoint (.pptx)'))
OTRO_ODF = {'spreadsheet': 'una hoja de cálculo (.ods)', 'presentation': 'una presentación (.odp)', 'graphics': 'un dibujo (.odg)'}


def tipo(d):
    """'docx', 'odt', 'rtf', 'doc', 'html', 'mht', 'xml' o 'txt'."""
    c = d[:4096].removeprefix(b'\xef\xbb\xbf').lstrip()
    if not d.strip(b'\0 \t\r\n'): raise NoSeAbre('El archivo está vacío')
    if d[:4] == b'PK\3\4': return _tipo_zip(d)
    if c[:5] == b'{\\rtf': return 'rtf'
    if d[:8] == b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1': return 'doc'
    if c[:5] == b'%PDF-': raise NoSeAbre('El archivo es en realidad un PDF')
    if d[:2] in (b'\xff\xfe', b'\xfe\xff'): c = c.replace(b'\0', b'').lstrip(b'\xff\xfe \t\r\n')
    b = c.lower()
    if re.search(rb'^mime-version:', b, re.M) and b'content-type:' in b: return 'mht'
    if b.startswith(b'<') and (b'schemas.microsoft.com/office/word/2003/wordml' in b or b'schemas.microsoft.com/office/2006/xmlpackage' in b): return 'xml'
    if re.search(rb'<(!doctype\s+html|html|head|body|meta|div|p|table|font|span|h[1-6])[\s>]', b[:2048]) and b.startswith(b'<'): return 'html'
    return 'txt'


def _tipo_zip(d):
    z = Zip(d)
    if 'word/document.xml' in z.nombres: return 'docx'
    m = (z.leer('mimetype') or b'')[:200].decode('ascii', 'replace')
    if 'opendocument.text' in m or not m and 'content.xml' in z.nombres: return 'odt'
    for k, v in OTRO_ODF.items():
        if 'opendocument.' + k in m: raise NoSeAbre('El archivo es en realidad ' + v)
    for k, v in OTRO_TIPO:
        if any(x.startswith(k) for x in z.nombres): raise NoSeAbre('El archivo es en realidad ' + v)
    raise NoSeAbre('El archivo no es un documento de texto')


def abrir(ruta):
    """(los bytes de un .docx igual al archivo, lista de lo que no se conserva). NoSeAbre si no se puede."""
    if os.path.getsize(ruta) > MAX_ARCHIVO: raise NoSeAbre('El archivo es demasiado grande para abrirlo')
    with open(ruta, 'rb') as f: d = f.read(MAX_ARCHIVO + 1)
    return desde_bytes(d)


def desde_bytes(d):
    try:
        t = tipo(d)
        if t == 'docx': return _docx(d), []
        doc = _leer(t, d)
        b = docx_armar.armar(doc)
        return b, doc.perdidas
    except NoSeAbre: raise
    except MemoryError as e: raise NoSeAbre('El archivo es demasiado grande para abrirlo') from e
    except Exception as e:
        traceback.print_exception(e)
        raise NoSeAbre('El archivo está dañado') from e


def _leer(t, d):
    if t == 'odt':
        import odt
        return odt.leer(d)
    if t == 'rtf':
        import rtf
        return rtf.leer(d)
    if t == 'doc':
        import doc_viejo
        return doc_viejo.leer(d)
    if t in ('html', 'mht'):
        import web_leer
        return web_leer.leer(d) if t == 'html' else web_leer.leer_mht(d)
    return _texto_xml(d) if t == 'xml' else _texto(d)


def _docx(d):
    """El mismo .docx; si es plantilla o trae macros se cambia su tipo, que python-docx no acepta otro."""
    z = Zip(d)
    for n in z.nombres: z.leer(n)          # aplica el límite de tamaño
    tipos = z.leer('[Content_Types].xml') or b''
    nuevo = re.sub(rb'application/vnd\.(openxmlformats-officedocument\.wordprocessingml\.template|ms-word\.(document|template)\.macroEnabled(Template)?)\.main\+xml', PRINCIPAL.encode(), tipos)
    if nuevo != tipos:
        b = io.BytesIO()
        with zipfile.ZipFile(b, 'w', zipfile.ZIP_DEFLATED) as s:
            for n in z.z.namelist(): s.writestr(n, nuevo if n == '[Content_Types].xml' else z.leer(n))
        d = b.getvalue()
    Documento(io.BytesIO(d))
    return d


def _nuevo():
    doc = Doc()
    doc.estilos['Normal'] = Estilo('Normal', dict(PARRAFO), {**LETRA, 'sz': 11.0})
    return doc, doc.estilos['Normal']


def _texto(d):
    """Texto simple: un párrafo por renglón."""
    import web_leer
    if d[:2] not in (b'\xff\xfe', b'\xfe\xff') and len(re.findall(rb'[\x00-\x08\x0e-\x1a\x1c-\x1f]', d[:65536])) > min(len(d), 65536) / 1000:
        raise NoSeAbre('El archivo está dañado o no es un documento')
    doc, n = _nuevo()
    for l in web_leer.a_texto(d).replace('\r\n', '\n').replace('\r', '\n').removesuffix('\n').split('\n'):
        p = Parrafo('Normal', dict(n.p), dict(n.f))
        for i, x in enumerate(l.split('\f')):
            if i: p.partes.append(Salto())
            agrega(p.partes, x, n.f)
        doc.bloques.append(p)
    return numerar(doc)


def _texto_xml(d):
    """Word en un solo XML (de 2003 o plano): su texto por párrafos."""
    doc, n = _nuevo()
    raiz = leer_xml(d)
    cuerpo = next((e for e in raiz.iter('{*}body') if 'word' in etiqueta(e)[0]), None)
    if cuerpo is None: raise NoSeAbre('El archivo está dañado')
    for e in cuerpo.iter('{*}p'):
        if 'word' not in etiqueta(e)[0]: continue
        p = Parrafo('Normal', dict(n.p), dict(n.f))
        for x in e.iter('{*}t', '{*}tab', '{*}br'):
            if 'word' not in etiqueta(x)[0] or next((a for a in x.iterancestors('{*}p') if 'word' in etiqueta(a)[0]), None) is not e: continue
            k = etiqueta(x)[1]
            if k != 'tab' or etiqueta(x.getparent())[1] == 'r': agrega(p.partes, x.text or '' if k == 't' else '\t' if k == 'tab' else '\n', n.f)
        doc.bloques.append(p)
    doc.pierde('el formato, las tablas y las imágenes: es un XML de Word y solo se lee su texto')
    return numerar(doc)


def etiqueta(e): return e.tag[1:].split('}') if e.tag[:1] == '{' else ('', e.tag)


def exportar(datos, formato, nombre=''):
    """(los bytes en ese formato, lista de lo que no se conserva) desde los bytes de un .docx."""
    doc = docx_leer.leer(Documento(io.BytesIO(datos)))
    if formato in ('html', 'epub', 'txt'):
        import pagina_web
        b = getattr(pagina_web, formato)(doc, nombre)
    elif formato == 'odt':
        import odt
        b = odt.escribir(doc, nombre)
    elif formato == 'rtf':
        import rtf
        b = rtf.escribir(doc, nombre)
    else: raise ValueError('No sé exportar a ' + formato)
    return b, doc.perdidas
