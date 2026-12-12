"""Lectura y escritura de .docx sin GTK. Un documento es una lista de Linea; lo que no se entiende se conserva como Obj."""
import copy, os, re
import docx
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import XmlPart
from docx.oxml import parse_xml
from docx.oxml.ns import qn
from docx.shared import Emu, Pt
from lxml import etree

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
NS = {'w': W, 'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
      'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
      'wp': 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'}
TEXTO = {qn('w:t'), qn('w:tab'), qn('w:br'), qn('w:cr'), qn('w:noBreakHyphen'), qn('w:softHyphen')}
IGNORA = {qn('w:rPr'), qn('w:lastRenderedPageBreak')}
ANTES = {qn('w:' + x) for x in ('bookmarkStart', 'commentRangeStart', 'permStart', 'moveFromRangeStart', 'moveToRangeStart')}
DESPUES = {qn('w:' + x) for x in ('bookmarkEnd', 'commentRangeEnd', 'permEnd', 'moveFromRangeEnd', 'moveToRangeEnd')}
PPR = 'pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange'.split()
RPR = 'rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof snapToGrid vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd fitText vertAlign rtl cs em lang eastAsianLayout specVanish oMath rPrChange'.split()


CASILLA = {'casilla': '☐', 'hecha': '☑'}


class Obj:
    """Contenido no textual dentro del texto (imagen, campo, tabla...): `elems` se escribe tal cual."""
    def __init__(s, tipo, elems, etiqueta='', datos=None, tam=None):
        s.tipo, s.elems, s.etiqueta, s.datos, s.tam = tipo, elems, etiqueta, datos, tam


class Enlace:
    def __init__(s, elem, url): s.elem, s.url = elem, url


class Linea:
    """segs = [(texto, rPr en xml, Obj o None, Enlace o None)]"""
    def __init__(s, ppr='', segs=None, origen=None): s.ppr, s.segs, s.origen = ppr, segs or [], origen
    def firma(s):
        r = []
        for t, f, o, e in s.segs:
            if r and o is None and r[-1][2] is None and r[-1][1] == f and r[-1][3] is e: r[-1] = (r[-1][0] + t, f, None, e)
            elif t or o: r.append((t, f, o, e))
        return s.ppr, r
    @property
    def texto(s): return ''.join(x[0] for x in s.segs)


def esc(t): return t.replace('&', '&amp;').replace('<', '&lt;').replace('"', '&quot;')
def xml(e): return '' if e is None or (len(e) == 0 and not e.attrib) else etree.tostring(e, encoding='unicode', with_tail=False)
_vacios = {'p': '<w:pPr xmlns:w="%s"/>' % W, 'r': '<w:rPr xmlns:w="%s"/>' % W}
def elem(x, clase): return parse_xml(x or _vacios[clase])
def val(e, n='w:val', d=None): return d if e is None else e.get(qn(n), d)


def ancho(e):
    """Ancho de una columna en twips; algunos programas lo escriben con decimales. Si no se entiende, 0."""
    try: return int(float(val(e, 'w:w') or 0))
    except ValueError: return 0


def cambiar(x, clase, nombre, atributos=None, hijos=None):
    """Devuelve el pPr/rPr con el hijo w:nombre puesto (atributos) o quitado (None), en el orden del esquema."""
    e = elem(x, clase); orden = PPR if clase == 'p' else RPR
    for h in e.findall(qn('w:' + nombre)): e.remove(h)
    if atributos is not None:
        n = etree.SubElement(e, qn('w:' + nombre)); e.remove(n)
        for k, v in atributos.items(): n.set(qn('w:' + k), str(v))
        for k, v in (hijos or {}).items(): etree.SubElement(n, qn('w:' + k)).set(qn('w:val'), str(v))
        pos = orden.index(nombre)
        i = next((i for i, h in enumerate(e) if etree.QName(h).localname in orden and orden.index(etree.QName(h).localname) > pos), len(e))
        e.insert(i, n)
    return xml(e)


def ajustar(x, clase, nombre, **at):
    """Cambia solo esos atributos de w:nombre; None quita el atributo."""
    v = elem(x, clase).find(qn('w:' + nombre)); d = {etree.QName(k).localname: w for k, w in v.attrib.items()} if v is not None else {}
    d.update(at); d = {k: w for k, w in d.items() if w is not None}; return cambiar(x, clase, nombre, d or None)


def texto_de(e):
    return ''.join(t.text or '' if t.tag == qn('w:t') else '\t' if t.tag == qn('w:tab') else ' '
                   for t in e.iter(qn('w:t'), qn('w:tab'), qn('w:br')) if t.getparent().tag == qn('w:r'))


def run(rpr, texto):
    """Uno o más w:r para un texto con tabuladores y saltos."""
    r = etree.Element(qn('w:r'), nsmap={'w': W}); r = parse_xml(etree.tostring(r))
    if rpr: r.append(elem(rpr, 'r'))
    for p in re.split('([\t ‑­])', re.sub('[\x00-\x08\x0b-\x1f￾￿￼]', '', texto)):
        if not p: continue
        n = {'\t': 'tab', ' ': 'br', '‑': 'noBreakHyphen', '­': 'softHyphen'}.get(p)
        x = etree.SubElement(r, qn('w:' + (n or 't')))
        if not n:
            x.text = p
            if p != p.strip(): x.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
    return r


class Documento:
    def __init__(s, ruta=None):
        s.d = docx.Document(ruta) if ruta else nuevo()
        s.cuerpo = s.d.element.body; s.parte = s.d.part
        s.origenes, s.firmas, s.lineas = {}, {}, []; s.notas = set()
        for i, e in enumerate(s.cuerpo):
            if e.tag == qn('w:sectPr'): continue
            l = s._parrafo(e) if e.tag == qn('w:p') else None
            if l is None:
                tipo = 'tabla' if e.tag == qn('w:tbl') else 'bloque'
                if tipo == 'bloque' and e.tag != qn('w:p') and not texto_de(e) and e.tag in ANTES | DESPUES: tipo = 'invisible'
                l = Linea('', [('￼', '', Obj(tipo, [e], texto_de(e).strip()), None)])
            l.origen = i; s.origenes[i] = e; s.firmas[i] = l.firma(); s.lineas.append(l)
        s.estilos = Estilos(s)

    # ----- leer -----
    def _parrafo(s, p):
        segs, campo = [], []; nivel = 0
        def objeto(elems, rpr, enl=None, solo=None):
            o = s._objeto(elems, solo); segs.append(('￼', rpr, o, enl))
        def corrida(r, enl):
            nonlocal nivel, campo
            rpr = xml(r.find(qn('w:rPr')))
            fc = [val(f, 'w:fldCharType') for f in r.iter(qn('w:fldChar'))]
            if nivel or fc:
                campo.append(r); nivel += fc.count('begin') - fc.count('end')
                if nivel < 0: return False
                if nivel == 0: objeto(campo, rpr, enl); campo = []
                return True
            for h in r:
                if h.tag in IGNORA: continue
                if h.tag in TEXTO and not (h.tag == qn('w:br') and h.get(qn('w:type'), 'textWrapping') != 'textWrapping'):
                    t = {qn('w:t'): h.text or '', qn('w:tab'): '\t', qn('w:noBreakHyphen'): '‑', qn('w:softHyphen'): '­'}.get(h.tag, ' ')
                    segs.append((re.sub('[\r\n]', ' ', t), rpr, None, enl))
                else:
                    c = copy.deepcopy(r)
                    for j, x in reversed(list(enumerate(r))):
                        if x is not h and x.tag != qn('w:rPr'): c.remove(c[j])
                    objeto([c], rpr, enl, h)
            return True
        for e in p:
            if e.tag in (qn('w:pPr'), qn('w:proofErr')) or e.tag in ANTES or e.tag in DESPUES: continue
            if e.tag == qn('w:r'):
                if not corrida(e, None): return None
            elif nivel: campo.append(e)
            elif e.tag == qn('w:hyperlink') and all(h.tag in (qn('w:r'), qn('w:proofErr')) for h in e):
                env = copy.deepcopy(e)
                for h in list(env): env.remove(h)
                rid = e.get(qn('r:id')); url = ''
                if rid and rid in s.parte.rels and s.parte.rels[rid].is_external: url = s.parte.rels[rid].target_ref
                enl = Enlace(env, url)
                for h in e:
                    if h.tag == qn('w:r') and not corrida(h, enl): return None
                if nivel: return None
            elif isinstance(e.tag, str): objeto([e], '')
        if nivel or campo: return None
        return Linea(xml(p.find(qn('w:pPr'))), segs)

    def _objeto(s, elems, solo=None):
        raiz = solo if solo is not None else elems[0]
        elems = [copy.deepcopy(e) if e.getparent() is not None else e for e in elems]
        if raiz.tag == qn('w:drawing'):
            b = raiz.find('.//a:blip', NS); x = raiz.find('.//wp:extent', NS)
            rid = b.get(qn('r:embed')) if b is not None else None
            if rid and rid in s.parte.rels and x is not None and len(raiz.findall('.//a:blip', NS)) == 1:
                return Obj('imagen', elems, 'Imagen', s.parte.related_parts[rid].blob, (int(x.get('cx')) / 9525, int(x.get('cy')) / 9525))
            return Obj('ficha', elems, 'Gráfica o dibujo')
        if raiz.tag == qn('w:br'): return Obj('ficha', elems, 'Salto de ' + ('columna' if val(raiz, 'w:type') == 'column' else 'página'))
        if raiz.tag == qn('w:commentReference'): return Obj('comentario', elems, 'comentario', val(raiz, 'w:id'))
        n = etree.QName(raiz).localname
        t = {'footnoteReference': 'nota al pie', 'endnoteReference': 'nota al final', 'commentReference': 'comentario', 'AlternateContent': 'Cuadro de texto',
             'oMath': 'Ecuación', 'oMathPara': 'Ecuación', 'pict': 'Dibujo', 'object': 'Objeto', 'sym': 'símbolo', 'del': 'texto eliminado'}.get(n)
        if not t:
            t = ''
            tras = not any(True for e in elems for _ in e.iter(qn('w:fldChar')))
            for e in elems:
                for x in e.iter(qn('w:fldChar'), qn('w:t')):
                    if x.tag == qn('w:t'): t += x.text or '' if tras else ''
                    else: tras = val(x, 'w:fldCharType') == 'separate' or tras and val(x, 'w:fldCharType') != 'begin'
        return Obj('ficha', elems, t.strip() or '…')

    # ----- escribir -----
    def escribir(s, lineas, destino):
        """Arma el cuerpo con `lineas` (en el mismo formato que s.lineas) y guarda."""
        usados, nuevos, sect = set(), [], {}
        for j, l in enumerate(lineas):           # un salto de sección solo queda en la última parte de un párrafo dividido
            if 'sectPr' in l.ppr and l.origen is not None: sect[l.origen] = j
        for j, l in enumerate(lineas):
            orig = s.origenes.get(l.origen) if l.origen not in usados else None
            if orig is not None and l.firma() == s.firmas[l.origen]:
                usados.add(l.origen); nuevos.append(orig); continue
            trozos, act = [], []
            for x in l.segs:
                if x[2] is not None and x[2].tipo in ('tabla', 'bloque', 'invisible'):
                    if any(y[0].strip() or y[2] for y in act): trozos.append(act)
                    trozos.append(x[2]); act = []
                else: act.append(x)
            if act or not trozos: trozos.append(act)
            for t in trozos:
                if isinstance(t, Obj):
                    e = t.elems[0]
                    nuevos.append(copy.deepcopy(e) if any(e is n for n in nuevos) else e); continue
                if orig is not None and orig.tag == qn('w:p'): usados.add(l.origen); base = orig
                else: base = None
                ppr = l.ppr
                if 'sectPr' in ppr and sect.get(l.origen, j) != j: ppr = cambiar(ppr, 'p', 'sectPr')
                nuevos.append(s._armar(ppr, t, base)); orig = None
        fin = s.cuerpo.find(qn('w:sectPr'))
        for e in list(s.cuerpo):
            if e is not fin: s.cuerpo.remove(e)
        # Word exige un párrafo después de una tabla al final
        if not nuevos or nuevos[-1].tag == qn('w:tbl'): nuevos.append(s._armar('', [], None))
        for i, e in enumerate(nuevos): s.cuerpo.insert(i, e)
        quitados = []
        if s.notas:                              # los comentarios nuevos que se borraron no van en el archivo
            usan = {val(r, 'w:id') for r in s.cuerpo.iter(qn('w:commentReference'))}; raiz = s.d.part._comments_part.element
            for c in list(raiz):
                if c.get(qn('w:id')) in s.notas - usan: quitados.append(c); raiz.remove(c)
        try: s.d.save(destino)
        finally:
            for c in quitados: raiz.append(c)

    def _armar(s, ppr, segs, base):
        p = parse_xml('<w:p xmlns:w="%s"/>' % W)
        if base is not None:
            for k, v in base.attrib.items(): p.set(k, v)
        if ppr: p.append(elem(ppr, 'p'))
        if base is not None: p.extend(copy.deepcopy(e) for e in base if e.tag in ANTES)
        enl = caja = None
        for t, f, o, e in Linea(ppr, segs).firma()[1]:
            if e is None: caja = p
            elif e is not enl: caja = copy.deepcopy(e.elem); p.append(caja)
            enl = e
            if o is not None: caja.extend(copy.deepcopy(x) for x in o.elems)
            else: caja.append(run(f, t))
        if base is not None: p.extend(copy.deepcopy(e) for e in base if e.tag in DESPUES)
        return p

    # ----- crear contenido -----
    def imagen(s, ruta, ancho_max=600):
        r = docx.text.run.Run(run('', ''), s.d.paragraphs[0] if s.d.paragraphs else s.d._body)
        from PIL import Image
        with Image.open(ruta) as i: w, h, ppp = *i.size, i.info.get('dpi')
        f = r.add_picture(ruta, *(() if ppp and ppp[0] > 1 else (Emu(w * 9525), Emu(h * 9525)))); lim = Emu(int(ancho_max * 9525))      # sin resolución: un punto de la foto, un pixel
        if f.width > lim: f.height = Emu(int(f.height * lim / f.width)); f.width = lim
        return s._objeto([r._r], r._r.find(qn('w:drawing')))

    def tabla(s, filas, cols):
        t = s.d.add_table(filas, cols); e = t._tbl; e.getparent().remove(e)
        pr = e.tblPr
        for x in pr.findall(qn('w:tblStyle')): pr.remove(x)
        b = '<w:tblBorders xmlns:w="%s">' % W + ''.join('<w:%s w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>' % l
            for l in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV')) + '</w:tblBorders>'
        i = next((i for i, x in enumerate(pr) if etree.QName(x).localname in ('shd', 'tblLayout', 'tblCellMar', 'tblLook')), len(pr))
        pr.insert(i, parse_xml(b))
        return Obj('tabla', [e])

    def salto(s): return s._objeto([parse_xml('<w:r xmlns:w="%s"><w:br w:type="page"/></w:r>' % W)], parse_xml('<w:br xmlns:w="%s" w:type="page"/>' % W))

    def medidas(s):
        """Tamaño y márgenes de la hoja en pixeles."""
        r = {'w': 816, 'h': 1056, 'left': 96, 'right': 96, 'top': 96, 'bottom': 96}; x = s.cuerpo.find(qn('w:sectPr'))
        if x is None: return r
        t, m = x.find(qn('w:pgSz')), x.find(qn('w:pgMar'))
        for e, ks in ((t, 'wh'), (m, ('left', 'right', 'top', 'bottom'))):
            for k in ks:
                try: r[k] = abs(float(val(e, 'w:' + k))) / 15
                except (TypeError, ValueError): pass
        return r if r['w'] - r['left'] - r['right'] > 100 else {**r, 'w': r['left'] + r['right'] + 100}

    def columnas(s):
        """Cuántas columnas tiene la sección del cuerpo."""
        try: return max(int(val(s.cuerpo.find(qn('w:sectPr') + '/' + qn('w:cols')), 'w:num', '1') or 1), 1)
        except ValueError: return 1

    def poner_columnas(s, n):
        """Columnas iguales para la sección del cuerpo (en pantalla el texto sigue en una; al imprimir y en Word sí se ven)."""
        x = s.cuerpo.find(qn('w:sectPr'))
        if x is None: x = etree.SubElement(s.cuerpo, qn('w:sectPr'))
        for c in x.findall(qn('w:cols')): x.remove(c)
        c = etree.Element(qn('w:cols')); c.set(qn('w:space'), '708'); c.set(qn('w:num'), str(n))
        despues = ('formProt', 'vAlign', 'noEndnote', 'titlePg', 'textDirection', 'bidi', 'rtlGutter', 'docGrid', 'printerSettings', 'sectPrChange')
        i = next((i for i, h in enumerate(x) if etree.QName(h).localname in despues), len(x)); x.insert(i, c)

    def poner_hoja(s, w=None, h=None, margenes=None):
        """Tamaño y márgenes (pixeles) de todas las secciones."""
        for x in s.d.sections:
            if w and h: x.page_width, x.page_height = Emu(int(w * 9525)), Emu(int(h * 9525)); x.orientation = 1 if w > h else 0
            for k, v in (margenes or {}).items(): setattr(x, k + '_margin', Emu(int(v * 9525)))

    def pintar_pagina(s, c):
        """Color de fondo de todas las páginas, o None."""
        e = s.d.element
        for x in e.findall(qn('w:background')): e.remove(x)
        a = s.d.settings.element; t = qn('w:displayBackgroundShape')
        for x in a.findall(t): a.remove(x)
        if not c: return
        b = etree.Element(qn('w:background')); b.set(qn('w:color'), c); e.insert(0, b)
        i = next((i for i, x in enumerate(a) if etree.QName(x).localname not in ('writeProtection', 'view', 'zoom', 'removePersonalInformation', 'removeDateAndTime', 'doNotDisplayPageBoundaries')), len(a)); a.insert(i, etree.Element(t))

    def color_pagina(s):
        """Color de fondo de la página, o None."""
        c = val(s.d.element.find(qn('w:background')), 'w:color'); return c if c and c != 'auto' else None

    def letras(s):
        """Letras incrustadas en el documento, ya sin ofuscar. Word ofusca los primeros 32 bytes con la clave al revés."""
        try: t = s.parte.part_related_by(RT.FONT_TABLE)
        except KeyError: return []
        r = []
        for e in etree.fromstring(t.blob).iter(qn('w:embedRegular'), qn('w:embedBold'), qn('w:embedItalic'), qn('w:embedBoldItalic')):
            rid, k = e.get(qn('r:id')), bytes.fromhex(re.sub('[^0-9A-Fa-f]', '', e.get(qn('w:fontKey'), '')))[::-1]
            if rid not in t.rels or len(k) != 16: continue
            d = bytearray(t.rels[rid].target_part.blob)
            for i in range(min(32, len(d))): d[i] ^= k[i % 16]
            r.append(bytes(d))
        return r

    def idioma(s):
        for e in s.parte.styles.element.iter(qn('w:lang')):
            if val(e): return val(e).replace('-', '_')

    # ----- comentarios -----
    def comentar(s, t):
        c = s.d.comments.add_comment(t, author='Oficina', initials='O'); i = str(c.comment_id); s.notas.add(i); r = parse_xml('<w:r xmlns:w="%s"><w:commentReference w:id="%s"/></w:r>' % (W, i)); return s._objeto([r], r[0])
    def _nota(s, o):
        try: return s.d.comments.get(int(o.datos))
        except (KeyError, TypeError, ValueError): return None
    def nota(s, o): c = s._nota(o); return c.text if c is not None else ''
    def editar_nota(s, o, t):
        c = s._nota(o)
        if c is None: return
        for p in c.paragraphs[1:]: p._p.getparent().remove(p._p)
        p = c.paragraphs[0] if c.paragraphs else c.add_paragraph()
        for h in list(p._p):
            if h.tag != qn('w:pPr'): p._p.remove(h)
        for i, l in enumerate(t.split('\n')): (p if i == 0 else c.add_paragraph()).add_run(l)

    def enlace(s, url):
        rid = s.parte.relate_to(url, RT.HYPERLINK, is_external=True)
        return Enlace(parse_xml('<w:hyperlink xmlns:w="%s" xmlns:r="%s" r:id="%s"/>' % (W, NS['r'], rid)), url)

    def estilo(s, nombre):
        """Id del estilo incorporado (p. ej. 'heading 1'); lo crea si el documento no lo trae."""
        for e in s.parte.styles.element.findall(qn('w:style')):
            if val(e.find(qn('w:name')), d='').lower() == nombre.lower(): return e.get(qn('w:styleId'))
        o = next(e for e in nuevo().part.styles.element.findall(qn('w:style')) if val(e.find(qn('w:name'))).lower() == nombre.lower())
        o = copy.deepcopy(o); base = o.find(qn('w:basedOn'))
        for n in ('link', 'next'):
            for x in o.findall(qn('w:' + n)): o.remove(x)
        ids = {e.get(qn('w:styleId')) for e in s.parte.styles.element.findall(qn('w:style'))}
        if o.get(qn('w:styleId')) in ids: o.set(qn('w:styleId'), o.get(qn('w:styleId')) + 'Oficina')
        if base is not None:
            if s.estilos.normal: base.set(qn('w:val'), s.estilos.normal)
            else: o.remove(base)
        s.parte.styles.element.append(o); s.estilos.leer()
        return o.get(qn('w:styleId'))

    def _numeracion(s):
        try: return s.parte.part_related_by(RT.NUMBERING).element
        except KeyError:
            p = XmlPart(PackURI('/word/numbering.xml'), 'application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml',
                        parse_xml('<w:numbering xmlns:w="%s"/>' % W), s.parte.package)
            s.parte.relate_to(p, RT.NUMBERING); return p.element

    def con_raya(s, ppr, color='auto'):
        """El párrafo con una línea abajo: así hace Word las líneas horizontales."""
        e = elem(cambiar(ppr, 'p', 'pBdr', {}), 'p'); b = e.find(qn('w:pBdr')); x = etree.SubElement(b, qn('w:bottom'))
        for k, v in (('val', 'single'), ('sz', '6'), ('space', '1'), ('color', color)): x.set(qn('w:' + k), v)
        return xml(e)

    def igualar_estilo(s, ppr, e):
        """Pone en el estilo del párrafo el formato de letra efectivo `e` y la forma del párrafo."""
        x = s.estilos.e.get(val(elem(ppr, 'p').find(qn('w:pStyle')), d=s.estilos.normal))
        if x is None: return
        def poner(clase, nuevo):
            v = x.find(qn('w:%sPr' % clase))
            if v is not None: i = list(x).index(v); x.remove(v)
            else: i = next((i for i, h in enumerate(x) if etree.QName(h).localname in (('rPr',) if clase == 'p' else ()) + ('tblPr', 'trPr', 'tcPr', 'tblStylePr')), len(x))
            if nuevo: x.insert(i, elem(nuevo, clase))
        r = xml(x.find(qn('w:rPr')))
        for n in ('b', 'i', 'strike'): r = cambiar(r, 'r', n, {'val': '1' if e.get(n) else '0'})
        r = cambiar(r, 'r', 'u', {'val': 'single' if e.get('u') else 'none'}); r = cambiar(r, 'r', 'color', {'val': e.get('color') or 'auto'})
        if e.get('sz'): r = cambiar(r, 'r', 'sz', {'val': int(e['sz'] * 2)})
        if e.get('fuente'): r = cambiar(r, 'r', 'rFonts', {k: e['fuente'] for k in ('ascii', 'hAnsi', 'cs')})
        p = xml(x.find(qn('w:pPr')))
        if e.get('jc'): p = cambiar(p, 'p', 'jc', {'val': e['jc']})
        if any(k in e for k in ('before', 'after', 'line')): p = ajustar(p, 'p', 'spacing', **{k: str(int(e[k])) for k in ('before', 'after', 'line') if k in e})
        poner('p', p); poner('r', r); s.estilos.leer()

    def tipo_de(s, num):
        """Tipo de una lista, como lo pide nueva_lista: 'bullet:–', 'decimal:upperRoman'..."""
        l = s.estilos.nivel(num, 0); f, t = val(l.find(qn('w:numFmt')), d='decimal'), val(l.find(qn('w:lvlText')), d='')
        return next((k for k, v in CASILLA.items() if v == t), 'bullet:' + t) if f == 'bullet' else 'decimal:%s:%s' % (f, t[-1:] if t[-1:] in '.)' else '')

    def nueva_lista(s, tipo):
        """Crea una lista y devuelve su numId: 'bullet', 'decimal', 'casilla', 'hecha', o con forma: 'bullet:–', 'decimal:upperRoman:)'."""
        n = s._numeracion(); nombre = 'Oficina ' + tipo; tipo, _, forma = tipo.partition(':'); nf, _, cierre = forma.partition(':')
        ab = next((a for a in n.findall(qn('w:abstractNum')) if val(a.find(qn('w:name'))) == nombre), None)
        if ab is None:
            ids = [int(a.get(qn('w:abstractNumId'))) for a in n.findall(qn('w:abstractNum'))]
            fmt = lambda i: ('bullet', forma if forma and i == 0 else '•◦▪'[i % 3]) if tipo == 'bullet' else ('bullet', CASILLA[tipo]) if tipo in CASILLA else (nf if nf and i == 0 else ('decimal', 'lowerLetter', 'lowerRoman')[i % 3], '%%%d%s' % (i + 1, (cierre or '.') if i == 0 else '.'))
            ab = parse_xml('<w:abstractNum xmlns:w="%s" w:abstractNumId="%d"><w:multiLevelType w:val="hybridMultilevel"/><w:name w:val="%s"/>' % (W, max(ids, default=-1) + 1, esc(nombre)) +
                ''.join('<w:lvl w:ilvl="%d"><w:start w:val="1"/><w:numFmt w:val="%s"/><w:lvlText w:val="%s"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="%d" w:hanging="360"/></w:pPr></w:lvl>'
                        % (i, *map(esc, fmt(i)), 720 * (i + 1)) for i in range(9)) + '</w:abstractNum>')
            n.insert(len(ids), ab)
        a = ab.get(qn('w:abstractNumId')); nums = n.findall(qn('w:num'))
        if tipo != 'decimal':
            for x in nums:
                if val(x.find(qn('w:abstractNumId'))) == a: return int(x.get(qn('w:numId')))
        i = max([int(x.get(qn('w:numId'))) for x in nums], default=0) + 1
        x = parse_xml('<w:num xmlns:w="%s" w:numId="%d"><w:abstractNumId w:val="%s"/>' % (W, i, a) +
                      ('<w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride>' if tipo == 'decimal' else '') + '</w:num>')
        if nums: nums[-1].addnext(x)
        else: n.insert(len(n.findall(qn('w:abstractNum'))), x)
        s.estilos.leer(); return i


class Estilos:
    """Resuelve formato efectivo para mostrarlo en pantalla."""
    def __init__(s, doc): s.doc = doc; s.leer()

    def leer(s):
        e = s.doc.parte.styles.element; s.e, s.normal = {}, None
        for x in e.findall(qn('w:style')):
            s.e[x.get(qn('w:styleId'))] = x
            if x.get(qn('w:type')) == 'paragraph' and x.get(qn('w:default')) in ('1', 'true'): s.normal = x.get(qn('w:styleId'))
        s.base = {}
        d = e.find(qn('w:docDefaults'))
        if d is not None:
            for p in d.iter(qn('w:pPr')): s._p(p, s.base)
            for r in d.iter(qn('w:rPr')): s._r(r, s.base)
        s.abs, s.num = {}, {}
        try: n = s.doc.parte.part_related_by(RT.NUMBERING).element
        except KeyError: return
        for a in n.findall(qn('w:abstractNum')):
            s.abs[a.get(qn('w:abstractNumId'))] = {int(l.get(qn('w:ilvl'))): l for l in a.findall(qn('w:lvl'))}
        for x in n.findall(qn('w:num')):
            ini = {int(o.get(qn('w:ilvl'))): int(val(o.find(qn('w:startOverride')), d='1')) for o in x.findall(qn('w:lvlOverride')) if o.find(qn('w:startOverride')) is not None}
            s.num[x.get(qn('w:numId'))] = (val(x.find(qn('w:abstractNumId'))), ini)

    def _tema(s, f):
        if not hasattr(s, 'fuentes'):
            s.fuentes = {}
            try:
                t = etree.fromstring(s.doc.parte.part_related_by(RT.THEME).blob)
                for k in ('major', 'minor'): s.fuentes[k] = t.find('.//a:%sFont/a:latin' % k, NS).get('typeface')
            except (KeyError, AttributeError): pass
        return s.fuentes.get(f[:5])

    def _r(s, r, d):
        for h in r:
            n = etree.QName(h).localname; v = val(h)
            if n in ('b', 'i', 'strike', 'caps', 'smallCaps', 'vanish'): d[n] = v not in ('0', 'false', 'off')
            elif n == 'u': d['u'] = v != 'none'
            elif n == 'sz' and v: d['sz'] = float(v) / 2
            elif n == 'color': d['color'] = None if v in (None, 'auto') else v
            elif n == 'highlight': d['hl'] = None if v == 'none' else v
            elif n == 'shd': f = val(h, 'w:fill'); d['fondo'] = None if f in (None, 'auto') else f
            elif n == 'vertAlign': d['vert'] = v
            elif n == 'rFonts':
                f = h.get(qn('w:ascii')) if h.get(qn('w:asciiTheme')) is None else s._tema(h.get(qn('w:asciiTheme')))
                if f: d['fuente'] = f

    def _p(s, p, d):
        for h in p:
            n = etree.QName(h).localname
            if n == 'jc': d['jc'] = val(h)
            elif n == 'spacing':
                for a in ('before', 'after', 'line', 'lineRule'):
                    v = h.get(qn('w:' + a))
                    if v: d[a] = v if a == 'lineRule' else float(v)
            elif n == 'ind':
                for a, k in (('left', 'izq'), ('start', 'izq'), ('right', 'der'), ('end', 'der'), ('firstLine', 'pri'), ('hanging', 'pri')):
                    v = h.get(qn('w:' + a))
                    if v: d[k] = float(v) * (-1 if a == 'hanging' else 1)
            elif n == 'pBdr': b = h.find(qn('w:bottom')); d['raya'] = (val(b, 'w:color') or 'auto') if b is not None and val(b) not in (None, 'none', 'nil') else None
            elif n == 'shd': f = val(h, 'w:fill'); d['sombra'] = None if f in (None, 'auto') else f
            elif n == 'numPr':
                i, l = h.find(qn('w:numId')), h.find(qn('w:ilvl'))
                if i is not None: d['num'] = val(i)
                if l is not None: d['nivel'] = int(val(l, d='0'))

    def cadena(s, i):
        c = []
        while i in s.e and s.e[i] not in c: c.append(s.e[i]); i = val(s.e[i].find(qn('w:basedOn')))
        return c[::-1]

    def nombre(s, ppr):
        i = val(elem(ppr, 'p').find(qn('w:pStyle')), d=s.normal)
        return val(s.e[i].find(qn('w:name')), d='').lower() if i in s.e else 'normal'

    def parrafo(s, ppr):
        d = dict(s.base); p = elem(ppr, 'p')
        def lista(x):         # la sangría de la lista queda debajo de la del propio párrafo o estilo
            t = {}; s._p(x, t)
            l = s.nivel(t.get('num', d.get('num')), t.get('nivel', d.get('nivel', 0))) if 'num' in t or 'nivel' in t else None
            if l is not None and l.find(qn('w:pPr')) is not None: s._p(l.find(qn('w:pPr')), d)
        for e in s.cadena(val(p.find(qn('w:pStyle')), d=s.normal)):
            for x in e.findall(qn('w:pPr')): lista(x); s._p(x, d)
            for x in e.findall(qn('w:rPr')): s._r(x, d)
        lista(p); s._p(p, d)
        return d

    def corrida(s, rpr):
        d = {}; r = elem(rpr, 'r')
        for e in s.cadena(val(r.find(qn('w:rStyle')))):
            for x in e.findall(qn('w:rPr')): s._r(x, d)
        s._r(r, d); return d

    def nivel(s, num, nivel):
        if num in (None, '0') or num not in s.num: return None
        return s.abs.get(s.num[num][0], {}).get(nivel)

    def marcas(s, parrafos):
        """[dict de parrafo()] -> viñeta o número de cada uno ('' si no es lista)."""
        cuenta, r, vistos = {}, [], set()
        for d in parrafos:
            num, niv = d.get('num'), d.get('nivel', 0); l = s.nivel(num, niv)
            if l is None: r.append(''); continue
            ab, ini = s.num[num]; c = cuenta.setdefault(ab, {})
            if num not in vistos:
                vistos.add(num)
                for k, v in ini.items(): c[k] = v - 1
            def inicio(k): x = s.abs[ab].get(k); return int(val(x.find(qn('w:start')), d='1')) if x is not None else 1
            c[niv] = c.get(niv, inicio(niv) - 1) + 1
            for k in [k for k in c if k > niv]: del c[k]
            f = val(l.find(qn('w:numFmt')), d='decimal'); t = val(l.find(qn('w:lvlText')), d='')
            if f == 'bullet':
                r.append({'': '•', 'o': '◦', '': '▪', '': '➢', '': '✓', '': '❖'}.get(t, '•' if t and '' <= t[0] <= '' else t)); continue
            def uno(m):
                k = int(m[1]) - 1; x = s.abs[ab].get(k)
                return contar(c.get(k, inicio(k)), val(x.find(qn('w:numFmt')), d='decimal') if x is not None else 'decimal')
            r.append('' if f == 'none' else re.sub(r'%(\d)', uno, t))
        return r


def contar(n, f):
    if f in ('lowerLetter', 'upperLetter') and n > 0:
        t = chr(97 + (n - 1) % 26) * ((n - 1) // 26 + 1); return t if f[0] == 'l' else t.upper()
    if f in ('lowerRoman', 'upperRoman') and 0 < n < 4000:
        t = ''
        for v, x in zip((1000, 900, 500, 400, 100, 90, 50, 40, 10, 9, 5, 4, 1), 'm cm d cd c xc l xl x ix v iv i'.split()):
            t += x * (n // v); n %= v
        return t if f[0] == 'l' else t.upper()
    return '%02d' % n if f == 'decimalZero' else str(n)


def nuevo():
    """Documento en blanco: carta, márgenes de 2.5 cm, títulos sobrios."""
    d = docx.Document(); s = d.sections[0]
    s.page_width, s.page_height = Emu(7772400), Emu(10058400)
    s.left_margin = s.right_margin = s.top_margin = s.bottom_margin = Emu(914400)
    def est(n, tam, negrita, antes, desp, fuente='Arial'):
        e = d.styles[n]; r = e.element.get_or_add_rPr()
        for h in list(r): r.remove(h)
        e.font.name = fuente; r.rFonts.set(qn('w:hAnsi'), fuente); r.rFonts.set(qn('w:cs'), fuente)
        e.font.size = Pt(tam); e.font.bold = negrita or None
        p = e.element.get_or_add_pPr()
        for h in p.findall(qn('w:pBdr')): p.remove(h)
        e.paragraph_format.space_before, e.paragraph_format.space_after = Pt(antes), Pt(desp)
        e.paragraph_format.line_spacing = 1.15
    est('Normal', 11, False, 0, 8); est('Title', 26, True, 0, 12); est('Subtitle', 14, False, 0, 12)
    for i, t in enumerate((20, 16, 13, 12, 11, 11), 1): est('Heading %d' % i, t, True, 16 if i == 1 else 12, 6)
    est('Quote', 11, False, 6, 10); d.styles['Quote'].font.italic = True; d.styles['Quote'].paragraph_format.left_indent = d.styles['Quote'].paragraph_format.right_indent = Emu(457200)
    d.styles['Normal'].element.get_or_add_rPr().append(parse_xml('<w:lang xmlns:w="%s" w:val="es-MX"/>' % W))
    d.core_properties.author = ''; d.core_properties.title = ''; d.core_properties.comments = ''
    d.add_paragraph()
    return d


# ----- celdas de tabla -----
def celda_editable(tc):
    return all(h.tag in (qn('w:tcPr'), qn('w:p')) for h in tc) and not any(
        x.tag not in TEXTO | IGNORA and x.getparent().tag == qn('w:r') for x in tc.iter() if isinstance(x.tag, str)) and not any(
        h.tag not in (qn('w:pPr'), qn('w:r'), qn('w:proofErr')) and h.tag not in ANTES | DESPUES for p in tc.findall(qn('w:p')) for h in p)


def _txt(p):
    return ''.join({qn('w:t'): x.text or '', qn('w:tab'): '\t'}.get(x.tag, ' ') for r in p.findall(qn('w:r')) for x in r if x.tag in TEXTO)


def celda_texto(tc): return '\n'.join(_txt(p) for p in tc.findall(qn('w:p')))


def celda_poner(tc, texto):
    """Cambia el texto tocando solo los párrafos distintos."""
    ps = tc.findall(qn('w:p')); viejo = [_txt(p) for p in ps]; nuevo_ = texto.split('\n')
    a = 0
    while a < min(len(viejo), len(nuevo_)) and viejo[a] == nuevo_[a]: a += 1
    b = 0
    while b < min(len(viejo), len(nuevo_)) - a and viejo[-1 - b] == nuevo_[-1 - b]: b += 1
    medio = ps[a:len(ps) - b]; ref = (medio or ps)[0 if medio else max(a - 1, 0)]
    sig = ps[len(ps) - b] if b else None
    for i, t in enumerate(nuevo_[a:len(nuevo_) - b]):
        if i < len(medio): p = medio[i]
        else:
            p = copy.deepcopy(ref)
            for k in list(p.attrib): del p.attrib[k]
            sig.addprevious(p) if sig is not None else tc.append(p)
        r = p.find(qn('w:r')); rpr = xml(r.find(qn('w:rPr'))) if r is not None else ''
        for x in list(p):
            if x.tag != qn('w:pPr') and not (i < len(medio) and x.tag in ANTES | DESPUES): p.remove(x)
        if t: p.append(run(rpr, t))
    for p in medio[max(len(nuevo_) - b - a, 0):]: tc.remove(p)


def celda_formato(tc, nombre, quitar):
    for r in tc.iter(qn('w:r')):
        x = cambiar(xml(r.find(qn('w:rPr'))), 'r', nombre, None if quitar else {})
        v = r.find(qn('w:rPr'))
        if v is not None: r.remove(v)
        if x: r.insert(0, elem(x, 'r'))
