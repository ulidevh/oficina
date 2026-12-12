"""Tabla de contenido: leerla de Word, armarla con los títulos y mostrarla como una lista que lleva a cada título."""
import re
from comun import *
from documento import W, parse_xml, qn, run, texto_de, val

GALERIA = 'Table of Contents'
CAMPO = ' TOC \\o "1-3" \\h \\z \\u '


def es_indice(e):
    """Si un bloque del documento es una tabla de contenido."""
    return e.tag == qn('w:sdt') and (any(val(g) == GALERIA for g in e.iter(qn('w:docPartGallery'))) or any((t.text or '').split()[:1] == ['TOC'] for t in e.iter(qn('w:instrText'))))


def entradas(e):
    """[(nivel, texto, página)] de una tabla de contenido; nivel 0 es su título."""
    r = []
    for p in e.iter(qn('w:p')):
        partes = [x.strip() for x in texto_de(p).split('\t') if x.strip()]
        if not partes: continue
        pagina = partes.pop() if len(partes) > 1 and partes[-1].isdigit() else ''
        m = re.search(r'(TOC|TDC|toc|tdc)\D*(\d)$', val(p.find(qn('w:pPr') + '/' + qn('w:pStyle')), d='') or '')
        i = p.find(qn('w:pPr') + '/' + qn('w:ind')); sangria = float(val(i, 'w:left') or val(i, 'w:start') or 0) if i is not None else 0      # sin estilo, el nivel va en la sangría
        r.append((int(m[2]) if m else (1 + round(sangria / 440) if pagina else 0), ' '.join(partes), pagina))
    return r


def armar(doc, titulos):
    """Bloque de Word con la tabla de contenido (campo TOC de los títulos 1 a 3), ya llena con [(nivel, texto, página)]."""
    g = doc.medidas(); a = int((g['w'] - g['left'] - g['right']) * 15); E = doc.estilos.e
    def parrafo(ppr): return parse_xml('<w:p xmlns:w="%s">%s</w:p>' % (W, ppr))
    def campo(k): return parse_xml('<w:r xmlns:w="%s"><w:fldChar w:fldCharType="%s"/></w:r>' % (W, k))
    x = parse_xml('<w:sdt xmlns:w="%s"><w:sdtPr><w:docPartObj><w:docPartGallery w:val="%s"/><w:docPartUnique/></w:docPartObj></w:sdtPr><w:sdtContent/></w:sdt>' % (W, GALERIA)); c = x.find(qn('w:sdtContent'))
    t = parrafo('<w:pPr><w:pStyle w:val="TOCHeading"/></w:pPr>' if 'TOCHeading' in E else ''); t.append(run('' if 'TOCHeading' in E else '<w:rPr xmlns:w="%s"><w:b/><w:sz w:val="28"/></w:rPr>' % W, 'Contenido')); c.append(t)
    filas = []
    for n, texto, pagina in titulos or [(1, 'No hay títulos para la tabla de contenido.', '')]:
        estilo = '<w:pStyle w:val="TOC%d"/>' % n if 'TOC%d' % n in E else ''
        p = parrafo('<w:pPr>%s<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="%d"/></w:tabs>%s</w:pPr>' % (estilo, a, '' if estilo else '<w:ind w:left="%d"/>' % ((n - 1) * 440)))
        p.append(run('', '%s\t%s' % (texto, pagina) if pagina != '' else texto)); filas.append(p)
    i = filas[0].find(qn('w:pPr')); i.addnext(campo('begin')); i.getnext().addnext(parse_xml('<w:r xmlns:w="%s"><w:instrText xml:space="preserve">%s</w:instrText></w:r>' % (W, CAMPO)))
    i.getnext().getnext().addnext(campo('separate')); filas[-1].append(campo('end'))
    for p in filas: c.append(p)
    return x


class Indice(Gtk.Box):
    """La tabla de contenido dentro del texto: una fila por título con su página; un clic lleva al título."""
    def __init__(s, pag, o): super().__init__(orientation=Gtk.Orientation.VERTICAL, spacing=0); s.pag, s.o = pag, o; s.add_css_class('indice'); s.armar()

    def armar(s):
        while (h := s.get_first_child()): s.remove(h)
        z = s.pag.escala; s.set_size_request(int(s.pag.ancho_util() * z), -1)
        for n, t, pagina in entradas(s.o.elems[0]):
            if n == 0: s.append(Gtk.Label(label=t, xalign=0, css_classes=['indice-titulo'])); continue
            b = Gtk.Button(child=caja(Gtk.Label(label=t, xalign=0, hexpand=True, ellipsize=Pango.EllipsizeMode.END), Gtk.Label(label=pagina)), tooltip_text='Ir a «%s»' % t, margin_start=int((n - 1) * 18 * z))
            b.add_css_class('flat'); b.connect('clicked', lambda _, t=t: s.pag.ir_titulo(t)); s.append(b)
