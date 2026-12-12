"""Notas al pie: su texto, crear y cambiar notas, y la llamada que va en el texto. Las notas viven en word/footnotes.xml."""
from lxml import etree
from docx.opc.constants import CONTENT_TYPE as CT, RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from documento import W, parse_xml, qn, run, texto_de

VACIO = ('<w:footnotes xmlns:w="%s"><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>'
         '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote></w:footnotes>') % W


def _parte(doc, crear=False):
    try: return doc.parte.part_related_by(RT.FOOTNOTES)
    except KeyError:
        if not crear: return None
        p = Part(PackURI('/word/footnotes.xml'), CT.WML_FOOTNOTES, etree.tostring(parse_xml(VACIO), xml_declaration=True, encoding='UTF-8', standalone=True), doc.parte.package)
        doc.parte.relate_to(p, RT.FOOTNOTES); return p


def _guardar(p, x): p._blob = etree.tostring(x, xml_declaration=True, encoding='UTF-8', standalone=True)


def textos(doc):
    """{id: texto} de las notas al pie."""
    p = _parte(doc)
    return {} if p is None else {n.get(qn('w:id')): texto_de(n).strip() for n in etree.fromstring(p.blob).findall(qn('w:footnote')) if n.get(qn('w:type')) in (None, 'normal')}


def ident(o):
    """Id de la nota si el objeto es la llamada a una nota al pie; si no, None."""
    return next((r.get(qn('w:id')) for e in o.elems for r in e.iter(qn('w:footnoteReference'))), None)


def _marca(doc): return '<w:rStyle w:val="FootnoteReference"/>' if 'FootnoteReference' in doc.estilos.e else '<w:vertAlign w:val="superscript"/>'


def _nota(doc, i, texto):
    estilo = 'FootnoteText' in doc.estilos.e
    n = parse_xml('<w:footnote xmlns:w="%s" w:id="%s"><w:p>%s<w:r><w:rPr>%s</w:rPr><w:footnoteRef/></w:r></w:p></w:footnote>' % (W, i, '<w:pPr><w:pStyle w:val="FootnoteText"/></w:pPr>' if estilo else '', _marca(doc)))
    n[0].append(run('' if estilo else '<w:rPr xmlns:w="%s"><w:sz w:val="20"/></w:rPr>' % W, ' ' + texto)); return n


def nueva(doc, texto):
    """Agrega una nota al pie y devuelve el objeto de su llamada, para ponerlo en el texto."""
    p = _parte(doc, True); x = etree.fromstring(p.blob); i = str(max([int(n.get(qn('w:id'))) for n in x.findall(qn('w:footnote'))] + [0]) + 1)
    x.append(_nota(doc, i, texto)); _guardar(p, x)
    r = parse_xml('<w:r xmlns:w="%s"><w:rPr>%s</w:rPr><w:footnoteReference w:id="%s"/></w:r>' % (W, _marca(doc), i)); return doc._objeto([r], r[0])


def cambiar(doc, i, texto):
    """Pone otro texto a la nota `i`."""
    p = _parte(doc); x = etree.fromstring(p.blob)
    for n in x.findall(qn('w:footnote')):
        if n.get(qn('w:id')) == i: x.replace(n, _nota(doc, i, texto))
    _guardar(p, x)
