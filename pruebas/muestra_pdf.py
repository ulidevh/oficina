"""Documento y libro con todo lo que tiene que salir en el PDF."""
import io
import os
import sys
R = os.path.dirname(os.path.dirname(os.path.realpath(__file__)))
sys.path[:0] = [R, os.path.join(R, 'lib')]
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.text import WD_BREAK
from docx.oxml import parse_xml
from docx.oxml.ns import qn
from docx.shared import Emu, Pt
from PIL import Image
import documento as D
import encabezado
import indice
import notas

V = 'xmlns:w="%s" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w10="urn:schemas-microsoft-com:office:word"' % D.W
AGUA = ('<w:p %s><w:r><w:pict><v:shape id="m1" type="#_x0000_t136" style="position:absolute;margin-left:0;margin-top:0;width:412pt;height:165pt;rotation:315;z-index:-251658752;'
        'mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical:center;mso-position-vertical-relative:margin" fillcolor="silver" stroked="f">'
        '<v:fill opacity=".5"/><v:textpath style="font-family:&quot;Arial&quot;;font-size:1pt" string="BORRADOR"/></v:shape></w:pict></w:r></w:p>' % V)


def foto(w=200, h=100, color=(200, 80, 60), clase='PNG'):
    b = io.BytesIO()
    Image.new('RGB', (w, h), color).save(b, clase)
    b.seek(0)
    return b


def palabras(n, base='p'):
    """n palabras distintas: ninguna se puede perder ni repetir."""
    return ' '.join('%s%d' % (base, i) for i in range(n))


def documento():
    """Un Documento de la app con notas, columnas, tablas largas, secciones y marca de agua."""
    d = D.Documento()
    x = d.d
    encabezado.escribir(d, 'header', 'Informe\tcentro\tderecha')
    encabezado.escribir(d, 'footer', '\t\tPágina {página} de {páginas}')
    x.sections[0].header._element.append(parse_xml(AGUA))
    x.add_heading('Primer título', 1)
    p = x.add_paragraph('Un texto con nota')
    p._p.append(notas.nueva(d, 'Nota uno al pie').elems[0])
    p.add_run(' y sigue. ')
    r = p.add_run('Negrita')
    r.bold = True
    p._p.append(d.enlace('https://ejemplo.mx/a?b=1').elem)
    p._p[-1].append(D.run('', 'el sitio'))
    x.add_paragraph('uno', 'List Bullet')
    x.add_paragraph('dos', 'List Number')
    x.add_paragraph('tres', 'List Number')
    x.add_picture(foto(), width=Pt(150))
    x.add_paragraph(palabras(1500, 'largo'))
    x.add_heading('Segundo título', 1)
    t = x.add_table(1, 3, 'Light Grid Accent 1')
    for c, v in zip(t.rows[0].cells, 'ABC'):
        c.text = 'Col' + v
    t.rows[0]._tr.get_or_add_trPr().append(parse_xml('<w:tblHeader xmlns:w="%s"/>' % D.W))
    for i in range(60):
        for j, c in enumerate(t.add_row().cells):
            c.text = 'f%dc%d' % (i, j)
    x.add_paragraph()
    t = x.add_table(2, 2, 'Table Grid')
    t.cell(0, 0).text, t.cell(0, 1).text = palabras(1100, 'alta'), 'junto'
    t.cell(1, 0).merge(t.cell(1, 1)).text = 'unida'
    x.add_paragraph('Antes del salto').add_run().add_break(WD_BREAK.PAGE)
    x.add_paragraph('Tras el salto')
    s = x.add_section(WD_SECTION.NEW_PAGE)
    s.orientation, s.page_width, s.page_height = WD_ORIENT.LANDSCAPE, Emu(10058400), Emu(7772400)
    x.add_paragraph('Hoja acostada')
    s = x.add_section(WD_SECTION.NEW_PAGE)
    s.orientation, s.page_width, s.page_height = WD_ORIENT.PORTRAIT, Emu(7772400), Emu(10058400)
    d.poner_columnas(2)
    p = x.add_paragraph(palabras(700, 'col'))
    p._p.append(notas.nueva(d, 'Nota dos en columnas').elems[0])
    x.add_heading('Tercero', 2)
    b = io.BytesIO()
    d.d.save(b)
    b.seek(0)
    d = D.Documento(b)
    o = indice.armar(d, [(1, 'Primer título', 9), (1, 'Segundo título', 9), (2, 'Tercero', 9)])
    d.lineas.insert(0, D.Linea('', [('\ufffc', '', D.Obj('bloque', [o]), None)]))
    return d
