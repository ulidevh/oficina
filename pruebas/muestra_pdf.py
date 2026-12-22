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


def libro():
    """Un Libro de la app con áreas, títulos repetidos, combinadas, formato condicional, gráficas e imagen."""
    from openpyxl.chart import BarChart, Reference, ScatterChart, Series
    from openpyxl.drawing.image import Image as Foto
    from openpyxl.formatting.rule import CellIsRule, ColorScaleRule
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.worksheet.pagebreak import Break
    import datetime as dt
    import libro as L
    l = L.Libro()
    h = l.w.active
    h.title = 'Ventas'
    fino, letra = Side(style='thin', color='336699'), lambda **k: Font(name='Arial', sz=k.pop('sz', 11), **k)
    h.append(['Producto', 'Fecha', 'Cantidad', 'Precio', 'Total', 'Nota'])
    for c in h[1]:
        c.font, c.fill, c.alignment = letra(b=True, color='FFFFFF'), PatternFill('solid', fgColor='336699'), Alignment(horizontal='center')
    for i in range(2, 122):
        h.append(['Prod%d' % i, dt.datetime(2026, 1, 1) + dt.timedelta(i), i * 3, i * 1.5, '=C%d*D%d' % (i, i), 'nota%d' % i])
        h.cell(i, 2).number_format, h.cell(i, 4).number_format, h.cell(i, 5).number_format = 'dd/mm/yyyy', '$#,##0.00', '#,##0.00;[Red]-#,##0.00'
        for c in h[i]:
            c.font, c.border = letra(), Border(left=fino, top=fino, right=fino, bottom=fino)
    h.column_dimensions['A'].width = 18
    h.column_dimensions['B'].width = 12
    h.row_dimensions[5].hidden = True
    h.print_title_rows = '1:1'
    h.row_breaks.append(Break(id=30))
    h.oddHeader.center.text = '&A'
    h.oddFooter.left.text, h.oddFooter.right.text = '&BLibro&B normal', 'Página &P de &N'
    h.conditional_formatting.add('C2:C121', ColorScaleRule(start_type='min', start_color='FFFFFF', end_type='max', end_color='63BE7B'))
    h.conditional_formatting.add('D2:D121', CellIsRule(operator='greaterThan', formula=['150'], font=Font(color='C00000', b=True)))
    a = l.w.create_sheet('Ancha')
    a.page_setup.orientation, a.page_setup.paperSize = 'landscape', 9
    for f in range(1, 11):
        for c in range(1, 31):
            a.cell(f, c, 'a%dx%d' % (f, c)).font = letra()
    b = l.w.create_sheet('Variada')
    b['A1'], b['A1'].font = 'Título combinado', letra(b=True, sz=20)
    b.merge_cells('A1:F1')
    b['A1'].alignment = Alignment(horizontal='center', vertical='center')
    b['A3'], b['A3'].font = 'Este texto largo se sale de su celda hacia la derecha', letra()
    b['A4'], b['A4'].font, b['A4'].alignment = 'Texto que se acomoda en varios renglones dentro de la celda', letra(), Alignment(wrap_text=True)
    b['B4'], b['B4'].font, b['B4'].alignment = 'girado', letra(), Alignment(textRotation=45)
    b['C4'], b['C4'].font = 123456789012, letra()
    b['D4'], b['D4'].font, b['D4'].hyperlink = 'enlace', letra(u='single', color='0563C1'), 'https://ejemplo.mx/hoja'
    b['E4'], b['E4'].font, b['E4'].alignment = 'arriba', letra(), Alignment(vertical='top')
    b['F4'], b['F4'].font = True, letra()
    for i, (m, v, w) in enumerate((('ene', 5, 3), ('feb', 9, 4), ('mar', 7, 8))):
        for c, x in zip('ABC', (m, v, w)):
            b['%s%d' % (c, 7 + i)], b['%s%d' % (c, 7 + i)].font = x, letra()
    g = BarChart()
    g.title = 'Barras acostadas'
    g.type, g.grouping, g.overlap = 'bar', 'stacked', 100
    g.add_data(Reference(b, min_col=2, max_col=3, min_row=7, max_row=9))
    g.set_categories(Reference(b, min_col=1, min_row=7, max_row=9))
    b.add_chart(g, 'A12')
    import graficas
    g = graficas.crear(l, b, (7, 1, 9, 3), 'barras')
    g.width, g.height = 10, 6
    b.add_chart(g, 'A30')
    b.add_image(Foto(foto()), 'H2')
    z = l.w.create_sheet('Oculta')
    z['A1'] = 'NOSALE'
    z.sheet_state = 'hidden'
    l.w.create_sheet('Vacía')
    c = l.w.create_sheet('Ajustada')
    c.sheet_properties.pageSetUpPr.fitToPage = True
    c.page_setup.fitToHeight = 0
    c.print_options.gridLines = c.print_options.headings = True
    for f in range(1, 101):
        for k in range(1, 16):
            c.cell(f, k, f * k).font = letra()
    c.print_area = 'A1:O100'
    return l
