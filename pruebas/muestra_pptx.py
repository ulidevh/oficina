"""Presentación de muestra para las pruebas: gráficas, notas, tablas, grupos, transparencias, degradados e imágenes."""
import io
import pptx
from lxml import etree
from PIL import Image
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE as TIPO, XL_LEGEND_POSITION as LUGAR
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt

PT = 12700
MESES = ('Enero', 'Febrero', 'Marzo', 'Abril')


def grafica(d, tipo, series, caja, cat=MESES, titulo=None, leyenda=True, formato='General'):
    """Pone una gráfica en la diapositiva d y devuelve su marco. La caja va en puntos."""
    datos = CategoryChartData(number_format=formato)
    datos.categories = cat
    for n, v in series:
        datos.add_series(n, v)
    f = d.shapes.add_chart(getattr(TIPO, tipo), *(Emu(int(v * PT)) for v in caja), datos)
    f.chart.font.size = Pt(10)
    f.chart.has_legend = leyenda
    if leyenda:
        f.chart.legend.position = LUGAR.BOTTOM
        f.chart.legend.include_in_layout = False
    if titulo:
        f.chart.has_title = True
        f.chart.chart_title.text_frame.text = titulo
    return f


def alfa(relleno, v):
    """Deja translúcido un relleno sólido; v va de 0 a 100 000."""
    etree.SubElement(relleno._xPr.find(qn('a:solidFill'))[0], qn('a:alpha')).set('val', str(v))


def imagen(w=300, h=200):
    """PNG con un degradado y una esquina transparente."""
    im = Image.new('RGBA', (w, h))
    im.putdata([(x * 255 // w, y * 255 // h, 120, 0 if x + y < 90 else 255) for y in range(h) for x in range(w)])
    b = io.BytesIO()
    im.save(b, 'PNG')
    b.seek(0)
    return b


def graficas(p):
    """Diapositiva con una gráfica de cada tipo que se dibuja y una que no."""
    d = p.slides.add_slide(p.slide_layouts[6])
    dos = [('Norte', (12, 19, 8, 15)), ('Sur', (7, 11, 14, None))]
    grafica(d, 'COLUMN_CLUSTERED', dos, (10, 10, 300, 170), titulo='Ventas por zona')
    grafica(d, 'BAR_STACKED', dos, (320, 10, 300, 170), titulo='Apiladas')
    f = grafica(d, 'LINE_MARKERS', [('Meta', (1200, 5400, 3100, 9800)), ('Real', (900, 4000, -1500, 7000))], (630, 10, 320, 170), titulo='Líneas', formato='$#,##0')
    f.chart.plots[0].series[0].format.line.color.rgb = RGBColor(0xC0, 0x1C, 0x28)
    f = grafica(d, 'PIE', [('Gasto', (45, 30, 15, 10))], (10, 190, 300, 170), titulo='Pastel')
    f.chart.plots[0].has_data_labels = True
    f.chart.plots[0].data_labels.show_percentage = True
    f.chart.plots[0].data_labels.show_value = False
    grafica(d, 'DOUGHNUT', [('Gasto', (45, 30, 15, 10))], (320, 190, 300, 170), titulo='Anillo')
    grafica(d, 'RADAR', dos, (630, 190, 320, 170))
    f = grafica(d, 'COLUMN_STACKED_100', dos, (10, 370, 300, 160), leyenda=False)
    f.chart.value_axis.has_title = True
    f.chart.value_axis.axis_title.text_frame.text = 'Porcentaje'
    grafica(d, 'COLUMN_CLUSTERED', [('Saldo', (5, -3, 8, -6))], (320, 370, 300, 160), leyenda=False)
    f = grafica(d, 'BAR_CLUSTERED', [('Una categoría', (0.25, 0.5, 0.125, 1))], (630, 370, 320, 160), leyenda=False, formato='0%')
    f.chart.plots[0].has_data_labels = True
    f.chart.plots[0].data_labels.show_value = True
    return d


def figuras(p):
    """Diapositiva con lo que suele salir distinto al pasar a PDF."""
    d = p.slides.add_slide(p.slide_layouts[5])
    d.shapes.title.text_frame.text = 'Oficina: eficiencia y café'
    pt = lambda *v: [Emu(int(x * PT)) for x in v]
    f = d.shapes.add_shape(1, *pt(40, 130, 200, 110))
    f.fill.gradient()
    f.text_frame.text = 'Degradado'
    f = d.shapes.add_shape(9, *pt(170, 170, 160, 120))
    f.fill.solid()
    f.fill.fore_color.rgb = RGBColor(0xC4, 0x53, 0x2F)
    alfa(f.fill, 50000)
    f.text_frame.text = 'Translúcido'
    f = d.shapes.add_shape(5, *pt(380, 150, 180, 80))
    f.rotation = 30
    f.text_frame.text = 'Girado treinta grados'
    f = d.shapes.add_picture(imagen(), *pt(620, 130, 240, 160))
    f.rotation = 15
    f.crop_left = .2
    f = d.shapes.add_table(2, 2, *pt(40, 330, 360, 70))
    for i, t in enumerate(('Concepto', 'Importe', 'Renta mensual', '$8,500')):
        f.table.cell(i // 2, i % 2).text = t
    g = d.shapes.add_group_shape()
    a = g.shapes.add_shape(1, *pt(480, 330, 150, 60))
    a.text_frame.text = 'Dentro del grupo'
    g.shapes.add_picture(imagen(), *pt(650, 330, 90, 60))
    return d


def muestra():
    from diapositivas import nueva
    p = nueva()
    p.slides[0].shapes[0].text_frame.text = 'Plan 2026'
    figuras(p)
    graficas(p)
    return p
