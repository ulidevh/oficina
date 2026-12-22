"""Un documento con de todo para probar los otros formatos, y cómo comparar dos documentos ya leídos."""
import io, os, sys
R = os.path.dirname(os.path.dirname(os.path.realpath(__file__))); sys.path[:0] = [R, os.path.join(R, 'lib')]
from docx.enum.text import WD_ALIGN_PARAGRAPH as AL
from docx.oxml import parse_xml
from docx.shared import RGBColor
from PIL import Image, ImageDraw
import documento as D
import docx_leer
import encabezado as E
import notas as N
from intermedio import LADOS, LETRA, PARRAFO, Ancla, Campo, Comentario, Corrida, Imagen, Nota, Salto, Tabla

RARO = 'Ñandú «áéí» — 你好 😀 <b>&amp;</b> \\{llaves\\} €'


def foto(color=(200, 80, 60), tam=(120, 60), forma='PNG'):
    b, i = io.BytesIO(), Image.new('RGB', tam, color)
    ImageDraw.Draw(i).ellipse((10, 5, 60, 55), fill=(250, 220, 90))
    i.save(b, forma)
    return b.getvalue()


def completo(tmp):
    """Ruta de un .docx hecho con el modelo de la app."""
    d = D.Documento()
    st = lambda n: D.cambiar('', 'p', 'pStyle', {'val': d.estilo(n)})
    r = lambda **k: _rpr(k)
    T = lambda t, f='', e=None: (t, f, None, e)
    li = lambda num, niv=0: D.cambiar('', 'p', 'numPr', {}, {'ilvl': niv, 'numId': num})
    img = os.path.join(tmp, 'foto.png')
    with open(img, 'wb') as f: f.write(foto())
    num, vin, otra, tarea = d.nueva_lista('decimal'), d.nueva_lista('bullet'), d.nueva_lista('decimal:upperRoman:)'), d.nueva_lista('hecha')
    o = d.imagen(img)
    o.elems[0].find('.//wp:docPr', D.NS).set('descr', 'Un sol "amarillo"')
    nota = N.nueva(d, 'Texto de la nota al pie')
    com = d.comentar('Revisar esto')
    just = D.ajustar(D.cambiar('', 'p', 'jc', {'val': 'both'}), 'p', 'spacing', before='120', after='240', line='360', lineRule='auto')
    just = D.ajustar(just, 'p', 'ind', left='720', right='360', firstLine='284')
    fondo = D.cambiar(d.con_raya('', 'C01C28'), 'p', 'shd', {'val': 'clear', 'color': 'auto', 'fill': 'CFE3FB'})
    L = D.Linea
    lineas = [
        L(st('title'), [T('Informe de prueba')]), L(st('heading 1'), [T('Primer título')]),
        L('', [T('Normal, '), T('negrita', r(b=1)), T(' '), T('cursiva', r(i=1)), T(' '), T('subrayado', r(u=1)), T(' '), T('tachado', r(strike=1)), T(' '),
               T('rojo grande', r(color='C01C28', sz=36, fuente='Courier New')), T(' '), T('marcado', r(hl='yellow')), T(' x'), T('2', r(vert='superscript')),
               T(' H'), T('2', r(vert='subscript')), T('O.')]),
        L(just, [T(RARO)]), L(fondo, [T('Con fondo y raya')]),
        L(st('heading 2'), [T('Listas')]),
        L(li(num), [T('uno')]), L(li(num, 1), [T('uno a')]), L(li(num, 1), [T('uno b')]), L(li(num), [T('dos')]), L('', [T('En medio')]),
              L(li(num), [T('tres')]),
        L(li(vin), [T('punto')]), L(li(vin, 1), [T('subpunto')]), L(li(otra), [T('romano')]), L(li(tarea), [T('hecha')]),
        L('', [T('Ver '), T('el sitio', r(color='1A5FB4', u=1), d.enlace('https://ejemplo.mx/a?b=1&c=2')), T(' y la nota'), ('￼', '', nota, None),
               T(' y un comentario'), ('￼', '', com, None), T('.')]),
        L(D.cambiar('', 'p', 'jc', {'val': 'center'}), [('￼', '', o, None)]),
        L('', [T('Col A\tCol B\u2028Otro renglón')]),
        L('', [('￼', '', D.Obj('tabla', [_tabla(d)]), None)]),
        L('', [('￼', '', d.salto(), None)]), L(st('heading 1'), [T('Segunda página')]), L(st('quote'), [T('Una cita final')])]
    E.escribir(d, 'header', 'Empresa\tInforme')
    E.escribir(d, 'footer', 'Pie de prueba\t\tPágina {página} de {páginas}')
    d.poner_hoja(794, 1123, {'left': 96, 'right': 72, 'top': 110, 'bottom': 90})
    d.d.core_properties.title = 'Informe'
    f = os.path.join(tmp, 'completo.docx')
    d.escribir(lineas, f)
    return f


def _rpr(k):
    x = ''
    if 'fuente' in k: x = D.cambiar(x, 'r', 'rFonts', {n: k['fuente'] for n in ('ascii', 'hAnsi', 'cs')})
    for n in ('b', 'i', 'strike'):
        if n in k: x = D.cambiar(x, 'r', n, {})
    for n, w in (('color', 'color'), ('sz', 'sz'), ('hl', 'highlight'), ('vert', 'vertAlign')):
        if n in k: x = D.cambiar(x, 'r', w, {'val': k[n]})
    return D.cambiar(x, 'r', 'u', {'val': 'single'}) if 'u' in k else x


def _tabla(d):
    """3 × 3 con una celda de dos columnas, una de dos filas, color, borde propio y letra con formato."""
    t = d.d.add_table(3, 3)
    e = t._tbl
    e.getparent().remove(e)
    e.tblPr.append(parse_xml('<w:tblBorders xmlns:w="%s">%s</w:tblBorders>'
                             % (D.W, ''.join('<w:%s w:val="single" w:sz="8" w:space="0" w:color="1A5FB4"/>' % n
                                             for n in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV')))))
    for i in range(3):
        for j in range(3): t.cell(i, j).text = '%s%d' % ('ABC'[j], i + 1)
    a = t.cell(0, 0).merge(t.cell(0, 1))
    a.text = 'Combinada'
    a.paragraphs[0].runs[0].bold = True
    a.paragraphs[0].alignment = AL.CENTER
    a._tc.get_or_add_tcPr().append(parse_xml('<w:shd xmlns:w="%s" w:val="clear" w:color="auto" w:fill="F9F06B"/>' % D.W))
    b = t.cell(1, 2).merge(t.cell(2, 2))
    b.text = 'Alta'
    b.add_paragraph('segunda línea').runs[0].font.color.rgb = RGBColor(0x26, 0xA2, 0x69)
    b.vertical_alignment = 1
    t.rows[0]._tr.get_or_add_trPr().append(parse_xml('<w:tblHeader xmlns:w="%s"/>' % D.W))
    return e


def leer(datos):
    """Doc desde los bytes o la ruta de un .docx."""
    return docx_leer.leer(D.Documento(io.BytesIO(datos) if isinstance(datos, bytes) else datos))


def _red(v): return round(v, 0) if isinstance(v, float) else v


def huella(doc, sin=(), estilos=True):
    """Lista comparable con todo el contenido y formato, con las medidas redondeadas; `sin` quita propiedades."""
    r = []
    def difs(d, om): return {k: _red(v) for k, v in d.items() if k in om and v != om[k] and k not in sin}
    def par(b, n):
        nom = doc.estilos[b.estilo].nombre.lower() if estilos and b.estilo in doc.estilos else ''
        p = difs(b.p, PARRAFO)
        for k in ('antes', 'despues', 'izq', 'der', 'pri'):
            if k in p and not p[k]: del p[k]
        if 'tabs' in p: p['tabs'] = tuple((round(x[0]), *x[1:]) for x in p['tabs'])
        if 'linea' in p and not isinstance(p['linea'], tuple): p['linea'] = round(b.p['linea'], 1)
        r.append((n, 'P', nom, p, b.marca))
        for x in b.partes:
            if isinstance(x, Corrida): r.append((n, 'T', x.texto, difs(x.f, LETRA), x.url))
            elif isinstance(x, Imagen): r.append((n, 'I', round(x.w), round(x.h), x.alt, x.url))
            elif isinstance(x, Salto): r.append((n, 'S', x.tipo))
            elif isinstance(x, Campo): r.append((n, 'C', x.tipo))
            elif isinstance(x, Nota): r.append((n, 'N', x.final, x.numero)); ver(x.bloques, n + 1)
            elif isinstance(x, Comentario): r.append((n, 'K', x.texto))
            elif isinstance(x, Ancla): r.append((n, 'A', x.nombre))
    def ver(bl, n):
        for b in bl:
            if isinstance(b, Tabla):
                r.append((n, 'TABLA', b.jc, [round(a) for a in b.anchos]))
                for f in b.filas:
                    r.append((n, 'FILA', f.titulo))
                    for c in f.celdas:
                        r.append((n, 'CELDA', c.cols, c.filas, c.fondo, c.valign,
                                  [c.bordes.get(l) and (c.bordes[l][0], round(c.bordes[l][1], 1), c.bordes[l][2]) for l in LADOS]))
                        ver(c.bloques, n + 1)
            else: par(b, n)
    ver(doc.bloques, 0)
    for n, d in (('ENC', doc.encabezados), ('PIE', doc.pies)):
        for k, b in d.items(): r.append((n, k)); ver(b, 1)
    h = doc.hoja
    r.append(tuple(round(v) for v in (h.w, h.h, h.izq, h.der, h.arriba, h.abajo, h.columnas)))
    return r


def iguales(a, b, **k):
    """Diferencias entre dos Doc, para mostrarlas si una prueba falla."""
    import difflib
    x, y = ([str(l) for l in huella(d, **k)] for d in (a, b))
    return '\n'.join(l for l in difflib.unified_diff(x, y, lineterm='', n=0) if not l.startswith(('---', '+++', '@@')))
