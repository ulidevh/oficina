"""Página de presentación (.pptx): lista de diapositivas, lienzo para mover y escribir, y modo presentar."""
import copy, io, math
from comun import *
from gi.repository import Gio, GLib, Pango
import pptx
import buscar_dia
import graficas_dia
import laminas as L
import pdf
from laminas import poner_texto, texto_p
from orador import PanelNotas
from presentador import Presentador, monitores
import ortografia
import revisor
from regla import ReglaLienzo
from pptx.enum.shapes import MSO_SHAPE_TYPE as TIPO
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.text.text import Font
from pptx.util import Emu, Pt
from lxml import etree

PT = 12700
FORMAS = [('Rectángulo', 'rect'), ('Esquinas redondas', 'roundRect'), ('Círculo', 'ellipse'), ('Triángulo', 'triangle'), ('Rombo', 'diamond'), ('Pentágono', 'pentagon'), ('Hexágono', 'hexagon'), ('Estrella', 'star5'), ('Flecha derecha', 'rightArrow'), ('Flecha izquierda', 'leftArrow'), ('Flecha arriba', 'upArrow'), ('Globo', 'wedgeRectCallout')]
LINEAS = [('Línea', 'linea', 'linea'), ('Flecha', 'flecha', 'flechalarga')]
ASAS = ((0, 0), (.5, 0), (1, 0), (0, .5), (1, .5), (0, 1), (.5, 1), (1, 1))      # tiradores para cambiar el tamaño
def _estrella(n, dentro=None):
    t = [(1 if i % 2 == 0 else dentro, -math.pi / 2 + math.pi * i / n) for i in range(2 * n) if dentro or i % 2 == 0]; p = [(r * math.cos(a), r * math.sin(a)) for r, a in t]; x, y = zip(*p); return tuple(((a - min(x)) / (max(x) - min(x)), (b - min(y)) / (max(y) - min(y))) for a, b in p)
def R(x, y, w, h): return Graphene.Rect().init(x, y, w, h)
def P(x, y): return Graphene.Point().init(x, y)
def es_tabla(f): return f is not None and f.has_table
def girable(f): return f is not None and f._element.tag in (qn('p:sp'), qn('p:pic'), qn('p:grpSp'))


def nueva():
    """Presentación 16:9 en blanco a partir de la plantilla 4:3 de python-pptx."""
    p = pptx.Presentation(); k = 12192000 / p.slide_width; p.slide_width = Emu(12192000)
    for c in [p.slide_master, *p.slide_layouts]:
        for e in c.element.iter(qn('a:off'), qn('a:ext')):
            a = 'x' if e.tag == qn('a:off') else 'cx'
            if e.get(a): e.set(a, str(int(int(e.get(a)) * k)))
    p.core_properties.title = p.core_properties.author = ''
    L.poner_tema(p.slide_master, 'Claro')
    poner_nombres(p); p.slides.add_slide(p.slide_layouts[0]); return p


def poner_nombres(p):
    for l, n in zip(p.slide_layouts, ('Portada', 'Título y contenido', 'Sección', 'Dos contenidos', 'Comparación', 'Solo título', 'En blanco', 'Contenido con texto', 'Imagen con texto', 'Texto vertical', 'Título vertical')): l.name = n


PPP = 300          # resolución máxima de las fotos en el PDF


def reducida(f, k):
    """Copia de la textura f a escala k."""
    from PIL import Image
    im = Image.open(io.BytesIO(f.save_to_png_bytes().get_data())).convert('RGBA')
    im = im.resize((max(round(im.width * k), 1), max(round(im.height * k), 1)), Image.LANCZOS)
    return Gdk.MemoryTexture.new(im.width, im.height, Gdk.MemoryFormat.R8G8B8A8, GLib.Bytes.new(im.tobytes()), im.width * 4)


class Tema:
    """Colores y letra del tema del patrón de una diapositiva."""
    def __init__(s, maestro):
        s.c, s.f = {}, {}; s.mapa = dict(maestro.element.find(qn('p:clrMap')).attrib) if maestro.element.find(qn('p:clrMap')) is not None else {}
        try:
            t = etree.fromstring(maestro.part.part_related_by(RT.THEME).blob)
            for e in t.find('.//' + qn('a:clrScheme')): s.c[etree.QName(e).localname] = e[0].get('lastClr') or e[0].get('val')
            for k in ('major', 'minor'): s.f[k] = t.find('.//' + qn('a:%sFont' % k) + '/' + qn('a:latin')).get('typeface')
        except (KeyError, AttributeError): pass

    def color(s, e, ph=None):
        """Elemento con un color dentro (solidFill, gs...) -> Gdk.RGBA o None."""
        x = next((h for h in e if etree.QName(h).localname in ('srgbClr', 'schemeClr', 'sysClr', 'prstClr', 'scrgbClr')), None) if e is not None else None
        if x is None: return None
        n, v = etree.QName(x).localname, x.get('val')
        if n == 'schemeClr':
            if v == 'phClr': b = ph
            else: b = s.c.get(s.mapa.get(v, v))
        elif n == 'sysClr': b = x.get('lastClr')
        elif n == 'prstClr': b = {'black': '000000', 'white': 'FFFFFF', 'red': 'FF0000', 'blue': '0000FF', 'green': '008000', 'yellow': 'FFFF00', 'gray': '808080'}.get(v, '808080')
        else: b = v
        if b is None: return None
        c = rgba(b) if isinstance(b, str) else b.copy()
        for m in x:
            k, q = etree.QName(m).localname, float(m.get('val', 0)) / 100000
            if k in ('lumMod', 'lumOff', 'shade', 'tint'):
                f = {'lumMod': lambda z: z * q, 'lumOff': lambda z: z + q, 'shade': lambda z: z * q, 'tint': lambda z: 1 - (1 - z) * q}[k]
                c.red, c.green, c.blue = (min(max(f(z), 0), 1) for z in (c.red, c.green, c.blue))
            elif k == 'alpha': c.alpha = q
        return c


class Pintor:
    """Dibuja diapositivas en un GtkSnapshot, en unidades de puntos."""
    def __init__(s, pres, widget):
        s.p, s.w = pres, widget; s.vectores = False; s.aumento = 1; s.hallados = {}; s.graficas = {}; s.temas, s.fotos = {}, {}; s.celda = None; s.familias = {f.get_name().lower(): f.get_name() for f in widget.get_pango_context().get_font_map().list_families()}
        s.ancho, s.alto = pres.slide_width / PT, pres.slide_height / PT

    def tema(s, dia):
        m = dia.slide_layout.slide_master if hasattr(dia, 'slide_layout') else dia.slide_master if hasattr(dia, 'slide_master') else dia
        return s.temas.setdefault(id(m.element), (Tema(m), m))[0]

    def foto(s, parte, rid):
        try: b = parte.related_part(rid)
        except KeyError: return None
        if id(b) not in s.fotos:
            try: s.fotos[id(b)] = (Gdk.Texture.new_from_bytes(GLib.Bytes.new(b.blob)), b)
            except GLib.Error: s.fotos[id(b)] = (None, b)
        return s.fotos[id(b)][0]

    def relleno(s, sn, e, t, rect, parte, ph=None):
        """Pinta con solidFill, gradFill o blipFill. Devuelve True si había relleno."""
        for h in e if e is not None else ():
            n = etree.QName(h).localname
            if n == 'noFill': return True
            if n == 'solidFill':
                c = t.color(h, ph)
                if c: sn.append_color(c, rect)
                return True
            if n == 'gradFill':
                st = []
                for g in h.iter(qn('a:gs')):
                    c = t.color(g, ph)
                    if c: q = Gsk.ColorStop(); q.offset = int(g.get('pos', 0)) / 100000; q.color = c; st.append(q)
                st.sort(key=lambda q: q.offset); l = h.find(qn('a:lin')); a = math.radians(int(l.get('ang', 0)) / 60000) if l is not None else math.pi / 2
                if len(st) > 1:
                    cx, cy = rect.get_x() + rect.get_width() / 2, rect.get_y() + rect.get_height() / 2; d = abs(math.cos(a)) * rect.get_width() / 2 + abs(math.sin(a)) * rect.get_height() / 2
                    sn.append_linear_gradient(rect, P(cx - math.cos(a) * d, cy - math.sin(a) * d), P(cx + math.cos(a) * d, cy + math.sin(a) * d), st)
                return True
            if n == 'blipFill':
                b = h.find(qn('a:blip')); f = s.foto(parte, b.get(qn('r:embed'))) if b is not None and b.get(qn('r:embed')) else None
                if f: s._foto(sn, f, rect, h.find(qn('a:srcRect')))
                return True
        return False

    def _foto(s, sn, f, r, rec):
        l, a, d, b = (int(rec.get(k, 0)) / 100000 for k in 'ltrb') if rec is not None else (0, 0, 0, 0); x, y, w, h = r.get_x(), r.get_y(), r.get_width(), r.get_height()
        W, H = w / max(1 - l - d, .01), h / max(1 - a - b, .01); sn.push_clip(r); s._textura(sn, f, R(x - l * W, y - a * H, W, H)); sn.pop()

    def _textura(s, sn, f, r):
        if not s.vectores: return sn.append_scaled_texture(f, Gsk.ScalingFilter.TRILINEAR, r)
        # En el PDF un nodo «escalado» saldría a 72 ppp: va la imagen entera, reducida solo si pasa de PPP.
        k = min(PPP / 72 * s.aumento * max(r.get_width() / f.get_width(), r.get_height() / f.get_height()), 1)
        sn.append_texture(reducida(f, k) if k < .8 else f, r)

    def dibujar(s, sn, dia, sin_texto=None, marcas=True):
        t = s.tema(dia); todo = R(0, 0, s.ancho, s.alto); sn.push_clip(todo); sn.append_color(rgba('FFFFFF'), todo); cap = [dia, dia.slide_layout, dia.slide_layout.slide_master]
        for c in cap:
            bg = c.element.find('.//' + qn('p:bg'))
            if bg is None: continue
            pr, ref = bg.find(qn('p:bgPr')), bg.find(qn('p:bgRef'))
            if pr is not None: s.relleno(sn, pr, t, todo, c.part)
            else:
                k = t.color(ref)
                if k: sn.append_color(k, todo)
            break
        ver = lambda e: e.find(qn('p:cSld')).getparent().get('showMasterSp', '1') not in ('0', 'false')
        if ver(dia.element):
            if ver(cap[1].element): [s.figura(sn, f, t, cap[2]) for f in cap[2].shapes if not f.is_placeholder]
            [s.figura(sn, f, t, cap[1]) for f in cap[1].shapes if not f.is_placeholder]
        for f in dia.shapes: s.figura(sn, f, t, dia, f.shape_id == sin_texto, marcas)
        sn.pop()

    def caja(s, f):
        try: x, y, w, h = f.left, f.top, f.width, f.height
        except Exception: return None
        return None if None in (x, y, w, h) else (x / PT, y / PT, w / PT, h / PT)

    def figura(s, sn, f, t, dia, sin_texto=False, marcas=False):
        try: s._figura(sn, f, t, dia, sin_texto, marcas)
        except (AttributeError, ValueError, KeyError, TypeError, IndexError, NotImplementedError): pass      # una figura rara no debe impedir ver las demás

    def _figura(s, sn, f, t, dia, sin_texto, marcas):
        c = s.caja(f)
        if not c: return
        x, y, w, h = c; e = f._element; sn.save()
        xf = e.find('.//' + qn('a:xfrm')); rot = getattr(f, 'rotation', 0) or 0
        if rot: sn.translate(P(x + w / 2, y + h / 2)); sn.rotate(rot); sn.translate(P(-x - w / 2, -y - h / 2))
        try:
            if f.shape_type == TIPO.GROUP:
                g = e.find(qn('p:grpSpPr') + '/' + qn('a:xfrm')); o, q = g.find(qn('a:chOff')), g.find(qn('a:chExt')); ox, oy, ow, oh = int(o.get('x')) / PT, int(o.get('y')) / PT, int(q.get('cx')) / PT, int(q.get('cy')) / PT
                sn.translate(P(x, y)); sn.scale(w / ow if ow else 1, h / oh if oh else 1); sn.translate(P(-ox, -oy))
                antes = s.aumento
                s.aumento *= max(w / ow if ow else 1, h / oh if oh else 1)
                try:
                    for k in f.shapes: s.figura(sn, k, t, dia)
                finally: s.aumento = antes
                return
            if es_tabla(f): return s.tabla(sn, f, t, s.celda if sin_texto else None)
            r = R(x, y, w, h)
            if e.tag == qn('p:pic'):
                b = e.find(qn('p:blipFill')); g = s.foto(dia.part, b.find(qn('a:blip')).get(qn('r:embed')))
                return s._foto(sn, g, r, b.find(qn('a:srcRect'))) if g else s.ficha(sn, 'Imagen', x, y, w, h)
            if e.tag == qn('p:graphicFrame') and getattr(f, 'has_chart', False) and graficas_dia.dibujar(sn, f.chart._chartSpace, t, s.w, s.familias, c, s.graficas): return
            if e.tag == qn('p:graphicFrame'): return s.ficha(sn, 'Gráfica' if getattr(f, 'has_chart', False) and f.has_chart else 'Objeto', x, y, w, h)
            pr = e.find(qn('p:spPr')); est = e.find(qn('p:style')); geo = pr.find(qn('a:prstGeom')); forma = geo.get('prst') if geo is not None else 'rect'; camino = s.camino(forma, geo, x, y, w, h, pr)
            ref = est.find(qn('a:fillRef')) if est is not None else None; her = next((z for z in s.herencia(f, dia) if z.find(qn('p:spPr')) is not None and any(etree.QName(q).localname in ('solidFill', 'gradFill', 'blipFill') for q in z.find(qn('p:spPr')))), None)
            if forma == 'wedgeRectCallout': r = R(x, y, w, h * 1.13)
            if 'ine' not in forma[-4:] and 'onnector' not in forma:
                sn.push_fill(camino, Gsk.FillRule.WINDING)
                if not s.relleno(sn, pr, t, r, dia.part) and not (her is not None and s.relleno(sn, her.find(qn('p:spPr')), t, r, dia.part)) and ref is not None and ref.get('idx') != '0':
                    k = t.color(ref)
                    if k: sn.append_color(k, r)
                sn.pop()
            ln = pr.find(qn('a:ln')); ref = est.find(qn('a:lnRef')) if est is not None else None; k = None; g = 1
            if ln is not None: k = t.color(ln.find(qn('a:solidFill'))); g = int(ln.get('w', 9525)) / PT
            if k is None and ref is not None and ref.get('idx') != '0' and (ln is None or ln.find(qn('a:noFill')) is None): k = t.color(ref)
            if k: sn.append_stroke(camino, Gsk.Stroke.new(max(g, .25)), k)
            if k and ln is not None and e.tag == qn('p:cxnSp'):
                p, q = (tuple(v / PT for v in z) for z in L.puntas(f))
                for n, (a, b) in (('a:headEnd', (q, p)), ('a:tailEnd', (p, q))):
                    if ln.find(qn(n)) is not None and ln.find(qn(n)).get('type', 'none') != 'none' and a != b:
                        d = math.atan2(b[1] - a[1], b[0] - a[0]); t_ = max(g * 4, 6); pb = Gsk.PathBuilder.new(); pb.move_to(b[0] + math.cos(d) * g, b[1] + math.sin(d) * g); [pb.line_to(b[0] - t_ * math.cos(d + u), b[1] - t_ * math.sin(d + u)) for u in (.45, -.45)]; pb.close(); sn.append_fill(pb.to_path(), Gsk.FillRule.WINDING, k)
            if f.has_text_frame and not sin_texto:
                if f.text_frame.text.strip(): s.texto(sn, f, t, dia, c)
                elif marcas and f.is_placeholder: s.pista(sn, f, t, dia, c)
        finally: sn.restore()

    @staticmethod
    def camino(forma, geo, x, y, w, h, pr):
        b = Gsk.PathBuilder.new(); r = R(x, y, w, h); xf = pr.find(qn('a:xfrm')) if pr is not None else None; fh, fv = (xf is not None and xf.get(k) in ('1', 'true') for k in ('flipH', 'flipV'))
        if forma == 'ellipse': q = Gsk.RoundedRect(); q.init_from_rect(r, 0); m = Graphene.Size().init(w / 2, h / 2); q.init(r, m, m, m, m); b.add_rounded_rect(q)
        elif forma == 'roundRect':
            g = geo.find('.//' + qn('a:gd')) if geo is not None else None; k = int(g.get('fmla').split()[1]) / 100000 if g is not None else .16667; q = Gsk.RoundedRect(); q.init_from_rect(r, min(w, h) * min(k, .5)); b.add_rounded_rect(q)
        elif forma == 'line' or 'onnector' in forma: b.move_to(x + (w if fh else 0), y + (h if fv else 0)); b.line_to(x + (0 if fh else w), y + (0 if fv else h))
        else:
            pts = {'star5': _estrella(5, .382), 'pentagon': _estrella(5), 'wedgeRectCallout': ((0, 0), (1, 0), (1, 1), (.4167, 1), (.2917, 1.125), (.1667, 1), (0, 1)), 'triangle': ((.5, 0), (1, 1), (0, 1)), 'rtTriangle': ((0, 0), (1, 1), (0, 1)), 'diamond': ((.5, 0), (1, .5), (.5, 1), (0, .5)), 'hexagon': ((.25, 0), (.75, 0), (1, .5), (.75, 1), (.25, 1), (0, .5)), 'parallelogram': ((.25, 0), (1, 0), (.75, 1), (0, 1)),
                   'rightArrow': ((0, .25), (.6, .25), (.6, 0), (1, .5), (.6, 1), (.6, .75), (0, .75)), 'leftArrow': ((1, .25), (.4, .25), (.4, 0), (0, .5), (.4, 1), (.4, .75), (1, .75)), 'homePlate': ((0, 0), (.75, 0), (1, .5), (.75, 1), (0, 1)), 'chevron': ((0, 0), (.7, 0), (1, .5), (.7, 1), (0, 1), (.3, .5)),
                   'downArrow': ((.25, 0), (.75, 0), (.75, .6), (1, .6), (.5, 1), (0, .6), (.25, .6)), 'upArrow': ((.25, 1), (.75, 1), (.75, .4), (1, .4), (.5, 0), (0, .4), (.25, .4))}.get(forma)
            if pts:
                for i, (a, c) in enumerate(pts): a, c = (1 - a if fh else a), (1 - c if fv else c); (b.line_to if i else b.move_to)(x + a * w, y + c * h)
                b.close()
            else: b.add_rect(r)
        return b.to_path()

    def ficha(s, sn, n, x, y, w, h):
        sn.append_color(rgba('F0F0F0'), R(x, y, w, h)); l = s.w.create_pango_layout(n); d = Pango.FontDescription.from_string('Sans'); d.set_absolute_size(14 * Pango.SCALE); l.set_font_description(d); a, b = l.get_pixel_size()
        sn.save(); sn.translate(P(x + (w - a) / 2, y + (h - b) / 2)); sn.append_layout(l, rgba('5E5C64')); sn.restore()

    # ----- texto -----
    def herencia(s, f, dia):
        """Elementos de los que hereda un marcador: el del diseño y el del patrón."""
        if not f.is_placeholder or not hasattr(dia, 'slide_layout'): return []
        q = f.placeholder_format; r = []
        l = next((z for z in dia.slide_layout.placeholders if z.placeholder_format.idx == q.idx), None)
        if l is not None: r.append(l._element)
        n = s.clase(f); m = next((z for z in dia.slide_layout.slide_master.placeholders if s.clase(z) == n), None)
        if m is not None: r.append(m._element)
        return r

    @staticmethod
    def clase(f):
        ph = f._element.find('.//' + qn('p:ph')); t = ph.get('type', 'obj') if ph is not None else None
        return {'ctrTitle': 'title', 'title': 'title', 'subTitle': 'body', 'obj': 'body', 'body': 'body'}.get(t, t)

    def niveles(s, f, t, dia, nivel):
        """[pPr] de menor a mayor prioridad para un nivel de texto."""
        n = qn('a:lvl%dpPr' % (nivel + 1)); r = []; m = dia
        while hasattr(m, 'slide_layout') or hasattr(m, 'slide_master'): m = m.slide_layout if hasattr(m, 'slide_layout') else m.slide_master
        def mete(e): x = e.find(n) if e is not None else None; r.append(x) if x is not None else None
        mete(s.p.element.find(qn('p:defaultTextStyle'))); c = s.clase(f) if f.is_placeholder else None; tx = m.element.find(qn('p:txStyles'))
        if tx is not None: mete(tx.find(qn('p:titleStyle' if c == 'title' else 'p:bodyStyle' if c == 'body' else 'p:otherStyle')))
        for e in [*reversed(s.herencia(f, dia)), f._element]: mete(e.find(qn('p:txBody') + '/' + qn('a:lstStyle')))
        return r

    def efectivo(s, f, t, dia, p, r=None):
        """Formato de un párrafo (y de uno de sus trozos)."""
        ppr = p.find(qn('a:pPr')); nivel = int(ppr.get('lvl', 0)) if ppr is not None else 0; d = {'sz': 18, 'algn': 'l', 'marL': 0, 'indent': 0, 'nivel': nivel}; est = f._element.find(qn('p:style')); fr = est.find(qn('a:fontRef')) if est is not None else None
        if fr is not None and t.color(fr): d['color'] = t.color(fr)
        def car(e):
            if e is None: return
            if e.get('sz'): d['sz'] = int(e.get('sz')) / 100
            for k in ('b', 'i'):
                if e.get(k): d[k] = e.get(k) in ('1', 'true')
            if e.get('u'): d['u'] = e.get('u') != 'none'
            c = t.color(e.find(qn('a:solidFill')))
            if c: d['color'] = c
            l = e.find(qn('a:latin'))
            if l is not None: v = l.get('typeface'); d['f'] = t.f.get({'+mj': 'major', '+mn': 'minor'}.get(v[:3]), v)
        def par(e):
            for k in ('marL', 'indent'):
                if e.get(k): d[k] = int(e.get(k)) / PT
            if e.get('algn'): d['algn'] = e.get('algn')
            for h in e:
                n = etree.QName(h).localname
                if n in ('buNone', 'buChar', 'buAutoNum'): d['bu'] = (n, h.get('char') or h.get('type'))
                elif n in ('spcBef', 'spcAft', 'lnSpc') and len(h): d[n] = (etree.QName(h[0]).localname, int(h[0].get('val')))
            car(e.find(qn('a:defRPr')))
        for e in s.niveles(f, t, dia, nivel): par(e)
        if fr is not None and t.color(fr): d['color'] = t.color(fr)          # el estilo de la forma manda sobre el del patrón
        if ppr is not None: par(ppr)
        car(r.find(qn('a:rPr')) if r is not None else p.find(qn('a:endParaRPr')) if p.find(qn('a:r')) is None else None); return d

    def marco(s, f, dia):
        d = {'lIns': 7.2, 'rIns': 7.2, 'tIns': 3.6, 'bIns': 3.6, 'anchor': 't', 'wrap': 'square', 'k': 1, 'red': 0}
        for e in [*reversed(s.herencia(f, dia)), f._element]:
            b = e.find(qn('p:txBody') + '/' + qn('a:bodyPr'))
            if b is None: continue
            for k in ('lIns', 'rIns', 'tIns', 'bIns'):
                if b.get(k): d[k] = int(b.get(k)) / PT
            for k in ('anchor', 'wrap'): d[k] = b.get(k, d[k])
            a = b.find(qn('a:normAutofit'))
            if a is not None: d['auto'] = True
            if e is f._element: d['k'] = int(a.get('fontScale', 100000)) / 100000 if a is not None else 1; d['red'] = int(a.get('lnSpcReduction', 0)) / 100000 if a is not None else 0
        return d

    def fuente(s, d, k=1):
        q = Pango.FontDescription(); n = d.get('f'); q.set_family(familia(n, s.familias) or 'Sans'); q.set_absolute_size(max(d['sz'] * k, 1) * Pango.SCALE)
        if d.get('b'): q.set_weight(Pango.Weight.BOLD)
        if d.get('i'): q.set_style(Pango.Style.ITALIC)
        return q

    def componer(s, cuerpo, f, t, dia, ancho, k=1, red=0, pista=None):
        """Párrafos -> [(layout, x, y, color, viñeta)], alto total."""
        r, y, num = [], 0, {}
        for i, p in enumerate(cuerpo.findall(qn('a:p'))):
            e = s.efectivo(f, t, dia, p); runs = [h for h in p if h.tag in (qn('a:r'), qn('a:br'), qn('a:fld'))]; tx, at = '', Pango.AttrList(); pri = None
            def mete(x): x.start_index, x.end_index = a, z; at.insert(x)
            for h in runs:
                q = s.efectivo(f, t, dia, p, h); v = ' ' if h.tag == qn('a:br') else s.numero(dia, h.findtext(qn('a:t')) or '') if h.get('type') == 'slidenum' else (h.findtext(qn('a:t')) or ''); a = len(tx.encode()); tx += v; z = len(tx.encode()); pri = pri or q
                mete(Pango.attr_font_desc_new(s.fuente(q, k)))
                if q.get('u'): mete(Pango.attr_underline_new(Pango.Underline.SINGLE))
                c = q.get('color')
                if c: mete(Pango.attr_foreground_new(*(int(g * 65535) for g in (c.red, c.green, c.blue))))
            for a, z, este in s.hallados.get(id(cuerpo), {}).get(i, ()):
                a, z = len(tx[:a].encode()), len(tx[:z].encode())
                mete(Pango.attr_background_new(*((65535, 42000, 15000) if este else (63993, 61680, 27499))))
                mete(Pango.attr_foreground_new(9252, 7967, 12593))
            if pista and not i: tx = pista
            pri = pri or e; l = s.w.create_pango_layout(tx); l.set_font_description(s.fuente(pri, k)); l.set_attributes(at); x = e['marL']; ls = e.get('lnSpc'); fac = max((ls[1] / 100000 if ls and ls[0] == 'spcPct' else 1) - red, .5); l.set_line_spacing(fac)
            if ancho: l.set_width(int(max(ancho - x, 10) * Pango.SCALE)); l.set_wrap(Pango.WrapMode.WORD_CHAR)
            l.set_alignment({'ctr': Pango.Alignment.CENTER, 'r': Pango.Alignment.RIGHT}.get(e['algn'], Pango.Alignment.LEFT)); l.set_justify(e['algn'] == 'just'); vi = None
            bu = e.get('bu', ('buNone', None)); n = e['nivel']
            if bu[0] == 'buAutoNum' and tx: num[n] = num.get(n, 0) + 1; b = '%d.' % num[n] if 'arabic' in bu[1] else chr(96 + (num[n] - 1) % 26 + 1) + '.'
            else: b = bu[1] if bu[0] == 'buChar' and (tx or pista) else None; num.pop(n, None) if bu[0] != 'buAutoNum' else None
            num = {g: v for g, v in num.items() if g <= n}
            if b: vi = s.w.create_pango_layout('•' if '' <= b[0] <= '' or b == '§' else b); vi.set_font_description(s.fuente(pri, k))
            esp = lambda c: (e['sz'] * k * c[1] / 100000 if c[0] == 'spcPct' else c[1] / 100 * k) if c else 0
            if i: y += esp(e.get('spcBef'))
            h = l.get_extents()[1].height / Pango.SCALE; sube = max(fac - 1, 0) * l.get_line(0).get_height() / Pango.SCALE       # el interlineado también separa la primera línea, como en PowerPoint
            r.append((l, x, y + sube, pri.get('color'), (vi, x + e['indent']) if vi else None)); y += sube + h + esp(e.get('spcAft'))
        return r, y

    def ajustar(s, f, t, dia, c, m, pista=None):
        an = c[2] - m['lIns'] - m['rIns'] if m['wrap'] != 'none' else None; k = m['k']; b = f._element.find(qn('p:txBody')); r, h = s.componer(b, f, t, dia, an, k, m['red'], pista)
        if m.get('auto') and k == 1:
            while h > c[3] - m['tIns'] - m['bIns'] and k > .3: k -= .05; r, h = s.componer(b, f, t, dia, an, k, m['red'], pista)
        m['k'] = k; return r, h

    def texto(s, sn, f, t, dia, c, pista=None):
        m = s.marco(f, dia); x, y, w, h = c; r, H = s.ajustar(f, t, dia, c, m, pista); y0 = y + {'ctr': (h - H + m['tIns'] - m['bIns']) / 2, 'b': h - H - m['bIns']}.get(m['anchor'], m['tIns']); base = t.color(etree.fromstring('<a xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:schemeClr val="tx1"/></a>')) or rgba('000000')
        for l, dx, dy, col, vi in r:
            col = (col or base).copy()
            if pista: col.alpha = .4
            sn.save(); sn.translate(P(x + m['lIns'] + dx, y0 + dy)); sn.append_layout(l, col); sn.restore()
            if vi: sn.save(); sn.translate(P(x + m['lIns'] + vi[1], y0 + dy)); sn.append_layout(vi[0], col); sn.restore()

    def pista(s, sn, f, t, dia, c):
        n = s.clase(f)
        if n in ('dt', 'ftr', 'sldNum'): return
        s.texto(sn, f, t, dia, c, {'title': 'Título', 'pic': 'Imagen'}.get(n, 'Texto'))

    def numero(s, dia, v):
        """Lo que muestra un campo de número de diapositiva."""
        try: return str(s.p.slides.index(dia) + 1)
        except ValueError: return v

    @staticmethod
    def rejilla(f):
        """Bordes de las columnas y de las filas de una tabla, en puntos."""
        xs, ys = [f.left / PT], [f.top / PT]
        for c in f.table.columns: xs.append(xs[-1] + c.width / PT)
        for r in f.table.rows: ys.append(ys[-1] + r.height / PT)
        return xs, ys

    def tabla(s, sn, f, t, sin=None):
        tb = f.table; xs, ys = s.rejilla(f)
        for i, r in enumerate(tb.rows):
            for j, c in enumerate(r.cells):
                if c.is_spanned: continue
                w, h = xs[j + (c.span_width if c.is_merge_origin else 1)] - xs[j], ys[i + (c.span_height if c.is_merge_origin else 1)] - ys[i]; q = R(xs[j], ys[i], w, h); pr = c._tc.find(qn('a:tcPr')); acc = t.color(etree.fromstring('<a xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:schemeClr val="accent1"/></a>')) or rgba('4472C4'); cab = i == 0 and tb.first_row
                if not s.relleno(sn, pr, t, q, f.part): k = acc.copy(); k.alpha = 1 if cab else .18 if i % 2 else .08; sn.append_color(k, q)
                b = Gsk.RoundedRect(); b.init_from_rect(q, 0); sn.append_border(b, [.5] * 4, [rgba('FFFFFF')] * 4)
                if (i, j) == sin or c._tc.find(qn('a:txBody')) is None: continue
                ly, H = s.componer(c._tc.find(qn('a:txBody')), Falso(f), t, s.p.slides[0], w - 14); bl = s.titulos(f, i, c._tc)
                for l, dx, dy, col, vi in ly:
                    if bl:
                        a = l.get_attributes() or Pango.AttrList(); a.insert(Pango.attr_foreground_new(65535, 65535, 65535))
                        if c._tc.find('.//' + qn('a:rPr') + '[@b]') is None: a.insert(Pango.attr_weight_new(Pango.Weight.BOLD))
                        l.set_attributes(a)
                    sn.save(); sn.translate(P(xs[j] + 7.2 + dx, ys[i] + 3.6 + dy)); sn.append_layout(l, rgba('FFFFFF') if bl else col or rgba('000000')); sn.restore()

    @staticmethod
    def titulos(f, i, tc):
        """True si la celda lleva la letra blanca y negrita de la fila de títulos: su texto no pide otro color."""
        return i == 0 and f.table.first_row and tc.find('.//' + qn('a:rPr') + '/' + qn('a:solidFill')) is None


class Falso:
    """Figura mínima para componer el texto de una celda de tabla."""
    is_placeholder = False
    def __init__(s, f): s._element = f._element


class Mini(Gtk.Widget):
    def __init__(s, pag, dia): super().__init__(width_request=150, height_request=int(150 * pag.pin.alto / pag.pin.ancho), overflow=Gtk.Overflow.HIDDEN); s.pag, s.dia = pag, dia; s.add_css_class('card')
    def do_snapshot(s, sn): k = s.get_width() / s.pag.pin.ancho; sn.scale(k, k); s.pag.pin.dibujar(sn, s.dia, marcas=False)


class Muestra(Gtk.Widget):
    """Dibujito para elegir una forma, un diseño o un tema."""
    def __init__(s, pintar, w, h): super().__init__(width_request=w, height_request=h, overflow=Gtk.Overflow.HIDDEN); s.f = pintar
    def do_snapshot(s, sn): s.f(s, sn, s.get_width(), s.get_height())


def muestras(l, cols, w, h, al, cerrar, elegido=None, texto=True):
    """Cuadrícula de [(nombre, valor, pintar)]."""
    g = Gtk.Grid(row_spacing=3, column_spacing=3)
    for i, (n, v, f) in enumerate(l):
        b = Gtk.Button(child=caja(Muestra(f, w, h), *([Gtk.Label(label=n, css_classes=['caption'], ellipsize=Pango.EllipsizeMode.END, max_width_chars=1)] if texto else []), vertical=True, esp=3), tooltip_text=n, focus_on_click=False); b.add_css_class('flat'); b.add_css_class('mini-opcion'); b.update_property([Gtk.AccessibleProperty.LABEL], [n]); b.connect('clicked', lambda _, v=v: (cerrar(), al(v)))
        if v == elegido: b.add_css_class('elegido')
        g.attach(b, i % cols, i // cols, 1, 1)
    return g


def _ver_forma(k): return lambda w, sn, W, H: sn.append_stroke(Pintor.camino(k, None, 2, 2, W - 4, (H - 4) * (.85 if k == 'wedgeRectCallout' else 1), None), Gsk.Stroke.new(1.6), w.get_color())
def _ver_tema(n):
    def f(w, sn, W, H):
        fo, tx, _, _, ac, ft, _ = L.TEMAS[n]; sn.append_color(rgba(fo), R(0, 0, W, H)); l = w.create_pango_layout('Aa'); fam = {x.get_name().lower() for x in w.get_pango_context().get_font_map().list_families()}; d = Pango.FontDescription(); d.set_family(familia(ft, fam) or 'Sans'); d.set_weight(Pango.Weight.BOLD); d.set_absolute_size(20 * Pango.SCALE); l.set_font_description(d); sn.save(); sn.translate(P(8, 5)); sn.append_layout(l, rgba(tx)); sn.restore()
        for i, c in enumerate(ac[:5]): sn.append_color(rgba(c), R(8 + i * 14, H - 13, 10, 5))
        c = w.get_color(); c.alpha = .2; q = Gsk.RoundedRect(); q.init_from_rect(R(0, 0, W, H), 0); sn.append_border(q, [1] * 4, [c] * 4)
    return f


class Lienzo(Gtk.Widget):
    def __init__(s, pag):
        super().__init__(focusable=True, hexpand=True, vexpand=True, overflow=Gtk.Overflow.HIDDEN); s.pag = pag; s.sel = None; s.arr = None; s.solo = None; s.cajas = []; s.guia = None; s.ed = None; s.herr = None; s.nuevo = None; s.pan = [0, 0]; s.ult = (0, 0); s.update_property([Gtk.AccessibleProperty.LABEL], ['Diapositiva'])
        g = Gtk.GestureDrag(button=1); g.connect('drag-begin', s._baja); g.connect('drag-update', s._mueve); g.connect('drag-end', s._sube); s.add_controller(g); g = Gtk.GestureClick(button=1); g.connect('pressed', lambda g, n, x, y: s.escribir() if n == 2 and s.sel else None); s.add_controller(g)
        m = Gtk.EventControllerMotion(); m.connect('motion', s._cursor); s.add_controller(m); k = Gtk.EventControllerKey(); s.im = Gtk.IMMulticontext(); k.set_im_context(s.im); s.im.set_client_widget(s); s.im.connect('commit', lambda i, t: s.escribir(t)); k.connect('key-pressed', s._tecla); s.add_controller(k)
        r = Gtk.EventControllerScroll(flags=Gtk.EventControllerScrollFlags.BOTH_AXES); r.connect('scroll', s._rueda); s.add_controller(r); s.set_has_tooltip(True); s.connect('query-tooltip', s._ayuda)
        f = Gtk.EventControllerFocus(); f.connect('enter', lambda *_: s.im.focus_in()); f.connect('leave', lambda *_: s.im.focus_out()); s.add_controller(f)

    @property
    def sel(s): return s._sel
    @sel.setter
    def sel(s, v): s._sel, s.otras, s.celda = v, [], None          # elegir una figura olvida las otras elegidas y la celda

    def elegidas(s):
        """Figuras elegidas (la principal y las de Mayús+clic), en el orden de la diapositiva."""
        ids = {s.sel, *s.otras}; return [f for f in s.pag.dia.shapes if f.shape_id in ids] if s.sel is not None else []

    def geo(s):
        """(escala, x, y) de la diapositiva en el lienzo."""
        p = s.pag.pin; W, H = max(s.get_width(), 50), max(s.get_height(), 50); z = s.pag.ampliar
        if not z: k = max(min((W - 48) / p.ancho, (H - 48) / p.alto), .05); return k, (W - p.ancho * k) / 2, (H - p.alto * k) / 2
        k = z * 96 / 72; r = []
        for i, (V, t) in enumerate(((W, p.ancho * k), (H, p.alto * k))): sob = t + 48 - V; s.pan[i] = min(max(s.pan[i], 0), max(sob, 0)); r.append(24 - s.pan[i] if sob > 0 else (V - t) / 2)
        return k, *r

    def _rueda(s, c, dx, dy):
        if c.get_current_event_state() & MANDO: s.pag.zoom(-1 if dy > 0 else 1); return True
        if not s.pag.ampliar: return False
        u = 1 if c.get_unit() == Gdk.ScrollUnit.SURFACE else 50; s.pan[0] += dx * u; s.pan[1] += dy * u; s.queue_allocate(); s.queue_draw(); return True

    def usar(s, h):
        """Herramienta activa: None (elegir), 'texto', ('forma', tipo) o ('linea', tipo)."""
        s.terminar(); s.herr = h; s.nuevo = None
        if h: s.sel = None
        s.queue_draw(); s.grab_focus(); s.pag.sincronizar()

    def punto(s, x, y): k, ox, oy = s.geo(); return (x - ox) / k, (y - oy) / k

    def _recto(s, g):
        (a, b), (c, d) = s.nuevo; dx, dy = c - a, d - b
        if g.get_current_event_state() & Gdk.ModifierType.SHIFT_MASK:       # Mayús: cuadrado, círculo o línea recta
            if s.herr[0] == 'linea': q = round(math.atan2(dy, dx) / (math.pi / 4)) * math.pi / 4; n = math.hypot(dx, dy); dx, dy = n * math.cos(q), n * math.sin(q)
            else: n = max(abs(dx), abs(dy)); dx, dy = math.copysign(n, dx), math.copysign(n, dy)
            s.nuevo = (a, b), (a + dx, b + dy)

    def notas(s):
        k, ox, oy = s.geo(); return [(n, ox + n[2] * k, oy + n[3] * k) for n in L.notas(s.pag.dia)]
    def nota_en(s, x, y): return next((n for n, a, b in reversed(s.notas()) if a <= x <= a + 24 and b <= y <= b + 24), None)
    def _ayuda(s, w, x, y, tec, t):
        n = s.nota_en(x, y)
        if n: t.set_text(n[4])
        return bool(n)

    def do_measure(s, o, f): return 200, 500, -1, -1
    def do_size_allocate(s, w, h, b):
        if s.ed:
            f = s.figura(); c = s.zona(f) if f else None
            if c:
                k, ox, oy = s.geo(); m = s.marco
                if k != s.k_ed: s.k_ed = k; GLib.idle_add(s.vestir)
                an = max(int((c[2] - m['lIns'] - m['rIns']) * k), 40); s.ed.measure(Gtk.Orientation.HORIZONTAL, -1); s.ed.measure(Gtk.Orientation.VERTICAL, an); s.ed.allocate(an, 4000, -1, None); z = s.ed.get_iter_location(s.ed.get_buffer().get_end_iter()); al = z.y + z.height; alto = (c[3] - m['tIns'] - m['bIns']) * k; y = {'ctr': (alto - al) / 2, 'b': alto - al}.get(m['anchor'], 0)
                cx, cy = ox + (c[0] + c[2] / 2) * k, oy + (c[1] + c[3] / 2) * k; tx, ty = int(ox + (c[0] + m['lIns']) * k), int(oy + (c[1] + m['tIns']) * k + y)        # gira con su figura
                s.ed.allocate(an, max(al, 10), -1, Gsk.Transform().translate(P(cx, cy)).rotate(0 if es_tabla(f) else f.rotation or 0).translate(P(tx - cx, ty - cy)))

    def zona(s, f):
        """Caja en puntos donde se escribe: la de la figura o la de la celda elegida de su tabla."""
        if not es_tabla(f): return s.pag.pin.caja(f)
        xs, ys = s.pag.pin.rejilla(f); i, j = s.celda; c = f.table.cell(i, j); a, b = (c.span_width, c.span_height) if c.is_merge_origin else (1, 1); return xs[j], ys[i], xs[j + a] - xs[j], ys[i + b] - ys[i]

    def cuerpo(s, f):
        """txBody que se escribe: el de la figura o el de la celda elegida de su tabla."""
        return f.table.cell(*s.celda)._tc.get_or_add_txBody() if es_tabla(f) else f._element.find(qn('p:txBody'))

    def celda_en(s, f, px, py):
        """Celda de la tabla en el punto (px, py); la de origen si está unida a otra."""
        xs, ys = s.pag.pin.rejilla(f); i, j = (next((n for n in range(len(v) - 1) if q < v[n + 1]), len(v) - 2) for v, q in ((ys, py), (xs, px))); c = f.table.cell(i, j)._tc
        while c.get('hMerge') in ('1', 'true') or c.get('vMerge') in ('1', 'true'): i, j = (i, j - 1) if c.get('hMerge') in ('1', 'true') else (i - 1, j); c = f.table.cell(i, j)._tc
        return i, j

    def figura(s): return next((f for f in s.pag.dia.shapes if f.shape_id == s.sel), None) if s.sel is not None else None

    def do_snapshot(s, sn):
        s.pag.sincronizar(); k, ox, oy = s.geo(); p = s.pag.pin; b = Gsk.RoundedRect(); b.init_from_rect(R(ox, oy, p.ancho * k, p.alto * k), 0); n = rgba('000000'); n.alpha = .25; sn.append_outset_shadow(b, n, 0, 1, 1, 6)
        sn.save(); sn.translate(P(ox, oy)); sn.scale(k, k); p.hallados = s.pag.hallados
        try: p.dibujar(sn, s.pag.dia, s.sel if s.ed else None)
        finally: p.hallados = {}          # solo se resalta en el lienzo: no al presentar ni en el PDF
        sn.restore(); ac = acento('.pptx'); f = s.figura(); c = p.caja(f) if f else None
        for g in s.elegidas():
            q = p.caja(g)
            if not q: continue
            x, y, w, h = ox + q[0] * k, oy + q[1] * k, q[2] * k, q[3] * k; sn.save(); sn.translate(P(x + w / 2, y + h / 2)); sn.rotate(g.rotation or 0); sn.translate(P(-x - w / 2, -y - h / 2)); b.init_from_rect(R(x - 1, y - 1, w + 2, h + 2), 0); sn.append_border(b, [1.5] * 4, [ac] * 4); sn.restore()
        if c and es_tabla(f) and s.celda:
            x, y, w, h = s.zona(f); b.init_from_rect(R(ox + x * k, oy + y * k, w * k, h * k), 0); sn.append_border(b, [2] * 4, [ac] * 4)
        if c and not s.ed and not s.otras:
            l = s.asas(c)
            if len(l) == 9: q = Gsk.PathBuilder.new(); q.move_to(*l[1]); q.line_to(*l[8]); sn.append_stroke(q.to_path(), Gsk.Stroke.new(1.5), ac)       # tirador para girar
            for px, py in l: r = Gsk.RoundedRect(); r.init_from_rect(R(px - 5, py - 5, 10, 10), 5); sn.push_rounded_clip(r); sn.append_color(rgba('FFFFFF'), R(px - 5, py - 5, 10, 10)); sn.pop(); sn.append_border(r, [1.5] * 4, [ac] * 4)
        if not s.ed:
            for n, x, y in s.notas():
                q = Gsk.RoundedRect(); q.init_from_rect(R(x, y, 24, 24), 7); sn.push_rounded_clip(q); sn.append_color(rgba('FFD166'), R(x, y, 24, 24)); sn.pop(); i = Gtk.IconTheme.get_for_display(s.get_display()).lookup_icon('oficina-comentario-symbolic', None, 16, 1, Gtk.TextDirection.NONE, 0); sn.save(); sn.translate(P(x + 4, y + 4)); i.snapshot_symbolic(sn, 16, 16, [rgba('4A2213')]); sn.restore()
        if s.nuevo and s.herr:
            (a, e), (g, d) = s.nuevo; q = Gsk.PathBuilder.new()
            if s.herr[0] == 'linea': q.move_to(ox + a * k, oy + e * k); q.line_to(ox + g * k, oy + d * k); q = q.to_path()
            else: q = p.camino(s.herr[1] if s.herr != 'texto' else 'rect', None, ox + min(a, g) * k, oy + min(e, d) * k, max(abs(g - a) * k, 1), max(abs(d - e) * k, 1), None)
            sn.append_stroke(q, Gsk.Stroke.new(1.5), ac)
        for e, v in s.guia or (): sn.append_color(ac, R(ox + v * k, oy, 1, p.alto * k) if e == 'x' else R(ox, oy + v * k, p.ancho * k, 1))
        if s.ed: s.snapshot_child(s.ed, sn)

    def linea(s): f = s.figura(); return f if f is not None and f._element.tag == qn('p:cxnSp') else None
    def asas(s, c):
        k, ox, oy = s.geo()
        if s.linea(): return [(ox + a / PT * k, oy + b / PT * k) for a, b in L.puntas(s.linea())]
        f = s.figura(); cx, cy = ox + (c[0] + c[2] / 2) * k, oy + (c[1] + c[3] / 2) * k; l = [((a - .5) * c[2] * k, (b - .5) * c[3] * k) for a, b in ASAS]
        return [L.girado(cx + u, cy + v, cx, cy, f.rotation or 0) for u, v in l + ([(0, -c[3] * k / 2 - 22)] if girable(f) else [])]       # la novena gira la figura

    def _asa(s, x, y):
        f = s.figura(); c = s.pag.pin.caja(f) if f and not s.ed and not s.otras else None
        return next((i for i, (a, b) in enumerate(s.asas(c)) if abs(a - x) < 9 and abs(b - y) < 9), None) if c else None

    def en(s, x, y):
        k, ox, oy = s.geo(); X, Y = (x - ox) / k, (y - oy) / k
        for f in reversed(list(s.pag.dia.shapes)):
            c = s.pag.pin.caja(f); g = 6 / k; px, py = L.girado(X, Y, c[0] + c[2] / 2, c[1] + c[3] / 2, -(f.rotation or 0)) if c else (X, Y)
            if c and f._element.tag == qn('p:cxnSp'):
                (a, b), (d, e) = ((u / PT, v / PT) for u, v in L.puntas(f)); n = (d - a) ** 2 + (e - b) ** 2; t = min(max(((px - a) * (d - a) + (py - b) * (e - b)) / n, 0), 1) if n else 0
                if math.hypot(px - a - t * (d - a), py - b - t * (e - b)) <= g: return f
                continue
            if c and c[0] - g <= px <= c[0] + c[2] + g and c[1] - g <= py <= c[1] + c[3] + g and s.pag.pin.clase(f) not in ('dt', 'ftr', 'sldNum'): return f
        return None

    def _cursor(s, m, x, y):
        s.ult = x, y
        if s.herr: return s.set_cursor_from_name('text' if s.herr == 'texto' else 'crosshair')
        if s.nota_en(x, y): return s.set_cursor_from_name('pointer')
        if s.linea() and s._asa(x, y) is not None: return s.set_cursor_from_name('crosshair')
        a = s._asa(x, y)
        if a is None: return s.set_cursor_from_name('move' if s.en(x, y) else 'default')
        if a == 8: return s.set_cursor_from_name('grab')
        u, v = ASAS[a]; q = math.degrees(math.atan2(v - .5, u - .5)) + (s.figura().rotation or 0)       # la flecha sigue el giro de la figura
        s.set_cursor_from_name(('e', 'se', 's', 'sw', 'w', 'nw', 'n', 'ne')[round(q / 45) % 8] + '-resize')

    def _baja(s, g, x, y):
        if s.herr: p = s.punto(x, y); s.terminar(); s.nuevo = (p, p); s.ini = p; s.grab_focus(); return
        n = s.nota_en(x, y)
        if n and not s.ed: s.arr = None; return s.pag.comentar(n)
        a = s._asa(x, y); celda = s.ed and s.celda is not None; s.terminar(); s.grab_focus(); s.solo = None
        if a is None:
            f = s.en(x, y); ids = [s.sel, *s.otras] if s.sel is not None else []
            if f and ids and g and g.get_current_event_state() & Gdk.ModifierType.SHIFT_MASK:        # Mayús+clic: agrega o quita de las elegidas
                ids.remove(f.shape_id) if f.shape_id in ids else ids.append(f.shape_id); s.sel = ids[-1] if ids else None; s.otras = ids[:-1]
            elif f and f.shape_id in ids and len(ids) > 1: ids.remove(f.shape_id); s.sel = f.shape_id; s.otras = ids; s.solo = f.shape_id       # se arrastran juntas; un clic solo la deja sola
            elif not f or f.shape_id != s.sel: s.sel = f.shape_id if f else None
        f = s.figura(); s.arr = (a, s.pag.pin.caja(f), s.pag.pin.caja(f)) if f else None; s.pts = L.puntas(f) if s.linea() else None; s.ini_p = (x, y); s.cajas = [(q, s.pag.pin.caja(q)) for q in s.elegidas() if q.shape_id != s.sel]
        if es_tabla(f) and a is None:
            s.celda = s.celda_en(f, *s.punto(x, y))
            if celda: s.arr = None; GLib.idle_add(lambda: s.escribir() and False)         # escribiendo en una tabla, un clic pasa a otra celda
        if f and s.pag.brocha: s.arr = None; s.pag.aplicar_brocha()
        s.queue_draw()

    def _mueve(s, g, dx, dy):
        if s.nuevo: k = s.geo()[0]; s.nuevo = (s.ini, (s.ini[0] + dx / k, s.ini[1] + dy / k)); s._recto(g) if s.herr != 'texto' else None; s.queue_draw(); return
        if s.arr and s.pts and s.arr[0] is not None:
            k = s.geo()[0]; i = s.arr[0]; p = list(s.pts); otra = p[1 - i]; q = (p[i][0] + dx / k * PT, p[i][1] + dy / k * PT)
            if g.get_current_event_state() & Gdk.ModifierType.SHIFT_MASK: a = round(math.atan2(q[1] - otra[1], q[0] - otra[0]) / (math.pi / 4)) * math.pi / 4; n = math.hypot(q[0] - otra[0], q[1] - otra[1]); q = (otra[0] + n * math.cos(a), otra[1] + n * math.sin(a))
            if s.arr[1] == s.arr[2]: s.pag.antes()
            p[i] = q; L.poner_puntas(s.figura(), *p); s.arr = (i, s.arr[1], (*p[0], *p[1])); s.queue_draw(); return
        if not s.arr or not s.arr[1] or (abs(dx) + abs(dy) < 5 and s.arr[1] == s.arr[2]): return
        k = s.geo()[0]; a, (x, y, w, h), _ = s.arr; f = s.figura(); p = s.pag.pin; s.guia = []
        if a == 8:          # girar: el ángulo del puntero visto desde el centro; con Mayús, de 15 en 15 grados
            px, py = s.punto(s.ini_p[0] + dx, s.ini_p[1] + dy); q = math.degrees(math.atan2(px - x - w / 2, y + h / 2 - py)); q = round(q / 15) * 15 if g and g.get_current_event_state() & Gdk.ModifierType.SHIFT_MASK else round(q)
            if s.arr[1] == s.arr[2]: s.pag.antes(); s.poner(f, x, y, w, h)
            f.rotation = q; s.arr = (a, s.arr[1], ('giro', q)); s.queue_draw(); return
        dx, dy = dx / k, dy / k
        if a is not None: dx, dy = L.girado(dx, dy, 0, 0, -(f.rotation or 0))          # al marco de la figura girada
        if a is None:
            x, y = x + dx, y + dy
            for e, v, t, tot in (('x', x, w, p.ancho), ('y', y, h, p.alto)):
                if abs(v + t / 2 - tot / 2) < 5 / k:
                    s.guia.append((e, tot / 2))
                    if e == 'x': x = tot / 2 - t / 2
                    else: y = tot / 2 - t / 2
        else:
            if a in (0, 3, 5): dx = min(dx, w - 10); x += dx; w -= dx
            elif a in (2, 4, 7): w = max(w + dx, 10)
            if a in (0, 1, 2): dy = min(dy, h - 10); y += dy; h -= dy
            elif a in (5, 6, 7): h = max(h + dy, 10)
            o = s.arr[1]
            if f._element.tag == qn('p:pic') and a in (0, 2, 5, 7) and o[2]:      # las fotos conservan su proporción desde las esquinas
                n = w * o[3] / o[2]; y = y + h - n if a in (0, 2) else y; h = n
            if f.rotation: cx, cy = L.girado(x + w / 2, y + h / 2, o[0] + o[2] / 2, o[1] + o[3] / 2, f.rotation); x, y = cx - w / 2, cy - h / 2       # el lado contrario al tirador no se mueve
        if s.arr[1] == s.arr[2]: s.pag.antes()
        s.poner(f, x, y, w, h); s.arr = (a, s.arr[1], (x, y, w, h)); s.queue_draw()
        for q, c in s.cajas if a is None else (): s.poner(q, c[0] + x - s.arr[1][0], c[1] + y - s.arr[1][1], c[2], c[3])

    @staticmethod
    def poner(f, x, y, w, h):
        if es_tabla(f) and f.width and f.height:            # la tabla se estira con sus columnas y filas
            for l, n, v in ((f.table.columns, 'width', w * PT / f.width), (f.table.rows, 'height', h * PT / f.height)):
                for c in l if abs(v - 1) > 1e-6 else (): setattr(c, n, Emu(int(getattr(c, n) * v)))
        f.left, f.top, f.width, f.height = (Emu(int(v * PT)) for v in (x, y, w, h))

    def _sube(s, g, dx, dy):
        if s.nuevo: (a, b), h = s.nuevo, s.herr; s.nuevo = s.herr = None; s.pag.crear_figura(h, a, b); return
        if s.arr and s.arr[1] != s.arr[2]: s.pag.despues()
        elif s.solo is not None and s.arr: s.sel = s.solo
        s.arr, s.guia, s.solo = None, None, None; s.queue_draw()

    def _tecla(s, c, k, cod, m):
        n = (Gdk.keyval_name(k) or '').replace('KP_', ''); f = s.figura(); C = m & MANDO
        if n in ('Delete', 'BackSpace') and f: s.pag.quitar_figura(); return True
        if n == 'Escape' and (s.herr or s.pag.brocha): s.pag.brocha = None; s.usar(None); return True
        if n == 'Escape': s.sel = None; s.queue_draw(); return True
        if n in ('Return', 'Enter', 'F2') and f: s.escribir(); return True
        d = {'Up': (0, -1), 'Down': (0, 1), 'Left': (-1, 0), 'Right': (1, 0)}.get(n)
        if d and f:
            q = 1 if C else 8; s.pag.antes()
            for g in s.elegidas(): x, y, w, h = s.pag.pin.caja(g); s.poner(g, x + d[0] * q, y + d[1] * q, w, h)
            s.pag.despues(); return True
        if d or n in ('Page_Up', 'Page_Down'): s.pag.ir(s.pag.i + (1 if n in ('Page_Down', 'Down', 'Right') else -1)); return True
        if n in ('Tab', 'ISO_Left_Tab') and not C:
            l = [f.shape_id for f in s.pag.dia.shapes if s.pag.pin.clase(f) not in ('dt', 'ftr', 'sldNum')]
            if l: i = l.index(s.sel) if s.sel in l else -1; s.sel = l[(i + (1 if n == 'Tab' else -1)) % len(l)]; s.queue_draw()
            return True
        return False

    # ----- escribir texto -----
    def escribir(s, t=None):
        f = s.figura(); tb = es_tabla(f)
        if s.ed or not f or not (tb or f.has_text_frame) or not s.pag.pin.caja(f): return
        pin, dia = s.pag.pin, s.pag.dia; te = pin.tema(dia)
        if tb:          # en una tabla se escribe en la celda elegida, con las medidas con que se dibuja
            n, m = len(f.table.rows), len(f.table.columns); s.celda = tuple(min(v, z - 1) for v, z in zip(s.celda or (0, 0), (n, m))); pin.celda = s.celda; ps = s.cuerpo(f).findall(qn('a:p'))
            s.marco = {'lIns': 7.2, 'rIns': 7.2, 'tIns': 3.6, 'bIns': 3.6, 'anchor': 't', 'k': 1}; e = pin.efectivo(Falso(f), te, s.pag.p.slides[0], ps[0], ps[0].find(qn('a:r'))); tc = f.table.cell(*s.celda)._tc; bl = pin.titulos(f, s.celda[0], tc); c = rgba('FFFFFF') if bl else e.get('color') or rgba('000000')
            if bl and tc.find('.//' + qn('a:rPr') + '[@b]') is None: e['b'] = True
        else:
            if f._element.find(qn('p:txBody')) is None: f.text_frame
            s.marco = pin.marco(f, dia); pin.ajustar(f, te, dia, pin.caja(f), s.marco); ps = f._element.find(qn('p:txBody')).findall(qn('a:p')); e = pin.efectivo(f, te, dia, ps[0], ps[0].find(qn('a:r'))); c = e.get('color') or te.color(etree.fromstring('<a xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:schemeClr val="tx1"/></a>')) or rgba('000000')
        s.ed = Gtk.TextView(wrap_mode=Gtk.WrapMode.WORD_CHAR, accepts_tab=False); s.ed.add_css_class('texto-diapositiva'); b = s.ed.get_buffer(); b.set_enable_undo(False); b.set_text('\n'.join(texto_p(p) for p in ps)); b.set_enable_undo(True)
        css = Gtk.CssProvider(); s.ed.get_style_context().add_provider(css, 800); ed = s.ed; s.k_ed = s.geo()[0]
        def vestir():
            if s.ed is not ed: return False
            q = pin.fuente(e, s.marco['k'] * s.geo()[0]); ed.set_left_margin(int(e['marL'] * s.geo()[0]))
            css.load_from_string('textview { font-family: %s; font-size: %.2fpx; font-weight: %d; font-style: %s; color: %s; caret-color: %s; }' % (', '.join(x.strip() if x.strip() in ('Sans', 'Serif') else '"%s"' % x.strip() for x in (q.get_family() or 'Sans').split(',')), q.get_size() / Pango.SCALE, 700 if e.get('b') else 400, 'italic' if e.get('i') else 'normal', c.to_string(), c.to_string())); ly = ed.create_pango_layout('A'); ly.set_font_description(q); ls = e.get('lnSpc', ('', 0))
            g = int(max((ls[1] / 100000 if ls[0] == 'spcPct' else 1) - s.marco.get('red', 0) - 1, 0) * ly.get_line(0).get_height() / Pango.SCALE); ed.set_pixels_above_lines(g); ed.set_pixels_inside_wrap(g); s.reacomodar(); return False       # el interlineado, igual que al dibujar
        s.vestir = vestir; vestir()
        s.ed.set_justification({'ctr': Gtk.Justification.CENTER, 'r': Gtk.Justification.RIGHT}.get(e['algn'], Gtk.Justification.LEFT)); s.ed.set_parent(s); b.connect('changed', lambda b: (s.reacomodar(), setattr(s.pag, 'modificado', True)))
        k = Gtk.EventControllerKey(propagation_phase=Gtk.PropagationPhase.CAPTURE); k.connect('key-pressed', lambda c, k, q, m: (s.terminar(), s.grab_focus(), True)[2] if k == Gdk.KEY_Escape else (s.otra_celda(-1 if k == Gdk.KEY_ISO_Left_Tab or m & Gdk.ModifierType.SHIFT_MASK else 1), True)[1] if tb and k in (Gdk.KEY_Tab, Gdk.KEY_ISO_Left_Tab) else False); s.ed.add_controller(k)
        if t: b.set_text(t) if not ''.join(texto_p(p) for p in ps).strip() else b.insert(b.get_end_iter(), t)
        s.orto_ed = revisor.Subrayado(s.pag, s.ed); b.place_cursor(b.get_end_iter()); s.ed.grab_focus(); s.queue_allocate(); s.queue_draw()

    def reacomodar(s):          # GtkTextView mide bien su alto hasta después de validar las líneas
        f = lambda: (s.ed.queue_resize() if s.ed else None) and False; f(); GLib.timeout_add(40, f)

    def terminar(s):
        s.pag.orador.guardar()
        if not s.ed: return
        e, s.ed = s.ed, None; s.pag.pin.celda = None; b = e.get_buffer(); t = b.get_text(*b.get_bounds(), False); f = s.figura(); e.unparent(); q = s.cuerpo(f) if f else None
        if f and t != '\n'.join(texto_p(p) for p in q.findall(qn('a:p'))):
            s.pag.antes(); poner_texto(q, t)
            if es_tabla(f): s.pag.crecer(f)
            s.pag.despues()
        s.queue_draw()

    def otra_celda(s, d):
        """Pasa a escribir en la celda siguiente (d=1) o anterior (d=-1), sin las tapadas por una unión."""
        s.terminar(); f = s.figura(); m = len(f.table.columns); n = len(f.table.rows) * m; i = s.celda[0] * m + s.celda[1]
        for _ in range(n):
            i = (i + d) % n
            if not f.table.cell(*divmod(i, m)).is_spanned: break
        s.celda = divmod(i, m); s.escribir()


class Diapositivas(Pagina):
    ext, nombre, icono = '.pptx', 'Presentación', 'oficina-presentar-symbolic'

    def __init__(s, ruta=None):
        super().__init__(); s.p = pptx.Presentation(ruta) if ruta else nueva(); s.i = 0; s.hechos, s.deshechos, s._antes = [], [], None
        s.busca_op = {'mayus': False, 'palabra': False}; s.cuantos = (0, 0); s.hallados = {}; s._aqui = None; s.presentando = None
        if not len(s.p.slides): s.p.slides.add_slide(s.p.slide_layouts[min(6, len(s.p.slide_layouts) - 1)])
        s.pin = Pintor(s.p, s); s.lista = Gtk.ListBox(selection_mode=Gtk.SelectionMode.SINGLE); s.lista.add_css_class('diapositivas'); s.lista.connect('row-selected', s._elige); s.lz = Lienzo(s)
        m = Gio.Menu(); ac = Gio.SimpleActionGroup(); a = Gio.SimpleAction.new('nueva', GLib.VariantType('i')); a.connect('activate', lambda a, v: s.agregar(v.get_int32())); ac.add_action(a); s.insert_action_group('dia', ac)
        s.orto = ortografia.Corrector(ortografia.del_equipo())
        for n, f in {'revisar-ortografia': lambda: revisor.abrir(s), 'agregar': lambda: s.agregar(), 'duplicar': s.duplicar, 'subir': lambda: s.mover(-1), 'bajar': lambda: s.mover(1), 'quitar': s.quitar, 'texto': lambda: s.lz.usar('texto'), 'tabla': lambda: s.insertar_tabla(),
                     'imagen': lambda: s.pedir_imagen(), 'notas': lambda: s.ver_notas(), 'presentador': lambda: s.presentador(), 'desde-inicio': lambda: s.presentar(0), 'reemplazar': lambda: s.get_root().abrir_busqueda(True), 'comentar': lambda: GLib.timeout_add(150, lambda: s.comentar() and False)}.items():
            a = Gio.SimpleAction.new(n, None); a.connect('activate', lambda *_, f=f: (f(), s.sincronizar())); ac.add_action(a)
        for n, f in {'menu': s._menu, 'alinear': s.alinear}.items():
            a = Gio.SimpleAction.new(n, GLib.VariantType('s')); a.connect('activate', lambda _, v, f=f: (f(v.get_string()), s.sincronizar())); ac.add_action(a)
        for i, l in enumerate(s.p.slide_layouts): m.append(l.name or 'Diseño %d' % (i + 1), 'dia.nueva(%d)' % i)
        pie = caja(boton('oficina-subir-symbolic', 'Subir diapositiva', lambda: s.mover(-1)), boton('oficina-bajar-symbolic', 'Bajar diapositiva', lambda: s.mover(1)), boton('oficina-duplicar-symbolic', 'Duplicar diapositiva', lambda: s.duplicar()), boton('oficina-quitar-symbolic', 'Quitar diapositiva', s.quitar), esp=0, halign=Gtk.Align.CENTER); pie.add_css_class('pie'); s.ampliar = None; s.brocha = None; s.rh, s.rv = ReglaLienzo(s), ReglaLienzo(s, True); s.rh.set_margin_start(20); s.orador = PanelNotas(s)
        s.sw = Gtk.ScrolledWindow(child=s.lista, vexpand=True, hscrollbar_policy=Gtk.PolicyType.NEVER, width_request=190); c = caja(caja(s.sw, pie, vertical=True, esp=0), s._con_notas(caja(s.rh, caja(s.rv, s.lz, esp=0, vexpand=True), vertical=True, esp=0, hexpand=True)), esp=0, vexpand=True); c.add_css_class('escritorio'); s.rehacer_lista(); s.con_barra(c, tarjeta=lambda b: b)
        k = Gtk.EventControllerKey(); k.connect('key-pressed', lambda c, k, *_: k in (Gdk.KEY_Delete, Gdk.KEY_BackSpace) and (s.quitar(), True)[1]); s.lista.add_controller(k)

    def _con_notas(s, lienzo):
        """El lienzo con las notas del orador debajo; el borde entre los dos se arrastra. Se ven de entrada si el archivo ya trae notas."""
        s.orador.set_visible(any(L.leer_orador(d).strip() for d in s.p.slides))
        return Gtk.Paned(orientation=Gtk.Orientation.VERTICAL, start_child=lienzo, end_child=s.orador, resize_end_child=False, shrink_end_child=False, shrink_start_child=False, hexpand=True)

    def ver_notas(s, v=None):
        """Muestra u oculta el panel de notas del orador; al mostrarlo a mano, deja el cursor ahí."""
        s.lz.terminar()
        s.orador.set_visible(not s.orador.get_visible() if v is None else v)
        if v is None: (s.orador.v if s.orador.get_visible() else s.lz).grab_focus()
        s.sincronizar()

    @property
    def dia(s): return s.p.slides[s.i]
    @property
    def ids(s): return s.p.slides._sldIdLst

    def rehacer_lista(s):
        s._g = True
        while (r := s.lista.get_first_child()): s.lista.remove(r)
        for i, d in enumerate(s.p.slides):
            n = Gtk.Label(label=str(i + 1), yalign=0, width_chars=2); n.add_css_class('caption'); n.add_css_class('dim-label'); r = Gtk.ListBoxRow(child=caja(n, Mini(s, d), esp=3)); r.update_property([Gtk.AccessibleProperty.LABEL], ['Diapositiva %d' % (i + 1)]); s.lista.append(r)
        s._g = False; s.i = min(s.i, len(s.p.slides) - 1); s.lista.select_row(s.lista.get_row_at_index(s.i)); s.lz.queue_draw(); s.orador.cargar()

    def _elige(s, l, r):
        if s._g or r is None: return
        if r.get_index() != s.i: s.lz.terminar(); s.i = r.get_index(); s.lz.sel = None; s.orador.cargar()
        s.lz.queue_draw()

    def ir(s, i):
        if 0 <= i < len(s.p.slides): s.lista.select_row(s.lista.get_row_at_index(i)); r = s.lista.get_row_at_index(i); a = s.sw.get_vadjustment(); ok, b = r.compute_bounds(s.lista); a.clamp_page(b.get_y(), b.get_y() + b.get_height()) if ok else None

    # ----- deshacer: copia de las diapositivas tocadas y del orden -----
    def foto(s, ds=None): return [(x.get(qn('r:id')), s.p.part.related_part(x.get(qn('r:id'))), x.get('id')) for x in s.ids], [L.foto(d) for d in ds or [s.dia]], s.i

    def antes(s, todas=False):
        """Foto antes de un cambio; `todas` puede ser la lista de las diapositivas que se van a tocar."""
        s._ds = todas if isinstance(todas, list) else list(s.p.slides) if todas else [s.dia]; s._antes = s.foto(s._ds)

    def despues(s, orden=False):
        s.hechos.append((s._antes, s.foto(s._ds), s.i)); s.deshechos.clear(); s._antes = None; s.pin.temas.clear(); s.hallados = {}; s.tocado(orden)

    def tocado(s, orden=False): s.modificado = True; s.rehacer_lista() if orden else s.refrescar()

    def refrescar(s):
        s.lz.queue_draw(); s.orador.cargar(); r = s.lista.get_row_at_index(s.i)
        if r: r.get_child().get_last_child().queue_draw()

    def _poner(s, f, i):
        orden, fs, _ = f; l = s.ids
        for e in list(l): l.remove(e)
        for rid, parte, n in orden:
            if rid not in s.p.part.rels or s.p.part.rels[rid].target_part is not parte: rid = s.p.part.relate_to(parte, RT.SLIDE)
            e = etree.SubElement(l, qn('p:sldId')); e.set('id', n); e.set(qn('r:id'), rid)
        for x in fs: L.revelar(x)
        s.pin.temas.clear(); s.hallados = {}; s.i = min(i, len(l) - 1); s.lz.sel = None; s.modificado = True; s.rehacer_lista()

    def deshacer(s):
        if s.lz.ed: s.lz.ed.get_buffer().undo() if s.lz.ed.get_buffer().get_can_undo() else s.lz.terminar(); return True
        if s.orador.deshacer(): return True
        if not s.hechos: return False
        g = s.hechos.pop(); s.deshechos.append(g); s._poner(g[0], g[0][2]); return True

    def rehacer(s):
        if s.lz.ed: s.lz.ed.get_buffer().redo(); return True
        if s.orador.rehacer(): return True
        if not s.deshechos: return False
        g = s.deshechos.pop(); s.hechos.append(g); s._poner(g[1], g[2]); return True

    # ----- diapositivas -----
    def agregar(s, dis=None):
        s.lz.terminar(); s.antes(); ds = list(s.p.slide_layouts)
        if dis is None:
            act = next((i for i, l in enumerate(ds) if l == s.dia.slide_layout), 0); dis = act if act else min(1, len(ds) - 1)
        s._junto(s.p.slides.add_slide(ds[dis]))

    def duplicar(s): s.lz.terminar(); s.antes(); s._junto(L.duplicar(s.p, s.dia))

    def _junto(s, n):
        """Pasa la diapositiva nueva n, que quedó al final, después de la actual."""
        l = s.ids; e = l[-1]; l.remove(e); s.i += 1; l.insert(s.i, e); s.lz.sel = None
        if L.hay_numeros(s.p) and not L.numeros(n): L.poner_numero(n, s.i + 1)         # con números en las demás, también lleva el suyo
        s.despues(True); GLib.idle_add(lambda: s.ir(s.i) and False)

    def quitar(s):
        if len(s.p.slides) < 2: return s.avisar('Es la única diapositiva')
        s.lz.terminar(); s.antes(); s.ids.remove(s.ids[s.i]); s.i = min(s.i, len(s.ids) - 1); s.lz.sel = None; s.despues(True)

    def mover(s, d):
        j = s.i + d
        if not 0 <= j < len(s.ids): return
        s.lz.terminar(); s.antes(); e = s.ids[s.i]; s.ids.remove(e); s.ids.insert(j, e); s.i = j; s.despues(True)

    def disenar(s, l): s.lz.terminar(); s.antes(); L.poner_diseno(s.dia, l); s.dia.__dict__.pop('shapes', None); s.dia.__dict__.pop('placeholders', None); s.lz.sel = None; s.despues()
    def tematizar(s, n): s.lz.terminar(); s.antes(); L.poner_tema(s.dia.slide_layout.slide_master, n); s.despues(True)
    def transicion(s, n, todas=False):
        s.lz.terminar(); s.antes(todas)
        for d in s._ds: L.poner_trans(d, n)
        s.despues()

    def _ver_diseno(s, l):
        def f(w, sn, W, H):
            t = s.pin.tema(l); k = W / s.pin.ancho; c = w.get_color(); sn.append_color(t.color(etree.fromstring('<a xmlns:a="%s"><a:schemeClr val="bg1"/></a>' % L.A)) or rgba('FFFFFF'), R(0, 0, W, H)); q = Gsk.RoundedRect(); c.alpha = .2; q.init_from_rect(R(0, 0, W, H), 0); sn.append_border(q, [1] * 4, [c] * 4); tx = t.color(etree.fromstring('<a xmlns:a="%s"><a:schemeClr val="tx1"/></a>' % L.A)) or rgba('000000')
            for p in l.placeholders:
                b = s.pin.caja(p); n = s.pin.clase(p); h = tx.copy(); h.alpha = .45 if n == 'title' else .16
                if b and n not in ('dt', 'ftr', 'sldNum'): sn.append_color(h, R(*(v * k for v in ((b[0], b[1] + b[3] * .3, b[2], b[3] * .4) if n == 'title' else b))))
        return f

    # ----- zoom, brocha y comentarios -----
    def zoom(s, d):
        if d == 0: return s.poner_zoom(None)
        k = s.ampliar or s.lz.geo()[0] * 72 / 96; s.poner_zoom(min(max(round((k + d * .1) * 10) / 10, .2), 4))
    def poner_zoom(s, z): s.ampliar = z; s.lz.queue_allocate(); s.lz.queue_draw(); s.sincronizar()

    def tomar_formato(s):
        if s.brocha: s.brocha = None; return
        f = s.lz.figura()
        if f is None: return s.avisar('Elige primero la figura con el formato que quieres copiar')
        s.lz.terminar(); pr = f._element.find(qn('p:spPr')); g = lambda e, n: copy.deepcopy(e.find(n)) if e is not None and e.find(n) is not None else None
        r = f._element.find('.//' + qn('a:rPr')); s.brocha = {'pr': [copy.deepcopy(h) for h in pr if etree.QName(h).localname in ('solidFill', 'gradFill', 'noFill', 'ln')] if pr is not None else [], 'est': g(f._element, qn('p:style')), 'r': copy.deepcopy(r) if r is not None else None, 'ph': f.is_placeholder}; s.avisar('Haz clic en la figura que tendrá este formato')

    def aplicar_brocha(s):
        b, s.brocha = s.brocha, None; f = s.lz.figura(); pr = f._element.find(qn('p:spPr')) if f is not None else None
        if pr is None: return s.sincronizar()
        s.antes(); orden = ('xfrm', 'custGeom', 'prstGeom', 'noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill', 'ln')
        if not b['ph'] and f._element.tag != qn('p:pic'):
            for h in list(pr):
                if etree.QName(h).localname in orden[3:]: pr.remove(h)
            for h in b['pr']: i = next((i for i, x in enumerate(pr) if etree.QName(x).localname not in orden or orden.index(etree.QName(x).localname) > orden.index(etree.QName(h).localname)), len(pr)); pr.insert(i, copy.deepcopy(h))
            v = f._element.find(qn('p:style'))
            if b['est'] is not None and v is not None: f._element.replace(v, copy.deepcopy(b['est']))
        if b['r'] is not None and f.has_text_frame:
            for r in f._element.iter(qn('a:r')):
                v = r.find(qn('a:rPr')); r.remove(v) if v is not None else None; r.insert(0, copy.deepcopy(b['r']))
        s.despues()

    def comentar(s, n=None):
        s.lz.terminar(); k, ox, oy = s.lz.geo(); f = s.lz.figura(); c = s.pin.caja(f) if f is not None else None; x, y = (n[2], n[3]) if n else (min(c[0] + c[2], s.pin.ancho - 30), max(c[1] - 10, 5)) if c else (20 + 34 * len(L.notas(s.dia)), 16)
        def al(t):
            if not t and not n: return
            s.antes(); L.cambiar_nota(s.dia, n[0], n[1], t) if n else L.agregar_nota(s.p, s.dia, x, y, t); s.despues()
        s.p_nota = nota_flotante(s.lz, (ox + x * k, oy + y * k, 24, 24), 'Comentario', n[4] if n else '', al, s.lz.grab_focus)

    # ----- figuras -----
    def crear_figura(s, h, a, b):
        """Crea lo que se dibujó de `a` a `b` (puntos); un clic sin arrastrar usa un tamaño normal."""
        x, y, w, t = min(a[0], b[0]), min(a[1], b[1]), abs(a[0] - b[0]), abs(a[1] - b[1]); chico = max(w, t) < 8; s.antes(); sh = s.dia.shapes; E = lambda v: int(v * PT)
        if h == 'texto':
            if chico: w, t = 260, 36
            f = sh.add_textbox(E(x), E(y), E(max(w, 60)), E(max(t, 30))); f.text_frame.word_wrap = True; f.text_frame.paragraphs[0].font.size = Pt(18)
        elif h[0] == 'forma':
            if chico: w = t = 120; w = 180 if h[1] in ('rect', 'roundRect', 'rightArrow', 'leftArrow', 'wedgeRectCallout') else w
            from pptx.enum.shapes import MSO_SHAPE; f = sh.add_shape(next(m for m in MSO_SHAPE if m.xml_value == h[1]), E(x), E(y), E(max(w, 4)), E(max(t, 4)))
        else:
            if chico: b = (a[0] + 180, a[1])
            from pptx.enum.shapes import MSO_CONNECTOR; f = sh.add_connector(MSO_CONNECTOR.STRAIGHT, *(E(v) for v in (*a, *b))); f.line.width = Pt(2); f.line.color.theme_color = MSO_THEME_COLOR.ACCENT_1
            if h[1] == 'flecha': etree.SubElement(f.line._get_or_add_ln(), qn('a:tailEnd')).set('type', 'triangle')
        s.despues(); s.lz.sel = f.shape_id; s.lz.grab_focus(); s.lz.queue_draw()
        if h == 'texto': s.lz.escribir()

    def pintar(s, que, c):
        """Color del relleno o del borde de la figura; None lo quita."""
        s.lz.terminar(); f = s.lz.figura()
        if f is None: return
        s.antes(); q = f.fill if que == 'fill' else f.line.fill
        if c: q.solid(); q.fore_color.rgb = RGBColor.from_string(c)
        else: q.background()
        s.despues()
    def grosor(s, g): s.lz.terminar(); f = s.lz.figura(); s.antes(); f.line.width = Pt(g); s.despues()

    def orden_figura(s, n):
        f = s.lz.figura()
        if f is None: return s.avisar('Elige primero una figura')
        s.lz.terminar(); e = f._element; t = e.getparent(); s.antes()
        if n == 'copia':
            c = copy.deepcopy(e); t.insert(t.index(e) + 1, c); i = max(int(x.get('id', 0)) for x in t.iter(qn('p:cNvPr'))) + 1
            for j, x in enumerate(c.iter(qn('p:cNvPr'))): x.set('id', str(i + j))          # las figuras de un grupo también llevan id nuevo
            s.dia.__dict__.pop('shapes', None); s.lz.sel = i; g = s.lz.figura(); s.lz.poner(g, *(v + d for v, d in zip(s.pin.caja(f), (14, 14, 0, 0))))
        else:
            t.remove(e); k = [i for i, x in enumerate(t) if x.tag in (qn('p:sp'), qn('p:pic'), qn('p:cxnSp'), qn('p:grpSp'), qn('p:graphicFrame'))]; t.insert((k[-1] + 1 if n == 'frente' else k[0]) if k else len(t), e)
        s.despues()

    def agregar_texto(s):
        s.lz.terminar(); s.antes(); W, H = s.p.slide_width, s.p.slide_height; f = s.dia.shapes.add_textbox(int(W * .3), int(H * .42), int(W * .4), int(H * .12)); f.text_frame.word_wrap = True; f.text_frame.paragraphs[0].font.size = Pt(24); s.despues(); s.lz.sel = f.shape_id; s.lz.grab_focus(); s.lz.escribir()

    def insertar_imagen(s, ruta):
        s.lz.terminar(); s.antes()
        try: f = s.dia.shapes.add_picture(ruta, 0, 0)
        except Exception: s._antes = None; return s.avisar('Esa imagen no se puede usar (prueba con PNG o JPG)')
        W, H = s.p.slide_width, s.p.slide_height; k = min(W * .7 / f.width, H * .7 / f.height, 1); f.width, f.height = int(f.width * k), int(f.height * k); f.left, f.top = (W - f.width) // 2, (H - f.height) // 2; s.despues(); s.lz.sel = f.shape_id; s.lz.grab_focus()

    def quitar_figura(s):
        l = s.lz.elegidas()
        if l: s.antes(); [f._element.getparent().remove(f._element) for f in l]; s.lz.sel = None; s.despues()

    # ----- girar, alinear y agrupar -----
    def girar(s, g):
        """Gira g grados las figuras elegidas; 0 las endereza."""
        s.lz.terminar(); l = [f for f in s.lz.elegidas() if f._element.tag != qn('p:graphicFrame') and s.pin.caja(f)]
        if not l: return s.avisar('Elige primero una figura, imagen o cuadro de texto')
        s.antes(); [L.girar(f, g) for f in l]; s.despues()

    def alinear_figuras(s, modo):
        s.lz.terminar(); l = [f for f in s.lz.elegidas() if s.pin.caja(f)]
        if not l: return s.avisar('Elige primero una figura')
        s.antes(); L.acomodar(l, modo, s.p.slide_width, s.p.slide_height); s.despues()

    def agrupar(s):
        s.lz.terminar(); l = s.lz.elegidas()
        if len(l) < 2: return s.avisar('Elige dos o más figuras con Mayús+clic')
        if any(f.is_placeholder for f in l): return s.avisar('El título y los cuadros del diseño no se pueden agrupar')
        s.antes(); s.lz.sel = L.agrupar(s.dia, l); s.despues()

    def desagrupar(s):
        s.lz.terminar(); f = s.lz.figura()
        if f is None or f._element.tag != qn('p:grpSp'): return s.avisar('Elige primero un grupo')
        s.antes(); ids = L.desagrupar(s.dia, f); s.lz.sel = ids[-1] if ids else None; s.lz.otras = ids[:-1]; s.despues()

    # ----- tablas -----
    def insertar_tabla(s, filas=3, cols=3):
        s.lz.terminar(); s.antes(); W, H = s.p.slide_width, s.p.slide_height; w, h = min(cols * 120 * PT, int(W * .9)), filas * 32 * PT
        f = s.dia.shapes.add_table(filas, cols, (W - w) // 2, max((H - h) // 2, 0), w, h); s.despues(); s.lz.sel = f.shape_id; s.lz.celda = (0, 0); s.lz.grab_focus()

    def cambiar_tabla(s, eje, d):
        """Agrega una fila o columna ('f' o 'c') antes (d=0) o después (d=1) de la celda elegida, o quita la suya (d=-1)."""
        s.lz.terminar(); f = s.lz.figura()
        if not es_tabla(f): return s.avisar('Elige primero una tabla')
        if L.unidas(f): return s.avisar('Esta tabla tiene celdas unidas; no se le pueden agregar ni quitar filas o columnas')
        n = len(f.table.rows if eje == 'f' else f.table.columns); c = list(s.lz.celda or (0, 0)); k = eje == 'c'
        if d < 0 and n < 2: return s.avisar('La tabla necesita al menos una ' + ('columna' if k else 'fila'))
        s.antes(); L.sacar(f, eje, c[k]) if d < 0 else L.meter(f, eje, c[k], d); c[k] = min(c[k], n - 2) if d < 0 else c[k] + d; s.despues(); s.lz.celda = tuple(c)

    def crecer(s, f, dia=None):
        """Agranda las filas de la tabla cuyo texto ya no cabe."""
        t = s.pin.tema(dia or s.dia); xs, _ = s.pin.rejilla(f); r0 = s.p.slides[0]; cambio = False
        for r in f.table.rows:
            h = max((s.pin.componer(c._tc.find(qn('a:txBody')), Falso(f), t, r0, xs[j + 1] - xs[j] - 14)[1] + 7.2 for j, c in enumerate(r.cells) if not c.is_spanned and c._tc.find(qn('a:txBody')) is not None), default=0)
            if h * PT > r.height: r.height = Emu(int(h * PT)); cambio = True
        if cambio: f.height = sum(r.height for r in f.table.rows)

    # ----- números -----
    def numerar(s):
        """Pone o quita el número en todas las diapositivas."""
        s.lz.terminar(); s.antes(True); L.numerar(s.p, not L.hay_numeros(s.p)); s.despues(True)

    def con_texto(s, fr=None, fp=None):
        """Aplica fr(rPr) a todos los trozos y fp(párrafo) a todos los párrafos de la figura elegida."""
        s.lz.terminar(); f = s.lz.figura()
        if not f or not f.has_text_frame: return s.avisar('Elige primero un cuadro de texto')
        s.antes()
        for p in f.text_frame.paragraphs:
            if fp: fp(p)
            if fr:
                for r in p.runs: fr(r.font)
                q = p._p.find(qn('a:endParaRPr'))
                if not p.runs: fr(Font(q if q is not None else etree.SubElement(p._p, qn('a:endParaRPr'))))
        s.despues()

    def _ef(s):
        f = s.lz.figura()
        if not f or not f.has_text_frame: return None
        p = f.text_frame.paragraphs[0]._p; return s.pin.efectivo(f, s.pin.tema(s.dia), s.dia, p, p.find(qn('a:r')))

    def alternar(s, n):
        s.lz.terminar(); e = s._ef(); on = not (e or {}).get(n, False); s.con_texto(lambda f: setattr(f, {'b': 'bold', 'i': 'italic', 'u': 'underline'}[n], on))

    def letra(s, n): s.con_texto(lambda f: setattr(f, 'name', n))

    def tam(s, d=0, fijo=None):
        s.lz.terminar(); e = s._ef(); v = fijo or max(6, (e or {'sz': 18})['sz'] + d); s.con_texto(lambda f: setattr(f, 'size', Pt(v)))

    def color(s, c):
        def g(f):
            if c: f.color.rgb = RGBColor.from_string(c)
            else: f.color.theme_color = MSO_THEME_COLOR.TEXT_1
        s.con_texto(g)

    def alinear(s, a): s.con_texto(fp=lambda p: p._p.get_or_add_pPr().set('algn', a))
    def interlineado(s, v): s.con_texto(fp=lambda p: setattr(p, 'line_spacing', v))         # a:lnSpc/a:spcPct
    def _interlineado(s): e = (s._ef() or {}).get('lnSpc'); return round(e[1] / 100000, 2) if e and e[0] == 'spcPct' else 1.0

    def fondo(s, c, todas=False):
        s.lz.terminar(); s.antes(todas)
        for d in s._ds:
            if c: f = d.background.fill; f.solid(); f.fore_color.rgb = RGBColor.from_string(c); continue
            e = d.element.find(qn('p:cSld') + '/' + qn('p:bg'))
            if e is not None: e.getparent().remove(e)
        s.despues()

    def tecla(s, a):
        if s.orador.con_foco(): return False          # las notas van sin formato: no cambia el de la figura elegida
        if a in ('b', 'i', 'u'): s.alternar(a)
        elif a in ('mas', 'menos'): s.tam(2 if a == 'mas' else -2)
        else: return False
        return True

    # ----- guardar, buscar, presentar -----
    def confirmar(s): s.lz.terminar()
    def editando(s): return bool(s.lz.ed or s.lz.arr or s.lz.nuevo or s.orador.pendiente())
    def enfocar(s): (s.lz.ed or (s.orador.v if s.orador.usado else s.lz)).grab_focus()
    def repintar_acento(s): s.lz.queue_draw()

    def guardar(s, ruta):
        vivos = {x.get(qn('r:id')) for x in s.ids}; sueltas = [(k, r.target_part) for k, r in list(s.p.part.rels.items()) if r.reltype == RT.SLIDE and k not in vivos]
        for d in s.p.slides: L.limpiar_notas(d)
        for k, _ in sueltas: s.p.part.rels.pop(k)           # las diapositivas quitadas no viajan en el archivo
        L.nombres_unicos(s.p); guardar_atomico(ruta, s.p.save)

    def limpiar_busqueda(s): s.hallados = {}; s._aqui = None; s.orador.marcar(()); s.lz.queue_draw()

    def _clave(s, l):
        """(principio, fin) de lo elegido, para saber qué hallazgo sigue."""
        aqui = (s.i, s.lz.sel, s.lz.celda)
        if s._aqui and s._aqui[0] == aqui: return s._aqui[1:]
        n = next((h.orden for h in l if h.i == s.i and h.figura == s.lz.sel), None) if s.lz.sel is not None else None
        if n is None and s.lz.sel is not None:
            n = next((n for n, c in enumerate(buscar_dia.cuerpos(s.dia)) if c[0] == s.lz.sel), None)
        c = (s.i, -1 if n is None else n, 0, 0); return c, c

    def buscar(s, t, d=1):
        """Elige el hallazgo actual (d=0), el siguiente (1) o el anterior (-1). Busca en cuadros, tablas, grupos y notas."""
        s.lz.terminar(); aqui = s._aqui; s.limpiar_busqueda(); s._aqui = aqui; s.cuantos = (0, 0)
        if not t: return None
        l = buscar_dia.hallazgos(s.p.slides, t, s.busca_op)
        if not l: return False
        a, z = s._clave(l)
        if d >= 0: n = next((n for n, h in enumerate(l) if h.clave >= (a if d == 0 else z)), 0)
        else: n = next((n for n in reversed(range(len(l))) if l[n].clave < a), len(l) - 1)
        s.cuantos = (n + 1, len(l)); s._ir_a(l[n])
        for h in l: s.hallados.setdefault(id(h.cuerpo), {}).setdefault(h.p, []).append((h.a, h.z, h is l[n]))
        s._cuerpos = [h.cuerpo for h in l]          # vivos, para que nadie más reciba sus id
        s.orador.marcar([h for h in l if h.notas and h.i == s.i], l[n]); s.lz.queue_draw(); return True

    def _ir_a(s, h):
        s.ir(h.i); s.lz.sel, s.lz.celda = h.figura, h.celda; s._aqui = ((s.i, h.figura, h.celda), h.clave, h.fin)
        if h.notas and not s.orador.get_visible(): s.ver_notas(True)

    def reemplazar(s, t, nuevo, todo=False):
        """Cambia el hallazgo elegido y pasa al siguiente, o todos. Devuelve cuántos cambió."""
        s.lz.terminar()
        if not t: return 0
        l = buscar_dia.hallazgos(s.p.slides, t, s.busca_op)
        if not todo:
            a, z = s._aqui[1:] if s._aqui and s._aqui[0] == (s.i, s.lz.sel, s.lz.celda) else (None, None)
            l = [h for h in l if (h.clave, h.fin) == (a, z)]
        if l:
            ds = list(s.p.slides); tocadas = sorted({h.i for h in l}); s.antes([ds[i] for i in tocadas])
            for h in reversed(l): largo = buscar_dia.cambiar(h.cuerpo.findall(qn('a:p'))[h.p], h.a, h.z, nuevo)
            for i, n in {(h.i, h.figura) for h in l if h.celda}: s.crecer(next(f for f in ds[i].shapes if f.shape_id == n), ds[i])
            s.despues(tocadas != [s.i])
            if not todo: fin = (*l[0].clave[:3], l[0].a + largo); s._aqui = (s._aqui[0], fin, fin)
        if not todo: s.buscar(t)
        return len(l)

    # ----- presentar -----
    def presentar(s, desde=None):
        """Con dos o más monitores abre también la vista del presentador; con uno, solo la diapositiva a pantalla completa."""
        s.lz.terminar()
        if s.presentando: s.presentando.present(); return s.presentando
        if desde is not None: s.ir(desde)
        if len(monitores(s)) > 1: return s.presentador().publico
        s.presentando = v = Proyector(s); v.present(); return v

    def presentador(s):
        """La vista del presentador y, en otro monitor o en su propia ventana, lo que ve el público."""
        s.lz.terminar(); v = s.presentando
        if v and v.oyentes: v.oyentes[0].present(); return v.oyentes[0]
        if v: v.close()
        l = monitores(s); s.presentando = v = Proyector(s, ventana=len(l) < 2); q = Presentador(s, v, l); v.present(); q.present(); return q

    def a_pdf(s, ruta):
        """Una página por diapositiva, en vectores: el texto se puede seleccionar y buscar. Si este equipo no puede, como imágenes."""
        nodos = []
        s.pin.vectores = True
        try:
            for d in s.p.slides:
                sn = Gtk.Snapshot.new()
                s.pin.dibujar(sn, d, marcas=False)
                nodos.append(sn.to_node())
        finally:
            s.pin.vectores = False
        try:
            pdf.escribir(ruta, nodos, s.pin.ancho, s.pin.alto)
        except pdf.SinVectores:
            s._pdf_imagenes(ruta)

    def _pdf_imagenes(s, ruta):
        """Cada diapositiva como imagen de 200 ppp en un PDF."""
        from PIL import Image
        r = s.get_native().get_renderer(); k = 200 / 72; ims = []
        for d in s.p.slides:
            sn = Gtk.Snapshot.new(); sn.scale(k, k); s.pin.dibujar(sn, d, marcas=False); t = r.render_texture(sn.to_node(), R(0, 0, int(s.pin.ancho * k), int(s.pin.alto * k))); ims.append(Image.open(io.BytesIO(t.save_to_png_bytes().get_data())).convert('RGB'))
        ims[0].save(ruta, 'PDF', resolution=200, save_all=True, append_images=ims[1:])

    SIN, TEX, FIG, OBJ = ('fondo', 'diseno', 'tema', 'trans'), ('letra', 'menos', 'tam', 'mast', 'b', 'i', 'u', 'color', 'alinear', 'interlinea'), ('relleno', 'borde'), ('girar', 'organizar', 'celdas')

    def _menu(s, n):
        """Abre un menú de la barra con el teclado. Fondo, diseño, tema y transición son de la diapositiva: si hay algo elegido, lo suelta para que se vean."""
        if n in s.SIN and s.lz.sel is not None: s.lz.terminar(); s.lz.sel = None; s.lz.queue_draw(); s.sincronizar(); GLib.timeout_add(120, lambda: s.abrir_menu(n) and False)
        else: s.abrir_menu(n)

    def _nueva_tabla(s, c):
        f, k = (Gtk.SpinButton.new_with_range(1, n, 1) for n in (30, 12)); f.set_value(3); k.set_value(3); g = Gtk.Grid(row_spacing=6, column_spacing=12); ok = Gtk.Button(label='Insertar'); ok.add_css_class('suggested-action'); ok.connect('clicked', lambda _: (c(), s.insertar_tabla(f.get_value_as_int(), k.get_value_as_int())))
        for i, (t, w) in enumerate((('Filas', f), ('Columnas', k))): g.attach(Gtk.Label(label=t, xalign=0), 0, i, 1, 1); g.attach(w, 1, i, 1, 1)
        return caja(titulo('Insertar tabla'), g, ok, vertical=True)

    def _organizar(s, c):
        l = s.lz.elegidas(); f = s.lz.figura(); b = lambda k, i, t: boton('oficina-%s-symbolic' % i, t, lambda: (c(), s.alinear_figuras(k)))
        g, d = boton(None, '', lambda: (c(), s.agrupar()), 'Agrupar'), boton(None, '', lambda: (c(), s.desagrupar()), 'Desagrupar'); g.set_sensitive(len(l) > 1); d.set_sensitive(f is not None and f._element.tag == qn('p:grpSp'))
        return caja(titulo('Alinear con la diapositiva' if len(l) < 2 else 'Alinear'), fila(b('l', 'alizq', 'Izquierda'), b('c', 'alcentro', 'Centro'), b('r', 'alder', 'Derecha')), fila(b('t', 'alarriba', 'Arriba'), b('m', 'almedio', 'En medio'), b('b', 'alabajo', 'Abajo')),
                    titulo('Distribuir'), fila(b('h', 'repartirh', 'Repartir a lo ancho'), b('v', 'repartirv', 'Repartir a lo alto')), Gtk.Separator(), fila(g, d), vertical=True)

    def _opciones_presentar(s, c):
        luego = lambda f: lambda: GLib.timeout_add(150, lambda: f() and False)          # la ventana nueva se abre con el menú ya cerrado
        l = [('Desde esta diapositiva (F5)', luego(s.presentar)), ('Desde el principio', luego(lambda: s.presentar(0))), ('Vista del presentador (Shift+F5)', luego(s.presentador))]
        return opciones([(atajo(t), f) for t, f in l], None, lambda f: f(), c)

    def _sin_lugar(s, n):
        """True si el menú n sirve ahora pero no cupo en la barra."""
        return n in s.armar and n not in s.barra_f.fuera and s.barra_f.get_mapped() and not s.barra_f.p[n].get_visible()

    def abrir_menu(s, n):
        if not s._sin_lugar(n): return super().abrir_menu(n)
        q = Gtk.Popover(); q.add_css_class('formato'); q.set_parent(s.barra_f.p['mas'])
        q.set_child(s.armar[n][1](q.popdown)); s.suelto = q
        q.connect('closed', lambda q: GLib.idle_add(lambda: (q.unparent(), s.enfocar(), s.sincronizar()) and False)); q.popup()

    def _mas(s, c):
        f = s.lz.figura(); luego = lambda f: lambda: GLib.timeout_add(150, lambda: f() and False); x = f._element.tag if f is not None else None
        l = [('Duplicar figura', lambda: s.orden_figura('copia')), ('Traer al frente', lambda: s.orden_figura('frente')), ('Enviar al fondo', lambda: s.orden_figura('atras'))]
        l += [('Insertar fila abajo', lambda: s.cambiar_tabla('f', 1)), ('Insertar columna a la derecha', lambda: s.cambiar_tabla('c', 1)), ('Quitar fila', lambda: s.cambiar_tabla('f', -1)), ('Quitar columna', lambda: s.cambiar_tabla('c', -1))] if es_tabla(f) else []
        l += ([('Agrupar', s.agrupar)] if len(s.lz.elegidas()) > 1 else []) + ([('Desagrupar', s.desagrupar)] if x == qn('p:grpSp') else []) + ([('Girar 90° a la derecha', lambda: s.girar(90))] if x not in (None, qn('p:graphicFrame')) else []) + ([('Interlineado 1.5', lambda: s.interlineado(1.5))] if x == qn('p:sp') else [])
        l += [('Revisar ortografía…', luego(lambda: revisor.abrir(s))), ('Insertar tabla', s.insertar_tabla), ('Insertar imagen…', lambda: s.pedir_imagen()), ('Comentario…', luego(s.comentar)), ('Ocultar las notas del orador' if s.orador.get_visible() else 'Notas del orador', luego(s.ver_notas)), ('Buscar y reemplazar…', luego(lambda: s.get_root().abrir_busqueda(True))), ('Presentar desde el principio', luego(lambda: s.presentar(0))), ('Vista del presentador', luego(s.presentador)), ('Duplicar diapositiva', s.duplicar), ('Quitar los números de diapositiva' if L.hay_numeros(s.p) else 'Numerar las diapositivas', s.numerar),
              ('Imprimir…', lambda: s.activate_action('win.imprimir', None)), ('Mostrar u ocultar las reglas', lambda: [r.set_visible(not r.get_visible()) for r in (s.rh, s.rv)])]
        l = [(s.armar[n][0] + '…', luego(lambda n=n: s.abrir_menu(n))) for n in ('fondo', 'diseno', 'tema', 'trans') if s._sin_lugar(n)] + l
        return opciones(l, None, lambda f: f(), c)

    def herramientas(s, b):
        s.armar = {}          # menús que en ventana angosta pasan a «Más»: nombre -> (título, armar)
        e = lambda: s._ef() or {}; B = b.boton; ds = lambda: list(s.p.slide_layouts); dis = lambda c, al, el=None: caja(muestras([(l.name or 'Diseño %d' % (i + 1), i, s._ver_diseno(l)) for i, l in enumerate(ds())], 3, 96, int(96 * s.pin.alto / s.pin.ancho), al, c, el))
        def todas(c, al, l): q = Gtk.CheckButton(label='En todas las diapositivas'); return caja(l(lambda x: (c(), al(x, q.get_active()))), q, vertical=True)
        B('buscar', 'oficina-buscar-symbolic', 'Buscar (Ctrl+F)', lambda: s.activate_action('win.buscar', None)); B('nueva', 'oficina-mas-symbolic', 'Diapositiva nueva', lambda: s.agregar()); b.menu('nuevas', 'Elegir diseño de la diapositiva nueva', lambda c: dis(c, s.agregar), 'oficina-flecha-symbolic').set_always_show_arrow(False); B('imagen', 'oficina-imagen-symbolic', 'Insertar imagen', lambda: s.pedir_imagen()); b.menu('tabla', 'Insertar tabla', s._nueva_tabla, 'oficina-tabla-symbolic').set_always_show_arrow(False); b.separar()
        B('des', 'oficina-deshacer-symbolic', 'Deshacer (Ctrl+Z)', s.deshacer); B('reh', 'oficina-rehacer-symbolic', 'Rehacer (Ctrl+Shift+Z)', s.rehacer); B('imprimir', 'oficina-imprimir-symbolic', 'Imprimir (Ctrl+P)', lambda: s.activate_action('win.imprimir', None)); B('brocha', 'oficina-brocha-symbolic', 'Copiar formato', s.tomar_formato, True)
        b.menu('zoom', 'Zoom', lambda c: opciones([('Ajustar', None)] + [('%d%%' % z, z / 100) for z in (50, 75, 100, 125, 150, 200, 300)], s.ampliar, s.poner_zoom, c), ancho=6); b.separar()
        B('elegir', 'oficina-puntero-symbolic', 'Elegir (Esc)', lambda: s.lz.usar(None), True); B('texto', 'oficina-texto-symbolic', 'Cuadro de texto', lambda: s.lz.usar('texto'), True)
        b.menu('forma', 'Formas', lambda c: muestras([(n, k, _ver_forma(k)) for n, k in FORMAS], 4, 30, 24, lambda k: GLib.idle_add(lambda: s.lz.usar(('forma', k)) and False), c, texto=False), 'oficina-formas-symbolic').set_always_show_arrow(False); b.menu('linea', 'Líneas', lambda c: fila(*[boton('oficina-%s-symbolic' % i, n, lambda k=k: (c(), GLib.idle_add(lambda: s.lz.usar(('linea', k)) and False))) for n, k, i in LINEAS]), 'oficina-linea-symbolic'); b.separar()
        B('nota', 'oficina-comentario-symbolic', 'Comentario', lambda: s.comentar()); B('notas', 'oficina-notapie-symbolic', 'Notas del orador (Ctrl+Alt+N)', lambda: s.ver_notas(), True); b.separar()
        b.tinte('relleno', 'Color de relleno', lambda c: paleta(RELLENOS, lambda x: (c(), s.pintar('fill', x))), 'oficina-relleno-symbolic'); b.tinte('borde', 'Borde', lambda c: caja(paleta(RELLENOS, lambda x: (c(), s.pintar('line', x))), fila(*[boton(None, 'Grosor %d' % g, lambda g=g: (c(), s.grosor(g)), '%d pt' % g) for g in (1, 2, 4, 8)]), vertical=True), 'oficina-editar-symbolic')
        b.menu('girar', 'Girar', lambda c: opciones([('Girar 90° a la derecha', 90), ('Girar 90° a la izquierda', -90), ('Quitar el giro', 0)], None, s.girar, c), 'oficina-rotar-symbolic').set_always_show_arrow(False); b.menu('organizar', 'Alinear y agrupar', s._organizar, 'oficina-alcentro-symbolic').set_always_show_arrow(False)
        b.menu('celdas', 'Filas y columnas', lambda c: opciones([('Insertar fila arriba', ('f', 0)), ('Insertar fila abajo', ('f', 1)), ('Insertar columna a la izquierda', ('c', 0)), ('Insertar columna a la derecha', ('c', 1)), ('Quitar fila', ('f', -1)), ('Quitar columna', ('c', -1))], None, lambda v: s.cambiar_tabla(*v), c), 'oficina-celdas-symbolic').set_always_show_arrow(False); b.separar()
        b.menu('letra', 'Letra', lambda c: menu_letra(s.pin.familias, e().get('f'), s.letra, c), ancho=8); B('menos', 'oficina-menos-symbolic', 'Letra más chica (Ctrl+[)', lambda: s.tam(-2)); b.menu('tam', 'Tamaño', lambda c: menu_tam(e().get('sz'), lambda t: s.tam(fijo=t), c), ancho=2).set_always_show_arrow(False); b.p['tam'].add_css_class('numero'); B('mast', 'oficina-mas-symbolic', 'Letra más grande (Ctrl+])', lambda: s.tam(2)); b.separar()
        for n, i, t in (('b', 'bold', 'Negrita (Ctrl+B)'), ('i', 'italic', 'Cursiva (Ctrl+I)'), ('u', 'underline', 'Subrayado (Ctrl+U)')): B(n, 'oficina-%s-symbolic' % i, t, lambda n=n: s.alternar(n), True)
        b.tinte('color', 'Color del texto', lambda c: paleta(COLORES, lambda x: (c(), s.color(x))), 'oficina-letra-symbolic'); b.menu('alinear', 'Alineación', lambda c: fila(*[boton('oficina-%s-symbolic' % i, t, lambda k=k: (c(), s.alinear(k))) for k, i, t in (('l', 'left', 'Izquierda'), ('ctr', 'center', 'Centro'), ('r', 'right', 'Derecha'))]), 'oficina-left-symbolic')
        b.menu('interlinea', 'Interlineado', lambda c: opciones([('Sencillo', 1.0), ('1.15', 1.15), ('1.5', 1.5), ('Doble', 2.0)], s._interlineado(), s.interlineado, c), 'oficina-interlineado-symbolic').set_always_show_arrow(False); b.separar()
        for n, t, f in (('fondo', 'Fondo', lambda c: todas(c, s.fondo, lambda al: paleta(RELLENOS_F, al))), ('diseno', 'Diseño', lambda c: dis(c, lambda i: s.disenar(ds()[i]), next((i for i, l in enumerate(ds()) if l == s.dia.slide_layout), None))), ('tema', 'Tema', lambda c: muestras([(n, n, _ver_tema(n)) for n in L.TEMAS], 3, 96, 54, s.tematizar, c, L.tema_de(s.dia.slide_layout.slide_master))),
                        ('trans', 'Transición', lambda c: todas(c, s.transicion, lambda al: opciones(L.TRANS, L.leer_trans(s.dia), al, lambda: None)))): s.armar[n] = (t, f); b.menu(n, t, f, ancho=len(t)).set_always_show_arrow(False); b.texto(n, t); b.p[n].l.set_ellipsize(Pango.EllipsizeMode.NONE); b.separar()
        b.menu('mas', 'Más', s._mas, 'oficina-puntos-symbolic').set_always_show_arrow(False)
        b.c.append(Gtk.Box(hexpand=True)); B('ver', 'oficina-presentar-symbolic', 'Presentar (F5)', s.presentar); b.menu('opver', 'Opciones para presentar', s._opciones_presentar, 'oficina-flecha-symbolic').set_always_show_arrow(False); B('plegar', 'oficina-plegar-symbolic', 'Ocultar la barra (F10)', lambda: s.activate_action('win.formato', None)); b.fuera = set(s.TEX + s.FIG + s.OBJ); b.adaptar('opver', 'notas', 'celdas', 'organizar', 'girar', 'interlinea', 'tabla', 'imprimir', 'buscar', 'nota', 'imagen', 'brocha', 'u', 'nuevas', 'letra', 'zoom', 'reh', 'alinear', 'menos', 'mast', 'linea', 'trans', 'tema', 'diseno', 'fondo')

    def estado(s, b):
        e = s._ef() or {}; f = s.lz.figura(); h = s.lz.herr; x = f._element.tag if f is not None else None
        b.contexto(s.TEX + s.FIG + s.OBJ if f is None else s.SIN + s.TEX + s.FIG + (('girar',) if es_tabla(f) else ('girar', 'celdas')) if x == qn('p:graphicFrame') else s.SIN + s.TEX + s.FIG + ('celdas',) if x == qn('p:grpSp') else s.SIN + s.TEX + ('relleno', 'celdas') if x in (qn('p:pic'), qn('p:cxnSp')) else s.SIN + ('celdas',))
        b.texto('letra', e.get('f') or 'Letra'); b.texto('tam', '%g' % round(e.get('sz', 18), 1)); b.texto('zoom', '%d%%' % round(s.ampliar * 100) if s.ampliar else 'Ajustar')
        for k in 'biu': b.marcar(k, e.get(k))
        b.marcar('elegir', not h); b.marcar('texto', h == 'texto'); b.marcar('brocha', s.brocha); b.p['brocha'].set_sensitive(f is not None or bool(s.brocha))
        for n in ('forma', 'linea'): (b.p[n].add_css_class if h and h[0] == n else b.p[n].remove_css_class)('elegido')
        if f is not None:
            t = s.pin.tema(s.dia); hx = lambda c: '%02X%02X%02X' % tuple(round(v * 255) for v in (c.red, c.green, c.blue)) if c else None; pr = f._element.find(qn('p:spPr')); es = f._element.find(qn('p:style')); ln = pr.find(qn('a:ln')) if pr is not None else None; nada = '5E5C64' if oscuro() else 'DEDDDA'
            def de(p, r): return t.color(p.find(qn('a:solidFill'))) if p is not None and p.find(qn('a:solidFill')) is not None else None if p is not None and p.find(qn('a:noFill')) is not None else t.color(es.find(qn(r))) if es is not None else None
            b.p['relleno'].raya.poner(hx(de(pr, 'a:fillRef')) or nada); b.p['borde'].raya.poner(hx(de(ln, 'a:lnRef')) or nada); b.p['color'].raya.poner(hx(e.get('color')))
        b.p['alinear'].set_icon_name('oficina-%s-symbolic' % {'ctr': 'center', 'r': 'right'}.get(e.get('algn'), 'left')); b.marcar('notas', s.orador.get_visible()); b.p['des'].set_sensitive(bool(s.hechos or s.lz.ed or s.orador.pendiente())); b.p['reh'].set_sensitive(bool(s.deshechos or s.lz.ed or s.orador.puede_rehacer())); s.rh.queue_draw(); s.rv.queue_draw()


RELLENOS = [('Sin color', None), ('Blanco', 'FFFFFF'), ('Negro', '202124'), ('Violeta', '6C5FC7'), ('Verde', '12876F'), ('Naranja', 'C4532F'), ('Amarillo', 'D9A400'), ('Azul', '3B82C4'), ('Rosa', 'B0487A')]
RELLENOS_F = [('Del tema', None), ('Blanco', 'FFFFFF'), ('Negro', '1E1E2A'), ('Lavanda', 'F1EDFF'), ('Menta', 'E6F6F1'), ('Durazno', 'FFF0E9'), ('Arena', 'FAF5E9'), ('Azul', '1F4E79'), ('Violeta', '4B3FA0')]


class Proyector(Gtk.Window):
    """Lo que ve el público: a pantalla completa o, con `ventana`, en una ventana normal. Avisa a `oyentes` cuando cambia de diapositiva."""
    def __init__(s, pag, ventana=False):
        super().__init__(title='Presentación', transient_for=pag.get_root(), decorated=ventana); s.pag, s.i = pag, pag.i; s.oyentes = []; s.cerrada = False; s.add_css_class('negro')
        w = Pantalla(s); s.set_child(w); s.w = w; k = Gtk.EventControllerKey(); k.connect('key-pressed', s._tecla); s.add_controller(k); g = Gtk.GestureClick(button=0); g.connect('pressed', lambda g, n, x, y: s.ir(-1 if g.get_current_button() == 3 else 1)); s.add_controller(g)
        if ventana: s.set_default_size(960, 540)
        else: s.set_cursor_from_name('none'); s.fullscreen()
        a = pag.get_root().get_application(); s.ck = a.inhibit(s, Gtk.ApplicationInhibitFlags.IDLE, 'Presentando') if a else 0; s.app = a
        s.connect('close-request', s._cierra); s.sin_raiz = pag.connect('notify::root', lambda *_: None if pag.get_root() else s.close())          # cerrar la pestaña termina la presentación

    def _cierra(s, *_):
        if s.cerrada: return False
        s.cerrada = True; s.pag.presentando = None; s.pag.disconnect(s.sin_raiz)
        if s.ck: s.app.uninhibit(s.ck)
        s.pag.ir(min(s.i, len(s.pag.p.slides) - 1))
        for v in s.oyentes: v.close()
        return False

    def ir(s, d):
        n = len(s.pag.p.slides); v = min(s.i, n - 1); s.i += d
        if s.i < 0: s.i = 0
        if s.i > n: return s.close()
        t = L.leer_trans(s.pag.p.slides[s.i]) if d > 0 and s.i < n else None; s.w.pasar(v, t)
        for o in s.oyentes: o.al_cambiar()

    def alternar_completa(s): full = s.is_fullscreen(); s.set_cursor_from_name(None if full else 'none'); s.unfullscreen() if full else s.fullscreen()

    def _tecla(s, c, k, cod, m):
        n = Gdk.keyval_name(k) or ''
        if n in ('Escape', 'F5', 'q'): s.close()
        elif n == 'F11' and s.get_decorated(): s.alternar_completa()
        elif n in ('Right', 'Down', 'space', 'Return', 'Page_Down', 'KP_Enter'): s.ir(1)
        elif n in ('Left', 'Up', 'BackSpace', 'Page_Up'): s.ir(-1)
        elif n == 'Home': s.i = 0; s.ir(0)
        elif n == 'End': s.i = len(s.pag.p.slides) - 1; s.ir(0)
        else: return False
        return True


class Pantalla(Gtk.Widget):
    def __init__(s, v): super().__init__(hexpand=True, vexpand=True); s.v = v; s.de = s.t = s.an = None; s.q = 1
    def pasar(s, de, t):
        """Muestra la diapositiva actual; con transición, animada desde `de`."""
        if s.an: s.an.pause()
        s.de, s.t, s.q, s.an = de, t, 1, None
        if t: s.q = 0; s.an = Adw.TimedAnimation.new(s, 0, 1, 550, Adw.CallbackAnimationTarget.new(s._paso)); s.an.play()
        s.queue_draw()
    def _paso(s, q): s.q = q; s.queue_draw()
    def lamina(s, sn, i, W, H):
        p = s.v.pag.pin; k = min(W / p.ancho, H / p.alto); sn.append_color(rgba('000000'), R(0, 0, W, H)); sn.save(); sn.translate(P((W - p.ancho * k) / 2, (H - p.alto * k) / 2)); sn.scale(k, k); p.dibujar(sn, s.v.pag.p.slides[i], marcas=False); sn.restore()
    def do_snapshot(s, sn):
        W, H, q = s.get_width(), s.get_height(), s.q; sn.append_color(rgba('000000'), R(0, 0, W, H))
        if s.v.i >= len(s.v.pag.p.slides): return          # pantalla negra al terminar
        if q >= 1 or not s.t: return s.lamina(sn, s.v.i, W, H)
        sn.push_clip(R(0, 0, W, H)); sn.save()
        if s.t == 'push': sn.translate(P(-q * W, 0))
        s.lamina(sn, s.de, W, H); sn.restore()
        if s.t in ('push', 'cover'): sn.save(); sn.translate(P((1 - q) * W, 0)); s.lamina(sn, s.v.i, W, H); sn.restore()
        elif s.t == 'wipe': sn.push_clip(R((1 - q) * W, 0, q * W, H)); s.lamina(sn, s.v.i, W, H); sn.pop()
        else: sn.push_opacity(q); s.lamina(sn, s.v.i, W, H); sn.pop()
        sn.pop()
