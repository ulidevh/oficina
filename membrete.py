"""Membrete: las imágenes del encabezado, en el lugar que les da Word dentro de la página."""
import re
from documento import NS, qn, val

EMU = 9525      # por pixel, a 96 puntos por pulgada
V = 'urn:schemas-microsoft-com:vml'
ANCLA, LINEA, FORMA = '{%s}anchor' % NS['wp'], '{%s}inline' % NS['wp'], '{%s}shape' % V
RESPALDO = '{http://schemas.openxmlformats.org/markup-compatibility/2006}Fallback'
FOTO = 'http://schemas.openxmlformats.org/drawingml/2006/picture'
VML = {'left-margin-area': 'leftMargin', 'right-margin-area': 'rightMargin', 'top-margin-area': 'topMargin', 'bottom-margin-area': 'bottomMargin'}


def _medida(t):
    """Largo de VML ('77.45pt', '2in', '0') en pixeles."""
    m = re.match(r'\s*(-?[\d.]+)\s*([a-z]*)', t or '')
    return float(m[1]) * {'pt': 4 / 3, 'in': 96, 'cm': 96 / 2.54, 'mm': 96 / 25.4}.get(m[2], 1) if m else 0


def _lugar(desp, alin, tam, inicio, largo):
    """Coordenada en un eje: alineación dentro de `largo`, o desplazamiento desde `inicio`."""
    if alin in ('left', 'top', 'center', 'right', 'bottom') or desp is None: return inicio + {'center': (largo - tam) / 2, 'right': largo - tam, 'bottom': largo - tam}.get(alin, 0)
    return inicio + desp


def _foto(parte, d):
    """(datos, ancho, alto, posición) de un dibujo con una sola foto; la posición es None si va en línea."""
    gd, x = d.find('a:graphic/a:graphicData', NS), d.find('wp:extent', NS)
    b = gd.find('.//a:blip', NS) if gd is not None and gd.get('uri') == FOTO else None      # los grupos de formas no
    rid = b.get(qn('r:embed')) if b is not None else None
    if rid not in parte.related_parts or x is None: return None
    pos = None
    if d.tag == ANCLA:
        ph, pv = d.find('wp:positionH', NS), d.find('wp:positionV', NS)
        if ph is None or pv is None: return None
        eje = lambda e: (e.get('relativeFrom'), int(e.findtext('wp:posOffset', namespaces=NS)) / EMU if e.find('wp:posOffset', NS) is not None else None, e.findtext('wp:align', namespaces=NS))
        pos = eje(ph), eje(pv)
    return parte.related_parts[rid].blob, int(x.get('cx')) / EMU, int(x.get('cy')) / EMU, pos


def _vml(parte, v):
    """Lo mismo para un v:shape con imagen y posición absoluta: marcas de agua y membretes de Word viejo."""
    e = {k.strip(): x.strip() for k, _, x in (c.partition(':') for c in v.get('style', '').split(';'))}
    i = v.find('{%s}imagedata' % V); rid = i.get(qn('r:id')) if i is not None else None
    if e.get('position') != 'absolute' or rid not in parte.related_parts: return None
    eje = lambda m, k: (VML.get(e.get('mso-position-%s-relative' % k), e.get('mso-position-%s-relative' % k)), _medida(e.get('margin-' + m) or e.get(m)), e.get('mso-position-' + k))
    return parte.related_parts[rid].blob, _medida(e.get('width')), _medida(e.get('height')), (eje('left', 'horizontal'), eje('top', 'vertical'))


def membrete(doc, primera=True):
    """[(datos, x, y, ancho, alto)] en pixeles de la página, para cada imagen del encabezado de la primera hoja o de las demás."""
    s = doc.d.sections[0]; h = s.first_page_header if primera and s.different_first_page_header_footer else s.header
    if h.is_linked_to_previous: return []
    g = doc.medidas(); util, alto, arriba = g['w'] - g['left'] - g['right'], g['h'] - g['top'] - g['bottom'], (s.header_distance or 457200) / EMU
    ejes_h = {'page': (0, g['w']), 'leftMargin': (0, g['left']), 'rightMargin': (g['w'] - g['right'], g['right'])}
    ejes_v = {'page': (0, g['h']), 'margin': (g['top'], alto), 'topMargin': (0, g['top']), 'bottomMargin': (g['h'] - g['bottom'], g['bottom'])}
    r = []
    for p in h._element.iter(qn('w:p')):
        fila = []
        for d in p.iter(ANCLA, LINEA, FORMA):
            if next(d.iterancestors(qn('w:p'))) is not p or any(a.tag == RESPALDO for a in d.iterancestors()): continue      # el respaldo repite el dibujo en VML
            i = _vml(h.part, d) if d.tag == FORMA else _foto(h.part, d)
            if not i: continue
            datos, w, a, pos = i
            if pos is None: fila.append((datos, w, a)); continue
            (rh, dh, ah), (rv, dv, av) = pos
            r.append((datos, _lugar(dh, ah, w, *ejes_h.get(rh, (g['left'], util))), _lugar(dv, av, a, *ejes_v.get(rv, (arriba, alto))), w, a))
        if fila:      # las de línea van una tras otra, alineadas como su párrafo
            libre = util - sum(f[1] for f in fila); x = g['left'] + {'center': libre / 2, 'right': libre, 'end': libre}.get(val(p.find(qn('w:pPr') + '/' + qn('w:jc'))), 0)
            for datos, w, a in fila: r.append((datos, x, arriba, w, a)); x += w
            arriba += max(f[2] for f in fila)
    return r
