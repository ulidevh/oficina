"""Partes de un .pptx que python-pptx no maneja: temas, transiciones, comentarios y cambio de diseño. Sin GTK."""
import copy, datetime
from lxml import etree
from pptx.opc.constants import CONTENT_TYPE as CT, RELATIONSHIP_TYPE as RT
from pptx.opc.package import Part
from pptx.opc.packuri import PackURI
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
A = 'http://schemas.openxmlformats.org/drawingml/2006/main'; PM = 'http://schemas.openxmlformats.org/presentationml/2006/main'
# nombre: (fondo, texto, fondo 2, texto 2, seis acentos, letra de títulos, letra de texto)
CLAROS = ('6C5FC7', '12876F', 'C4532F', 'D9A400', '3B82C4', 'B0487A'); VIVOS = ('A99CFF', '5FD3B5', 'FF9A76', 'FFD166', '7CC0F5', 'F291BC')
TEMAS = {'Claro': ('FFFFFF', '202124', 'F1F1F6', '4A4A5A', CLAROS, 'Arial', 'Arial'), 'Noche': ('1E1E2A', 'F4F4F8', '2C2C3C', 'C9C9D6', VIVOS, 'Arial', 'Arial'), 'Lavanda': ('F1EDFF', '2E2459', 'DCD3FF', '54478C', CLAROS, 'Arial', 'Arial'),
         'Menta': ('E6F6F1', '123D33', 'C5EADF', '2F6B5C', ('12876F', '6C5FC7', 'C4532F', 'D9A400', '3B82C4', 'B0487A'), 'Arial', 'Arial'), 'Durazno': ('FFF0E9', '4A2213', 'FFD8C7', '84452D', ('C4532F', '12876F', '6C5FC7', 'D9A400', '3B82C4', 'B0487A'), 'Georgia', 'Arial'), 'Arena': ('FAF5E9', '3B3222', 'EDE3CB', '6E6046', ('8A6D3B', '12876F', 'C4532F', '6C5FC7', '3B82C4', 'B0487A'), 'Times New Roman', 'Times New Roman')}
TRANS = [('Ninguna', None), ('Desvanecer', 'fade'), ('Empujar', 'push'), ('Barrido', 'wipe'), ('Cubrir', 'cover')]


def parte(p, tipo):
    try: return p.part_related_by(tipo)
    except KeyError: return None


# ----- temas -----
def poner_tema(maestro, nombre):
    fo, tx, fo2, tx2, ac, ft, fc = TEMAS[nombre]; p = parte(maestro.part, RT.THEME); t = etree.fromstring(p.blob); e = t.find('.//{%s}clrScheme' % A)
    for n, v in {'dk1': tx, 'lt1': fo, 'dk2': tx2, 'lt2': fo2, **{'accent%d' % (i + 1): c for i, c in enumerate(ac)}, 'hlink': ac[4], 'folHlink': ac[5]}.items():
        x = e.find('{%s}%s' % (A, n))
        for h in list(x): x.remove(h)
        etree.SubElement(x, '{%s}srgbClr' % A).set('val', v)
    e.set('name', 'Oficina ' + nombre); t.set('name', 'Oficina ' + nombre)
    for k, v in (('major', ft), ('minor', fc)): t.find('.//{%s}%sFont/{%s}latin' % (A, k, A)).set('typeface', v)
    p.blob = etree.tostring(t, xml_declaration=True, encoding='UTF-8', standalone=True); c = maestro.element.find(qn('p:cSld')); b = c.find(qn('p:bg'))
    if b is not None: c.remove(b)
    c.insert(0, parse_xml('<p:bg xmlns:p="%s" xmlns:a="%s"><p:bgPr><a:solidFill><a:schemeClr val="bg1"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>' % (PM, A)))


def tema_de(maestro):
    p = parte(maestro.part, RT.THEME); n = etree.fromstring(p.blob).get('name', '') if p else ''; return n[8:] if n.startswith('Oficina ') else None


# ----- transiciones -----
def _trans(d): return [e for e in d.element if e.tag == qn('p:transition') or etree.QName(e).localname == 'AlternateContent' and e.find('.//' + qn('p:transition')) is not None]
def leer_trans(d):
    e = next((x for y in _trans(d) for x in y.iter(qn('p:transition'))), None); h = next((h for h in e if isinstance(h.tag, str) and etree.QName(h).localname not in ('sndAc', 'extLst')), None) if e is not None else None
    return None if e is None else etree.QName(h).localname if h is not None else 'fade'
def _meter(d, es):
    for e in _trans(d): d.element.remove(e)
    r = d.element.find(qn('p:clrMapOvr')); r = r if r is not None else d.element.find(qn('p:cSld'))
    for e in reversed(es): r.addnext(e)
def poner_trans(d, n): _meter(d, [parse_xml('<p:transition xmlns:p="%s" spd="med"><p:%s%s/></p:transition>' % (PM, n, '' if n == 'fade' else ' dir="l"'))] if n else [])


# ----- comentarios -----
def _raiz(p): return etree.fromstring(p.blob) if p is not None and p.blob else etree.Element('{%s}cmLst' % PM, nsmap={'p': PM})
def notas(d):
    """[(autor, número, x, y, texto)] con la posición en puntos."""
    r = []
    for c in _raiz(parte(d.part, RT.COMMENTS)).findall(qn('p:cm')): q = c.find(qn('p:pos')); r.append((c.get('authorId'), c.get('idx'), int(q.get('x')) / 8, int(q.get('y')) / 8, c.findtext(qn('p:text')) or ''))
    return r
def _guardar(d, r):
    p = parte(d.part, RT.COMMENTS)
    if p is None: pk = d.part.package; p = Part(pk.next_partname('/ppt/comments/comment%d.xml'), CT.PML_COMMENTS, pk); d.part.relate_to(p, RT.COMMENTS)
    p.blob = r if isinstance(r, bytes) else etree.tostring(r, xml_declaration=True, encoding='UTF-8', standalone=True)
def agregar_nota(pres, d, x, y, t):
    p = parte(pres.part, RT.COMMENT_AUTHORS)
    if p is None: p = Part(PackURI('/ppt/commentAuthors.xml'), CT.PML_COMMENT_AUTHORS, pres.part.package, b'<p:cmAuthorLst xmlns:p="%s"/>' % PM.encode()); pres.part.relate_to(p, RT.COMMENT_AUTHORS)
    l = etree.fromstring(p.blob); a = next((e for e in l if e.get('name') == 'Oficina'), None)
    if a is None: a = etree.SubElement(l, qn('p:cmAuthor')); ids = [int(e.get('id')) for e in l if e is not a]; [a.set(k, v) for k, v in (('id', str(max(ids, default=-1) + 1)), ('name', 'Oficina'), ('initials', 'O'), ('lastIdx', '0'), ('clrIdx', '0'))]
    n = str(int(a.get('lastIdx')) + 1); a.set('lastIdx', n); p.blob = etree.tostring(l, xml_declaration=True, encoding='UTF-8', standalone=True)
    r = _raiz(parte(d.part, RT.COMMENTS)); c = etree.SubElement(r, qn('p:cm')); c.set('authorId', a.get('id')); c.set('dt', datetime.datetime.now().isoformat(timespec='milliseconds')); c.set('idx', n); q = etree.SubElement(c, qn('p:pos')); q.set('x', str(int(x * 8))); q.set('y', str(int(y * 8))); etree.SubElement(c, qn('p:text')).text = t; _guardar(d, r)
def cambiar_nota(d, autor, n, t):
    r = _raiz(parte(d.part, RT.COMMENTS))
    for c in r.findall(qn('p:cm')):
        if (c.get('authorId'), c.get('idx')) == (autor, n): c.find(qn('p:text')).text = t; r.remove(c) if not t else None
    _guardar(d, r)
def limpiar_notas(d):
    """Antes de guardar: una lista de comentarios vacía no va en el archivo."""
    for k, r in list(d.part.rels.items()):
        if r.reltype == RT.COMMENTS and not len(_raiz(r.target_part)): d.part.rels.pop(k)


# ----- diseño -----
def _rel_dis(d): return next(r for r in d.part.rels.values() if r.reltype == RT.SLIDE_LAYOUT)
def _enlazar(d, p):
    r = _rel_dis(d); r._target = p
    for k in ('target_part', 'target_partname', 'target_ref'): r.__dict__.pop(k, None)      # python-pptx los recuerda
def clase(t): return {'ctrTitle': 'title', 'title': 'title', 'subTitle': 'body', 'obj': 'body', 'body': 'body'}.get(t, t)
def _ph(f): return f._element.find('.//' + qn('p:ph'))
def poner_diseno(d, dis):
    """Cambia el diseño: cada texto pasa al lugar equivalente; lo que no tiene lugar se queda donde estaba."""
    fs = [f for f in d.shapes if f.is_placeholder]; caja = {f.shape_id: (f.left, f.top, f.width, f.height) for f in fs}; _enlazar(d, dis.part)
    libres = [p for p in dis.placeholders if _ph(p).get('type') not in ('dt', 'ftr', 'sldNum')]
    for f in sorted(fs, key=lambda f: not (f.has_text_frame and f.text_frame.text.strip())):
        h = _ph(f)
        if h.get('type') in ('dt', 'ftr', 'sldNum'): continue
        l = next((p for p in libres if clase(_ph(p).get('type', 'obj')) == clase(h.get('type', 'obj'))), None)
        if l is not None:
            libres.remove(l)
            for k in ('type', 'idx', 'sz', 'orient'):
                h.attrib.pop(k, None)
                if _ph(l).get(k): h.set(k, _ph(l).get(k))
            x = f._element.find(qn('p:spPr') + '/' + qn('a:xfrm'))
            if x is not None and f._element.tag == qn('p:sp'): x.getparent().remove(x)
        elif f.has_text_frame and not f.text_frame.text.strip(): f._element.getparent().remove(f._element)
        else:
            if None not in caja[f.shape_id]: f.left, f.top, f.width, f.height = caja[f.shape_id]
            h.getparent().remove(h)
    for p in libres: d.shapes.clone_placeholder(p)


# ----- foto para deshacer -----
def foto(d):
    m = d.slide_layout.slide_master; p = parte(d.part, RT.COMMENTS)
    return {'d': d, 'c': copy.deepcopy(d.element.find(qn('p:cSld'))), 't': [copy.deepcopy(e) for e in _trans(d)], 'n': p.blob if p is not None else None, 'l': _rel_dis(d)._target, 'm': m, 'tema': parte(m.part, RT.THEME).blob, 'bg': copy.deepcopy(m.element.find(qn('p:cSld') + '/' + qn('p:bg')))}
def revelar(f):
    d = f['d']; v = d.element.find(qn('p:cSld')); v.getparent().replace(v, copy.deepcopy(f['c'])); d.__dict__.pop('shapes', None); d.__dict__.pop('placeholders', None); _meter(d, [copy.deepcopy(e) for e in f['t']]); _enlazar(d, f['l'])
    if f['n'] is not None or parte(d.part, RT.COMMENTS) is not None: _guardar(d, f['n'] or _raiz(None))
    parte(f['m'].part, RT.THEME).blob = f['tema']; c = f['m'].element.find(qn('p:cSld')); b = c.find(qn('p:bg'))
    if b is not None: c.remove(b)
    if f['bg'] is not None: c.insert(0, copy.deepcopy(f['bg']))


# ----- líneas -----
def puntas(f):
    """((x1, y1), (x2, y2)) en EMU."""
    x = f._element.find('.//' + qn('a:xfrm')); h, v = (x.get(k) in ('1', 'true') for k in ('flipH', 'flipV')); a, b, c, d = f.left, f.top, f.left + f.width, f.top + f.height; return (c if h else a, d if v else b), (a if h else c, b if v else d)
def poner_puntas(f, p, q):
    f.left, f.top, f.width, f.height = (int(v) for v in (min(p[0], q[0]), min(p[1], q[1]), abs(p[0] - q[0]), abs(p[1] - q[1]))); x = f._element.find('.//' + qn('a:xfrm'))
    for k, s in (('flipH', p[0] > q[0]), ('flipV', p[1] > q[1])): x.attrib.pop(k, None); x.set(k, '1') if s else None
