"""Partes de un .pptx que python-pptx no maneja: temas, transiciones, comentarios, diseños, grupos, tablas y números. Sin GTK."""
import copy, datetime, math, random, re, uuid
from lxml import etree
from pptx.opc.constants import CONTENT_TYPE as CT, RELATIONSHIP_TYPE as RT
from pptx.opc.package import Part, _Relationship
from pptx.opc.packuri import PackURI
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from pptx.parts.chart import ChartPart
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


# ----- texto -----
def texto_p(p): return ''.join(' ' if h.tag == qn('a:br') else h.findtext(qn('a:t')) or '' for h in p if h.tag in (qn('a:r'), qn('a:br'), qn('a:fld')))


def poner_texto(b, t):
    """Cambia solo los párrafos distintos del txBody; conserva el formato del primero de sus trozos."""
    ps = b.findall(qn('a:p')); v, n = [texto_p(p) for p in ps], t.split('\n'); a = z = 0
    while a < min(len(v), len(n)) and v[a] == n[a]: a += 1
    while z < min(len(v), len(n)) - a and v[-1 - z] == n[-1 - z]: z += 1
    med = ps[a:len(ps) - z]; ref = copy.deepcopy((med or ps)[0 if med else max(a - 1, 0)]); sig = ps[len(ps) - z] if z else None
    for i, x in enumerate(n[a:len(n) - z]):
        if i < len(med): p = med[i]
        else: p = copy.deepcopy(ref); sig.addprevious(p) if sig is not None else b.append(p)
        r = next((h.find(qn('a:rPr')) for h in p if h.tag in (qn('a:r'), qn('a:fld'))), None); fin = p.find(qn('a:endParaRPr'))
        for h in list(p):
            if h.tag != qn('a:pPr') and h is not fin: p.remove(h)
        if r is None and fin is not None: r = copy.deepcopy(fin); r.tag = qn('a:rPr')
        for j, y in enumerate(''.join(c for c in x if c >= ' ' or c == '\t').split(' ')):
            nuevos = ([etree.SubElement(p, qn('a:br'))] if j else []) + ([etree.SubElement(p, qn('a:r'))] if y else [])
            for q in nuevos:
                if r is not None: q.append(copy.deepcopy(r))
                if q.tag == qn('a:r'): etree.SubElement(q, qn('a:t')).text = y
                if fin is not None: fin.addprevious(q)
    for p in med[max(len(n) - z - a, 0):]: b.remove(p)


# ----- notas del orador (las de `notas` son los comentarios) -----
def _cuerpo_orador(d):
    """txBody de las notas del orador o None. No crea nada."""
    p = parte(d.part, RT.NOTES_SLIDE)
    f = p.notes_slide.notes_placeholder if p is not None else None
    return f._element.find(qn('p:txBody')) if f is not None else None


def leer_orador(d):
    b = _cuerpo_orador(d)
    return '\n'.join(texto_p(p) for p in b.findall(qn('a:p'))) if b is not None else ''


def _soltar_orador(d):
    for k, r in list(d.part.rels.items()):
        if r.reltype == RT.NOTES_SLIDE:
            d.part.rels.pop(k)


def poner_orador(d, t):
    """Escribe las notas de la diapositiva. Sin texto no se crea la hoja de notas, y la que se queda vacía se quita si no tiene nada más."""
    if t == leer_orador(d):
        return
    if not t.strip():
        if not d.has_notes_slide:
            return
        if all(f.is_placeholder for f in d.notes_slide.shapes):
            return _soltar_orador(d)
    n = d.notes_slide
    if n.notes_placeholder is None:          # una hoja de notas sin lugar para el texto: se toma el del patrón
        m = next((f for f in n.part.notes_master.placeholders if _ph(f).get('type') == 'body'), None)
        if m is None:
            return
        n.shapes.clone_placeholder(m)
    poner_texto(n.notes_placeholder.text_frame._txBody, t)


# ----- nombres de las partes -----
def nombres_unicos(pres):
    """Antes de guardar: numera las diapositivas en orden y separa las partes que comparten nombre. Pasa al quitar una y agregar otra,
    o al deshacer: python-pptx reparte los números sin ver las que están fuera, y en el archivo una taparía a la otra."""
    pk = pres.part.package
    pres.part.rename_slide_parts([e.rId for e in pres.slides._sldIdLst])
    partes = list(pk.iter_parts())
    todos, vistos = {p.partname for p in partes}, set()
    for p in partes:
        if p.partname in vistos:
            raiz, ext = re.match(r'(.*?)\d*(\.\w+)$', p.partname).groups()
            n = 1
            while '%s%d%s' % (raiz, n, ext) in todos:
                n += 1
            p.partname = PackURI('%s%d%s' % (raiz, n, ext))
            todos.add(p.partname)
        vistos.add(p.partname)
    for rels in (pk._rels, *(p.rels for p in partes)):
        for r in rels.values():
            for k in ('target_partname', 'target_ref'):          # python-pptx recuerda el nombre anterior
                r.__dict__.pop(k, None)


# ----- foto para deshacer -----
def foto(d):
    m = d.slide_layout.slide_master; p = parte(d.part, RT.COMMENTS); o = parte(d.part, RT.NOTES_SLIDE)
    return {'o': o, 'oc': copy.deepcopy(o._element.find(qn('p:cSld'))) if o is not None else None, 'd': d, 'c': copy.deepcopy(d.element.find(qn('p:cSld'))), 't': [copy.deepcopy(e) for e in _trans(d)], 'n': p.blob if p is not None else None, 'l': _rel_dis(d)._target, 'm': m, 'tema': parte(m.part, RT.THEME).blob, 'bg': copy.deepcopy(m.element.find(qn('p:cSld') + '/' + qn('p:bg')))}
def revelar(f):
    d = f['d']; v = d.element.find(qn('p:cSld')); v.getparent().replace(v, copy.deepcopy(f['c'])); d.__dict__.pop('shapes', None); d.__dict__.pop('placeholders', None); _meter(d, [copy.deepcopy(e) for e in f['t']]); _enlazar(d, f['l'])
    if parte(d.part, RT.NOTES_SLIDE) is not f['o']:
        _soltar_orador(d)
        if f['o'] is not None: d.part.relate_to(f['o'], RT.NOTES_SLIDE)
    if f['o'] is not None:
        v = f['o']._element.find(qn('p:cSld')); v.getparent().replace(v, copy.deepcopy(f['oc']))
        for k in ('shapes', 'placeholders'): f['o'].notes_slide.__dict__.pop(k, None)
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


# ----- objetos: girar, alinear y agrupar (medidas en EMU) -----
def girado(x, y, cx, cy, g):
    """El punto (x, y) girado g grados alrededor de (cx, cy), en el sentido del reloj."""
    r = math.radians(g); u, v = x - cx, y - cy; return cx + u * math.cos(r) - v * math.sin(r), cy + u * math.sin(r) + v * math.cos(r)
def limites(f):
    """(x0, y0, x1, y1) de lo que ocupa la figura en la diapositiva, ya girada."""
    x, y, w, h = f.left, f.top, f.width, f.height; r = math.radians(f.rotation or 0); a, b = abs(w * math.cos(r)) + abs(h * math.sin(r)), abs(w * math.sin(r)) + abs(h * math.cos(r))
    return x + (w - a) / 2, y + (h - b) / 2, x + (w + a) / 2, y + (h + b) / 2
def _caja(f, x, y, w, h): f.left, f.top, f.width, f.height = (int(round(v)) for v in (x, y, w, h))
def _mover(f, dx, dy):
    if round(dx) or round(dy): _caja(f, f.left + dx, f.top + dy, f.width, f.height)
def girar(f, g):
    """Suma g grados al giro (0 lo quita). Las líneas giran sus puntas."""
    if f._element.tag == qn('p:cxnSp') and g:
        (a, b), (c, d) = puntas(f); mx, my = (a + c) / 2, (b + d) / 2; return poner_puntas(f, *(tuple(round(v) for v in girado(x, y, mx, my, g)) for x, y in ((a, b), (c, d))))
    if g or f.rotation: _caja(f, f.left, f.top, f.width, f.height); f.rotation = f.rotation + g if g else 0      # un marcador heredado necesita su propia posición para girar
def acomodar(fs, modo, W, H):
    """Alinea ('l', 'c', 'r', 't', 'm', 'b') o reparte ('h', 'v') las figuras; una sola se acomoda en la diapositiva de W x H."""
    c = [limites(f) for f in fs]; X0, Y0, X1, Y1 = (0, 0, W, H) if len(fs) == 1 else (min(q[0] for q in c), min(q[1] for q in c), max(q[2] for q in c), max(q[3] for q in c))
    if modo in ('h', 'v') and len(fs) > 1:
        k = modo == 'v'; l = sorted(zip(fs, c), key=lambda z: z[1][k]); pos = l[0][1][k]; hueco = (max(q[2 + k] for q in c) - pos - sum(q[2 + k] - q[k] for q in c)) / (len(l) - 1)
        for f, q in l: _mover(f, *((0, pos - q[1]) if k else (pos - q[0], 0))); pos += q[2 + k] - q[k] + hueco
        return
    modo = {'h': 'c', 'v': 'm'}.get(modo, modo)
    for f, q in zip(fs, c): _mover(f, {'l': X0 - q[0], 'c': (X0 + X1 - q[0] - q[2]) / 2, 'r': X1 - q[2]}.get(modo, 0), {'t': Y0 - q[1], 'm': (Y0 + Y1 - q[1] - q[3]) / 2, 'b': Y1 - q[3]}.get(modo, 0))
def agrupar(d, fs):
    """Mete las figuras en un grupo nuevo sin moverlas de lugar; devuelve el id del grupo."""
    t = d.shapes._spTree; es = sorted((f._element for f in fs), key=t.index); c = [limites(f) for f in fs]; x, y = min(q[0] for q in c), min(q[1] for q in c); n = d.shapes._next_shape_id
    v = tuple(int(round(z)) for z in (x, y, max(q[2] for q in c) - x, max(q[3] for q in c) - y)) * 2
    g = parse_xml('<p:grpSp xmlns:p="%s" xmlns:a="%s"><p:nvGrpSpPr><p:cNvPr id="%d" name="Grupo %d"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/><a:chOff x="%d" y="%d"/><a:chExt cx="%d" cy="%d"/></a:xfrm></p:grpSpPr></p:grpSp>' % (PM, A, n, n, *v))
    es[-1].addnext(g); g.extend(es); return n
def desagrupar(d, f):
    """Saca las figuras del grupo y las deja donde se ven; devuelve sus ids."""
    g = f._element; x = g.find(qn('p:grpSpPr') + '/' + qn('a:xfrm')); n = lambda e, k: int(e.get(k)) if e is not None else 0; o, e, co, ce = (x.find(qn('a:' + k)) if x is not None else None for k in ('off', 'ext', 'chOff', 'chExt'))
    ox, oy, ew, eh, cx, cy, cw, ch = n(o, 'x'), n(o, 'y'), n(e, 'cx'), n(e, 'cy'), n(co, 'x'), n(co, 'y'), n(ce, 'cx'), n(ce, 'cy'); kx, ky = ew / cw if cw else 1, eh / ch if ch else 1; r = f.rotation or 0; ids = []
    for h in f.shapes:
        if None in (h.left, h.top, h.width, h.height): continue
        w, a = h.width * kx, h.height * ky; mx, my = girado(ox + (h.left - cx) * kx + w / 2, oy + (h.top - cy) * ky + a / 2, ox + ew / 2, oy + eh / 2, r); _caja(h, mx - w / 2, my - a / 2, w, a); ids.append(h.shape_id)
        if r: h.rotation = (h.rotation or 0) + r
    for h in [h for h in g if etree.QName(h).localname not in ('nvGrpSpPr', 'grpSpPr', 'extLst')]: g.addprevious(h)
    g.getparent().remove(g); return ids


# ----- tablas -----
def _tbl(f): return f._element.find('.//' + qn('a:tbl'))
def unidas(f): return any(int(tc.get('gridSpan', 1)) > 1 or int(tc.get('rowSpan', 1)) > 1 or tc.get('hMerge') in ('1', 'true') or tc.get('vMerge') in ('1', 'true') for tc in _tbl(f).iter(qn('a:tc')))
def _vaciar(tc):
    """Deja la celda sin texto pero con el formato de su primer trozo."""
    b = tc.find(qn('a:txBody')); ps = b.findall(qn('a:p')) if b is not None else []
    if not ps: return
    for p in ps[1:]: b.remove(p)
    p = ps[0]; r = next((h.find(qn('a:rPr')) for h in p if h.tag in (qn('a:r'), qn('a:fld'))), None); fin = p.find(qn('a:endParaRPr'))
    for h in list(p):
        if h.tag not in (qn('a:pPr'), qn('a:endParaRPr')): p.remove(h)
    if fin is None and r is not None: fin = copy.deepcopy(r); fin.tag = qn('a:endParaRPr'); p.append(fin)
def _medir(f): t = _tbl(f); f.width = sum(int(g.get('w')) for g in t.find(qn('a:tblGrid')).findall(qn('a:gridCol'))); f.height = sum(int(r.get('h')) for r in t.findall(qn('a:tr')))
def _junto(e, a, despues):
    for x in e.findall(qn('a:extLst')): e.remove(x)       # sin los identificadores de la fila o columna copiada
    (a.addnext if despues else a.addprevious)(e); return e
def meter(f, eje, i, despues):
    """Agrega una fila ('f') o columna ('c') vacía antes o después de la i-ésima, con su mismo formato."""
    t = _tbl(f)
    if eje == 'f':
        r = t.findall(qn('a:tr'))[i]; n = _junto(copy.deepcopy(r), r, despues)
        for c in n.findall(qn('a:tc')): _vaciar(c)
    else:
        g = t.find(qn('a:tblGrid')).findall(qn('a:gridCol'))[i]; _junto(copy.deepcopy(g), g, despues)
        for r in t.findall(qn('a:tr')): c = r.findall(qn('a:tc'))[i]; _vaciar(_junto(copy.deepcopy(c), c, despues))
    _medir(f)
def sacar(f, eje, i):
    """Quita la i-ésima fila ('f') o columna ('c')."""
    t = _tbl(f)
    if eje == 'f': t.remove(t.findall(qn('a:tr'))[i])
    else:
        g = t.find(qn('a:tblGrid')); g.remove(g.findall(qn('a:gridCol'))[i])
        for r in t.findall(qn('a:tr')): r.remove(r.findall(qn('a:tc'))[i])
    _medir(f)


# ----- números de diapositiva -----
def numeros(d): return [f for f in d.shapes if f.is_placeholder and _ph(f).get('type') == 'sldNum']
def hay_numeros(pres): return any(numeros(d) for d in pres.slides)
def poner_numero(d, n):
    """Pone el marcador del número de diapositiva (un campo slidenum que muestra n) en el lugar que le da su diseño."""
    l = next((p for p in d.slide_layout.placeholders if _ph(p).get('type') == 'sldNum'), None); m = next((p for p in d.slide_layout.slide_master.placeholders if _ph(p).get('type') == 'sldNum'), None); q = l if l is not None else m; i = d.shapes._next_shape_id
    sp = parse_xml('<p:sp xmlns:p="%s" xmlns:a="%s"><p:nvSpPr><p:cNvPr id="%d" name="Número de diapositiva %d"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr/></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p>%s<a:fld id="{%s}" type="slidenum"><a:rPr lang="es-MX"%s/><a:t>%d</a:t></a:fld></a:p></p:txBody></p:sp>'
                   % (PM, A, i, i, '' if q is not None else '<a:pPr algn="r"/>', str(uuid.uuid4()).upper(), '' if q is not None else ' sz="1200"', n))
    sp.find('.//' + qn('p:nvPr')).append(copy.deepcopy(_ph(q)) if q is not None else parse_xml('<p:ph xmlns:p="%s" type="sldNum" sz="quarter"/>' % PM))
    if l is None:           # sin lugar en el diseño: la posición del patrón o la esquina de abajo
        x = m._element.find(qn('p:spPr') + '/' + qn('a:xfrm')) if m is not None else None; pr = d.part.package.presentation_part.presentation; W, H = pr.slide_width, pr.slide_height
        sp.find(qn('p:spPr')).append(copy.deepcopy(x) if x is not None else parse_xml('<a:xfrm xmlns:a="%s"><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>' % (A, W * .72, H * .92, W * .24, H * .06)))
    d.shapes._spTree.insert_element_before(sp, 'p:extLst')
def numerar(pres, on):
    """Pone o quita el número en todas las diapositivas."""
    for n, d in enumerate(pres.slides, 1):
        l = numeros(d)
        if on and not l: poner_numero(d, n)
        for f in () if on else l: f._element.getparent().remove(f._element)


# ----- duplicar diapositiva -----
def duplicar(pres, d):
    """Copia la diapositiva, con sus notas, al final de la presentación; devuelve la copia."""
    n = pres.slides.add_slide(d.slide_layout); e = n.element; pk = d.part.package; rels = n.part.rels
    for h in list(e): e.remove(h)
    for k, v in d.element.attrib.items(): e.set(k, v)
    e.extend(copy.deepcopy(h) for h in d.element); n.__dict__.pop('shapes', None); n.__dict__.pop('placeholders', None)
    for c in e.iter('{http://schemas.microsoft.com/office/powerpoint/2010/main}creationId'): c.set('val', str(random.randint(1, 2 ** 31)))
    rels._rels.clear()
    for k, r in d.part.rels.items():
        if r.reltype == RT.NOTES_SLIDE or 'comments' in r.reltype.lower(): continue
        t = r._target
        if r.reltype == RT.CHART:           # cada gráfica pertenece a una sola diapositiva
            t = ChartPart.load(pk.next_partname(ChartPart.partname_template), r.target_part.content_type, pk, r.target_part.blob)
            for q, z in r.target_part.rels.items(): t.rels._rels[q] = _Relationship(t.rels._base_uri, q, z.reltype, z._target_mode, z._target)
        rels._rels[k] = _Relationship(rels._base_uri, k, r.reltype, r._target_mode, t)
    if d.has_notes_slide:
        a, b = d.notes_slide, n.notes_slide
        v = b.element.find(qn('p:cSld')); v.getparent().replace(v, copy.deepcopy(a.element.find(qn('p:cSld'))))
        for k in ('shapes', 'placeholders'): b.__dict__.pop(k, None)
        rels = b.part.rels; rels._rels.clear()          # con los mismos identificadores, para sus enlaces e imágenes
        for k, r in a.part.rels.items():
            rels._rels[k] = _Relationship(rels._base_uri, k, r.reltype, r._target_mode, n.part if r.reltype == RT.SLIDE else r._target)
    return n
