"""Pasa el modelo neutro de intermedio.py a un .docx nuevo: así se abren ODT, RTF, .doc y HTML. Sin GTK."""
import io, re
from docx.opc.constants import CONTENT_TYPE as CT, RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.shared import Pt
from lxml import etree
import documento as D
from documento import NS, esc, parse_xml, qn, val
from intermedio import (LADOS, LADO_WORD, LETRA, PARRAFO, RESALTES, Ancla, Campo, Celda, Comentario, Corrida, Estilo, Imagen, Nota, Parrafo,
                        Salto, Tabla, a_png, diferencia, limpio, rejilla, tipo_imagen, url_buena)
from notas import VACIO

ESPACIOS = ' '.join('xmlns:%s="%s"' % x for x in {**NS, 'pic': 'http://schemas.openxmlformats.org/drawingml/2006/picture'}.items())
ALREVES = {v: k for k, v in RESALTES.items()}
CLASE = {'png': 'png', 'jpg': 'jpeg', 'gif': 'gif', 'bmp': 'bmp', 'tif': 'tiff', 'emf': 'x-emf', 'wmf': 'x-wmf'}
FORMATOS = {'decimal', 'lowerLetter', 'upperLetter', 'lowerRoman', 'upperRoman', 'decimalZero', 'bullet', 'none'}


def tw(x): return str(int(round(x * 20)))
def si(n, v): return '<w:%s/>' % n if v else '<w:%s w:val="0"/>' % n


def rpr(f, base):
    """Hijos de w:rPr con lo que cambia de `base`, en el orden del esquema."""
    d = diferencia(f, base, LETRA)
    r = []
    if d.get('fuente'): r.append('<w:rFonts w:ascii="{0}" w:hAnsi="{0}" w:cs="{0}" w:eastAsia="{0}"/>'.format(esc(limpio(d['fuente']))))
    for k in ('b', 'i', 'caps', 'smallCaps', 'strike', 'vanish'):
        if k in d: r.append(si(k, d[k]))
    if 'color' in d: r.append('<w:color w:val="%s"/>' % (d['color'] or 'auto'))
    if 'sz' in d: r.append('<w:sz w:val="{0}"/><w:szCs w:val="{0}"/>'.format(max(int(round(d['sz'] * 2)), 2)))
    fondo = d.get('fondo')
    if 'fondo' in d and (fondo in ALREVES or not fondo): r.append('<w:highlight w:val="%s"/>' % ALREVES.get(fondo, 'none'))
    if 'u' in d: r.append('<w:u w:val="%s"/>' % ('single' if d['u'] else 'none'))
    if 'fondo' in d and fondo not in ALREVES: r.append('<w:shd w:val="clear" w:color="auto" w:fill="%s"/>' % (fondo or 'auto'))
    if 'vert' in d: r.append('<w:vertAlign w:val="%s"/>' % (d['vert'] or 'baseline'))
    return ''.join(r)


def borde_xml(n, b, espacio=0):
    if not b: return '<w:%s w:val="nil"/>' % n
    return '<w:%s w:val="%s" w:sz="%d" w:space="%d" w:color="%s"/>' % (n, b[0], min(max(round(b[1] * 8), 2), 96), espacio, b[2] or 'auto')


def ppr(p, base, extra='', num='', titulo=0):
    """Hijos de w:pPr con lo que cambia de `base`; `extra` va primero (el estilo) y `num` en su lugar."""
    d = diferencia(p, base, PARRAFO)
    r = [extra]
    if 'junto' in d: r.append(si('keepNext', d['junto']))
    if 'salto' in d: r.append(si('pageBreakBefore', d['salto']))
    r.append(num)
    if 'bordes' in d:
        b = {x[0]: x[1:] for x in d['bordes']}
        r.append('<w:pBdr>%s</w:pBdr>' % ''.join(borde_xml(LADO_WORD[l], b.get(l), 1) for l in LADOS if l in b or not b))
    if 'sombra' in d: r.append('<w:shd w:val="clear" w:color="auto" w:fill="%s"/>' % (d['sombra'] or 'auto'))
    if 'tabs' in d:
        quita = [x for x in base.get('tabs', ()) if x[0] not in {y[0] for y in d['tabs']}]
        t = ['<w:tab w:val="clear" w:pos="%s"/>' % tw(x[0]) for x in quita]
        t += ['<w:tab w:val="%s"%s w:pos="%s"/>' % (x[1], {'.': ' w:leader="dot"', '-': ' w:leader="hyphen"', '_': ' w:leader="underscore"'}.get(x[2], ''),
                                                    tw(x[0])) for x in d['tabs']]
        if t: r.append('<w:tabs>%s</w:tabs>' % ''.join(t))
    if 'rtl' in d: r.append(si('bidi', d['rtl']))
    s = ''
    if 'antes' in d: s += ' w:before="%s"' % tw(max(d['antes'], 0))
    if 'despues' in d: s += ' w:after="%s"' % tw(max(d['despues'], 0))
    if 'linea' in d:
        l = d['linea']
        s += ' w:line="%d" w:lineRule="auto"' % max(round(l * 240), 20) if not isinstance(l, tuple) else ' w:line="%s" w:lineRule="%s"' % (tw(max(l[1], 1)),
                'exact' if l[0] == 'exacto' else 'atLeast')
    if s: r.append('<w:spacing%s/>' % s)
    s = ''
    if 'izq' in d: s += ' w:left="%s"' % tw(d['izq'])
    if 'der' in d: s += ' w:right="%s"' % tw(d['der'])
    if 'pri' in d: s += ' w:firstLine="%s"' % tw(d['pri']) if d['pri'] >= 0 else ' w:hanging="%s"' % tw(-d['pri'])
    if s: r.append('<w:ind%s/>' % s)
    if 'contextual' in d: r.append(si('contextualSpacing', d['contextual']))
    if 'jc' in d or 'rtl' in d:
        j = p.get('jc', 'left')
        if p.get('rtl') and j in ('left', 'right'): j = 'left' if j == 'right' else 'right'
        r.append('<w:jc w:val="%s"/>' % j)
    if titulo: r.append('<w:outlineLvl w:val="%d"/>' % (titulo - 1))
    return ''.join(r)


def armar(doc):
    """Doc -> los bytes de un .docx."""
    return _Armador(doc).todo()


class _Armador:
    def __init__(s, doc):
        s.x, s.d = doc, D.Documento()
        s.parte = s.d.parte
        s.n_img = s.n_marca = 0
        s.imagenes, s.notas = {}, {}
        s.puestas = set()

    def todo(s):
        x, d = s.x, s.d
        s._estilos()
        s._listas()
        for e in list(d.cuerpo):
            if e.tag != qn('w:sectPr'): d.cuerpo.remove(e)
        nuevos = s.elementos(x.bloques)
        if not nuevos or nuevos[-1].tag == qn('w:tbl'): nuevos.append(parse_xml('<w:p %s/>' % ESPACIOS))
        for i, e in enumerate(nuevos): d.cuerpo.insert(i, e)
        s._hoja()
        for final, (p, raiz) in s.notas.items(): p._blob = etree.tostring(raiz, xml_declaration=True, encoding='UTF-8', standalone=True)
        c = d.d.core_properties
        c.title, c.author = x.titulo[:250], x.autor[:250]
        b = io.BytesIO()
        d.d.save(b)
        return b.getvalue()

    # ----- estilos y listas -----
    def _estilos(s):
        x, raiz = s.x, s.parte.styles.element
        normal = x.estilos.setdefault('Normal', Estilo('Normal', {}, {}))
        r = raiz.find(qn('w:docDefaults'))
        nuevo = parse_xml('<w:docDefaults %s><w:rPrDefault><w:rPr>%s</w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults>'
                          % (ESPACIOS, rpr({**LETRA, 'fuente': normal.f.get('fuente') or 'Arial', 'sz': 11.0}, {'sz': 0})))
        if r is not None: raiz.replace(r, nuevo)
        s.ids = {'Normal': s.d.estilos.normal}
        idioma = re.fullmatch(r'[A-Za-z]{2,3}(-[A-Za-z0-9]{2,8})?', x.idioma or '')
        fuente = {'fuente': normal.f.get('fuente') or 'Arial'}
        s._poner(s.d.estilos.normal, ppr(normal.p, {}), rpr({**normal.f, **fuente}, {'sz': 0}) + '<w:lang w:val="%s"/>' % (idioma[0] if idioma else 'es-MX'))
        por_nombre = {val(e.find(qn('w:name')), d='').lower(): e.get(qn('w:styleId')) for e in raiz.findall(qn('w:style'))
                      if e.get(qn('w:type')) == 'paragraph'}
        usados = {e.get(qn('w:styleId')) for e in raiz.findall(qn('w:style'))}
        for k, e in x.estilos.items():
            if e is normal: continue
            nombre = limpio(e.nombre).strip()[:200] or 'Estilo'
            i = por_nombre.get(nombre.lower())
            if i is None:
                i = b = re.sub(r'[^A-Za-z0-9]', '', nombre) or 'Estilo'
                n = 1
                while i in usados: n, i = n + 1, b + str(n)
                raiz.append(parse_xml('<w:style %s w:type="paragraph" w:customStyle="1" w:styleId="%s"><w:name w:val="%s"/><w:basedOn w:val="%s"/><w:qFormat/></w:style>' % (ESPACIOS, i, esc(nombre), s.ids['Normal'])))
                usados.add(i)
                por_nombre[nombre.lower()] = i
            s.ids[k] = i
            if i != s.ids['Normal']: s._poner(i, ppr(e.p, normal.p, titulo=e.titulo), rpr(e.f, {**normal.f, **fuente}))
        s.d.estilos.leer()
        s.normal = normal

    def _poner(s, i, p, r):
        e = s.d.estilos.e.get(i)
        if e is None: e = next(x for x in s.parte.styles.element.findall(qn('w:style')) if x.get(qn('w:styleId')) == i)
        for n in ('pPr', 'rPr'):
            for h in e.findall(qn('w:' + n)): e.remove(h)
        b = e.find(qn('w:basedOn'))
        if b is not None and i != s.ids['Normal']: b.set(qn('w:val'), s.ids['Normal'])
        for x, n in ((p, 'pPr'), (r, 'rPr')):
            if x: e.append(parse_xml('<w:%s %s>%s</w:%s>' % (n, ESPACIOS, x, n)))

    def _listas(s):
        n, s.nums, grupos = s.d._numeracion(), {}, {}
        for h in list(n): n.remove(h)
        abst, nums = [], []
        for k, l in s.x.listas.items():
            g = l.grupo or k
            if g not in grupos:
                a = grupos[g] = len(grupos)
                abst.append('<w:abstractNum w:abstractNumId="%d"><w:multiLevelType w:val="hybridMultilevel"/>%s</w:abstractNum>'
                            % (a, ''.join(s._nivel(i, v) for i, v in enumerate(l.niveles[:9]))))
            s.nums[k] = len(nums) + 1
            ini = ''.join('<w:lvlOverride w:ilvl="%d"><w:startOverride w:val="%d"/></w:lvlOverride>' % (i, max(v, 0)) for i, v in sorted(l.inicios.items())
                          if 0 <= i < 9)
            nums.append('<w:num w:numId="%d"><w:abstractNumId w:val="%d"/>%s</w:num>' % (s.nums[k], grupos[g], ini))
        n.extend(parse_xml('<w:numbering %s>%s</w:numbering>' % (ESPACIOS, ''.join(abst + nums))))
        s.d.estilos.leer()

    @staticmethod
    def _nivel(i, v):
        ind = ' w:left="%s"' % tw(v.izq) + (' w:firstLine="%s"' % tw(v.pri) if v.pri >= 0 else ' w:hanging="%s"' % tw(-v.pri))
        f = v.formato if v.formato in FORMATOS else 'decimal'
        return ('<w:lvl w:ilvl="%d"><w:start w:val="%d"/><w:numFmt w:val="%s"/><w:lvlText w:val="%s"/><w:lvlJc w:val="left"/><w:pPr><w:ind%s/></w:pPr></w:lvl>'
                % (i, max(v.inicio, 0), f, esc(limpio(v.texto)), ind))

    # ----- cuerpo -----
    def elementos(s, bloques):
        t = s.bloques(bloques)
        return list(parse_xml('<w:body %s>%s</w:body>' % (ESPACIOS, t)))

    def bloques(s, bloques, celda=False):
        r = []
        for b in bloques:
            if isinstance(b, Tabla):
                if r and r[-1].endswith('</w:tbl>'): r.append('<w:p/>')       # dos tablas seguidas se unirían en una
                r.append(s.tabla(b))
            else: r.append(s.parrafo(b))
        if celda and (not r or r[-1].endswith('</w:tbl>')): r.append('<w:p/>')
        return ''.join(x for x in r)

    def parrafo(s, p, inicio=''):
        e = s.x.estilos.get(p.estilo) or s.normal
        base, num = {**PARRAFO, **e.p}, ''
        if p.lista and p.lista[0] in s.nums:
            v = s.x.listas[p.lista[0]].niveles[min(p.lista[1], 8)]
            base.update(izq=v.izq, pri=v.pri)
            num = '<w:numPr><w:ilvl w:val="%d"/><w:numId w:val="%d"/></w:numPr>' % (min(p.lista[1], 8), s.nums[p.lista[0]])
        i = s.ids.get(p.estilo, s.ids['Normal'])
        x = ppr({**PARRAFO, **p.p} if p.p else base, base, '<w:pStyle w:val="%s"/>' % i if i != s.ids['Normal'] else '', num)
        f = {**LETRA, **e.f}
        f['fuente'] = f['fuente'] or s.normal.f.get('fuente') or 'Arial'
        r, url = [inicio], None
        for q in p.partes:
            u = getattr(q, 'url', '')
            if u != (url or ''):
                if url: r.append('</w:hyperlink>')
                url = s._abre(u, r) if u else None
            r.append(s.parte_xml(q, f))
        if url: r.append('</w:hyperlink>')
        return '<w:p>%s%s</w:p>' % ('<w:pPr>%s</w:pPr>' % x if x else '', ''.join(r))

    def _abre(s, u, r):
        """Empieza un enlace; devuelve la dirección, o None si no es segura."""
        v = url_buena(u)
        if not v: return None
        if v[0] == '#': r.append('<w:hyperlink w:anchor="%s">' % esc(s._marcador(v[1:])))
        else: r.append('<w:hyperlink r:id="%s">' % s.parte.relate_to(v, RT.HYPERLINK, is_external=True))
        return u

    @staticmethod
    def _marcador(n): return re.sub(r'\W', '_', limpio(n))[:40] or '_'

    def parte_xml(s, q, base):
        if isinstance(q, Corrida):
            f = rpr({**base, **q.f}, base)
            c = ''.join({'\t': '<w:tab/>', '\n': '<w:br/>', '\u2011': '<w:noBreakHyphen/>', '\u00ad': '<w:softHyphen/>', '': ''}.get(t) or
                        ('<w:t xml:space="preserve">%s</w:t>' % esc(t) if t else '') for t in re.split('([\t\n\u2011\u00ad])', limpio(q.texto)))
            return '<w:r>%s%s</w:r>' % ('<w:rPr>%s</w:rPr>' % f if f else '', c)
        if isinstance(q, Imagen): return s.imagen(q)
        if isinstance(q, Salto): return '<w:r><w:br w:type="%s"/></w:r>' % ('column' if q.tipo == 'columna' else 'page')
        if isinstance(q, Campo):
            f = rpr({**base, **q.f}, base)
            return '<w:fldSimple w:instr=" %s "><w:r>%s<w:t>1</w:t></w:r></w:fldSimple>' % ('PAGE' if q.tipo == 'pagina' else 'NUMPAGES', '<w:rPr>%s</w:rPr>'
                    % f if f else '')
        if isinstance(q, Ancla):
            n = s._marcador(q.nombre)
            if n in s.puestas: return ''
            s.puestas.add(n)
            s.n_marca += 1
            return '<w:bookmarkStart w:id="{0}" w:name="{1}"/><w:bookmarkEnd w:id="{0}"/>'.format(s.n_marca, esc(n))
        if isinstance(q, Nota): return s.nota(q)
        if isinstance(q, Comentario):
            c = s.d.d.comments.add_comment(limpio(q.texto), author=limpio(q.autor) or 'Oficina', initials=(limpio(q.autor) or 'O')[:1])
            return '<w:r><w:commentReference w:id="%d"/></w:r>' % c.comment_id
        return ''

    def nota(s, q):
        clase = 'endnote' if q.final else 'footnote'
        if s.parte is not s.d.parte: return ''               # Word no permite notas dentro de notas ni en encabezados
        if q.final not in s.notas:
            v = VACIO.replace('footnote', clase)
            p = Part(PackURI('/word/%ss.xml' % clase), CT.WML_ENDNOTES if q.final else CT.WML_FOOTNOTES, v.encode(), s.parte.package)
            s.parte.relate_to(p, RT.ENDNOTES if q.final else RT.FOOTNOTES)
            s.notas[q.final] = p, parse_xml(v)
        p, raiz = s.notas[q.final]
        i = len(raiz) - 1
        s.parte = p
        marca = '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr>%s</w:r>'
        bloques = q.bloques or [Parrafo()]
        t = [s.parrafo(b, marca % ('<w:%sRef/>' % clase) + '<w:r><w:t xml:space="preserve"> </w:t></w:r>' if k == 0 else '') if isinstance(b, Parrafo)
             else s.tabla(b) for k, b in enumerate(bloques)]
        s.parte = s.d.parte
        raiz.append(parse_xml('<w:%s %s w:id="%d">%s</w:%s>' % (clase, ESPACIOS, i, ''.join(t), clase)))
        return marca % ('<w:%sReference w:id="%d"/>' % (clase, i))

    def imagen(s, q):
        datos, t = q.datos, tipo_imagen(q.datos)
        if t not in CLASE:
            datos, t = a_png(datos), 'png'
            if datos is None:
                s.x.pierde('algunas imágenes en un formato desconocido')
                return ''
        if t in ('emf', 'wmf'): s.x.pierde('la vista de algunas imágenes EMF o WMF: se conservan, pero solo se ven en otros programas')
        k = hash(datos), len(datos)
        if k not in s.imagenes:
            s.imagenes[k] = Part(PackURI('/word/media/imagen%d.%s' % (len(s.imagenes) + 1, 'jpeg' if t == 'jpg' else t)), 'image/' + CLASE[t], datos,
                                 s.parte.package)
        rid = s.parte.relate_to(s.imagenes[k], RT.IMAGE)
        s.n_img += 1
        n = s.n_img
        w, h = q.w, q.h
        if w <= 0 or h <= 0: w, h = 72, 72
        x, y = (max(min(int(v * 12700), 27_000_000), 12700) for v in (w, h))
        graf = ('<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="{n}" name="Imagen {n}"/><pic:cNvPicPr/></pic:nvPicPr>'
                '<pic:blipFill><a:blip r:embed="{r}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{x}" cy="{y}"/></a:xfrm>'
                '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>').format(n=n, r=rid, x=x, y=y)
        doc = '<wp:docPr id="%d" name="Imagen %d" descr="%s"/><wp:cNvGraphicFramePr/>' % (n, n, esc(limpio(q.alt)))
        if not q.lugar: return '<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="%d" cy="%d"/>%s%s</wp:inline></w:drawing></w:r>' % (x, y, doc, graf)
        l, pos = q.lugar, ''
        for eje, tag, de in (('h', 'positionH', 'column'), ('v', 'positionV', 'paragraph')):
            rel, dx, al = l[eje]
            pos += '<wp:%s relativeFrom="%s">%s</wp:%s>' % (tag, esc(rel or de), '<wp:align>%s</wp:align>' % al
                                                            if al in ('left', 'center', 'right', 'top', 'bottom') else '<wp:posOffset>%d</wp:posOffset>'
                                                            % int(dx * 12700), tag)
        return ('<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="%d" behindDoc="%d" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>%s'
                '<wp:extent cx="%d" cy="%d"/><wp:effectExtent l="0" t="0" r="0" b="0"/>%s%s%s</wp:anchor></w:drawing></w:r>'
                % (n, bool(l.get('detras')), pos, x, y, '<wp:wrapNone/>' if l.get('detras') else '<wp:wrapSquare wrapText="bothSides"/>', doc, graf))

    # ----- tablas -----
    def tabla(s, t):
        lugar, ocupa = rejilla(t)
        ncols = max([len(t.anchos)] + [c + x.cols for x, _, c in lugar] + [1])
        anchos = [max(a, 1) for a in t.anchos] + [36] * (ncols - len(t.anchos))
        todos = [x.bordes.get(l) for x, _, _ in lugar for l in LADOS]
        comun = max(set(todos), key=lambda b: (todos.count(b), b is not None)) if todos else None       # el más usado va en la tabla
        m0 = lugar[0][0].margen if lugar else Celda().margen
        r = ['<w:tbl><w:tblPr><w:tblW w:w="%s" w:type="dxa"/>' % tw(sum(anchos))]
        if t.jc in ('center', 'right'): r.append('<w:jc w:val="%s"/>' % t.jc)
        if t.sangria: r.append('<w:tblInd w:w="%s" w:type="dxa"/>' % tw(t.sangria))
        r.append('<w:tblBorders>%s</w:tblBorders><w:tblLayout w:type="fixed"/>'
                 % ''.join(borde_xml(n, comun) for n in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV')))
        r.append('<w:tblCellMar>%s</w:tblCellMar></w:tblPr>' % s._margen(m0))
        r.append('<w:tblGrid>%s</w:tblGrid>' % ''.join('<w:gridCol w:w="%s"/>' % tw(a) for a in anchos))
        empieza = {(i, c): x for x, i, c in lugar}
        for i, f in enumerate(t.filas):
            pr = '<w:trHeight w:val="%s"/>' % tw(f.alto) if f.alto > 0 else ''
            r.append('<w:tr>' + ('<w:trPr>%s%s</w:trPr>' % (pr, '<w:tblHeader/>' if f.titulo else '') if pr or f.titulo else ''))
            c = 0
            while c < ncols:
                x = ocupa.get((i, c))
                n = x.cols if x else 1
                a = sum(anchos[c:c + n])
                if x is None: r.append('<w:tc><w:tcPr><w:tcW w:w="%s" w:type="dxa"/></w:tcPr><w:p/></w:tc>' % tw(a))
                else: r.append(s.celda(x, a, comun, m0, empieza.get((i, c)) is x))
                c += n
            r.append('</w:tr>')
        return ''.join(r) + '</w:tbl>'

    @staticmethod
    def _margen(m): return ''.join('<w:%s w:w="%s" w:type="dxa"/>' % (n, tw(max(v, 0))) for n, v in zip(('top', 'left', 'bottom', 'right'), m))

    def celda(s, x, ancho, comun, m0, primera):
        r = ['<w:tc><w:tcPr><w:tcW w:w="%s" w:type="dxa"/>' % tw(ancho)]
        if x.cols > 1: r.append('<w:gridSpan w:val="%d"/>' % x.cols)
        if x.filas > 1: r.append('<w:vMerge w:val="restart"/>' if primera else '<w:vMerge/>')
        b = ''.join(borde_xml(LADO_WORD[l], x.bordes.get(l)) for l in LADOS if x.bordes.get(l) != comun)
        if b: r.append('<w:tcBorders>%s</w:tcBorders>' % b)
        if x.fondo: r.append('<w:shd w:val="clear" w:color="auto" w:fill="%s"/>' % x.fondo)
        if x.margen != m0: r.append('<w:tcMar>%s</w:tcMar>' % s._margen(x.margen))
        if x.valign != 'top': r.append('<w:vAlign w:val="%s"/>' % x.valign)
        r.append('</w:tcPr>%s</w:tc>' % (s.bloques(x.bloques, True) if primera else '<w:p/>'))
        return ''.join(r)

    # ----- hoja, encabezado y pie -----
    def _hoja(s):
        h, sec = s.x.hoja, s.d.d.sections[0]
        lim = lambda v, a, b: Pt(round(min(max(v, a), b), 2))
        sec.page_width, sec.page_height = lim(h.w, 72, 1584), lim(h.h, 72, 1584)
        sec.orientation = 1 if h.w > h.h else 0
        sec.left_margin, sec.right_margin, sec.top_margin, sec.bottom_margin = (lim(v, 0, 1000) for v in (h.izq, h.der, h.arriba, h.abajo))
        sec.header_distance, sec.footer_distance = lim(h.enc, 0, 700), lim(h.pie, 0, 700)
        if h.columnas > 1: s.d.poner_columnas(min(h.columnas, 9))
        if h.fondo and h.fondo != 'FFFFFF': s.d.pintar_pagina(h.fondo)
        x = s.x
        if 'primera' in x.encabezados or 'primera' in x.pies: sec.different_first_page_header_footer = True
        if 'pares' in x.encabezados or 'pares' in x.pies: s.d.d.settings.odd_and_even_pages_header_footer = True
        for d, n in ((x.encabezados, 'header'), (x.pies, 'footer')):
            for k, pre in (('normal', ''), ('primera', 'first_page_'), ('pares', 'even_page_')):
                if k not in d: continue
                e = getattr(sec, pre + n)
                e.is_linked_to_previous = False
                s.parte = e.part
                for v in list(e._element): e._element.remove(v)
                l = s.elementos(d[k])
                if not l or l[-1].tag == qn('w:tbl'): l.append(parse_xml('<w:p %s/>' % ESPACIOS))
                e._element.extend(l)
        s.parte = s.d.parte
