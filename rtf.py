"""Leer y escribir texto enriquecido (.rtf) con el modelo neutro. Sin GTK y sin programas externos."""
import codecs, re, struct
from intermedio import (LADOS, LADO_WORD, LETRA, MAX_CELDAS, PARRAFO, RESALTES, SIMBOLOS, Ancla, Campo, Celda, Comentario, Corrida, Doc, Estilo, Fila,
                        Imagen, Lista, Nivel, NoSeAbre, Nota, Parrafo, Salto, Tabla, a_png, agrega, limpio, numerar, puntos_de, recortar, rejilla,
                        sin_espacio, tipo_imagen, url_buena)

NFC = {'decimal': 0, 'upperRoman': 1, 'lowerRoman': 2, 'upperLetter': 3, 'lowerLetter': 4, 'decimalZero': 22, 'bullet': 23, 'none': 255}
DE_NFC = {v: k for k, v in NFC.items()}
LADO_RTF = {'arriba': 't', 'izq': 'l', 'abajo': 'b', 'der': 'r'}
LINEA = {'single': 'brdrs', 'double': 'brdrdb', 'dotted': 'brdrdot', 'dashed': 'brdrdash'}
DE_LINEA = {'brdrs': 'single', 'brdrth': 'single', 'brdrdb': 'double', 'brdrdot': 'dotted', 'brdrdash': 'dashed', 'brdrdashsm': 'dashed', 'brdrdashd': 'dashed', 'brdrdashdd': 'dashed',
            'brdrtriple': 'double', 'brdrhair': 'single', 'brdrsh': 'single', 'brdrwavy': 'single', 'brdremboss': 'single', 'brdrengrave': 'single', 'brdrinset': 'single', 'brdroutset': 'single'}


def tw(v): return int(round(v * 20))


def texto(t):
    """Escapa el texto; lo que no es ASCII va como \\u, con pares para lo que pasa de 16 bits."""
    r = []
    for c in limpio(t):
        if c in '\\{}': r.append('\\' + c)
        elif c == '\t': r.append('\\tab ')
        elif c == '\n': r.append('\\line ')
        elif c == '\u2011': r.append('\\_')
        elif c == '\u00ad': r.append('\\-')
        elif c == '\u00a0': r.append('\\~')
        elif ' ' <= c < '\x7f': r.append(c)
        else:
            for n in struct.unpack('<%dh' % (len(c.encode('utf-16-le')) // 2), c.encode('utf-16-le')): r.append('\\u%d?' % n)
    return ''.join(r)


# ----------------------------------------------------------------------------------------------------------------- escribir
class _Escritor:
    def __init__(s, doc):
        s.doc = doc
        s.fuentes, s.colores = {}, {}
        doc.estilos.setdefault('Normal', Estilo('Normal', {}, {}))
        s.normal = doc.estilos['Normal']
        s.fuente(s.normal.f.get('fuente') or 'Arial')
        s.estilos = {k: i for i, k in enumerate(sorted(doc.estilos, key=lambda k: k != 'Normal'))}
        s.listas = {k: i + 1 for i, k in enumerate(doc.listas)}
        s.n_marca = 0

    def fuente(s, f): return s.fuentes.setdefault(f or s.normal.f.get('fuente') or 'Arial', len(s.fuentes))
    def color(s, c): return s.colores.setdefault(c, len(s.colores) + 1) if c else 0

    def letra(s, f):
        f = {**LETRA, **f}
        r = ['\\f%d\\fs%d' % (s.fuente(f['fuente']), max(round(f['sz'] * 2), 2))]
        for k, c in (('b', 'b'), ('i', 'i'), ('u', 'ul'), ('strike', 'strike'), ('caps', 'caps'), ('smallCaps', 'scaps'), ('vanish', 'v')):
            if f[k]: r.append('\\' + c)
        if f['color']: r.append('\\cf%d' % s.color(f['color']))
        if f['fondo']: r.append(('\\highlight%d' if f['fondo'] in RESALTES.values() else '\\chshdng0\\chcbpat%d') % s.color(f['fondo']))
        if f['vert']: r.append('\\super' if f['vert'] == 'superscript' else '\\sub')
        return ''.join(r)

    def borde(s, b): return '\\%s\\brdrw%d\\brdrcf%d' % (LINEA[b[0]], min(max(tw(b[1]), 2), 255), s.color(b[2])) if b else '\\brdrnone'

    def forma(s, p, lista=None):
        p = {**PARRAFO, **p}
        r = ['\\rtlpar' if p['rtl'] else '', {'left': '\\ql', 'center': '\\qc', 'right': '\\qr', 'both': '\\qj'}[p['jc']]]
        if lista: r.append('\\ls%d\\ilvl%d' % (s.listas[lista[0]], lista[1]))
        for k, c in (('pri', 'fi'), ('izq', 'li'), ('der', 'ri'), ('antes', 'sb'), ('despues', 'sa')):
            if p[k] or lista and k in ('pri', 'izq'): r.append('\\%s%d' % (c, tw(p[k])))
        l = p['linea']
        if isinstance(l, tuple): r.append('\\sl%d\\slmult0' % (tw(l[1]) * (-1 if l[0] == 'exacto' else 1)))
        elif l != 1: r.append('\\sl%d\\slmult1' % round(l * 240))
        for k, c in (('junto', 'keepn'), ('salto', 'pagebb'), ('contextual', 'contextualspace')):
            if p[k]: r.append('\\' + c)
        for t in p['tabs']:
            r.append({'center': '\\tqc', 'right': '\\tqr', 'decimal': '\\tqdec'}.get(t[1], '') + {'.': '\\tldot', '-': '\\tlhyph', '_': '\\tlul'}.get(t[2], '') + '\\tx%d' % tw(t[0]))
        for b in p['bordes']: r.append('\\brdr%s%s\\brsp20' % (LADO_RTF[b[0]], s.borde(b[1:])))
        if p['sombra']: r.append('\\cbpat%d' % s.color(p['sombra']))
        return ''.join(r)

    # ----- texto -----
    def partes(s, partes):
        r = []
        for x in partes:
            if isinstance(x, Corrida): t = '{%s %s}' % (s.letra(x.f), texto(x.texto))
            elif isinstance(x, Imagen): t = s.imagen(x)
            elif isinstance(x, Salto): t = '\\page ' if x.tipo == 'pagina' else '\\column '
            elif isinstance(x, Campo): t = '{\\field{\\*\\fldinst{%s }}{\\fldrslt{%s 1}}}' % ('PAGE' if x.tipo == 'pagina' else 'NUMPAGES', s.letra(x.f))
            elif isinstance(x, Ancla):
                n = texto(re.sub(r'\W', '_', x.nombre)[:40])
                t = '{\\*\\bkmkstart %s}{\\*\\bkmkend %s}' % (n, n)
            elif isinstance(x, Comentario): t = '{\\*\\atnid %s}{\\*\\atnauthor %s}\\chatn{\\*\\annotation\\pard\\plain\\fs20 %s}' % (texto(x.autor[:9] or 'O'), texto(x.autor or 'Oficina'), texto(x.texto).replace('\\line ', '\\par '))
            elif isinstance(x, Nota): t = '{\\super\\chftn}{\\footnote%s%s}' % ('\\ftnalt' if x.final else '', s.bloques(x.bloques, inicio='{\\super\\chftn}{ }') or '\\pard\\plain ')
            else: t = ''
            u = url_buena(getattr(x, 'url', ''))
            if u and t:
                d = '\\\\l "%s"' % texto(re.sub(r'\W', '_', u[1:])[:40]) if u[0] == '#' else '"%s"' % texto(u.replace('"', '%22').replace('\\', '%5C'))
                t = '{\\field{\\*\\fldinst{HYPERLINK %s }}{\\fldrslt %s}}' % (d, t)
            r.append(t)
        return ''.join(r)

    def _pict(s, x):
        """(grupo \\pict) de una imagen, o '' si no se entiende."""
        d, t = x.datos, tipo_imagen(x.datos)
        if t not in ('png', 'jpg', 'emf', 'wmf'): d, t = a_png(d), 'png'
        if not d:
            s.doc.pierde('algunas imágenes en un formato desconocido')
            return ''
        if t == 'wmf' and d[:4] == b'\xd7\xcd\xc6\x9a': d = d[22:]           # aquí va sin su encabezado propio
        w, h = (max(tw(v), 1) for v in (x.w, x.h))
        medida = '\\picw%d\\pich%d' % ((round(w * 2540 / 1440), round(h * 2540 / 1440)) if t in ('emf', 'wmf') else tuple(max(round(v * 96 / 72), 1) for v in puntos_de(d)))
        c = {'png': '\\pngblip', 'jpg': '\\jpegblip', 'emf': '\\emfblip', 'wmf': '\\wmetafile8'}[t]
        alt = '{\\*\\picprop{\\sp{\\sn wzDescription}{\\sv %s}}}' % texto(x.alt.replace('\n', ' ')) if x.alt else ''
        hexa = d.hex()
        return '{\\pict%s%s%s\\picwgoal%d\\pichgoal%d\n%s}' % (alt, c, medida, w, h, '\n'.join(hexa[i:i + 200] for i in range(0, len(hexa), 200)))

    def imagen(s, x):
        p = s._pict(x)
        if not p or not x.lugar: return '{\\*\\shppict%s}' % p if p else ''
        (rh, dx, ah), (rv, dy, av), detras = x.lugar['h'], x.lugar['v'], x.lugar.get('detras')
        g = s.doc.hoja
        if rh == 'rightMargin': rh, dx = 'page', dx + g.w - g.der
        if rv == 'bottomMargin': rv, dy = 'page', dy + g.h - g.abajo
        bx, by = {'page': (1, 'page'), 'leftMargin': (1, 'page'), 'margin': (0, 'margin')}.get(rh, (2, 'column')), {'page': (1, 'page'), 'topMargin': (1, 'page'), 'margin': (0, 'margin')}.get(rv, (2, 'para'))
        prop = lambda n, v: '{\\sp{\\sn %s}{\\sv %s}}' % (n, v)
        x0, y0 = tw(dx), tw(dy)
        return ('{\\shp{\\*\\shpinst\\shpleft%d\\shptop%d\\shpright%d\\shpbottom%d\\shpbx%s\\shpbxignore\\shpby%s\\shpbyignore\\shpwr%d\\shpwrk0\\shpfblwtxt%d%s}}'
                % (x0, y0, x0 + tw(x.w), y0 + tw(x.h), bx[1], by[1], 3 if detras else 2, bool(detras), prop('shapeType', 75) + prop('pib', p) + prop('posh', {'left': 1, 'center': 2, 'right': 3}.get(ah, 0)) + prop('posrelh', bx[0]) +
                   prop('posv', {'top': 1, 'center': 2, 'bottom': 3}.get(av, 0)) + prop('posrelv', by[0]) + prop('fBehindDocument', int(bool(detras))) + prop('wzDescription', texto(x.alt.replace('\n', ' ')))))

    # ----- bloques -----
    def bloques(s, bloques, nivel=0, inicio='', fin='\\par\n'):
        """`fin` termina el último párrafo; los de una celda terminan con \\cell."""
        bloques = list(bloques)
        if nivel and (not bloques or isinstance(bloques[-1], Tabla)): bloques.append(Parrafo())
        r = []
        for i, b in enumerate(bloques):
            if isinstance(b, Tabla):
                if i and isinstance(bloques[i - 1], Tabla): r.append('\\pard\\plain%s\\par\n' % s._en(nivel))
                r.append(s.tabla(b, nivel + 1))
                continue
            lista = b.lista if b.lista and b.lista[0] in s.listas else None
            e = s.doc.estilos.get(b.estilo) or s.normal
            f = b.f or e.f
            r.append('\\pard\\plain\\s%d%s%s%s ' % (s.estilos.get(b.estilo, 0), s._en(nivel), s.forma({**e.p, **b.p}, lista), s.letra(f)))
            if lista and b.marca: r.append('{\\listtext%s %s\\tab}' % (s.letra(f), texto(b.marca)))
            r.append((inicio if i == 0 else '') + s.partes(b.partes) + (fin if i == len(bloques) - 1 else '\\par\n'))
        t = ''.join(r)
        return t[:-5] if inicio and t.endswith('\\par\n') else t            # una nota no lleva \par al final

    @staticmethod
    def _en(nivel): return '\\intbl\\itap%d' % nivel if nivel else ''

    def tabla(s, t, nivel):
        lugar, ocupa = rejilla(t)
        empieza = {(i, c): x for x, i, c in lugar}
        orillas = [t.sangria]
        for a in t.anchos: orillas.append(orillas[-1] + a)
        r = []
        for i, f in enumerate(t.filas):
            m = next((x.margen for x, a, _ in lugar if a == i), (0, 5.4, 0, 5.4))
            d = ['\\trowd\\trgaph%d\\trleft%d' % (tw(m[1]), tw(t.sangria)), {'center': '\\trqc', 'right': '\\trqr'}.get(t.jc, ''), '\\trrh%d' % tw(f.alto) if f.alto else '', '\\trhdr' if f.titulo else '']
            d += ['\\trpadd%s%d\\trpaddf%s3' % (LADO_RTF[l], tw(v), LADO_RTF[l]) for l, v in zip(LADOS, m)]
            celdas, c = [], 0
            while c < len(t.anchos):
                x = ocupa.get((i, c))
                n = x.cols if x else 1
                if x:
                    primera = empieza.get((i, c)) is x
                    if x.filas > 1: d.append('\\clvmgf' if primera else '\\clvmrg')
                    d.append({'center': '\\clvertalc', 'bottom': '\\clvertalb'}.get(x.valign, '\\clvertalt'))
                    for l in LADOS:
                        if x.bordes.get(l): d.append('\\clbrdr%s%s' % (LADO_RTF[l], s.borde(x.bordes[l])))
                    if x.fondo: d.append('\\clcbpat%d' % s.color(x.fondo))
                    if x.margen != m:           # Word lee cambiados el de arriba y el de la izquierda
                        d += ['\\clpad%s%d\\clpadf%s3' % (k, tw(v), k) for k, v in zip('ltbr', x.margen)]
                    celdas.append(s.bloques(x.bloques if primera else [Parrafo()], nivel, fin='\\nestcell\n' if nivel > 1 else '\\cell\n'))
                else: celdas.append('\\pard\\plain%s%s\n' % (s._en(nivel), '\\nestcell' if nivel > 1 else '\\cell'))
                c += n
                d.append('\\cellx%d' % tw(orillas[c]))
            d = ''.join(d)
            r.append((d + '\n' if nivel == 1 else '') + ''.join(celdas) + ('{\\*\\nesttableprops%s\\nestrow}{\\nonesttables\\par}\n' % d if nivel > 1 else '\\pard\\plain\\intbl\\row\n'))
        return ''.join(r)

    # ----- tablas del principio -----
    def _nivel(s, v):
        t = limpio(v.texto) if v.formato != 'none' else re.sub('%.', '', limpio(v.texto))
        r, pos, n = [], [], 0
        for x in re.split(r'(%\d)', t):
            if re.fullmatch(r'%\d', x):
                n += 1
                pos.append(n)
                r.append("\\'%02x" % (int(x[1]) - 1))
            else:
                n += len(x.encode('utf-16-le')) // 2
                r.append(texto(x))
        nfc = NFC.get(v.formato, 0)
        return ("{\\listlevel\\levelnfc%d\\levelnfcn%d\\leveljc0\\leveljcn0\\levelfollow0\\levelstartat%d\\levelspace0\\levelindent0{\\leveltext\\'%02x%s;}{\\levelnumbers%s;}\\fi%d\\li%d}"
                % (nfc, nfc, max(v.inicio, 0), min(n, 255), ''.join(r), ''.join("\\'%02x" % p for p in pos), tw(v.pri), tw(v.izq)))

    def _listas(s):
        if not s.listas: return ''
        grupos, a, b = {}, [], []
        for k, l in s.doc.listas.items():
            g = l.grupo or k
            if g not in grupos:
                grupos[g] = 1000 + len(grupos)
                a.append('{\\list\\listtemplateid%d\\listhybrid%s{\\listname ;}\\listid%d}\n' % (grupos[g], ''.join(s._nivel(v) for v in l.niveles[:9]), grupos[g]))
            n = max(l.inicios, default=-1) + 1
            ini = ''.join('{\\lfolevel%s}' % ('\\listoverridestartat\\levelstartat%d' % l.inicios[i] if i in l.inicios else '') for i in range(n))
            b.append('{\\listoverride\\listid%d\\listoverridecount%d%s\\ls%d}\n' % (grupos[g], n, ini, s.listas[k]))
        return '{\\*\\listtable\n%s}\n{\\*\\listoverridetable\n%s}\n' % (''.join(a), ''.join(b))

    def todo(s):
        doc, h = s.doc, s.doc.hoja
        for x in doc.estilos.values(): s.letra(x.f)
        hojas = '{\\stylesheet\n%s}\n' % ''.join('{%s%s%s%s%s %s;}\n' % ('\\s%d' % i if i else '\\s0', s.forma(doc.estilos[k].p), '\\outlinelevel%d' % (doc.estilos[k].titulo - 1) if doc.estilos[k].titulo else '',
                                                                       s.letra(doc.estilos[k].f), '\\sbasedon0\\snext0' if i else '\\snext0', texto(doc.estilos[k].nombre.replace(';', ','))) for k, i in s.estilos.items())
        listas = s._listas()
        zona = []
        for d, n in ((doc.encabezados, 'header'), (doc.pies, 'footer')):
            pares = 'pares' in doc.encabezados or 'pares' in doc.pies
            for k, suf in (('normal', 'r' if pares else ''), ('pares', 'l'), ('primera', 'f')):
                if k in d: zona.append('{\\%s%s %s}\n' % (n, suf, s.bloques(d[k]) or '\\pard\\plain\\par'))
        cuerpo = s.bloques(doc.bloques)
        fondo = ''
        if h.fondo:
            bgr = int(h.fondo[4:] + h.fondo[2:4] + h.fondo[:2], 16)
            fondo = '\\viewbksp1{\\*\\background{\\shp{\\*\\shpinst\\shpleft0\\shptop0\\shpright0\\shpbottom0{\\sp{\\sn shapeType}{\\sv 1}}{\\sp{\\sn fillColor}{\\sv %d}}{\\sp{\\sn fFilled}{\\sv 1}}{\\sp{\\sn fBackground}{\\sv 1}}}}}\n' % bgr
        info = ''.join('{\\%s %s}' % (k, texto(v)) for k, v in (('title', doc.titulo), ('author', doc.autor)) if v)
        pagina = '\\paperw%d\\paperh%d\\margl%d\\margr%d\\margt%d\\margb%d' % tuple(tw(v) for v in (h.w, h.h, h.izq, h.der, h.arriba, h.abajo)) + ('\\landscape' if h.w > h.h else '')
        seccion = '\\sectd\\headery%d\\footery%d' % (tw(h.enc), tw(h.pie)) + ('\\cols%d\\colsx708' % h.columnas if h.columnas > 1 else '') + ('\\titlepg' if 'primera' in doc.encabezados or 'primera' in doc.pies else '')
        if 'pares' in doc.encabezados or 'pares' in doc.pies: pagina += '\\facingp'
        fuentes = '{\\fonttbl\n%s}\n' % ''.join('{\\f%d\\fnil\\fcharset0 %s;}\n' % (i, texto(f.replace(';', ''))) for f, i in s.fuentes.items())
        colores = '{\\colortbl;%s}\n' % ''.join('\\red%d\\green%d\\blue%d;' % tuple(int(c[i:i + 2], 16) for i in (0, 2, 4)) for c in s.colores)
        return ('{\\rtf1\\ansi\\ansicpg1252\\uc1\\deff0\\deftab720\n' + fuentes + colores + hojas + listas + ('{\\info%s}\n' % info if info else '') + pagina + '\\ftnbj\\aenddoc\\fet2\n' + fondo + seccion + '\n' +
                ''.join(zona) + cuerpo + '}\n').encode('ascii')


def escribir(doc, nombre=''):
    """Doc -> los bytes de un .rtf."""
    return _Escritor(doc).todo()


# ----------------------------------------------------------------------------------------------------------------- leer
FICHA = re.compile(rb"\\([a-zA-Z]{1,40})(-?\d{1,12})? ?|\\'([0-9a-fA-F]{2})|\\([^a-zA-Z])|([{}])|([^\\{}\r\n]+)|[\r\n]+", re.S)
JUEGO = {77: 'mac_roman', 78: 'cp932', 128: 'cp932', 129: 'cp949', 130: 'johab', 134: 'gbk', 136: 'cp950', 161: 'cp1253', 162: 'cp1254', 163: 'cp1258', 177: 'cp1255', 178: 'cp1256', 186: 'cp1257',
         204: 'cp1251', 222: 'cp874', 238: 'cp1250', 254: 'cp437', 255: 'cp850'}
SIGNOS = {'emdash': '—', 'endash': '–', 'lquote': '‘', 'rquote': '’', 'ldblquote': '“', 'rdblquote': '”', 'bullet': '•', 'emspace': '\u2003', 'enspace': '\u2002', 'qmspace': '\u2005', 'tab': '\t', 'line': '\n',
          'zwj': '\u200d', 'zwnj': '\u200c', 'ltrmark': '\u200e', 'rtlmark': '\u200f', 'lbr': '\n', 'softline': ''}
FUERA = set('''pntext listtext nonshppict shprslt objdata objclass objname objalias objsect themedata colorschememapping latentstyles datastore xmlnstbl rsidtbl generator mmathPr private tc tcn xe
    comment operator creatim revtim printim buptim doccomm subject category keywords manager company hlinkbase ftnsep ftnsepc ftncn aftnsep aftnsepc aftncn template revtbl filetbl wgrffmtfilter pgdsctbl
    passwordhash userprops atnid atrfstart atrfend atntime atndate atnparent atnicn atnref falt panose fontemb fontfile fname datafield bkmkend pnseclvl listname liststylename listpicture blipuid
    blipupi nonesttables docvar oldcprops oldpprops oldtprops oldsprops protusertbl ebcstart ebcend rxe txe formfield mmath protstart protend defchp defpap'''.split())
ZONAS = {'header': (0, 'normal'), 'headerr': (0, 'normal'), 'headerl': (0, 'pares'), 'headerf': (0, 'primera'), 'footer': (1, 'normal'), 'footerr': (1, 'normal'), 'footerl': (1, 'pares'), 'footerf': (1, 'primera')}
SI_NO = {'b': 'b', 'i': 'i', 'strike': 'strike', 'striked': 'strike', 'caps': 'caps', 'scaps': 'smallCaps', 'v': 'vanish'}
SUBRAYA = {'ul', 'uld', 'uldash', 'uldashd', 'uldashdd', 'uldb', 'ulhwave', 'ulldash', 'ulth', 'ulthd', 'ulthdash', 'ulululdbwave', 'ulw', 'ulwave'}


class Estado:
    """Lo que un grupo { } guarda y devuelve al cerrarse."""
    __slots__ = 'dest', 'buf', 'f', 'p', 'uc', 'fuente', 'url', 'campo', 'estilo', 'obj', 'fin', 'borrado'

    def copia(s):
        n = Estado()
        for k in s.__slots__: setattr(n, k, getattr(s, k))
        n.f, n.p, n.fin = dict(s.f), dict(s.p), None
        return n


class Contexto:
    """Un lugar donde caen los párrafos: el cuerpo, una nota, un encabezado o un cuadro de texto."""
    def __init__(s): s.partes, s.aparte, s.pila = [], [], [{'bloques': []}]


class _Lector:
    def __init__(s, datos):
        s.d, s.doc = datos, Doc()
        s.cp = 'cp1252'
        s.fuentes, s.colores, s.estilos, s.listas, s.cambios = {}, [None], {}, {}, {}
        s.deff = 0
        s.crudo, s.salta, s.alto = b'', 0, 0                 # bytes por decodificar; caracteres de repuesto de \u; medio par
        s.fila, s.meta, s.ctx = s._fila(), None, Contexto()
        s.principal, s.nota, s.autor = s.ctx, None, ''
        s.dib = None
        s.seccion, s.sbk, s.nsec, s.celdas = False, True, 0, 0
        s.titlepg = s.facing = False
        e = Estado()
        e.dest, e.buf, e.uc, e.fuente, e.url, e.campo, e.estilo, e.obj, e.fin, e.borrado = 'texto', None, 1, None, '', None, 0, None, None, False
        e.f, e.p = s._llano(), s._pard()
        s.e, s.grupos, s.estrella = e, [], False

    @staticmethod
    def _llano(): return {**LETRA, 'sz': 12.0}
    @staticmethod
    def _pard(): return {**PARRAFO, '_s': 0, '_tab': 0, '_ls': 0, '_niv': 0, '_guia': '', '_tipo': 'left', '_dado': False, '_pn': None}
    @staticmethod
    def _fila(): return {'left': 0, 'gaph': 108, 'jc': 'left', 'alto': 0, 'titulo': False, 'celdas': [], 'c': {'b': {}}, 'pad': {}, 'b': {}}

    # ----- motor -----
    def todo(s):
        d, i, n = s.d, 0, len(s.d)
        while i < n:
            m = FICHA.match(d, i)
            if m is None:
                i += 1
                continue
            i = m.end()
            pal, num, hexa, signo, llave, tx = m.groups()
            if tx is not None:
                if s.salta:
                    k = min(s.salta, len(tx))
                    s.salta, tx = s.salta - k, tx[k:]
                if tx: s._bytes(tx)
            elif hexa is not None:
                if s.salta: s.salta -= 1
                else: s._bytes(bytes([int(hexa, 16)]))
            elif llave is not None:
                s._vacia()
                s.salta, s.estrella = 0, False
                if llave == b'{':
                    if len(s.grupos) > 3000: raise NoSeAbre('El archivo está dañado')
                    s.grupos.append(s.e)
                    s.e = s.e.copia()
                    if s.e.dest == 'hojas': s._estilo_nuevo()
                else:
                    fin = s.e.fin
                    if fin: fin()
                    if not s.grupos: break
                    s.e = s.grupos.pop()
                    if not s.grupos: break
            elif pal is not None:
                p, v = pal.decode(), int(num) if num else None
                if v is not None and abs(v) > 2 ** 31: v = 0
                if p == 'bin':
                    k = max(v or 0, 0)
                    if s.e.dest == 'pict': s.e.obj['bin'] += d[i:i + k]
                    i += k
                    continue
                if s.salta and p != 'u':
                    s.salta -= 1
                    continue
                s._vacia()
                s._palabra(p, v)
                s.estrella = False
            elif signo is not None:
                if s.salta:
                    s.salta -= 1
                    continue
                s._vacia()
                c = signo.decode('latin-1')
                if c == '*': s.estrella = True
                elif c in '\\{}': s._texto(c)
                elif c == '~': s._texto('\u00a0')
                elif c == '_': s._texto('\u2011')
                elif c == '-': s._texto('\u00ad')
                elif c in '\r\n': s._par()
        s._vacia()
        while s.grupos:                               # archivo cortado: se aprovecha lo que hay
            if s.e.fin: s.e.fin()
            s.e = s.grupos.pop()
        return s._final()

    def _bytes(s, b):
        if s.e.dest == 'ignora': return
        if s.e.dest == 'pict': s.e.obj['hex'].append(b)
        else: s.crudo += b

    def _vacia(s):
        """Decodifica los bytes juntados con el juego de letras de la fuente que esté puesta."""
        if s.crudo:
            f = s.fuentes.get(s.e.fuente if s.e.fuente is not None else s.deff)
            b, s.crudo = s.crudo, b''
            if f and f.get('simbolo') and s.e.dest == 'texto': t = ''.join(SIMBOLOS.get(chr(0xf000 + c), chr(c)) if c > 32 else chr(c) for c in b)
            else:
                try: t = b.decode((f or {}).get('cp') or s.cp, 'replace')
                except LookupError: t = b.decode('cp1252', 'replace')
            s._texto(t)

    def _texto(s, t):
        e = s.e
        if e.dest == 'ignora' or e.borrado: return
        if e.buf is not None: e.buf.append(t)
        elif e.dest == 'texto': agrega(s.ctx.partes, t, s._letra(e.f), e.url)

    def _letra(s, f):
        r = {k: f[k] for k in LETRA}
        x = s.fuentes.get(s.e.fuente if s.e.fuente is not None else s.deff)
        r['fuente'] = (x or {}).get('nombre') or None
        e = s.estilos.get(s.e.p['_s']) if s.e.dest == 'texto' else None
        if e and not f.get('_fs'): r['sz'] = e.f['sz']                 # LibreOffice no repite lo que ya dice el estilo
        if e and s.e.fuente is None: r['fuente'] = e.f['fuente']
        return r

    def _abre(s, dest, buf=None, fin=None, obj=None):
        s.e.dest, s.e.buf, s.e.fin = dest, buf, fin
        if obj is not None: s.e.obj = obj

    # ----- palabras -----
    def _palabra(s, p, v):
        e = s.e
        if e.dest == 'ignora': return
        if p == 'u':
            n = (v or 0) & 0xffff
            s.salta = e.uc
            if 0xd800 <= n < 0xdc00: s.alto = n
            elif 0xdc00 <= n < 0xe000:
                if s.alto: s._texto(chr(0x10000 + ((s.alto - 0xd800) << 10) + n - 0xdc00))
                s.alto = 0
            else:
                s.alto = 0
                s._texto(SIMBOLOS.get(chr(n), '•' if 0xf020 <= n <= 0xf0ff and e.dest == 'leveltext' else chr(n)))
            return
        if p == 'uc': e.uc = min(max(v or 0, 0), 20)
        elif p in SIGNOS: s._texto(SIGNOS[p])
        elif p in FUERA or p in ('cs', 'ds', 'ts') and e.dest == 'estilo':
            e.dest = 'ignora'
            if p == 'mmath': s.doc.pierde('las ecuaciones')
        elif s._destino(p, v): pass
        elif s.estrella: e.dest = 'ignora'             # \* con algo que no conocemos: se salta entero
        elif e.dest == 'pict': s._pict_palabra(p, v)
        elif e.dest in ('fuente', 'fonttbl'): s._fuente_palabra(p, v)
        elif e.dest == 'colortbl':
            if p in ('red', 'green', 'blue'): e.obj[p] = min(max(v or 0, 0), 255)
        elif e.dest in ('listlevel', 'leveltext', 'levelnumbers', 'list', 'listoverride', 'lfolevel'): s._lista_palabra(p, v)
        elif e.dest == 'pn': s._pn_palabra(p, v)
        elif e.dest == 'shp': s._shp_palabra(p, v)
        else: s._letra_palabra(p, v) or s._parrafo_palabra(p, v) or s._tabla_palabra(p, v) or s._hoja_palabra(p, v)

    def _destino(s, p, v):
        e = s.e
        if p == 'fonttbl': s._abre('fonttbl', [], s._fin_fuente, {})
        elif p == 'colortbl':
            s.colores = []
            s._abre('colortbl', _Colores(s), None, {})
        elif p == 'stylesheet': s._abre('hojas', [], None)
        elif p == 'listtable' or p == 'listoverridetable': s._abre('listas', [], None)
        elif p == 'list' and e.dest == 'listas':
            o = {'niveles': [], 'id': 0}
            s._abre('list', [], lambda: s.listas.__setitem__(o['id'], o['niveles']), o)
        elif p == 'listlevel':
            o = {'nfc': 0, 'ini': 1, 'li': 0, 'fi': 0, 'texto': ''}
            if isinstance(e.obj, dict) and 'niveles' in e.obj: e.obj['niveles'].append(o)
            elif isinstance(e.obj, dict) and 'actual' in e.obj: e.obj['actual']['nivel'] = o
            s._abre('listlevel', [], None, o)
        elif p == 'leveltext':
            b, o = [], e.obj
            s._abre('leveltext', b, lambda: o.__setitem__('texto', ''.join(b)) if isinstance(o, dict) else None)
        elif p == 'levelnumbers': s._abre('levelnumbers', [], None)
        elif p == 'listoverride':
            o = {'id': 0, 'ls': 0, 'cambios': [], 'actual': {}}
            s._abre('listoverride', [], lambda: s.cambios.__setitem__(o['ls'], o), o)
        elif p == 'lfolevel':
            o = {}
            if isinstance(e.obj, dict) and 'cambios' in e.obj:
                e.obj['cambios'].append(o)
                e.obj['actual'] = o
            s._abre('lfolevel', [], None, {'actual': o, 'ini': None})
        elif p == 'info': s._abre('info', [], None)
        elif p in ('title', 'author') and e.dest == 'info':
            b = []
            s._abre('dato', b, lambda: setattr(s.doc, {'title': 'titulo', 'author': 'autor'}[p], limpio(''.join(b)).strip()))
        elif p == 'pict':
            o = {'hex': [], 'bin': b'', 'tipo': '', 'desc': []}
            s._abre('pict', None, lambda: s._fin_pict(o), o)
        elif p in ('shppict', 'picprop', 'objattph', 'ud', 'shpgrp', 'pnlvl'):
            if p == 'ud' and e.dest == 'upr': e.dest, e.buf = 'texto', e.obj if isinstance(e.obj, list) else None
        elif p == 'upr': s._abre('upr', [], None, e.buf if e.buf is not None else {})
        elif p == 'field': s._campo_nuevo()
        elif p == 'fldinst': s._abre('fldinst', e.campo['ins'] if e.campo else [], None)
        elif p == 'fldrslt': s._campo_resultado()
        elif p == 'footnote': s._nota()
        elif p in ZONAS: s._zona(*ZONAS[p])
        elif p == 'bkmkstart':
            b, c = [], s.ctx
            s._abre('dato', b, lambda: c.partes.append(Ancla(limpio(''.join(b)).strip())) if ''.join(b).strip() and not ''.join(b).startswith('_GoBack') else None)
        elif p == 'atnauthor':
            b = []
            s._abre('dato', b, lambda: setattr(s, 'autor', limpio(''.join(b)).strip()))
        elif p == 'annotation': s._comentario()
        elif p in ('shp', 'do'): s._dibujo()
        elif p == 'shpinst': pass
        elif p == 'sp' and (s.dib is not None or e.dest == 'pict'): s._abre('shp' if s.dib is not None and e.dest != 'pict' else 'picprop', [], None, {'pict': e.obj if e.dest == 'pict' else None})
        elif p == 'sn':
            b, o = [], e.obj
            s._abre('dato', b, lambda: o.__setitem__('n', ''.join(b).strip()) if isinstance(o, dict) else None)
        elif p == 'sv':
            b, o = [], e.obj
            s._abre('dato', b, lambda: s._propiedad(o, ''.join(b)))
        elif p in ('shptxt', 'dptxbxtext'): s._cuadro()
        elif p == 'background':
            s.dib = {'fondo': True, 'props': {}, 'pict': None, 'cuadro': [], 'l': 0, 't': 0, 'r': 0, 'b': 0}
            s._abre('shp', [], s._fin_fondo)
        elif p == 'nesttableprops':
            antes, s.fila = s.fila, s._fila()
            s._abre('texto', None, lambda: setattr(s, 'fila', antes))
        elif p == 'pn':
            o, fuera = {'nfc': 0, 'ini': 1, 'niv': 0, 'antes': '', 'despues': ''}, s.grupos[-1] if s.grupos else e
            s._abre('pn', [], lambda: fuera.p.__setitem__('_pn', (o['nfc'], o['ini'], o['niv'], o['antes'], o['despues'])), o)
        elif p in ('pntxtb', 'pntxta'):
            b, o = [], e.obj
            s._abre('dato', b, lambda: o.__setitem__('antes' if p == 'pntxtb' else 'despues', limpio(''.join(b))) if isinstance(o, dict) else None)
        else: return False
        return True

    # ----- encabezado del archivo -----
    def _fuente_palabra(s, p, v):
        e = s.e
        if p == 'f':
            if e.obj: s._fin_fuente()
            e.obj = {'n': v or 0, 'buf': e.buf}
            e.dest, e.buf = 'fuente', []
            e.obj['buf'] = e.buf
            e.fin = s._fin_fuente
            s.fuentes[v or 0] = e.obj
            e.fuente = v or 0
        elif e.obj and p == 'fcharset': e.obj['cp'], e.obj['simbolo'] = JUEGO.get(v), v == 2
        elif e.obj and p == 'cpg' and v: e.obj['cp'] = 'cp%d' % v if v != 10000 else 'mac_roman'

    def _fin_fuente(s):
        o = s.e.obj
        if not isinstance(o, dict) or 'buf' not in o: return
        t = ''.join(o['buf'])
        if 'nombre' not in o: o['nombre'] = limpio(t.split(';')[0]).strip()[:100]
        if o.get('cp'):
            try: codecs.lookup(o['cp'])
            except LookupError: o['cp'] = None

    def _lista_palabra(s, p, v):
        o = s.e.obj if isinstance(s.e.obj, dict) else {}
        v = v or 0
        if p in ('levelnfc', 'levelnfcn'): o['nfc'] = v
        elif p == 'levelstartat':
            if s.e.dest == 'lfolevel': o['actual']['ini'] = v
            else: o['ini'] = v
        elif p in ('li', 'fi'): o[p] = v
        elif p == 'listid': o['id'] = v
        elif p == 'ls': o['ls'] = v
        elif p == 'listoverridestartat' and 'actual' in o: o['actual'].setdefault('ini', 1)
        elif p == 'f': s.e.fuente = v

    def _pn_palabra(s, p, v):
        o = s.e.obj
        n = {'pnlvlblt': 23, 'pndec': 0, 'pncard': 0, 'pnucltr': 3, 'pnlcltr': 4, 'pnucrm': 1, 'pnlcrm': 2}.get(p)
        if n is not None: o['nfc'] = n
        elif p == 'pnstart': o['ini'] = v or 1
        elif p == 'pnlvl': o['niv'] = min(max((v or 1) - 1, 0), 8)
        elif p == 'pnf': s.e.fuente = v or 0

    def _estilo_nuevo(s):
        e, b = s.e, []
        e.p, e.f, e.fuente, e.estilo = s._pard(), s._llano(), None, 0
        def fin():
            if e.dest != 'estilo': return
            t = limpio(''.join(b)).split(';')[0].strip()
            q = e.p.get('_esq', 9)
            m = re.fullmatch(r'heading ([1-9])', t.lower())
            f, base = s._letra(e.f), s.estilos.get(e.p.get('_base'))
            if base and not e.f.get('_fs'): f['sz'] = base.f['sz']
            if base and e.fuente is None: f['fuente'] = base.f['fuente']
            s.estilos[e.estilo] = Estilo(t or 'Estilo %d' % e.estilo, s._forma(e.p), f, int(m[1]) if m else q + 1 if 0 <= q < 9 else 0)
        s._abre('estilo', b, fin)

    # ----- letra y párrafo -----
    def _letra_palabra(s, p, v):
        f = s.e.f
        si = v is None or v != 0
        if p == 'plain':
            s.e.f, s.e.fuente = s._llano(), None
        elif p in SI_NO: f[SI_NO[p]] = si
        elif p in SUBRAYA: f['u'] = si
        elif p == 'ulnone': f['u'] = False
        elif p == 'f': s.e.fuente = v or 0
        elif p == 'fs': f['_fs'], f['sz'] = True, min(max((v or 24) / 2, 1), 1600)
        elif p == 'cf': f['color'] = s._color(v)
        elif p in ('highlight', 'chcbpat', 'cb'): f['fondo'] = s._color(v)
        elif p == 'super': f['vert'] = 'superscript' if si else None
        elif p == 'sub': f['vert'] = 'subscript' if si else None
        elif p == 'nosupersub': f['vert'] = None
        elif p in ('up', 'dn'): f['vert'] = {'up': 'superscript', 'dn': 'subscript'}[p] if v is None or v > 0 else None
        elif p == 'deleted': s.e.borrado = si
        elif p == 'chpgn': s._campo_en('pagina')
        else: return False
        return True

    def _color(s, v): return s.colores[v] if v and 0 <= v < len(s.colores) else None

    def _parrafo_palabra(s, p, v):
        q = s.e.p
        n = (v or 0) / 20
        n = n if abs(n) < 5000 else 0
        if p == 'par': s._par()
        elif p == 'pard': s.e.p = s._pard()
        elif p in ('ql', 'qc', 'qr', 'qj', 'qd'): q['jc'] = {'l': 'left', 'c': 'center', 'r': 'right'}.get(p[1], 'both')
        elif p in ('li', 'fi', 'ri', 'sb', 'sa'):
            q[{'li': 'izq', 'fi': 'pri', 'ri': 'der', 'sb': 'antes', 'sa': 'despues'}[p]] = n
            if p in ('li', 'fi'): q['_dado'] = True
        elif p == 'sl': q['_sl'] = v or 0
        elif p == 'slmult': q['_mult'] = v == 1
        elif p in ('keepn', 'pagebb', 'contextualspace'): q[{'keepn': 'junto', 'pagebb': 'salto', 'contextualspace': 'contextual'}[p]] = v is None or v != 0
        elif p == 'rtlpar': q['rtl'] = True
        elif p == 'ltrpar': q['rtl'] = False
        elif p in ('tqc', 'tqr', 'tqdec'): q['_tipo'] = {'tqc': 'center', 'tqr': 'right'}.get(p, 'decimal')
        elif p in ('tldot', 'tlmdot', 'tlhyph', 'tlul', 'tlth', 'tleq'): q['_guia'] = {'tldot': '.', 'tlmdot': '.', 'tlhyph': '-'}.get(p, '_')
        elif p == 'tx':
            if len(q['tabs']) < 60: q['tabs'] = tuple(sorted([t for t in q['tabs'] if t[0] != n] + [(n, q['_tipo'], q['_guia'])]))
            q['_tipo'], q['_guia'] = 'left', ''
        elif p == 'cbpat': q['sombra'] = s._color(v)
        elif p in ('brdrt', 'brdrl', 'brdrb', 'brdrr'):
            s.meta = {}
            q['_b'] = {**q.get('_b', {}), p[-1]: s.meta}
        elif p == 'box':
            s.meta = {}
            q['_b'] = dict.fromkeys('tlbr', s.meta)
        elif p in DE_LINEA or p in ('brdrnone', 'brdrnil'):
            if s.meta is not None: s.meta['t'] = DE_LINEA.get(p)
        elif p == 'brdrw':
            if s.meta is not None: s.meta['w'] = max(n, .25)
        elif p == 'brdrcf':
            if s.meta is not None: s.meta['c'] = s._color(v)
        elif p == 's': q['_s'] = s.e.estilo = v or 0
        elif p == 'sbasedon': q['_base'] = v or 0
        elif p == 'ls': q['_ls'] = v or 0
        elif p == 'ilvl': q['_niv'] = min(max(v or 0, 0), 8)
        elif p == 'intbl': q['_tab'] = max(q['_tab'], 1)
        elif p == 'itap': q['_tab'] = min(max(v or 0, 0), 30)
        elif p == 'outlinelevel': q['_esq'] = v or 0
        elif p == 'page': s._parte(Salto())
        elif p == 'column': s._parte(Salto('columna'))
        else: return False
        return True

    @staticmethod
    def _borde(m): return (m['t'], m.get('w', .5), m.get('c') or '000000') if m and m.get('t') else None

    def _forma(s, q):
        r = {k: q[k] for k in PARRAFO}
        sl = q.get('_sl', 0)
        if sl: r['linea'] = round(abs(sl) / 240, 3) if q.get('_mult') else ('exacto' if sl < 0 else 'minimo', abs(sl) / 20)
        b = q.get('_b', {})
        r['bordes'] = tuple((l, *s._borde(b.get(k))) for l, k in LADO_RTF.items() if s._borde(b.get(k)))
        return r

    def _parte(s, x):
        if s.e.dest == 'texto' and not s.e.borrado: s.ctx.partes.append(x)

    def _par(s):
        """Termina el párrafo y lo deja en su tabla, si va en una."""
        if s.e.buf is not None or s.e.dest != 'texto':
            if s.e.buf is not None: s.e.buf.append('\n')
            return
        c, q = s.ctx, s.e.p
        p = s._forma(q)
        i = q['_s']
        lista = None
        if q['_ls'] and q['_ls'] in s.cambios: lista = s._lista(q['_ls']), q['_niv']
        elif q['_pn']: lista = s._lista_vieja(q['_pn'])
        if lista and not q['_dado']:
            v = s.doc.listas[lista[0]].niveles[lista[1]]
            p['izq'], p['pri'] = v.izq, v.pri
        b = Parrafo(s._estilo(i), p, s._letra(s.e.f), c.partes, lista)
        if s.seccion and c is s.principal:
            if s.sbk: p['salto'] = True
            s.seccion = False
        s._nivel(q['_tab'])
        c.pila[-1]['bloques'].append(b)
        c.pila[-1]['bloques'] += c.aparte
        c.partes, c.aparte = [], []

    def _estilo(s, i):
        if i == 0 or i not in s.estilos: return 'Normal'
        s.doc.estilos.setdefault('s%d' % i, s.estilos[i])
        return 's%d' % i

    def _lista(s, ls):
        k = 'ls%d' % ls
        if k not in s.doc.listas:
            o = s.cambios[ls]
            niveles = [s._nivel_lista(x) for x in s.listas.get(o['id'], [])][:9]
            niveles += [Nivel('none', '', 1, 36 * (i + 1), -18) for i in range(len(niveles), 9)]
            s.doc.listas[k] = Lista(niveles, 'l%d' % o['id'], {i: x['ini'] for i, x in enumerate(o['cambios'][:9]) if x.get('ini') is not None})
        return k

    @staticmethod
    def _nivel_lista(o):
        t = o['texto'][1:].split(';')[0] if o['texto'] else ''
        f = DE_NFC.get(o['nfc'], 'decimal')
        if f == 'bullet': t = limpio(t).strip()[:1].replace('·', '•') or '•'
        else: t = limpio(''.join('%%%d' % (ord(c) + 1) if ord(c) < 9 else c for c in t)) if f != 'none' else limpio(t)
        return Nivel(f, t, max(o['ini'], 0), o['li'] / 20, o['fi'] / 20)

    def _lista_vieja(s, pn):
        nfc, ini, niv, antes, despues = pn
        k = 'pn-%s-%d-%s-%s' % (nfc, niv, antes, despues)
        if k not in s.doc.listas:
            f = DE_NFC.get(nfc, 'decimal')
            t = '•' if f == 'bullet' and antes in ('·', '') else antes[:1] if f == 'bullet' else antes + '%%%d' % (niv + 1) + despues
            s.doc.listas[k] = Lista([Nivel(f, t, ini, 36 * (i + 1), -18) for i in range(9)], k)
        return k, niv

    # ----- tablas -----
    def _nivel(s, n):
        """Deja abiertas n tablas, una dentro de otra."""
        c = s.ctx
        while len(c.pila) - 1 > n:
            t = s._tabla(c.pila.pop())
            if t: c.pila[-1]['bloques'].append(t)
        while len(c.pila) - 1 < n: c.pila.append({'bloques': [], 'celdas': [], 'filas': []})

    def _tabla_palabra(s, p, v):
        f, n = s.fila, (v or 0) / 20
        if p == 'trowd': s.fila = s._fila()
        elif p in ('cell', 'nestcell'):
            if s.e.dest != 'texto': return True
            s.e.p['_tab'] = max(s.e.p['_tab'], 2 if p == 'nestcell' else 1)
            if p == 'cell': s.e.p['_tab'] = 1
            s._par()
            t = s.ctx.pila[-1]
            t['celdas'].append(t['bloques'])
            t['bloques'] = []
            s.celdas += 1
            if s.celdas > MAX_CELDAS: raise NoSeAbre('El documento tiene tablas demasiado grandes')
        elif p in ('row', 'nestrow'):
            if p == 'row': s._nivel(1)
            t = s.ctx.pila[-1]
            if len(s.ctx.pila) < 2: return True
            if t['bloques']: t['celdas'].append(t['bloques'])
            t['filas'].append((t['celdas'], {**f, 'celdas': list(f['celdas'])}))
            t['celdas'], t['bloques'] = [], []
        elif p == 'cellx':
            if len(f['celdas']) < 1000: f['celdas'].append({**f['c'], 'x': v or 0})
            f['c'] = {'b': {}}
        elif p == 'trleft': f['left'] = v or 0
        elif p == 'trgaph': f['gaph'] = v or 0
        elif p == 'trrh': f['alto'] = abs(n)
        elif p == 'trhdr': f['titulo'] = True
        elif p in ('trqc', 'trqr', 'trql'): f['jc'] = {'c': 'center', 'r': 'right'}.get(p[-1], 'left')
        elif re.fullmatch('clbrdr[tlbr]', p):
            s.meta = f['c']['b'][p[-1]] = {}
        elif re.fullmatch('trbrdr[tlbrhv]', p): s.meta = f['b'][p[-1]] = {}
        elif re.fullmatch('trpadd[tlbr]', p): f['pad'][p[-1]] = n
        elif re.fullmatch('clpad[tlbr]', p): f['c'].setdefault('pad', {})[{'l': 't', 't': 'l'}.get(p[-1], p[-1])] = n
        elif p == 'clcbpat': f['c']['fondo'] = s._color(v)
        elif p in ('clvertalc', 'clvertalb', 'clvertalt'): f['c']['v'] = {'c': 'center', 'b': 'bottom'}.get(p[-1], 'top')
        elif p in ('clvmgf', 'clvmrg', 'clmgf', 'clmrg'): f['c'][p[2:]] = True
        else: return False
        return True

    def _tabla(s, t):
        """Las filas juntadas -> Tabla. Cada fila de un RTF trae sus propias orillas; la cuadrícula es la unión de todas."""
        if t['celdas'] or t['bloques']: t['filas'].append((t['celdas'] + ([t['bloques']] if t['bloques'] else []), {**s.fila, 'celdas': list(s.fila['celdas'])}))
        if not t['filas']: return None
        xs = []
        for celdas, d in t['filas']:
            n = len(celdas)
            a, sal = d['left'], []
            for i in range(max(n, len(d['celdas']))):
                x = d['celdas'][i]['x'] if i < len(d['celdas']) else a + 1440
                a = max(x, a + 20) if x - a < 20 else x
                sal.append(a)
            d['x'] = sal
            xs += [d['left'], *sal]
        orillas = []
        for x in sorted(xs):
            if not orillas or x - orillas[-1] > 15: orillas.append(x)
        donde = lambda x: min(range(len(orillas)), key=lambda i: abs(orillas[i] - x))
        anchos = [(b - a) / 20 for a, b in zip(orillas, orillas[1:])]
        d0 = t['filas'][0][1]
        gaph = d0['gaph']
        res = Tabla([], anchos, d0['jc'], (orillas[0] + (gaph if orillas[0] == -gaph else 0)) / 20)
        if len(anchos) > 1000: raise NoSeAbre('El documento tiene tablas demasiado grandes')
        abiertas = {}
        for i, (celdas, d) in enumerate(t['filas']):
            fila, c = Fila([], d['alto'], d['titulo']), 0
            ini = donde(d['left'])
            if ini: fila.celdas.append(Celda([s._vacio()], ini))
            c = ini
            previa = None
            for j, x in enumerate(d['x']):
                fin = max(donde(x), c + 1) if c < len(anchos) else c
                n = fin - c
                if n <= 0: break
                q = d['celdas'][j] if j < len(d['celdas']) else {'b': {}}
                b = celdas[j] if j < len(celdas) else [s._vacio()]
                if q.get('mrg') and previa is not None:
                    previa.cols += n
                    c = fin
                    continue
                if q.get('vmrg') and c in abiertas and abiertas[c].cols == n:
                    abiertas[c].filas += 1
                    previa, c = None, fin
                    continue
                pad = {**{'t': 0, 'b': 0, 'l': d['gaph'] / 20, 'r': d['gaph'] / 20}, **d['pad'], **q.get('pad', {})}
                orilla = {'arriba': (i == 0, 'h'), 'abajo': (i == len(t['filas']) - 1, 'h'), 'izq': (j == 0, 'v'), 'der': (j == len(d['x']) - 1, 'v')}
                bordes = {l: s._borde(q['b'][k]) if k in q['b'] else s._borde(d['b'].get(k if orilla[l][0] else orilla[l][1])) for l, k in LADO_RTF.items()}
                previa = Celda(b, n, 1, q.get('fondo'), bordes, q.get('v', 'top'), tuple(max(pad[k], 0) for k in 'tlbr'))
                fila.celdas.append(previa)
                abiertas[c] = previa
                c = fin
            for k in set(abiertas) - _empiezan(d, donde, ini): del abiertas[k]
            if c < len(anchos): fila.celdas.append(Celda([s._vacio()], len(anchos) - c))
            res.filas.append(fila)
        return res

    def _vacio(s): return Parrafo('Normal', dict(PARRAFO), s._letra(s.e.f))

    # ----- campos, notas y zonas -----
    def _campo_nuevo(s):
        c = {'ins': [], 'hecho': False}
        s.e.campo = c
        def fin():
            if not c['hecho']: s._campo_en(s._tipo_campo(c))
        s.e.fin = fin

    @staticmethod
    def _tipo_campo(c): return {'PAGE': 'pagina', 'NUMPAGES': 'paginas', 'SECTIONPAGES': 'paginas'}.get((''.join(c['ins']).split() or [''])[0].upper())

    def _campo_en(s, tipo):
        if tipo and s.e.dest == 'texto' and s.e.buf is None: s.ctx.partes.append(Campo(tipo, s._letra(s.e.f)))

    def _campo_resultado(s):
        c = s.e.campo
        if not c: return
        c['hecho'] = True
        ins = ''.join(c['ins'])
        t = s._tipo_campo(c)
        if t:
            s._campo_en(t)
            s.e.dest = 'ignora'
            return
        m = re.match(r'\s*HYPERLINK\s*(\\l\s*)?"?([^"]*)"?(?:\s*\\l\s*"([^"]*)")?', ins, re.I)
        if m: s.e.url = (url_buena('#' + m[2].strip()) if m[1] else url_buena(m[2].strip()) or url_buena('#' + (m[3] or ''))) or s.e.url

    def _aparte(s, al):
        """Lo que sigue en este grupo va a otro lugar; al cerrarlo, al(bloques)."""
        antes, s.ctx = s.ctx, Contexto()
        guarda = s.fila, s.meta
        s.fila = s._fila()
        s.e.dest, s.e.buf, s.e.url = 'texto', None, ''
        s.e.p, s.e.f = s._pard(), s._llano()
        def fin():
            if s.ctx.partes or len(s.ctx.pila) > 1 and s.ctx.pila[-1]['bloques']:
                s.e.dest, s.e.buf, s.e.borrado = 'texto', None, False
                s._par()
            s._nivel(0)
            b, s.ctx = s.ctx.pila[0]['bloques'], antes
            s.fila, s.meta = guarda
            al(b)
        s.e.fin = fin

    def _nota(s):
        if s.ctx is not s.principal:
            s.e.dest = 'ignora'
            return
        c, n = s.ctx, Nota([])
        c.partes.append(n)
        s.nota = n
        s._aparte(lambda b: setattr(n, 'bloques', sin_espacio(b)))

    def _comentario(s):
        c, autor = s.ctx, s.autor
        s._aparte(lambda b: c.partes.append(Comentario(autor, '\n'.join(p.texto for p in b if isinstance(p, Parrafo)).strip())))

    def _zona(s, cual, k):
        d = (s.doc.encabezados, s.doc.pies)[cual]
        if k in d or s.ctx is not s.principal:
            if s.nsec: s.doc.pierde('los encabezados y pies distintos de cada sección: se usan los de la primera')
            s.e.dest = 'ignora'
            return
        s._aparte(lambda b: d.__setitem__(k, b))

    # ----- imágenes y dibujos -----
    def _pict_palabra(s, p, v):
        o = s.e.obj
        t = {'pngblip': 'png', 'jpegblip': 'jpg', 'emfblip': 'emf', 'wmetafile': 'wmf', 'dibitmap': 'dib', 'wbitmap': 'ddb'}.get(p)
        if t: o['tipo'] = t
        elif re.fullmatch('pic(w|h|wgoal|hgoal|scalex|scaley|cropl|cropr|cropt|cropb)', p): o[p] = v or 0

    def _fin_pict(s, o):
        try: d = o['bin'] or bytes.fromhex(re.sub(rb'[^0-9a-fA-F]', b'', b''.join(o['hex'])).decode()[:2 * (len(s.d) // 2)])
        except ValueError:
            t = re.sub(rb'[^0-9a-fA-F]', b'', b''.join(o['hex']))
            d = bytes.fromhex(t[:len(t) // 2 * 2].decode())
        w, h = (abs(o.get(k, 0)) / 20 for k in ('picwgoal', 'pichgoal'))
        if o['tipo'] == 'dib' and len(d) > 40:
            tam, bits, usados = struct.unpack('<I', d[:4])[0], struct.unpack('<H', d[14:16])[0], struct.unpack('<I', d[32:36])[0]
            paleta = (min(usados, 256) or 2 ** bits if bits <= 8 else 0) * 4
            d = a_png(b'BM' + struct.pack('<IHHI', len(d) + 14, 0, 0, 14 + min(tam, 200) + paleta) + d) or b''
        elif o['tipo'] == 'wmf' and d[:4] != b'\xd7\xcd\xc6\x9a' and d:
            c = struct.pack('<IHhhhhHI', 0x9ac6cdd7, 0, 0, 0, *(min(max(tw(x), 1), 32767) for x in (w or 72, h or 72)), 1440, 0)
            n = 0
            for x in struct.unpack('<10H', c): n ^= x
            d = c + struct.pack('<H', n) + d
        if not tipo_imagen(d):
            if d: s.doc.pierde('algunas imágenes en un formato desconocido')
            return
        nw, nh = puntos_de(d)
        w, h = w or nw or 72, h or nh or 72
        rec = [o.get('piccrop' + k, 0) / 20 for k in 'ltrb']
        if any(x > 0 for x in rec): d = recortar(d, *(max(r, 0) / t for r, t in zip(rec, (w, h, w, h))))
        ex, ey = (min(max(o.get(k, 100), 1), 5000) / 100 for k in ('picscalex', 'picscaley'))
        x = Imagen(d, max(w - rec[0] - rec[2], 1) * ex, max(h - rec[1] - rec[3], 1) * ey, limpio(''.join(o['desc'])), None, s.grupos[-1].url if s.grupos else '')
        if s.dib is not None: s.dib['pict'] = x
        elif s.grupos and s.grupos[-1].dest == 'texto' and not s.grupos[-1].borrado: s.ctx.partes.append(x)

    def _propiedad(s, o, v):
        n = o.get('n') if isinstance(o, dict) else None
        if not n: return
        if o.get('pict'):
            if n == 'wzDescription': o['pict']['desc'].append(v)
        elif s.dib is not None: s.dib['props'][n] = v.strip()

    def _shp_palabra(s, p, v):
        o = s.dib
        if o is None: return
        k = {'shpleft': 'l', 'shptop': 't', 'shpright': 'r', 'shpbottom': 'b'}.get(p)
        if k: o[k] = v or 0
        elif p in ('shpbxpage', 'shpbxmargin', 'shpbxcolumn'): o['bx'] = p[5:]
        elif p in ('shpbypage', 'shpbymargin', 'shpbypara'): o['by'] = p[5:]
        elif p == 'shpfblwtxt': o['detras'] = v == 1

    def _dibujo(s):
        if s.dib is not None: return                # una forma dentro de un grupo
        o = s.dib = {'props': {}, 'pict': None, 'cuadro': [], 'l': 0, 't': 0, 'r': 0, 'b': 0}
        c, url = s.ctx, s.e.url
        def fin():
            s.dib = None
            x, q = o['pict'], o['props']
            if x:
                num = lambda n: int(q[n]) if re.fullmatch(r'-?\d{1,9}', q.get(n, '')) else 0
                rh = {0: 'margin', 1: 'page', 2: 'column', 3: 'character'}.get(num('posrelh')) if 'posrelh' in q else {'xpage': 'page', 'xmargin': 'margin'}.get(o.get('bx'), 'column')
                rv = {0: 'margin', 1: 'page', 2: 'paragraph', 3: 'line'}.get(num('posrelv')) if 'posrelv' in q else {'ypage': 'page', 'ymargin': 'margin'}.get(o.get('by'), 'paragraph')
                if o['r'] > o['l'] and o['b'] > o['t']: x.w, x.h = (o['r'] - o['l']) / 20, (o['b'] - o['t']) / 20
                x.lugar = {'h': (rh or 'page', o['l'] / 20, {1: 'left', 2: 'center', 3: 'right'}.get(num('posh'), '')), 'v': (rv or 'page', o['t'] / 20, {1: 'top', 2: 'center', 3: 'bottom'}.get(num('posv'), '')),
                           'detras': bool(o.get('detras') or num('fBehindDocument'))}
                x.alt, x.url = x.alt or limpio(q.get('wzDescription', '')), url
                c.partes.append(x)
            c.aparte += o['cuadro']
            if o['cuadro']: s.doc.pierde('los cuadros de texto: su texto queda como párrafos')
            elif not x: s.doc.pierde('los dibujos y las formas')
        s._abre('shp', [], fin)

    def _cuadro(s):
        o = s.dib
        if o is None: return
        s.dib = None
        s._aparte(lambda b: (o['cuadro'].extend(b), setattr(s, 'dib', o)))

    def _fin_fondo(s):
        v = s.dib['props'].get('fillColor', '') if s.dib else ''
        s.dib = None
        if v.isdigit() and int(v) < 1 << 24: s.doc.hoja.fondo = '%02X%02X%02X' % (int(v) & 255, int(v) >> 8 & 255, int(v) >> 16)

    # ----- hoja y secciones -----
    def _hoja_palabra(s, p, v):
        h, n = s.doc.hoja, abs(v or 0) / 20
        k = {'paperw': 'w', 'paperh': 'h', 'margl': 'izq', 'margr': 'der', 'margt': 'arriba', 'margb': 'abajo', 'headery': 'enc', 'footery': 'pie', 'pgwsxn': 'w', 'pghsxn': 'h', 'marglsxn': 'izq', 'margrsxn': 'der',
             'margtsxn': 'arriba', 'margbsxn': 'abajo'}.get(p)
        if k:
            if s.nsec == 0: setattr(h, k, min(n, 1600))
            elif k in 'wh' and abs(getattr(h, k) - n) > 1: s.doc.pierde('el tamaño distinto de algunas páginas: todas quedan como las primeras')
        elif p == 'cols' and s.nsec == 0: h.columnas = min(max(v or 1, 1), 9)
        elif p == 'titlepg': s.titlepg = s.titlepg or s.nsec == 0
        elif p == 'facingp': s.facing = True
        elif p == 'sect':
            if s.ctx.partes: s._par()
            s._nivel(0)
            s.nsec += 1
            s.seccion = True
        elif p == 'sectd': s.sbk = True
        elif p == 'sbknone': s.sbk = False
        elif p in ('sbkpage', 'sbkodd', 'sbkeven', 'sbkcol'): s.sbk = True
        elif p == 'deff': s.deff = v or 0
        elif p == 'ansicpg' and v:
            try: s.cp = codecs.lookup('cp%d' % v if v != 65001 else 'utf-8').name
            except LookupError: pass
        elif p in ('mac', 'pc', 'pca'): s.cp = {'mac': 'mac_roman', 'pc': 'cp437', 'pca': 'cp850'}[p]
        elif p == 'deflang' and v: s.doc.idioma = {1034: 'es-ES', 3082: 'es-ES', 2058: 'es-MX', 1033: 'en-US', 2057: 'en-GB', 1036: 'fr-FR', 1031: 'de-DE', 1040: 'it-IT', 1046: 'pt-BR', 2070: 'pt-PT'}.get(v, s.doc.idioma)
        elif p == 'ftnalt' and s.nota: s.nota.final = True

    def _final(s):
        if s.ctx.partes: s._par()
        s._nivel(0)
        d = s.doc
        d.bloques = s.ctx.pila[0]['bloques'] or [s._vacio()]
        for x in (d.encabezados, d.pies):
            if not s.titlepg: x.pop('primera', None)
            if not s.facing: x.pop('pares', None)
        d.estilos['Normal'] = s.estilos.get(0) or Estilo('Normal', dict(PARRAFO), {**LETRA, 'sz': 12.0, 'fuente': (s.fuentes.get(s.deff) or {}).get('nombre') or 'Times New Roman'})
        d.estilos['Normal'].nombre = 'Normal'
        return numerar(d)


def _empiezan(d, donde, c):
    """Columnas donde empieza alguna celda de la fila."""
    r = set()
    for x in d['x']:
        r.add(c)
        c = donde(x)
    return r


class _Colores:
    """Junta los colores de \\colortbl: cada ';' termina uno."""
    def __init__(s, l): s.l = l
    def append(s, t):
        for _ in range(t.count(';')):
            o = s.l.e.obj
            if len(s.l.colores) < 5000: s.l.colores.append('%02X%02X%02X' % tuple(o.get(k, 0) for k in ('red', 'green', 'blue')) if o else None)
            o.clear()


def leer(datos):
    """Los bytes de un .rtf -> Doc."""
    if not datos.lstrip()[:5] == b'{\\rtf': raise NoSeAbre('El archivo no es un RTF')
    return _Lector(datos.lstrip()).todo()
