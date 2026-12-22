"""Documento neutro entre Word y los demás formatos (ODT, RTF, HTML, EPUB, TXT y .doc). Sin GTK.

Los lectores de cada formato arman un `Doc` y `docx_armar.armar` lo pasa a .docx; al exportar, `docx_leer.leer` arma el `Doc`
desde documento.py y cada escritor lo pasa a su formato. Las medidas van en puntos y los colores en 'RRGGBB'.
Cada párrafo lleva su formato ya resuelto (`p` y la `f` de sus corridas) además del nombre de su estilo."""
import io, re, struct, zipfile
from dataclasses import dataclass, field
from lxml import etree
from documento import contar

# Lo que vale cada propiedad cuando no se dice nada
LETRA = {'b': False, 'i': False, 'u': False, 'strike': False, 'caps': False, 'smallCaps': False, 'vanish': False,
         'sz': 11.0, 'color': None, 'fondo': None, 'vert': None, 'fuente': None}
PARRAFO = {'jc': 'left', 'antes': 0.0, 'despues': 0.0, 'linea': 1.0, 'izq': 0.0, 'der': 0.0, 'pri': 0.0, 'sombra': None,
           'bordes': (), 'salto': False, 'junto': False, 'contextual': False, 'tabs': (), 'rtl': False}
LADOS = ('arriba', 'izq', 'abajo', 'der')
LADO_WORD = {'arriba': 'top', 'izq': 'left', 'abajo': 'bottom', 'der': 'right'}

RESALTES = {'yellow': 'FFFF00', 'green': '00FF00', 'cyan': '00FFFF', 'magenta': 'FF00FF', 'blue': '0000FF', 'red': 'FF0000',
            'darkBlue': '000080', 'darkCyan': '008080', 'darkGreen': '008000', 'darkMagenta': '800080', 'darkRed': '800000',
            'darkYellow': '808000', 'darkGray': '808080', 'lightGray': 'C0C0C0', 'black': '000000', 'white': 'FFFFFF'}

# Viñetas de las letras Symbol y Wingdings, que solo se ven bien con esas letras
SIMBOLOS = {'\uf0b7': '•', '\uf0a7': '▪', '\uf0d8': '➢', '\uf0fc': '✓', '\uf076': '❖', '\uf0a8': '☐', '\uf06f': '☐', '\uf0fe': '☑',
            '\uf0e0': '→', '\uf0ae': '→', '\uf02d': '–', '\uf0a3': '≤', '\uf0b3': '≥', '\uf0b9': '≠', '\uf0b1': '±', '\uf0b4': '×', '\uf0b0': '°'}

MAX_ZIP = 300 * 1024 * 1024        # bytes sin comprimir que se aceptan en total
MAX_XML = 120 * 1024 * 1024
MAX_CELDAS = 200_000
ILEGAL = re.compile('[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]')
ESQUEMA = re.compile(r'(https?|ftp|mailto|tel|sms):', re.I)


class NoSeAbre(ValueError):
    """No se puede abrir; el mensaje es para el usuario."""


@dataclass
class Corrida:
    """Texto con el mismo formato; '\\t' es tabulador y '\\n' es salto de renglón."""
    texto: str
    f: dict
    url: str = ''


@dataclass
class Imagen:
    """`lugar` es None si va en el renglón; si flota: {'h': (respecto a, desplazamiento, alineación), 'v': igual, 'detras': bool}."""
    datos: bytes
    w: float
    h: float
    alt: str = ''
    lugar: dict = None
    url: str = ''


@dataclass
class Salto:
    tipo: str = 'pagina'          # o 'columna'


@dataclass
class Nota:
    bloques: list
    final: bool = False
    numero: int = 0


@dataclass
class Comentario:
    autor: str
    texto: str


@dataclass
class Campo:
    tipo: str                     # 'pagina' o 'paginas'
    f: dict


@dataclass
class Ancla:
    nombre: str


@dataclass
class Parrafo:
    estilo: str = 'Normal'
    p: dict = field(default_factory=dict)
    f: dict = field(default_factory=dict)          # letra del estilo del párrafo, la que se usaría al escribir en él
    partes: list = field(default_factory=list)
    lista: tuple = None                            # (id de lista, nivel)
    marca: str = ''
    numero: int = 0

    @property
    def texto(s): return ''.join(x.texto for x in s.partes if isinstance(x, Corrida))


@dataclass
class Celda:
    bloques: list = field(default_factory=list)
    cols: int = 1
    filas: int = 1
    fondo: str = None
    bordes: dict = field(default_factory=dict)     # lado -> (tipo, grosor, color) o None
    valign: str = 'top'
    margen: tuple = (0, 5.4, 0, 5.4)


@dataclass
class Fila:
    celdas: list                                   # solo las que empiezan en esta fila
    alto: float = 0
    titulo: bool = False


@dataclass
class Tabla:
    filas: list
    anchos: list
    jc: str = 'left'
    sangria: float = 0


@dataclass
class Estilo:
    nombre: str
    p: dict
    f: dict
    titulo: int = 0                                # 1 a 9 si es un título


@dataclass
class Nivel:
    formato: str = 'decimal'                       # como en Word; 'bullet' o 'none' también
    texto: str = '%1.'
    inicio: int = 1
    izq: float = 36
    pri: float = -18


@dataclass
class Lista:
    """Las listas del mismo `grupo` siguen la cuenta; `inicios` la vuelve a empezar en esos niveles."""
    niveles: list
    grupo: str = ''
    inicios: dict = field(default_factory=dict)


@dataclass
class Hoja:
    w: float = 612
    h: float = 792
    izq: float = 72
    der: float = 72
    arriba: float = 72
    abajo: float = 72
    enc: float = 36
    pie: float = 36
    columnas: int = 1
    fondo: str = None

    @property
    def util(s): return max(s.w - s.izq - s.der, 36)


@dataclass
class Doc:
    bloques: list = field(default_factory=list)
    estilos: dict = field(default_factory=dict)
    listas: dict = field(default_factory=dict)
    hoja: Hoja = field(default_factory=Hoja)
    encabezados: dict = field(default_factory=dict)      # 'normal', 'primera' y 'pares' -> bloques
    pies: dict = field(default_factory=dict)
    titulo: str = ''
    autor: str = ''
    idioma: str = ''
    perdidas: list = field(default_factory=list)         # lo que no se conserva, para decirlo

    def pierde(s, t):
        if t not in s.perdidas: s.perdidas.append(t)


# ----- propiedades -----
def diferencia(a, base, omision):
    """Lo de `a` que no es igual en `base`; lo que falta en uno vale lo de `omision`."""
    r = {}
    for k in omision:
        v = a.get(k, omision[k])
        if v != base.get(k, omision[k]): r[k] = v
    return r


def limpio(t): return ILEGAL.sub('', t)


def color(c):
    """'#abc', 'aabbcc'... -> 'AABBCC', o None."""
    c = (c or '').strip().lstrip('#')
    if re.fullmatch('[0-9A-Fa-f]{3}', c): c = ''.join(x * 2 for x in c)
    return c.upper() if re.fullmatch('[0-9A-Fa-f]{6}', c) else None


def url_buena(u):
    """La dirección si es segura de abrir (web, correo, teléfono o un lugar del mismo documento); si no, ''."""
    u = re.sub('[\x00-\x20\x7f]', '', limpio(u or '')) if not (u or '').startswith('#') else limpio(u)
    if u[:1] == '#': return u if len(u) > 1 else ''
    if u.lower().startswith('www.'): u = 'http://' + u
    return u if ESQUEMA.match(u) else ''


def tipo_de_campo(ins):
    """'pagina' o 'paginas' si las instrucciones de un campo de Word son el número de hoja o el total."""
    return {'PAGE': 'pagina', 'NUMPAGES': 'paginas', 'SECTIONPAGES': 'paginas'}.get(((ins or '').split() or [''])[0].upper())


def url_de_campo(ins):
    """La dirección de un campo HYPERLINK de Word, o ''."""
    m = re.match(r'\s*HYPERLINK\s*(\\l\s*)?"?([^"\\]*)"?(?:\s*\\l\s*"([^"]*)")?', ins or '', re.I)
    if not m: return ''
    return url_buena('#' + m[2].strip()) if m[1] else url_buena(m[2].strip()) or url_buena('#' + (m[3] or ''))


def agrega(partes, texto, f, url=''):
    """Pone texto al final, junto con la corrida anterior si tiene el mismo formato."""
    texto = limpio(texto)
    if not texto: return
    u = partes[-1] if partes else None
    if isinstance(u, Corrida) and u.f == f and u.url == url: u.texto += texto
    else: partes.append(Corrida(texto, f, url))


def sin_espacio(bloques):
    """Las notas suelen traer un espacio entre su número y el texto; aquí lo pone cada formato."""
    p = bloques[0] if bloques and isinstance(bloques[0], Parrafo) else None
    while p and p.partes and isinstance(p.partes[0], Corrida):
        p.partes[0].texto = p.partes[0].texto.lstrip(' \t')
        if p.partes[0].texto: break
        p.partes.pop(0)
    return bloques


# ----- recorrer -----
def parrafos(bloques, notas=False):
    """Todos los párrafos en orden, también los de las tablas (y los de las notas)."""
    for b in bloques:
        if isinstance(b, Tabla):
            for r in b.filas:
                for c in r.celdas: yield from parrafos(c.bloques, notas)
        else:
            yield b
            if notas:
                for x in b.partes:
                    if isinstance(x, Nota): yield from parrafos(x.bloques, notas)


def todos(doc):
    """Los párrafos del cuerpo, las notas, los encabezados y los pies."""
    yield from parrafos(doc.bloques, True)
    for d in (doc.encabezados, doc.pies):
        for b in d.values(): yield from parrafos(b, True)


def numerar(doc):
    """Calcula la viñeta o el número de cada párrafo de lista y el número de cada nota."""
    cuenta, vistas = {}, set()
    for d in (doc.bloques, *doc.encabezados.values(), *doc.pies.values()):
        for p in parrafos(d): _marca(doc, p, cuenta, vistas)
    n = {False: 0, True: 0}
    for p in parrafos(doc.bloques):
        for x in p.partes:
            if isinstance(x, Nota):
                n[x.final] += 1
                x.numero = n[x.final]
                for q in parrafos(x.bloques): _marca(doc, q, cuenta, vistas)
    return doc


def _marca(doc, p, cuenta, vistas):
    p.marca, p.numero = '', 0
    l = doc.listas.get(p.lista[0]) if p.lista else None
    if l is None or not 0 <= p.lista[1] < len(l.niveles):
        p.lista = None
        return
    i, niv = p.lista
    c = cuenta.setdefault(l.grupo or i, {})
    if i not in vistas:
        vistas.add(i)
        for k, v in l.inicios.items(): c[k] = v - 1
    c[niv] = c.get(niv, l.niveles[niv].inicio - 1) + 1
    for k in [k for k in c if k > niv]: del c[k]
    x = l.niveles[niv]
    p.numero = c[niv]
    if x.formato == 'bullet': p.marca = x.texto
    elif x.formato != 'none':
        def uno(m):
            k = int(m[1]) - 1
            if k >= len(l.niveles): return ''
            f = l.niveles[k].formato
            return '' if f in ('bullet', 'none') else contar(c.get(k, l.niveles[k].inicio), f)
        p.marca = re.sub(r'%(\d)', uno, x.texto)


def rejilla(t):
    """[(celda, fila, columna)] según lo que ocupa cada una."""
    r, ocupa = [], {}
    for i, f in enumerate(t.filas):
        c = 0
        for x in f.celdas:
            while ocupa.get((i, c)): c += 1
            r.append((x, i, c))
            for a in range(x.filas):
                for b in range(x.cols): ocupa[i + a, c + b] = x
            c += x.cols
    return r, ocupa


def unir_filas(filas, vacio):
    """Filas de RTF o de .doc -> Tabla. Cada fila trae sus propias orillas (en twips): la cuadrícula es la unión de todas.

    `filas` son pares (bloques de cada celda, {'left', 'gaph', 'jc', 'alto', 'titulo', 'pad', 'b', 'celdas'}); cada celda dice su orilla
    derecha 'x', sus bordes 'b' ya resueltos y si se une con la de la izquierda ('mrg') o con la de arriba ('vmrg')."""
    if not filas: return None
    xs = []
    for celdas, d in filas:
        a, d['x'] = d['left'], []
        for i in range(max(len(celdas), len(d['celdas']))):
            a = max(d['celdas'][i]['x'] if i < len(d['celdas']) else a + 1440, a + 20)
            d['x'].append(a)
        xs += [d['left'], *d['x']]
    orillas = []
    for x in sorted(xs):
        if not orillas or x - orillas[-1] > 15: orillas.append(x)
    if len(orillas) > 1000: raise NoSeAbre('El documento tiene tablas demasiado grandes')
    donde = lambda x: min(range(len(orillas)), key=lambda i: abs(orillas[i] - x))
    ncols, d0 = len(orillas) - 1, filas[0][1]
    res = Tabla([], [(b - a) / 20 for a, b in zip(orillas, orillas[1:])], d0['jc'], (orillas[0] + (d0['gaph'] if orillas[0] == -d0['gaph'] else 0)) / 20)
    lado = dict(zip(LADOS, 'tlbr'))
    abiertas = {}
    for i, (celdas, d) in enumerate(filas):
        fila, c, previa, empiezan = Fila([], d['alto'], d['titulo']), donde(d['left']), None, set()
        if c: fila.celdas.append(Celda([vacio()], c))
        for j, x in enumerate(d['x']):
            fin = min(max(donde(x), c + 1), ncols)
            if fin <= c: break
            q = d['celdas'][j] if j < len(d['celdas']) else {'b': {}}
            if q.get('mrg') and previa is not None:
                previa.cols += fin - c
                c = fin
                continue
            empiezan.add(c)
            if q.get('vmrg') and c in abiertas and abiertas[c].cols == fin - c:
                abiertas[c].filas += 1
                previa, c = None, fin
                continue
            pad = {'t': 0, 'b': 0, 'l': d['gaph'] / 20, 'r': d['gaph'] / 20, **d['pad'], **q.get('pad', {})}
            orilla = {'t': i == 0, 'b': i == len(filas) - 1, 'l': j == 0, 'r': j == len(d['x']) - 1}
            bordes = {l: q['b'][k] if k in q['b'] else d['b'].get(k if orilla[k] else 'h' if k in 'tb' else 'v') for l, k in lado.items()}
            previa = abiertas[c] = Celda(celdas[j] if j < len(celdas) else [vacio()], fin - c, 1, q.get('fondo'), bordes, q.get('v', 'top'),
                                         tuple(max(pad[k], 0) for k in 'tlbr'))
            fila.celdas.append(previa)
            c = fin
        for k in set(abiertas) - empiezan: del abiertas[k]
        if c < ncols: fila.celdas.append(Celda([vacio()], ncols - c))
        res.filas.append(fila)
    return res


# ----- imágenes -----
def tipo_imagen(d):
    """Extensión según los primeros bytes, o ''."""
    if d[:8] == b'\x89PNG\r\n\x1a\n': return 'png'
    if d[:3] == b'\xff\xd8\xff': return 'jpg'
    if d[:6] in (b'GIF87a', b'GIF89a'): return 'gif'
    if d[:2] == b'BM': return 'bmp'
    if d[:4] in (b'II*\0', b'MM\0*'): return 'tif'
    if d[:4] == b'RIFF' and d[8:12] == b'WEBP': return 'webp'
    if d[:4] == b'\x01\0\0\0' and d[40:44] == b' EMF': return 'emf'
    if d[:4] in (b'\xd7\xcd\xc6\x9a', b'\x01\0\x09\0', b'\x02\0\x09\0'): return 'wmf'
    if b'<svg' in d[:2000]: return 'svg'
    return ''


MIME = {'png': 'image/png', 'jpg': 'image/jpeg', 'gif': 'image/gif', 'bmp': 'image/bmp', 'tif': 'image/tiff', 'webp': 'image/webp',
        'emf': 'image/x-emf', 'wmf': 'image/x-wmf', 'svg': 'image/svg+xml'}


def a_png(d):
    """Los datos como PNG, o None si no se entienden."""
    from PIL import Image
    try:
        with Image.open(io.BytesIO(d)) as i:
            b = io.BytesIO()
            (i if i.mode in ('1', 'L', 'LA', 'P', 'RGB', 'RGBA') else i.convert('RGB')).save(b, 'PNG')
            return b.getvalue()
    except Exception: return None


def dib_a_png(d):
    """Un mapa de bits de Windows sin encabezado de archivo, como PNG; b'' si no se entiende."""
    if len(d) < 41: return b''
    tam, bits, usados = struct.unpack('<I', d[:4])[0], struct.unpack('<H', d[14:16])[0], struct.unpack('<I', d[32:36])[0]
    paleta = (min(usados, 256) or 2 ** bits if bits <= 8 else 0) * 4
    return a_png(b'BM' + struct.pack('<IHHI', len(d) + 14, 0, 0, 14 + min(tam, 200) + paleta) + d) or b''


def wmf_con_medida(d, w, h):
    """Un WMF con el encabezado que dice su tamaño (en puntos); sin él, otros programas no lo muestran bien."""
    if not d or d[:4] == b'\xd7\xcd\xc6\x9a': return d
    c, n = struct.pack('<IHhhhhHI', 0x9ac6cdd7, 0, 0, 0, *(min(max(round(x * 20), 1), 32767) for x in (w, h)), 1440, 0), 0
    for x in struct.unpack('<10H', c): n ^= x
    return c + struct.pack('<H', n) + d


def recortar(d, izq, arriba, der, abajo):
    """La imagen sin esas fracciones de cada orilla; si no se puede, igual que estaba."""
    from PIL import Image
    if not any(x > .0005 for x in (izq, arriba, der, abajo)) or izq + der > .99 or arriba + abajo > .99: return d
    try:
        with Image.open(io.BytesIO(d)) as i:
            w, h = i.size
            caja = (max(round(w * izq), 0), max(round(h * arriba), 0), min(round(w * (1 - der)), w), min(round(h * (1 - abajo)), h))
            b, forma = io.BytesIO(), i.format
            c = i.crop(caja)
            if forma == 'JPEG': c.save(b, 'JPEG', quality=92)
            else: (c if c.mode in ('1', 'L', 'LA', 'P', 'RGB', 'RGBA') else c.convert('RGB')).save(b, 'PNG')
            return b.getvalue()
    except Exception: return d


def puntos_de(d):
    """Tamaño natural en puntos, o (0, 0)."""
    from PIL import Image
    try:
        with Image.open(io.BytesIO(d)) as i:
            ppp = i.info.get('dpi') or (96, 96)
            return tuple(i.size[k] * 72 / (float(ppp[k]) if float(ppp[k]) > 10 else 96) for k in (0, 1))
    except Exception: return 0, 0


# ----- archivos que no son de confianza -----
class Zip:
    """Lee un ZIP con límite de tamaño ya descomprimido y sin escribir nada en el disco."""
    def __init__(s, datos):
        try: s.z = zipfile.ZipFile(io.BytesIO(datos))
        except (zipfile.BadZipFile, ValueError, OSError) as e: raise NoSeAbre('El archivo está dañado') from e
        s.queda, s.hechos = MAX_ZIP, {}
        s.nombres = set(s.z.namelist())

    def leer(s, nombre):
        """Los bytes de una entrada, o None si no está."""
        if nombre not in s.nombres: return None
        if nombre not in s.hechos:
            try:
                if s.z.getinfo(nombre).flag_bits & 1: raise NoSeAbre('El archivo tiene contraseña')
                with s.z.open(nombre) as f: d = f.read(s.queda + 1)
            except NoSeAbre: raise
            except Exception as e: raise NoSeAbre('El archivo está dañado') from e
            if len(d) > s.queda: raise NoSeAbre('El archivo es demasiado grande para abrirlo')
            s.queda -= len(d)
            s.hechos[nombre] = d
        return s.hechos[nombre]


def leer_xml(d):
    """XML sin entidades externas, sin red y sin DTD."""
    if d is None: return None
    if len(d) > MAX_XML: raise NoSeAbre('El archivo es demasiado grande para abrirlo')
    try: r = etree.fromstring(d, etree.XMLParser(resolve_entities=False, no_network=True, load_dtd=False, huge_tree=False, remove_comments=True,
                                                 remove_pis=True))
    except etree.XMLSyntaxError as e: raise NoSeAbre('El archivo está dañado') from e
    return r
