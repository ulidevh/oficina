"""Motor de fórmulas y formato de números. No depende de GTK."""
import datetime as dt, math, re, statistics
from collections import OrderedDict
from openpyxl.utils import get_column_letter as letra, column_index_from_string as num_col
from openpyxl.utils.datetime import to_excel, from_excel

MAXF, MAXC = 1048576, 16384
MAX_ARBOLES = 2048

ES = dict(p.split('=') for p in '''SUMA=SUM PROMEDIO=AVERAGE MIN=MIN MAX=MAX CONTAR=COUNT CONTARA=COUNTA
CONTAR.BLANCO=COUNTBLANK SI=IF SI.ERROR=IFERROR SI.ND=IFNA SI.CONJUNTO=IFS Y=AND O=OR NO=NOT XO=XOR REDONDEAR=ROUND
REDONDEAR.MAS=ROUNDUP REDONDEAR.MENOS=ROUNDDOWN ENTERO=INT TRUNCAR=TRUNC ABS=ABS RAIZ=SQRT RCUAD=SQRT POTENCIA=POWER
RESIDUO=MOD EXP=EXP LN=LN LOG=LOG LOG10=LOG10 PI=PI PRODUCTO=PRODUCT MEDIANA=MEDIAN MODA=MODE DESVEST=STDEV
DESVESTP=STDEVP VAR=VAR VARP=VARP K.ESIMO.MAYOR=LARGE K.ESIMO.MENOR=SMALL JERARQUIA=RANK SUMAR.SI=SUMIF
SUMAR.SI.CONJUNTO=SUMIFS CONTAR.SI=COUNTIF CONTAR.SI.CONJUNTO=COUNTIFS PROMEDIO.SI=AVERAGEIF
PROMEDIO.SI.CONJUNTO=AVERAGEIFS SUMAPRODUCTO=SUMPRODUCT BUSCARV=VLOOKUP BUSCARH=HLOOKUP BUSCARX=XLOOKUP INDICE=INDEX
COINCIDIR=MATCH CONCATENAR=CONCATENATE CONCAT=CONCAT UNIRCADENAS=TEXTJOIN IZQUIERDA=LEFT DERECHA=RIGHT EXTRAE=MID
LARGO=LEN MAYUSC=UPPER MINUSC=LOWER NOMPROPIO=PROPER ESPACIOS=TRIM SUSTITUIR=SUBSTITUTE ENCONTRAR=FIND HALLAR=SEARCH
TEXTO=TEXT VALOR=VALUE IGUAL=EXACT REPETIR=REPT HOY=TODAY AHORA=NOW FECHA=DATE AÑO=YEAR MES=MONTH DIA=DAY
DIASEM=WEEKDAY FECHA.MES=EDATE FIN.MES=EOMONTH SIFECHA=DATEDIF DIAS=DAYS HORA=HOUR MINUTO=MINUTE SEGUNDO=SECOND
ELEGIR=CHOOSE FILA=ROW COLUMNA=COLUMN FILAS=ROWS COLUMNAS=COLUMNS ESBLANCO=ISBLANK ESNUMERO=ISNUMBER ESTEXTO=ISTEXT
ESERROR=ISERROR PAGO=PMT VF=FV VA=PV VNA=NPV SENO=SIN COS=COS TAN=TAN SIGNO=SIGN RADIANES=RADIANS GRADOS=DEGREES
VERDADERO=TRUE FALSO=FALSE'''.split())
ES.update(p.split('=') for p in '''SUMA.CUADRADOS=SUMSQ COCIENTE=QUOTIENT REDOND.MULT=MROUND FACT=FACT M.C.D=GCD M.C.M=LCM
MIN.SI.CONJUNTO=MINIFS MAX.SI.CONJUNTO=MAXIFS PERCENTIL=PERCENTILE PERCENTIL.INC=PERCENTILE.INC
CUARTIL=QUARTILE CUARTIL.INC=QUARTILE.INC COEF.DE.CORREL=CORREL DESVEST.M=STDEV.S DESVEST.P=STDEV.P VAR.M=VAR.S VAR.P=VAR.P
LIMPIAR=CLEAN REEMPLAZAR=REPLACE UNICAR=UNICHAR UNICODE=UNICODE TEXTOANTES=TEXTBEFORE TEXTODESPUES=TEXTAFTER
NSHORA=TIME ISO.NUM.DE.SEMANA=ISOWEEKNUM DIAS.LAB=NETWORKDAYS DIA.LAB=WORKDAY
ESLOGICO=ISLOGICAL ESNOD=ISNA ESERR=ISERR NOD=NA'''.split())
EN = {}
for _e, _i in ES.items():
    EN.setdefault(_i, _e)
EN['SQRT'] = 'RAIZ'
MODERNAS = {'CONCAT', 'TEXTJOIN', 'IFS', 'XLOOKUP', 'IFNA', 'DAYS', 'XOR', 'MINIFS', 'MAXIFS', 'PERCENTILE.INC',
            'QUARTILE.INC', 'STDEV.S', 'STDEV.P', 'VAR.S', 'VAR.P', 'UNICODE', 'UNICHAR', 'TEXTBEFORE', 'TEXTAFTER',
            'ISOWEEKNUM'}  # el archivo las guarda con _xlfn.
_sin_acento = str.maketrans('ÁÉÍÓÚ', 'AEIOU')


class ErrorF(Exception):
    """Error normal de hoja de cálculo (#DIV/0!, #N/A...)."""
class NoSoportada(Exception):
    """La fórmula es válida pero este motor no la calcula."""


TOK = re.compile(r'''(?P<esp>\s+)|(?P<cad>"(?:[^"]|"")*")|(?P<err>\#(?:DIV/0!|N/A|NAME\?|NULL!|NUM!|REF!|VALUE!))
|(?P<ref>(?:(?:'(?:[^']|'')+'|[\w.]+)!)?(?:\$?[A-Za-z]{1,3}\$?\d{1,7}(?::\$?[A-Za-z]{1,3}\$?\d{1,7})?(?![\w(.])
|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}(?![\w(.])|\$?\d{1,7}:\$?\d{1,7}(?![\w.])))
|(?P<num>\d+\.?\d*(?:[eE][+-]?\d+)?|\.\d+(?:[eE][+-]?\d+)?)
|(?P<fn>[^\W\d][\w.]*(?=\s*\())|(?P<nom>[^\W\d][\w.]*)|(?P<op><>|>=|<=|[-+*/^&=<>%(),;])''', re.X)
CEL = re.compile(r'(\$?)([A-Za-z]{1,3})(\$?)(\d+)$')


def fichas(f):
    """Parte la fórmula (sin el = inicial) en [(tipo, texto)]."""
    r, i = [], 0
    while i < len(f):
        m = TOK.match(f, i)
        if not m:
            raise NoSoportada('símbolo ' + f[i])
        r.append((m.lastgroup, m[0])); i = m.end()
    return r


def a_interna(f):
    """Lo que escribe el usuario (español o inglés, , o ;) -> lo que guarda el archivo."""
    try: t = fichas(f[1:])
    except NoSoportada: return f
    s = ''
    for k, x in t:
        if k == 'fn':
            n = x.upper().replace('_XLFN.', '')
            n = ES.get(n.translate(_sin_acento), ES.get(n, n))
            x = ('_xlfn.' if n in MODERNAS else '') + n
        elif k == 'nom' and x.upper() in ('VERDADERO', 'FALSO'): x = ES[x.upper()]
        elif k == 'op' and x == ';': x = ','
        elif k == 'ref' and '!' not in x: x = x.upper()
        s += x
    return '=' + s


def a_visible(f):
    try: t = fichas(f[1:])
    except NoSoportada: return f
    s = ''
    for k, x in t:
        if k == 'fn':
            n = re.sub(r'^_xlfn\.(_xlws\.)?', '', x, flags=re.I).upper()
            x = EN.get(n, n)
        elif k == 'nom' and x.upper() in ('TRUE', 'FALSE'): x = EN[x.upper()]
        s += x
    return '=' + s


def partir_ref(x):
    """'Hoja 1'!$A$1:B2 -> (prefijo, hoja o None, texto de celdas)."""
    if '!' not in x: return '', None, x
    p, c = x.rsplit('!', 1)
    return p + '!', p[1:-1].replace("''", "'") if p[0] == "'" else p, c


def limites(c):
    """Texto de celdas -> (fila1, col1, fila2, col2); None = toda la hoja en ese eje."""
    a, _, b = c.replace('$', '').partition(':')
    b = b or a
    def uno(x):
        m = re.match(r'([A-Za-z]*)(\d*)$', x)
        return (int(m[2]) if m[2] else None), (num_col(m[1].upper()) if m[1] else None)
    (f1, c1), (f2, c2) = uno(a), uno(b)
    if f1 and f2 and f1 > f2: f1, f2 = f2, f1
    if c1 and c2 and c1 > c2: c1, c2 = c2, c1
    return f1, c1, f2, c2


# Piezas de una fórmula cualquiera, aunque el motor no la sepa calcular: lo que no es una referencia pasa tal cual.
_CELDAS = r"""(?:\$?[A-Za-z]{1,3}\$?\d{1,7}(?::\$?[A-Za-z]{1,3}\$?\d{1,7})?(?![\w(.!])
|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}(?![\w(.!])|\$?\d{1,7}:\$?\d{1,7}(?![\w.!]))"""
_DENTRO = r"(?:[^\[\]']|'.|\[(?:[^\[\]']|'.)*\])*"
PIEZA = re.compile(r"""(?P<cad>"(?:[^"]|"")*")
|(?P<ext>\[\d+\][\w.]*!(?:%s)?)
|(?P<tabla>(?P<nombre>[^\W\d][\w.]*)\[(?P<dentro>%s)\])
|(?P<cor>\[%s\])
|(?P<pre>(?:'(?:[^']|'')+'|[\w.]+(?::[\w.]+)?)!)?(?P<cel>%s)
|(?P<otro>'(?:[^']|'')+'|[\w.\\]+)""" % (_CELDAS, _DENTRO, _DENTRO, _CELDAS), re.X)
ESQUINA = re.compile(r'(\$?)([A-Za-z]*)(\$?)(\d*)$')


class VariasHojas(Exception):
    """La fórmula usa una referencia a varias hojas a la vez (Hoja1:Hoja3!A1)."""


def _hoja_de(pre):
    """Prefijo de una referencia ('Hoja 1'!) -> nombre de la hoja o None."""
    if not pre: return None
    n = pre[:-1]
    return n[1:-1].replace("''", "'") if n[0] == "'" else n


def _esquinas(celdas):
    """'$A1:B$2' -> [[col fija, col, fila fija, fila], ...]; None donde abarca todo el eje."""
    r = []
    for p in celdas.split(':'):
        a, col, b, fil = ESQUINA.match(p).groups()
        if not col: a, b = '', a or b
        r.append([a, num_col(col.upper()) if col else None, b, int(fil) if fil else None])
    return r


def _de_esquinas(e):
    return ':'.join(a + (letra(c) if c else '') + b + (str(f) if f else '') for a, c, b, f in e)


def mover_tramo(v, w, en, n, limite):
    """Nuevo lugar del tramo v..w tras insertar (n>0) o borrar (n<0) desde `en`; None si se borra entero."""
    alreves = v > w
    if alreves: v, w = w, v
    if n > 0:
        if v >= en: v += n
        if w >= en: w = min(w + n, limite)
        if v > limite: return None
    else:
        fin = en - n                    # primero que sobrevive después de lo borrado
        if v >= en and w < fin: return None
        if v == 1 and w == limite: return (w, v) if alreves else (v, w)          # todo el eje sigue siendo todo el eje
        v = v if v < en else en if v < fin else v + n
        w = w if w < en else en - 1 if w < fin else w + n
    return (w, v) if alreves else (v, w)


def _mover_esquinas(e, eje, en, n, solo_fijas=False):
    """Mueve en su lugar las esquinas de una referencia. False si la referencia se pierde."""
    k, limite = (3, MAXF) if eje == 'f' else (1, MAXC)
    if e[0][k] is None: return True
    fijas = [bool(q[k - 1]) for q in e]
    if solo_fijas and not all(fijas):
        for q, fija in zip(e, fijas):
            if fija:
                r = mover_tramo(q[k], q[k], en, n, limite)
                if r is None: return False
                q[k] = r[0]
        return True
    r = mover_tramo(e[0][k], e[-1][k], en, n, limite)
    if r is None: return False
    e[0][k], e[-1][k] = r
    return True


_RARA = re.compile(r"""['"\[\\]|(?<![A-Za-z])\$?\d+:|[A-Za-z]:""")
_SIMPLE = re.compile(r"(?<![\w.$])(\$?[A-Za-z]{1,3}\$?)(\d{1,7})(?::(\$?[A-Za-z]{1,3}\$?)(\d{1,7}))?(?![\w(.])")


def _recorrer_simple(f, eje, en, n):
    """Lo mismo que recorrer() para las fórmulas más comunes (solo celdas de su hoja), que en una hoja grande son miles."""
    if eje == 'f':
        def cambia(m):
            a, v, b, w = m.groups()
            v = int(v)
            if b is None:
                if v < en: return m[0]
                if n < 0 and v < en - n or v + n > MAXF: return '#REF!'
                return a + str(v + n)
            r = mover_tramo(v, int(w), en, n, MAXF)
            return '%s%d:%s%d' % (a, r[0], b, r[1]) if r else '#REF!'
    else:
        def cambia(m):
            e = _esquinas(m[0])
            return _de_esquinas(e) if _mover_esquinas(e, eje, en, n) else '#REF!'
    return _SIMPLE.sub(cambia, f)


def recorrer(f, hoja_formula, hoja, eje, en, n, solo_fijas=False, hojas=()):
    """Ajusta referencias tras insertar (n>0) o borrar (n<0) filas ('f') o columnas ('c') de `hoja` desde `en`.

    `solo_fijas` deja quietas las partes sin $ (nombres del libro). `hojas`, en orden, permite reconocer las
    referencias a varias hojas que tocan la que cambia: no se pueden ajustar y se lanza VariasHojas."""
    propia = (hoja_formula or '').lower() == hoja.lower()
    if '!' not in f:
        if not propia: return f
        if not solo_fijas and not _RARA.search(f): return _recorrer_simple(f, eje, en, n)

    def cambia(m):
        c = m['cel']
        if c is None: return m[0]
        h = _hoja_de(m['pre'])
        if h is None:
            if not propia: return m[0]
        elif h.lower() != hoja.lower():
            if ':' in h and hojas:
                t = [x.lower() for x in hojas]
                a, b = (t.index(x.lower()) if x.lower() in t else None for x in h.split(':', 1))
                if a is not None and b is not None and min(a, b) <= t.index(hoja.lower()) <= max(a, b): raise VariasHojas(m[0])
            return m[0]
        e = _esquinas(c)
        antes = [list(q) for q in e]
        if not _mover_esquinas(e, eje, en, n, solo_fijas): return '#REF!'
        return m[0] if e == antes else (m['pre'] or '') + _de_esquinas(e)
    return PIEZA.sub(cambia, f)


def renombrar_hoja(f, viejo, nuevo):
    """Cambia el nombre de una hoja en las referencias de una fórmula."""
    citar = lambda t: "'" + t.replace("'", "''") + "'!"

    def cambia(m):
        h = _hoja_de(m['pre'])
        if h is None: return m[0]
        partes = h.split(':', 1)
        if viejo.lower() not in [p.lower() for p in partes]: return m[0]
        return citar(':'.join(nuevo if p.lower() == viejo.lower() else p for p in partes)) + m['cel']
    f = PIEZA.sub(cambia, f)
    # Nombres propios de la hoja y referencias perdidas: 'Hoja 1'!Total
    for x in {viejo, "'" + viejo.replace("'", "''") + "'"}:
        f = re.sub(r"(?<![\w'.\]])%s!(?=[^\W\d#]|#REF)" % re.escape(x), lambda m: m[0] if _es_cadena(f, m.start()) else citar(nuevo), f, flags=re.I)
    return f


def _es_cadena(f, i): return f.count('"', 0, i) % 2 == 1


def columnas_de_tabla(dentro):
    """Columnas que nombra lo que va entre corchetes: 'Monto', '[#This Row],[Monto]', '[A]:[C]'."""
    p = re.findall(r"\[((?:[^\[\]']|'.)*)\]", dentro) if '[' in dentro else [dentro.lstrip('@')]
    return [re.sub(r"'(.)", r'\1', x).strip() for x in p if x.strip() and x.strip()[0] != '#']


def cambiar_tabla(f, tabla, quitadas=(), renombres=None, propia=False):
    """Referencias a una tabla (Tabla1[Monto]): #REF! si se quitó la columna (o la tabla, con quitadas=None)."""
    if '[' not in f and quitadas is not None: return f
    quitadas = quitadas if quitadas is None else {q.lower() for q in quitadas}
    renombres = {k.lower(): v for k, v in (renombres or {}).items()}

    def cambia(m):
        if m['tabla'] is not None and m['nombre'].lower() == tabla.lower(): dentro = m['dentro']
        elif m['cor'] is not None and propia: dentro = m['cor'][1:-1]
        elif m['otro'] is not None and quitadas is None and m['otro'].lower() == tabla.lower(): return '#REF!'
        else: return m[0]
        cols = [c.lower() for c in columnas_de_tabla(dentro)]
        if quitadas is None or any(c in quitadas for c in cols): return '#REF!'
        if not any(c in renombres for c in cols): return m[0]

        def uno(x):
            limpio = re.sub(r"'(.)", r'\1', x).strip().lower()
            return re.sub(r"(['\[\]#])", r"'\1", renombres[limpio]) if limpio in renombres else x
        if '[' in dentro: dentro = re.sub(r"\[((?:[^\[\]']|'.)*)\]", lambda q: '[' + uno(q[1]) + ']', dentro)
        else: dentro = '@' * dentro.startswith('@') + uno(dentro.lstrip('@'))
        return (m['nombre'] or '') + '[' + dentro + ']'
    return PIEZA.sub(cambia, f)


class Plantilla:
    """Fórmula de una regla o validación: las partes sin $ se guardan como distancia a la celda donde se aplica."""

    def __init__(s, f, fila, col):
        s.piezas, i = [], 0
        for m in PIEZA.finditer(f):
            if m['cel'] is None: continue
            s.piezas.append(f[i:m.start()])
            e = _esquinas(m['cel'])
            for q in e:
                if q[1] and not q[0]: q[1] = s._cerca(q[1] - col, MAXC)
                if q[3] and not q[2]: q[3] = s._cerca(q[3] - fila, MAXF)
            s.piezas.append((m['pre'] or '', e))
            i = m.end()
        s.piezas.append(f[i:])

    @staticmethod
    def _cerca(d, limite):
        """Excel da la vuelta a la hoja: una distancia enorme es en realidad hacia atrás."""
        return d - limite if d > limite // 2 else d + limite if d < -(limite // 2) else d

    def refs(s): return [p for p in s.piezas if not isinstance(p, str)]

    def texto(s, fila, col):
        r = ''
        for p in s.piezas:
            if isinstance(p, str):
                r += p
                continue
            r += p[0] + _de_esquinas([[a, None if c is None else c if a else (col + c - 1) % MAXC + 1,
                                       b, None if f is None else f if b else (fila + f - 1) % MAXF + 1] for a, c, b, f in p[1]])
        return r

    def distancias(s, eje):
        """[(hoja o None, distancia)] de las partes que se mueven con la celda en ese eje."""
        k = 3 if eje == 'f' else 1
        return {(_hoja_de(pre), q[k]) for pre, e in s.refs() for q in e if q[k] is not None and not q[k - 1]}

    def mover(s, propia, hoja, eje, en, n, p, q):
        """La plantilla para una celda que estaba en `p` y queda en `q` (en el eje que cambia)."""
        r = Plantilla.__new__(Plantilla)
        r.piezas = []
        k, limite = (3, MAXF) if eje == 'f' else (1, MAXC)
        for x in s.piezas:
            if isinstance(x, str):
                r.piezas.append(x)
                continue
            pre, e = x[0], [list(y) for y in x[1]]
            if e[0][k] is None:
                r.piezas.append((pre, e))
                continue
            h = _hoja_de(pre)
            suya = propia if h is None else h.lower() == hoja.lower()
            v = [y[k] if y[k - 1] else y[k] + p for y in e]
            if min(v) < 1 or max(v) > limite:            # apunta fuera de la hoja: se conserva la distancia
                r.piezas.append((pre, e))
                continue
            w = mover_tramo(v[0], v[-1], en, n, limite) if suya else (v[0], v[-1])
            if w is None:
                r.piezas.append('#REF!')
                continue
            e[0][k], e[-1][k] = (w[0] if e[0][k - 1] else w[0] - q), (w[1] if e[-1][k - 1] else w[1] - q)
            r.piezas.append((pre, e))
        return r


def trasladar(f, df, dc):
    """Copia la fórmula (con =) a `df` filas y `dc` columnas de distancia."""
    return Plantilla(f, 1, 1).texto(1 + df, 1 + dc)


# ---------- análisis ----------
class _Analiza:
    NIVEL = {'=': 1, '<>': 1, '<': 1, '>': 1, '<=': 1, '>=': 1, '&': 2, '+': 3, '-': 3, '*': 4, '/': 4, '^': 6}

    def __init__(s, f):
        s.t = [x for x in fichas(f) if x[0] != 'esp']; s.i = 0
        s.arbol = s.expr(0)
        if s.i < len(s.t): raise NoSoportada('sintaxis')

    def ver(s): return s.t[s.i] if s.i < len(s.t) else (None, None)

    def expr(s, nivel):
        k, x = s.ver(); s.i += 1
        if k == 'num': a = ('v', float(x) if re.search('[.eE]', x) else int(x))
        elif k == 'cad': a = ('v', x[1:-1].replace('""', '"'))
        elif k == 'err': a = ('e', x)
        elif k == 'ref':
            _, h, c = partir_ref(x)
            a = ('r', h, limites(c), ':' in c)
        elif k == 'nom':
            u = x.upper()
            if u not in ('TRUE', 'FALSE'): raise NoSoportada('nombre ' + x)
            a = ('v', u == 'TRUE')
        elif k == 'fn':
            n = re.sub(r'^_XLFN\.(_XLWS\.)?', '', x.upper()); s.i += 1; args = []
            if s.ver()[1] == ')': s.i += 1
            else:
                while True:
                    if s.ver()[1] in (',', ';', ')'): args.append(('v', None))
                    else: args.append(s.expr(0))
                    c = s.ver()[1]; s.i += 1
                    if c == ')': break
                    if c not in (',', ';'): raise NoSoportada('sintaxis')
            a = ('f', n, args)
        elif x == '(':
            a = s.expr(0)
            if s.ver()[1] != ')': raise NoSoportada('sintaxis')
            s.i += 1
        elif x in ('-', '+'):
            a = s.expr(7)                  # como Excel: -2^2 = 4
            if x == '-': a = ('n', a)
        else: raise NoSoportada('sintaxis')
        while True:
            x = s.ver()[1] if s.ver()[0] == 'op' else None
            if x == '%': s.i += 1; a = ('o', '/', a, ('v', 100)); continue
            p = s.NIVEL.get(x, 0)
            if not p or p <= nivel: return a
            s.i += 1; a = ('o', x, a, s.expr(p))


def _refs(a):
    if a[0] == 'r': yield a
    elif a[0] == 'n': yield from _refs(a[1])
    elif a[0] == 'o': yield from _refs(a[2]); yield from _refs(a[3])
    elif a[0] == 'f':
        for x in a[2]: yield from _refs(x)


# ---------- conversión ----------
def numero(v):
    if v is None: return 0
    if isinstance(v, bool): return int(v)
    if isinstance(v, (int, float)): return v
    if isinstance(v, str):
        x = interpretar(v)
        if isinstance(x[0], (int, float)) and not isinstance(x[0], bool): return x[0]
        if isinstance(x[0], (dt.datetime, dt.date)): return to_excel(x[0])
    raise ErrorF('#VALUE!')


def texto(v):
    if v is None: return ''
    if isinstance(v, bool): return 'VERDADERO' if v else 'FALSO'
    if isinstance(v, (int, float)): return general(v)
    return str(v)


def logico(v):
    if isinstance(v, str):
        if v.upper() in ('TRUE', 'VERDADERO'): return True
        if v.upper() in ('FALSE', 'FALSO'): return False
        raise ErrorF('#VALUE!')
    return bool(v)


def general(v):
    if isinstance(v, float):
        if not math.isfinite(v): return '#NUM!'
        if v == int(v) and abs(v) < 1e15: return str(int(v))
        s = '%.10g' % v
        return s.replace('e', 'E')
    return str(v) if abs(v) < 10**15 else '%.10G' % v


def interpretar(s):
    """Texto tecleado -> (valor, formato sugerido o None)."""
    t = s.strip()
    if t.startswith("'"): return t[1:], '@'
    if t.upper() in ('VERDADERO', 'TRUE'): return True, None
    if t.upper() in ('FALSO', 'FALSE'): return False, None
    m = re.fullmatch(r'([-+]?)\s*(\$?)\s*([-+]?)((?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d*)?|\.\d+)([eE][-+]?\d+)?\s*(%?)', t)
    if m and not (m[1] and m[3]):
        d = m[4].replace(',', '')
        v = float(d + (m[5] or '')) if '.' in d or m[5] else int(d)
        if '-' in (m[1], m[3]): v = -v
        dec = '.00' if '.' in d else ''
        if m[6]: return round(v / 100, 12), '0' + dec + '%'
        if m[2]: return v, '"$"#,##0' + dec
        return v, '#,##0' + dec if ',' in m[4] else None
    for p, f in (('%d/%m/%Y', 'dd/mm/yyyy'), ('%d-%m-%Y', 'dd/mm/yyyy'), ('%Y-%m-%d', 'yyyy-mm-dd'), ('%d/%m/%y', 'dd/mm/yyyy')):
        try:
            d = dt.datetime.strptime(t, p)
            if d.year >= 1900: return d, f
        except ValueError: pass
    m = re.fullmatch(r'(\d{1,2}):(\d\d)(?::(\d\d))?', t)
    if m and int(m[1]) < 24 and int(m[2]) < 60 and int(m[3] or 0) < 60:
        return dt.time(int(m[1]), int(m[2]), int(m[3] or 0)), 'hh:mm:ss' if m[3] else 'hh:mm'
    return s, None


MESES = 'enero febrero marzo abril mayo junio julio agosto septiembre octubre noviembre diciembre'.split()
DIAS = 'lunes martes miércoles jueves viernes sábado domingo'.split()
_LIT = re.compile(r'"([^"]*)"|\\(.)|\[(\$[^\]]*|[^\]]*)\]|_(.)|\*(.)')


def es_fecha(f):
    f = re.sub(r'"[^"]*"|\\.|\[(?!h|m|s)[^\]]*\]', '', f or '', flags=re.I)
    return f.lower() != 'general' and bool(re.search(r'[ymdhs]', f, re.I))


def formatear(v, f='General'):
    """Valor -> texto que se muestra en la celda."""
    if v is None: return ''
    if isinstance(v, bool): return 'VERDADERO' if v else 'FALSO'
    if isinstance(v, str): return v
    f = f or 'General'
    if isinstance(v, (dt.datetime, dt.date, dt.time, dt.timedelta)):
        if not es_fecha(f): f = 'hh:mm' if isinstance(v, dt.time) else 'dd/mm/yyyy'
        v = to_excel(v)
    if f.lower() == 'general' or f == '@': return general(v)
    if es_fecha(f): return _fecha(v, f.split(';')[0])
    sec = re.split(r';(?=(?:[^"]*"[^"]*")*[^"]*$)', f)
    s, signo = sec[0], '-' if v < 0 else ''
    if v < 0 and len(sec) > 1: s, signo = sec[1], ''
    elif v == 0 and len(sec) > 2: s = sec[2]
    if s.lower().strip() == 'general': return general(v)
    return _numero(abs(v), s, signo)


def _literales(f):
    """Cambia los literales por caracteres privados para no confundirlos con el formato."""
    lit = []
    def c(m):
        if m[1] is not None: x = m[1]
        elif m[2]: x = m[2]
        elif m[3] is not None:
            if m[3].lower() in ('h', 'hh', 'm', 'mm', 's', 'ss'): return m[0]
            x = m[3][1:].split('-')[0] if m[3].startswith('$') else ''
        elif m[4]: x = ' '
        else: x = ''
        lit.append(x); return chr(0xE000 + len(lit) - 1)
    f = _LIT.sub(c, f)
    return f, lambda s: ''.join(lit[ord(x) - 0xE000] if 0xE000 <= ord(x) < 0xE000 + len(lit) else x for x in s)


def _numero(v, f, signo):
    f, pon = _literales(f)
    m = re.search(r'[0#?](?:[0#?,.- ]*[0#?])?[,.]*', f)
    if not m: return signo + pon(f)
    n = m[0]
    v *= 100 ** f.count('%')
    while n.endswith(','): n = n[:-1]; v /= 1000
    if '/' in f: return signo + general(v)
    e = re.match(r'[eE][+-]0+', f[m.end():])
    ent, _, dec = n.partition('.')
    d = len(re.findall('[0#?]', dec)); minimo = len(re.findall('0', ent)); obl = dec.count('0')
    if e:
        s = '%.*E' % (d, v)
        return pon(signo + f[:m.start()] + s + f[m.end() + e.end():])
    s = '%.*f' % (d, math.floor(v * 10**d + 0.5 + 1e-9) / 10**d if v < 1e12 else v)
    a, _, b = s.partition('.')
    while len(b) > obl and b.endswith('0'): b = b[:-1]
    a = (a if a != '0' or minimo else '').rjust(minimo, '0')
    if ',' in ent: a = re.sub(r'(?<=\d)(?=(?:\d{3})+$)', ',', a)
    if signo and not re.search('[1-9]', a + b): signo = ''
    return pon(signo + f[:m.start()] + a + ('.' + b if b or '.' in n and obl else '') + f[m.end():])


def _fecha(v, f):
    f, pon = _literales(f)
    try:
        seg = round((v % 1) * 86400)
        d = from_excel(math.floor(v)) if v >= 1 else dt.datetime(1899, 12, 31)
        if not isinstance(d, dt.datetime): d = dt.datetime(1899, 12, 31)
        d += dt.timedelta(seconds=seg)
    except (ValueError, OverflowError, TypeError): return '#NUM!'
    ampm = re.search(r'am/pm|a/p', f, re.I)
    partes = re.findall(r'\[h+\]|\[m+\]|\[s+\]|am/pm|a/p|y+|m+|d+|h+|s+|.', f, re.I | re.S)
    r = ''
    for i, p in enumerate(partes):
        q = p.lower(); c = q[0]
        if q[0] == '[' and len(q) > 2: r += str(int(v * {'h': 24, 'm': 1440, 's': 86400}[q[1]] + 1e-6))
        elif q in ('am/pm', 'a/p'): r += 'a. m.' if d.hour < 12 else 'p. m.'
        elif c == 'y': r += '%04d' % d.year if len(q) > 2 else '%02d' % (d.year % 100)
        elif c == 'm':
            ant = next((x.lower() for x in reversed(partes[:i]) if x[0].lower() in 'ymdhs['), '')
            sig = next((x.lower() for x in partes[i + 1:] if x[0].lower() in 'ymdhs'), '')
            if ant[:1] == 'h' or ant[:2] == '[h' or sig[:1] == 's': r += '%0*d' % (min(len(q), 2), d.minute)
            else: r += ('%d' % d.month, '%02d' % d.month, MESES[d.month-1][:3], MESES[d.month-1], MESES[d.month-1][0])[min(len(q), 5) - 1]
        elif c == 'd': r += ('%d' % d.day, '%02d' % d.day, DIAS[d.weekday()][:3], DIAS[d.weekday()])[min(len(q), 4) - 1]
        elif c == 'h': h = (d.hour % 12 or 12) if ampm else d.hour; r += '%0*d' % (min(len(q), 2), h)
        elif c == 's': r += '%0*d' % (min(len(q), 2), d.second)
        else: r += p
    return pon(r)


# ---------- evaluación ----------
class Rango:
    def __init__(s, m, hoja, lim): s.m, s.hoja, s.lim = m, hoja, lim
    @property
    def tam(s): f1, c1, f2, c2 = s.lim; return f2 - f1 + 1, c2 - c1 + 1
    def filas(s):
        f1, c1, f2, c2 = s.lim
        return [[s.m.valor(s.hoja, f, c) for c in range(c1, c2 + 1)] for f in range(f1, f2 + 1)]

    def valores(s, solo_presentes=False):
        for f, c in s.m.posiciones(s.hoja, s.lim, solo_presentes):
            yield s.m.valor(s.hoja, f, c)


class Motor:
    """Calcula celdas de un libro de openpyxl. `cache_archivo(hoja, f, c)` da el último valor guardado."""

    def __init__(s, libro, cache_archivo=lambda h, f, c: None):
        s.libro, s.cache_archivo, s.arboles = libro, cache_archivo, OrderedDict()
        s.limpiar()

    def limpiar(s):
        s.cache, s.curso, s.viejas = {}, set(), set()

    def hoja(s, nombre):
        for h in s.libro.worksheets:
            if h.title.lower() == nombre.lower(): return h.title
        raise ErrorF('#REF!')

    def arbol(s, f):
        try:
            a = s.arboles.pop(f)
        except KeyError:
            try:
                a = _Analiza(f[1:]).arbol
            except NoSoportada as e:
                a = str(e)
        s.arboles[f] = a
        if len(s.arboles) > MAX_ARBOLES:
            s.arboles.popitem(last=False)
        if isinstance(a, str):
            raise NoSoportada(a)
        return a

    def _crudo(s, h, f, c):
        x = s.libro[h]._cells.get((f, c))
        v = x.value if x is not None else None
        return str(v) if isinstance(v, list) else v          # texto con formato parcial

    @staticmethod
    def es_formula(v): return isinstance(v, str) and len(v) > 1 and v[0] == '=' or \
        v is not None and not isinstance(v, (str, int, float, dt.date, dt.time, dt.timedelta)) and hasattr(v, 'ref')

    def valor(s, h, f, c):
        """Valor calculado; lanza ErrorF. Las dependencias se resuelven sin recursión."""
        k = (h, f, c)
        if k not in s.cache:
            crudo = s._crudo(*k)
            if not s.es_formula(crudo):
                if isinstance(crudo, (dt.date, dt.time, dt.timedelta)):
                    return to_excel(crudo)
                if isinstance(crudo, str) and crudo.startswith('#') and TOK.fullmatch(crudo):
                    raise ErrorF(crudo)
                return crudo
            pila = [(k, False)]
            while pila:
                q, listo = pila.pop()
                if q in s.cache: s.curso.discard(q) if listo else None; continue
                v = s._crudo(*q)
                if listo:
                    s.cache[q] = s._calcular(q, v); s.curso.discard(q); continue
                if q in s.curso: s.cache[q] = ErrorF('#CIRC!'); continue
                s.curso.add(q); pila.append((q, True))
                try: refs = _refs(s.arbol(v)) if isinstance(v, str) else ()
                except NoSoportada: refs = ()
                for _, hr, lim, _ in refs:
                    try: hr = s.hoja(hr) if hr else q[0]
                    except ErrorF: continue
                    celdas = s.libro[hr]._cells
                    for ff, cc in s.posiciones(hr, s.acotar(hr, lim), solo_presentes=True):
                        x = celdas.get((ff, cc))
                        ref = (hr, ff, cc)
                        if x is not None and x.data_type == 'f' and s.es_formula(x.value) and ref not in s.cache:
                            if ref in s.curso: s.cache[q] = ErrorF('#CIRC!')
                            else: pila.append((ref, False))
        v = s.cache[k]
        if isinstance(v, ErrorF): raise ErrorF(str(v))
        return v

    def _calcular(s, q, f):
        try:
            if not isinstance(f, str): raise NoSoportada('matriz')
            v = s.ev(s.arbol(f), q)
            v = s.uno(v)
            if isinstance(v, complex): raise ErrorF('#NUM!')
            if isinstance(v, float) and not math.isfinite(v): raise ErrorF('#NUM!')
            return 0 if v is None else v
        except ErrorF as e: return ErrorF(str(e))
        except NoSoportada:
            s.viejas.add(q)
            v = s.cache_archivo(*q)
            if isinstance(v, (dt.date, dt.time, dt.timedelta)): v = to_excel(v)
            return ErrorF('#¿?') if v is None else ErrorF(v) if isinstance(v, str) and v[:1] == '#' else v
        except ZeroDivisionError: return ErrorF('#DIV/0!')
        except OverflowError: return ErrorF('#NUM!')
        except (ValueError, TypeError, IndexError, AttributeError): return ErrorF('#VALUE!')

    def acotar(s, h, lim):
        f1, c1, f2, c2 = lim; w = s.libro[h]
        return f1 or 1, c1 or 1, f2 or max(w.max_row, 1), c2 or max(w.max_column, 1)

    def posiciones(s, hoja, lim, solo_presentes=False):
        """Recorre el rango en orden de filas sin visitar celdas ausentes cuando se pueden omitir."""
        f1, c1, f2, c2 = lim
        celdas = s.libro[hoja]._cells
        if solo_presentes and (f2 - f1 + 1) * (c2 - c1 + 1) > len(celdas):
            yield from sorted(k for k in celdas if f1 <= k[0] <= f2 and c1 <= k[1] <= c2)
        else:
            for f in range(f1, f2 + 1):
                for c in range(c1, c2 + 1):
                    yield f, c

    def uno(s, v):
        if isinstance(v, Rango):
            if v.tam != (1, 1): raise NoSoportada('rango')
            return s.valor(v.hoja, v.lim[0], v.lim[1])
        if isinstance(v, list):
            if len(v) == 1 and len(v[0]) == 1: return v[0][0]
            raise NoSoportada('matriz')
        return v

    def ev(s, a, q):
        t = a[0]
        if t == 'v': return a[1]
        if t == 'e': raise ErrorF(a[1])
        if t == 'r':
            h = s.hoja(a[1]) if a[1] else q[0]
            return Rango(s, h, s.acotar(h, a[2]))
        if t == 'n': return s.op('-', 0, s.ev(a[1], q))
        if t == 'o': return s.op(a[1], s.ev(a[2], q), s.ev(a[3], q))
        n, ar = a[1], a[2]
        if n in PEREZOSAS: return PEREZOSAS[n](s, q, ar)
        if n not in FUNC: raise NoSoportada(n)
        return FUNC[n](*[s.ev(x, q) for x in ar])

    def op(s, o, a, b):
        if isinstance(a, Rango) and a.tam == (1, 1): a = s.uno(a)
        if isinstance(b, Rango) and b.tam == (1, 1): b = s.uno(b)
        if isinstance(a, (Rango, list)) or isinstance(b, (Rango, list)):
            A, B = matriz(a), matriz(b)
            nf, nc = max(len(A), len(B)), max(len(A[0]), len(B[0]))
            g = lambda M, i, j: M[i if len(M) > 1 else 0][j if len(M[0]) > 1 else 0]
            return [[s.op(o, g(A, i, j), g(B, i, j)) for j in range(nc)] for i in range(nf)]
        if o == '&': return texto(a) + texto(b)
        if o in ('=', '<>', '<', '>', '<=', '>='): return comparar(o, a, b)
        a, b = numero(a), numero(b)
        if o == '+': return _limpio(a + b, a, b)
        if o == '-': return _limpio(a - b, a, b)
        if o == '*': return a * b
        if o == '/': return a / b
        if a == 0 and b == 0: raise ErrorF('#NUM!')
        if abs(b) > 5000: a = float(a)
        return a ** b


def _limpio(r, a, b):          # 0.3-0.1-0.2 debe dar 0
    return 0 if r and abs(r) < 1e-15 * max(abs(a), abs(b)) * 4 else r


def matriz(v): return v.filas() if isinstance(v, Rango) else v if isinstance(v, list) else [[v]]


def comparar(o, a, b):
    clase = lambda v: 2 if isinstance(v, bool) else 1 if isinstance(v, str) else 0
    if a is None: a = '' if isinstance(b, str) else False if isinstance(b, bool) else 0
    if b is None: b = '' if isinstance(a, str) else False if isinstance(a, bool) else 0
    x = (clase(a), a.lower() if isinstance(a, str) else a); y = (clase(b), b.lower() if isinstance(b, str) else b)
    if o == '=': return x == y
    if o == '<>': return x != y
    if o == '<': return x < y
    if o == '>': return x > y
    return x <= y if o == '<=' else x >= y


def criterio(c):
    if isinstance(c, Rango): c = c.filas()[0][0]
    o, v = '=', c
    if isinstance(c, str):
        m = re.match(r'(<>|>=|<=|=|<|>)?(.*)$', c, re.S)
        o = m[1] or '='; v = interpretar(m[2])[0]
        if isinstance(v, dt.datetime): v = to_excel(v)
        if isinstance(v, str) and o in ('=', '<>'):
            if v == '': return lambda x: (x in (None, '')) == (o == '=')
            p = re.compile(re.sub(r'\\([*?])', lambda k: '.*' if k[1] == '*' else '.', re.escape(v)), re.I | re.S)
            return lambda x: bool(isinstance(x, str) and p.fullmatch(x)) == (o == '=')
    def f(x):
        if x is None or isinstance(x, str) != isinstance(v, str): return o == '<>'
        return comparar(o, x, v)
    return f


def plano(*a):
    for v in a:
        if isinstance(v, Rango):
            yield from v.valores()
        elif isinstance(v, list):
            for f in v: yield from f
        else: yield v


def nums(*a):
    """Números como los toma SUMA: en rangos ignora texto y lógicos; sueltos los convierte."""
    r = []
    for v in a:
        if isinstance(v, (Rango, list)):
            valores = v.valores(solo_presentes=True) if isinstance(v, Rango) else plano(v)
            r.extend(x for x in valores if isinstance(x, (int, float)) and not isinstance(x, bool))
        elif v is not None: r.append(numero(v))
    return r


def U(v):
    """Argumento escalar."""
    if isinstance(v, (Rango, list)):
        m = matriz(v)
        if len(m) > 1 or len(m[0]) > 1: raise NoSoportada('matriz')
        return m[0][0]
    return v


def N(v): return numero(U(v))
def T(v): return texto(U(v))
def I(v): return int(math.floor(N(v)))


def redondear(v, d=0, modo=0):
    v, d = N(v), I(d)
    if v == 0: return 0
    e = 10.0 ** d; x = abs(v) * e; x = float('%.14g' % x)
    x = math.floor(x + 0.5) if modo == 0 else math.ceil(x) if modo > 0 else math.floor(x)
    r = math.copysign(x / e, v)
    return int(r) if r == int(r) and abs(r) < 1e15 else r


def _uno_de(l):
    if not l: raise ErrorF('#DIV/0!')
    return l


def _si_conjunto(valores, pares):
    ms = [list(plano(p)) for p in pares[::2]]; cs = [criterio(c) for c in pares[1::2]]
    if any(len(m) != len(ms[0]) for m in ms): raise ErrorF('#VALUE!')
    idx = [i for i in range(len(ms[0])) if all(c(m[i]) for m, c in zip(ms, cs))]
    if valores is None: return idx
    v = list(plano(valores))
    return [v[i] for i in idx if i < len(v) and isinstance(v[i], (int, float)) and not isinstance(v[i], bool)]


def _sumif(r, c, s=None, media=False):
    s = s if s is not None else r
    if isinstance(s, Rango) and isinstance(r, Rango):
        f, k = s.lim[:2]; a, b = r.tam; s = Rango(s.m, s.hoja, (f, k, f + a - 1, k + b - 1))
    v = _si_conjunto(s, (r, c))
    return sum(_uno_de(v)) / len(v) if media else sum(v)


def _extremo_si(funcion, valores, *pares):
    if len(pares) < 2 or len(pares) % 2 or not isinstance(valores, Rango):
        raise ErrorF('#VALUE!')
    if any(not isinstance(r, Rango) or r.tam != valores.tam for r in pares[::2]):
        raise ErrorF('#VALUE!')
    indices = _si_conjunto(None, pares)
    fila, col = valores.lim[:2]
    ancho = valores.tam[1]
    resultado = []
    for i in indices:
        v = valores.m.valor(valores.hoja, fila + i // ancho, col + i % ancho)
        if isinstance(v, (int, float)) and not isinstance(v, bool):
            resultado.append(v)
    return funcion(resultado, default=0)


def _coincidir(x, r, t=1):
    x = U(x); l = list(plano(r)); t = N(t)
    if t == 0:
        if isinstance(x, str):
            c = criterio('=' + x) if re.search('[*?]', x) else lambda v: isinstance(v, str) and v.lower() == x.lower()
        else: c = lambda v: v is not None and comparar('=', v, x)
        for i, v in enumerate(l):
            if c(v): return i + 1
    else:
        m = None
        for i, v in enumerate(l):
            if v is None or isinstance(v, str) != isinstance(x, str): continue
            if comparar('<=' if t > 0 else '>=', v, x): m = i + 1
            else: break
        if m: return m
    raise ErrorF('#N/A')


def _buscarv(x, r, n, aprox=True, h=False):
    m = matriz(r); m = [list(z) for z in zip(*m)] if h else m
    n = I(n)
    if n < 1 or n > len(m[0]): raise ErrorF('#REF!')
    return m[_coincidir(x, [[f[0]] for f in m], 1 if logico(U(aprox)) else 0) - 1][n - 1]


def _buscarx(x, r, d, nada=None, modo=0, orden=1):
    if N(modo or 0) or N(orden if orden is not None else 1) != 1: raise NoSoportada('XLOOKUP')
    try: i = _coincidir(x, r, 0)
    except ErrorF:
        if nada is not None: return U(nada)
        raise
    d = list(plano(d)); return d[i - 1]


def _indice(r, f, c=None):
    nf, nc = r.tam if isinstance(r, Rango) else (len(r), len(r[0]))
    f = I(f); c = I(c) if c is not None else None
    if c is None: f, c = (1, f) if nf == 1 else (f, 1)
    if f > nf or c > nc or f < 0 or c < 0: raise ErrorF('#REF!')
    if isinstance(r, Rango):
        a, b = r.lim[:2]
        return Rango(r.m, r.hoja, (a + (f or 1) - 1, b + (c or 1) - 1, a + (f or nf) - 1, b + (c or nc) - 1))
    return r[f - 1][c - 1]


def _f(v):
    try: d = from_excel(N(v))
    except (ValueError, OverflowError): raise ErrorF('#NUM!')
    return d if isinstance(d, dt.datetime) else dt.datetime(1899, 12, 31, *([d.hour, d.minute, d.second] if isinstance(d, dt.time) else []))


def _fecha_de(a, m, d):
    a, m, d = I(a), I(m), I(d)
    if a < 1900: a += 1900
    a += (m - 1) // 12; m = (m - 1) % 12 + 1
    return to_excel(dt.datetime(a, m, 1) + dt.timedelta(days=d - 1))


def _mes(v, n, fin=False):
    d = _f(v); t = d.year * 12 + d.month - 1 + I(n); a, m = t // 12, t % 12 + 1
    ult = ((dt.datetime(a + m // 12, m % 12 + 1, 1)) - dt.timedelta(days=1)).day
    return to_excel(dt.datetime(a, m, ult if fin else min(d.day, ult)))


def _sifecha(a, b, u):
    a, b, u = _f(a), _f(b), T(u).lower()
    if a > b: raise ErrorF('#NUM!')
    m = (b.year - a.year) * 12 + b.month - a.month - (b.day < a.day)
    if u in ('d', 'm', 'y'): return {'d': (b - a).days, 'm': m, 'y': m // 12}[u]
    if u == 'ym': return m % 12
    raise NoSoportada('DATEDIF ' + u)


def _hora(horas, minutos, segundos):
    h, m, s = (math.trunc(N(v)) for v in (horas, minutos, segundos))
    total = h * 3600 + m * 60 + s
    if total < 0:
        raise ErrorF('#NUM!')
    return (total % 86400) / 86400


def _festivos(rango):
    return {fecha for v in plano(rango) if v not in (None, '') and (fecha := _f(v).date()).weekday() < 5}


def _dias_lab(inicio, fin, festivos=None):
    a, b = _f(inicio).date(), _f(fin).date()
    primero, ultimo = sorted((a, b))
    semanas, resto = divmod((ultimo - primero).days + 1, 7)
    dias = semanas * 5 + sum((primero.weekday() + i) % 7 < 5 for i in range(resto))
    dias -= sum(primero <= fecha <= ultimo for fecha in _festivos(festivos))
    return dias if a <= b else -dias


def _dia_lab(inicio, dias, festivos=None):
    inicio, dias = _f(inicio).date(), math.trunc(N(dias))
    if dias == 0:
        return to_excel(inicio)
    paso = 1 if dias > 0 else -1

    def avanzar(fecha, cantidad):
        semanas, resto = divmod(cantidad - 1, 5)
        while resto >= 0:
            fecha += dt.timedelta(days=paso)
            resto -= fecha.weekday() < 5
        return fecha + dt.timedelta(days=paso * 7 * semanas)

    fin = avanzar(inicio, abs(dias))
    for fecha in sorted(_festivos(festivos), reverse=paso < 0):
        en_intervalo = inicio < fecha <= fin if paso > 0 else fin <= fecha < inicio
        if en_intervalo:
            fin = avanzar(fin, 1)
    return to_excel(fin)


def _moda(*a):
    l = nums(*a); m = max(l, key=l.count, default=None)
    if m is None or l.count(m) < 2: raise ErrorF('#N/A')
    return m


def _desv(f, minimo):
    def g(*a):
        l = nums(*a)
        if len(l) < minimo: raise ErrorF('#DIV/0!')
        return f(l)
    return g


def _kesimo(r, k, rev):
    l = sorted(nums(r), reverse=rev); k = I(k)
    if not 1 <= k <= len(l): raise ErrorF('#NUM!')
    return l[k - 1]


def _percentil(rango, proporcion):
    valores = sorted(nums(rango))
    proporcion = N(proporcion)
    if not valores or not 0 <= proporcion <= 1:
        raise ErrorF('#NUM!')
    indice = (len(valores) - 1) * proporcion
    inferior, superior = math.floor(indice), math.ceil(indice)
    if inferior == superior:
        return valores[inferior]
    peso = indice - inferior
    return valores[inferior] * (1 - peso) + valores[superior] * peso


def _cuartil(rango, k):
    return _percentil(rango, math.trunc(N(k)) / 4)


def _correlacion(a, b):
    a, b = list(plano(a)), list(plano(b))
    if len(a) != len(b):
        raise ErrorF('#N/A')
    def numerico(v):
        return isinstance(v, (int, float)) and not isinstance(v, bool)

    pares = [(x, y) for x, y in zip(a, b) if numerico(x) and numerico(y)]
    if len(pares) < 2:
        raise ErrorF('#DIV/0!')
    try:
        return statistics.correlation(*zip(*pares))
    except statistics.StatisticsError:
        raise ErrorF('#DIV/0!') from None


def _hallar(a, b, i=1, may=False):
    a, b, i = T(a), T(b), I(i)
    if may: p = b.find(a, i - 1)
    else:
        m = re.compile(re.sub(r'\\([*?])', lambda k: '.*?' if k[1] == '*' else '.', re.escape(a)), re.I).search(b, i - 1)
        p = m.start() if m else -1
    if p < 0: raise ErrorF('#VALUE!')
    return p + 1


def _sustituir(t, a, b, n=None):
    t, a, b = T(t), T(a), T(b)
    if not a: return t
    if n is None: return t.replace(a, b)
    p = t.split(a); n = I(n)
    return t if n >= len(p) else a.join(p[:n]) + b + a.join(p[n:])


def _pago(i, n, va, vf=0, t=0):
    i, n, va, vf, t = map(N, (i, n, va, vf or 0, t or 0))
    if i == 0: return -(va + vf) / n
    q = (1 + i) ** n; return -(va * q + vf) * i / ((q - 1) * (1 + i * t))


def _vf(i, n, p, va=0, t=0):
    i, n, p, va, t = map(N, (i, n, p, va or 0, t or 0))
    if i == 0: return -(va + p * n)
    q = (1 + i) ** n; return -(va * q + p * (1 + i * t) * (q - 1) / i)


def _va(i, n, p, vf=0, t=0):
    i, n, p, vf, t = map(N, (i, n, p, vf or 0, t or 0))
    if i == 0: return -(vf + p * n)
    q = (1 + i) ** n; return -(vf + p * (1 + i * t) * (q - 1) / i) / q


def _rango_j(v, r, o=0):
    v, l = N(v), nums(r)
    if v not in l: raise ErrorF('#N/A')
    return 1 + sum(x < v if N(o or 0) else x > v for x in l)


def _sumaproducto(*a):
    ms = [list(plano(x)) for x in a]
    if any(len(m) != len(ms[0]) for m in ms): raise ErrorF('#VALUE!')
    n = lambda x: x if isinstance(x, (int, float)) and (not isinstance(x, bool)) else 0
    return sum(math.prod(n(x) for x in t) for t in zip(*ms))


def _logicos(*a):
    l = [logico(x) for v in a for x in plano(v) if x is not None and not (isinstance(v, (Rango, list)) and isinstance(x, str))]
    if not l: raise ErrorF('#VALUE!')
    return l


def _num_pos(v, f):
    v = N(v)
    if v <= 0: raise ErrorF('#NUM!')
    return f(v)


def _raiz(v):
    v = N(v)
    if v < 0: raise ErrorF('#NUM!')
    return math.sqrt(v)


def _valor(v):
    return numero(U(v)) if U(v) != '' else numero('x')


def _repetir(t, n):
    t, n = T(t), I(n)
    if n < 0 or len(t) * n > 32767: raise ErrorF('#VALUE!')
    return t * n


def _reemplazar(t, posicion, cantidad, nuevo):
    t, posicion, cantidad = T(t), math.trunc(N(posicion)), math.trunc(N(cantidad))
    if posicion < 1 or cantidad < 0:
        raise ErrorF('#VALUE!')
    i = posicion - 1
    return t[:i] + T(nuevo) + t[i + cantidad:]


def _unicar(v):
    n = math.trunc(N(v))
    if not 1 <= n <= 0x10ffff or 0xd800 <= n <= 0xdfff:
        raise ErrorF('#VALUE!')
    return chr(n)


def _texto_delimitado(despues, t, delim, instancia=1, modo=0, extremo=0, sin_coincidencia=None):
    t, delim = T(t), T(delim)
    instancia = 1 if instancia is None else math.trunc(N(instancia))
    modo, extremo = N(modo), N(extremo)
    if instancia == 0 or modo not in (0, 1) or extremo not in (0, 1):
        raise ErrorF('#VALUE!')
    if not t or not delim:
        return t if despues == (instancia > 0) else ''
    if abs(instancia) > len(t):
        raise ErrorF('#VALUE!')
    inverso = instancia < 0
    buscar, separador = (t[::-1], delim[::-1]) if inverso else (t, delim)
    n = 0
    for n, m in enumerate(re.finditer(re.escape(separador), buscar, re.I if modo else 0), 1):
        if n == abs(instancia):
            inicio, fin = (len(t) - m.end(), len(t) - m.start()) if inverso else m.span()
            return t[fin:] if despues else t[:inicio]
    if extremo and n + 1 == abs(instancia):
        return t if despues == inverso else ''
    if sin_coincidencia is None:
        raise ErrorF('#N/A')
    return U(sin_coincidencia)


def _redond_mult(v, multiplo):
    v, multiplo = N(v), N(multiplo)
    if not v or not multiplo:
        return 0
    if (v < 0) != (multiplo < 0):
        raise ErrorF('#NUM!')
    return float('%.15g' % (redondear(v / multiplo) * multiplo))


def _fact(v):
    entero = math.trunc(N(v))
    if not 0 <= entero <= 170:
        raise ErrorF('#NUM!')
    return math.factorial(entero)


def _multiplo_comun(funcion, primero, *resto):
    valores = [math.trunc(v) for v in nums(primero, *resto)]
    if any(v < 0 or v >= 2 ** 53 for v in valores):
        raise ErrorF('#NUM!')
    resultado = funcion(*valores) if valores else 0
    if resultado >= 2 ** 53:
        raise ErrorF('#NUM!')
    return resultado


FUNC = {
    'SUM': lambda *a: (lambda l: math.fsum(l) if any(isinstance(x, float) for x in l) else sum(l))(nums(*a)),
    'AVERAGE': lambda *a: (lambda l: math.fsum(_uno_de(l)) / len(l))(nums(*a)),
    'MIN': lambda *a: min(nums(*a), default=0), 'MAX': lambda *a: max(nums(*a), default=0),
    'COUNT': lambda *a: len(nums(*a)), 'COUNTA': lambda *a: sum(x is not None for x in plano(*a)),
    'COUNTBLANK': lambda r: sum(x in (None, '') for x in plano(r)),
    'PRODUCT': lambda *a: math.prod(nums(*a)), 'MEDIAN': _desv(statistics.median, 1), 'MODE': _moda,
    'STDEV': _desv(statistics.stdev, 2), 'STDEVP': _desv(statistics.pstdev, 1),
    'VAR': _desv(statistics.variance, 2), 'VARP': _desv(statistics.pvariance, 1),
    'LARGE': lambda r, k: _kesimo(r, k, True), 'SMALL': lambda r, k: _kesimo(r, k, False), 'RANK': _rango_j,
    'AND': lambda *a: all(_logicos(*a)), 'OR': lambda *a: any(_logicos(*a)), 'XOR': lambda *a: sum(_logicos(*a)) % 2 == 1,
    'NOT': lambda v: not logico(U(v)), 'TRUE': lambda: True, 'FALSE': lambda: False,
    'ROUND': redondear, 'ROUNDUP': lambda v, d=0: redondear(v, d, 1), 'ROUNDDOWN': lambda v, d=0: redondear(v, d, -1),
    'TRUNC': lambda v, d=0: redondear(v, d, -1), 'INT': I, 'ABS': lambda v: abs(N(v)), 'SIGN': lambda v: (N(v) > 0) - (N(v) < 0),
    'SQRT': _raiz, 'POWER': lambda a, b: N(a) ** N(b),
    'MOD': lambda a, b: N(a) - N(b) * math.floor(N(a) / N(b)), 'EXP': lambda v: math.exp(N(v)), 'PI': lambda: math.pi,
    'LN': lambda v: _num_pos(v, math.log), 'LOG10': lambda v: _num_pos(v, math.log10),
    'LOG': lambda v, b=10: _num_pos(v, lambda x: math.log10(x) if N(b) == 10 else math.log(x, N(b))),
    'SIN': lambda v: math.sin(N(v)), 'COS': lambda v: math.cos(N(v)), 'TAN': lambda v: math.tan(N(v)),
    'RADIANS': lambda v: math.radians(N(v)), 'DEGREES': lambda v: math.degrees(N(v)),
    'SUMIF': _sumif, 'AVERAGEIF': lambda r, c, s=None: _sumif(r, c, s, True),
    'COUNTIF': lambda r, c: len(_si_conjunto(None, (r, c))), 'COUNTIFS': lambda *a: len(_si_conjunto(None, a)),
    'SUMIFS': lambda s, *a: sum(_si_conjunto(s, a)),
    'AVERAGEIFS': lambda s, *a: (lambda l: sum(_uno_de(l)) / len(l))(_si_conjunto(s, a)), 'SUMPRODUCT': _sumaproducto,
    'VLOOKUP': _buscarv, 'HLOOKUP': lambda x, r, n, a=True: _buscarv(x, r, n, a, True), 'XLOOKUP': _buscarx,
    'INDEX': _indice, 'MATCH': _coincidir, 'ROWS': lambda r: len(matriz(r)), 'COLUMNS': lambda r: len(matriz(r)[0]),
    'CONCATENATE': lambda *a: ''.join(map(T, a)), 'CONCAT': lambda *a: ''.join(map(texto, plano(*a))),
    'TEXTJOIN': lambda s, v, *a: T(s).join(texto(x) for x in plano(*a) if not (logico(U(v)) and x in (None, ''))),
    'LEFT': lambda t, n=1: T(t)[:max(I(n), 0)], 'RIGHT': lambda t, n=1: T(t)[-I(n):] if I(n) > 0 else '',
    'MID': lambda t, i, n: T(t)[I(i) - 1:I(i) - 1 + I(n)], 'LEN': lambda t: len(T(t)), 'UPPER': lambda t: T(t).upper(),
    'LOWER': lambda t: T(t).lower(), 'PROPER': lambda t: re.sub(r'[^\W\d_]+', lambda m: m[0].capitalize(), T(t)),
    'TRIM': lambda t: ' '.join(T(t).split(' ')) if '  ' not in T(t) else re.sub(' +', ' ', T(t)).strip(' '),
    'SUBSTITUTE': _sustituir, 'FIND': lambda a, b, i=1: _hallar(a, b, i, True), 'SEARCH': _hallar, 'REPT': _repetir,
    'TEXT': lambda v, f: formatear(U(v), T(f).replace('aaaa', 'yyyy').replace('AAAA', 'yyyy')), 'VALUE': _valor,
    'EXACT': lambda a, b: T(a) == T(b),
    'TODAY': lambda: to_excel(dt.date.today()), 'NOW': lambda: to_excel(dt.datetime.now()), 'DATE': _fecha_de,
    'YEAR': lambda v: _f(v).year, 'MONTH': lambda v: _f(v).month, 'DAY': lambda v: _f(v).day, 'HOUR': lambda v: _f(v).hour,
    'MINUTE': lambda v: _f(v).minute, 'SECOND': lambda v: _f(v).second, 'EDATE': _mes, 'EOMONTH': lambda v, n: _mes(v, n, True),
    'WEEKDAY': lambda v, t=1: {1: _f(v).isoweekday() % 7 + 1, 2: _f(v).isoweekday(), 3: _f(v).weekday()}[I(t)],
    'DAYS': lambda a, b: I(a) - I(b), 'DATEDIF': _sifecha,
    'ISBLANK': lambda v: U(v) is None, 'ISNUMBER': lambda v: isinstance(U(v), (int, float)) and not isinstance(U(v), bool),
    'ISTEXT': lambda v: isinstance(U(v), str), 'PMT': _pago, 'FV': _vf, 'PV': _va,
    'NPV': lambda i, *a: sum(v / (1 + N(i)) ** (k + 1) for k, v in enumerate(nums(*a))),
    'SUMSQ': lambda *a: sum(v * v for v in nums(*a)), 'QUOTIENT': lambda a, b: math.trunc(N(a) / N(b)),
    'MROUND': _redond_mult, 'FACT': _fact,
    'GCD': lambda primero, *a: _multiplo_comun(math.gcd, primero, *a),
    'LCM': lambda primero, *a: _multiplo_comun(math.lcm, primero, *a),
    'MINIFS': lambda rango, *a: _extremo_si(min, rango, *a), 'MAXIFS': lambda rango, *a: _extremo_si(max, rango, *a),
    'PERCENTILE': _percentil, 'PERCENTILE.INC': _percentil, 'QUARTILE': _cuartil, 'QUARTILE.INC': _cuartil, 'CORREL': _correlacion,
    'STDEV.S': _desv(statistics.stdev, 2), 'STDEV.P': _desv(statistics.pstdev, 1),
    'VAR.S': _desv(statistics.variance, 2), 'VAR.P': _desv(statistics.pvariance, 1),
    'CLEAN': lambda v: re.sub('[\x00-\x1f]', '', T(v)), 'REPLACE': _reemplazar,
    'UNICODE': lambda v: ord(T(v)[0]), 'UNICHAR': _unicar,
    'TEXTBEFORE': lambda *a: _texto_delimitado(False, *a), 'TEXTAFTER': lambda *a: _texto_delimitado(True, *a),
    'TIME': _hora, 'ISOWEEKNUM': lambda v: _f(v).isocalendar().week, 'NETWORKDAYS': _dias_lab, 'WORKDAY': _dia_lab,
    'ISLOGICAL': lambda v: isinstance(U(v), bool),
}


def _si(m, q, a):
    if logico(m.uno(m.ev(a[0], q))): return m.ev(a[1], q) if len(a) > 1 else True
    return m.ev(a[2], q) if len(a) > 2 else False


def _sierror(solo_nd):
    def f(m, q, a):
        try: return m.uno(m.ev(a[0], q))
        except ZeroDivisionError:
            if solo_nd: raise
        except (ValueError, TypeError, OverflowError):
            if solo_nd: raise
        except ErrorF as e:
            if solo_nd and str(e) != '#N/A': raise
        return m.ev(a[1], q)
    return f


def _eserror(m, q, a, clase='todos'):
    if len(a) != 1:
        raise ErrorF('#VALUE!')
    try:
        m.uno(m.ev(a[0], q))
    except ErrorF as e:
        return clase == 'todos' or (str(e) == '#N/A') == (clase == 'nd')
    except (ZeroDivisionError, ValueError, TypeError, OverflowError, IndexError, AttributeError):
        return clase != 'nd'
    return False


def _nd(m, q, a):
    if a:
        raise ErrorF('#VALUE!')
    raise ErrorF('#N/A')


def _ifs(m, q, a):
    for c, v in zip(a[::2], a[1::2]):
        if logico(m.uno(m.ev(c, q))): return m.ev(v, q)
    raise ErrorF('#N/A')


def _elegir(m, q, a):
    i = I(m.ev(a[0], q))
    if not 1 <= i < len(a): raise ErrorF('#VALUE!')
    return m.ev(a[i], q)


def _pos(j):
    def f(m, q, a): return m.ev(a[0], q).lim[j] if a else q[j + 1]
    return f


PEREZOSAS = {'IF': _si, 'IFERROR': _sierror(False), 'IFNA': _sierror(True), 'ISERROR': _eserror, 'IFS': _ifs,
             'CHOOSE': _elegir, 'ROW': _pos(0), 'COLUMN': _pos(1), 'NA': _nd,
             'ISERR': lambda m, q, a: _eserror(m, q, a, 'otros'), 'ISNA': lambda m, q, a: _eserror(m, q, a, 'nd')}
