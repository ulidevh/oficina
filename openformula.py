"""Fórmulas de .ods (OpenFormula) <-> fórmulas como las guarda Excel, que son las que usa la app. Sin GTK."""
import re
from openpyxl.utils import column_index_from_string as num_col, range_boundaries
import formulas as F


class NoTraducible(Exception):
    """La fórmula usa algo que no existe en el otro formato: se conserva su resultado."""


# Funciones que Excel guarda con _xlfn. y que en .ods van con el prefijo COM.MICROSOFT.
_DE_MICROSOFT = set('''AGGREGATE BETA.DIST BETA.INV BINOM.DIST BINOM.INV CEILING.MATH CEILING.PRECISE CHISQ.DIST CHISQ.DIST.RT
CHISQ.INV CHISQ.INV.RT CHISQ.TEST CHOOSECOLS CHOOSEROWS CONCAT CONFIDENCE.NORM CONFIDENCE.T COVARIANCE.P COVARIANCE.S DROP
ENCODEURL ERF.PRECISE ERFC.PRECISE EXPAND EXPON.DIST F.DIST.RT F.INV.RT F.TEST FILTER FILTERXML FLOOR.MATH FLOOR.PRECISE
FORECAST.ETS FORECAST.LINEAR GAMMA.DIST GAMMA.INV GAMMALN.PRECISE HSTACK HYPGEOM.DIST IFS LET LOGNORM.DIST LOGNORM.INV MAXIFS
MINIFS MODE.MULT MODE.SNGL NEGBINOM.DIST NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV PERCENTILE.EXC PERCENTILE.INC POISSON.DIST
QUARTILE.EXC QUARTILE.INC RANDARRAY RANK.AVG RANK.EQ SEQUENCE SORT SORTBY STDEV.P STDEV.S SWITCH T.DIST T.DIST.2T T.DIST.RT
T.INV T.INV.2T T.TEST TAKE TEXTAFTER TEXTBEFORE TEXTJOIN TEXTSPLIT TOCOL TOROW UNIQUE VAR.P VAR.S VSTACK WEBSERVICE
WEIBULL.DIST WRAPCOLS WRAPROWS XLOOKUP XMATCH Z.TEST'''.split())
# También son posteriores a Excel 2007, pero OpenFormula ya las tiene con su nombre
_NUEVAS = _DE_MICROSOFT | set('''ACOT ACOTH ARABIC BASE BINOM.DIST.RANGE BITAND BITLSHIFT BITOR BITRSHIFT BITXOR COMBINA COT COTH CSC CSCH
DAYS DECIMAL F.DIST F.INV FORMULATEXT GAMMA GAUSS IFNA IMCOSH IMCOT IMCSC IMCSCH IMSEC IMSECH IMSINH IMTAN ISFORMULA ISO.CEILING
ISOWEEKNUM LAMBDA MUNIT NUMBERVALUE PDURATION PERMUTATIONA PHI RRI SEC SECH SHEET SHEETS SKEW.P UNICHAR UNICODE XOR'''.split())
_A_ODF = {**{n: 'COM.MICROSOFT.' + n for n in _DE_MICROSOFT | {'CEILING', 'FLOOR'}},
          **{n: 'LEGACY.' + n for n in 'CHIDIST CHIINV CHITEST FDIST FINV NORMSDIST NORMSINV TDIST'.split()},
          'F.DIST': 'FDIST', 'F.INV': 'FINV', 'SKEW.P': 'SKEWP', 'FORMULATEXT': 'FORMULA'}
_DE_ODF = {v: k for k, v in _A_ODF.items()}
_DE_ODF.update({'CEILING': 'CEILING', 'FLOOR': 'FLOOR', 'ERRORTYPE': 'ERROR.TYPE', 'COM.MICROSOFT.DAYS': 'DAYS', 'COM.MICROSOFT.IFNA': 'IFNA'})
_HOJAS_DE_CALCULO = {'FILTER', 'SORT'}                  # estas dos Excel las guarda con _xlfn._xlws.


def con_prefijo(n):
    """Nombre de función en inglés -> como la guarda Excel."""
    return '_xlfn._xlws.' + n if n in _HOJAS_DE_CALCULO else '_xlfn.' + n if n in _NUEVAS or n in F.MODERNAS else n


def citar(hoja):
    """Nombre de hoja como va en una fórmula de Excel."""
    if re.fullmatch(r'[^\W\d]\w*', hoja) and not re.fullmatch(r'[A-Za-z]{1,3}\d+|[Rr]\d*([Cc]\d*)?|[Cc]\d*', hoja): return hoja
    return "'" + hoja.replace("'", "''") + "'"


_CADENA = r'"(?:[^"]|"")*"'
_ERROR = r'\#(?:DIV/0!|N/A|NAME\?|NULL!|NUM!|REF!|VALUE!)'
_NUMERO = r'(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?'

# ----- .ods -> Excel -----
_ODF = re.compile(r"""(?P<cad>%s)|(?P<ref>\[(?:'(?:[^']|'')*'|[^\]'])*\])|(?P<err>%s)|(?P<num>%s)
|(?P<fn>[^\W\d][\w.]*(?=\s*\())|(?P<nom>(?:\$\$)?[^\W\d][\w.]*)|(?P<esp>\s+)|(?P<op><>|>=|<=|[-+*/^&=<>%%();{}|~!:])""" % (_CADENA, _ERROR, _NUMERO), re.X)
_PARTE = r"(?:\$?('(?:[^']|'')+'|[^'.:#$\[\]][^'.:#\[\]]*)?\.)?(\$?[A-Za-z]{1,3}\$?\d{1,8}|\$?[A-Za-z]{1,3}|\$?\d{1,8})"
_REF_ODF = re.compile(_PARTE + '(?::' + _PARTE + ')?')


def _en_hoja(c):
    """Comprueba que la celda quepa en una hoja y la da en mayúsculas."""
    m = re.fullmatch(r'\$?([A-Za-z]*)\$?(\d*)', c)
    if m[1] and num_col(m[1].upper()) > F.MAXC or m[2] and not 1 <= int(m[2]) <= F.MAXF: raise NoTraducible(c)
    return c.upper()


def ref_a_excel(t, nombres=None):
    """Referencia de .ods sin corchetes -> la de Excel. `nombres` da el título final de cada hoja que se renombró."""
    if '#REF!' in t: return '#REF!'
    m = _REF_ODF.fullmatch(t)
    if not m: raise NoTraducible(t)
    h1, a, h2, b = m.groups()

    def titulo(h):
        h = h[1:-1].replace("''", "'") if h[0] == "'" else h
        return (nombres or {}).get(h, h)
    a = _en_hoja(a)
    pre = ''
    if h1:
        h1 = titulo(h1)
        h2 = titulo(h2) if h2 else h1
        if h1 == h2: pre = citar(h1) + '!'
        elif citar(h1) == h1 and citar(h2) == h2: pre = h1 + ':' + h2 + '!'
        else: pre = "'" + h1.replace("'", "''") + ':' + h2.replace("'", "''") + "'!"
    if b is None:
        if not re.search(r'[A-Z]', a) or not re.search(r'\d', a): a += ':' + a
        return pre + a
    b = _en_hoja(b)
    if h1 != h2 and a == b: return pre + a
    p, q = (re.fullmatch(r'(\$?)([A-Z]*)(\$?)(\d*)', x).groups() for x in (a, b))
    if p[3] == '1' and q[3] == str(F.MAXF) and p[1] and q[1]: a, b = p[0] + p[1], q[0] + q[1]
    elif p[1] == 'A' and q[1] == 'XFD' and p[3] and q[3]: a, b = p[2] + p[3], q[2] + q[3]
    return pre + a + ':' + b


def a_excel(f, nombres=None):
    """'of:=SUM([.A1:.A3];2)' -> '=SUM(A1:A3,2)'. NoTraducible si usa algo que Excel no tiene."""
    f = f.strip()
    m = re.match(r'(?:([A-Za-z][\w-]*):)?=', f)
    if not m or m[1] not in (None, 'of', 'oooc'): raise NoTraducible(f[:20])
    r, i, n, llaves = ['='], m.end(), len(f), 0
    if n > 30000: raise NoTraducible('larga')
    while i < n:
        m = _ODF.match(f, i)
        if not m: raise NoTraducible(f[i])
        i = m.end()
        k, x = m.lastgroup, m[0]
        if k == 'ref': x = ref_a_excel(x[1:-1], nombres)
        elif k == 'fn':
            u = re.sub(r'^_XLFN\.(_XLWS\.)?', '', x.upper())
            u = _DE_ODF.get(u, u.removeprefix('COM.MICROSOFT.').removeprefix('LEGACY.'))
            if u.startswith('ORG.'): raise NoTraducible(u)
            x = con_prefijo(u)
        elif k == 'nom': x = x.removeprefix('$$')
        elif k == 'num': x = re.sub(r'([eE][+-]?)0+(?=\d)', r'\1', x)
        elif k == 'esp': x = ' '
        elif k == 'op':
            if x == '{': llaves += 1
            elif x == '}': llaves -= 1
            elif x == ';': x = ','
            elif x == '|':
                if not llaves: raise NoTraducible(x)
                x = ';'
            elif x == '~': x = ','
            elif x == '!': x = ' '
        r.append(x)
    return ''.join(r)


# ----- Excel -> .ods -----
_CELDAS = r'(?:\$?[A-Za-z]{1,3}\$?\d{1,7}(?::\$?[A-Za-z]{1,3}\$?\d{1,7})?|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?\d{1,7}:\$?\d{1,7})(?![\w(.!\[])'
_DENTRO = r"(?:[^\[\]']|'.|\[(?:[^\[\]']|'.)*\])*"
_EXCEL = re.compile(r"""(?P<cad>%s)|(?P<err>%s)|(?P<ext>'?\[\d+\]|'[^']*\[[^']*'!)
|(?P<tabla>(?P<nombre>[^\W\d][\w.]*)?\[(?P<dentro>%s)\])
|(?P<ref>(?P<pre>(?:'(?:[^']|'')+'|[\w.]+(?::[\w.]+)?)!)?(?:%s|(?<=!)\#REF!))
|(?P<num>%s)|(?P<fn>[^\W\d][\w.]*(?=\s*\())|(?P<nom>[^\W\d\\][\w.\\?]*)|(?P<esp>\s+)|(?P<op><>|>=|<=|[-+*/^&=<>%%(),;{}@:])"""
                    % (_CADENA, _ERROR, _DENTRO, _CELDAS, _NUMERO), re.X)


def _citar_odf(h): return h if re.fullmatch(r'[^\W\d]\w*', h) else "'" + h.replace("'", "''") + "'"


def ref_a_ods(pre, celdas):
    """('Hoja 1'!, A1:B2) -> $'Hoja 1'.A1:.B2, sin corchetes."""
    a, _, b = celdas.upper().partition(':')
    if b and not re.search(r'\d', celdas): a, b = a + '$1', b + '$%d' % F.MAXF
    elif b and not re.search(r'[A-Z]', a): a, b = '$A' + a, '$XFD' + b
    if not pre: return '.' + a + (':.' + b if b else '')
    h = pre[:-1]
    h = h[1:-1].replace("''", "'") if h[0] == "'" else h
    h, _, h2 = h.partition(':')
    r = '$' + _citar_odf(h) + '.' + a
    if h2: return r + ':$' + _citar_odf(h2) + '.' + (b or a)
    return r + (':.' + b if b else '')


def _de_tabla(m, tablas, fila):
    """Tabla1[Monto] -> (hoja, 'B2:B9'), porque .ods no tiene referencias con nombre de columna."""
    n = (m['nombre'] or '').lower()
    t = tablas.get(n) if n else next((x for x in tablas.values()
        if fila and x[0] == fila[0] and x[1][0] <= fila[1] <= x[1][2] and x[1][1] <= fila[2] <= x[1][3]), None)
    if not t: raise NoTraducible(m[0])
    hoja, (c1, f1, c2, f2), columnas, encabezado, total = t
    dentro = m['dentro'].strip()
    esta = dentro.startswith('@')
    dentro = dentro.lstrip('@')
    partes = re.findall(r"\[((?:[^\[\]']|'.)*)\]", dentro) if '[' in dentro else [dentro] if dentro else []
    claves = {p.strip().lower() for p in partes if p.strip().startswith('#')}
    nombradas = [re.sub(r"'(.)", r'\1', p).strip().lower() for p in partes if p.strip() and not p.strip().startswith('#')]
    if any(x not in columnas for x in nombradas) or len(nombradas) > 2 or '],' in re.sub(r'\[#[^\]]*\]\s*,', '', dentro): raise NoTraducible(m[0])
    i = [columnas.index(x) for x in nombradas]
    a, b = (c1 + min(i), c1 + max(i)) if i else (c1, c2)
    d1, d2 = f1 + encabezado, f2 - total
    if esta or '#this row' in claves:
        if not fila: raise NoTraducible(m[0])
        d1 = d2 = fila[2]
    elif claves == {'#headers'}: d1 = d2 = f1
    elif claves == {'#totals'} and total: d1 = d2 = f2
    elif claves == {'#all'}: d1, d2 = f1, f2
    elif claves == {'#headers', '#data'}: d1 = f1
    elif claves - {'#data'}: raise NoTraducible(m[0])
    x = '$%s$%d' % (F.letra(a), d1)
    if (a, d1) != (b, d2): x += ':$%s$%d' % (F.letra(b), d2)
    return citar(hoja) + '!', x


def tablas_de(w):
    """Tablas del libro para traducir sus referencias: {nombre: (hoja, límites, columnas, con encabezado, con total)}."""
    r = {}
    for h in w.worksheets:
        for t in h.tables.values():
            c1, f1, c2, f2 = zona = range_boundaries(t.ref)
            columnas = [c.name for c in t.tableColumns] or [str(h.cell(f1, c).value) for c in range(c1, c2 + 1)]          # sin guardar aún no las tiene
            r[(t.displayName or t.name).lower()] = h.title, zona, [c.lower() for c in columnas], t.headerRowCount != 0, bool(t.totalsRowCount)
    return r


def a_ods(f, tablas=None, celda=None):
    """'=SUM(A1:A3,2)' -> 'of:=SUM([.A1:.A3];2)'. `celda` es (hoja, columna, fila) de quien la usa."""
    r, i, pila = ['of:='], 1, []
    antes = None                            # si lo anterior puede terminar una referencia: un espacio ahí es una intersección
    while i < len(f):
        m = _EXCEL.match(f, i)
        if not m: raise NoTraducible(f[i])
        i = m.end()
        k, x = m.lastgroup, m[0]
        if m['ref'] is not None:
            k = 'ref'
            x = '[#REF!]' if x.endswith('#REF!') else '[' + ref_a_ods(m['pre'], x[len(m['pre'] or ''):]) + ']'
        elif m['tabla'] is not None: k, x = 'ref', '[' + ref_a_ods(*_de_tabla(m, tablas or {}, celda)) + ']'
        elif k == 'ext': raise NoTraducible(x)
        elif k == 'fn':
            u = re.sub(r'^_XLFN\.(_XLWS\.)?', '', x.upper())
            if u.startswith('_XL'): raise NoTraducible(u)
            x = _A_ODF.get(u, u)
        elif k == 'nom' and x.upper() in ('TRUE', 'FALSE'): x = x.upper() + '()'
        elif k == 'esp':
            m2 = _EXCEL.match(f, i)
            seguido = m2 and (m2['ref'] or m2['tabla'] or m2.lastgroup in ('nom', 'fn') or m2[0] == '(')
            x = '!' if antes in ('ref', 'nom', ')') and seguido else ' '
        elif k == 'op':
            if x == '@': continue          # intersección implícita: .ods ya la hace
            if x == '(': pila.append('f' if antes == 'fn' else '(')
            elif x == '{': pila.append('{')
            elif x in ')}':
                if not pila: raise NoTraducible(x)
                pila.pop()
            elif x in ',;':
                d = pila[-1] if pila else ''
                x = {'f': ';', '{': ';' if x == ',' else '|', '(': '~'}.get(d)
                if x is None: raise NoTraducible(',')
        if k != 'esp' or x == '!': antes = ')' if x == ')' else k
        r.append(x)
    return ''.join(r)
