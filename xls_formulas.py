"""Fórmulas de .xls: pasa sus fichas (notación polaca inversa) al texto que guarda Excel. Sin GTK."""
import re, struct
from openpyxl.utils import get_column_letter as letra
import formulas as F
import openformula as O


class NoSeDecodifica(Exception):
    """La fórmula usa otro libro, un complemento o algo dañado: se conserva su resultado."""


# Número de función -> nombre y cuántos datos lleva (* = varía y la ficha lo dice)
FUNCIONES = {}
for _t in '''0 COUNT* IF* ISNA1 ISERROR1 SUM* AVERAGE* MIN* MAX* ROW* COLUMN* NA0 NPV* STDEV* DOLLAR* FIXED* SIN1 COS1 TAN1 ATAN1 PI0 SQRT1 EXP1
LN1 LOG10=1 ABS1 INT1 SIGN1 ROUND2 LOOKUP* INDEX* REPT2 MID3 LEN1 VALUE1 TRUE0 FALSE0 AND* OR* NOT1 MOD2 DCOUNT3 DSUM3 DAVERAGE3 DMIN3 DMAX3
DSTDEV3 VAR* DVAR3 TEXT2 LINEST* TREND* LOGEST* GROWTH*|56 PV* FV* NPER* PMT* RATE* MIRR3 IRR* RAND0 MATCH* DATE3 TIME3 DAY1 MONTH1 YEAR1 WEEKDAY*
HOUR1 MINUTE1 SECOND1 NOW0 AREAS1 ROWS1 COLUMNS1 OFFSET*|82 SEARCH* TRANSPOSE1|86 TYPE1|97 ATAN2=2 ASIN1 ACOS1 CHOOSE* HLOOKUP* VLOOKUP*|105 ISREF1
|109 LOG*|111 CHAR1 LOWER1 UPPER1 PROPER1 LEFT* RIGHT* EXACT2 TRIM1 REPLACE4 SUBSTITUTE* CODE1|124 FIND* CELL* ISERR1 ISTEXT1 ISNUMBER1 ISBLANK1
T1 N1|140 DATEVALUE1 TIMEVALUE1 SLN3 SYD4 DDB*|148 INDIRECT*|162 CLEAN1 MDETERM1 MINVERSE1 MMULT2|167 IPMT* PPMT* COUNTA*|183 PRODUCT* FACT1
|189 DPRODUCT3 ISNONTEXT1|193 STDEVP* VARP* DSTDEVP3 DVARP3 TRUNC* ISLOGICAL1 DCOUNTA3|204 USDOLLAR* FINDB* SEARCHB* REPLACEB4 LEFTB* RIGHTB* MIDB3
LENB1 ROUNDUP2 ROUNDDOWN2 ASC1 DBCS1 RANK*|219 ADDRESS* DAYS360* TODAY0 VDB*|227 MEDIAN* SUMPRODUCT* SINH1 COSH1 TANH1 ASINH1 ACOSH1 ATANH1 DGET3
|244 INFO1|247 DB*|252 FREQUENCY2|261 ERROR.TYPE1|269 AVEDEV* BETADIST* GAMMALN1 BETAINV* BINOMDIST4 CHIDIST2 CHIINV2 COMBIN2 CONFIDENCE3
CRITBINOM3 EVEN1 EXPONDIST3 FDIST3 FINV3 FISHER1 FISHERINV1 FLOOR2 GAMMADIST4 GAMMAINV3 CEILING2 HYPGEOMDIST4 LOGNORMDIST3 LOGINV3
NEGBINOMDIST3 NORMDIST4 NORMSDIST1 NORMINV3 NORMSINV1 STANDARDIZE3 ODD1 PERMUT2 POISSON3 TDIST3 WEIBULL4 SUMXMY2=2 SUMX2MY2=2 SUMX2PY2=2
CHITEST2 CORREL2 COVAR2 FORECAST3 FTEST2 INTERCEPT2 PEARSON2 RSQ2 STEYX2 SLOPE2 TTEST4 PROB* DEVSQ* GEOMEAN* HARMEAN* SUMSQ* KURT* SKEW* ZTEST*
LARGE2 SMALL2 QUARTILE2 PERCENTILE2 PERCENTRANK* MODE* TRIMMEAN2 TINV2|336 CONCATENATE* POWER2|342 RADIANS1 DEGREES1 SUBTOTAL* SUMIF* COUNTIF2
COUNTBLANK1|350 ISPMT4 DATEDIF3 DATESTRING1 NUMBERSTRING2 ROMAN*|358 GETPIVOTDATA* HYPERLINK* PHONETIC1 AVERAGEA* MAXA* MINA* STDEVPA* VARPA*
STDEVA* VARA* BAHTTEXT1|480 IFERROR2 COUNTIFS* SUMIFS* AVERAGEIF* AVERAGEIFS*'''.split('|'):
    _n, *_l = _t.split()
    for _i, _x in enumerate(_l, int(_n)):
        FUNCIONES[_i] = (_x[:-1].rstrip('='), None if _x[-1] == '*' else int(_x[-1]))

ERRORES = {0: '#NULL!', 7: '#DIV/0!', 15: '#VALUE!', 23: '#REF!', 29: '#NAME?', 36: '#NUM!', 42: '#N/A'}
_OPERADORES = {3: '+', 4: '-', 5: '*', 6: '/', 7: '^', 8: '&', 9: '<', 10: '<=', 11: '=', 12: '>=', 13: '>', 14: '<>', 15: ' ', 16: ',', 17: ':'}
# Lo que ocupa cada ficha de las que solo se saltan o dan #REF!: (BIFF8, BIFF5)
_LARGOS = {0x2A: (4, 3), 0x2B: (8, 6), 0x3C: (6, 17), 0x3D: (10, 20), 0x26: (6, 6), 0x27: (6, 6), 0x28: (6, 6), 0x29: (2, 2), 0x2E: (2, 2), 0x2F: (2, 2)}


def cadena(b, i, n, biff8):
    """`n` letras desde `i` -> (texto, posición siguiente)."""
    if not biff8: return b[i:i + n], i + n
    if i >= len(b): raise NoSeDecodifica('corta')
    ancha = b[i] & 1
    fin = i + 1 + n * (2 if ancha else 1)
    if fin > len(b): raise NoSeDecodifica('corta')
    return b[i + 1:fin].decode('utf-16-le' if ancha else 'latin-1', 'replace'), fin


class Decodificador:
    """`libro` da: biff8, codec, hojas (títulos), externas(i) -> prefijo de hoja, nombres (lista) y nombre_externo(ixti, i)."""

    def __init__(s, libro): s.l = libro

    def texto(s, b, extra=b'', fila=0, col=0):
        """Fichas -> fórmula sin el =. `extra` son los datos que van después (matrices); fila y col, desde 0, son la celda."""
        try: return s._texto(b, extra, fila, col)
        except (struct.error, IndexError, KeyError, ValueError, UnicodeError) as e: raise NoSeDecodifica(str(e)) from e

    def _celda(s, f, c, frel, crel):
        if not 0 <= f < F.MAXF or not 0 <= c < F.MAXC: return None
        return ('' if crel else '$') + letra(c + 1) + ('' if frel else '$') + str(f + 1)

    def _refs(s, b, i, n, relativa, fila, col):
        """Lee una celda (n=1) o un rango (n=2) -> (texto, posición)."""
        filas = struct.unpack_from('<%dH' % n, b, i)
        i += 2 * n
        if s.l.biff8:
            cols = struct.unpack_from('<%dH' % n, b, i)
            i += 2 * n
            datos = [(f, c & 255, bool(c & 0x8000), bool(c & 0x4000)) for f, c in zip(filas, cols)]
            tope = 65536
        else:
            datos = [(f & 0x3FFF, c, bool(f & 0x8000), bool(f & 0x4000)) for f, c in zip(filas, struct.unpack_from('<%dB' % n, b, i))]
            i += n
            tope = 16384
        if relativa: datos = [((f + fila) % tope if a else f, (c + col) % 256 if z else c, a, z) for f, c, a, z in datos]
        if n == 2:
            (f1, c1, a1, z1), (f2, c2, a2, z2) = datos
            if f1 == 0 and f2 == tope - 1: return '%s%s:%s%s' % ('' if z1 else '$', letra(c1 + 1), '' if z2 else '$', letra(c2 + 1)), i
            if c1 == 0 and c2 == 255: return '%s%d:%s%d' % ('' if a1 else '$', f1 + 1, '' if a2 else '$', f2 + 1), i
            if datos[0] == datos[1]: datos = datos[:1]
        return ':'.join(s._celda(*d) for d in datos), i

    def _matriz(s, extra, i):
        """Constante de matriz {1,2;3,4}."""
        cols, filas = struct.unpack_from('<BH', extra, i)
        i += 3
        if s.l.biff8: cols, filas = cols + 1, filas + 1
        else: cols = cols or 256
        if cols * filas > 20000: raise NoSeDecodifica('matriz enorme')
        r = []
        for _ in range(filas):
            fila = []
            for _ in range(cols):
                t = extra[i]
                if t == 2:
                    if s.l.biff8: v, i = cadena(extra, i + 3, struct.unpack_from('<H', extra, i + 1)[0], True)
                    else:
                        v = extra[i + 2:i + 2 + extra[i + 1]].decode(s.l.codec, 'replace')
                        i += 2 + extra[i + 1]
                    fila.append('"' + v.replace('"', '""') + '"')
                    continue
                if t == 1: fila.append(repr(struct.unpack_from('<d', extra, i + 1)[0]).removesuffix('.0'))
                elif t == 4: fila.append('TRUE' if extra[i + 1] else 'FALSE')
                elif t == 16: fila.append(ERRORES[extra[i + 1]])
                elif t == 0: fila.append('""')
                else: raise NoSeDecodifica('matriz')
                i += 9
            r.append(','.join(fila))
        return '{' + ';'.join(r) + '}', i

    def _texto(s, b, extra, fila, col):
        l, pila, i, j, biff8 = s.l, [], 0, 0, s.l.biff8
        ancho = 0 if biff8 else 1

        def sacar(n):
            if n > len(pila): raise NoSeDecodifica('faltan datos')
            r = pila[len(pila) - n:]
            del pila[len(pila) - n:]
            return r
        total = 0
        while i < len(b):
            t = b[i]
            i += 1
            if t >= 0x20: t = t & 0x1F | 0x20
            if t in _OPERADORES:
                x, y = sacar(2)
                r = x + _OPERADORES[t] + y
            elif t == 0x12 or t == 0x13: r = '+-'[t - 0x12] + sacar(1)[0]
            elif t == 0x14: r = sacar(1)[0] + '%'
            elif t == 0x15: r = '(' + sacar(1)[0] + ')'
            elif t == 0x16: r = ''
            elif t == 0x17:
                r, i = cadena(b, i + 1, b[i], biff8)
                if not biff8: r = r.decode(l.codec, 'replace')
                r = '"' + r.replace('"', '""') + '"'
            elif t == 0x19:
                clase, w = struct.unpack_from('<BH', b, i)
                i += 3
                if clase & 4: i += 2 * (w + 1)
                if not clase & 0x10: continue
                r = 'SUM(' + sacar(1)[0] + ')'
            elif t == 0x1C: r, i = ERRORES[b[i]], i + 1
            elif t == 0x1D: r, i = 'TRUE' if b[i] else 'FALSE', i + 1
            elif t == 0x1E: r, i = str(struct.unpack_from('<H', b, i)[0]), i + 2
            elif t == 0x1F: r, i = repr(struct.unpack_from('<d', b, i)[0]).removesuffix('.0').replace('e', 'E'), i + 8
            elif t == 0x20:
                r, j = s._matriz(extra, j)
                i += 7
            elif t in (0x21, 0x22):
                if t == 0x21: n, i = struct.unpack_from('<H', b, i)[0], i + 2
                else:
                    cuantos, n = struct.unpack_from('<BH', b, i)
                    cuantos, n, i = cuantos & 127, n & 0x7FFF, i + 3
                if t == 0x22 and n == 255:
                    nombre, *datos = sacar(cuantos)
                    nombre = re.sub(r'^_xlfn\.(_xlws\.)?', '', nombre, flags=re.I)
                    if not re.fullmatch(r'[^\W\d][\w.]*', nombre): raise NoSeDecodifica(nombre)
                    r = O.con_prefijo(nombre.upper()) + '(' + ','.join(datos) + ')'
                else:
                    if n not in FUNCIONES: raise NoSeDecodifica('función %d' % n)
                    nombre, fijos = FUNCIONES[n]
                    if t == 0x21:
                        if fijos is None: raise NoSeDecodifica(nombre)
                        cuantos = fijos
                    r = nombre + '(' + ','.join(sacar(cuantos)) + ')'
            elif t == 0x23:
                n = struct.unpack_from('<H', b, i)[0]
                i += 4 if biff8 else 14
                r = l.nombres[n - 1] if n else None
                if not r: raise NoSeDecodifica('nombre')
            elif t == 0x24 or t == 0x2C: r, i = s._refs(b, i, 1, t == 0x2C, fila, col)
            elif t == 0x25 or t == 0x2D: r, i = s._refs(b, i, 2, t == 0x2D, fila, col)
            elif t == 0x39:
                if biff8: r = l.nombre_externo(*struct.unpack_from('<HH', b, i))
                else: r = l.nombre_externo(struct.unpack_from('<h', b, i)[0], struct.unpack_from('<H', b, i + 10)[0])
                i += 6 if biff8 else 24
            elif t == 0x3A or t == 0x3B:
                if biff8: pre, i = l.externas(struct.unpack_from('<H', b, i)[0]), i + 2
                else: pre, i = l.externas(*struct.unpack_from('<h8xHH', b, i)), i + 14
                r, i = s._refs(b, i, t - 0x39, False, fila, col)
                r = pre + r if pre != '#REF!' else pre
            elif t in _LARGOS:
                i += _LARGOS[t][ancho]
                if t == 0x26:                      # las zonas que recordaba van en los datos extra
                    j += 2 + struct.unpack_from('<H', extra, j)[0] * (8 if biff8 else 6)
                if t in (0x26, 0x27, 0x28, 0x29, 0x2E, 0x2F): continue
                r = '#REF!'
            else: raise NoSeDecodifica('ficha %02x' % t)
            total += len(r)
            if len(r) > 16000 or total > 4_000_000: raise NoSeDecodifica('larga')
            pila.append(r)
        if len(pila) != 1 or not pila[0]: raise NoSeDecodifica('incompleta')
        return pila[0]
