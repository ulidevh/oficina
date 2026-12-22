"""Formato condicional y listas desplegables de las hojas: crear, cambiar, quitar y calcular qué se ve. Sin GTK.

Las listas de openpyxl no se modifican en su lugar: cada cambio arma una nueva, así deshacer solo cambia una por otra."""
import bisect, copy, datetime as dt, re
from collections import Counter
from openpyxl.formatting.formatting import ConditionalFormatting, ConditionalFormattingList
from openpyxl.formatting.rule import ColorScaleRule, Rule
from openpyxl.styles import Font, PatternFill
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.utils.datetime import to_excel
from openpyxl.worksheet.datavalidation import DataValidation, DataValidationList
import formulas as F
from estructura import NoSePuede, a_texto, copiar_validacion, rangos, zonas

TIPOS = [('mayor', 'Mayor que'), ('menor', 'Menor que'), ('entre', 'Entre dos valores'), ('igual', 'Igual a'), ('contiene', 'Contiene el texto'),
         ('duplicados', 'Valores duplicados'), ('escala', 'Escala de color')]
OPERADOR = {'mayor': 'greaterThan', 'menor': 'lessThan', 'entre': 'between', 'igual': 'equal'}
COLORES = [('Rojo', 'FFC7CE', '9C0006'), ('Amarillo', 'FFEB9C', '7F5000'),
           ('Verde', 'C6EFCE', '006100'), ('Azul', 'CFE3FB', '154D93'), ('Morado', 'E6D5EE', '613583')]
ESCALAS = [('Rojo, amarillo, verde', ('F8696B', 'FFEB84', '63BE7B')), ('Verde, amarillo, rojo', ('63BE7B', 'FFEB84', 'F8696B')),
           ('Blanco a verde', ('FFFFFF', '63BE7B')), ('Blanco a rojo', ('FFFFFF', 'F8696B')), ('Blanco a azul', ('FFFFFF', '5A8AC6'))]
SIGNO = {'greaterThan': 'Mayor que', 'lessThan': 'Menor que', 'equal': 'Igual a', 'notEqual': 'Distinto de', 'greaterThanOrEqual': 'Mayor o igual que',
         'lessThanOrEqual': 'Menor o igual que', 'between': 'Entre', 'notBetween': 'Fuera de'}
COMPARA = {'greaterThan': '>', 'lessThan': '<', 'equal': '=', 'notEqual': '<>', 'greaterThanOrEqual': '>=', 'lessThanOrEqual': '<='}
SIN_DIBUJO = {'dataBar': 'Barras de datos', 'iconSet': 'Conjunto de iconos', 'timePeriod': 'Fechas de un periodo'}


# ----- piezas -----
def quitar_zona(zs, r):
    """Los rangos sin las celdas de r."""
    s = []
    for a, b, c, d in zs:
        p, q, t, u = max(a, r[0]), max(b, r[1]), min(c, r[2]), min(d, r[3])
        if p > t or q > u:
            s.append((a, b, c, d))
            continue
        for z in ((a, b, p - 1, d), (p, b, t, q - 1), (p, u + 1, t, d), (t + 1, b, c, d)):
            if z[0] <= z[2] and z[1] <= z[3]: s.append(z)
    return s


def esquina(zs): return min(z[0] for z in zs), min(z[1] for z in zs)


def _dentro(zs, f, c): return any(a <= f <= p and b <= c <= q for a, b, p, q in zs)


def _cambiar(l, h, atributo, nuevo):
    viejo = getattr(h, atributo)
    setattr(h, atributo, nuevo)
    l.anotar(lambda: setattr(h, atributo, viejo), lambda: setattr(h, atributo, nuevo), h)


def a_formula(l, t):
    """Lo que escribe la persona (10, 5/3/2026, texto, =B2*2) como operando de una regla."""
    t = t.strip()
    if not t: raise NoSePuede('Escribe un valor para la regla')
    if t[0] == '=' and len(t) > 1:
        f = F.a_interna(t)
        _revisar_formula(l, f)
        return f[1:]
    v = F.interpretar(t)[0]
    if isinstance(v, bool): return 'TRUE' if v else 'FALSE'
    if isinstance(v, (dt.datetime, dt.date, dt.time)): v = to_excel(v)
    if isinstance(v, float) and v == int(v) and abs(v) < 1e15: v = int(v)
    return repr(v) if isinstance(v, (int, float)) else '"%s"' % v.replace('"', '""')


def _revisar_formula(l, f):
    try: l.m.arbol(f)
    except F.NoSoportada as e:
        if str(e).startswith(('sintaxis', 'símbolo')): raise NoSePuede('No se entiende la fórmula %s' % F.a_visible(f))


def a_escrito(f):
    """Operando de una regla como lo escribiría la persona."""
    if re.fullmatch(r'"(?:[^"]|"")*"', f): return f[1:-1].replace('""', '"')
    if re.fullmatch(r'-?\d+(\.\d+)?', f): return f
    return F.a_visible('=' + f)


# ----- reglas de la hoja -----
def todas(h):
    """[(rangos, regla, pivot)] por prioridad: la primera manda."""
    return sorted(((zonas(cf.sqref), r, cf.pivot) for cf in h.conditional_formatting for r in cf.rules), key=lambda q: q[1].priority)


def _armar(lista):
    s = ConditionalFormattingList()
    for i, (zs, regla, pivot) in enumerate(lista, 1):
        if regla.priority != i:
            x = copy.copy(regla)
            x.dxf, x.priority = regla.dxf, i
            regla = x
        s.add(ConditionalFormatting(rangos(zs), pivot=pivot), regla)
    return s


def crear(l, zs, tipo, valores=(), color=0):
    """Regla de openpyxl. `color` es la posición en COLORES (o en ESCALAS si es una escala)."""
    if tipo == 'escala':
        cs = ['FF' + c for c in ESCALAS[color][1]]
        if len(cs) == 2: return ColorScaleRule('min', None, cs[0], None, None, None, 'max', None, cs[1])
        return ColorScaleRule('min', None, cs[0], 'percentile', 50, cs[1], 'max', None, cs[2])
    _, fondo, letra = COLORES[color]
    dxf = DifferentialStyle(font=Font(name=None, sz=None, family=None, color='FF' + letra), fill=PatternFill(bgColor='FF' + fondo))
    if tipo == 'duplicados': return Rule('duplicateValues', dxf=dxf)
    if tipo == 'contiene':
        t = valores[0] if valores else ''
        if not t: raise NoSePuede('Escribe el texto que se busca')
        donde = a_texto(esquina(zs) * 2)
        return Rule('containsText', operator='containsText', text=t, formula=['NOT(ISERROR(SEARCH("%s",%s)))' % (t.replace('"', '""'), donde)], dxf=dxf)
    fs = [a_formula(l, v) for v in valores[:2 if tipo == 'entre' else 1]]
    if len(fs) < (2 if tipo == 'entre' else 1): raise NoSePuede('Escribe un valor para la regla')
    return Rule('cellIs', operator=OPERADOR[tipo], formula=fs, dxf=dxf)


def poner(l, h, zs, tipo, valores=(), color=0, i=None):
    """Agrega una regla (con prioridad sobre las demás) o, con i, cambia la que está en esa posición de todas()."""
    nueva = crear(l, zs, tipo, valores, color)
    lista = todas(h)
    if i is None: lista.insert(0, (zs, nueva, None))
    else:
        nueva.stopIfTrue = lista[i][1].stopIfTrue
        nueva.priority = i + 1
        lista[i] = (zs, nueva, None)
    _cambiar(l, h, 'conditional_formatting', _armar(lista))


def quitar(l, h, i):
    lista = todas(h)
    del lista[i]
    _cambiar(l, h, 'conditional_formatting', _armar(lista))


def limpiar(l, h, r):
    """Quita las reglas de las celdas de r; en las demás siguen. Devuelve si había."""
    lista, hubo = [], False
    for zs, regla, pivot in todas(h):
        z = quitar_zona(zs, r)
        if z == zs:
            lista.append((zs, regla, pivot))
            continue
        hubo = True
        if not z: continue
        x = copy.copy(regla)
        x.dxf = regla.dxf
        x.formula = _reubicar(regla.formula or [], zs, z)
        lista.append((z, x, pivot))
    if hubo: _cambiar(l, h, 'conditional_formatting', _armar(lista))
    return hubo


def _reubicar(fs, viejas, nuevas):
    """Fórmulas relativas a la esquina de `viejas`, dichas desde la esquina de `nuevas`."""
    return [None if f is None else F.Plantilla(f, *esquina(viejas)).texto(*esquina(nuevas)) for f in fs]


def describir(r):
    if r.type == 'cellIs':
        fs = [a_escrito(f) for f in r.formula]
        return '%s %s' % (SIGNO.get(r.operator, r.operator), ' y '.join(fs))
    if r.type == 'containsText': return 'Contiene «%s»' % (r.text or '')
    de_texto = {'notContainsText': 'No contiene', 'beginsWith': 'Empieza con', 'endsWith': 'Termina con'}
    if r.type in de_texto: return '%s «%s»' % (de_texto[r.type], r.text or '')
    if r.type == 'expression': return 'Fórmula ' + F.a_visible('=' + (r.formula or [''])[0])
    if r.type in SIN_DIBUJO: return SIN_DIBUJO[r.type] + ' (se conserva, no se ve aquí)'
    return {'duplicateValues': 'Valores duplicados', 'uniqueValues': 'Valores únicos', 'colorScale': 'Escala de color',
            'top10': 'Los %s %s%s' % (r.rank, 'últimos' if r.bottom else 'primeros', ' %' if r.percent else ''),
            'aboveAverage': 'Debajo del promedio' if r.aboveAverage is False else 'Encima del promedio',
            'containsBlanks': 'Celdas vacías', 'notContainsBlanks': 'Celdas con algo',
            'containsErrors': 'Celdas con error', 'notContainsErrors': 'Celdas sin error'}.get(r.type, r.type)


def desarmar(l, r):
    """(tipo, valores, color) para volver a editar la regla, o None si no es de las que se crean aquí."""
    if r.type == 'colorScale':
        cs = tuple(l.color(c) for c in r.colorScale.color)
        return next((('escala', [], i) for i, (_, x) in enumerate(ESCALAS) if x == cs), ('escala', [], 0))
    fondo = estilo(l, r.dxf).get('fondo')
    color = next((i for i, c in enumerate(COLORES) if c[1] == fondo), 0)
    if r.type == 'duplicateValues': return 'duplicados', [], color
    if r.type == 'containsText': return 'contiene', [r.text or ''], color
    tipo = next((k for k, v in OPERADOR.items() if v == r.operator), None) if r.type == 'cellIs' else None
    return (tipo, [a_escrito(f) for f in r.formula], color) if tipo else None


# ----- lo que se ve -----
def _color(l, c): return None if c is None or c.type == 'rgb' and c.rgb == '00000000' else l.color(c)


def estilo(l, d):
    """Formato diferencial (dxf) -> {'fondo', 'color', 'b', 'i', 'u', 'strike'} con lo que cambia."""
    s = {}
    if d is None: return s
    if d.fill is not None and hasattr(d.fill, 'bgColor'):
        s['fondo'] = _color(l, d.fill.bgColor) or (_color(l, d.fill.fgColor) if d.fill.patternType else None)
    if d.font is not None:
        s['color'] = _color(l, d.font.color)
        for k in ('b', 'i', 'u', 'strike'):
            v = getattr(d.font, k)
            if v and v != 'none': s[k] = True                # openpyxl no distingue «sin negrita» de «no lo dice»
    return {k: v for k, v in s.items() if v is not None}


class Vista:
    """Resultado de las reglas de una hoja. Se tira al cambiar cualquier dato; lo que depende de todo el rango se calcula una vez."""
    def __init__(s, l, h):
        s.l, s.h = l, h
        s.reglas = [(zs, r, estilo(l, r.dxf), [F.Plantilla(f, *esquina(zs)) for f in r.formula or []], {}) for zs, r, _ in todas(h) if r.type not in SIN_DIBUJO]

    def valor(s, f, c):
        """(valor numérico o de texto, es error)"""
        v, e, _ = s.l.valor(s.h, f, c)
        if isinstance(v, (dt.date, dt.time, dt.timedelta)): v = to_excel(v)
        return v, e

    def calcular(s, t, f, c):
        """Resultado de una fórmula en la celda, o None si da error o no se sabe calcular."""
        m = s.l.m
        try: v = m.uno(m.ev(m.arbol('=' + t), (s.h.title, f, c)))
        except (F.ErrorF, F.NoSoportada, ArithmeticError, ValueError, TypeError, IndexError, AttributeError): return None
        return to_excel(v) if isinstance(v, (dt.date, dt.time, dt.timedelta)) else 0 if v is None else v

    def en(s, f, c):
        """Formato que las reglas dan a la celda, o None."""
        r = None
        for zs, regla, e, ps, memo in s.reglas:
            if not _dentro(zs, f, c): continue
            if regla.type == 'colorScale':
                fondo = s._escala(zs, regla, memo, f, c)
                if fondo: r = {'fondo': fondo, **(r or {})}
                continue
            if s._cumple(zs, regla, ps, memo, f, c):
                r = {**e, **(r or {})}
                if regla.stopIfTrue: break
        return r

    def _cumple(s, zs, r, ps, memo, f, c):
        t = r.type
        v, error = s.valor(f, c)
        if t in ('containsErrors', 'notContainsErrors'): return error == (t == 'containsErrors')
        if t in ('containsBlanks', 'notContainsBlanks'): return (v is None or isinstance(v, str) and not v.strip()) == (t == 'containsBlanks')
        if t == 'expression':
            q = s.calcular(ps[0].texto(f, c), f, c) if ps else None
            return isinstance(q, (int, float)) and bool(q)
        if error: return False
        if t == 'cellIs':
            q = [s.calcular(p.texto(f, c), f, c) for p in ps]
            if not q or None in q: return False
            if r.operator in ('between', 'notBetween'):
                if len(q) < 2: return False
                a, b = sorted(q[:2]) if all(isinstance(x, (int, float)) for x in q[:2]) else q[:2]
                return (F.comparar('>=', v, a) and F.comparar('<=', v, b)) == (r.operator == 'between')
            return r.operator in COMPARA and F.comparar(COMPARA[r.operator], v, q[0])
        if t in ('containsText', 'notContainsText', 'beginsWith', 'endsWith'):
            a, b = F.texto(v).lower(), (r.text or '').lower()
            if not b: return False
            return a.startswith(b) if t == 'beginsWith' else a.endswith(b) if t == 'endsWith' else (b in a) == (t == 'containsText')
        if v is None: return False
        if t in ('duplicateValues', 'uniqueValues'):
            if 'cuenta' not in memo: memo['cuenta'] = Counter(F.texto(x).lower() for x in s._valores(zs))
            return (memo['cuenta'][F.texto(v).lower()] > 1) == (t == 'duplicateValues')
        if isinstance(v, (bool, str)): return False
        n = s._numeros(zs, memo)
        if t == 'top10' and n:
            k = max(int(len(n) * r.rank / 100), 1) if r.percent else r.rank
            return v <= n[min(k, len(n)) - 1] if r.bottom else v >= n[-min(k, len(n))]
        if t == 'aboveAverage' and n:
            if 'media' not in memo:
                media = sum(n) / len(n)
                memo['media'] = media, (sum((x - media) ** 2 for x in n) / max(len(n) - 1, 1)) ** .5
            debajo = r.aboveAverage is False
            corte = memo['media'][0] + memo['media'][1] * (r.stdDev or 0) * (-1 if debajo else 1)
            return v == corte and bool(r.equalAverage) or (v < corte if debajo else v > corte)
        return False

    def _valores(s, zs):
        m, celdas, nombre = s.l.m, s.h._cells, s.h.title
        vistas = set() if len(zs) > 1 else None
        for z in zs:
            for k in m.posiciones(nombre, z, solo_presentes=True):
                x = celdas.get(k)
                if x is None or x.value is None: continue
                if vistas is not None:
                    if k in vistas: continue
                    vistas.add(k)
                v = x.value
                if x.data_type in 'fd' or isinstance(v, list):
                    v, error = s.valor(*k)
                    if error or v is None: continue
                yield v

    def _numeros(s, zs, memo):
        if 'numeros' not in memo: memo['numeros'] = sorted(v for v in s._valores(zs) if isinstance(v, (int, float)) and not isinstance(v, bool))
        return memo['numeros']

    def _escala(s, zs, r, memo, f, c):
        v, error = s.valor(f, c)
        if error or not isinstance(v, (int, float)) or isinstance(v, bool): return None
        if 'puntos' not in memo: memo['puntos'] = s._puntos(zs, r, memo)
        ps, cs = memo['puntos']
        if not ps: return None
        i = bisect.bisect_right(ps, v)
        if i == 0: return cs[0]
        if i == len(ps): return cs[-1]
        k = (v - ps[i - 1]) / (ps[i] - ps[i - 1])
        return ''.join('%02X' % round(a + (b - a) * k) for a, b in zip(bytes.fromhex(cs[i - 1]), bytes.fromhex(cs[i])))

    def _puntos(s, zs, r, memo):
        n = s._numeros(zs, memo)
        ps, cs = [], [_color(s.l, x) or 'FFFFFF' for x in r.colorScale.color]
        for x in r.colorScale.cfvo:
            q = x.val
            if isinstance(q, str): q = s.calcular(q, *esquina(zs))
            if x.type in ('min', 'max', 'percent', 'percentile') and not n or x.type not in ('min', 'max') and not isinstance(q, (int, float)): return [], []
            if x.type == 'min': q = n[0]
            elif x.type == 'max': q = n[-1]
            elif x.type == 'percent': q = n[0] + (n[-1] - n[0]) * q / 100
            elif x.type == 'percentile':
                p = (len(n) - 1) * min(max(q, 0), 100) / 100
                i = int(p)
                q = n[i] + (n[min(i + 1, len(n) - 1)] - n[i]) * (p - i)
            ps.append(max(q, ps[-1]) if ps else q)
        return ps, cs[:len(ps)]


# ----- listas desplegables -----
def validacion_en(h, f, c):
    """Validación de datos que rige la celda, o None."""
    for d in h.data_validations.dataValidation:
        if any(r.min_row <= f <= r.max_row and r.min_col <= c <= r.max_col for r in d.sqref.ranges): return d


def lista_en(h, f, c):
    d = validacion_en(h, f, c)
    return d if d is not None and d.type == 'list' else None


def a_origen(l, h, t):
    """«Sí, No» o «A1:A5» / «=Hoja2!A1:A5» / «=Nombre» -> lo que guarda el archivo."""
    t = t.strip()
    m = re.fullmatch(r"=?\s*((?:'(?:[^']|'')+'|[\w.]+)!)?(\$?[A-Za-z]{1,3}\$?\d{1,7}(?::\$?[A-Za-z]{1,3}\$?\d{1,7})?|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3})", t)
    if m and (t[0] == '=' or ':' in t or m[1]):
        if m[1]:
            try: l.m.hoja(F.partir_ref(m[1] + m[2])[1])
            except F.ErrorF: raise NoSePuede('No hay una hoja con ese nombre')
        a, b, c, d = F.limites(m[2])
        if b != d and (a is None or a != c): raise NoSePuede('Los valores de la lista deben estar en una sola columna o fila')
        e = F._esquinas(m[2])
        for q in e:
            if q[1]: q[0] = '$'
            if q[3]: q[2] = '$'
        return (m[1] or '') + F._de_esquinas(e)
    if t[:1] == '=' and len(t) > 1:
        f = F.a_interna(t)
        _revisar_formula(l, f)
        return f[1:]
    vs = list(dict.fromkeys(x.strip() for x in re.split(r'[,;\n]', t) if x.strip()))
    if not vs: raise NoSePuede('Escribe los valores separados por comas, o un rango como A1:A5')
    s = ','.join(vs)
    if len(s) > 255: raise NoSePuede('Son demasiados valores para escribirlos (255 letras como máximo). Ponlos en celdas y usa su rango.')
    return '"%s"' % s.replace('"', '""')


def origen_visible(d):
    f = d.formula1 or ''
    return ', '.join(f[1:-1].replace('""', '"').split(',')) if f[:1] == '"' else F.a_visible('=' + f)


def _sin(h, r):
    """Validaciones de la hoja después de quitar las de r."""
    s = []
    for d in h.data_validations.dataValidation:
        zs = zonas(d.sqref)
        z = quitar_zona(zs, r)
        if z == zs: s.append(d)
        elif z:
            x = copiar_validacion(d, z)
            x.formula1, x.formula2 = _reubicar([d.formula1, d.formula2], zs, z)
            s.append(x)
    return s


def _validaciones(h, lista):
    v = h.data_validations
    return DataValidationList(v.disablePrompts, v.xWindow, v.yWindow, dataValidation=lista)


def poner_lista(l, h, r, origen, estricta=True):
    """Lista desplegable en r. Si no es estricta, un valor que no está en ella se acepta con un aviso."""
    d = DataValidation('list', a_origen(l, h, origen), showErrorMessage=True, allowBlank=True, errorStyle=None if estricta else 'warning')
    d.sqref = rangos([r])
    _cambiar(l, h, 'data_validations', _validaciones(h, _sin(h, r) + [d]))


def quitar_lista(l, h, r):
    """Quita la validación de r. Devuelve si había."""
    if not any(quitar_zona(zonas(d.sqref), r) != zonas(d.sqref) for d in h.data_validations.dataValidation): return False
    _cambiar(l, h, 'data_validations', _validaciones(h, _sin(h, r)))
    return True


def opciones(l, h, f, c):
    """[(texto, valor)] que ofrece la lista de la celda; None si no hay o no se sabe calcular."""
    d = lista_en(h, f, c)
    t = d.formula1 if d is not None else None
    if not t: return None
    if re.fullmatch(r'"(?:[^"]|"")*"', t): return [(x.strip(), x.strip()) for x in t[1:-1].replace('""', '"').split(',') if x.strip()]
    nombre = next((n for q in (h.defined_names, l.w.defined_names) for k, n in q.items() if k.lower() == t.lower()), None)
    t = nombre.attr_text if nombre is not None else F.Plantilla(t.lstrip('='), *esquina(zonas(d.sqref))).texto(f, c)
    m = l.m
    try: v = m.ev(m.arbol('=' + t), (h.title, f, c))
    except (F.ErrorF, F.NoSoportada, ArithmeticError, ValueError, TypeError, IndexError, AttributeError): return None
    if not isinstance(v, F.Rango): return [(F.texto(x), x) for x in F.plano(v) if x is not None]
    q = l.w[v.hoja]
    s = {}
    for k in m.posiciones(v.hoja, v.lim, solo_presentes=True):
        x = l.texto(q, *k)
        if x: s.setdefault(x, l.valor(q, *k)[0])
    return list(s.items())


def rechazo(l, h, f, c):
    """Si lo que hay en la celda no está en su lista: (mensaje, si debe impedirse). None si está bien o no hay lista."""
    v, error, sabe = l.valor(h, f, c)
    if v is None or v == '' or not sabe: return None
    ops = opciones(l, h, f, c)
    if ops is None: return None
    d = lista_en(h, f, c)
    igual = (lambda x: x) if (d.formula1 or '')[:1] == '"' else str.lower          # como Excel: solo un rango ignora mayúsculas
    num = lambda x: to_excel(x) if isinstance(x, (dt.date, dt.time, dt.timedelta)) else x
    t = {igual(l.texto(h, f, c)), igual(F.texto(num(v)))}
    if not error and any(igual(a) in t or num(b) == num(v) or isinstance(b, str) and num(F.interpretar(b)[0]) == num(v) for a, b in ops): return None
    texto = d.error or '«%s» no está en la lista de esta celda' % l.texto(h, f, c)
    return (d.errorTitle + ': ' if d.errorTitle else '') + texto, bool(d.showErrorMessage) and d.errorStyle in (None, 'stop')
