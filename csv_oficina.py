"""Leer y escribir CSV sin LibreOffice. Sin GTK.

Al leer nada se convierte si perdería algo: ceros a la izquierda, identificadores largos, teléfonos con + y fechas dudosas
quedan como texto, y lo que empieza con = nunca se vuelve fórmula. Al escribir van los valores calculados, completos."""
import codecs, csv, datetime as dt, io, re
import openpyxl
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE, Cell, MergedCell
from openpyxl.utils.datetime import from_excel
import formulas as F

SEPARADORES = ',;\t|'
MUESTRA = 200                      # renglones que se miran para saber el separador
TOPE = 50_000_000                  # celdas, contando vacías, que se aceptan al escribir
csv.field_size_limit(2 ** 31 - 1)

ENTERO = re.compile(r'-?(?:0|[1-9]\d{0,14})')
DECIMAL = re.compile(r'-?(?:0|[1-9]\d*)?\.\d+')
CIENTIFICO = re.compile(r'-?\d(?:\.\d+)?[eE][+-]\d{1,3}')
MILES = re.compile(r'-?[1-9]\d{0,2}(?:,\d{3})+(?:\.\d+)?')
DINERO = re.compile(r'-?\$ ?-?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?')
PORCIENTO = re.compile(r'-?\d+(?:\.\d+)? ?%')
FECHA = re.compile(r'(\d{1,2})([/-])(\d{1,2})\2(\d{4})(?: (\d{1,2}):(\d\d)(?::(\d\d))?)?')
ISO = re.compile(r'(\d{4})-(\d\d)-(\d\d)(?:[ T](\d\d):(\d\d)(?::(\d\d))?)?')
HORA = re.compile(r'(\d{1,2}):(\d\d)(?::(\d\d))?')
COMA_SEGURA = re.compile(r'-?(?:\d{1,3}(?:\.\d{3})+,\d+|\d+,(?:\d{1,2}|\d{4,})|0,\d+|\d{4,},\d+)')       # 12,5 · 1.234,56
PUNTO_SEGURO = re.compile(r'-?(?:\d{1,3}(?:,\d{3})+\.\d+|\d+\.(?:\d{1,2}|\d{4,})|0\.\d+)')


# ----- leer -----
def decodificar(b):
    """Bytes del archivo -> texto: UTF-8 (con o sin BOM), UTF-16 con BOM o la codificación de Windows."""
    for marca, c in ((codecs.BOM_UTF8, 'utf-8-sig'), (codecs.BOM_UTF16_LE, 'utf-16'), (codecs.BOM_UTF16_BE, 'utf-16')):
        if b.startswith(marca): return b.decode(c, 'replace')
    try: return b.decode('utf-8')
    except UnicodeDecodeError: pass
    try: return b.decode('cp1252')
    except UnicodeDecodeError: return b.decode('latin-1')


def _renglones(t, sep): return csv.reader(io.StringIO(t, newline=''), delimiter=sep)


def separador(t):
    """El separador que parte los primeros renglones en más columnas parejas."""
    mejor = (0, 0, 0)
    elegido = ','
    for i, sep in enumerate(SEPARADORES):
        anchos = []
        try:
            for f in _renglones(t, sep):
                if f and any(f): anchos.append(len(f))
                if len(anchos) >= MUESTRA: break
        except csv.Error: continue
        if not anchos: continue
        comun = max(set(anchos), key=lambda n: (n > 1, anchos.count(n), n))
        if comun < 2: continue
        nota = (round(anchos.count(comun) / len(anchos), 1), comun, -i)
        if nota > mejor: mejor, elegido = nota, sep
    return elegido


def _fecha(a, m, d, hh=None, mi=None, ss=None):
    try: return dt.datetime(int(a), int(m), int(d), int(hh or 0), int(mi or 0), int(ss or 0)) if int(a) >= 1900 else None
    except ValueError: return None


def _numero(t, decimales=None):
    """Texto de un número con punto decimal -> (valor, formato) o None si al convertirlo se perderían cifras."""
    if ENTERO.fullmatch(t): return None if t == '-0' else (int(t), None)
    if DECIMAL.fullmatch(t):
        if len(t.lstrip('-').split('.')[0]) > 15: return None
        return float(t), '0.' + '0' * len(t.split('.')[1]) if t[-1] == '0' else None
    if CIENTIFICO.fullmatch(t):
        v = float(t)
        return (v, None) if v == v and abs(v) != float('inf') else None
    return None


def convertir(t, coma=False, dudosas=False, separado=False):
    """Un dato del CSV -> (valor, formato o None). Lo que no es claramente número, fecha u hora queda como texto."""
    s = t.strip()
    if not s: return (t or None), None
    c = s[0]
    if c.isdigit() or c in '-.$':
        if coma:
            q = s.replace('.', '').replace(',', '.') if re.fullmatch(r'-?(?:\d{1,3}(?:\.\d{3})+|\d+)(?:,\d+)?', s) else None
            r = _numero(q) if q else None
            if r: return r[0], ('#,##0' + ('.' + '0' * len(q.split('.')[1]) if '.' in q else '') if '.' in s else r[1])
            if re.fullmatch(r'-?\d+\.\d+', s): return t, None
        r = _numero(s)
        if r: return r
        if not coma and not separado and MILES.fullmatch(s) or separado and MILES.fullmatch(s) and '.' in s:
            if len(re.sub(r'\D', '', s)) <= 15:
                dec = s.partition('.')[2]
                return (float if dec else int)(s.replace(',', '')), '#,##0' + ('.' + '0' * len(dec) if dec else '')
        if '$' in s and DINERO.fullmatch(s) and s.count('-') < 2 and not coma: return F.interpretar(s)
        if s[-1] == '%' and PORCIENTO.fullmatch(s): return F.interpretar(s)
        m = ISO.fullmatch(s)
        if m:
            v = _fecha(*m.groups())
            if v: return v, 'yyyy-mm-dd' + (' hh:mm:ss' if m[4] else '')
        m = FECHA.fullmatch(s) if not dudosas else None
        if m:
            v = _fecha(m[4], m[3], m[1], *m.groups()[4:])
            if v: return v, 'dd/mm/yyyy' + (' hh:mm:ss' if m[7] else ' hh:mm' if m[5] else '')
        m = HORA.fullmatch(s)
        if m and int(m[1]) < 24 and int(m[2]) < 60 and int(m[3] or 0) < 60:
            return dt.time(int(m[1]), int(m[2]), int(m[3] or 0)), 'hh:mm:ss' if m[3] else 'hh:mm'
        return t, None
    if s in ('TRUE', 'VERDADERO'): return True, None
    if s in ('FALSE', 'FALSO'): return False, None
    m = re.fullmatch(r'="([^"]*)"', s)                    # así protegen otros programas los ceros a la izquierda
    return (m[1] if m else t), None


def leer(ruta):
    """Libro de openpyxl con una hoja. Los avisos (texto recortado) quedan en libro.avisos."""
    with open(ruta, 'rb') as f: t = decodificar(f.read())
    t = t.replace('\0', '')
    m = re.match(r'sep=(.)\r?\n', t)
    sep = m[1] if m else separador(t[:2_000_000])
    filas = list(_renglones(t[m.end():] if m else t, sep))
    while filas and not any(filas[-1]): filas.pop()
    if len(filas) > F.MAXF or max(map(len, filas), default=0) > F.MAXC: raise ValueError('El CSV tiene más filas o columnas de las que caben en una hoja')
    # Con ; suele usarse coma decimal: se decide con todo el archivo, y si no hay pruebas «1,234» queda como texto
    coma = False
    if sep != ',':
        si = no = 0
        for f in filas:
            for x in f:
                if x and x[-1].isdigit() and (',' in x or '.' in x):
                    x = x.strip()
                    si += bool(COMA_SEGURA.fullmatch(x))
                    no += bool(PUNTO_SEGURO.fullmatch(x))
        coma = si > 0 and not no
    # Una columna con fechas como 12/31/2026 está en mes/día: no se adivina el resto
    dudosas = set()
    for f in filas:
        for c, x in enumerate(f):
            if len(x) >= 8 and ('/' in x or '-' in x) and c not in dudosas:
                q = FECHA.fullmatch(x.strip())
                if q and int(q[3]) > 12: dudosas.add(c)
    w = openpyxl.Workbook()
    h = w.active
    h.title = re.sub(r'[\\/*?:\[\]]', ' ', re.sub(r'\.[^.]*$', '', re.split(r'[\\/]', str(ruta))[-1])).strip().strip("'")[:31] or 'Hoja 1'
    base = openpyxl.styles.Font(name='Arial', sz=11, family=2)
    w._fonts = type(w._fonts)([base])
    w._named_styles['Normal'].font = base
    w.avisos = []
    recortadas = 0
    celdas = h._cells
    for i, f in enumerate(filas, 1):
        for j, x in enumerate(f, 1):
            if not x: continue
            v, formato = convertir(x, coma, j - 1 in dudosas, sep != ',')
            if v is None: continue
            y = celdas[i, j] = Cell(h, i, j)
            if isinstance(v, str):
                v = ILLEGAL_CHARACTERS_RE.sub('', v.replace('\r\n', '\n'))
                if len(v) > 32767:
                    recortadas += 1
                    v = v[:32767]
                y._value, y.data_type = v, 's'
                if '\n' in v: y.alignment = openpyxl.styles.Alignment(wrap_text=True)
            else: y.value = v
            if formato: y.number_format = formato
    h._current_row = len(filas)
    if recortadas: w.avisos.append('%d celdas tenían más de 32 767 letras y se recortaron' % recortadas)
    return w


# ----- escribir -----
def _texto(v, formato):
    """Valor de una celda como va en el CSV: completo, sin separador de miles ni redondeo."""
    if v is None: return ''
    if isinstance(v, bool): return 'VERDADERO' if v else 'FALSO'
    if isinstance(v, (int, float)) and F.es_fecha(formato):
        try: v = from_excel(v)
        except (ValueError, OverflowError): pass
    if isinstance(v, dt.datetime):
        local = re.match(r'd+/m+/yyyy', formato or '', re.I)
        dia_mes = '%02d/%02d/%04d' % (v.day, v.month, v.year)
        hora = v.strftime(' %H:%M:%S') if v.time() != dt.time() else ''
        return (dia_mes if local else '%04d-%02d-%02d' % (v.year, v.month, v.day)) + hora
    if isinstance(v, dt.date): return _texto(dt.datetime(v.year, v.month, v.day), formato)
    if isinstance(v, dt.time): return v.strftime('%H:%M:%S' if v.second else '%H:%M')
    if isinstance(v, dt.timedelta): return F.formatear(v, '[h]:mm:ss')
    if isinstance(v, (int, float)):
        if re.fullmatch(r'0{2,}', formato or ''): return F.formatear(v, formato)          # códigos: 00123
        return str(int(v)) if v == int(v) and abs(v) < 1e15 else repr(v)
    return str(v)


def escribir(hoja_libro, ruta, sep=',', valor=None):
    """Guarda una hoja de openpyxl como CSV (UTF-8 con BOM, para que Excel muestre bien los acentos).

    `valor(fila, col)` da el resultado de una fórmula; sin él se calcula aquí. Devuelve cuántas fórmulas no se pudieron calcular."""
    h = hoja_libro
    llenas = [k for k, x in h._cells.items() if not isinstance(x, MergedCell) and x.value is not None]
    nf, nc = max((k[0] for k in llenas), default=0), max((k[1] for k in llenas), default=0)
    if nf * nc > TOPE: raise ValueError('La hoja tiene celdas demasiado separadas para exportarla a CSV')
    if valor is None:
        motor = F.Motor(h.parent)

        def valor(f, c):
            try: return motor.valor(h.title, f, c)
            except F.ErrorF as e: return str(e)
    faltan = 0
    with open(ruta, 'w', encoding='utf-8-sig', newline='') as salida:
        w = csv.writer(salida, delimiter=sep)
        for f in range(1, nf + 1):
            r = []
            for c in range(1, nc + 1):
                x = h._cells.get((f, c))
                v = None if x is None or isinstance(x, MergedCell) else x.value
                if v is not None and x.data_type == 'f':
                    v = valor(f, c)
                    if v == '#¿?': v, faltan = '', faltan + 1
                r.append('' if v is None else _texto(v, x.number_format))
            w.writerow(r)
    return faltan
