"""Saca el texto de un PDF hecho por cairo, para comprobarlo sin instalar nada."""
import re
import zlib


def _objetos(datos):
    r = {}
    for m in re.finditer(rb'(?<!\d)(\d+) 0 obj\s*(.*?)endobj', datos, re.S):
        cuerpo = m[2]
        s = re.search(rb'stream\r?\n(.*?)\r?\nendstream', cuerpo, re.S)
        cabeza = cuerpo[:s.start()] if s else cuerpo
        flujo = s[1] if s else b''
        if s and b'FlateDecode' in cabeza:
            flujo = zlib.decompressobj().decompress(flujo)
        r[int(m[1])] = (cabeza, flujo)
    for cabeza, flujo in list(r.values()):          # objetos guardados dentro de otro
        if b'/ObjStm' in cabeza:
            n, primero = (int(re.search(k + rb'\s+(\d+)', cabeza)[1]) for k in (rb'/N', rb'/First'))
            num = [int(x) for x in flujo[:primero].split()]
            lugares = num[1:2 * n:2] + [len(flujo) - primero]
            for i in range(n):
                r[num[2 * i]] = (flujo[primero + lugares[i]:primero + lugares[i + 1]], b'')
    return r


def _mapa(cmap):
    d = {}
    for bloque in re.findall(rb'beginbfchar(.*?)endbfchar', cmap, re.S):
        for a, b in re.findall(rb'<(\w+)>\s*<(\w+)>', bloque):
            d[int(a, 16)] = bytes.fromhex(b.decode()).decode('utf-16-be')
    for bloque in re.findall(rb'beginbfrange(.*?)endbfrange', cmap, re.S):
        for a, z, b in re.findall(rb'<(\w+)>\s*<(\w+)>\s*<(\w+)>', bloque):
            for i in range(int(a, 16), int(z, 16) + 1):
                d[i] = chr(int(b, 16) + i - int(a, 16))
        for a, z, l in re.findall(rb'<(\w+)>\s*<(\w+)>\s*\[(.*?)\]', bloque, re.S):
            for i, b in enumerate(re.findall(rb'<(\w+)>', l)):
                d[int(a, 16) + i] = bytes.fromhex(b.decode()).decode('utf-16-be')
    return d


def _letras(ob):
    letras = {}
    for cabeza, _ in ob.values():
        for nombre, n in re.findall(rb'/(f-\d+-\d+) (\d+) 0 R', cabeza):
            fuente = ob[int(n)][0]
            u = re.search(rb'/ToUnicode (\d+) 0 R', fuente)
            letras[nombre] = (_mapa(ob[int(u[1])][1]) if u else None, 2 if b'/Type0' in fuente else 1)
    return letras


def _textos(flujos, letras):
    r = []
    for flujo in flujos:
        mapa, ancho = None, 1
        for m in re.finditer(rb'/(f-\d+-\d+) \S+ Tf|(\[(?:<\w*>|\((?:\\.|[^\\)])*\)|[^\]<(])*\]\s*TJ|<\w+>\s*Tj|\((?:\\.|[^\\)])*\)\s*Tj)', flujo, re.S):
            if m[1]:
                mapa, ancho = letras.get(m[1], (None, 1))
                continue
            t = ''
            for hexa, plano, hueco in re.findall(rb'<(\w+)>|\(((?:\\.|[^\\)])*)\)|(-?[\d.]+)', m[2], re.S):
                if hueco:
                    t += '\n' if abs(float(hueco)) > 700 else ''          # un salto grande es otra celda
                    continue
                b = bytes.fromhex(hexa.decode()) if hexa else re.sub(rb'\\(\d{3}|.)', lambda q: bytes([int(q[1], 8)]) if len(q[1]) == 3 else q[1], plano, flags=re.S)
                for i in range(0, len(b), ancho):
                    n = int.from_bytes(b[i:i + ancho], 'big')
                    t += (mapa or {}).get(n) or (chr(n) if mapa else bytes([n]).decode('cp1252', 'replace'))
            r.append(t)
    return '\n'.join(r)


def _abrir(ruta):
    with open(ruta, 'rb') as f:
        return _objetos(f.read())


def texto(ruta):
    """Todo el texto del PDF, un trozo por renglón. No respeta el orden de las páginas."""
    ob = _abrir(ruta)
    return _textos([f for _, f in ob.values()], _letras(ob))


def _hojas(ob):
    arbol = next(c for c, _ in ob.values() if re.search(rb'/Type /Pages', c))
    return [ob[int(n)][0] for n in re.findall(rb'(\d+) 0 R', re.search(rb'/Kids \[(.*?)\]', arbol, re.S)[1])]


def paginas(ruta):
    """El texto de cada página, en orden."""
    ob = _abrir(ruta)
    letras, r = _letras(ob), []
    for c in _hojas(ob):
        flujo, visto = ob[int(re.search(rb'/Contents (\d+) 0 R', c)[1])][1], set()
        flujos = [flujo]
        while flujos[len(visto):]:                 # y lo que dibuja con grupos aparte
            f = flujos[len(visto)]
            visto.add(len(visto))
            flujos += [ob[int(n)][1] for n in re.findall(rb'/x(\d+) Do', f) if b'/Subtype /Form' in ob[int(n)][0]]
        r.append(_textos(flujos, letras))
    return r


def tamanos(ruta):
    """[(ancho, alto)] de las páginas, en puntos."""
    return [tuple(float(x) for x in re.search(rb'/MediaBox \[\s*0 0 (\S+) (\S+?)\s*\]', c).groups()) for c in _hojas(_abrir(ruta))]


def enlaces(ruta):
    """Direcciones a las que llevan los enlaces."""
    return [u.decode() for c, _ in _abrir(ruta).values() for u in re.findall(rb'/URI \((.*?)\)', c)]


def imagenes(ruta):
    """[(ancho, alto)] de las imágenes del PDF."""
    with open(ruta, 'rb') as f:
        ob = _objetos(f.read())
    return [tuple(int(re.search(k + rb'\s+(\d+)', c)[1]) for k in (rb'/Width', rb'/Height')) for c, _ in ob.values() if b'/Subtype /Image' in c]
