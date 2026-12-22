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


def texto(ruta):
    """Todo el texto del PDF, un trozo por renglón. No respeta el orden de las páginas."""
    with open(ruta, 'rb') as f:
        ob = _objetos(f.read())
    letras = {}
    for cabeza, _ in ob.values():
        for nombre, n in re.findall(rb'/(f-\d+-\d+) (\d+) 0 R', cabeza):
            fuente = ob[int(n)][0]
            u = re.search(rb'/ToUnicode (\d+) 0 R', fuente)
            letras[nombre] = (_mapa(ob[int(u[1])][1]) if u else None, 2 if b'/Type0' in fuente else 1)
    r = []
    for _, flujo in ob.values():
        mapa, ancho = None, 1
        for m in re.finditer(rb'/(f-\d+-\d+) \S+ Tf|(\[.*?\]\s*TJ|<\w+>\s*Tj|\((?:\\.|[^\\)])*\)\s*Tj)', flujo, re.S):
            if m[1]:
                mapa, ancho = letras.get(m[1], (None, 1))
                continue
            t = ''
            for hexa, plano in re.findall(rb'<(\w+)>|\(((?:\\.|[^\\)])*)\)', m[2], re.S):
                b = bytes.fromhex(hexa.decode()) if hexa else re.sub(rb'\\(\d{3}|.)', lambda q: bytes([int(q[1], 8)]) if len(q[1]) == 3 else q[1], plano, flags=re.S)
                for i in range(0, len(b), ancho):
                    n = int.from_bytes(b[i:i + ancho], 'big')
                    t += (mapa or {}).get(n) or (chr(n) if mapa else bytes([n]).decode('cp1252', 'replace'))
            r.append(t)
    return '\n'.join(r)


def imagenes(ruta):
    """[(ancho, alto)] de las imágenes del PDF."""
    with open(ruta, 'rb') as f:
        ob = _objetos(f.read())
    return [tuple(int(re.search(k + rb'\s+(\d+)', c)[1]) for k in (rb'/Width', rb'/Height')) for c, _ in ob.values() if b'/Subtype /Image' in c]
