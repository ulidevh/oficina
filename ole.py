"""Lector mínimo de archivos compuestos OLE2 (el contenedor de .xls y .doc). Sin GTK.

`Ole(datos).leer('Workbook')` da los bytes de una secuencia. Las cadenas de sectores se siguen con un tope, así que un
archivo dañado o malintencionado da ValueError en lugar de un bucle."""
import struct

FIRMA = b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1'
FIN = 0xFFFFFFFE                    # desde aquí ya no son sectores: fin de cadena o sector libre


class Ole:
    def __init__(s, datos):
        s.b = b = bytes(datos)
        if b[:8] != FIRMA or len(b) < 512: raise ValueError('No es un archivo compuesto OLE')
        e_sector, e_mini = struct.unpack_from('<HH', b, 30)
        if e_sector not in (9, 12) or not 2 <= e_mini < e_sector: raise ValueError('El archivo está dañado: tamaño de sector imposible')
        s.t, s.tm = 1 << e_sector, 1 << e_mini
        n_fat, dir0 = struct.unpack_from('<II', b, 44)
        s.corte, mini0, _, difat, _ = struct.unpack_from('<IIIII', b, 56)
        s.n = max((len(b) - 1) // s.t, 0)                  # sectores que de verdad hay (el último puede venir incompleto)
        s.fat = s._fat(n_fat, difat)
        s.dir = s._directorio(s._cadena(dir0))
        s.minifat = s._numeros(s._cadena(mini0)) if mini0 < FIN else ()
        raiz = s.dir[0] if s.dir else None
        s.mini = s._cadena(raiz[2]) if raiz and raiz[2] < FIN else b''

    def _sector(s, i):
        if i >= s.n: raise ValueError('El archivo está dañado: apunta fuera de sus datos')
        return s.b[(i + 1) * s.t:(i + 2) * s.t]

    @staticmethod
    def _numeros(b): return struct.unpack('<%dI' % (len(b) // 4), b[:len(b) // 4 * 4])

    def _fat(s, n_fat, difat):
        lista = list(s._numeros(s.b[76:512]))
        vistos = set()
        while difat < FIN and len(lista) < n_fat:
            if difat in vistos: raise ValueError('El archivo está dañado: su índice da vueltas')
            vistos.add(difat)
            x = s._numeros(s._sector(difat))
            lista += x[:-1]
            difat = x[-1]
        fat, usados = [], set()
        for i in lista[:n_fat]:
            if i >= FIN - 2: continue
            if i in usados: raise ValueError('El archivo está dañado: su índice se repite')
            usados.add(i)
            fat += s._numeros(s._sector(i))
        return fat

    def _cadena(s, i, tamano=None):
        """Une los sectores que empiezan en `i`. Nunca da más bytes que el archivo."""
        r, vistos = [], 0
        while i < FIN:
            vistos += 1
            if vistos > s.n: raise ValueError('El archivo está dañado: una cadena de sectores da vueltas')
            r.append(s._sector(i))
            if tamano is not None and vistos * s.t >= tamano: break
            if i >= len(s.fat): raise ValueError('El archivo está dañado: falta parte de su índice')
            i = s.fat[i]
        return b''.join(r)[:tamano]

    def _directorio(s, b):
        r = []
        for k in range(0, len(b) - 127, 128):
            largo, tipo = struct.unpack_from('<HB', b, k + 64)
            izq, der, hijo = struct.unpack_from('<III', b, k + 68)
            inicio, tamano = struct.unpack_from('<IQ', b, k + 116)
            if s.t == 512: tamano &= 0xFFFFFFFF          # la versión 3 deja basura en la parte alta
            r.append((b[k:k + max(min(largo, 64) - 2, 0)].decode('utf-16-le', 'replace'), tipo, inicio, tamano, izq, der, hijo))
        return r

    def _hijos(s, i):
        """Entradas dentro del almacén `i`: {nombre en minúsculas: posición}."""
        r, pila, vistos = {}, [s.dir[i][6]] if i < len(s.dir) else [], set()
        while pila:
            k = pila.pop()
            if k >= len(s.dir) or k in vistos: continue
            vistos.add(k)
            r.setdefault(s.dir[k][0].lower(), k)
            pila += s.dir[k][4:6]
        return r

    def _buscar(s, nombre):
        i = 0
        for parte in nombre.split('/'):
            i = s._hijos(i).get(parte.lower())
            if i is None: return None
        return i

    def nombres(s): return [s.dir[i][0] for i in s._hijos(0).values()]

    def existe(s, nombre): return s._buscar(nombre) is not None

    def leer(s, nombre):
        """Bytes de una secuencia; `nombre` puede llevar carpetas ('ObjectPool/x'). KeyError si no está."""
        i = s._buscar(nombre)
        if i is None or s.dir[i][1] != 2: raise KeyError(nombre)
        _, _, inicio, tamano = s.dir[i][:4]
        if not tamano: return b''
        if tamano >= s.corte: return s._cadena(inicio, tamano)
        r, vistos, tope = [], 0, len(s.mini) // s.tm + 1
        while inicio < FIN and vistos * s.tm < tamano:
            vistos += 1
            if vistos > tope or inicio >= len(s.minifat): raise ValueError('El archivo está dañado: una cadena de sectores da vueltas')
            r.append(s.mini[inicio * s.tm:(inicio + 1) * s.tm])
            inicio = s.minifat[inicio]
        return b''.join(r)[:tamano]
