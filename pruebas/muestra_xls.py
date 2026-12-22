"""Arma archivos .xls a mano, registro por registro, para probar el lector con lo que LibreOffice no escribe."""
import struct
from struct import pack

BOF, EOF = 0x809, 0x0A


def reg(t, d=b''):
    """Un registro; lo que no cabe sigue en CONTINUE."""
    r = b''
    while True:
        r += pack('<HH', t, len(d[:8224])) + d[:8224]
        d, t = d[8224:], 0x3C
        if not d: return r


def ole(datos, nombre='Workbook', sectores=None):
    """Contenedor OLE2 con una sola secuencia (o varias con {nombre: datos})."""
    cosas = datos if isinstance(datos, dict) else {nombre: datos}
    cuerpo, fat, entradas = b'', [], []
    for n, d in cosas.items():
        d = d.ljust(4096, b'\0')          # las más cortas irían en la mini FAT
        k = -(-len(d) // 512)
        entradas.append((n, 2, len(fat), len(d)))
        fat += [*range(len(fat) + 1, len(fat) + k), 0xFFFFFFFE]
        cuerpo += d.ljust(k * 512, b'\0')
    d = b''
    todas = [('Root Entry', 5, 0xFFFFFFFE, 0), *entradas]
    for i, (n, tipo, inicio, tamano) in enumerate(todas):
        t = n.encode('utf-16-le')
        der = i + 1 if 0 < i < len(todas) - 1 else 0xFFFFFFFF
        d += (t.ljust(64, b'\0') + pack('<HBBIII', len(t) + 2, tipo, 1, 0xFFFFFFFF, der, 1 if i == 0 else 0xFFFFFFFF)).ljust(116, b'\0') + pack('<IQ', inicio, tamano)
    d = d.ljust(-(-len(d) // 512) * 512, b'\0')
    dir0, k = len(fat), len(d) // 512
    fat += [*range(dir0 + 1, dir0 + k), 0xFFFFFFFE]
    cuerpo += d
    n = 1
    while (len(fat) + n) > n * 128: n += 1
    lugar = len(fat)
    fat += [0xFFFFFFFD] * n
    fat += [0xFFFFFFFF] * (n * 128 - len(fat))
    cabeza = b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1' + bytes(16) + pack('<HHHHH', 0x3E, 3, 0xFFFE, 9, 6) + bytes(10)
    cabeza += pack('<IIIIIIII', n, dir0, 0, 4096, 0xFFFFFFFE, 0, 0xFFFFFFFE, 0) + pack('<%dI' % n, *range(lugar, lugar + n))
    return cabeza.ljust(512, b'\xff') + cuerpo + pack('<%dI' % len(fat), *fat)


def texto(t, largo='<H'):
    """Texto de BIFF8 con su largo."""
    try: return pack(largo, len(t)) + b'\0' + t.encode('latin-1')
    except UnicodeEncodeError: return pack(largo, len(t)) + b'\1' + t.encode('utf-16-le')


def numero(f, c, v, xf=0): return reg(0x203, pack('<HHHd', f, c, xf, v))


def formula(f, c, fichas, v=0.0, extra=b'', xf=0):
    v = pack('<d', v) if isinstance(v, float) else v
    return reg(0x06, pack('<HHH', f, c, xf) + v + pack('<HIH', 0, 0, len(fichas)) + fichas + extra)


def fuente(nombre='Arial', alto=200, biff8=True, **d):
    n = texto(nombre, '<B') if biff8 else bytes([len(nombre)]) + nombre.encode('cp1252')
    return reg(0x31, pack('<HHHHHBBBB', alto, d.get('op', 0), d.get('color', 0x7FFF), d.get('peso', 400), 0, 0, 0, 0, 0) + n)


def xf(letra=0, formato=0, biff8=True): return reg(0xE0, pack('<HHH', letra, formato, 1).ljust(20 if biff8 else 16, b'\0'))


def libro(hojas, globales=b'', biff8=True, base1904=False, estilos=None):
    """`hojas`: [(nombre, registros, oculta)] -> secuencia Workbook."""
    version = 0x600 if biff8 else 0x500
    b = reg(BOF, pack('<HHHH', version, 5, 0, 0) + (bytes(8) if biff8 else b''))
    if base1904: b += reg(0x22, b'\1\0')
    b += fuente(biff8=biff8) + (estilos or xf(biff8=biff8)) + globales
    fichas = [(texto(n, '<B') if biff8 else bytes([len(n)]) + n.encode('cp1252'), r, o) for n, r, o in hojas]
    pos = len(b) + sum(4 + 6 + len(n) for n, _, _ in fichas) + 4
    cola = b''
    for n, r, o in fichas:
        b += reg(0x85, pack('<IBB', pos + len(cola), o, 0) + n)
        cola += reg(BOF, pack('<HHHH', version, 16, 0, 0) + (bytes(8) if biff8 else b'')) + r + reg(EOF)
    return b + reg(EOF) + cola
