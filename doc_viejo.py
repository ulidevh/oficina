"""Leer .doc de Word 97 a 2003 (y el texto de Word 6 y 95) sin programas externos. Sin GTK.

Un .doc es un contenedor OLE con varios flujos. `WordDocument` tiene el texto y el FIB, que dice dónde está todo lo demás; el flujo de
tabla (`0Table` o `1Table`) tiene la tabla de piezas, que da el orden del texto, y los índices del formato. Sigue el formato [MS-DOC]."""
import re, struct, zlib
from bisect import bisect_right
from intermedio import (LETRA, MAX_CELDAS, PARRAFO, SIMBOLOS, Ancla, Campo, Comentario, Doc, Estilo, Imagen, Lista, Nivel, NoSeAbre, Nota, Parrafo, Salto,
                        agrega, dib_a_png, limpio, numerar, parrafos, puntos_de, recortar, sin_espacio, tipo_de_campo, tipo_imagen, unir_filas, url_de_campo,
                        wmf_con_medida)

MAX_IMAGEN = 60 * 1024 * 1024
FIN = 0xfffffffe
ICO = (None, '000000', '0000FF', '00FFFF', '00FF00', 'FF00FF', 'FF0000', 'FFFF00', 'FFFFFF', '000080', '008080', '008000', '800080', '800000', '808000',
       '808080', 'C0C0C0')
NFC = {0: 'decimal', 1: 'upperRoman', 2: 'lowerRoman', 3: 'upperLetter', 4: 'lowerLetter', 22: 'decimalZero', 23: 'bullet', 255: 'none'}
# Nombre en Word de los estilos incorporados: en el archivo pueden venir en otro idioma
STI = {0: 'Normal', **{i: 'heading %d' % i for i in range(1, 10)}, **{18 + i: 'toc %d' % i for i in range(1, 10)}, 29: 'footnote text', 31: 'header',
       32: 'footer', 34: 'caption', 43: 'endnote text',
       62: 'Title', 66: 'Body Text', 74: 'Subtitle', 179: 'List Paragraph', 180: 'Quote', 181: 'Intense Quote'}
# Lugar de cada tabla en el FIB
STSH, FND_REF, FND_TXT, AND_REF, AND_TXT, SED, HDD, CHPX, PAPX, FFN, BKMK, BKF, DOP, CLX = 1, 2, 3, 4, 5, 6, 11, 12, 13, 15, 21, 22, 31, 33
AUTORES, SPA, SPA_HDR, END_REF, END_TXT, DGG, TXBX, LST, LFO = 36, 40, 41, 46, 47, 50, 56, 73, 74
LARGO = {0: 1, 1: 1, 2: 2, 3: 4, 4: 2, 5: 2, 7: 3}
IDIOMA = {0x0c0a: 'es-ES', 0x040a: 'es-ES', 0x080a: 'es-MX', 0x0409: 'en-US', 0x0809: 'en-GB', 0x040c: 'fr-FR', 0x0407: 'de-DE', 0x0410: 'it-IT',
          0x0416: 'pt-BR', 0x0816: 'pt-PT'}


def u8(b, o): return b[o]
def u16(b, o): return struct.unpack_from('<H', b, o)[0]
def i16(b, o): return struct.unpack_from('<h', b, o)[0]
def u32(b, o): return struct.unpack_from('<I', b, o)[0]
def i32(b, o): return struct.unpack_from('<i', b, o)[0]


# ----- contenedor OLE -----
class Ole:
    """Los flujos del primer nivel de un archivo OLE; los de los objetos incrustados no se miran."""
    def __init__(s, d):
        if d[:8] != b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1' or len(d) < 1536: raise NoSeAbre('El archivo está dañado')
        s.d = d
        a, m = u16(d, 30), u16(d, 32)
        if not 7 <= a <= 16 or not 4 <= m <= a: raise NoSeAbre('El archivo está dañado')
        s.tam, s.mini = 1 << a, 1 << m
        difat = list(struct.unpack_from('<109I', d, 76))
        x, vistos = u32(d, 68), set()
        while x < FIN - 2 and x not in vistos:
            vistos.add(x)
            b = s._sector(x)
            if len(b) < s.tam: break
            l = struct.unpack('<%dI' % (s.tam // 4), b)
            difat += l[:-1]
            x = l[-1]
        s.fat = []
        for x in difat:
            if x >= FIN - 2: continue
            b = s._sector(x)
            s.fat += struct.unpack('<%dI' % (len(b) // 4), b[:len(b) // 4 * 4])
        s.corte = u32(d, 56)
        dirs = s._cadena(u32(d, 48))
        s.dirs = [dirs[i:i + 128] for i in range(0, len(dirs) - 127, 128)]
        if not s.dirs: raise NoSeAbre('El archivo está dañado')
        b = s._cadena(u32(d, 60))
        s.minifat = struct.unpack('<%dI' % (len(b) // 4), b[:len(b) // 4 * 4])
        s.minis = s._cadena(u32(s.dirs[0], 116))
        s.flujos = {}
        pila, vistos = [u32(s.dirs[0], 76)], set()
        while pila:
            i = pila.pop()
            if i >= len(s.dirs) or i in vistos: continue
            vistos.add(i)
            e = s.dirs[i]
            n = e[:max(min(u16(e, 64), 64) - 2, 0)].decode('utf-16-le', 'replace')
            s.flujos[n.lower()] = e
            pila += [u32(e, 68), u32(e, 72)]

    def _sector(s, i):
        a = (i + 1) * s.tam
        return s.d[a:a + s.tam]

    def _cadena(s, i):
        r, vistos = [], set()
        while i < len(s.fat) and i not in vistos:
            vistos.add(i)
            r.append(s._sector(i))
            i = s.fat[i]
        return b''.join(r)

    def leer(s, nombre):
        e = s.flujos.get(nombre.lower())
        if e is None or e[66] != 2: return b''
        i, n = u32(e, 116), u32(e, 120)
        if n >= s.corte: return s._cadena(i)[:n]
        r, vistos = [], set()
        while i < len(s.minifat) and i not in vistos:
            vistos.add(i)
            r.append(s.minis[i * s.mini:(i + 1) * s.mini])
            i = s.minifat[i]
        return b''.join(r)[:n]


# ----- propiedades -----
def sprms(b):
    """[(código, operando)] de una lista de cambios de formato."""
    r, i = [], 0
    while i + 2 < len(b):
        c = u16(b, i)
        i += 2
        t = c >> 13
        if t != 6: n = LARGO[t]
        elif c == 0xd608:
            if i + 2 > len(b): break
            n = u16(b, i) + 1
        else:
            n = b[i] + 1
            if c == 0xc615 and b[i] == 255:
                k = i + 1
                k += 1 + b[k] * 4
                n = k + 1 + b[k] * 3 - i
        if i + n > len(b): break
        r.append((c, b[i:i + n]))
        i += n
    return r


def cv(b, o=0): return None if b[o + 3] == 0xff else '%02X%02X%02X' % tuple(b[o:o + 3])
def ico(n): return ICO[n] if 0 <= n < len(ICO) else None


def brc80(b, o=0):
    if u32(b, o) == 0xffffffff or not b[o + 1]: return None
    return tipo_borde(b[o + 1]), max(b[o] / 8, .25), ico(b[o + 2]) or '000000'


def brc(b, o=0): return (tipo_borde(b[o + 5]), max(b[o + 4] / 8, .25), cv(b, o) or '000000') if b[o + 5] not in (0, 255) else None
def tipo_borde(t): return {3: 'double', 10: 'double', 6: 'dotted', 7: 'dashed', 8: 'dashed', 9: 'dashed', 22: 'dashed'}.get(t, 'single')


def _trama(ipat, frente, fondo):
    """Color liso más parecido a una trama de Word."""
    if ipat in (0, 0xffff): return fondo
    if ipat == 1: return frente or '000000'
    k = {2: .05, 3: .1, 4: .2, 5: .25, 6: .3, 7: .4, 8: .5, 9: .6, 10: .7, 11: .75, 12: .8, 13: .9, 35: .025, 36: .075, 37: .125, 38: .15, 39: .175,
         40: .225}.get(ipat, .25)
    a, b = frente or '000000', fondo or 'FFFFFF'
    return ''.join('%02X' % round(int(a[i:i + 2], 16) * k + int(b[i:i + 2], 16) * (1 - k)) for i in (0, 2, 4))


def shd80(b, o=0):
    v = u16(b, o)
    return None if v == 0xffff else _trama(v >> 10, ico(v & 31), ico(v >> 5 & 31))


def shd(b, o=0): return _trama(u16(b, o + 8), cv(b, o), cv(b, o + 4))


TOGGLE = {0x0835: 'b', 0x0836: 'i', 0x0837: 'strike', 0x2a53: 'strike', 0x083a: 'smallCaps', 0x083b: 'caps', 0x083c: 'vanish'}


class _Lector:
    def __init__(s, datos):
        s.ole, s.doc = Ole(datos), Doc()
        f = s.ole.flujos
        if 'encryptedpackage' in f or 'encryptioninfo' in f: raise NoSeAbre('El archivo tiene contraseña')
        s.w = s.ole.leer('WordDocument')
        if not s.w: raise NoSeAbre('El archivo es de otro programa, no de Word' if f else 'El archivo está dañado')
        if len(s.w) < 0x60 or u16(s.w, 0) not in (0xa5ec, 0xa5dc): raise NoSeAbre('El archivo está dañado')
        s.nfib, s.marcas = u16(s.w, 2), u16(s.w, 10)
        if s.marcas & 0x100: raise NoSeAbre('El archivo tiene contraseña')
        s.celdas = 0
        s.viejo = u16(s.w, 0) == 0xa5dc or s.nfib < 0xc0
        s.data = b''

    def intenta(s, f, aviso, omision=None):
        """Lo que no es el texto no debe impedir abrir el documento."""
        try: return f()
        except NoSeAbre: raise
        except Exception:
            s.doc.pierde(aviso)
            return omision

    def fib(s, n):
        a = 0x9a + 8 * n
        fc, lcb = struct.unpack_from('<II', s.w, a)
        return s.t[fc:fc + lcb] if lcb and fc < len(s.t) else b''

    @staticmethod
    def plc(b, n):
        """(posiciones, datos de `n` bytes) de una PLC."""
        k = (len(b) - 4) // (4 + n) if len(b) >= 4 else 0
        cps = list(struct.unpack_from('<%dI' % (k + 1), b)) if len(b) >= 4 else []
        a = 4 * (k + 1)
        return cps, [b[a + i * n:a + (i + 1) * n] for i in range(k)]

    # ----- texto -----
    def _piezas(s, clx):
        """Tabla de piezas: [(cp inicial, cp final, lugar en el archivo, bytes por letra, cambios)]."""
        i, prcs = 0, []
        while i < len(clx) and clx[i] == 1:
            n = u16(clx, i + 1)
            prcs.append(clx[i + 3:i + 3 + n])
            i += 3 + n
        if i >= len(clx) or clx[i] != 2: raise NoSeAbre('El archivo está dañado')
        cps, pcd = s.plc(clx[i + 5:i + 5 + u32(clx, i + 1)], 8)
        s.piezas, texto = [], []
        for a, b, p in zip(cps, cps[1:], pcd):
            fc, prm = u32(p, 2), u16(p, 6)
            ancho = 1 if s.viejo or fc & 0x40000000 else 2
            if not s.viejo: fc = (fc & 0x3fffffff) // (2 if ancho == 1 else 1)
            n = b - a
            if n <= 0 or fc + n * ancho > len(s.w) + 2 or a != sum(map(len, texto)): raise NoSeAbre('El archivo está dañado')
            if b > 40_000_000: raise NoSeAbre('El archivo es demasiado grande para abrirlo')
            texto.append(s._letras(s.w[fc:fc + n * ancho], ancho).ljust(n, ' '))
            s.piezas.append((a, b, fc, ancho, prcs[prm >> 1] if prm & 1 and prm >> 1 < len(prcs) else b''))
        s.texto = ''.join(texto)

    @staticmethod
    def _letras(b, ancho):
        """Una letra por posición: los pares de UTF-16 se juntan después."""
        if ancho == 1: return b.decode('latin-1').translate(CP1252)
        return ''.join(map(chr, struct.unpack('<%dH' % (len(b) // 2), b[:len(b) // 2 * 2])))

    def _fkps(s, n, parrafo):
        """Formato por lugar en el archivo: ([inicio], [(fin, dato)])."""
        cps, pns = s.plc(s.fib(n), 4)
        r = []
        for x in pns:
            a = (u32(x, 0) & 0x3fffff) * 512
            p = s.w[a:a + 512]
            if len(p) < 512: continue
            k = p[511]
            if 4 * (k + 1) + k * (13 if parrafo else 1) > 511: continue
            fcs = struct.unpack_from('<%dI' % (k + 1), p)
            for i in range(k):
                o = p[4 * (k + 1) + i * (13 if parrafo else 1)] * 2
                d = b''
                if o and parrafo:
                    if p[o]: d = p[o + 1:o + 2 * p[o]]
                    elif o + 1 < 512: d = p[o + 2:o + 2 + 2 * p[o + 1]]
                elif o: d = p[o + 1:o + 1 + p[o]]
                if fcs[i + 1] > fcs[i]: r.append((fcs[i], fcs[i + 1], d))
        r.sort(key=lambda x: x[0])
        return [x[0] for x in r], r

    def _fc(s, cp):
        i = bisect_right(s.inicios, cp) - 1
        a, _, fc, ancho, prc = s.piezas[i]
        return fc + (cp - a) * ancho, prc

    def _letras_de(s, a, b):
        """[(desde, hasta, cambios de letra)] del texto entre dos posiciones."""
        ini, l = s.chpx
        r, i = [], bisect_right(s.inicios, a) - 1
        while a < b and i < len(s.piezas):
            pa, pb, fc, ancho, prc = s.piezas[i]
            fin = min(b, pb)
            while a < fin:
                x = fc + (a - pa) * ancho
                k = bisect_right(ini, x) - 1
                if k >= 0 and l[k][1] > x: h, d = min(fin, pa + -(-(l[k][1] - fc) // ancho)), l[k][2]
                else: h, d = min(fin, pa + max(-(-(ini[k + 1] - fc) // ancho), a - pa + 1)) if k + 1 < len(ini) else fin, b''
                h = max(h, a + 1)
                r.append((a, h, d + prc))
                a = h
            i += 1
        return r

    def _papx(s, cp):
        """(estilo, cambios) del párrafo que termina en `cp`."""
        x, prc = s._fc(cp)
        ini, l = s.papx
        k = bisect_right(ini, x) - 1
        d = l[k][2] if k >= 0 and l[k][1] > x else b''
        return (u16(d, 0) if len(d) > 1 else 0), d[2:] + prc

    # ----- fuentes, estilos y listas -----
    def _fuentes(s):
        b, s.fuentes = s.fib(FFN), []
        i = 4
        for _ in range(u16(b, 0) if len(b) > 3 else 0):
            if i >= len(b): break
            n = b[i] + 1
            t = b[i + 40:i + n]
            s.fuentes.append((limpio(t[:len(t) // 2 * 2].decode('utf-16-le', 'replace').split('\0')[0]), b[i + 4] == 2))
            i += n

    def _estilos(s):
        b, s.stds = s.fib(STSH), {}
        n = u16(b, 0)
        s.ftc = u16(b, 14) if n >= 14 else 0
        base, i = u16(b, 4), 2 + n
        for k in range(u16(b, 2)):
            if i + 2 > len(b): break
            c = u16(b, i)
            d = b[i + 2:i + 2 + c]
            i += 2 + c
            if c < base + 2: continue
            w = struct.unpack_from('<3H', d)
            o = base + 2 + 2 * u16(d, base)
            nombre = d[base + 2:o].decode('utf-16-le', 'replace')
            o += 2
            upx = []
            for _ in range(w[2] & 15):
                o += o & 1
                if o + 2 > len(d): break
                m = u16(d, o)
                upx.append(d[o + 2:o + 2 + m])
                o += 2 + m
            s.stds[k] = {'sti': w[0] & 0xfff, 'tipo': w[1] & 15, 'base': w[1] >> 4, 'nombre': limpio(nombre), 'upx': upx}
        s.hechos = {}

    def estilo(s, i, visto=()):
        """(párrafo, letra) con todo lo que hereda un estilo de párrafo."""
        if i in s.hechos: return s.hechos[i]
        e = s.stds.get(i)
        if e is None or e['tipo'] != 1 or i in visto or len(visto) > 30: return s._llano()
        p, f = s.estilo(e['base'], (*visto, i)) if e['base'] != 0xfff else s._llano()
        p, f = dict(p), dict(f)
        if e['upx']: s._parrafo(sprms(e['upx'][0][2:]), p, True)
        if len(e['upx']) > 1: f = s._letra(sprms(e['upx'][1]), f)
        s.hechos[i] = p, f
        return p, f

    def _llano(s): return dict(PARRAFO), {**LETRA, 'sz': 10.0, 'fuente': s._fuente(s.ftc) or 'Times New Roman'}
    def _fuente(s, n): return s.fuentes[n][0] or None if n < len(s.fuentes) else None

    def _clave(s, i):
        """Apunta el estilo en el Doc y devuelve su clave."""
        if i == 0 or i not in s.stds or s.stds[i]['tipo'] != 1: return 'Normal'
        k = 'e%d' % i
        if k not in s.doc.estilos:
            p, f = s.estilo(i)
            n = STI.get(s.stds[i]['sti'], s.stds[i]['nombre'].split(',')[0] or 'Estilo %d' % i)
            m = re.fullmatch('heading ([1-9])', n)
            s.doc.estilos[k] = Estilo(n, s._limpia(p), dict(f), int(m[1]) if m else p['_esq'] + 1 if p.get('_esq', 9) < 9 else 0)
        return k

    @staticmethod
    def _limpia(p): return {k: v for k, v in p.items() if k in PARRAFO}

    def _nivel(s, b, i):
        """Un nivel de lista -> (Nivel, dónde termina)."""
        ini, nfc, npap, nchp = i32(b, i), b[i + 4], b[i + 25], b[i + 24]
        i += 28
        pap = b[i:i + npap]
        i += npap
        chp = b[i:i + nchp]
        i += nchp
        n = u16(b, i)
        t = b[i + 2:i + 2 + 2 * n].decode('utf-16-le', 'replace')
        p = dict(PARRAFO)
        s._parrafo(sprms(pap), p)
        f = NFC.get(nfc, 'decimal')
        if f == 'bullet': t = SIMBOLOS.get(t[:1]) or ('◦' if t[:1] == 'o' else '•' if '\ue000' <= t[:1] <= '\uf8ff' or not t.strip() else t[:1])
        else: t = limpio(''.join('%%%d' % (ord(c) + 1) if ord(c) < 9 else c for c in t))
        return Nivel(f, t, max(ini, 0), p['izq'], p['pri']), i + 2 + 2 * n

    def _listas(s):
        s.lsts, s.lfos = {}, []
        fc, lcb = struct.unpack_from('<II', s.w, 0x9a + 8 * LST)
        if not lcb: return
        b, n = s.t[fc:], u16(s.t, fc)
        i = 2 + 28 * n                                   # los niveles van después de la tabla, fuera de su largo
        for k in range(n):
            o = 2 + 28 * k
            niveles = []
            for _ in range(1 if b[o + 26] & 1 else 9):
                v, i = s._nivel(b, i)
                niveles.append(v)
            niveles += [Nivel('none', '', 1, 36 * (j + 1), -18) for j in range(len(niveles), 9)]
            s.lsts[i32(b, o)] = niveles
        b = s.fib(LFO)
        n = u32(b, 0) if len(b) > 3 else 0
        i = 4 + 16 * n
        for k in range(n):
            o = 4 + 16 * k
            x = {'id': i32(b, o), 'inicios': {}, 'niveles': {}}
            s.lfos.append(x)
            if i + 4 > len(b): continue
            i += 4
            for _ in range(b[o + 12]):
                if i + 8 > len(b): break
                ini, m = i32(b, i), u32(b, i + 4)
                i += 8
                if m & 16: x['inicios'][m & 15] = max(ini, 0)
                if m & 32:
                    v, i = s._nivel(b, i)
                    x['niveles'][m & 15] = v
                    if m & 16: x['inicios'][m & 15] = v.inicio

    def _lista(s, n):
        """La lista número `n` del documento, o None."""
        if not 0 < n <= len(s.lfos) or s.lfos[n - 1]['id'] not in s.lsts: return None
        k = 'l%d' % n
        if k not in s.doc.listas:
            x = s.lfos[n - 1]
            v = list(s.lsts[x['id']])
            for i, y in x['niveles'].items():
                if i < 9: v[i] = y
            s.doc.listas[k] = Lista(v, 'g%d' % x['id'] if not x['niveles'] else k, x['inicios'])
        return k

    # ----- cambios de formato -----
    def _letra(s, cambios, base):
        f = dict(base)
        for c, o in cambios:                        # el estilo de letra va antes que lo demás
            e = s.stds.get(u16(o, 0)) if c == 0x4a30 else None
            if e and e['tipo'] == 2:
                cadena, x = [], e
                while x and len(cadena) < 20:
                    cadena.append(x)
                    x = s.stds.get(x['base']) if x['base'] != 0xfff else None
                for x in reversed(cadena):
                    if x['upx']: f = s._letra([y for y in sprms(x['upx'][0]) if y[0] != 0x4a30], f)
        base = dict(f)
        for c, o in cambios:
            v = o[0]
            if c in TOGGLE: f[TOGGLE[c]] = {0: False, 1: True, 0x80: base[TOGGLE[c]], 0x81: not base[TOGGLE[c]]}.get(v, True)
            elif c == 0x2a3e: f['u'] = v != 0
            elif c == 0x4a43: f['sz'] = min(max(u16(o, 0) / 2, 1), 1600)
            elif c == 0x2a48: f['vert'] = {1: 'superscript', 2: 'subscript'}.get(v)
            elif c == 0x4845: f['vert'] = 'superscript' if i16(o, 0) > 0 else 'subscript' if i16(o, 0) < 0 else f['vert']
            elif c == 0x4a4f: f['fuente'] = s._fuente(u16(o, 0)) or f['fuente']
            elif c == 0x2a42: f['color'] = ico(v)
            elif c == 0x6870: f['color'] = cv(o)
            elif c == 0x2a0c: f['fondo'] = ico(v)
            elif c == 0x4866 and not f['fondo']: f['fondo'] = shd80(o)
            elif c == 0xca71 and len(o) > 10: f['fondo'] = shd(o, 1) or f['fondo']
            elif c == 0x2a33: f = dict(base)
        return f

    def _parrafo(s, cambios, p, estilo=False):
        """Aplica cambios de párrafo; la sangría de su lista queda debajo de la que traiga."""
        d = {c: o for c, o in cambios}
        if 0x460b in d or 0x260a in d:
            if 0x460b in d: p['_lfo'] = u16(d[0x460b], 0)
            if 0x260a in d: p['_niv'] = min(d[0x260a][0], 8)
            k = s._lista(p.get('_lfo', 0)) if hasattr(s, 'lfos') else None
            if k:
                v = s.doc.listas[k].niveles[p.get('_niv', 0)]
                p['izq'], p['pri'] = v.izq, v.pri
            elif 0x460b in d and not estilo: p['izq'] = p['pri'] = 0.0
        for c, o in cambios:
            v = o[0]
            if c in (0x2403, 0x2461): p['jc'], p['_jc'] = {1: 'center', 2: 'right', 3: 'both', 4: 'both', 5: 'both'}.get(v, 'left'), c
            elif c == 0x2405: pass
            elif c == 0x2406: p['junto'] = v != 0
            elif c == 0x2407: p['salto'] = v != 0
            elif c == 0x246d: p['contextual'] = v != 0
            elif c == 0x2441: p['rtl'] = v != 0
            elif c in (0x840f, 0x845e): p['izq'] = i16(o, 0) / 20
            elif c in (0x840e, 0x845d): p['der'] = i16(o, 0) / 20
            elif c in (0x8411, 0x8460): p['pri'] = i16(o, 0) / 20
            elif c == 0xa413: p['antes'] = u16(o, 0) / 20
            elif c == 0xa414: p['despues'] = u16(o, 0) / 20
            elif c == 0x6412:
                l, m = i16(o, 0), u16(o, 2)
                p['linea'] = 1.0 if not l else round(l / 240, 3) if m else ('exacto' if l < 0 else 'minimo', abs(l) / 20)
            elif c in (0xc60d, 0xc615):
                try: s.tabuladores(o, p, c == 0xc615)
                except (IndexError, struct.error): pass          # dañados: se quedan los del estilo
            elif c in (0x442d, 0xc64d): p['sombra'] = shd80(o) if c == 0x442d else shd(o, 1) if len(o) > 10 else None
            elif 0x6424 <= c <= 0x6427 or 0xc64e <= c <= 0xc651:
                l = ('arriba', 'izq', 'abajo', 'der')[c - (0x6424 if c < 0x7000 else 0xc64e)]
                b = brc80(o) if c < 0x7000 else brc(o, 1) if len(o) > 8 else None
                x = {y[0]: y for y in p['bordes'] if y[0] != l}
                if b: x[l] = (l, *b)
                p['bordes'] = tuple(x[y] for y in ('arriba', 'izq', 'abajo', 'der') if y in x)
            elif c == 0x2640: p['_esq'] = v
            elif c == 0x2416: p['_tab'] = max(p.get('_tab', 0), 1) if v else 0
            elif c == 0x6649: p['_tab'] = min(max(i32(o, 0), 0), 30)
            elif c in (0x2417, 0x244c): p['_fila'] = v != 0
            elif c == 0x244b: p['_celda'] = v != 0
        if p['rtl'] and p.get('_jc') == 0x2461 and p['jc'] in ('left', 'right'): p['jc'], p['_jc'] = 'left' if p['jc'] == 'right' else 'right', 0
        return p

    @staticmethod
    def tabuladores(o, p, tolerancia):
        t = {x[0]: x for x in p['tabs']}
        i = 1
        n = o[i]
        quita = struct.unpack_from('<%dh' % n, o, i + 1)
        i += 1 + 2 * n + (2 * n if tolerancia else 0)
        for x in quita: t.pop(x / 20, None)
        n = o[i]
        pos = struct.unpack_from('<%dh' % n, o, i + 1)
        for k, x in enumerate(pos):
            v = o[i + 1 + 2 * n + k]
            if v & 7 < 4: t[x / 20] = (x / 20, ('left', 'center', 'right', 'decimal')[v & 7], {1: '.', 2: '-', 3: '_', 4: '_'}.get(v >> 3 & 7, ''))
        p['tabs'] = tuple(t[k] for k in sorted(t))

    # ----- historias: cuerpo, notas, encabezados y cuadros -----
    def historia(s, a, b, base, notas=True):
        """Los bloques del texto entre dos posiciones."""
        antes = getattr(s, 'c', None)
        s.c = {'partes': [], 'aparte': [], 'pila': [{'bloques': []}], 'campos': [], 'salto': False, 'base': base, 'notas': notas}
        while a < b:
            fin = a
            while True:
                m = FIN_PARRAFO.search(s.texto, fin, b)
                fin = m.end() if m else b
                if not m or m[0] != '\x0c' or fin in s.secciones: break
            s.parrafo(a, fin)
            a = fin
        s._cierra(0)
        r, s.c = s.c['pila'][0]['bloques'], antes
        return r

    def parrafo(s, a, b):
        c, i = s.c, 0
        istd, d = s._papx(b - 1)
        cambios = sprms(d)
        for x, o in cambios:
            if x == 0x4600: istd = u16(o, 0)
            elif x in (0x6646, 0x6645) and u32(o, 0) + 2 < len(s.data): cambios = cambios + sprms(s.data[u32(o, 0) + 2:u32(o, 0) + 2
                    + u16(s.data, u32(o, 0))])
        p0, f0 = s.estilo(istd)
        p = s._parrafo(cambios, dict(p0))
        ultimo = s.texto[b - 1]
        nivel = p.get('_tab', 0)
        if ultimo == '\x07': nivel = max(nivel, 1)
        if p.get('_fila') and nivel:
            s._fila(nivel, cambios)
            return
        fin = b - 1 if ultimo in '\r\x07\x0c' else b
        corridas = s._letras_de(a, b)
        for x, y, g in corridas:
            if x < fin: s.corrida(x, min(y, fin), s._letra(sprms(g), f0), sprms(g))
        f = s._letra([x for x in sprms(corridas[-1][2]) if x[0] != 0x0855], f0) if corridas else f0
        q = s._limpia(p)
        k = s._lista(p.get('_lfo', 0))
        r = Parrafo(s._clave(istd), q, f, c['partes'], (k, p.get('_niv', 0)) if k else None)
        if c['salto']: q['salto'], c['salto'] = True, False
        s._cierra(nivel)
        t = c['pila'][-1]
        t['bloques'] += [r, *c['aparte']]
        c['partes'], c['aparte'] = [], []
        if nivel and (ultimo == '\x07' or p.get('_celda')):
            s.celdas += 1
            if s.celdas > MAX_CELDAS: raise NoSeAbre('El documento tiene tablas demasiado grandes')
            t['celdas'].append(t['bloques'])
            t['bloques'] = []
        if ultimo == '\x0c' and b in s.secciones: c['salto'] = s.secciones[b]

    # ----- tablas -----
    def _cierra(s, n):
        pila = s.c['pila']
        while len(pila) - 1 > n:
            t = pila.pop()
            if t['celdas'] or t['bloques']: t['filas'].append((t['celdas'] + ([t['bloques']] if t['bloques'] else []), s._tap([])))
            x = unir_filas(t['filas'], s._vacio)
            if x: pila[-1]['bloques'].append(x)
        while len(pila) - 1 < n: pila.append({'bloques': [], 'celdas': [], 'filas': []})

    def _vacio(s): return Parrafo('Normal', s._limpia(s.estilo(0)[0]), dict(s.estilo(0)[1]))

    def _fila(s, nivel, cambios):
        s._cierra(nivel)
        t = s.c['pila'][-1]
        if t['bloques']: t['celdas'].append(t['bloques'])
        s.c['partes'] = []
        t['filas'].append((t['celdas'], s.intenta(lambda: s._tap(cambios), 'el formato de algunas tablas') or s._tap([])))
        t['celdas'], t['bloques'] = [], []

    @staticmethod
    def _tap(cambios):
        """Las propiedades de una fila, como las pide unir_filas."""
        r = {'left': 0, 'gaph': 108, 'jc': 'left', 'alto': 0, 'titulo': False, 'celdas': [], 'pad': {}, 'b': {}}
        l, fondos = r['celdas'], False
        mueve = 0
        for c, o in cambios:
            if c == 0xd608:
                n = o[2]
                xs = struct.unpack_from('<%dh' % (n + 1), o, 3)
                r['left'] = xs[0]
                l[:] = []
                i, previo = 3 + 2 * (n + 1), 0
                for k in range(n):
                    q = {'x': xs[k + 1], 'b': {}}
                    if i + 20 <= len(o):
                        g = u16(o, i)
                        h = g & 3
                        q['mrg'] = bool(h and previo and h != previo)
                        previo = (previo or h) if h else 0
                        q['vmrg'], q['v'] = g >> 5 & 3 == 1, ('top', 'center', 'bottom', 'top')[g >> 7 & 3]
                        for j, x in enumerate('tlbr'):
                            if u32(o, i + 4 + 4 * j) and u32(o, i + 4 + 4 * j) != 0xffffffff: q['b'][x] = brc80(o, i + 4 + 4 * j)
                    i += 20
                    l.append(q)
            elif c == 0x9602: r['gaph'] = abs(i16(o, 0))
            elif c == 0x9601: mueve = i16(o, 0)
            elif c in (0x5400, 0x548a): r['jc'] = {1: 'center', 2: 'right'}.get(u16(o, 0), 'left')
            elif c == 0x9407: r['alto'] = abs(i16(o, 0)) / 20
            elif c == 0x3404: r['titulo'] = o[0] != 0
            elif c == 0xd605 and len(o) > 24: r['b'] = {x: brc80(o, 1 + 4 * j) for j, x in enumerate('tlbrhv')}
            elif c == 0xd613 and len(o) > 48: r['b'] = {x: brc(o, 1 + 8 * j) for j, x in enumerate('tlbrhv')}
            elif c == 0xd609 and not fondos:
                for k in range(min((len(o) - 1) // 2, len(l))): l[k]['fondo'] = shd80(o, 1 + 2 * k)
            elif c in (0xd612, 0xd616, 0xd60c):
                fondos = True
                for k in range((len(o) - 1) // 10):
                    j = k + {0xd612: 0, 0xd616: 22, 0xd60c: 44}[c]
                    if j < len(l): l[j]['fondo'] = shd(o, 1 + 10 * k)
            elif c in (0xd62f, 0xd620) and len(o) >= (12 if c == 0xd62f else 8):
                for q in l[o[1]:o[2]]:
                    for j, x in enumerate('tlbr'):
                        if o[3] >> j & 1: q['b'][x] = brc(o, 4) if c == 0xd62f else brc80(o, 4)
            elif c == 0xd62b and len(o) > 2 and o[1] < len(l): l[o[1]]['vmrg'] = o[2] == 1
            elif c == 0xd62c and len(o) > 3:
                for q in l[o[1]:o[2]]: q['v'] = {1: 'center', 2: 'bottom'}.get(o[3], 'top')
            elif c in (0xd632, 0xd634) and len(o) > 6 and o[4] == 3:
                for q in [r] if c == 0xd634 else l[o[1]:o[2]]:
                    for j, x in enumerate('tlbr'):
                        if o[3] >> j & 1: q.setdefault('pad', {})[x] = u16(o, 5) / 20
            elif c == 0x5624:
                for q in l[o[0] + 1:o[1]]: q['mrg'] = True
        if mueve and l:
            mueve -= r['left'] + r['gaph']
            r['left'] += mueve
            for q in l: q['x'] += mueve
        return r

    # ----- texto con formato -----
    def corrida(s, a, b, f, cambios):
        c = s.c
        d = {x: o for x, o in cambios}
        if d.get(0x0800, b'\0')[0]: return                      # borrado con control de cambios
        especial = d.get(0x0855, b'\0')[0] != 0
        for m in TROZOS.finditer(s.texto, a, b):
            t, cp = m[0], m.start()
            for n in s._anclas(cp, m.end()): c['partes'].append(Ancla(n))
            k = t[0]
            if k == '\x13': c['campos'].append({'ins': '', 'url': '', 'oculto': True, 'res': False})
            elif k == '\x14' or k == '\x15': s._campo(k, f)
            elif c['campos'] and not c['campos'][-1]['res']: c['campos'][-1]['ins'] += t
            elif any(x['oculto'] for x in c['campos']): continue
            elif k == '\x0c': c['partes'].append(Salto())
            elif k == '\x0e': c['partes'].append(Salto('columna'))
            elif k == '\x0b': s._pon('\n', f)
            elif k == '\x1e': s._pon('\u2011', f)
            elif k == '\x1f': s._pon('\u00ad', f)
            elif k == '\x02' and c['notas']: s._nota(cp)
            elif k == '\x05' and c['notas']: s._comentario(cp)
            elif k == '\x01' and especial:
                if 0x6a03 in d and not d.get(0x0806, b'\0')[0]: s.intenta(lambda: s._foto(u32(d[0x6a03], 0)), 'algunas imágenes')
            elif k == '\x08' and especial: s.intenta(lambda: s._flota(cp), 'algunos dibujos')
            elif k == '\0' and especial: c['partes'].append(Campo('pagina', f))
            elif 0x6a09 in d and especial:
                x = chr(u16(d[0x6a09], 2))
                s._pon((SIMBOLOS.get(x) or (chr(ord(x) - 0xf000) if '\uf020' <= x <= '\uf0ff' else x)) * len(t), f)
            elif k > '\x1f' or k == '\t':
                n = next((x for x in cambios if x[0] == 0x4a4f), None)
                if n and u16(n[1], 0) < len(s.fuentes) and s.fuentes[u16(n[1], 0)][1]: t = ''.join(SIMBOLOS.get(chr(0xf000 + ord(x)) if x < '\u0100' else x,
                        x) for x in t)
                s._pon(t.encode('utf-16-le', 'surrogatepass').decode('utf-16-le', 'replace'), f)

    def _pon(s, t, f): agrega(s.c['partes'], t, f, next((x['url'] for x in reversed(s.c['campos']) if x['url']), ''))

    def _campo(s, k, f):
        l = s.c['campos']
        if not l: return
        x = l[-1]
        t = tipo_de_campo(x['ins'])
        if not x['res'] and t and not any(y['oculto'] for y in l[:-1]): s.c['partes'].append(Campo(t, f))
        if k == '\x14': x.update(res=True, oculto=bool(t), url=url_de_campo(x['ins']))
        else: l.pop()

    def _anclas(s, a, b):
        if s.c['base'] or not s.marcadores: return
        i = bisect_right(s.marcadores, (a, ''))
        while i < len(s.marcadores) and s.marcadores[i][0] < b:
            yield s.marcadores[i][1]
            i += 1

    def _nota(s, cp):
        for final, x in ((False, s.pies_n), (True, s.finales_n)):
            if cp in x and s.c['base'] == 0:
                n = Nota([], final)
                s.c['partes'].append(n)
                a, b = x[cp]
                n.bloques = sin_espacio(s.historia(a, b, a, False))

    def _comentario(s, cp):
        if cp not in s.comentarios or s.c['base']: return
        autor, a, b = s.comentarios[cp]
        s.c['partes'].append(Comentario(autor, '\n'.join(p.texto for p in s.historia(a, b, a, False) if isinstance(p, Parrafo)).strip()))

    def _subtextos(s, ref, txt, n, desde):
        """{posición de la llamada: (desde, hasta) de su texto}."""
        cps, d = s.plc(s.fib(ref), n)
        t = s.fib(txt)
        t = struct.unpack('<%dI' % (len(t) // 4), t[:len(t) // 4 * 4])
        s._datos_ref = d
        return {cp: (desde + t[i], desde + t[i + 1]) for i, cp in enumerate(cps[:len(d)]) if i + 1 < len(t) and t[i] <= t[i + 1] and desde
                + t[i + 1] <= len(s.texto)}

    # ----- imágenes -----
    @staticmethod
    def _registros(b, a=0, fin=None):
        """[(tipo, instancia, desde, hasta)] de los registros de OfficeArt seguidos."""
        fin = len(b) if fin is None else min(fin, len(b))
        r = []
        while a + 8 <= fin:
            v, t, n = struct.unpack_from('<HHI', b, a)
            if t < 0xf000: break
            r.append((t, v >> 4, a + 8, min(a + 8 + n, fin)))
            a += 8 + n
        return r

    @staticmethod
    def _opciones(b, x):
        """Propiedades de una forma: {número: valor o bytes}."""
        t, n, a, fin = x
        r, extra = {}, a + 6 * n
        for i in range(n):
            if a + 6 * i + 6 > fin: break
            k, v = u16(b, a + 6 * i), u32(b, a + 6 * i + 2)
            if k & 0x8000:
                r[k & 0x3fff] = b[extra:min(extra + v, fin)]
                extra += v
            else: r[k & 0x3fff] = v
        return r

    def _blip(s, b, x, w=0, h=0):
        """Los datos de una imagen de OfficeArt, listos para guardar, o b''."""
        t, inst, a, fin = x
        if t == 0xf007:                                   # la entrada del almacén: la imagen va dentro o en otro lugar
            if a + 36 > fin: return b''
            dentro = s._registros(b, a + 36 + b[a + 33], fin)
            if dentro: return s._blip(b, dentro[0], w, h)
            r = s._registros(s.w, u32(b, a + 28), min(u32(b, a + 28) + u32(b, a + 20) + 8, len(s.w))) if u32(b, a + 28) < len(s.w) else []
            return s._blip(s.w, r[0], w, h) if r and r[0][0] != 0xf007 else b''
        a += 32 if inst & 1 else 16
        if t in (0xf01a, 0xf01b, 0xf01c):
            comp = b[a + 32]
            d = b[a + 34:fin]
            if comp == 0: d = zlib.decompressobj().decompress(d, MAX_IMAGEN)
            return wmf_con_medida(d, w or 72, h or 72) if t == 0xf01b else d if t == 0xf01a else b''
        d = b[a + 1:fin]
        return dib_a_png(d) if t == 0xf01f else d

    def _pone(s, d, w, h, op, lugar=None):
        if not tipo_imagen(d):
            s.doc.pierde('algunas imágenes')
            return
        r = [op.get(k, 0) if isinstance(op.get(k, 0), int) else 0 for k in (258, 256, 259, 257)]
        r = [(x - (1 << 32) if x >> 31 else x) / 65536 for x in r]
        if any(x > 0 for x in r): d = recortar(d, *(max(x, 0) for x in r))
        if w <= 0 or h <= 0: w, h = puntos_de(d)
        alt = op.get(897, b'')
        alt = limpio(alt.decode('utf-16-le', 'replace').rstrip('\0')) if isinstance(alt, bytes) else ''
        s.c['partes'].append(Imagen(d, w or 72, h or 72, alt, lugar, next((x['url'] for x in reversed(s.c['campos']) if x['url']), '')))

    def _foto(s, fc):
        """Una imagen en el renglón: un PICF en el flujo Data."""
        b = s.data
        if fc + 68 > len(b): return s.doc.pierde('algunas imágenes')
        n, cab, mm = u32(b, fc), u16(b, fc + 4), u16(b, fc + 6)
        fin = min(fc + n, len(b))
        w, h = i16(b, fc + 28) * u16(b, fc + 32) / 20000, i16(b, fc + 30) * u16(b, fc + 34) / 20000
        a = fc + cab
        if mm == 102: a += 1 + b[a]
        if mm not in (100, 102): return s._pone(wmf_con_medida(b[a:fin], abs(w) or 72, abs(h) or 72), abs(w), abs(h), {})
        op, blip = {}, None
        for x in s._registros(b, a, fin):
            if x[0] == 0xf004:
                for y in s._registros(b, x[2], x[3]):
                    if y[0] in (0xf00b, 0xf122): op.update(s._opciones(b, y))
            elif blip is None and (x[0] == 0xf007 or 0xf018 <= x[0] <= 0xf117): blip = x
        if blip is None: return s.doc.pierde('los dibujos y las formas')
        s._pone(s._blip(b, blip, abs(w), abs(h)), abs(w), abs(h), op)

    def _dibujos(s):
        """El almacén de imágenes y las formas del documento, por su número."""
        b, s.formas, s.almacen = s.fib(DGG), {}, []
        l = s._registros(b)
        if not l or l[0][0] != 0xf000: return
        for x in s._registros(b, l[0][2], l[0][3]):
            if x[0] == 0xf001: s.almacen = s._registros(b, x[2], x[3])
        a = l[0][3]
        while a + 9 < len(b):
            l = s._registros(b, a + 1)[:1]
            if not l: break
            pila = l
            while pila:
                x = pila.pop()
                if x[0] == 0xf004:
                    op, n = {}, None
                    for y in s._registros(b, x[2], x[3]):
                        if y[0] == 0xf00a: n = u32(b, y[2])
                        elif y[0] in (0xf00b, 0xf121, 0xf122): op.update(s._opciones(b, y))
                    s.formas[n] = [op]
                elif x[0] == 0xf003:                      # grupo: la primera forma lo representa
                    dentro = len(s.formas)
                    hijos = s._registros(b, x[2], x[3])
                    ids = []
                    for y in hijos:
                        if y[0] == 0xf004: ids += [u32(b, z[2]) for z in s._registros(b, y[2], y[3]) if z[0] == 0xf00a]
                    if ids and dentro >= 0: s.grupos[ids[0]] = ids[1:]
                    pila += hijos
                elif x[0] == 0xf002: pila += s._registros(b, x[2], x[3])
            a = l[0][3]

    def _flota(s, cp):
        """Un dibujo que flota: imagen, cuadro de texto u otra forma."""
        pies = s.enc <= s.c['base'] < s.enc_fin if s.c['base'] else False
        d = (s.spa_hdr if pies else s.spa).get(cp - (s.enc if pies else 0))
        if d is None: return
        n, (x0, y0, x1, y1), g = u32(d, 0), struct.unpack_from('<4i', d, 4), u16(d, 20)
        ops = [o for i in [n, *s.grupos.get(n, [])] for o in s.formas.get(i, [])]
        hizo = False
        for op in ops:
            pib = op.get(260)
            if isinstance(pib, int) and 0 < pib <= len(s.almacen):
                w, h = (x1 - x0) / 20, (y1 - y0) / 20
                num = lambda k, o=0: op[k] if isinstance(op.get(k), int) else o
                rh = {0: 'margin', 1: 'page', 2: 'column', 3: 'character'}.get(num(912, (g >> 1 & 3)), 'column')
                rv = {0: 'margin', 1: 'page', 2: 'paragraph', 3: 'line'}.get(num(914, (g >> 3 & 3)), 'paragraph')
                lugar = {'h': (rh, x0 / 20, {1: 'left', 2: 'center', 3: 'right'}.get(num(911), '')),
                         'v': (rv, y0 / 20, {1: 'top', 2: 'center', 3: 'bottom'}.get(num(913), '')), 'detras': bool(g >> 14 & 1)}
                if len(ops) > 1: lugar = None                   # las de un grupo quedan en el renglón, a su tamaño natural
                s._pone(s._blip(s.fib(DGG), s.almacen[pib - 1], w, h), *((w, h) if lugar else (0, 0)), op, lugar)
                hizo = True
            tx = op.get(128)
            k = (tx >> 16) - 1 if isinstance(tx, int) else -1
            if not pies and 0 <= k < len(s.cuadros):
                a, b = s.cuadros[k]
                c = s.c
                c['aparte'] += [x for x in s.historia(a, b, a, False) if not isinstance(x, Parrafo) or x.partes]
                s.doc.pierde('los cuadros de texto: su texto queda como párrafos')
                hizo = True
        if not hizo: s.doc.pierde('los dibujos y las formas')

    # ----- hoja -----
    def _secciones(s):
        """Lee el tamaño y los márgenes; s.secciones dice, donde termina cada sección, si la siguiente empieza otra hoja."""
        cps, seds = s.plc(s.fib(SED), 12)
        props = []
        for x in seds:
            fc = i32(x, 2)
            r = {'w': 612.0, 'h': 792.0, 'izq': 90.0, 'der': 90.0, 'arriba': 72.0, 'abajo': 72.0, 'enc': 36.0, 'pie': 36.0, 'columnas': 1, 'bkc': 2,
                 'primera': False}
            if 0 <= fc < len(s.w) - 2:
                for c, o in sprms(s.w[fc + 2:fc + 2 + u16(s.w, fc)]):
                    k = {0xb01f: 'w', 0xb020: 'h', 0xb021: 'izq', 0xb022: 'der', 0x9023: 'arriba', 0x9024: 'abajo', 0xb017: 'enc', 0xb018: 'pie'}.get(c)
                    if k: r[k] = abs(i16(o, 0)) / 20
                    elif c == 0x500b: r['columnas'] = min(u16(o, 0) + 1, 9)
                    elif c == 0x3009: r['bkc'] = o[0]
                    elif c == 0x300a: r['primera'] = o[0] != 0
            props.append(r)
        s.secciones = {cps[i + 1]: props[i + 1]['bkc'] != 0 if i + 1 < len(props) else False for i in range(len(props))}
        if not props: return False
        h = s.doc.hoja
        for k in ('w', 'h', 'izq', 'der', 'arriba', 'abajo', 'enc', 'pie', 'columnas'): setattr(h, k, props[0][k])
        if any((x['w'], x['h']) != (h.w, h.h) for x in props): s.doc.pierde('el tamaño distinto de algunas páginas: todas quedan como las primeras')
        return props[0]['primera']

    def _encabezados(s, primera):
        b = s.fib(HDD)
        t = struct.unpack('<%dI' % (len(b) // 4), b[:len(b) // 4 * 4])
        dop = s.fib(DOP)
        pares = bool(dop and dop[0] & 1)
        zonas = ((s.doc.encabezados, 'pares'), (s.doc.encabezados, 'normal'), (s.doc.pies, 'pares'), (s.doc.pies, 'normal'), (s.doc.encabezados, 'primera'),
                 (s.doc.pies, 'primera'))
        for k, (d, n) in enumerate(zonas):
            if 6 + k + 1 >= len(t) or n == 'pares' and not pares or n == 'primera' and not primera: continue
            a, b = t[6 + k], t[7 + k]
            if b - a > 1 and s.enc + b <= s.enc_fin: d[n] = s.historia(s.enc + a, s.enc + b - 1, s.enc + a, False)       # sobra el párrafo que la cierra
            elif n != 'normal': d[n] = []
        for a, b in list(zip(t[12:], t[13:]))[:6 * (len(s.secciones) - 1)]:
            if b - a > 1:
                s.doc.pierde('los encabezados y pies distintos de cada sección: se usan los de la primera')
                break

    # ----- todo -----
    def todo(s):
        doc = s.doc
        doc.idioma = IDIOMA.get(u16(s.w, 6), '')
        if s.viejo: return s._texto_viejo()
        s.t = s.ole.leer('1Table' if s.marcas & 0x200 else '0Table')
        s.data = s.ole.leer('Data')
        if not s.t: raise NoSeAbre('El archivo está dañado')
        s._piezas(s.fib(CLX))
        s.inicios = [p[0] for p in s.piezas]
        ccp = [max(i32(s.w, 0x4c + 4 * k), 0) for k in range(8)]          # cuerpo, notas, encabezados, -, comentarios, notas al final, cuadros, cuadros de encabezado
        desde = [sum(ccp[:k]) for k in range(9)]
        if desde[1] > len(s.texto): raise NoSeAbre('El archivo está dañado')
        s.enc, s.enc_fin = desde[2], desde[3]
        vacio = [], []
        s.fuentes, s.stds, s.hechos, s.ftc, s.lsts, s.lfos, s.formas, s.almacen, s.grupos = [], {}, {}, 0, {}, [], {}, [], {}
        s.chpx = s.intenta(lambda: s._fkps(CHPX, False), 'el formato del texto', vacio)
        s.papx = s.intenta(lambda: s._fkps(PAPX, True), 'el formato de los párrafos', vacio)
        s.intenta(s._fuentes, 'los tipos de letra')
        s.intenta(s._estilos, 'los estilos')
        s.intenta(s._listas, 'las listas')
        s.hechos = {}
        s.intenta(s._dibujos, 'los dibujos')
        s.secciones = {}
        primera = s.intenta(s._secciones, 'el tamaño de la página')
        s.pies_n = s.intenta(lambda: s._subtextos(FND_REF, FND_TXT, 2, desde[1]), 'las notas al pie', {})
        s.finales_n = s.intenta(lambda: s._subtextos(END_REF, END_TXT, 2, desde[5]), 'las notas al final', {})
        s.comentarios = s.intenta(lambda: s._comentarios(desde[4]), 'los comentarios', {})
        s.spa = s.intenta(lambda: dict(zip(*s.plc(s.fib(SPA), 26))), 'los dibujos', {})
        s.spa_hdr = s.intenta(lambda: dict(zip(*s.plc(s.fib(SPA_HDR), 26))), 'los dibujos', {})
        s.marcadores = s.intenta(s._marcadores, 'los marcadores', [])
        cps, _ = s.plc(s.fib(TXBX), 22)
        s.cuadros = [(desde[6] + a, desde[6] + b) for a, b in zip(cps, cps[1:]) if a <= b and desde[6] + b <= min(desde[7], len(s.texto))]
        p, f = s.estilo(0)
        doc.estilos['Normal'] = Estilo('Normal', s._limpia(p), dict(f))
        doc.bloques = s.historia(0, desde[1], 0)
        s._padres()
        s.intenta(lambda: s._encabezados(primera), 'los encabezados y pies')
        if s.ole.flujos.get('objectpool'): doc.pierde('los objetos incrustados: queda su imagen, si la traen')
        if 'macros' in s.ole.flujos: doc.pierde('las macros')
        return numerar(doc)

    def _padres(s):
        """Una lista que empieza por un nivel de adentro ya cuenta como puesto el de afuera (así las guarda LibreOffice)."""
        vistas = set()
        for p in parrafos(s.doc.bloques):
            if not p.lista or p.lista[0] in vistas: continue
            l = s.doc.listas[p.lista[0]]
            vistas.add(p.lista[0])
            if p.lista[1] and not l.inicios and not any(s.doc.listas[k].grupo == l.grupo for k in vistas - {p.lista[0]}): l.inicios = {0: l.niveles[0].inicio
                    + 1}

    def _comentarios(s, desde):
        x = s._subtextos(AND_REF, AND_TXT, 30, desde)
        cps, d = s.plc(s.fib(AND_REF), 30)
        b, i, autores = s.fib(AUTORES), 0, []
        while i + 2 <= len(b):
            n = u16(b, i)
            autores.append(limpio(b[i + 2:i + 2 + 2 * n].decode('utf-16-le', 'replace')))
            i += 2 + 2 * n
        return {cp: (autores[u16(d[k], 20)] if u16(d[k], 20) < len(autores) else '', *x[cp]) for k, cp in enumerate(cps[:len(d)]) if cp in x}

    def _marcadores(s):
        b, r = s.fib(BKMK), []
        if len(b) < 6: return []
        i, nombres = 6, []
        for _ in range(u16(b, 2)):
            n = u16(b, i)
            nombres.append(limpio(b[i + 2:i + 2 + 2 * n].decode('utf-16-le', 'replace')))
            i += 2 + 2 * n + u16(b, 4)
        cps, d = s.plc(s.fib(BKF), 4)
        return sorted((cp, n) for cp, n in zip(cps[:len(d)], nombres) if n and n != '_GoBack')

    def _texto_viejo(s):
        """Word 6 y 95: solo el texto, con sus párrafos."""
        w = s.w
        n = u32(w, 0x34)
        if s.marcas & 4:
            fc, lcb = struct.unpack_from('<II', w, 0x160)
            s._piezas(w[fc:fc + lcb])
            t = s.texto[:n]
        else: t = s._letras(w[u32(w, 0x18):u32(w, 0x18) + n], 1)
        if n and not t: raise NoSeAbre('El archivo está dañado')
        t = re.sub('\x13[^\x13\x14\x15]*(\x14|(?=\x15))|\x15', '', t)
        t = t.replace('\x07\x07', '\r').replace('\x07', '\t').replace('\x0b', '\n').replace('\x1e', '\u2011').replace('\x1f', '\u00ad')
        f = {**LETRA, 'sz': 11.0, 'fuente': 'Arial'}
        s.doc.estilos['Normal'] = Estilo('Normal', dict(PARRAFO), f)
        for l in re.split('\r', t[:-1] if t.endswith('\r') else t):
            p = Parrafo('Normal', dict(PARRAFO), dict(f))
            for i, x in enumerate(l.split('\x0c')):
                if i: p.partes.append(Salto())
                agrega(p.partes, x, f)
            s.doc.bloques.append(p)
        s.doc.pierde('el formato, las tablas y las imágenes: es de Word 6 o 95 y solo se lee su texto')
        return numerar(s.doc)


FIN_PARRAFO = re.compile('[\r\x07\x0c]')
TROZOS = re.compile('[\0-\x08\x0b-\x1f]|[^\0-\x08\x0b-\x1f]+')
CP1252 = {i: bytes([i]).decode('cp1252', 'ignore') or chr(i) for i in range(0x80, 0xa0)}


def leer(datos):
    """Los bytes de un .doc -> Doc."""
    return _Lector(datos).todo()
