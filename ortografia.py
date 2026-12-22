"""Revisión ortográfica con Enchant (la misma que usa el editor de Debian), por ctypes."""
import ctypes as C, re
import sistema
PALABRA = re.compile(r"[^\W\d_]+(?:['’][^\W\d_]+)*")
ORILLAS = ' \t\n¿?¡!"\'“”‘’«»()[]{}<>.,;:…—–-*/'      # signos que rodean a una palabra sin ser parte de ella
RARO = re.compile(r'[\d_@\\=]|://|^www\.|[^\W\d_]\.[^\W\d_]|[^\W\d_A-ZÁÉÍÓÚÜÑ][A-ZÁÉÍÓÚÜÑ]')
# Palabras muy comunes de cada idioma: bastan para saber en cuál está escrito un párrafo.
COMUNES = {
    'es': 'el la los las un una unos unas de del al y e en con por para que se su sus es son como pero más muy lo le les no este esta '
          'estos estas está están ser hay ha fue ya si sin sobre entre también cuando porque nos mi tu yo hoy todo todos',
    'en': 'the of and is are was were to in that for with this these it you be been not on at by from as an or we have has had will '
          'can they their our your but which there what when i he she his her my me do does',
    'fr': 'le la les un une des du de et est sont en dans pour par que qui au aux ce cette il elle nous vous je ne pas plus sur avec se sa son ses',
    'pt': 'o a os as um uma de do da dos das no na nos nas e é em com por para que se seu sua não mais ao são como mas foi ele ela você muito também',
}
COMUNES = {k: frozenset(v.split()) for k, v in COMUNES.items()}
NOMBRES = {'es': 'español', 'en': 'inglés', 'fr': 'francés', 'pt': 'portugués', 'de': 'alemán', 'it': 'italiano', 'ca': 'catalán'}
_agregadas = set()          # lo que se agregó al diccionario en esta sesión vale para todos los archivos abiertos


def sin_acentos(t): return t.translate(str.maketrans('áéíóúüÁÉÍÓÚÜ', 'aeiouuAEIOUU'))


def token_raro(t):
    """Direcciones, correos, nombres de archivo, código y claves: nada de eso se revisa."""
    return bool(RARO.search(t))


def palabras(t):
    """(inicio, fin, palabra) de lo que sí es texto para revisar."""
    for m in re.finditer(r'[^\s\ufffc]+', t):
        nucleo = m[0].strip(ORILLAS)
        if not nucleo or token_raro(nucleo): continue
        for p in PALABRA.finditer(t, m.start(), m.end()): yield p.start(), p.end(), p[0]


def puntos_idioma(t):
    """Cuántas palabras comunes de cada idioma hay en el texto."""
    ps = [p.lower() for p in PALABRA.findall(t[:20000])]
    return {k: sum(p in v for p in ps) for k, v in COMUNES.items()}


def idioma_de(t):
    """'es', 'en', 'fr' o 'pt' si el texto lo deja claro; si no, None."""
    n = sorted(((v, k) for k, v in puntos_idioma(t).items()), reverse=True)
    return n[0][1] if n[0][0] >= 2 and n[0][0] > n[1][0] else None


class Corrector:
    """Revisa con los diccionarios de los idiomas pedidos. Si falta el del idioma en que está escrito el texto, no marca nada."""
    def __init__(s, *idiomas):
        s.e, s.ds, s.cache = None, [], {}
        s.pedidos, s.faltan, s.general, s._vistos = [], set(), None, set()
        e = None
        for n in sistema.enchant():
            try: e = C.CDLL(n); break
            except OSError: pass
        if e:
            P, T, N = C.c_void_p, C.c_char_p, C.c_ssize_t
            for n, r, a in (('broker_init', P, []), ('broker_request_dict', P, [P, T]), ('dict_check', C.c_int, [P, T, N]), ('dict_suggest', C.POINTER(P), [P, T, N, C.POINTER(C.c_size_t)]), ('dict_free_string_list', None, [P, C.POINTER(P)]), ('dict_add', None, [P, T, N]), ('dict_add_to_session', None, [P, T, N])):
                f = getattr(e, 'enchant_' + n); f.restype, f.argtypes = r, a
            s.e, s.b = e, e.enchant_broker_init()
        for i in idiomas: s.agregar(i)

    def agregar(s, i):
        """Pide el diccionario de otro idioma ('es_MX' o 'es')."""
        if not i: return
        corto = i[:2].lower()
        if corto not in s.pedidos: s.pedidos.append(corto); s.faltan.add(corto)
        for j in (i, corto):
            d = s._abrir(j) if s.e and j not in s._vistos else None
            s._vistos.add(j)
            if d: s.ds.append(d); s.faltan.discard(corto); s.cache.clear(); break

    def _abrir(s, codigo): return s.e.enchant_broker_request_dict(s.b, codigo.encode())

    def mirar(s, texto):
        """Recuerda en qué idioma está escrito el archivo, para los párrafos demasiado cortos para saberlo."""
        s.general = idioma_de(texto) or s.general

    def _idioma(s, texto):
        i = idioma_de(texto) or s.general
        if i and i not in s.pedidos: s.agregar(i)
        return i

    def revisable(s, texto=''):
        """Si está el diccionario del idioma de este texto. Sin él, todo saldría como error."""
        i = s._idioma(texto)
        if i: return i not in s.faltan
        return bool(s.ds) and s.pedidos[0] not in s.faltan and 'es' not in s.faltan

    def falta(s, texto=''):
        """Idioma del diccionario que hace falta para revisar este texto, o None."""
        if s.revisable(texto): return None
        i = s._idioma(texto)
        return i if i else 'es' if 'es' in s.faltan else s.pedidos[0] if s.pedidos else 'es'

    def espanol(s): return 'es' in s.pedidos

    def bien(s, p):
        """Una palabra vale si está en cualquiera de los idiomas (el del equipo o el del documento)."""
        if p in _agregadas: return True
        if p not in s.cache: b = p.replace('’', "'").encode(); s.cache[p] = not s.ds or len(p) < 2 or p.isupper() or any(s.e.enchant_dict_check(d, b, len(b)) == 0 for d in s.ds)
        return s.cache[p]

    def errores(s, t):
        """[(inicio, fin, palabra)] de las palabras mal escritas de un párrafo."""
        return [x for x in palabras(t) if not s.bien(x[2])] if t.strip() and s.revisable(t) else []

    def sugerir(s, p, n=5):
        r = []; b = p.encode()
        for d in s.ds:
            k = C.c_size_t(); l = s.e.enchant_dict_suggest(d, b, len(b), C.byref(k))
            if l: r.append([C.string_at(l[i]).decode() for i in range(k.value)]); s.e.enchant_dict_free_string_list(d, l)
        r = [x[i] for i in range(max(map(len, r), default=0)) for x in r if i < len(x)]      # una de cada idioma, por turnos
        import correccion
        segura = correccion.de_lista(p)
        return list(dict.fromkeys(([segura] if segura else []) + r))[:n]

    def aceptar(s, p, siempre=False):
        b = p.encode(); s.cache[p] = True
        if siempre: _agregadas.add(p)
        if s.ds: (s.e.enchant_dict_add if siempre else s.e.enchant_dict_add_to_session)(s.ds[0], b, len(b))


def del_equipo(): return sistema.idioma()


def mensaje_falta(i): return 'Para revisar la ortografía en %s: %s' % (NOMBRES.get(i, '«%s»' % i), sistema.instalar_diccionario(i))
