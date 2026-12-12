"""Revisión ortográfica con Enchant (la misma que usa el editor de Debian), por ctypes."""
import ctypes as C, re
import sistema
PALABRA = re.compile(r"[^\W\d_]+(?:['’][^\W\d_]+)*")


class Corrector:
    def __init__(s, *idiomas):
        s.e, s.ds, s.cache = None, [], {}
        e = None
        for n in sistema.enchant():
            try: e = C.CDLL(n); break
            except OSError: pass
        if not e: return
        P, T, N = C.c_void_p, C.c_char_p, C.c_ssize_t
        for n, r, a in (('broker_init', P, []), ('broker_request_dict', P, [P, T]), ('dict_check', C.c_int, [P, T, N]), ('dict_suggest', C.POINTER(P), [P, T, N, C.POINTER(C.c_size_t)]), ('dict_free_string_list', None, [P, C.POINTER(P)]), ('dict_add', None, [P, T, N]), ('dict_add_to_session', None, [P, T, N])):
            f = getattr(e, 'enchant_' + n); f.restype, f.argtypes = r, a
        s.e, s.b = e, e.enchant_broker_init(); vistos = set()
        for i in idiomas:
            for j in (i, i[:2]):
                d = e.enchant_broker_request_dict(s.b, j.encode()) if j and j not in vistos else None; vistos.add(j)
                if d: s.ds.append(d); break

    def bien(s, p):
        """Una palabra vale si está en cualquiera de los idiomas (el del equipo o el del documento)."""
        if p not in s.cache: b = p.replace('’', "'").encode(); s.cache[p] = not s.ds or len(p) < 2 or p.isupper() or any(s.e.enchant_dict_check(d, b, len(b)) == 0 for d in s.ds)
        return s.cache[p]

    def sugerir(s, p, n=5):
        r = []; b = p.encode()
        for d in s.ds:
            k = C.c_size_t(); l = s.e.enchant_dict_suggest(d, b, len(b), C.byref(k))
            if l: r.append([C.string_at(l[i]).decode() for i in range(k.value)]); s.e.enchant_dict_free_string_list(d, l)
        r = [x[i] for i in range(max(map(len, r), default=0)) for x in r if i < len(x)]      # una de cada idioma, por turnos
        return list(dict.fromkeys(r))[:n]

    def aceptar(s, p, siempre=False):
        b = p.encode(); s.cache[p] = True
        if s.ds: (s.e.enchant_dict_add if siempre else s.e.enchant_dict_add_to_session)(s.ds[0], b, len(b))


def del_equipo(): return sistema.idioma()
