"""Hojas separadas: reparte los párrafos en páginas como Word y dibuja cada hoja con su membrete.
Un párrafo que no cabe pasa entero a la hoja siguiente; una tabla o imagen más alta que la hoja la alarga."""
import re
from comun import *
import encabezado as E
import notas as N

HUECO = 28            # espacio entre hojas
PX = 96 / 1440


class Paginas:
    def __init__(s, pag): s.p, s.hojas, s.notas, s._id, s.pool = pag, [], [], 0, {}

    def area(s): g = s.p.hoja_px; return (g['h'] - g['top'] - g['bottom']) * s.p.escala

    def pedir(s):
        """Vuelve a repartir cuando GTK termine de acomodar el texto."""
        if not s._id: s._id = GLib.timeout_add(60, s._toca)
    def _toca(s): s._id = 0; s.calcular(); return False

    def _espacio(s, propio, extra):
        """Etiqueta que deja `extra` pixeles encima de un párrafo, además de su espacio propio. No se guarda ni se deshace."""
        k = (propio, extra)
        if k not in s.pool: t = s.p.b.create_tag(None); t.props.pixels_above_lines = propio + extra; t.hoja = k; s.pool[k] = t
        return s.pool[k]

    def _lineas(s, t):
        """Números de los párrafos que tienen la etiqueta t."""
        r, i = set(), s.p.b.get_start_iter()
        while i.has_tag(t) or i.forward_to_tag_toggle(t):
            a = i.get_line(); i.forward_to_tag_toggle(t); r.update(range(a, i.get_line() + (0 if i.starts_line() else 1)))
        return r

    def _saltos(s):
        """(párrafos tras los que empieza hoja, párrafos que empiezan hoja)."""
        tras, antes = set(), set()
        for t in list(s.p.tags.values()):
            if t.clase == 'K' and getattr(t.obj, 'etiqueta', '') == 'Salto de página': tras |= s._lineas(t)
            elif t.clase == 'P' and '<w:sectPr' in t.clave and 'w:val="continuous"' not in t.clave: tras |= s._lineas(t)
            elif t.clase == 'P' and '<w:pageBreakBefore' in t.clave and not re.search(r'<w:pageBreakBefore w:val="(0|false|off)"', t.clave): antes |= s._lineas(t)
        return tras, antes

    def _llamadas(s):
        """{párrafo: [(número, id)]} de las llamadas a nota al pie; de paso les pone su número en orden."""
        p = s.p; todas, r = [], {}
        for t in list(p.tags.values()):
            if t.clase != 'K' or t.obj.tipo != 'ficha' or N.ident(t.obj) is None: continue
            it = p.b.get_start_iter()
            while it.has_tag(t) or it.forward_to_tag_toggle(t): todas.append((it.get_offset(), it.get_line(), N.ident(t.obj), it.get_paintable())); it.forward_to_tag_toggle(t)
        for k, (_, linea, i, f) in enumerate(sorted(todas, key=lambda x: x[0]), 1):
            r.setdefault(linea, []).append((k, i))
            if hasattr(f, 'poner'): f.poner(str(k))
        return r

    def _capa_nota(s, n, i):
        """Texto de una nota al pie, más chico y al ancho del texto."""
        p = s.p; z = p.escala; l = p.v.create_pango_layout('%d  %s' % (n, p.notas_txt.get(i, ''))); f = p.v.get_pango_context().get_font_description().copy()
        f.set_size(int(9 * z * Pango.SCALE)); l.set_font_description(f); l.set_wrap(Pango.WrapMode.WORD_CHAR); l.set_width(int(p.ancho_util() * z * Pango.SCALE)); return l

    def calcular(s):
        p = s.p; b, v, z, g = p.b, p.v, p.escala, p.hoja_px; area = s.area(); salto = (g['top'] + g['bottom']) * z + HUECO; raya = 14 * z
        tras, antes = s._saltos(); llamadas = s._llamadas(); hojas, notas, quiero, tenia = [], [[]], {}, {}; arriba = y = pie = 0; forzar = False; it = b.get_start_iter(); n = 0
        while True:
            P, S = p.tag_de(it, 'P'), next((t for t in it.get_tags() if hasattr(t, 'hoja')), None)
            propio = int(P.efectivo.get('before', 0) * PX * z) if P else 0; h = v.get_line_yrange(it)[1]
            if S: tenia[n] = S; h += propio - S.props.pixels_above_lines      # alto sin el espacio que ya le pusimos
            ns = llamadas.get(n, []); hn = sum(s._capa_nota(k, i).get_pixel_size()[1] + 2 for k, i in ns)
            def nuevas(): return hn + (raya if ns and not notas[-1] else 0)      # la rayita va con la primera nota de la hoja
            if y > arriba and (forzar or n in antes or y + h + pie + nuevas() > arriba + area):      # las notas al pie quitan lugar al texto de su hoja
                alto = max(area, y - arriba); e = int(round(arriba + alto + salto - y))
                hojas.append((arriba, alto)); notas.append([]); y += e; arriba = y; pie = 0
                if e > 0: quiero[n] = (propio, e)
            y += h; forzar = n in tras; n += 1; pie += nuevas(); notas[-1].extend(ns)
            if not it.forward_line(): break
        hojas.append((arriba, max(area, y - arriba)))
        cambio = hojas != s.hojas
        for n in set(tenia) | set(quiero):
            k, t = quiero.get(n), tenia.get(n)
            if t is not None and t.hoja == k: continue
            a = b.get_iter_at_line(n)[1]; f = a.copy(); f.forward_line(); cambio = True
            if t is not None: b.remove_tag(t, a, f)
            if k: b.apply_tag(s._espacio(*k), a, f)
        s.hojas, s.notas = hojas, notas; p._pie(); v.queue_draw(); p.rv.queue_draw()
        if not cambio and p.al_paginar: f, p.al_paginar = p.al_paginar, None; GLib.idle_add(lambda: f() and False)      # ya quedó quieto

    def numero(s, it):
        """Número de la hoja donde está el iter."""
        y = s.p.v.get_iter_location(it).y; return 1 + max((k for k, (a, _) in enumerate(s.hojas) if a <= y + 1), default=0)      # donde empieza el texto, no el espacio de arriba

    def actual(s):
        """(arriba, alto) de la hoja donde está el cursor."""
        y = s.p.v.get_line_yrange(s.p.b.get_iter_at_mark(s.p.b.get_insert()))[0]
        return next((h for h in reversed(s.hojas) if h[0] <= y), s.hojas[0] if s.hojas else (0, s.area()))

    def dibujar(s, sn, r):
        """Cada hoja visible: papel, membrete detrás del texto y borde."""
        p = s.p; g, z = p.hoja_px, p.escala; borde = p.v.get_color(); borde.alpha = .16; fondo = rgba('2A2A2E' if oscuro() else p.doc.color_pagina() or 'FFFFFF')
        for k, (a, h) in enumerate(s.hojas or [(0, p.alto_texto())]):
            c = Graphene.Rect().init(.5, a - g['top'] * z, p.v.get_width() - 1, h + (g['top'] + g['bottom']) * z)
            if c.get_y() > r.y + r.height or c.get_y() + c.get_height() < r.y: continue
            q = Gsk.RoundedRect(); q.init_from_rect(c, 0); sn.append_color(fondo, c); sn.push_clip(c)
            for t, x, y, w, alto in (p.membrete1 if k == 0 else p.membrete): sn.append_texture(t, Graphene.Rect().init(x * z, c.get_y() + y * z, w * z, alto * z))
            arriba, abajo = p.distancias
            if k == 0 and p.doc.columnas() > 1:      # en pantalla el texto va en una columna; se avisa
                l = p.v.create_pango_layout('%d columnas: se ven al imprimir o exportar a PDF' % p.doc.columnas()); f = p.v.get_pango_context().get_font_description().copy(); f.set_size(int(8 * z * Pango.SCALE)); l.set_font_description(f)
                aviso = p.v.get_color(); aviso.alpha = .45; sn.save(); sn.translate(Graphene.Point().init(g['left'] * z, c.get_y() + 10 * z)); sn.append_layout(l, aviso); sn.restore()
            s._rotulos(sn, p.hf[('header', k == 0)], c.get_y() + arriba * z, False, k + 1); s._rotulos(sn, p.hf[('footer', k == 0)], c.get_y() + c.get_height() - abajo * z, True, k + 1)
            if k < len(s.notas) and s.notas[k]:      # notas al pie: rayita y texto al fondo del texto de la hoja
                capas = [s._capa_nota(n, i) for n, i in s.notas[k]]; y = a + h - sum(l.get_pixel_size()[1] + 2 for l in capas); tinta = p.v.get_color(); tinta.alpha = .85
                sn.append_color(borde, Graphene.Rect().init(g['left'] * z, y - 8 * z, p.ancho_util() * z / 3, 1))
                for l in capas: sn.save(); sn.translate(Graphene.Point().init(g['left'] * z, y)); sn.append_layout(l, tinta); sn.restore(); y += l.get_pixel_size()[1] + 2
            sn.pop(); sn.append_border(q, [1] * 4, [borde] * 4)

    def _rotulos(s, sn, ls, y, hacia_arriba, n):
        """Encabezado (desde y hacia abajo) o pie (desde y hacia arriba), en gris como Word mientras se edita el cuerpo.
        Cada tabulador manda lo que sigue al centro y luego a la derecha."""
        if not ls: return
        p = s.p; z = p.escala; g = p.hoja_px; izq, ancho = g['left'] * z, (g['w'] - g['left'] - g['right']) * z; color = p.v.get_color(); color.alpha = .55; hechas = []
        for t, jc, ppr, rpr in ls:
            e = {**p.doc.estilos.parrafo(ppr), **p.doc.estilos.corrida(rpr)}; f = Pango.FontDescription.from_string(familia(e.get('fuente'), p.familias) or 'Sans')
            f.set_size(int(e.get('sz', 11) * z * Pango.SCALE)); f.set_weight(Pango.Weight.BOLD if e.get('b') else Pango.Weight.NORMAL); f.set_style(Pango.Style.ITALIC if e.get('i') else Pango.Style.NORMAL); trozos = []
            for x in E.poner(t, n, len(s.hojas)).split('\t'): l = p.v.create_pango_layout(x); l.set_font_description(f); trozos.append(l)
            hechas.append((trozos, jc, max(l.get_pixel_size()[1] for l in trozos)))
        if hacia_arriba: y -= sum(h for *_, h in hechas)
        for trozos, jc, h in hechas:
            lugares = [{'center': 'c', 'right': 'd', 'end': 'd'}.get(jc, 'i')] if len(trozos) == 1 else ['i', 'c'] + ['d'] * (len(trozos) - 2)
            for l, a in zip(trozos, lugares):
                w = l.get_pixel_size()[0]; sn.save(); sn.translate(Graphene.Point().init({'i': izq, 'c': izq + (ancho - w) / 2, 'd': izq + ancho - w}[a], y)); sn.append_layout(l, color); sn.restore()
            y += h

    def zona(s, y):
        """'header' o 'footer' si y (del texto) cae en el margen de arriba o de abajo de una hoja."""
        g, z = s.p.hoja_px, s.p.escala
        for a, h in s.hojas:
            if a - g['top'] * z <= y < a: return 'header'
            if a + h <= y < a + h + g['bottom'] * z: return 'footer'
        return None
