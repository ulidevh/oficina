"""Buscar y reemplazar en una presentación: cuadros, tablas, grupos y notas del orador. Sin GTK."""
import copy
import re
from collections import namedtuple
from pptx.oxml.ns import qn
import laminas as L

# i: diapositiva · orden: su lugar entre los textos de la diapositiva · p: párrafo · a, z: letras · figura y celda: lo que se elige en el lienzo
Hallazgo = namedtuple('Hallazgo', 'i orden p a z figura celda cuerpo notas')
Hallazgo.clave = property(lambda h: (h.i, h.orden, h.p, h.a))
Hallazgo.fin = property(lambda h: (h.i, h.orden, h.p, h.z))


def cuerpos(d):
    """[(figura, celda, txBody, notas)] en orden. Dentro de un grupo, la figura es el grupo entero, que es lo que se puede elegir."""
    r = []

    def mira(f, n):
        if f._element.tag == qn('p:grpSp'):
            for g in f.shapes:
                mira(g, n)
        elif f.has_table:
            for i, fila in enumerate(f._element.iter(qn('a:tr'))):
                for j, c in enumerate(fila.findall(qn('a:tc'))):
                    b = c.find(qn('a:txBody'))
                    tapada = any(c.get(k) in ('1', 'true') for k in ('hMerge', 'vMerge'))
                    if b is not None and not tapada:
                        r.append((n, (i, j), b, False))
        else:
            b = f._element.find(qn('p:txBody'))
            if b is not None:
                r.append((n, None, b, False))
    for f in d.shapes:
        mira(f, f.shape_id)
    b = L._cuerpo_orador(d)
    if b is not None:
        r.append((None, None, b, True))
    return r


def _trozos(p):
    """[(elemento, texto)]: lo mismo que texto_p, pero los campos (número de diapositiva, fecha) cuentan como letras que no se pueden hallar."""
    return [(h, L.texto_p([h]) if h.tag != qn('a:fld') else '\ufffc' * len(L.texto_p([h]))) for h in p if h.tag in (qn('a:r'), qn('a:br'), qn('a:fld'))]


def hallazgos(dias, t, op):
    e = re.escape(t)
    e = r'(?<!\w)%s(?!\w)' % e if op['palabra'] else e
    e = re.compile(e, 0 if op['mayus'] else re.I)
    r = []
    for i, d in enumerate(dias):
        for n, (figura, celda, b, notas) in enumerate(cuerpos(d)):
            for k, p in enumerate(b.findall(qn('a:p'))):
                r += [Hallazgo(i, n, k, m.start(), m.end(), figura, celda, b, notas) for m in e.finditer(''.join(x for _, x in _trozos(p)))]
    return r


def cambiar(p, a, z, nuevo):
    """Cambia las letras a..z del párrafo por `nuevo`, con el formato del trozo donde empiezan. Devuelve el largo de lo que puso."""
    nuevo = ''.join(c for c in nuevo if c >= ' ' or c == '\t')
    puesto, i, vacios = False, 0, []
    for h, x in _trozos(p):
        n = i + len(x)
        if h.tag == qn('a:r') and i < z and n > a:
            q = x[:max(a - i, 0)] + ('' if puesto else nuevo) + x[max(z - i, 0):]
            puesto = True
            h.find(qn('a:t')).text = q
            if not q:
                vacios.append(h)
        i = n
    for h in vacios:
        ultimo = not [r for r in p.findall(qn('a:r')) if r is not h]
        pr = h.find(qn('a:rPr'))
        if ultimo and pr is not None and p.find(qn('a:endParaRPr')) is None:          # el párrafo se queda vacío pero recuerda su letra
            fin = copy.deepcopy(pr)
            fin.tag = qn('a:endParaRPr')
            for e in fin.findall(qn('a:hlinkClick')) + fin.findall(qn('a:hlinkMouseOver')):
                fin.remove(e)
            p.append(fin)
        p.remove(h)
    return len(nuevo)
