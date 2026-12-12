"""Encabezado y pie de página: su texto para mostrarlo en cada hoja, editarlo y poner el número de página.
Solo se cambian los párrafos de texto; los que llevan dibujos (membrete, logos) se conservan tal cual."""
import copy, re
from lxml import etree
from comun import *
from documento import W, cambiar, elem, parse_xml, qn, run, val, xml

CAMPOS = {'PAGE': '{página}', 'NUMPAGES': '{páginas}'}
DIBUJO = {'drawing', 'pict', 'AlternateContent', 'object'}
SALTAR = DIBUJO | {'pPr', 'rPr', 'del'}
NOMBRES = {'header': 'Encabezado', 'footer': 'Pie de página'}


def texto(p):
    """Texto de un párrafo, con tabuladores y los campos de página como {página} y {páginas}."""
    r, f = [], {'modo': None, 'ins': ''}
    def ver(e):
        for h in e:
            if not isinstance(h.tag, str): continue
            n = etree.QName(h).localname; oculto = f['modo'] in ('ins', 'campo')
            if n == 'instrText': f['ins'] += h.text or ''
            elif n in SALTAR: continue
            elif n == 'fldSimple':
                k = (h.get(qn('w:instr')) or '').split()
                if k and k[0] in CAMPOS: r.append(CAMPOS[k[0]])
                else: ver(h)
            elif n == 'fldChar':
                t = h.get(qn('w:fldCharType'))
                if t == 'begin': f['modo'], f['ins'] = 'ins', ''
                elif f['modo'] == 'ins':
                    k = f['ins'].split(); c = CAMPOS.get(k[0]) if k else None
                    if c: r.append(c)
                    f['modo'] = ('campo' if c else 'resultado') if t == 'separate' else None
                elif t == 'end': f['modo'] = None
            elif n == 't': r.append('' if oculto else h.text or '')
            elif n == 'tab': r.append('' if oculto else '\t')
            elif n in ('br', 'cr'): r.append(' ')
            else: ver(h)
    ver(p); return ''.join(r)


def poner(t, n, total): return t.replace('{páginas}', str(total)).replace('{página}', str(n))


def _parte(doc, cual, primera=False):
    s = doc.d.sections[0]; return getattr(s, ('first_page_' if primera and s.different_first_page_header_footer else '') + cual)


def _dibujo(p): return any(etree.QName(x).localname in DIBUJO for x in p.iter() if isinstance(x.tag, str))


def lineas(doc, cual, primera=False):
    """[(texto, alineación, pPr, rPr)] de los párrafos con texto del encabezado ('header') o del pie ('footer')."""
    h = _parte(doc, cual, primera)
    if h.is_linked_to_previous: return []
    r = []
    for p in h._element.findall(qn('w:p')):
        t = texto(p); pp = p.find(qn('w:pPr'))
        if t.strip(): r.append((t, val(pp.find(qn('w:jc')) if pp is not None else None), xml(pp), xml(p.find('.//' + qn('w:r') + '/' + qn('w:rPr')))))
    return r


def editable(doc, cual):
    """Lo que se puede editar del encabezado o pie de las hojas: sus párrafos sin dibujos, uno por línea."""
    h = _parte(doc, cual)
    return '' if h.is_linked_to_previous else '\n'.join(texto(p) for p in h._element.findall(qn('w:p')) if not _dibujo(p)).strip('\n')


def _ppr(doc, cual, modelo, tabs):
    """pPr del párrafo nuevo: el del texto que había o el estilo de encabezado/pie; con tabuladores, uno al centro y otro a la derecha."""
    x = xml(modelo) if modelo is not None else ('<w:pPr xmlns:w="%s"><w:pStyle w:val="%s"/></w:pPr>' % (W, cual.capitalize()) if cual.capitalize() in doc.estilos.e else '')
    if not tabs: return elem(x, 'p')
    g = doc.medidas(); a = int((g['w'] - g['left'] - g['right']) * 15); e = elem(cambiar(x, 'p', 'tabs', {}), 'p'); t = e.find(qn('w:tabs'))
    for v, pos in (('center', a // 2), ('right', a)): x = etree.SubElement(t, qn('w:tab')); x.set(qn('w:val'), v); x.set(qn('w:pos'), str(pos))
    return e


def escribir(doc, cual, t):
    """Pone `t` (una línea por párrafo; el tabulador centra y manda a la derecha; {página} y {páginas}) como texto del encabezado o pie."""
    h = _parte(doc, cual); h.is_linked_to_previous = False; e = h._element
    viejos = [p for p in e.findall(qn('w:p')) if not _dibujo(p)]
    modelo = next((p for p in viejos if texto(p).strip()), viejos[0] if viejos else None)
    ppr, rpr = (modelo.find(qn('w:pPr')), modelo.find('.//' + qn('w:r') + '/' + qn('w:rPr'))) if modelo is not None else (None, None)
    for p in viejos: e.remove(p)
    for l in t.split('\n') if t.strip() else ['']:
        p = parse_xml('<w:p xmlns:w="%s"/>' % W); p.append(_ppr(doc, cual, ppr, '\t' in l))
        for k in re.split('({página}|{páginas})', l):
            if k in CAMPOS.values():
                f = parse_xml('<w:fldSimple xmlns:w="%s" w:instr=" %s "/>' % (W, next(c for c, v in CAMPOS.items() if v == k))); f.append(run(xml(rpr), '1')); p.append(f)
            elif k: p.append(run(xml(rpr), k))
        e.append(p)


def numerar(doc, donde):
    """Pone el número de página en el pie, al centro o a la derecha, en lugar del que hubiera."""
    ls = [l for l in editable(doc, 'footer').split('\n') if l.strip() and '{página}' not in l]
    escribir(doc, 'footer', '\n'.join(ls + [('\t' if donde == 'center' else '\t\t') + '{página}']))


def dialogo(pag, foco='header'):
    """Editar encabezado y pie: una línea por párrafo; los botones ponen el número de página o el total."""
    vistas, c = {}, caja(vertical=True, esp=6, width_request=420)
    for k, n in NOMBRES.items():
        v = Gtk.TextView(wrap_mode=Gtk.WrapMode.WORD_CHAR, accepts_tab=True, top_margin=6, bottom_margin=6, left_margin=8, right_margin=8); v.get_buffer().set_text(editable(pag.doc, k)); v.update_property([Gtk.AccessibleProperty.LABEL], [n])
        vistas[k] = v; c.append(Gtk.Label(label=n, xalign=0, css_classes=['heading'])); m = Gtk.ScrolledWindow(child=v, min_content_height=70, hscrollbar_policy=Gtk.PolicyType.NEVER); m.add_css_class('card'); c.append(m)
    ultimo = [vistas[foco]]
    for v in vistas.values(): f = Gtk.EventControllerFocus(); f.connect('enter', lambda _, v=v: ultimo.__setitem__(0, v)); v.add_controller(f)
    pon = lambda k: (ultimo[0].get_buffer().insert_at_cursor(k), ultimo[0].grab_focus())
    c.append(caja(boton(None, 'Pone el número de cada hoja', lambda: pon('{página}'), 'Número de página', clases=()), boton(None, 'Pone cuántas hojas tiene el documento', lambda: pon('{páginas}'), 'Total de páginas', clases=())))
    c.append(Gtk.Label(label='Cada tabulador manda el texto que sigue al centro y luego a la derecha.', xalign=0, wrap=True, css_classes=['dim-label']))
    d = Adw.AlertDialog(heading='Encabezado y pie de página', extra_child=c); d.add_response('no', 'Cancelar'); d.add_response('si', 'Aplicar'); d.set_close_response('no'); d.set_response_appearance('si', Adw.ResponseAppearance.SUGGESTED)
    def listo(d, r):
        if r != 'si': return
        for k, v in vistas.items():
            b = v.get_buffer(); t = b.get_text(*b.get_bounds(), False)
            if t.strip('\n') != editable(pag.doc, k): escribir(pag.doc, k, t); pag.modificado = True
        pag.encabezados()
    d.connect('response', listo); d.present(pag.get_root()); GLib.idle_add(lambda: vistas[foco].grab_focus() and False)
