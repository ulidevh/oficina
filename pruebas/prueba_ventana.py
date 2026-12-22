"""Abre la app, la usa y guarda capturas. Uso: python3 pruebas/prueba_ventana.py CARPETA [PARTE...]  (sin partes corre todas; datos temporales, no toca los tuyos)"""
import os, sys, tempfile, time, traceback
AQUI = os.path.dirname(os.path.realpath(__file__)); sys.path[:0] = [AQUI, os.path.dirname(AQUI)]
tmp = tempfile.mkdtemp(); os.environ['XDG_DATA_HOME'] = os.path.join(tmp, 'datos')
dic = os.environ.get('ENCHANT_CONFIG_DIR') or os.path.expanduser('~/.config/enchant'); os.environ['ENCHANT_CONFIG_DIR'] = os.path.join(tmp, 'enchant')      # «Agregar al diccionario» no toca el tuyo
import shutil; shutil.copytree(dic, os.environ['ENCHANT_CONFIG_DIR']) if os.path.isdir(dic) else os.makedirs(os.environ['ENCHANT_CONFIG_DIR'])
import oficina as O, sistema
sistema.idioma = lambda: 'es_MX'      # las pruebas escriben en español aunque el equipo esté en otro idioma
from comun import *
from gi.repository import Gio, GLib
salida = sys.argv[1]; os.makedirs(salida, exist_ok=True); fallo = []; app = O.App(Gio.ApplicationFlags.NON_UNIQUE)


def captura(v, n):
    p, nodo, fin = Gtk.WidgetPaintable.new(v), None, time.time() + 4
    while nodo is None and time.time() < fin: GLib.MainContext.default().iteration(False); sn = Gtk.Snapshot.new(); p.snapshot(sn, v.get_width(), v.get_height()); nodo = sn.to_node()
    if sistema.MAC:
        import subprocess; subprocess.run(['screencapture', '-x', os.path.join(salida, n + '-escritorio.png')])
        if not nodo and isinstance(v, Gtk.Popover): print('SIN DIBUJAR', n, 'visible', v.get_visible(), 'mapeado', v.get_mapped(), 'ventana activa', v.get_root().is_active() if v.get_root() else None, flush=True); return
    assert nodo, 'no se dibujó'; v.get_native().get_renderer().render_texture(nodo, None).save_to_png(os.path.join(salida, n + '.png'))


def texto(v):
    import documento as D, docx, io
    from prueba_documento import muestra
    v.nuevo('docx'); yield
    p = v.pag; b = p.b
    def escribe(t):
        for c in t: b.begin_user_action(); b.insert_at_cursor(c); b.end_user_action()
    assert not p.panel.get_visible() and p.abre_p.get_visible(), 'el esquema empieza cerrado'
    p.ver_panel(True); assert p.panel.get_visible(); p.ver_panel(False)
    p.estilo('heading 1'); escribe('Informe\nHola '); p.alternar('b'); escribe('mundo'); p.alternar('b'); escribe(' normal\n')
    l = p.lineas(); assert [x.texto for x in l] == ['Informe', 'Hola mundo normal', ''], [x.texto for x in l]
    assert 'pStyle' in l[0].ppr and not l[1].ppr; assert ['<w:b' in s[1] for s in l[1].segs] == [False, True, False], l[1].segs
    p.lista('bullet'); escribe('uno\ndos\n\nfuera\n'); assert [bool(x) for x in p.marcas()] == [False, False, True, True, False, False], p.marcas()
    p.lista('decimal'); escribe('primero\nsegundo'); assert p.marcas()[-2:] == ['1.', '2.']
    foto = [x.firma() for x in p.lineas()]
    a, z = b.get_bounds(); b.select_range(a, z); b.begin_user_action(); b.delete_selection(True, True); b.end_user_action(); assert b.get_char_count() == 1
    p.deshacer(); assert [x.firma() for x in p.lineas()] == foto, 'deshacer borrado'
    b.select_range(*b.get_bounds()); p.alternar('b'); p.color('C01C28'); p.alinear('center'); final = [x.firma() for x in p.lineas()]; p.deshacer(); p.deshacer(); p.deshacer(); assert [x.firma() for x in p.lineas()] == foto, 'deshacer formato'
    n = 0
    while p.deshacer(): n += 1
    assert b.get_char_count() == 1, b.get_char_count()
    while p.rehacer(): pass
    assert [x.firma() for x in p.lineas()] == final, 'rehacer todo'
    for _ in range(3): p.deshacer()
    assert [x.firma() for x in p.lineas()] == foto
    b.place_cursor(b.get_end_iter()); escribe('\n\n'); p.insertar_tabla(2, 3); yield
    t = p.v.get_first_child()
    t = next(c for c in hijos(p.v) if type(c).__name__ == 'Tabla'); t.celdas[0].escribir('Ñandú'); t.agregar_fila(t.celdas[0].tc); t.agregar_col(t.celdas[0].tc); assert len(t.celdas) == 12
    b.place_cursor(b.get_end_iter()); escribe('Después de la tabla'); p.enlace('ejemplo.mx'); yield; captura(v, '1-documento')
    f = os.path.join(tmp, 'a.docx'); v._escribir(p, f); assert not p.modificado; d = docx.Document(f)
    assert d.tables[0].cell(0, 0).text == 'Ñandú' and len(d.tables[0].columns) == 4 and len(d.tables[0].rows) == 3; assert d.paragraphs[0].style.name == 'Heading 1'
    f = os.path.join(tmp, 'm.docx'); open(f, 'wb').write(muestra().getvalue()); v.abrir_ruta(f); yield; captura(v, '2-muestra')
    g = os.path.join(tmp, 'm2.docx'); v.pag.guardar(g); from prueba_documento import cuerpo; assert cuerpo(f) == cuerpo(g), 'abrir y guardar cambió el documento'
    assert v.pag.buscar('SITIO') and not v.pag.buscar('zzz'); m = v.pag.barra_f.p['estilo']; m.popup(); yield; yield; captura(m.get_popover(), '3-formato-texto'); m.popdown(); yield


def teclear(v):
    """Escribe como el teclado, con el cursor donde lo deja un clic."""
    F = Gtk.MovementStep.BUFFER_ENDS
    def pon(p, t):
        for c in t: p.b.begin_user_action(); p.b.delete_selection(True, True); p.b.insert_interactive_at_cursor(c, -1, True); p.b.end_user_action()      # igual que GtkTextView
    def lee(p): return [l.texto for l in p.lineas()]
    v.nuevo('docx'); yield; p = v.pag; b = p.b; b.place_cursor(b.get_end_iter()); pon(p, 'hola que tal'); assert lee(p) == ['hola que tal'], lee(p)
    pon(p, '\n'); pon(p, 'dos'); p.v.emit('move-cursor', F, 1, False); pon(p, ' mas'); assert lee(p) == ['hola que tal', 'dos mas'], lee(p)
    p.v.emit('select-all', True); pon(p, 'todo nuevo'); assert lee(p) == ['todo nuevo'], lee(p); p.v.emit('select-all', True); p.v.emit('backspace'); pon(p, 'otra vez'); assert lee(p) == ['otra vez'], lee(p)
    for _ in range(20): p.v.emit('backspace')
    b.select_range(b.get_end_iter(), b.get_start_iter()); b.place_cursor(b.get_end_iter()); pon(p, 'fin'); assert lee(p) == ['fin'], lee(p); assert p._actual()[1].get('fuente') == 'Arial'
    while p.deshacer(): pass
    pon(p, 'tras deshacer'); assert lee(p) == ['tras deshacer'], lee(p); p.modificado = False; v.tabs.close_page(v.tabs.get_selected_page()); yield


def como_docs(v):
    """Imágenes, tablas, reemplazar, pegar con formato y lo demás que se espera de un editor."""
    import docx, dialogos as V, imagenes as M
    from PIL import Image
    W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
    def pon(p, t):
        for c in t: p.b.begin_user_action(); p.b.delete_selection(True, True); p.b.insert_interactive_at_cursor(c, -1, True); p.b.end_user_action()
    def lee(p): return [l.texto for l in p.lineas()]
    def espera(t=.4):
        f = time.time() + t
        while time.time() < f: GLib.MainContext.default().iteration(False)
    Gtk.Settings.get_default().set_property('gtk-enable-animations', False); v.set_default_size(1300, 900); v.nuevo('docx'); yield; p = v.pag; b = p.b; f = os.path.join(tmp, 'foto.png'); Image.new('RGB', (400, 200), (220, 60, 40)).save(f)
    # formato al escribir
    pon(p, '# Viaje\n'); assert p._estilo_actual() is None and lee(p)[0] == 'Viaje' and p.doc.estilos.nombre(p.lineas()[0].ppr) == 'heading 1', lee(p)
    pon(p, '* uno\ndos\n\n'); assert [bool(m) for m in p.marcas()[:4]] == [False, True, True, False], p.marcas(); pon(p, 'ver www.ejemplo.mx hoy\n'); l = p.enlace_en(lee(p)[0].__len__() + 1 + 4 + 4 + 5); assert l and l[2].url == 'https://www.ejemplo.mx', (lee(p), l)
    pon(p, '---\n'); assert any('w:pBdr' in x.ppr for x in p.lineas()); pon(p, 'Después '); n = len(lee(p))
    # imagen: elegir, tirar de la esquina, deshacer
    p.insertar_imagen(f); espera(.6); i = p.imagen(); assert i and i[1].tam == (400, 200), (i, p._sel(), lee(p), p.ancho_util()); x, y, w, h = p.lugar_imagen(i[0], i[2]); assert (w, h) == (400, 200)
    class G:
        estado = Gdk.ModifierType(0)
        def set_state(s, e): s.e = e
        def get_current_event_state(s): return s.estado
    espera(); captura(v, "d1-imagen"); t = Image.open(os.path.join(salida, 'd1-imagen.png')).convert('RGB'); ok, r = p.v.compute_bounds(v); cx, cy = int(r.get_x() + x + 200), int(r.get_y() + y); assert p.barra_f.p['im-tam'].get_visible() and not p.barra_f.p['b'].get_visible(), (sorted(p.barra_f.fuera), p.barra_f.get_width()); assert t.getpixel((cx, cy + 20))[0] > 160 and abs(next(k for k in range(-40, 60) if t.getpixel((cx + 60, cy + k))[0] > 160 and t.getpixel((cx + 60, cy + k))[1] < 90) - 2) < 5, 'los tiradores no caen en la imagen'
    g = G(); p._tira_de(g, x + w - 4, y + h - 4); assert g.e == Gtk.EventSequenceState.CLAIMED; p._tirando(g, -200, -100); assert '5.3 × 2.6' in i[2].letrero, i[2].letrero; p._tiro(g, -200, -100); i = p.imagen(); assert [round(k) for k in i[1].tam] == [200, 100], i[1].tam
    p.deshacer(); assert p.imagen_en(b.get_iter_at_offset(i[0])).tam == (400, 200); p.rehacer(); p.elegir_imagen(i[0]); p.girar_imagen('der'); assert [round(k) for k in p.imagen()[1].tam] == [100, 200]; p.con_imagen(lambda o: M.recortar(o, (.5, 0, 0, .25))); assert [round(k) for k in p.imagen()[1].tam] == [50, 150]
    p.bordear_imagen('1A5FB4'); p.con_imagen(lambda o: M.describir(o, 'Un cuadro rojo')); p.tam_imagen(w=300); assert p.imagen()[1].tam[1] < 864; p.tam_imagen(w=150); assert p.imagen()[2].borde[0] == '1A5FB4' and p.barra_f.p['im-recortar'].get_visible() or not p.barra_f._cabe(); espera(); assert p.imagen(), ('se perdió la selección', p._sel()); captura(v, 'd2-imagen'); p.recortar_imagen(); espera(1); captura(v.get_visible_dialog().get_child(), 'd3-recorte'); v.get_visible_dialog().listo(); d = V.tam_imagen(p, p); d.filas[0].set_value(5.08); assert abs(d.filas[1].get_value() - 5.08 * p.imagen()[1].tam[1] / p.imagen()[1].tam[0]) < .02; d.listo(); assert round(p.imagen()[1].tam[0]) == 192
    q = p.imagen()[0]; b.place_cursor(b.get_iter_at_offset(q + 1)); assert p.imagen() is None and p._foto is None; pon(p, '\nTabla:\n')
    # tabla: formato por letras, deshacer, combinar, columnas
    p.insertar_tabla(3, 3); espera(); t = next(w for w in p.tablas() if hasattr(w, 'celdas')); c = t.celdas; c[0]._foco(); assert p.celda is c[0]; pon(c[0], 'Hola mundo'); c[0].b.select_range(c[0].b.get_iter_at_offset(5), c[0].b.get_iter_at_offset(10)); p.alternar('b'); p.color('C01C28'); r = c[0].tc.findall('.//' + W + 'r'); assert [k.text for k in r] == ['Hola ', 'mundo'] and r[1].find(W + 'rPr/' + W + 'b') is not None and r[0].find(W + 'rPr/' + W + 'b') is None, ([list(k.itertext()) for k in r], [k.find(W + 'rPr/' + W + 'b') for k in r], len(r))
    p.deshacer(); p.deshacer(); assert len(t.celdas[0].tc.findall('.//' + W + 'r')) == 1; p.rehacer(); p.rehacer(); assert len(t.celdas[0].tc.findall('.//' + W + 'r')) == 2; c = t.celdas
    for k, x in enumerate(('Ana', '30', 'Beto', '4', 'Caro', '100')): pon(c[3 + k if k < 3 else 3 + k], x)
    c[0]._foco(); t.elegir(t.entre(c[0], c[4])); assert len(t.rango) == 4; p.alinear('center'); n0 = len(p.h.hechos); t.combinar(); assert len(t.celdas) == 6 and len(p.h.hechos) == n0 + 1; tc = t.celdas[0].tc; assert [x.b.get_char_count() > 1 for x in t.celdas][0]; t.agregar_col(tc); t.agregar_fila(tc); t.agregar_fila(t.celdas[0].tc, True); t.agregar_col(t.celdas[0].tc, True); w = docx.table.Table(t.e, p.doc.d); assert {len(k.cells) for k in w.rows} == {5} and len(w.rows) == 5, [len(k.cells) for k in w.rows]
    while len(p.h.hechos) > n0: p.deshacer()
    assert len(t.celdas) == 9; t.celdas[0]._foco(); t.ordenar(t.celdas[1].tc, True); t.colorear(t.celdas[0].tc, 'CFEDE6'); t.rayar('12876F', 1.5); px = t.repartir(0, list(t.px), 60); t.fijar_anchos(px); assert t.cols()[0].get(W + 'w') > t.cols()[1].get(W + 'w'); t.celdas[0]._foco(); t.vertical(t.celdas[0].tc, 'center'); t.celdas[4].insertar_imagen(f); espera(.6); assert t.celdas[4].imagen() and t.celdas[4].imagen()[1].tam[0] <= t.celdas[4].ancho_util() + 1, (t.celdas[4].imagen(), t.celdas[4].imagen() and t.celdas[4].imagen()[1].tam, t.celdas[4].ancho_util(), t.celdas[4].ancho, t.celdas[4]._sel(), t.celdas[4].b.get_char_count(), t.px); captura(v, 'd4-tabla')
    # reemplazar, también dentro de la tabla
    t.celdas[0]._foco(); t.celdas[0].b.select_range(*t.celdas[0].b.get_bounds()); pon(t.celdas[0], 'uno y Uno'); v.abrir_busqueda(True); v.busca.set_text('uno'); espera(); assert v.cuenta.get_label().endswith('de 3'), v.cuenta.get_label(); espera(1); captura(v, 'd5-buscar'); v.cambia.set_text('1'); v._reemplazar(True); assert p.hallazgos('uno') == [] and '1' in lee(p); v.barra_b.set_search_mode(False); p.celda = None
    # pegar de la web, mayúsculas, mover, estilos de lista, símbolos
    b.place_cursor(b.get_iter_at_offset(b.get_char_count() - 1)); p.pegar_html('<html><body><h2>Receta</h2><p>Mezcla <b>harina</b> y <a href="https://a.mx/">agua</a>.</p><ol><li>Uno</li><li>Otro</li></ol></body></html>'.encode()); l = p.lineas(); k = [x.texto for x in l]; n = k.index('Receta'); assert k[n:n + 4] == ['Receta', 'Mezcla harina y agua.', 'Uno', 'Otro'], k; assert any('w:b' in x[1] for x in l[n + 1].segs) and any(x[3] for x in l[n + 1].segs) and p.marcas()[n + 2] == '1.', p.marcas()
    b.place_cursor(b.get_iter_at_line(n + 2)[1]); p.estilo_lista('decimal:upperRoman'); assert p.marcas()[n + 2:n + 4] == ['I.', 'II.'], p.marcas(); p.mover_parrafo(1); assert lee(p)[n + 2:n + 4] == ['Otro', 'Uno']; p.deshacer(); assert lee(p)[n + 2:n + 4] == ['Uno', 'Otro']; b.place_cursor(b.get_iter_at_line_offset(n + 1, 2)[1]); p.mayus('may'); assert lee(p)[n + 1].startswith('MEZCLA h'); p.parrafo(linea=1.5, junto=True); assert 'keepNext' in p.lineas()[n + 1].ppr; p.ac['fecha'].activate(None)
    b.place_cursor(b.get_iter_at_line_offset(n, 2)[1]); p.tam(fijo=22); b.select_range(b.get_iter_at_line(n)[1], b.get_iter_at_line_offset(n, 6)[1]); p.color('1A5FB4'); p.estilo_igual(); assert p.doc.estilos.parrafo(p.lineas()[n].ppr)['color'] == '1A5FB4'
    d = V.hoja(p); d.filas[0].set_selected(3); d.filas[1].set_selected(1); d.listo(); assert p.hoja_px['w'] > p.hoja_px['h'] and abs(p.hoja_px['w'] - 1123) < 2; p.poner_hoja(816, 1056, dict.fromkeys(('top', 'bottom', 'left', 'right'), 96), 'FFF4C2'); V.contar(p).close(); V.simbolos(p).close(); V.parrafo(p, p).close(); espera()
    m = p.barra_f.p['mas']; m.popup(); espera(); captura(m.get_popover(), 'd6-mas'); m.popdown(); m = p.barra_f.p['color']; m.popup(); espera(); captura(m.get_popover(), 'd7-color'); m.popdown(); m = p.barra_f.p['letra']; m.popup(); espera(); captura(m.get_popover(), 'd8-letra'); m.popdown(); espera(); captura(v, 'd9-todo')
    g = os.path.join(salida, 'docs.docx'); v._escribir(p, g); d = docx.Document(g); assert len(d.inline_shapes) >= 1 and d.tables[0].cell(0, 0).text.startswith('1 y 1'), d.tables[0].cell(0, 0).text; q = O.crear('.docx', g); assert [x.texto for x in q.lineas()] == lee(p); q.guardar(os.path.join(tmp, 'docs2.docx')); from prueba_documento import cuerpo; assert cuerpo(g) == cuerpo(os.path.join(tmp, 'docs2.docx'))
    while p.deshacer(): pass
    assert ''.join(lee(p)) == '', lee(p); p.modificado = False; v.tabs.close_page(v.tabs.get_selected_page()); v.set_default_size(920, 720); yield


def word(v):
    import docx, documento as D, regla
    v.set_default_size(1500, 760); v.nuevo('docx'); yield; p = v.pag; b = p.b
    def escribe(t):
        for c in t: b.begin_user_action(); b.insert_at_cursor(c); b.end_user_action()
    captura(v, '3a-vacio'); p.estilo('title'); escribe('Plan de trabajo\n'); p.estilo('heading 1'); escribe('Objetivo\n'); escribe('Esta es una prueva con una palabra mal escrita y otra bien.\n'); p.estilo('heading 2'); escribe('Pendientes\n'); p.lista('casilla'); escribe('Comprar papel\nLlamar al cliente\n\n'); escribe('Final del texto')
    yield; l = [x[1] for x in p.esquema()]; assert l == ['Plan de trabajo', 'Objetivo', 'Pendientes'], l; assert p.palomear(4) and p.marcas()[4:6] == ['☑', '☐'], p.marcas()
    i = b.get_start_iter().forward_search('prueva', 0, None); t0 = time.time()
    while time.time() - t0 < .8: GLib.MainContext.default().iteration(False)
    t = b.get_tag_table().lookup('orto'); assert i[0].starts_tag(t), 'no marcó prueva'; m = p.menu_orto(i[0]); assert 'prueba' in p.orto.sugerir('prueva', 9); p._corregir('prueba'); assert 'una prueba con' in p.lineas()[2].texto
    b.place_cursor(b.get_iter_at_line(2)[1]); s0 = p.sangria(); p.poner_sangria(izq=1134, pri=0); p.interlineado(1.5); p.mover_sangria(1); assert p.sangria()['izq'] == 1854 and 'w:line="360"' in p.lineas()[2].ppr; p.mover_sangria(-1)
    a = b.get_iter_at_line(2)[1]; z = a.copy(); z.forward_chars(4); b.select_range(a, z); p.resaltar('yellow'); p.alternar('b'); p.tomar_formato(); i = b.get_start_iter().forward_search('palabra', 0, None); b.place_cursor(i[0]); p.aplicar_brocha(); x = [q for q in p.lineas()[2].segs if 'highlight' in q[1]]; assert [q[0] for q in x] == ['Esta', 'palabra'], x
    b.place_cursor(i[1]) if False else b.place_cursor(b.get_iter_at_offset(p._sel()[1])); p.accion(lambda: p.poner_obj(b.get_iter_at_mark(b.get_insert()), p.doc.comentar('Revisar esto'))); p.accion(lambda: p.poner_obj(b.get_iter_at_mark(b.get_insert()), p.doc.comentar('Sobra'))); p.deshacer(); yield; yield
    r = p.rh; m = r.marcas(); r._toma(None, m['der'], 18); r._va(None, -76, 0); r._suelta(None, 0, 0); assert 1000 < p.sangria()['der'] < 1300, p.sangria(); yield; captura(v, '3b-word')
    f = os.path.join(tmp, 'w.docx'); v._escribir(p, f); d = docx.Document(f); assert [c.text for c in d.comments] == ['Revisar esto'], [c.text for c in d.comments]; open(os.path.join(salida, 'w.docx'), 'wb').write(open(f, 'rb').read())
    q = O.crear('.docx', f); k = [g[2] for l in q.lineas() for g in l.segs if g[2]]; assert k and q.doc.nota(k[0]) == 'Revisar esto' and '☑' in q.marcas(); q.doc.editar_nota(k[0], 'Listo'); g = os.path.join(tmp, 'w2.docx'); q.guardar(g); assert [c.text for c in docx.Document(g).comments] == ['Listo']
    p.modo(True); n = len(p.h.hechos); p.alternar('b'); p.estilo(None); assert len(p.h.hechos) == n; p.modo(False); p.zoom(5); yield; yield; captura(v, '3c-zoom'); p.zoom(0); p.modificado = False; v.set_default_size(920, 720); yield


def inventario():
    import openpyxl, datetime as dt
    w = openpyxl.Workbook(); h = w.active; h.append(['Clave', 'Cantidad', 'Producto', 'Categoría', 'Precio', 'Proveedor', 'Actualizado'])
    for i, (n, c) in enumerate((('Ventilador', 'Electrónica'), ('Tapete', 'Papelería'), ('Notas', 'Electrónica'), ('Multicontacto', 'Hogar'), ('Calculadora', 'Papelería'), ('Cable', 'Electrónica'), ('Pluma', 'Papelería'))): h.append(['ID%d' % (555 + i), 22 - i * 3 if i != 1 else 16, n, c, 45.99 + i, 'Proveedor %d' % (i % 3), dt.datetime(2026, 6, 8 + i)]); h.cell(i + 2, 7).number_format = 'yyyy-mm-dd'
    f = os.path.join(tmp, 'inventario.xlsx'); w.save(f); return f


def hijos(w):
    c = w.get_first_child()
    while c: yield c; yield from hijos(c); c = c.get_next_sibling()


def hoja(v):
    import openpyxl, hoja as H
    informacion = v.acerca(); yield
    assert informacion.get_developer_name() == 'ulidevh' and informacion.get_license_type() == Gtk.License.MIT_X11
    assert informacion.get_issue_url() == O.PROYECTO + '/issues'; informacion.close(); yield
    config = v.configuracion(); yield
    filas = {n.get_title(): n for n in hijos(config) if isinstance(n, Adw.ComboRow)}
    filas['Tema'].set_selected(2); filas['Documentos'].set_selected(5); yield
    assert oscuro() and v.app.apariencia()[1]['.docx'] == 'rosa'
    assert COLOR['.docx'] == O.ACENTOS['rosa'][1]
    filas['Documentos'].set_selected(0); filas['Tema'].set_selected(0); config.close(); yield
    v.nuevo('xlsx'); yield
    p = v.pag; r = p.r
    r.editar('=SU'); yield
    assert p.ayuda_funcion.get_visible() and p.firma_funcion.get_label().startswith('SUMA(')
    r.terminar(cancelar=True)
    p.barra.grab_focus_without_selecting(); p.barra.set_text('=BUSCARV('); p.barra.set_position(-1); yield
    assert p.ayuda_funcion.get_visible() and p.descripcion_funcion.get_label().startswith('Busca en la primera columna')
    p._tecla_barra(None, Gdk.KEY_Escape, 0, 0); yield
    assert not p.ayuda_funcion.get_visible()
    for i, f in enumerate([['Concepto', 'Enero', 'Febrero', 'Total'], ['Renta', '$5,000', '$5,000', '=SUMA(B2:C2)'], ['Luz y gas natural de la casa', '$350.50', '$410', '=SUMA(B3:C3)'], ['Total', '=SUMA(B2:B3)', '', '=SUMA(D2:D3)'], ['Fecha', '1/12/2026', '50%', '=1/0']], 1):
        for j, t in enumerate(f, 1): r.ir(i, j); r.editar(t) ; r.terminar()
    r.ir(2, 2); p.filas('f', 1, despues=True)
    assert p.h['A3'].value is None and p.h['A4'].value.startswith('Luz') and r.act[0] == 3
    p.deshacer(); assert p.h['A3'].value.startswith('Luz')
    r.ir(1, 1); r.ir(1, 4, True); p.alternar('b'); p.con_estilo(lambda x: setattr(x, 'fill', H.PatternFill('solid', fgColor='FFCFE3FB'))); r.ir(2, 2); r.ir(4, 4, True); yield; assert 'Suma' in p.info.get_label(), p.info.get_label(); captura(v, '4-hoja')
    p.copiar(); r.ir(7, 2); p.pegar_texto(H.Hoja.copiado[0]); assert p.h['D7'].value == '=SUM(B7:C7)', p.h['D7'].value; p.deshacer(); assert p.h['D7'].value is None
    r.ir(7, 1); p.pegar_texto('a\t1\r\nb\t2\r\n'); assert p.h['B8'].value == 2
    r.ir(1, 5); r.editar('=B1+'); assert r._pide_ref(); r.ref = (r.ed.get_text(), r.ed.get_position(), (2, 2)); r._pon_ref(3, 2); assert r.ed.get_text() == '=B1+B2:B3'; r.terminar(cancelar=True)
    r.ir(3, 1); p.filas('f', 1); assert p.h['B5'].value == '=SUM(B2:B4)'; p.deshacer(); r.ir(2, 2); p.fijar(); r.vadjustment.set_value(60); yield; r.ir(3, 2); r.editar(); yield; captura(v, '5-hoja-edicion'); r.terminar(cancelar=True); r._cursor(None, 5, 5)
    r.ir(200000, 300); yield; r.ir(1, 1); p.hoja_nueva(); p.escribir((1, 1), "='Hoja 1'!D4"); p.renombrar(p.l.w.worksheets[0], 'Gastos 2026'); assert p.h['A1'].value == "='Gastos 2026'!D4" and p.l.valor(p.h, 1, 1)[0] == 10760.5, p.l.valor(p.h, 1, 1)
    f = inventario(); v.abrir_ruta(f); yield; q = v.pag; q.r.ir(3, 3); q.como_tabla(); q.r.ir(9, 5); yield; yield; captura(v, '6a-inventario'); q.borde('todos'); q.vertical('center'); q.tam(1); q.letra_(name='DejaVu Serif'); q.envolver(); [q.deshacer() for _ in range(5)]
    q.menu_filtro(4, q.r.boton_filtro(1, 4)); yield; yield; w = q.p_filtro; captura(w, '6b-filtro'); [k.set_active(k.t == 'Electrónica') for k in w.cs]; w.aplicar(); yield; assert q.l.ocultas(q.h, 1, 20) == {3, 5, 6, 8}, q.l.ocultas(q.h, 1, 20)
    q.r.ir(2, 2); q.r.ir(7, 2, True); q.borrar(); assert q.h['B3'].value == 16 and q.h['B4'].value is None; q.deshacer(); q.ir_a('b2:c4'); assert q.r.sel == (2, 2, 4, 3); v.set_default_size(1250, 720); yield; yield; yield; captura(v, '6c-filtrado'); q.modificado = False; v.set_default_size(920, 720); v.tabs.set_selected_page(next(t for t in v.paginas() if t.get_child() is p)); yield
    f = os.path.join(tmp, 'h.xlsx'); v._escribir(p, f); assert openpyxl.load_workbook(f, data_only=True)['Gastos 2026']['D4'].value == 10760.5; assert p.buscar('luz y') is False; p.cambiar_hoja(1); assert p.buscar('luz y')


def diapositivas(v):
    import pptx, diapositivas as P
    from PIL import Image
    v.nuevo('pptx'); yield
    p = v.pag; l = p.lz; l.sel = p.dia.shapes[0].shape_id; l.escribir('Plan 2026'); yield; captura(v, '7-presentacion-escribir'); l.terminar(); assert p.dia.shapes[0].text_frame.text == 'Plan 2026'
    p.deshacer(); assert p.dia.shapes[0].text_frame.text == ''; p.rehacer(); assert p.dia.shapes[0].text_frame.text == 'Plan 2026'
    p.agregar(); yield; assert len(p.p.slides) == 2 and p.i == 1; a, b = p.dia.shapes[0], p.dia.shapes[1]; l.sel = a.shape_id; l.escribir('Gastos'); l.terminar(); l.sel = b.shape_id; l.escribir('Renta\nLuz\nAgua'); l.terminar(); assert [x.text for x in b.text_frame.paragraphs] == ['Renta', 'Luz', 'Agua']
    p.alternar('b'); p.tam(4); p.color('C01C28'); r = b.text_frame.paragraphs[0].runs[0]; assert r.font.bold and r.font.size, r.font.size
    f = os.path.join(tmp, 'i.png'); Image.new('RGB', (300, 200), (90, 150, 220)).save(f); p.insertar_imagen(f); x = l.figura(); p.antes(); l.poner(x, 560, 250, 300, 200); p.despues(); p.deshacer(); p.rehacer(); yield; yield; l.sel = p.dia.shapes[-1].shape_id; l.queue_draw(); yield; captura(v, '8-presentacion')
    p.agregar_texto(); l.ed.get_buffer().set_text('suelto'); l.terminar(); p.fondo('FDF6E3'); p.agregar(6); p.mover(-1); assert p.i == 1; p.quitar(); p.deshacer(); assert len(p.p.slides) == 3; p.rehacer(); assert len(p.p.slides) == 2; assert p.buscar('agua') and p.i == 1
    while p.deshacer(): pass
    assert len(p.p.slides) == 1
    while p.rehacer(): pass
    f = os.path.join(tmp, 'p.pptx'); v._escribir(p, f); d = pptx.Presentation(f); assert len(d.slides) == 2 and d.slides[1].shapes[1].text_frame.text == 'Renta\nLuz\nAgua', [x.name for x in d.slides[1].shapes]
    import zipfile; assert sum(n.startswith('ppt/slides/slide') for n in zipfile.ZipFile(f).namelist()) == 2, 'quedó una diapositiva quitada'
    p.deshacer(); p.deshacer(); p.rehacer(); p.rehacer(); g = os.path.join(tmp, 'p2.pptx'); p.guardar(g); assert len(pptx.Presentation(g).slides) == 2
    p.a_pdf(os.path.join(salida, 'p.pdf')); l.sel = p.dia.shapes[0].shape_id; l.queue_draw(); yield; yield; m = v.pag.barra_f.p['tam']; m.popup(); yield; yield; captura(m.get_popover(), '8b-formato'); m.popdown(); yield
    z = p.presentar(); yield; yield; captura(z, '8c-presentar'); z.ir(1); z.ir(1); yield


def laminas(v):
    import pptx, diapositivas as P, laminas as L
    v.set_default_size(1500, 760); v.nuevo('pptx'); yield; yield; captura(v, '8d-lamina'); p = v.pag; l = p.lz; n0 = len(p.dia.shapes)
    l.sel = p.dia.shapes[0].shape_id; l.escribir('Ventas 2026'); l.terminar(); p.disenar(p.p.slide_layouts[3]); assert p.dia.shapes[0].text_frame.text == 'Ventas 2026' and len(p.dia.shapes) >= 3, [x.name for x in p.dia.shapes]; p.deshacer(); assert len(p.dia.shapes) == n0 and p.dia.slide_layout == p.p.slide_layouts[0]; p.rehacer(); assert p.dia.slide_layout == p.p.slide_layouts[3]; p.disenar(p.p.slide_layouts[5])
    for i, (_, k) in enumerate(P.FORMAS): p.crear_figura(('forma', k), (40 + (i % 6) * 150, 170 + i // 6 * 130), (140 + (i % 6) * 150, 260 + i // 6 * 130))
    p.crear_figura(('linea', 'flecha'), (60, 500), (500, 440)); f = l.figura(); a = L.puntas(f); assert f._element.find('.//' + P.qn('a:xfrm')).get('flipV') == '1'; l._baja(None, *l.asas(None)[1]); assert l.arr[0] == 1 and l.pts == a; l.arr = None
    x, y = (u / P.PT for u in a[0]); k, ox, oy = l.geo(); assert l.en(ox + x * k + 1, oy + y * k).shape_id == f.shape_id; p.grosor(4); p.pintar('line', 'C4532F'); n = len(p.dia.shapes); p.orden_figura('copia'); assert len(p.dia.shapes) == n + 1; p.deshacer(); assert len(p.dia.shapes) == n
    l.sel = p.dia.shapes[1].shape_id; p.pintar('fill', '6C5FC7'); p.tomar_formato(); l.sel = p.dia.shapes[2].shape_id; p.aplicar_brocha(); assert str(l.figura().fill.fore_color.rgb) == '6C5FC7'; p.orden_figura('frente'); p.deshacer()
    L.agregar_nota(p.p, p.dia, 800, 30, 'Cambiar el título'); p.tocado(); p.antes(); L.agregar_nota(p.p, p.dia, 700, 30, 'Otra'); p.despues(); p.deshacer(); assert [q[4] for q in L.notas(p.dia)] == ['Cambiar el título']; p.tematizar('Durazno'); p.agregar(1); l.sel = p.dia.shapes[0].shape_id; l.escribir('Segunda'); l.terminar(); p.transicion('push', True); p.fondo('F1EDFF'); p.ir(0); l.sel = None; l.queue_draw(); yield; yield; captura(v, '8e-formas')
    l.sel = p.dia.shapes[3].shape_id; l.queue_draw(); yield; yield; captura(v, '8f-figura'); l.sel = None; l.queue_draw(); yield; yield
    for n in ('tema', 'diseno', 'forma'): m = p.barra_f.p[n]; m.popup(); yield; yield; captura(m.get_popover(), '8g-' + n); m.popdown(); yield
    f = os.path.join(tmp, 'l.pptx'); v._escribir(p, f); d = pptx.Presentation(f); assert [L.leer_trans(x) for x in d.slides] == ['push', 'push'] and L.notas(d.slides[0])[0][4] == 'Cambiar el título' and L.tema_de(d.slide_master) == 'Durazno' and d.slides[0].slide_layout.name == 'Solo título'; open(os.path.join(salida, 'l.pptx'), 'wb').write(open(f, 'rb').read())
    z = p.presentar(); yield; yield; z.ir(1); z.w.an.pause(); z.w._paso(.5); captura(z, '8h-empujar'); z.ir(1); z.ir(1); yield; p.zoom(1); p.poner_zoom(2); yield; yield; captura(v, '8i-zoom'); p.zoom(0)
    while p.deshacer(): pass
    assert L.tema_de(p.p.slide_master) == 'Claro' and len(p.p.slides) == 1 and L.leer_trans(p.dia) is None
    while p.rehacer(): pass
    p.modificado = False; v.set_default_size(920, 720); yield


def objetos(v):
    """Presentación: interlineado, girar, agrupar, alinear, tablas, duplicar y numerar."""
    import pptx, zipfile, laminas as L
    from pptx.oxml.ns import qn
    class Mayus:
        def get_current_event_state(s): return Gdk.ModifierType.SHIFT_MASK
    v.set_default_size(1500, 760); v.nuevo('pptx'); yield; p = v.pag; l = p.lz; t = p.dia.shapes[1]; l.sel = t.shape_id; l.escribir('Uno\nDos\nTres'); l.terminar()
    p.interlineado(1.5); assert {x.get('val') for x in t._element.iter(qn('a:spcPct'))} == {'150000'} and p._interlineado() == 1.5; p.deshacer(); l.sel = p.dia.shapes[1].shape_id; assert p._interlineado() == 1.0; p.rehacer(); l.sel = p.dia.shapes[1].shape_id; assert p._interlineado() == 1.5; yield; yield; captura(v, '8j-interlineado')
    p.agregar(6); yield
    for i, k in enumerate(('rect', 'ellipse', 'star5')): p.crear_figura(('forma', k), (80 + i * 260, 120 + i * 50), (200 + i * 260, 220 + i * 50))
    k, ox, oy = l.geo(); fs = list(p.dia.shapes); en = lambda f: (lambda c: (ox + (c[0] + c[2] / 2) * k, oy + (c[1] + c[3] / 2) * k))(p.pin.caja(f)); l.sel = fs[0].shape_id
    for f in fs[1:]: l._baja(Mayus(), *en(f)); l._sube(None, 0, 0)
    assert len(l.elegidas()) == 3; p.alinear_figuras('t'); assert len({f.top for f in fs}) == 1; p.alinear_figuras('h'); a = sorted(L.limites(f) for f in fs); assert abs(a[1][0] - a[0][2] - (a[2][0] - a[1][2])) < 2, a
    x0 = [f.left for f in fs]; l._baja(None, *en(fs[0])); l._mueve(None, 60, 30); l._sube(None, 60, 30); d = [f.left - x for f, x in zip(fs, x0)]; assert max(d) - min(d) <= 1 and d[0] and len(l.elegidas()) == 3
    p.agrupar(); g = l.figura(); assert g._element.tag == qn('p:grpSp') and len(g.shapes) == 3 and len(p.dia.shapes) == 1; p.girar(90); assert l.figura().rotation == 90; yield; yield; captura(v, '8k-grupo-girado')
    p.desagrupar(); assert len(l.elegidas()) == 3 and {f.rotation for f in l.elegidas()} == {90}; p.deshacer(); p.deshacer(); p.deshacer(); assert len(p.dia.shapes) == 3 and p.dia.shapes[0].rotation == 0
    f = p.dia.shapes[1]; l.sel = f.shape_id; c = p.pin.caja(f); a = l.asas(c); assert len(a) == 9; l._baja(None, *a[8]); l._mueve(None, 90, 60); l._sube(None, 90, 60); r = p.dia.shapes[1].rotation; assert 10 < r < 170, r; p.girar(-90); assert p.dia.shapes[1].rotation == (r - 90) % 360
    p.insertar_tabla(2, 3); f = l.figura(); xs, ys = p.pin.rejilla(f); l._baja(None, ox + (xs[1] + 5) * k, oy + (ys[1] + 5) * k); l._sube(None, 0, 0); assert l.celda == (1, 1); l.escribir('Ñandú'); l.otra_celda(1); l.ed.get_buffer().set_text('Siguiente con texto largo'); yield; yield; captura(v, '8l-tabla')
    l.terminar(); assert [c.text for c in f.table.rows[1].cells] == ['', 'Ñandú', 'Siguiente con texto largo'] and f.table.rows[1].height > f.table.rows[0].height
    p.cambiar_tabla('f', 1); p.cambiar_tabla('c', -1); assert (len(f.table.rows), len(f.table.columns), l.celda) == (3, 2, (2, 1)); p.deshacer(); f = l.figura() or p.dia.shapes[-1]; assert len(f.table.columns) == 3; p.rehacer()
    n = len(p.p.slides); p.duplicar(); assert len(p.p.slides) == n + 1 and p.i == n and len(p.dia.shapes) == len(p.p.slides[n - 1].shapes); p.deshacer(); assert len(p.p.slides) == n; p.rehacer(); assert len(p.p.slides) == n + 1; p.numerar(); assert all(L.numeros(d) for d in p.p.slides); p.deshacer(); assert not L.hay_numeros(p.p); p.rehacer()
    p.agregar(); assert L.numeros(p.dia); p.deshacer(); p.ir(2); yield; yield; captura(v, '8m-numeros'); z = p.presentar(); yield; yield; captura(z, '8n-presentar-numeros'); z.close(); yield
    f = os.path.join(tmp, 'o.pptx'); v._escribir(p, f); d = pptx.Presentation(f); x = d.slides[2].shapes
    assert len(d.slides) == 3 and x[1]._element.find('.//' + qn('a:xfrm')).get('rot') and x[3].table.cell(1, 1).text == 'Ñandú' and [s.text_frame.text for s in x if s.is_placeholder] == ['3'] and d.slides[0].shapes[1]._element.find('.//' + qn('a:spcPct')).get('val') == '150000'
    open(os.path.join(salida, 'o.pptx'), 'wb').write(open(f, 'rb').read()); g = os.path.join(tmp, 'o2.pptx'); q = O.crear('.pptx', f); q.guardar(g); a, b = zipfile.ZipFile(f), zipfile.ZipFile(g)
    assert [n for n in a.namelist() if n.startswith('ppt/') and a.read(n) != b.read(n)] == [], 'abrir y guardar cambió la presentación'
    p.modificado = False; v.tabs.close_page(v.tabs.get_selected_page()); v.set_default_size(920, 720); yield


def vectores(v):
    """Presentación: las gráficas se dibujan y el PDF lleva texto de verdad con el mismo aspecto que la pantalla."""
    import zipfile, diapositivas as P, leer_pdf, muestra_pptx as M, pdf
    f = os.path.join(tmp, 'graf.pptx'); M.muestra().save(f); v.set_default_size(1500, 760); v.abrir_ruta(f); yield; yield
    p = v.pag; p.ir(2); yield; yield; captura(v, '8o-graficas')
    fichas = []; ficha = p.pin.ficha; p.pin.ficha = lambda sn, n, *a: (fichas.append(n), ficha(sn, n, *a)); sn = Gtk.Snapshot.new(); p.pin.dibujar(sn, p.dia); p.pin.ficha = ficha; assert fichas == ['Gráfica'], fichas          # solo la de radar
    g = os.path.join(tmp, 'graf2.pptx'); p.guardar(g); a, b = zipfile.ZipFile(f), zipfile.ZipFile(g); assert [n for n in a.namelist() if n.startswith('ppt/') and a.read(n) != b.read(n)] == [], 'guardar cambió una gráfica'
    p.duplicar(); assert len([x for x in p.dia.shapes if x.has_chart]) == 9; p.deshacer(); d = os.path.join(salida, 'graficas.pdf'); p.a_pdf(d); t = leer_pdf.texto(d)
    for x in ('Plan 2026', 'Oficina: eficiencia y café', 'Girado treinta', 'Translúcido', 'Renta mensual', 'Dentro del grupo', 'Ventas por zona', 'Porcentaje', '45%', '$12,500'): assert x in t, (x, t)
    assert max(w for w, _ in leer_pdf.imagenes(d)) <= 400, 'una diapositiva salió como imagen'
    grande = os.path.join(tmp, 'grande.png'); from PIL import Image; Image.new('RGB', (3000, 2000), (20, 120, 90)).save(grande); p.insertar_imagen(grande); x = p.lz.figura(); x.width, x.height = P.Emu(144 * P.PT), P.Emu(96 * P.PT); p.a_pdf(d); assert max(w for w, _ in leer_pdf.imagenes(d)) in range(590, 640), leer_pdf.imagenes(d)          # reducida a 300 ppp
    p.deshacer()
    def falla(*a): raise pdf.SinVectores('prueba')
    bien, pdf.escribir = pdf.escribir, falla; p.a_pdf(d); pdf.escribir = bien; assert len(leer_pdf.imagenes(d)) == 3          # sin vectores, como antes
    p.modificado = False; v.tabs.close_page(v.tabs.get_selected_page()); v.set_default_size(920, 720); yield


def orador(v):
    """Presentación: notas del orador, buscar y reemplazar."""
    import pptx, laminas as L
    v.set_default_size(1500, 860); v.nuevo('pptx'); yield; yield; p = v.pag; l = p.lz; o = p.orador; assert not o.get_visible() and not p.dia.has_notes_slide
    v.activate_action('dia.notas', None); yield; assert o.get_visible() and o.con_foco() and p.barra_f.p['notas'].get_active(); o.guardar(); assert not p.dia.has_notes_slide and not p.hechos and not p.modificado
    def escribe(t):
        for c in t: o.b.begin_user_action(); o.b.insert_at_cursor(c); o.b.end_user_action()
    escribe('Saludar al rojo'); assert p.editando() and p.modificado; yield; captura(v, '8p-notas'); v.activate_action('win.f-b', None); p.deshacer(); assert o.texto() != 'Saludar al rojo'; p.rehacer(); assert o.texto() == 'Saludar al rojo' and not p.hechos
    p.agregar(); yield; assert L.leer_orador(p.p.slides[0]) == 'Saludar al rojo' and o.texto() == '' and not p.dia.has_notes_slide and len(p.hechos) == 2
    p.deshacer(); assert o.texto() == 'Saludar al rojo'; p.deshacer(); assert o.texto() == '' and not p.dia.has_notes_slide; p.rehacer(); assert o.texto() == 'Saludar al rojo'; p.rehacer(); p.ir(0); p.duplicar(); yield; assert o.texto() == 'Saludar al rojo'; p.mover(1); assert o.texto() == 'Saludar al rojo' and p.i == 2
    f = os.path.join(tmp, 'notas.pptx'); o.v.grab_focus(); escribe('2'); v._escribir(p, f) if not p.confirmar() else None; q = pptx.Presentation(f); assert [L.leer_orador(d) for d in q.slides] == ['Saludar al rojo', '', '2Saludar al rojo'] or L.leer_orador(q.slides[2]) == 'Saludar al rojo2', [L.leer_orador(d) for d in q.slides]; assert not q.slides[1].has_notes_slide
    # buscar y reemplazar
    p.ir(0); l.sel = p.dia.shapes[0].shape_id; l.escribir('Rojo vivo, rojo claro'); l.terminar(); r = p.dia.shapes[0].text_frame.paragraphs[0]; r.runs[0].text = 'Ro'; r.add_run().text = 'jo vivo, rojo claro'; r.runs[0].font.bold = True
    p.ir(1); p.insertar_tabla(2, 2); f = l.figura(); f.table.cell(1, 0).text = 'ROJO'; p.ir(0); l.sel = None; v.abrir_busqueda(True); yield; assert v.fila_r.get_visible() and v.mayus.get_visible(); v.busca.set_text('rojo'); v._buscar(0); assert p.cuantos == (1, 5) and v.cuenta.get_label() == '1 de 5', p.cuantos; yield; yield; captura(v, '8q-buscar')
    v._buscar(1); assert p.cuantos == (2, 5) and p.i == 0; v._buscar(1); assert p.cuantos == (3, 5) and p.i == 0 and l.sel is None and o.b.get_selection_bounds(); yield; yield; captura(v, '8r-buscar-notas')
    v._buscar(1); assert p.i == 1 and l.sel == f.shape_id and l.celda == (1, 0); yield; yield; captura(v, '8s-buscar-tabla'); v._buscar(-1); assert p.cuantos == (3, 5); v._buscar(-1); v._buscar(-1); v._buscar(-1); assert p.cuantos == (5, 5) and p.i == 2; v._buscar(1); assert p.cuantos == (1, 5)
    v.mayus.set_active(True); assert p.cuantos[1] == 3, p.cuantos; v.mayus.set_active(False); v.palabra.set_active(True); assert p.cuantos[1] == 5 - ('rojo2' in L.leer_orador(p.p.slides[2])); v.palabra.set_active(False); p.ir(0); l.sel = None; v._buscar(0); n = len(p.hechos)
    v.cambia.set_text('rojo oscuro'); v._reemplazar(False); r = p.dia.shapes[0].text_frame.paragraphs[0]; assert [(x.text, x.font.bold) for x in r.runs] == [('rojo oscuro', True), (' vivo, rojo claro', None)] and len(p.hechos) == n + 1 and p.cuantos == (2, 5), (p.cuantos, [x.text for x in r.runs])
    p.deshacer(); assert p.dia.shapes[0].text_frame.text == 'Rojo vivo, rojo claro'; v.cambia.set_text('azul'); assert p.reemplazar('rojo', 'azul', True) == 5 and len(p.hechos) == n + 1; assert p.dia.shapes[0].text_frame.text == 'azul vivo, azul claro' and L.leer_orador(p.dia) == o.texto() == 'Saludar al azul' and p.p.slides[1].shapes[-1].table.cell(1, 0).text == 'azul' and 'azul' in L.leer_orador(p.p.slides[2])
    p.deshacer(); assert p.p.slides[1].shapes[-1].table.cell(1, 0).text == 'ROJO' and L.leer_orador(p.p.slides[2]).count('rojo') == 1 and o.texto() == 'Saludar al rojo'; p.rehacer(); assert p.buscar('rojo') is False and p.reemplazar('rojo', 'x') == 0; v.barra_b.set_search_mode(False); yield; assert not p.hallados
    f = os.path.join(tmp, 'azul.pptx'); v._escribir(p, f); q = pptx.Presentation(f); assert L.leer_orador(q.slides[0]) == 'Saludar al azul' and q.slides[1].shapes[-1].table.cell(1, 0).text == 'azul'
    while p.deshacer(): pass
    assert len(p.p.slides) == 1 and not p.dia.has_notes_slide and o.texto() == ''
    while p.rehacer(): pass
    assert len(p.p.slides) == 3 and 'azul' in L.leer_orador(p.p.slides[2])
    v.set_default_size(420, 700); yield; yield; captura(v, '8t-notas-angosta'); m = p.barra_f.p['mas']; assert m.get_visible() and not p.barra_f.p['notas'].get_visible(); m.popup(); yield; yield; captura(m.get_popover(), '8u-mas-angosta'); m.popdown(); yield
    ok, c = m.compute_bounds(p.barra_f); assert c.get_x() + c.get_width() <= p.barra_f.get_width(), '«Más» no cabe en la ventana angosta'; p.activate_action('dia.menu', GLib.Variant('s', 'tema')); yield; yield; q = p.barra_f.p['tema'].get_popover(); assert q.get_visible(); q.popdown(); yield; yield
    p.modificado = False; v.tabs.close_page(v.tabs.get_selected_page()); v.set_default_size(920, 720); yield


def presentador(v):
    """Presentación: vista del presentador con un monitor y el reparto con dos."""
    import muestra_pptx as M, laminas as L, diapositivas as P
    f = os.path.join(tmp, 'pres.pptx'); q = M.muestra(); L.poner_orador(q.slides[0], 'Dar la bienvenida.\nPedir que apaguen los teléfonos.'); q.save(f); v.abrir_ruta(f); yield; yield; p = v.pag; assert p.orador.get_visible()
    v.activate_action('dia.presentador', None); yield; yield; s = p.presentando; a = s.oyentes[0]; assert not s.is_fullscreen() and s.get_visible() and a.get_visible() and a.notas.get_label().startswith('Dar la bienvenida') and a.cuenta.get_label() == '1 de 3'; captura(a, '8v-presentador')
    assert p.presentador() is a and p.presentar() is s; a.publico.ir(1); assert s.i == 1 and a.cuenta.get_label() == '2 de 3' and 'no tiene notas' in a.notas.get_label(); a._tecla(None, Gdk.KEY_Right, 0, Gdk.ModifierType(0)); assert s.i == 2; a._tecla(None, Gdk.KEY_Left, 0, Gdk.ModifierType(0)); assert s.i == 1
    a.empezo -= 65; a._pulso(); assert a.crono.get_label() in ('01:05', '01:06', '01:07'), a.crono.get_label(); a.pausar(); t = a.tiempo(); yield; assert a.tiempo() == t and a.pausa.get_label() == 'Seguir'; a.reiniciar(); assert a.crono.get_label() == '00:00'; a.pausar(); s.ir(1); yield; captura(a, '8w-presentador-ultima'); s.ir(1); assert a.cuenta.get_label() == 'Fin'
    a.set_default_size(420, 720); yield; yield; captura(a, '8x-presentador-angosto'); s.ir(-1); a.close(); yield; assert s.cerrada and not s.get_visible() and p.presentando is None and p.i == 2 and not a.pulso
    a = p.presentador(); yield; s = a.publico; s.close(); yield; assert not a.get_visible() and not a.pulso and p.presentando is None
    s = p.presentar(); yield; assert s.is_fullscreen() and not s.oyentes; s.close(); yield          # con un monitor, F5 como siempre
    # con dos monitores: el público en el otro. Aquí solo hay uno, así que se anota a cuál manda cada ventana
    m, m2, van = P.monitores(p)[0], object(), []; bien = P.monitores, Gtk.Window.fullscreen_on_monitor; P.monitores = lambda w: [m, m2]; P.Proyector.fullscreen_on_monitor = lambda s, x: van.append(('público', x)); P.Presentador.fullscreen_on_monitor = lambda s, x: van.append(('presentador', x))
    s = p.presentar(0); a = s.oyentes[0]; yield; assert van == [('presentador', m), ('público', m2)] and s.i == 0 and not s.get_decorated(); a.cambiar_pantalla(); assert van[2:] == [('presentador', m2), ('público', m)]; del P.Proyector.fullscreen_on_monitor, P.Presentador.fullscreen_on_monitor; P.monitores = bien[0]
    p.modificado = False; v.tabs.close_page(v.tabs.get_selected_page()); yield; yield; assert s.cerrada and not a.get_visible(), 'cerrar la pestaña debe terminar la presentación'


def herramientas(v):
    import openpyxl
    from PIL import Image
    v.set_default_size(1500, 760); v.nuevo('xlsx'); yield; p = v.pag; r = p.r
    assert p.barra_f.c.get_halign() == Gtk.Align.FILL
    assert all(p.barra_f.p[n].get_hexpand() for n in ('editar', 'insertar', 'quitar'))
    assert p.barra_f.p['insertar'].l.get_text() == 'Insertar'
    for i, f in enumerate([['Mes', 'Ingresos', 'Gastos'], ['Enero', '$52,000', '$31,500'], ['Febrero', '$48,500', '$35,200'], ['Marzo', '$61,000', '$33,900'], ['Abril', '$58,300', '$40,100'], ['Mayo', '$66,700', '$38,400']], 1):
        for j, t in enumerate(f, 1): p.escribir((i, j), t)
    p.borde('todos'); p.deshacer(); r.ir(7, 2); p.funcion('SUMA'); assert r.ed.get_text() == '=SUMA(B2:B6)', r.ed.get_text(); r.terminar(); assert p.l.valor(p.h, 7, 2)[0] == 286500; r.ir(2, 3); r.ir(6, 3, True); p.funcion('PROMEDIO'); assert p.h['C7'].value == '=AVERAGE(C2:C6)'; p.deshacer(); p.deshacer()
    r.ir(1, 1); p.como_tabla(); r.ir(1, 1); p.tomar_formato(); r.ir(9, 1); p.aplicar_brocha(); assert p.h['A9'].font.b and p.h['A9'].fill.fgColor.rgb == 'FF63C794'; p.deshacer()
    r.ir(3, 2); p.insertar_grafica('barras'); yield; p.insertar_grafica('pastel'); g = r.graf; x, y, w, h = r.caja_de(g); p.l.lista(p.h._charts, lambda: setattr(g, 'anchor', P_ancla(r, r.mf + 20, r.y(9), 420, 250))); p.deshacer(); p.rehacer(); p.cambiado()
    r.ir(3, 2); p.insertar_grafica('lineas'); g = r.graf; g.anchor = P_ancla(r, r.x(6) + 30, r.y(12), 440, 250); p.enlace('ejemplo.mx'); p.poner_comentario((4, 2), 'Revisar con Ana'); r.ir(8, 5); p.escribir((8, 5), 'Girado'); r.ir(8, 5); p.girar(45); yield; yield; captura(v, '6d-herramientas'); assert len(p.h._charts) == 3 and r.ayudas
    f = os.path.join(tmp, 'g.xlsx'); v._escribir(p, f); w = openpyxl.load_workbook(f).active; assert len(w._charts) == 3 and w['B4'].comment.text == 'Revisar con Ana' and w['B3'].hyperlink.target == 'https://ejemplo.mx' and w['E8'].alignment.textRotation == 45
    open(os.path.join(salida, 'g.xlsx'), 'wb').write(open(f, 'rb').read()); g = os.path.join(tmp, 'g2.xlsx'); os.rename(f, g); Image.new('RGB', (120, 60), (90, 150, 220)).save(os.path.join(tmp, 'l.png')); w = openpyxl.load_workbook(g); w.active.add_image(openpyxl.drawing.image.Image(os.path.join(tmp, 'l.png')), 'H1'); w.save(g)
    v.abrir_ruta(g); yield; yield; q = v.pag; assert q.riesgos() == [] and len(q.h._charts) == 3, q.riesgos(); captura(v, '6e-reabierta'); q.r.graf = q.h._charts[0]; q.quitar_grafica(); assert len(q.h._charts) == 2; q.deshacer(); assert len(q.h._charts) == 3; q.r.ir(4, 2); q.comentar(); yield; q.p_nota.popdown(); yield
    for t in v.paginas():
        if t.get_child() in (p, q): t.get_child().modificado = False; v.tabs.close_page(t)
    v.set_default_size(920, 720); yield


def datos(v):
    """Reglas de color, listas desplegables, reemplazar, CSV y mover filas en una hoja que trae de todo."""
    import openpyxl, reglas as Q
    from prueba_libro_estructura import completo
    avisos = []; v.set_default_size(1500, 760); f = os.path.join(tmp, 'completo.xlsx'); completo().save(f); v.abrir_ruta(f); yield; yield
    p = v.pag; r = p.r; p.avisar = avisos.append; assert p.l.formato_de(p.h, 6, 3)['fondo'] == 'FFC7CE', 'las reglas del archivo se ven'
    r.ir(6, 3); v.activate_action('hoja.masfila', None); assert p.h.tables['Ventas'].ref == 'B3:E9' and not avisos, avisos
    p.deshacer()
    assert p.h.tables['Ventas'].ref == 'B3:E8'
    r.ir(3, 2)
    p.filas('f', -1)
    assert 'encabezado de la tabla' in avisos.pop() and p.h['B3'].value == 'Mes'
    r.ir(5, 7)
    assert r.boton_lista()
    p.escribir((5, 7), 'Coco')
    assert 'no está en la lista' in avisos.pop() and p.h['G5'].value is None
    p.escribir((5, 7), 'luz')
    assert p.h['G5'].value == 'luz' and not avisos
    x, y, w, h = r.boton_lista(); r._baja(type('G', (), {'get_current_event_state': lambda s: Gdk.ModifierType(0)})(), x + 5, y + 5); yield; yield
    assert p.p_lista.get_visible() and r.arrastre is None
    captura(v, 'd1-lista')
    captura(p.p_lista, 'd1b-lista')
    p.p_lista.elige(p.p_lista.l.get_row_at_index(1))
    yield
    assert p.h['G5'].value == 'Agua', p.h['G5'].value
    assert r._tecla(None, Gdk.KEY_Down, 0, Gdk.ModifierType.ALT_MASK); yield; p.p_lista.popdown(); yield
    # crear desde los diálogos
    r.ir(2, 11)
    r.ir(8, 11, True)
    v.activate_action('hoja.lista', None)
    yield
    yield
    d = p.d_lista
    captura(v, 'd2-lista-nueva')
    d.filas[0].set_text('Alta, Media, Baja')
    d.listo()
    yield
    r.ir(2, 11)
    p.elegir_de_lista()
    yield
    p.p_lista.elige(p.p_lista.l.get_row_at_index(2))
    yield
    assert p.h['K2'].value == 'Baja' and Q.lista_en(p.h, 8, 11)
    r.ir(2, 11); r.ir(3, 11, True); v.activate_action('hoja.quitalista', None); assert not Q.lista_en(p.h, 2, 11) and Q.lista_en(p.h, 4, 11)
    n = len(Q.todas(p.h))
    r.ir(4, 8)
    r.ir(6, 8, True)
    p.activate_action('hoja.regla', GLib.Variant('s', 'contiene'))
    yield
    yield
    d = p.d_regla
    captura(v, 'd3-regla')
    d.filas[1].set_text('')
    assert d.listo() is None and avisos.pop()
    d.filas[1].set_text('ga')
    d.filas[3].set_selected(2)
    d.listo()
    yield
    assert len(Q.todas(p.h)) == n + 1 and p.l.formato_de(p.h, 6, 8)['fondo'] == 'C6EFCE'
    v.activate_action('hoja.reglas', None)
    yield
    yield
    captura(v, 'd4-reglas')
    d = p.d_reglas
    assert len(d.filas) == n + 1
    d.quitar(0)
    assert len(d.filas) == n and not p.l.formato_de(p.h, 6, 8)
    d.close()
    yield
    p.deshacer()
    r.ir(1, 1)
    yield
    captura(v, 'd5-hoja')
    r.ir(4, 8); r.ir(6, 8, True); v.activate_action('hoja.quitareglas', None); assert not p.l.formato_de(p.h, 6, 8)
    # reemplazar desde la ventana
    v.nuevo('xlsx'); yield; q = v.pag; q.avisar = avisos.append
    for i, t in enumerate(('luz y sol', 'Luz', '=A1&"luz"', 'traslúcido luz'), 1): q.escribir((i, 1), t)
    q.r.ir(1, 1); q.escribir((6, 1), 'luz'); q.h.row_dimensions[6].hidden = True; q.r.refrescar(); k = len(q.l.hechos)
    v.abrir_busqueda(True); v.busca.set_text('luz'); v._buscar(0); assert v.cuenta.get_label() == '1 de 5' and v.mayus.get_visible(), v.cuenta.get_label()
    v.cambia.set_text('sal'); v._reemplazar(False); assert q.h['A1'].value == 'sal y sol' and q.r.act == (2, 1) and q.h['A2'].value == 'Luz', q.r.act
    v.mayus.set_active(True)
    assert q.cuantos[1] == 3, q.cuantos
    v.mayus.set_active(False)
    v._reemplazar(True)
    assert [q.h.cell(i, 1).value for i in (1, 2, 3, 4, 6)] == ['sal y sol', 'sal', '=A1&"luz"', 'traslúcido sal', 'luz']
    assert avisos == ['Sin cambiar: 1 con fórmula, 1 escondidas'], avisos
    avisos.clear()
    assert len(q.l.hechos) == k + 2
    q.deshacer()
    assert q.h['A2'].value == 'Luz' and q.h['A4'].value == 'traslúcido luz'
    q.r.ir(3, 1)
    assert q.reemplazar('luz', 'x') == 0 and q.h['A3'].value == '=A1&"luz"' and 'fórmula' in avisos.pop() and q.r.act == (4, 1)
    v.barra_b.set_search_mode(False)
    yield
    # CSV
    g = os.path.join(tmp, 'gastos.csv')
    open(g, 'wb').write('Código;Año\n007;1,5\n'.encode('cp1252'))
    v.abrir_ruta(g)
    yield
    yield
    c = v.pag
    assert c is not q and c.ruta is None and c.modificado and v._nombre(c) == 'gastos.xlsx'
    assert (c.h['A1'].value, c.h['A2'].value, c.h['B2'].value) == ('Código', '007', 1.5)
    captura(v, 'd6-csv')
    c.escribir((3, 2), '=B2*2')
    c.a_csv(g)
    assert open(g, 'rb').read() == '\ufeffCódigo,Año\r\n007,1.5\r\n,3\r\n'.encode()
    elegido = []; v._elegir = lambda n, e, al, p: (elegido.append(n), al(g)); v.activate_action('hoja.csv', None); assert elegido == ['gastos.csv']
    c.hoja_nueva()
    preguntas = []
    viejo = v._preguntar
    v._preguntar = lambda *a: (preguntas.append(a[0]), a[3]('si'))
    c.exportar_csv()
    assert preguntas == ['Solo se exporta «Hoja 1»'] and len(elegido) == 2, preguntas
    del v._elegir, v._preguntar
    # en ventana angosta todo sigue en «Más»
    v.tabs.set_selected_page(next(t for t in v.paginas() if t.get_child() is p))
    v.set_default_size(620, 700)
    yield
    yield
    yield
    assert not p.barra_f.p['reglas'].get_visible() and p.barra_f.p['mas'].get_visible(), (v.get_width(), p.barra_f.get_width(), v.is_maximized())
    m = p.barra_f.p['mas']
    m.popup()
    yield
    yield
    ts = [w.get_label() for w in hijos(m.get_popover()) if isinstance(w, Gtk.Label)]
    captura(v, 'd7-angosta')
    m.popdown()
    yield
    for t in ('Formato condicional…', 'Crear o cambiar lista…', 'Exportar esta hoja a CSV…', 'Filas arriba'): assert t in ts, (t, ts)
    v.set_default_size(1700, 760)
    yield
    yield
    assert p.barra_f.p['reglas'].get_visible()
    captura(v, 'd8-ancha')
    m = p.barra_f.p['reglas']
    m.popup()
    yield
    yield
    captura(m.get_popover(), 'd9-menu')
    m.popdown()
    yield
    for t in v.paginas():
        if t.get_child() in (p, q, c): t.get_child().modificado = False; v.tabs.close_page(t)
    v.set_default_size(920, 720); yield


def autoguardado(v):
    import docx, openpyxl
    def espera(t):
        f = time.time() + t
        while time.time() < f: GLib.MainContext.default().iteration(False)
    a = v.app; d = v.tiempo_guardado(); yield; yield; captura(v, '7z-tiempo'); sw, n, u = d.filas; assert a.auto() == (True, 30); u.set_selected(1); n.set_value(2); assert a.auto() == (True, 120), a.auto(); u.set_selected(0); n.set_value(5); assert a.auto() == (True, 5), a.auto(); d.close(); yield
    v.nuevo('docx'); p = v.pag; f = os.path.join(tmp, 'auto.docx'); v._escribir(p, f); w = lambda t: (p.b.begin_user_action(), p.b.insert_at_cursor(t), p.b.end_user_action()); leer = lambda: docx.Document(f).paragraphs[0].text
    w('uno'); espera(3); assert leer() == '' and p.modificado; espera(3); assert leer() == 'uno' and not p.modificado, leer(); assert 'Guardado a las' in v.titulo.get_subtitle(); captura(v, '7y-guardado')
    w(' dos'); a.ultimo = time.monotonic() + 6; espera(6); assert leer() == 'uno', 'no esperó la pausa'; espera(5); assert leer() == 'uno dos', leer()
    docx.Document(f).save(f); os.utime(f, (1, 1)); w(' tres'); espera(6); assert p.pausa and leer() == 'uno dos', 'pisó un archivo ajeno'; v._escribir(p, f); assert not p.pausa and leer() == 'uno dos tres'
    a.poner_auto(False, 5); w(' no'); espera(6); assert leer() == 'uno dos tres'; a.poner_auto(True, 5); espera(6); assert leer() == 'uno dos tres no'
    v.nuevo('xlsx'); q = v.pag; g = os.path.join(tmp, 'auto.xlsx'); v._escribir(q, g); q.escribir((1, 1), '5'); q.r.ir(2, 1); q.r.editar('a medias'); espera(7); assert q.r.ed.get_visible() and q.modificado; q.r.terminar(); espera(3); x = openpyxl.load_workbook(g).active; assert x['A1'].value == 5 and x['A2'].value == 'a medias'
    v.nuevo('docx'); z = v.pag; z.b.begin_user_action(); z.b.insert_at_cursor('sin nombre'); z.b.end_user_action(); assert not z._auto; a.poner_auto(True, 30)
    for t in v.paginas():
        if t.get_child() in (p, q, z): t.get_child().modificado = False; v.tabs.close_page(t)
    yield


def atajos(v):
    """Atajos de hoja y diapositivas: cada tecla llega a su acción, no choca con las de la ventana y la acción hace lo que dice."""
    app, errores = v.get_application(), []
    gancho = sys.excepthook; sys.excepthook = lambda *e: (errores.append(e), traceback.print_exception(*e))
    for g, l in (('doc', ATAJOS_DOC), ('hoja', ATAJOS_HOJA), ('dia', ATAJOS_DIA)):
        for a, k in l.items():
            for x in (k if isinstance(k, list) else [k]):
                hay = app.get_actions_for_accel(sistema.tecla(x)); assert Gio.Action.print_detailed_name(*Gio.Action.parse_detailed_name(g + '.' + a)[-2:]) in hay, (x, hay)
                assert not [h for h in hay if h.split('.')[0] in ('win', 'app')], (x, hay)
    # Entre todos los grupos: win y app siempre valen; de doc, hoja y dia solo hay uno a la vez
    usos = {}
    for a in app.list_action_descriptions():
        for x in app.get_accels_for_action(a): usos.setdefault(tuple(Gtk.accelerator_parse(x)[-2:]), []).append(a)
    for k, l in usos.items():
        gs = [a.split('.')[0] for a in l]
        assert len(gs) == len(set(gs)) and (len(gs) == 1 or not {'win', 'app'} & set(gs)), (Gtk.accelerator_name(*k), l)
    assert app.get_actions_for_accel(sistema.tecla(sistema.CONFIGURACION)) == ['win.configuracion'] and app.get_actions_for_accel(sistema.tecla(sistema.SUBINDICE)) == ['doc.sub']
    otras = quietas(v); v.atajos(); yield; yield; captura(v, 'a-atajos'); v.get_visible_dialog().close(); yield
    v.nuevo('docx'); yield; p = v.pag; p.b.insert_at_cursor('uno dos uno'); p.b.select_range(p.b.get_start_iter(), p.b.get_iter_at_offset(3))
    v.activate_action('doc.sub', None); yield; assert p.lineas()[0].segs[0][1].count('subscript') == 1, p.lineas()[0].segs
    v.activate_action('win.reemplazar', None); yield; assert v.barra_b.get_search_mode() and v.fila_r.get_mapped() and v.mayus.get_mapped()
    v.busca.set_text('UNO'); v.cambia.set_text('tres'); v._reemplazar(True); assert p.lineas()[0].texto == 'tres dos tres', p.lineas()[0].texto

    class Sin(Pagina):          # una página que solo sabe buscar
        ext = '.xlsx'
        def buscar(s, t, d=1): return True
        def enfocar(s): pass
    class Con(Sin):
        def __init__(s): super().__init__(); s.busca_op = {'mayus': False, 'palabra': False}; s.pedidos = []
        def reemplazar(s, t, nuevo, todo=False): s.pedidos.append((t, nuevo, todo, dict(s.busca_op))); return 2
    v.agregar(Sin()); yield; assert not v.fila_r.get_mapped() and not v.mayus.get_mapped() and not v.lookup_action('reemplazar').get_enabled()
    q = v.agregar(Con()); yield; v.barra_b.set_search_mode(False); v.activate_action('win.reemplazar', None); yield; assert v.fila_r.get_mapped() and v.palabra.get_mapped()
    v.busca.set_text('a'); v.cambia.set_text('b'); v.mayus.set_active(True); v._reemplazar(True); assert q.pedidos == [('a', 'b', True, {'mayus': True, 'palabra': False})], q.pedidos
    v.mayus.set_active(False); v.ver_r.set_active(False); v.barra_b.set_search_mode(False)
    cierra(v, otras); yield
    v.set_default_size(1500, 760); v.nuevo('xlsx'); yield; yield; p = v.pag; c = lambda f, k: p.h.cell(row=f, column=k).value
    p.escribir((1, 1), '5'); p.r.ir(1, 1); p.activate_action('hoja.masfila', None); assert c(2, 1) == 5, c(2, 1)
    p.r.ir(2, 1); p.activate_action('hoja.mascol', None); assert c(2, 2) == 5
    p.r.ir(2, 2); v.activate_action('hoja.porcentaje', None); assert p.h.cell(row=2, column=2).number_format == '0%', 'la ventana no ve hoja.*: los atajos no llegarían'
    p.activate_action('hoja.bordes', None); assert p.h.cell(row=2, column=2).border.left.style
    p.activate_action('hoja.alinear', GLib.Variant('s', 'center')); assert p.h.cell(row=2, column=2).alignment.horizontal == 'center'
    p.r.ir(1, 1); p.activate_action('hoja.quitafila', None); assert c(1, 2) == 5
    n = len(p.l.w.worksheets); p.activate_action('hoja.hoja-nueva', None); yield; assert len(p.l.w.worksheets) == n + 1
    for a in ('masfila-abajo', 'mascol-der', 'quitacol', 'az', 'za', 'unir', 'unir', 'fijar', 'fijar', 'filtro', 'filtro', 'ajustar', 'moneda', 'menosd', 'masd', 'sinbordes', 'valores', 'grafica', 'limpiar'):
        p.activate_action('hoja.' + a, None)
    yield
    for m in ('fondo', 'color', 'num', 'borde'):
        p.activate_action('hoja.menu', GLib.Variant('s', m)); yield; q = p.barra_f.p[m].get_popover(); fin = time.time() + 5
        while not q.get_visible() and time.time() < fin: yield
        assert q.get_visible(), m; q.popdown(); yield
    v.nuevo('pptx'); yield; yield; p = v.pag; n = len(p.p.slides)
    v.activate_action('dia.agregar', None); yield; assert len(p.p.slides) == n + 1 and p.i == n, 'la ventana no ve dia.*'
    p.activate_action('dia.duplicar', None); yield; assert len(p.p.slides) == n + 2
    i = p.i; p.activate_action('dia.subir', None); yield; assert p.i == i - 1; p.activate_action('dia.bajar', None); yield; assert p.i == i
    p.activate_action('dia.quitar', None); yield; assert len(p.p.slides) == n + 1
    k = len(p.dia.shapes); p.activate_action('dia.tabla', None); yield; assert len(p.dia.shapes) == k + 1
    p.activate_action('dia.texto', None); yield; p.lz.usar(None)
    p.lz.sel = p.dia.shapes[0].shape_id; p.activate_action('dia.alinear', GLib.Variant('s', 'ctr')); yield
    for m in ('fondo', 'diseno', 'tema', 'trans', 'forma'):
        p.activate_action('dia.menu', GLib.Variant('s', m)); yield; q = p.barra_f.p[m].get_popover(); fin = time.time() + 5
        while not q.get_visible() and time.time() < fin: yield
        assert q.get_visible(), m; q.popdown(); yield
    sys.excepthook = gancho; assert not errores, errores
    for t in v.paginas(): t.get_child().modificado = False


def en_carpeta(carpeta):
    """Lleva el selector abierto a esa carpeta; mientras carga la suya puede ignorarlo, así que se insiste hasta que esté."""
    import elegir
    d, = elegir._abiertos
    lista = lambda: d.get_file() and os.path.dirname(d.get_file().get_path() or '') == carpeta
    fin = time.time() + 15
    while not lista():
        assert time.time() < fin, 'el selector no llegó a ' + carpeta
        d.set_current_folder(Gio.File.new_for_path(carpeta))
        otra = time.time() + .5
        while time.time() < otra and not lista(): GLib.MainContext.default().iteration(False)


def dialogos(v):
    """Guardar, exportar y abrir pasando por el selector de archivos propio, pulsando su botón."""
    import elegir, docx, zipfile
    antes = elegir.PROPIO
    elegir.PROPIO = True
    casa = os.path.join(tmp, 'mis archivos'); os.makedirs(casa, exist_ok=True)
    def selector(respuesta=Gtk.ResponseType.ACCEPT):
        """Pulsa el botón. Mientras carga la carpeta GTK no hace caso y el diálogo sigue abierto: se pulsa otra vez."""
        d, = elegir._abiertos; assert d.get_visible(); fin = time.time() + 15
        while d in elegir._abiertos and time.time() < fin: d.response(respuesta); yield
        assert d not in elegir._abiertos, 'el selector no se cerró'
    def en_casa():
        """Cambia de carpeta y espera a que el selector termine de cargarla: lo hace por su cuenta."""
        d, = elegir._abiertos
        yield; d.set_current_folder(Gio.File.new_for_path(casa)); fin = time.time() + 10
        while not (d.get_current_folder() and d.get_current_folder().get_path() == casa) and time.time() < fin: yield
        yield; assert d.get_current_folder().get_path() == casa
    for e in ('docx', 'xlsx', 'pptx'):
        v.nuevo(e); yield
        p = v.pag; p.modificado = True; v.guardar(); yield; yield from en_casa()
        yield from selector(Gtk.ResponseType.CANCEL); assert not p.ruta and p.modificado and not elegir._abiertos, 'cancelar no guarda'
        v.guardar(); yield; yield from en_casa(); yield from selector(); yield
        assert p.ruta and os.path.dirname(p.ruta) == casa and not p.modificado, p.ruta
        assert zipfile.ZipFile(p.ruta).testzip() is None
    v.pdf(); yield; yield from selector(); yield; yield
    pdf = [x for x in os.listdir(casa) if x.endswith('.pdf')]; assert pdf and open(os.path.join(casa, pdf[0]), 'rb').read(4) == b'%PDF'
    v.nuevo('docx'); yield
    antes_pdf = len(pdf); v.pdf(); yield; yield from en_casa(); yield from selector(); yield; yield
    assert not v.get_visible_dialog() and len([x for x in os.listdir(casa) if x.endswith('.pdf')]) == antes_pdf + 1
    v.pag.modificado = False; f = os.path.join(casa, 'abrir ésta.docx'); docx.Document().save(f); n = len(v.paginas())
    v.abrir(); yield; d, = elegir._abiertos; d.set_file(Gio.File.new_for_path(f)); yield; yield; yield from selector(); yield
    assert len(v.paginas()) == n + 1 and v.pag.ruta == f
    elegir.PROPIO = antes


def pdfs(v):
    """PDF e impresión de documentos y hojas sin LibreOffice: no dependen de la vista ni tocan el documento."""
    import elegir, leer_pdf, muestra_pdf as M
    from openpyxl import Workbook
    otras, propio, avisar, dichos = quietas(v), elegir.PROPIO, v.avisar, []
    elegir.PROPIO, v.avisar = True, dichos.append
    def bytes_de(p):
        f = os.path.join(tmp, 'comparar.pdf'); p.a_pdf(f)
        return [d for c, d in leer_pdf._abrir(f).values() if b'/ObjStm' not in c and b'/XRef' not in c]          # todo menos la fecha
    def espera(que, s=20):
        fin = time.time() + s
        while not que() and time.time() < fin: GLib.MainContext.default().iteration(False)
        assert que(), 'no llegó'
    d = os.path.join(tmp, 'para pdf.docx'); M.documento().d.save(d); h = os.path.join(tmp, 'para pdf.xlsx'); M.libro().guardar(h)
    for ruta, n in ((d, 16), (h, 11)):
        v.abrir_ruta(ruta); yield; yield; p = v.pag; assert p.ruta == ruta
        if p.ext == '.docx':
            p.b.select_range(p.b.get_iter_at_offset(3), p.b.get_iter_at_offset(40)); vista = lambda: (p.b.get_insert and p.b.get_iter_at_mark(p.b.get_insert()).get_offset(), p.b.get_iter_at_mark(p.b.get_selection_bound()).get_offset(), p.modificado)
        else: p.r.poner_sel((2, 1, 9, 3)); vista = lambda: (p.r.sel, p.r.act, p.h.title, p.modificado, p.r.vadjustment.get_value())
        antes = vista(); uno = bytes_de(p); assert bytes_de(p) == uno; assert vista() == antes and not p.modificado, (antes, vista())
        assert abs(len(leer_pdf.paginas(os.path.join(tmp, 'comparar.pdf'))) - n) <= 1
        p.zoom(1); p.zoom(1); p.buscar('a'); Adw.StyleManager.get_default().set_color_scheme(Adw.ColorScheme.FORCE_DARK); yield; yield
        assert bytes_de(p) == uno, 'el PDF cambió con el zoom, la búsqueda o el modo oscuro'
        Adw.StyleManager.get_default().set_color_scheme(Adw.ColorScheme.FORCE_LIGHT); p.zoom(0); yield
        # imprimir: el diálogo de GTK, cancelado y luego a un archivo
        v.imprimir(); espera(lambda: elegir._abiertos); w, = elegir._abiertos; assert type(w).__name__ == 'PrintUnixDialog'; yield; yield; w.response(Gtk.ResponseType.CANCEL); yield; assert not elegir._abiertos and not v.get_visible_dialog()
        impresoras = []; Gtk.enumerate_printers(lambda q, _: impresoras.append(q) and False, None, True)
        virtual = next(q for q in impresoras if q.is_virtual()); salio = os.path.join(tmp, 'impreso.pdf'); g = Gtk.PrintSettings(); g.set('output-uri', GLib.filename_to_uri(salio)); g.set('output-file-format', 'pdf')
        class Elegida(Gtk.PrintUnixDialog):
            def get_selected_printer(s): return virtual
            def get_settings(s): return g
        clase, Gtk.PrintUnixDialog = Gtk.PrintUnixDialog, Elegida; v.imprimir(); espera(lambda: elegir._abiertos); w, = elegir._abiertos; yield; w.response(Gtk.ResponseType.OK); espera(lambda: 'Enviado a imprimir' in dichos); Gtk.PrintUnixDialog = clase; dichos.clear()
        assert len(leer_pdf.paginas(salio)) == len(leer_pdf.paginas(os.path.join(tmp, 'comparar.pdf'))) and not elegir._abiertos; os.unlink(salio)
    # el portal del escritorio falla: se usa el diálogo de GTK, y si tampoco se puede, se dice
    class Portal:
        def __init__(s, **k): pass
        def print_file(s, w, _, f, c, al): GLib.idle_add(lambda: al(s, None) and False)
        def print_file_finish(s, r): raise GLib.Error.new_literal(Gtk.dialog_error_quark(), 'sin portal', Gtk.DialogError.FAILED)
    clase, Gtk.PrintDialog, elegir.PROPIO = Gtk.PrintDialog, Portal, False; v.imprimir(); espera(lambda: elegir._abiertos); w, = elegir._abiertos; w.response(Gtk.ResponseType.OK); yield; yield
    x = v.get_visible_dialog(); assert x.get_heading() == 'No se pudo imprimir' and 'impresora' in x.get_body(), x; captura(v, 'p0-sin-imprimir'); x.close(); yield; yield; Gtk.PrintDialog, elegir.PROPIO = clase, True
    # una hoja grande: avance a la vista, sin edición mientras tanto, y se puede cancelar
    from libro import Libro
    w = Workbook()
    for i in range(12000): w.active.append(['fila %d' % i, i, i * 1.5, 'x'])
    p = O.crear('.xlsx', None, Libro(w)); v.agregar(p); yield; yield; listo = []; v._a_pdf(p, lambda r: listo.append(len(leer_pdf.paginas(r)))); x = v.get_visible_dialog(); assert x.get_heading() == 'Creando el PDF' and not v.get_action_enabled('deshacer')
    espera(lambda: x.get_extra_child().get_fraction() > .4); assert 'Página' in x.get_extra_child().get_text(); captura(v, 'p1-avance'); assert v.get_visible_dialog() is x; espera(lambda: listo, 60); assert listo[0] > 100 and v.get_action_enabled('deshacer'); yield; yield; assert not v.get_visible_dialog()
    v._a_pdf(p, listo.append); yield; v.get_visible_dialog().close(); espera(lambda: 'PDF cancelado' in dichos); assert len(listo) == 1; yield; yield
    # si algo no se puede dibujar, se dice
    p.pasos_pdf = lambda f: iter(lambda: 1 / 0, 1); v._a_pdf(p, listo.append); yield; x = v.get_visible_dialog(); assert x.get_heading() == 'No se pudo crear el PDF' and len(listo) == 1; x.close(); yield; yield
    elegir.PROPIO = propio; del v.avisar; cierra(v, otras); yield


def formatos(v):
    """Exportar y abrir otros formatos sin LibreOffice, sin cambiar el documento abierto."""
    import elegir, zipfile
    from muestra_formatos import completo
    antes = elegir.PROPIO
    elegir.PROPIO = True
    otras, dichos = quietas(v), []
    avisar = v.avisar
    v.avisar = lambda t: (dichos.append(t), avisar(t))[1]
    casa = os.path.join(tmp, 'exportados')
    os.makedirs(casa)

    def hasta(listo, que):
        fin = time.time() + 20
        while not listo():
            assert time.time() < fin, (que, dichos)
            yield

    def acepta(carpeta):
        en_carpeta(carpeta)
        d, = elegir._abiertos
        fin = time.time() + 15
        while d in elegir._abiertos:          # mientras carga la carpeta GTK no hace caso: se pulsa otra vez
            assert time.time() < fin, 'el selector no se cerró'
            d.response(Gtk.ResponseType.ACCEPT)
            yield

    v.abrir_ruta(completo(casa)); yield; yield
    p = v.pag
    ruta, foto = p.ruta, [x.firma() for x in p.lineas()]
    for e in ('odt', 'rtf', 'txt', 'html', 'epub'):
        dichos.clear()
        v.exportar(e); yield
        yield from acepta(casa)
        yield from hasta(lambda: any('Copia guardada' in x for x in dichos), e)
        yield
        assert os.path.getsize(os.path.join(casa, 'completo.' + e)) > 100, e
        d = v.get_visible_dialog()
        assert bool(d) == (e in ('txt', 'html', 'epub')), e
        if d:
            assert 'comentarios' in d.get_body(), d.get_body()
            if e == 'html': yield; captura(v, 'f-aviso-exportar')
            d.close(); yield; yield
        assert v.pag is p and not p.modificado and p.ruta == ruta and [x.firma() for x in p.lineas()] == foto, e
    p.b.place_cursor(p.b.get_end_iter()); p.b.begin_user_action(); p.b.insert_at_cursor('más'); p.b.end_user_action()
    dichos.clear(); v.exportar('txt'); yield
    os.makedirs(os.path.join(casa, 'otra'))
    yield from acepta(os.path.join(casa, 'otra'))
    yield from hasta(lambda: any('Copia guardada' in x for x in dichos), 'otro')
    assert p.modificado and p.ruta == ruta, 'exportar no guarda el documento'
    yield; v.get_visible_dialog().close(); yield; yield

    muestras = os.path.join(AQUI, 'muestras')
    for f in [os.path.join(casa, 'completo.odt'), os.path.join(casa, 'completo.rtf')] + [os.path.join(muestras, 'libreoffice.' + e) for e in ('doc', 'odt', 'rtf')]:
        n = len(v.paginas())
        v.abrir_ruta(f)
        yield from hasta(lambda: len(v.paginas()) > n, f)
        yield; yield
        q = v.pag
        assert not q.ruta and q.modificado and q.ext == '.docx' and v._nombre(q) == os.path.splitext(os.path.basename(f))[0] + '.docx', f
        assert 'Informe de prueba' in q.b.get_text(*q.b.get_bounds(), False) and '1.' in q.marcas(), f
        yield; captura(v, 'f-' + os.path.basename(f).replace('.', '-'))
        g = os.path.join(casa, 'guardado.docx'); q.guardar(g); assert zipfile.ZipFile(g).testzip() is None

    n = len(v.paginas())
    for nombre, datos, dice in (('roto.doc', bytes(range(256)) * 9, 'dañado'), ('vacío.odt', b'', 'vacío'), ('hoja.rtf', b'%PDF-1.7', 'PDF')):
        f = os.path.join(casa, nombre)
        with open(f, 'wb') as x: x.write(datos)
        dichos.clear(); v.abrir_ruta(f)
        yield from hasta(lambda: any(dice in x and nombre in x for x in dichos), nombre)
    dichos.clear(); v.abrir_ruta(os.path.join(casa, 'no está.doc'))
    yield from hasta(lambda: any('Ya no existe' in x for x in dichos), 'no está')
    f = os.path.join(casa, 'página.doc')
    with open(f, 'wb') as x: x.write(b'<html><p>hola<img src="http://malo.example/x.png"></html>')
    v.abrir_ruta(f)
    yield from hasta(lambda: len(v.paginas()) > n, f)
    yield; yield
    d = v.get_visible_dialog(); assert 'imágenes' in d.get_body(); captura(v, 'f-aviso-abrir'); d.close(); yield; yield
    v.avisar = avisar
    cierra(v, otras)
    elegir.PROPIO = antes


def quietas(v):
    """Las pestañas de otras partes: ya sin cambios ni copias de respaldo."""
    l = [t.get_child() for t in v.paginas()]
    for p in l: p.modificado = False; v.app.quitar_copia(p)
    return l


def cierra(v, menos):
    for t in v.paginas():
        if t.get_child() not in menos: t.get_child().modificado = False; v.tabs.close_page(t)


def angosta(v):
    """Un menú que no cabe en la barra se abre igual con su atajo; el aviso de F10 solo sale con la barra oculta."""
    v.set_default_size(420, 700); dichos, ocultos, otras = [], [], quietas(v)
    for e, g, m in (('xlsx', 'hoja', 'borde'), ('xlsx', 'hoja', 'num'), ('pptx', 'dia', 'fondo'), ('pptx', 'dia', 'trans')):
        if not v.pag or v.pag in otras or v.pag.ext[1:] != e: v.nuevo(e); yield; yield; yield
        p = v.pag; b = p.barra_f.p[m]; p.avisar = dichos.append
        fuera = not b.get_visible(); ocultos.append(fuera); v.activate_action(g + '.menu', GLib.Variant('s', m)); yield; yield
        assert b.get_popover().get_mapped() and not dichos, (m, fuera, dichos); captura(v, 'n-angosta-' + m)
        b.get_popover().popdown(); yield; yield; assert b.get_visible() != fuera and p.barra_f.temporal is None, (m, fuera)
    assert any(ocultos), 'la ventana no era angosta'
    v.fb.set_active(False); yield; v.activate_action('dia.menu', GLib.Variant('s', 'fondo')); yield; assert len(dichos) == 1 and 'F10' in dichos[0], dichos
    v.fb.set_active(True); yield; cierra(v, otras)
    v.set_default_size(920, 720); yield


CAIDA = '''
import os, sys, signal, time
sys.path[:0] = [%r]
import oficina as O
from comun import *
from gi.repository import Gio, GLib
O.App.CADA = 1
app = O.App(Gio.ApplicationFlags.NON_UNIQUE); O.App.do_activate = lambda s: None
def escribe(p, t): p.b.begin_user_action(); p.b.insert_at_cursor(t); p.b.end_user_action()
def inicio(a):
    v = O.Ventana(app); v.present(); v.app.ajustes(auto=False)
    v.nuevo('docx'); escribe(v.pag, 'Carta sin nombre'); v.abrir_ruta(sys.argv[1]); escribe(v.pag, 'CAMBIO '); v.nuevo('pptx'); q = v.pag
    q.lz.sel = q.dia.shapes[0].shape_id; q.lz.escribir('Lámina'); q.lz.terminar()
    antes = [(t.get_child().ruta, t.get_child().modificado, t.get_title()) for t in v.paginas()]
    def mira():
        if not all(t.get_child().con_copia for t in v.paginas()): return True
        assert antes == [(t.get_child().ruta, t.get_child().modificado, t.get_title()) for t in v.paginas()], 'la copia cambió la página'
        print('listo', flush=True); os.kill(os.getpid(), signal.SIGKILL)
    GLib.timeout_add(200, mira)
app.connect('activate', inicio); app.run([])
'''


def respaldo(v):
    """Un cierre de golpe: se ofrece lo que quedó, recuperar no toca el original y nada se borra sin decidirlo."""
    import docx, subprocess, stat
    otras = quietas(v); a = v.app; f = os.path.join(tmp, 'con-nombre.docx'); d = docx.Document(); d.add_paragraph('original'); d.save(f); original = open(f, 'rb').read()
    h = subprocess.Popen([sys.executable, '-c', CAIDA % os.path.dirname(AQUI), f], stdout=subprocess.PIPE, text=True); fin = time.time() + 60
    while h.poll() is None and time.time() < fin: yield
    assert h.stdout.read().strip() == 'listo' and h.returncode == -9, h.returncode
    copias = lambda: sorted(n for c, _, l in os.walk(a.borradores.raiz) for n in l if n.endswith(('.docx', '.xlsx', '.pptx')))
    assert len(copias()) == 3, copias()
    malo = O.borradores.Borradores(a.borradores.raiz)
    def roto(x):
        with open(x, 'w') as z: z.write('no es un archivo')
    malo.preparar('roto', '.xlsx', {'nombre': 'rota.xlsx'})(roto); os.close(malo._vivo)
    dial = []; ofrecer = v.ofrecer_borradores; v.ofrecer_borradores = lambda bs: dial.append((ofrecer(bs), bs)); ventana, a.ventana = a.ventana, lambda: v; O.App.do_activate(a); O.App.do_activate(a); a.ventana = ventana; yield; yield
    assert len(dial) == 1 and len(dial[0][1]) == 4, dial; d, bs = dial[0]; captura(v, 'r-recuperar')
    d.set_close_response('no'); d.close(); yield; yield; assert len(copias()) == 4 and len(v.paginas()) == len(otras), 'dejarlo para después borró algo'
    d = ofrecer(a.borradores.huerfanos()); yield
    for x in d.filas: x.set_active('Presentación' not in x.get_title())
    d.emit('response', 'si'); d.force_close(); yield; yield
    ps = {v._nombre(t.get_child()): t.get_child() for t in v.paginas() if t.get_child() not in otras}; assert set(ps) == {'Documento nuevo', 'con-nombre.docx'}, ps
    p = ps['con-nombre.docx']; assert p.modificado and p.ruta is None and p.origen == f and p.lineas()[0].texto == 'CAMBIO original' and 'Carta sin nombre' in ps['Documento nuevo'].lineas()[0].texto
    assert open(f, 'rb').read() == original and len(copias()) == 4, copias(); aviso = v.get_visible_dialog(); assert 'rota.xlsx' in aviso.get_heading(), aviso.get_heading(); yield; captura(v, 'r-no-abre'); aviso.force_close(); yield
    assert [b.nombre for b in a.borradores.huerfanos()].count('rota.xlsx') == 1 and len(a.borradores.huerfanos()) == 2
    for c, _, l in os.walk(a.borradores.raiz): assert stat.S_IMODE(os.stat(c).st_mode) == 0o700 and all(stat.S_IMODE(os.stat(os.path.join(c, n)).st_mode) == 0o600 for n in l), l
    v.guardar(None, p); yield; q = v.get_visible_dialog(); assert 'original' in q.get_heading(); captura(v, 'r-reemplazar'); q.force_close(); q.emit('response', 'no'); yield; assert open(f, 'rb').read() == original and p.modificado
    v.guardar(None, p); yield; q = v.get_visible_dialog(); q.emit('response', 'si'); q.force_close(); yield; assert docx.Document(f).paragraphs[0].text == 'CAMBIO original' and p.ruta == f and not p.modificado and p.origen is None and len(copias()) == 3
    n = ps['Documento nuevo']; assert n.con_copia; v.tabs.close_page(v.tabs.get_page(n)); yield; assert len(copias()) == 3; q = v.get_visible_dialog(); q.emit('response', 'tirar'); q.force_close(); yield; assert len(copias()) == 2, 'descartar al cerrar no quitó la copia'
    for b in a.borradores.huerfanos(): a.borradores.descartar(b)
    assert not copias()
    # con nombre y autoguardado activo no hace falta copia; en pausa o apagado, sí. Guardar la quita.
    a.CADA = 1; a.poner_auto(True, 300); w = lambda t: (p.b.begin_user_action(), p.b.insert_at_cursor(t), p.b.end_user_action()); fin = time.time() + 4; w('x')
    while time.time() < fin: yield
    assert not p.con_copia and not copias(); p.pausa = True; fin = time.time() + 9
    while not p.con_copia and time.time() < fin: yield
    assert p.con_copia and copias() == [p.clave + '.docx'] and p.modificado and p.ruta == f; t = p.respaldo; v.guardar(None, p); yield; assert not p.modificado and not copias()
    del a.CADA; a.poner_auto(True, 30); v.tabs.close_page(v.tabs.get_page(p)); yield


def ajenas(v):
    """Hojas .ods y .xls sin LibreOffice: abrir, avisar, exportar y volver a abrir."""
    import openpyxl, shutil
    quietas(v)
    muestras = os.path.join(os.path.dirname(os.path.realpath(__file__)), 'muestra_hojas')
    avisos = []
    v.avisar = lambda t: avisos.append(t)

    def hasta(g, t=30):
        fin = time.time() + t
        while not g() and time.time() < fin: yield
        assert g(), 'tardó demasiado: %s' % avisos

    def abrir(ruta):
        n = len(v.paginas())
        v.abrir_ruta(ruta)
        v.abrir_ruta(ruta)          # la segunda vez no la abre dos veces
        yield from hasta(lambda: len(v.paginas()) > n)
        yield
        assert len(v.paginas()) == n + 1 and not v.app.abriendo
    for ext in ('ods', 'xls'):
        f = os.path.join(tmp, 'cuentas.' + ext)
        shutil.copy(muestras + '.' + ext, f)
        original = open(f, 'rb').read()
        yield from abrir(f)
        p = v.pag
        assert p.ruta is None and p.modificado and v._nombre(p) == 'cuentas.xlsx' and not avisos, avisos
        assert p.h.title == 'Datos' and p.l.texto(p.h, 10, 1) == '33.75' and p.l.texto(p.h, 2, 3) == '15/02/2026'
        captura(v, 'j-' + ext)
        assert open(f, 'rb').read() == original
    # se edita y se exporta desde el menú; la página sigue sin archivo
    p.escribir((2, 2), '10')
    elegido = []
    g = os.path.join(tmp, 'salida.ods')
    v._elegir = lambda n, e, al, p: (elegido.append((n, e)), al(g))
    for b, dice, n in ((p.barra_f.p['mas'], 'Exportar el libro a .ods…', 'j-menu-mas'), (next(w for w in hijos(v) if isinstance(w, Gtk.MenuButton) and w.get_primary()), 'Exportar libro a .ods…', 'j-menu')):
        b.popup()
        yield
        yield
        assert dice in [w.get_label() for w in hijos(b.get_popover()) if isinstance(w, Gtk.Label)], n
        captura(b.get_popover(), n)
        b.popdown()
        yield
    v.activate_action('hoja.ods', None)
    assert elegido == [('cuentas.ods', '.ods')] and avisos == ['Se exportó el libro a «salida.ods»'] and p.ruta is None and p.modificado, avisos
    avisos.clear()
    yield from abrir(g)
    q = v.pag
    assert q is not p and q.h['B2'].value == 10 and q.l.texto(q.h, 10, 1) == '41.25' and q.h['A10'].value == '=SUM(B2:B7)'
    captura(v, 'j-exportada')
    f = os.path.join(tmp, 'de_ods.xlsx')
    v._escribir(q, f)
    assert q.ruta == f and not q.modificado and openpyxl.load_workbook(f)['Datos']['A10'].value == '=SUM(B2:B7)'
    # una grande se lee y se exporta en otro hilo
    v.nuevo('xlsx')
    p = v.pag
    for i in range(1, 4001):
        for c, x in enumerate((i, 'Producto %d' % i, i * 1.5, '=A%d*2' % i), 1): p.h.cell(i, c, x)
    g = os.path.join(tmp, 'grande.ods')
    p.exportar_ods()
    assert avisos == ['Exportando «grande.ods»…'], avisos
    p.escribir((1, 1), '99')          # lo que se edita mientras tanto ya no va
    yield from hasta(lambda: len(avisos) > 1)
    assert avisos[1:] == ['Se exportó el libro a «grande.ods»'], avisos
    avisos.clear()
    yield from abrir(g)
    assert v.pag.h['A1'].value == 1 and v.pag.h['B4000'].value == 'Producto 4000' and v.pag.l.texto(v.pag.h, 4000, 4) == '8000' and v.pag.l.w.viejos
    # lo que no se puede abrir se explica
    f = os.path.join(tmp, 'rota.xls')
    open(f, 'wb').write(original[:700])
    v.abrir_ruta(f)
    yield from hasta(lambda: avisos)
    assert avisos == ['No se pudo abrir «rota.xls»: está dañado'] and not v.app.abriendo, avisos
    avisos.clear()
    v.abrir_ruta(os.path.join(tmp, 'no está.ods'))
    yield from hasta(lambda: avisos)
    assert avisos == ['Ya no existe «no está.ods»'], avisos
    g = '/proc/no/se/puede.ods'
    avisos.clear()
    v.exportar_ods()
    yield from hasta(lambda: avisos and avisos[-1].startswith('No se pudo guardar'))
    del v._elegir, v.avisar
    for t in v.paginas(): t.get_child().modificado = False


def grandes(v):
    """Hojas grandes: se leen y se escriben en otro hilo, y se conservan las garantías de siempre."""
    import openpyxl, guardado, threading
    quietas(v); w = openpyxl.Workbook(); h = w.active; f = os.path.join(tmp, 'grande.xlsx')
    for i in range(1, 6001): h.append([i, 'Producto %d' % i, i * 1.5, '=A%d*2' % i, 'zona'])
    w.save(f); leer = lambda c='B1': openpyxl.load_workbook(f, data_only=True).active[c].value
    def hasta(g, t=30):
        fin = time.time() + t
        while not g() and time.time() < fin: yield
        assert g(), 'tardó demasiado'
    n = len(v.paginas()); v.abrir_ruta(f); v.abrir_ruta(f); assert len(v.paginas()) == n, 'bloqueó al abrir'; yield from hasta(lambda: len(v.paginas()) > n); yield; p = v.pag
    assert len(v.paginas()) == n + 1 and p.ruta == f and not p.modificado and p.sello == v._sello(f) and p.h['B9'].value == 'Producto 9' and not v.app.abriendo; captura(v, 'g-abierta')
    # lo editado mientras se escribe no entra a la foto y la página sigue modificada; el segundo guardado espera su turno
    p.escribir((1, 2), 'uno'); v.guardar(); assert p.trabajo == 'guardar' and v.titulo.get_subtitle() == 'Guardando…' and v.titulo.get_title().startswith('•'); p.escribir((1, 2), 'dos'); listo = []
    yield from hasta(lambda: not p.trabajo); assert leer() == 'uno' and p.modificado and p.sello == v._sello(f) and leer('D7') == 14; v.guardar(); v.guardar(lambda: listo.append(1)); yield from hasta(lambda: listo and not p.trabajo); assert leer() == 'dos' and not p.modificado
    # otro programa cambia el archivo mientras se escribe: no se pisa
    escribir = guardado.Foto.escribir; seguir = threading.Event(); guardado.Foto.escribir = lambda s, r: (escribir(s, r), seguir.wait(20))
    p.escribir((1, 2), 'tres'); v.autoguardar(p); assert p.trabajo; w['Sheet']['B1'] = 'ajeno'; w.save(f); seguir.set(); yield from hasta(lambda: not p.trabajo); assert leer() == 'ajeno' and p.modificado and p.pausa
    v.guardar(); yield; q = v.get_visible_dialog(); assert 'cambió' in q.get_heading(); q.emit('response', 'si'); q.force_close(); yield from hasta(lambda: not p.trabajo and not p.modificado); assert leer() == 'tres' and not p.pausa
    # si falla, avisa, el original sigue y la página queda modificada
    def falla(s, r): raise OSError(28, 'No queda espacio')
    guardado.Foto.escribir = falla; p.escribir((1, 2), 'cuatro'); v.guardar(); yield from hasta(lambda: not p.trabajo); assert p.modificado and leer() == 'tres' and not [x for x in os.listdir(tmp) if x.startswith('.oficina-')]
    # la copia no alcanza para calcular: se guarda desde aquí
    def pide(s, r): raise guardado.SoloAqui('x')
    guardado.Foto.escribir = pide; v.guardar(); yield from hasta(lambda: not p.trabajo); assert not p.modificado and leer() == 'cuatro'
    # copia de respaldo en otro hilo, sin tocar la página
    guardado.Foto.escribir = escribir; p.escribir((1, 2), 'cinco'); v.respaldar(p); assert p.trabajo == 'borrador' and p.modificado and v.titulo.get_subtitle() != 'Guardando…'; yield from hasta(lambda: not p.trabajo)
    c = os.path.join(v.app.borradores.propia, p.clave + '.xlsx'); assert p.con_copia and p.modificado and leer() == 'cuatro' and openpyxl.load_workbook(c).active['B1'].value == 'cinco' and os.stat(c).st_mode & 0o777 == 0o600
    # cerrar espera a que termine
    seguir.clear(); guardado.Foto.escribir = lambda s, r: (seguir.wait(20), escribir(s, r)); v.guardar(); v.tabs.close_page(v.tabs.get_page(p)); yield; yield; assert p.get_root() is v and p.trabajo; assert v._cerrar_ventana() is True
    p.luego.pop('cerrar-ventana'); seguir.set(); yield from hasta(lambda: p.get_root() is None); assert leer() == 'cinco' and not os.path.exists(c) and not p.modificado; guardado.Foto.escribir = escribir
    with open(f, 'r+b') as z: z.seek(os.path.getsize(f) // 2); z.write(b'basura' * 400)
    n = len(v.paginas()); v.abrir_ruta(f); yield from hasta(lambda: not v.app.abriendo); assert len(v.paginas()) == n; yield
    import gc; assert gc.isenabled()

def ortografia(v):
    """Autocorrección al escribir, revisión guiada (F7) y subrayado en las presentaciones."""
    import docx, openpyxl, pptx, revisor
    app = v.get_application()
    antes = dict(revisor._vistos); revisor._vistos.clear()
    def espera(s=.5):
        t0 = time.time()
        while time.time() - t0 < s: GLib.MainContext.default().iteration(False)
    def pon(p, t):
        for c in t: p.b.begin_user_action(); p.b.delete_selection(True, True); p.b.insert_interactive_at_cursor(c, -1, True); p.b.end_user_action()
    def lee(p): return [l.texto for l in p.lineas()]
    v.set_default_size(1300, 800); v.nuevo('docx'); yield; p = v.pag; b = p.b
    # cuerpo: acentos, letras cambiadas, mayúscula inicial; lo ambiguo queda igual
    pon(p, 'tambien creo qeu la informacion esta mas clara, el Sr. juan. luego mira tambien.com y a@informacion.mx '); t = lee(p)[0]
    assert t.rstrip() == 'También creo que la información esta mas clara, el Sr. juan. Luego mira tambien.com y a@informacion.mx', t
    pon(p, '\nDespues'); pon(p, '\n'); assert lee(p)[1] == 'Después', lee(p)
    # deshacer: solo la corrección, con el cursor en su lugar, y no insiste
    pon(p, 'Creo que tambien '); assert lee(p)[2].startswith('Creo que también'); n = b.get_iter_at_mark(b.get_insert()).get_offset(); assert p.deshacer(); assert lee(p)[2].startswith('Creo que tambien'), lee(p)
    assert b.get_iter_at_mark(b.get_insert()).get_offset() == n; pon(p, 'y tambien '); assert lee(p)[2].startswith('Creo que tambien y tambien'), lee(p)
    for _ in range(9): p.deshacer()
    while p.rehacer(): pass
    assert lee(p)[2].startswith('Creo que tambien y tambien'), lee(p)
    pon(p, '\nhola '); assert lee(p)[3].startswith('Hola'); p.deshacer(); assert lee(p)[3].startswith('hola'); pon(p, 'que tal '); assert lee(p)[3].startswith('hola que tal')
    # conserva el formato y no toca la letra de código
    pon(p, '\nLa '); p.alternar('b'); pon(p, 'solucion'); p.alternar('b'); pon(p, ' final'); s = p.lineas()[4].segs; assert [(x[0], '<w:b' in x[1]) for x in s] == [('La ', False), ('solución', True), (' final', False)], s
    pon(p, '\nVer '); p.letra('Courier New'); pon(p, 'informacion '); assert lee(p)[5].startswith('Ver informacion'), lee(p); p.letra('Arial')
    # interruptores: separados y recordados
    p.ac_orto['corregir'].activate(None); assert app.ajustes()['autocorregir'] is False; pon(p, '\ntambien ahi '); assert lee(p)[6].startswith('Tambien ahi'), lee(p)
    p.ac_orto['oracion'].activate(None); pon(p, '\nnada '); assert lee(p)[7].startswith('nada'); [a.activate(None) for a in p.ac_orto.values()]; assert app.ajustes()['autocorregir'] and app.ajustes()['mayuscula_oracion']
    # celdas de tabla
    p.insertar_tabla(2, 2); yield; t = next(w for w in p.tablas()); c = t.celdas[0]; c.grab_focus(); yield; pon(c, 'despues qeu '); assert lee(c)[0].startswith('Después que'), lee(c)
    p.deshacer(); c = t.celdas[0]; assert lee(c)[0].startswith('Después qeu'), lee(c); c.grab_focus(); pon(c, 'a qeu '); assert lee(c)[0].startswith('Después qeu a qeu'), lee(c); espera(); captura(v, 'o1-documento')
    m = p.barra_f.p['mas']; m.popup(); espera(); captura(m.get_popover(), 'o2-mas'); m.popdown()
    p.modificado = False; con = 'es' not in p.orto.faltan
    # sin diccionario de español (solo el inglés): no marca nada, avisa una vez y la autocorrección sigue
    import ortografia as Q; abrir = Q.Corrector._abrir; Q.Corrector._abrir = lambda s, k: None if k.startswith('es') else abrir(s, k); avisos = []
    for vez in (1, 2):
        v.nuevo('docx'); yield; p = v.pag; p.avisar = avisos.append; pon(p, 'esto es una prueva qeu habla de la carta '); espera(.8); t = p.b.get_tag_table().lookup('orto'); i = p.b.get_start_iter(); assert not t or not i.has_tag(t) and not i.forward_to_tag_toggle(t), 'marcó sin diccionario'
        assert lee(p)[0].startswith('Esto es una prueva que habla'), lee(p); assert app.ajustes().get('sin_diccionario') == ['es'] and len(avisos) == 1 and 'hunspell-es' in avisos[0], avisos; p.modificado = False
    captura(v, 'o3-sin-diccionario'); assert revisor.revisar(p) is None and len(avisos) == 2; Q.Corrector._abrir = abrir
    if not con: revisor._vistos.clear(); revisor._vistos.update(antes); print('SIN DICCIONARIO DE ESPAÑOL: no se probó la revisión guiada'); return
    # revisión guiada: cuerpo y tabla
    f = os.path.join(tmp, 'orto.docx'); d = docx.Document(); d.add_paragraph('Esta prueva es la primera. Mira https://prueva.mx o prueva@a.mx'); q = d.add_paragraph('Otra '); q.add_run('pru').bold = True; q.add_run('eva y un cazza'); x = d.add_table(1, 2); x.cell(0, 0).text = 'La prueva de la celda'; x.cell(0, 1).text = 'Zutanez'; d.add_paragraph('Prueva final con el zutanez'); d.save(f)
    v.abrir_ruta(f); yield; p = v.pag; ini = lee(p); D = revisor.revisar(p); r = D.r; espera(); assert r.actual[3] == 'prueva' and 'prueba' in r.sugerencias(), r.actual; captura(v, 'o4-revision')
    D.entrada.set_text('prueba'); D.hacer('cambiar'); assert lee(p)[0].startswith('Esta prueba') and 'prueva.mx' in lee(p)[0]; assert p.deshacer() and lee(p) == ini; r.n = r.o = 0; r.siguiente(); assert r.actual[3] == 'prueva' and r.actual[1] == 5
    D.entrada.set_text('prueba'); D.hacer('cambiar_todas'); w = next(p.tablas()); assert lee(p)[1].startswith('Otra prueba') and lee(p)[-1].startswith('Prueba final') and lee(w.celdas[0]) == ['La prueba de la celda'], (lee(p), lee(w.celdas[0]))
    s = p.lineas()[1].segs; assert ''.join(x[0] for x in s if '<w:b' in x[1]) == 'pru', s
    assert p.deshacer(); w = next(p.tablas()); assert lee(p) == ini and lee(w.celdas[0]) == ['La prueva de la celda']; assert p.rehacer(); w = next(p.tablas()); assert lee(w.celdas[0]) == ['La prueba de la celda']
    assert r.actual[3] == 'cazza', r.actual; D.hacer('omitir'); assert r.actual[3] == 'Zutanez' and r.actual[0].donde == 'Tabla', r.actual; captura(v, 'o5-tabla'); D.hacer('omitir_todas'); assert r.actual[3] == 'zutanez'; D.hacer('agregar'); assert not r.actual and p.orto.bien('zutanez'); espera(); captura(v, 'o6-fin'); D.close(); espera()
    g = os.path.join(tmp, 'orto2.docx'); p.guardar(g); d = docx.Document(g); assert d.tables[0].cell(0, 0).text == 'La prueba de la celda' and d.paragraphs[1].text == 'Otra prueba y un cazza'; p.modificado = False
    # hoja: texto sí; fórmulas, números y encabezados de tabla no; dos hojas en un paso
    f = os.path.join(tmp, 'orto.xlsx'); l = openpyxl.Workbook(); h = l.active; h['A1'] = 'Una prueva de texto'; h['A2'] = '="prueva"'; h['A3'] = 5; h2 = l.create_sheet('Dos'); h2['B2'] = 'prueva'; h2['B3'] = 'cazza'; l.save(f)
    v.abrir_ruta(f); yield; p = v.pag; D = revisor.revisar(p); espera(); assert D.r.actual[0].donde.startswith('Celda A1'), D.r.actual; captura(v, 'o7-hoja'); D.entrada.set_text('prueba'); D.hacer('cambiar_todas'); W = p.l.w
    assert W['Dos']['B2'].value == 'prueba' and W.worksheets[0]['A1'].value == 'Una prueba de texto' and W.worksheets[0]['A2'].value == '="prueva"'; assert D.r.actual[3] == 'cazza' and p.h.title == 'Dos'; D.hacer('omitir'); assert not D.r.actual; D.close(); espera()
    assert p.deshacer() and W['Dos']['B2'].value == 'prueva' and W.worksheets[0]['A1'].value == 'Una prueva de texto'; p.rehacer(); g = os.path.join(tmp, 'orto2.xlsx'); p.guardar(g); l = openpyxl.load_workbook(g); assert l['Dos']['B2'].value == 'prueba' and l.worksheets[0]['A3'].value == 5 and l.worksheets[0]['A2'].value == '="prueva"'; p.modificado = False
    # presentación: subrayado y sugerencias al escribir, en cuadro y en tabla; F7
    v.nuevo('pptx'); yield; p = v.pag; p.lz.sel = p.dia.shapes[0].shape_id; p.lz.escribir('Una prueva de título'); espera(.8); S = p.lz.orto_ed; i = S.b.get_iter_at_offset(5); assert i.has_tag(S.t) and not S.b.get_iter_at_offset(13).has_tag(S.t); captura(v, 'o8-diapositiva')
    assert S.menu(i).get_n_items() == 2; S.corregir('prueba'); espera(.8); assert S.b.get_text(*S.b.get_bounds(), False) == 'Una prueba de título' and not S.b.get_start_iter().forward_to_tag_toggle(S.t); p.deshacer(); assert 'prueva' in S.b.get_text(*S.b.get_bounds(), False); p.lz.terminar()
    p.insertar_tabla(2, 2); yield; p.lz.celda = (0, 0); p.lz.escribir('La cazza'); espera(.8); S = p.lz.orto_ed; assert S.b.get_iter_at_offset(4).has_tag(S.t); D = revisor.revisar(p); espera(); assert D.r.actual[3] == 'prueva', D.r.actual; captura(v, 'o9-presentacion'); D.entrada.set_text('prueba'); D.hacer('cambiar'); assert p.dia.shapes[0].text_frame.text == 'Una prueba de título' and D.r.actual[3] == 'cazza', D.r.actual
    D.entrada.set_text('caza'); D.hacer('cambiar'); assert not D.r.actual; D.close(); espera(); g = os.path.join(tmp, 'orto.pptx'); p.guardar(g); x = pptx.Presentation(g).slides[0].shapes; assert x[0].text_frame.text == 'Una prueba de título' and next(q for q in x if q.has_table).table.cell(0, 0).text == 'La caza'; p.deshacer(); p.deshacer(); assert 'prueva' in p.dia.shapes[0].text_frame.text
    # F7 llega a la acción de cada clase de archivo
    for e in ('docx', 'xlsx', 'pptx'): v.nuevo(e); yield; v.pag.grupos[{'docx': 'doc', 'xlsx': 'hoja', 'pptx': 'dia'}[e]].activate_action('revisar-ortografia', None); espera(.6); assert v.pag._dialogo_orto, e; v.pag._dialogo_orto.close(); espera(.3)
    for t in v.paginas(): t.get_child().modificado = False
    revisor._vistos.clear(); revisor._vistos.update(antes)


def P_ancla(*a):
    import graficas; return graficas.ancla(*a)


def sin_programas():
    """La app no llama a otros programas para abrir, exportar ni imprimir: si lo intenta, la prueba falla."""
    import subprocess
    real = subprocess.Popen.__init__
    def init(s, orden, *a, **k):
        assert orden[0] in (sys.executable, 'screencapture'), 'llamó a otro programa: %s' % (orden,)
        real(s, orden, *a, **k)
    subprocess.Popen.__init__ = init


def pasos(v):
    sin_programas()
    import revisor; revisor._vistos.update(corregir=True, oracion=False)      # las demás partes escriben en minúsculas; la mayúscula se prueba en «ortografia»
    yield; captura(v, '0-inicio')
    partes = [teclear, como_docs, texto, word, hoja, herramientas, datos, ajenas] + [diapositivas, laminas, objetos, vectores, orador, presentador, atajos, angosta, dialogos, pdfs, formatos, respaldo, grandes, ortografia, autoguardado]
    solo = sys.argv[2:]; assert set(solo) <= {f.__name__ for f in partes}, solo
    for f in partes:
        if solo and f.__name__ not in solo: continue
        yield from f(v)
        # lo que quedó abierto se ve en oscuro y se cierra: cada parte empieza igual, sola o con las demás
        e = Adw.StyleManager.get_default(); antes = e.get_color_scheme(); e.set_color_scheme(Adw.ColorScheme.FORCE_DARK); yield
        for i, t in enumerate(v.paginas()): v.tabs.set_selected_page(t); yield; yield; captura(v, '9-oscuro-%s-%d' % (f.__name__, i))
        e.set_color_scheme(antes); quietas(v); cierra(v, []); yield
    for t in v.paginas(): t.get_child().modificado = False


def activar(a):
    v = O.Ventana(app); v.present(); g = pasos(v)
    def sig():
        try: next(g); return True
        except StopIteration: pass
        except BaseException: traceback.print_exc(); fallo.append(1)
        app.quit(); return False
    GLib.timeout_add(350, sig)


if __name__ == '__main__':
    app.connect('activate', activar); app.ventana = lambda: None; app.run([]); print('FALLO' if fallo else 'TODO BIEN'); sys.exit(bool(fallo))
