"""Abre la app, la usa y guarda capturas. Uso: python3 pruebas/prueba_ventana.py CARPETA  (datos temporales, no toca los tuyos)"""
import os, sys, tempfile, time, traceback
AQUI = os.path.dirname(os.path.realpath(__file__)); sys.path[:0] = [AQUI, os.path.dirname(AQUI)]
tmp = tempfile.mkdtemp(); os.environ['XDG_DATA_HOME'] = os.path.join(tmp, 'datos')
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
    assert nodo, 'no se dibujó'; v.get_renderer().render_texture(nodo, None).save_to_png(os.path.join(salida, n + '.png'))


def texto(v):
    import documento as D, docx, io
    from prueba_documento import muestra
    v.nuevo('docx'); yield
    p = v.pag; b = p.b
    def escribe(t):
        for c in t: b.begin_user_action(); b.insert_at_cursor(c); b.end_user_action()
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
    t = next(c for c in hijos(p.v) if type(c).__name__ == 'Tabla'); t.celdas[0].get_buffer().set_text('Ñandú'); t.agregar_fila(t.celdas[0].tc); t.agregar_col(t.celdas[0].tc); assert len(t.celdas) == 12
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


def P_ancla(*a):
    import graficas; return graficas.ancla(*a)


def pasos(v):
    yield; captura(v, '0-inicio')
    partes = [teclear, texto, word, hoja, herramientas] + [diapositivas, laminas, objetos, autoguardado]
    for f in partes: yield from f(v)
    Adw.StyleManager.get_default().set_color_scheme(Adw.ColorScheme.FORCE_DARK); yield
    for i, t in enumerate(v.paginas()): v.tabs.set_selected_page(t); yield; yield; captura(v, '9-oscuro-%d' % i)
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
    app.connect('activate', activar); O.App.do_activate = lambda s: None; app.run([]); print('FALLO' if fallo else 'TODO BIEN'); sys.exit(bool(fallo))
