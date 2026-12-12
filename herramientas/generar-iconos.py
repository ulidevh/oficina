"""Baja íconos de Material Symbols (Google, Apache 2.0) y los deja como íconos simbólicos de GTK.
Uso: python3 herramientas/generar-iconos.py [CARPETA con los svg ya bajados]"""
import os, re, sys, urllib.request
ICONOS = dict(x.split('=') for x in '''deshacer=undo rehacer=redo buscar=search imprimir=print brocha=format_paint goma=ink_eraser moneda=attach_money porcentaje=percent menosdec=decimal_decrease masdec=decimal_increase
n123=123 menos=remove mas=add bold=format_bold italic=format_italic underline=format_underlined strikethrough=strikethrough_s letra=format_color_text paleta=palette relleno=format_color_fill bordes=border_all unir=cell_merge
left=format_align_left center=format_align_center right=format_align_right fill=format_align_justify abajo=vertical_align_bottom arriba=vertical_align_top medio=vertical_align_center ajustar=format_text_wrap girar=text_rotation_none
enlace=link comentario=add_comment grafica=insert_chart filtro=filter_alt vistatabla=table_view sigma=functions plegar=expand_less subir=expand_less bajar=expand_more puntos=more_vert lista=format_list_bulleted numeros=format_list_numbered
imagen=image tabla=table texto=text_fields presentar=slideshow documento=description hoja=table quitar=delete menu=menu nuevo=add_box barras=bar_chart lineas=show_chart pastel=pie_chart flecha=arrow_drop_down ortografia=spellcheck resaltador=ink_highlighter interlineado=format_line_spacing casillas=checklist menossangria=format_indent_decrease massangria=format_indent_increase sinformato=format_clear editar=edit ver=visibility volver=arrow_back pagina=article esquema=toc puntero=arrow_selector_tool formas=shapes linea=diagonal_line lupa=zoom_in flechalarga=arrow_right_alt borde=border_outer superindice=superscript subindice=subscript salto=insert_page_break regla=straighten numeropagina=call_to_action columnas=view_column indice=list_alt notapie=sticky_note_2
rotar=rotate_right alizq=align_horizontal_left alcentro=align_horizontal_center alder=align_horizontal_right alarriba=align_vertical_top almedio=align_vertical_center alabajo=align_vertical_bottom repartirh=horizontal_distribute repartirv=vertical_distribute duplicar=content_copy celdas=table_edit'''.split())
d = os.path.join(os.path.dirname(os.path.dirname(os.path.realpath(__file__))), 'iconos', 'hicolor', 'scalable', 'actions'); os.makedirs(d, exist_ok=True)
for n, m in ICONOS.items():
    t = open(os.path.join(sys.argv[1], m + '.svg')).read() if len(sys.argv) > 1 else urllib.request.urlopen('https://cdn.jsdelivr.net/npm/@material-symbols/svg-400@latest/outlined/%s.svg' % m).read().decode()
    c = re.search(r' d="([^"]+)"', t)[1]
    if n in ('letra', 'relleno'): c = re.sub(r'M80 [01]v-\d+h800V[01]H80Z', '', c)      # la raya de color la dibuja la app
    open(os.path.join(d, 'oficina-%s-symbolic.svg' % n), 'w').write('<svg xmlns="http://www.w3.org/2000/svg" width="24" height="24" viewBox="0 -960 960 960"><path fill="#222" d="%s"/></svg>\n' % c)
