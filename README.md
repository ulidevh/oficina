# Oficina

Editor minimalista de **Word** (`.docx`), **Excel** (`.xlsx`) y **PowerPoint** (`.pptx`) para Linux y macOS. Abre y guarda los archivos de Office directamente, sin convertirlos a otro formato.

Hecho con Python, GTK 4 y libadwaita.

| Documentos | Hojas de cálculo |
|---|---|
| ![Documento](docs/word.png) | ![Hoja de cálculo](docs/excel.png) |

| Presentaciones | Guardado automático |
|---|---|
| ![Presentación](docs/powerpoint.png) | ![Guardado automático](docs/guardado.png) |

## Contenido

- [Instalar](#instalar)
- [Qué puede hacer](#qué-puede-hacer)
- [Guardado automático](#guardado-automático)
- [Atajos de teclado](#atajos-de-teclado)
- [Límites conocidos](#límites-conocidos)
- [Dónde guarda sus datos](#dónde-guarda-sus-datos)
- [Desarrollo](#desarrollo)
- [Créditos](#créditos)
- [Licencia](#licencia)

## Instalar

### Linux

Probado en **Debian 13** con GNOME (GTK 4.18, libadwaita 1.7, Python 3.13).

1. Instala lo que necesita del sistema:

   ```sh
   sudo apt install git python3-gi gir1.2-gtk-4.0 gir1.2-adw-1
   ```

2. Instala [uv](https://docs.astral.sh/uv/getting-started/installation/), que baja las librerías de Python.

3. Descarga e instala la app. No usa `sudo`: queda solo para tu usuario.

   ```sh
   git clone https://github.com/ulidevh/oficina.git
   cd oficina
   ./instalar.sh
   ```

Después búscala como **Oficina** en las aplicaciones.

### macOS

> **Experimental:** pasa las pruebas automáticas en macOS, pero casi no se ha usado a mano. Si algo falla, abre un *issue*.

Necesita un Mac con **Apple Silicon** (M1 o posterior) y [Homebrew](https://brew.sh). En Mac con Intel, Homebrew ya no ofrece estos paquetes compilados.

```sh
brew install gtk4 libadwaita pygobject3 adwaita-icon-theme librsvg enchant
git clone https://github.com/ulidevh/oficina.git
cd oficina
./instalar.sh
```

Queda en `~/Applications/Oficina.app`. Usa las librerías de Homebrew, así que la app no se puede copiar a otro Mac; si deja de abrir después de un `brew upgrade`, ejecuta `./instalar.sh` otra vez.

Diferencias con Linux:

- Los atajos usan `⌘` en lugar de `Ctrl`.
- Imprimir abre el documento en Vista Previa; desde ahí, `⌘P`.
- Para ver Calibri, Cambria y otras letras comunes de Office con sus medidas, instala equivalentes libres: `brew install --cask font-carlito font-caladea font-open-sans font-lato`.

### Opcional en Linux

| Paquete | Para qué |
|---|---|
| `hunspell-es` | Revisar la ortografía en español (sin él no se subraya nada; la autocorrección sí funciona) |
| `fonts-liberation` | Ver Arial, Times New Roman y Courier New con sus medidas correctas |
| `fonts-crosextra-carlito`, `fonts-crosextra-caladea` | Ver Calibri y Cambria con sus medidas correctas |

Oficina abre, guarda, exporta e imprime todos sus formatos por sí sola: no necesita LibreOffice ni otro programa.

### Actualizar y quitar

```sh
git pull && ./instalar.sh     # actualizar; cierra y vuelve a abrir la app
./instalar.sh --quitar        # quitar; tus archivos no cambian
```

## Qué puede hacer

**En los tres:** pestañas, deshacer y rehacer, buscar, zoom, copiar formato, comentarios, imprimir, exportar a PDF y modo oscuro. Si la ventana es angosta, la barra esconde algunos botones; casi todos siguen en el menú **⋮**.

### Documentos

- **Imágenes:** un clic la elige y se cambia de tamaño con los tiradores o escribiendo los centímetros; también se recorta, gira, voltea, se le pone borde y descripción, se cambia por otra o se guarda aparte. Se insertan desde la barra, pegándolas o arrastrándolas.
- **Tablas:** formato completo dentro de cada celda, combinar y separar, ancho de columnas con el ratón, color de celda, bordes, posición del texto, ordenar y repetir la primera fila en cada hoja. Para elegir varias celdas, arrastra sobre ellas o usa `Mayús`+clic.
- Buscar y reemplazar, también dentro de las tablas, con mayúsculas y palabras completas.
- Configurar página: tamaño, orientación, márgenes y color.
- Estilos de título 1 a 6, subtítulo y cita, que se pueden actualizar con el formato del párrafo; todas las letras instaladas con buscador, tamaño libre y cualquier color; resaltado, tachado, superíndice, subíndice, mayúsculas, alineación, interlineado, espacio entre párrafos, sangrías y fondo.
- Formato automático al escribir: `# ` título, `* ` lista, `1. ` numerada, `[] ` tarea, `---` línea, y las direcciones web se vuelven enlaces. Se apaga en el menú **⋮**.
- Pega texto de la web con su formato, o sin él con `Ctrl+Shift+V`.
- Símbolos, emoji, fecha, línea horizontal y conteo de palabras.
- Exporta a PDF, ODT, RTF, TXT, HTML y EPUB. TXT, HTML y EPUB no llevan todo; la app avisa qué falta.
- Abre `.odt`, `.rtf` y `.doc` como documento nuevo, sin tocar el original, y avisa de lo que no pudo leer.
- Hojas separadas como en Word, con el membrete o la marca de agua del encabezado en cada una; usa las letras que el documento trae incrustadas y muestra el color de la página.
- Encabezado y pie de página con número de página y total de hojas: doble clic en el margen de arriba o de abajo, o el botón de la barra.
- Notas al pie numeradas al fondo de cada hoja; un clic en la llamada la cambia o la quita.
- Tabla de contenido con los títulos 1 a 3 y su página; el mismo botón la pone al día y cada entrada lleva a su título.
- Columnas (una, dos o tres) para imprimir y exportar.
- Reglas en centímetros; las marcas de la regla horizontal mueven las sangrías del párrafo.
- Listas con 12 estilos de punto o número, y de tareas con casillas.
- Esquema lateral con los títulos del documento; empieza cerrado.
- Ortografía con sugerencias al hacer clic derecho, corrección automática al escribir y revisión guiada con `F7` (también en hojas y presentaciones).
- Modo «Solo ver».

### Hojas de cálculo

- 135 funciones en español o en inglés. El menú «Funciones» permite buscarlas por cualquiera de los dos nombres. Incluye `BUSCARX`, `MIN.SI.CONJUNTO`, `MAX.SI.CONJUNTO`, `PERCENTIL.INC`, `TEXTOANTES`, `TEXTODESPUES`, `DIAS.LAB` y `DIA.LAB`.
- Al escribir una fórmula en una celda o en la barra de fórmulas, aparece una ayuda con los argumentos y lo que hace la función.
- Gráficas de barras, líneas y pastel.
- Formato condicional: mayor, menor, entre, igual, contiene texto, duplicados y escala de color.
- Listas desplegables con valores escritos o de un rango.
- Buscar y reemplazar, sin tocar fórmulas ni celdas escondidas.
- Abre CSV, `.ods` y `.xls`, y exporta la hoja activa a CSV o todo el libro a `.ods`. De `.ods` y `.xls` no se leen gráficas, imágenes, reglas de color ni listas; la app avisa.
- Inserta y quita filas y columnas también en hojas con tablas, filtros, reglas y gráficas.
- Filtros, orden, formato de tabla, unir celdas, fijar filas y columnas, varias hojas.
- La barra ofrece accesos a rellenar celdas, ordenar filas, fijar filas y columnas y convertir fórmulas en valores. En ventanas estrechas siguen disponibles desde «Más».
- «Insertar» añade filas arriba o abajo, columnas a la izquierda o derecha, y hojas nuevas. «Editar» agrupa cortar, copiar, pegar y borrar contenido.
- Formatos de moneda, porcentaje, fecha y decimales; bordes, relleno y texto girado.

### Presentaciones

- Cuadros de texto, 12 formas, líneas, flechas e imágenes.
- Tablas: se escribe en cada celda (`Tab` pasa a la siguiente) y se agregan o quitan filas y columnas.
- Girar 90° o libremente con el tirador de arriba; agrupar, desagrupar, alinear y distribuir. Con `Mayús`+clic se eligen varias figuras.
- Interlineado del texto: sencillo, 1.15, 1.5 y doble.
- Duplicar diapositivas y numerarlas.
- Diseños, fondos y seis temas: Claro, Noche, Lavanda, Menta, Durazno y Arena.
- Transiciones: desvanecer, empujar, barrido y cubrir.
- Gráficas de barras, líneas, pastel y anillo (se ven; no se editan).
- Buscar y reemplazar en cuadros, tablas, grupos y notas.
- Modo presentar a pantalla completa, notas del orador y vista del presentador con reloj y cronómetro.

## Guardado automático

Viene activado, cada **30 segundos**. Se cambia en **☰ → Guardado automático…**, entre 5 segundos y 60 minutos, o se apaga.

- El tiempo cuenta desde el primer cambio sin guardar, y espera una pausa para no interrumpirte.
- Un archivo nuevo se guarda solo a partir de la primera vez que le pones nombre.
- Lo que no tiene nombre, o tiene el guardado automático apagado o en pausa, se copia cada 15 segundos. Si la app se cierra de golpe, al abrirla puedes recuperarlo; el original no cambia hasta que tú decidas.
- Se detiene y te avisa si otro programa cambió el archivo, o si al guardar se perdería contenido.

Al guardar, la app escribe primero en un archivo temporal y lo cambia de lugar al final. Si algo falla, el original queda intacto.

## Atajos de teclado

En Mac, usa `⌘` en lugar de `Ctrl`.

| Atajo | Acción |
|---|---|
| `Ctrl+O` · `Ctrl+S` · `Ctrl+Shift+S` | Abrir · Guardar · Guardar como |
| `Ctrl+T` · `Ctrl+N` · `Ctrl+W` · `Ctrl+Q` | Pestaña nueva · Ventana nueva · Cerrar pestaña · Salir |
| `Ctrl+Z` · `Ctrl+Shift+Z` | Deshacer · Rehacer |
| `Ctrl+F` · `Ctrl+H` · `Ctrl+P` | Buscar · Buscar y reemplazar · Imprimir |
| `F7` · `Alt+F12` (en Mac `⌘,`) | Revisar ortografía · Configuración |
| `Ctrl+B` · `Ctrl+I` · `Ctrl+U` | Negrita · Cursiva · Subrayado |
| `Ctrl+]` · `Ctrl+[` | Letra más grande · más chica |
| `Ctrl++` · `Ctrl+-` · `Ctrl+0` | Acercar · Alejar · Zoom normal |
| `F10` | Mostrar u ocultar la barra |
| `Ctrl+K` | Documento: enlace |
| `Ctrl+Shift+L` · `E` · `R` · `J` | Documento: izquierda · centro · derecha · justificado |
| `Ctrl+Shift+7` · `8` · `9` (o `Ctrl+Shift+F7` · `F8` · `F9`) | Documento: lista numerada · con puntos · de tareas |
| `Ctrl+.` · `Ctrl+,` · `Alt+Shift+5` (o `Ctrl+Shift+X`) | Documento: superíndice · subíndice (en Mac `⌃⌘−`) · tachado |
| `Ctrl+Shift+V` · `Ctrl+\` | Documento: pegar sin formato · quitar formato |
| `Ctrl+Intro` · `Ctrl+Alt+M` · `Ctrl+Alt+F` (o con `Shift`) | Documento: salto de página · comentario · nota al pie |
| `Alt+Shift+↑` · `↓` · `Ctrl+Shift+C` | Documento: mover el párrafo · contar palabras |
| `Ctrl+Alt+0` a `3` (o `Ctrl+Shift+F1` a `F4`) | Documento: texto normal o título 1 a 3 |
| `F2` · `Ctrl+D` · `Alt+↓` | Hoja: editar celda · rellenar hacia abajo · abrir la lista de la celda |
| `Ctrl+Alt+Shift+↑` · `↓` · `←` · `→` | Hoja: insertar fila arriba · abajo · columna a la izquierda · a la derecha |
| `Ctrl+Alt+Retroceso` · `Ctrl+Alt+Supr` · `Shift+F11` | Hoja: quitar fila · quitar columna · hoja nueva |
| `Ctrl+Shift+4` · `5` · `Ctrl+Alt+,` · `.` · `Ctrl+Alt+N` | Hoja: moneda · porcentaje · menos · más decimales · más formatos de número |
| `Ctrl+Shift+L` · `E` · `R` · `Ctrl+Alt+W` | Hoja: izquierda · centro · derecha · ajustar texto |
| `Ctrl+Shift+7` · `Ctrl+Shift+-` · `Ctrl+Alt+Shift+B` | Hoja: todos los bordes · sin bordes · menú de bordes |
| `Ctrl+Alt+C` · `Ctrl+Alt+B` · `Ctrl+\` | Hoja: color del texto · color de relleno · quitar formato |
| `Alt+=` · `Shift+F3` · `Ctrl+Alt+Shift+V` | Hoja: suma · buscar función · convertir fórmulas en valores |
| `Ctrl+Alt+Shift+A` · `Z` · `Ctrl+Shift+F` · `Ctrl+Alt+I` · `Ctrl+Alt+U` | Hoja: ordenar A → Z · Z → A · filtros · fijar filas y columnas · unir celdas |
| `Ctrl+Alt+G` · `Ctrl+Alt+Shift+M` · `Ctrl+K` | Hoja: gráfica · comentario · enlace |
| `Ctrl+M` · `Ctrl+D` · `Ctrl+Alt+Retroceso` | Diapositivas: nueva · duplicar · quitar |
| `Alt+Shift+↑` · `↓` | Diapositivas: subir · bajar la diapositiva |
| `Ctrl+Alt+X` · `Ctrl+Alt+S` · `Ctrl+Alt+T` · `Ctrl+Alt+I` · `Ctrl+Alt+Shift+M` | Diapositivas: cuadro de texto · formas · tabla · imagen · comentario |
| `Ctrl+Shift+L` · `E` · `R` · `Ctrl+Alt+O` | Diapositivas: alinear el texto · alinear y agrupar figuras |
| `Ctrl+Alt+B` · `D` · `E` · `R` | Diapositivas: fondo · diseño · tema · transición |
| `F5` · `Shift+F5` · `Ctrl+Alt+N` | Presentar · vista del presentador · notas del orador |
| `Mayús` al dibujar | Presentación: cuadrado, círculo o línea recta |

## Límites conocidos

Guarda una copia antes de editar un archivo importante o con mucho formato.

- **PDF:** el texto no rodea las imágenes flotantes, las ecuaciones salen en una línea y las gráficas de radar y combinadas muestran un aviso.
- **Documentos:** en pantalla los cortes de hoja son aproximados (el PDF sí parte párrafos y tablas): un párrafo que no cabe pasa entero a la hoja siguiente y una tabla o imagen más alta que la hoja la alarga, así que pueden no caer donde los pone Word. Las columnas no se ven en pantalla, solo al imprimir, al exportar y en Word. Del encabezado y el pie se edita el texto; sus tablas, cuadros de texto y dibujos se muestran (las imágenes) o se conservan sin cambios. Lo que la app no sabe editar (ecuaciones, cuadros de texto) se muestra como etiqueta gris y se conserva. Las imágenes van en el renglón: el texto no las rodea (si un archivo ya lo trae así, se conserva). No se puede poner una tabla dentro de otra. No hay edición entre varias personas, control de cambios ni historial de versiones.
- **Hojas:** no se conservan formas, minigráficos, segmentaciones ni controles. La app avisa antes de guardar. No ejecuta macros.
- **Presentaciones:** no se han verificado en PowerPoint. No reproduce animaciones, audio ni video. Las gráficas de área, dispersión, radar y combinadas se ven como un recuadro.
- **Letras:** Arial, Times New Roman y Courier New se muestran con las Liberation, y Calibri y Cambria con Carlito y Caladea, si no están instaladas. El archivo conserva el nombre original. Word cambia el nombre de algunas letras incrustadas incompletas; esas no se reconocen.

## Dónde guarda sus datos

| Ruta | Contenido |
|---|---|
| `~/.local/share/oficina/app` | La app (en Mac, `~/Applications/Oficina.app`) |
| `~/.local/share/oficina/ajustes.json` | Barra visible, guardado automático y apariencia |
| `~/.local/share/oficina/recientes.json` | Archivos recientes |
| `~/.local/share/oficina/borradores/` | Copias de respaldo de lo que no se ha guardado |

La app no se conecta a internet ni envía datos. Solo abre el navegador si haces clic en un enlace.

Desde el menú principal, «Configuración…» permite elegir el modo claro, oscuro o del sistema y un color de acento distinto para cada editor. La aplicación recuerda estas preferencias al volver a abrirla.

## Desarrollo

Con las librerías ya bajadas en `lib/` (lo hace `./instalar.sh`), se puede correr sin instalar:

```sh
python3 oficina.py [archivo]
```

| Archivo | Qué hace |
|---|---|
| `oficina.py` | Ventana, pestañas, abrir, guardar, guardado automático y estilos |
| `comun.py` | Clase base de las páginas, barra de herramientas, letras y colores de cada programa (`COLOR`) |
| `texto.py` · `documento.py` | Documentos: interfaz · lectura y escritura |
| `edicion.py` · `imagenes.py` · `tablas.py` | Escribir y dar formato (en la hoja y en las celdas) · imágenes · tablas |
| `dialogos.py` · `pegado.py` | Diálogos del documento · pegar desde la web |
| `paginas.py` · `membrete.py` | Hojas separadas y su dibujo · imágenes del encabezado y su lugar en la hoja |
| `encabezado.py` · `notas.py` · `indice.py` | Encabezado y pie con número de página · notas al pie · tabla de contenido |
| `hoja.py` · `libro.py` | Hojas: interfaz · lectura y escritura |
| `formulas.py` · `graficas.py` | Cálculo de fórmulas · gráficas |
| `diapositivas.py` · `laminas.py` | Presentaciones: interfaz y dibujo · temas, transiciones, comentarios y diseños |
| `estructura.py` · `reglas.py` | Mover filas y columnas · formato condicional y listas |
| `dialogos_hoja.py` · `csv_oficina.py` | Diálogos de la hoja · leer y escribir CSV |
| `graficas_dia.py` · `buscar_dia.py` | Presentaciones: gráficas · buscar y reemplazar |
| `pdf.py` · `pdf_lectura.py` · `pdf_texto.py` · `pdf_hoja.py` | Escribir PDF · PDF de documentos · PDF de hojas |
| `hojas_ajenas.py` · `ods_oficina.py` · `ods_escribir.py` · `openformula.py` | Reconocer hojas de otros formatos · leer `.ods` · exportarlo · traducir fórmulas |
| `xls_oficina.py` · `xls_formulas.py` · `ole.py` | Leer `.xls` · sus fórmulas · su contenedor |
| `convertir.py` · `intermedio.py` · `docx_leer.py` · `docx_armar.py` | Pasar documentos de un formato a otro · forma común · leer y armar `.docx` |
| `odt.py` · `rtf.py` · `doc_viejo.py` · `pagina_web.py` · `web_leer.py` | ODT · RTF · leer `.doc` · escribir HTML y EPUB · leer HTML |
| `orador.py` · `presentador.py` | Notas del orador · vista del presentador |
| `borradores.py` · `guardado.py` · `elegir.py` | Recuperar lo no guardado · hojas grandes en otro hilo · elegir archivos |
| `correccion.py` · `revisor.py` | Autocorrección · revisión ortográfica guiada |
| `sistema.py` | Lo que cambia entre Linux y macOS |
| `regla.py` · `ortografia.py` | Reglas en centímetros · revisión ortográfica |
| `herramientas/` | Regenerar los íconos y las capturas de este README |

### Pruebas

```sh
python3 -m unittest discover -s pruebas -p 'prueba_[dfls]*.py'    # lectura, escritura y fórmulas
python3 pruebas/prueba_ventana.py /tmp/capturas                  # usa la app completa y guarda capturas
```

La segunda abre ventanas; también acepta nombres de partes (`… /tmp/capturas hoja atajos`). Para que no aparezcan en tu escritorio (requiere `xvfb` y `openbox`):

```sh
GDK_BACKEND=x11 GSK_RENDERER=cairo xvfb-run -a -s '-screen 0 1920x1080x24' sh -c 'openbox & sleep 1; python3 pruebas/prueba_ventana.py /tmp/capturas'
```

## Créditos

- [python-docx](https://github.com/python-openxml/python-docx), [openpyxl](https://openpyxl.readthedocs.io) y [python-pptx](https://github.com/scanny/python-pptx) para leer y escribir los archivos.
- Íconos: [Material Symbols](https://fonts.google.com/icons) de Google, con licencia Apache 2.0 (`iconos/LICENCIA-MATERIAL.txt`).

## Licencia

[MIT](LICENSE). Los íconos de Material Symbols conservan su licencia Apache 2.0.
