# Oficina

Documentos (`.docx`), hojas (`.xlsx`) y presentaciones (`.pptx`) con la sencillez del Editor de texto de GNOME. Python + GTK4/libadwaita.

    ./instalar.sh            # instala para tu usuario, sin sudo
    ./instalar.sh --quitar
    python3 oficina.py       # sin instalar

Pruebas: `python3 -m unittest discover -s pruebas -p 'prueba_[dfl]*.py'` y `python3 pruebas/prueba_ventana.py CARPETA` (guarda capturas).

- `documento.py`, `libro.py`, `formulas.py`: modelos, sin GTK. `texto.py`, `hoja.py`, `diapositivas.py`: páginas. `oficina.py`: ventana.
- En Word, los párrafos sin editar se guardan tal como venían; lo que no se entiende se ve como etiqueta gris y se conserva.
- En Excel, openpyxl no conserva formas, minigráficos, segmentaciones ni controles: la app avisa antes de guardar.

Íconos: [Material Symbols](https://fonts.google.com/icons) (Apache 2.0, ver `iconos/LICENCIA-MATERIAL.txt`); se regeneran con `herramientas/generar-iconos.py`. Gráficas: `graficas.py`.

Colores de cada programa: `COLOR` en `comun.py`. Reglas: `regla.py`. Ortografía: `ortografia.py`. Temas, transiciones y comentarios de PowerPoint: `laminas.py`.
