#!/bin/sh
# Instala "Oficina" para tu usuario (sin sudo). Para quitarla: ./instalar.sh --quitar
set -eu
cd "$(dirname "$0")"
[ "$(uname)" != Darwin ] || exec ./instalar-mac.sh "$@"
D=${XDG_DATA_HOME:-$HOME/.local/share}
ID=io.github.ulidevh.Oficina
APP="$D/oficina/app"
if [ "${1:-}" = --quitar ]; then
    rm -rf "$APP"
    rm -f "$D/applications/$ID.desktop" "$D/icons/hicolor/scalable/apps/$ID.svg"
    update-desktop-database "$D/applications" 2>/dev/null || true
    echo "App quitada. Tus archivos no cambian."
    exit 0
fi
[ "$(id -u)" != 0 ] || { echo "Ejecútalo sin sudo"; exit 1; }
python3 -c "import gi; gi.require_version('Gtk','4.0'); gi.require_version('Adw','1')" 2>/dev/null ||
    { echo "Falta: sudo apt install python3-gi gir1.2-gtk-4.0 gir1.2-adw-1"; exit 1; }
if [ ! -d lib/docx ] || [ ! -d lib/openpyxl ] || [ ! -d lib/pptx ]; then
    command -v uv >/dev/null || { echo "Falta uv para bajar las librerías: https://docs.astral.sh/uv"; exit 1; }
    uv pip install --python /usr/bin/python3 --target lib -r requisitos.txt
fi
mkdir -p "$APP" "$D/applications" "$D/icons/hicolor/scalable/apps"
rm -rf "$APP/lib" "$APP/iconos"
cp -r lib iconos "$APP/"
install -m644 *.py "$APP/"
install -m755 oficina.py "$APP/"
install -m644 icono.svg "$D/icons/hicolor/scalable/apps/$ID.svg"
cat > "$D/applications/$ID.desktop" <<EOF
[Desktop Entry]
Type=Application
Name=Oficina
Comment=Documentos, hojas y presentaciones
Exec=/usr/bin/python3 "$APP/oficina.py" %F
Icon=$ID
Categories=Office;GTK;GNOME;
Keywords=word;excel;powerpoint;documento;hoja;presentacion;
MimeType=application/vnd.openxmlformats-officedocument.wordprocessingml.document;application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;application/vnd.ms-excel.sheet.macroEnabled.12;application/vnd.openxmlformats-officedocument.presentationml.presentation;application/vnd.oasis.opendocument.text;application/vnd.oasis.opendocument.spreadsheet;application/rtf;application/msword;application/vnd.ms-excel;text/csv;
StartupWMClass=$ID
EOF
update-desktop-database "$D/applications" 2>/dev/null || true
echo "Lista. Búscala como «Oficina» en las aplicaciones."
