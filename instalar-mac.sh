#!/bin/sh
# Instala "Oficina" en ~/Applications (sin sudo). Para quitarla: ./instalar.sh --quitar
set -eu
cd "$(dirname "$0")"
ID=io.github.ulidevh.Oficina
APP="$HOME/Applications/Oficina.app"
LS=/System/Library/Frameworks/CoreServices.framework/Frameworks/LaunchServices.framework/Support/lsregister
if [ "${1:-}" = --quitar ]; then
    "$LS" -u "$APP" 2>/dev/null || true
    rm -rf "$APP"
    echo "App quitada. Tus archivos no cambian."
    exit 0
fi
[ "$(id -u)" != 0 ] || { echo "Ejecútalo sin sudo"; exit 1; }
command -v brew >/dev/null || { echo "Falta Homebrew: https://brew.sh"; exit 1; }
B=$(brew --prefix)
PAQUETES="gtk4 libadwaita pygobject3 adwaita-icon-theme librsvg enchant"
for p in $PAQUETES; do
    brew list --formula "$p" >/dev/null 2>&1 || { echo "Falta: brew install $PAQUETES"; exit 1; }
done
# El Python de Homebrew que tenga PyGObject
PY=
for v in 3.15 3.14 3.13; do
    p="$B/opt/python@$v/bin/python$v"
    if [ -x "$p" ] && "$p" -c "import gi; gi.require_version('Gtk','4.0'); gi.require_version('Adw','1'); from gi.repository import Adw" 2>/dev/null; then PY=$p; break; fi
done
[ -n "$PY" ] || { echo "Ningún Python de Homebrew tiene PyGObject. Prueba: brew install python@3.14 && brew reinstall pygobject3"; exit 1; }

T=$(mktemp -d); trap 'rm -rf "$T"' EXIT
C="$T/Oficina.app/Contents"
mkdir -p "$C/MacOS" "$C/Resources/app"
cp *.py "$C/Resources/app/"; cp -R iconos "$C/Resources/app/"
mkdir -p "$C/Resources/app/iconos/hicolor/scalable/apps"
cp icono.svg "$C/Resources/app/iconos/hicolor/scalable/apps/$ID.svg"
"$PY" -m pip install --quiet --disable-pip-version-check --target "$C/Resources/app/lib" -r requisitos.txt
clang -O2 -DBREW="\"$B\"" -DPYTHON="\"$PY\"" $("$PY-config" --includes) herramientas/lanzador-mac.c -o "$C/MacOS/Oficina" $("$PY-config" --embed --ldflags) -Wl,-rpath,"$B/lib"      # PyGObject busca ahí las librerías
mkdir "$T/o.iconset"
for n in 16 32 128 256 512; do
    "$B/bin/rsvg-convert" -w $n -h $n icono.svg -o "$T/o.iconset/icon_${n}x${n}.png"
    "$B/bin/rsvg-convert" -w $((n * 2)) -h $((n * 2)) icono.svg -o "$T/o.iconset/icon_${n}x${n}@2x.png"
done
iconutil -c icns "$T/o.iconset" -o "$C/Resources/Oficina.icns"
tipo() { echo "<dict><key>CFBundleTypeName</key><string>$1</string><key>CFBundleTypeRole</key><string>Editor</string><key>LSHandlerRank</key><string>Alternate</string><key>LSItemContentTypes</key><array><string>$2</string></array></dict>"; }
cat > "$C/Info.plist" <<EOF
<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0"><dict>
<key>CFBundleName</key><string>Oficina</string>
<key>CFBundleIdentifier</key><string>$ID</string>
<key>CFBundleExecutable</key><string>Oficina</string>
<key>CFBundleIconFile</key><string>Oficina</string>
<key>CFBundlePackageType</key><string>APPL</string>
<key>CFBundleShortVersionString</key><string>0.1</string>
<key>CFBundleVersion</key><string>1</string>
<key>CFBundleDevelopmentRegion</key><string>es</string>
<key>NSHighResolutionCapable</key><true/>
<key>CFBundleDocumentTypes</key><array>
$(tipo "Documento de Word" org.openxmlformats.wordprocessingml.document)
$(tipo "Hoja de Excel" org.openxmlformats.spreadsheetml.sheet)
$(tipo "Presentación de PowerPoint" org.openxmlformats.presentationml.presentation)
</array>
</dict></plist>
EOF
plutil -lint -s "$C/Info.plist"
codesign --force --deep --sign - "$T/Oficina.app"
mkdir -p "$HOME/Applications"; rm -rf "$APP"; mv "$T/Oficina.app" "$APP"
"$LS" -f "$APP" 2>/dev/null || true
echo "Lista. Búscala como «Oficina» en ~/Applications o en Spotlight."
