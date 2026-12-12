"""Lo que cambia entre Linux y macOS. El resto del código no pregunta en qué sistema está."""
import glob, locale, os, re, shutil, subprocess, sys
from gi.repository import Gdk, Pango

MAC = sys.platform == 'darwin'
MANDO = Gdk.ModifierType.META_MASK if MAC else Gdk.ModifierType.CONTROL_MASK      # ⌘ o Ctrl


def atajo(t, mac=MAC):
    """'Guardar (Ctrl+S)' -> 'Guardar (⌘S)' en Mac."""
    if not mac or not t: return t
    for a, b in (('Ctrl+Shift+', '⇧⌘'), ('Ctrl+Alt+', '⌥⌘'), ('Ctrl+clic', '⌘+clic'), ('Ctrl+', '⌘')): t = t.replace(a, b)
    return t


def tecla(k, mac=MAC): return k.replace('<Ctrl>', '<Meta>') if mac else k


def igualar_puntos(aj, mac=MAC):
    """Mac dibuja 72 puntos por pulgada y las páginas se miden a 96: sin esto el texto sale un 25 % más chico. La letra de los menús no cambia."""
    if not mac: return
    d = Pango.FontDescription.from_string(aj.props.gtk_font_name or 'Sans 13'); antes = aj.props.gtk_xft_dpi
    antes = antes / 1024 if antes > 0 else 72
    if d.get_size() and not d.get_size_is_absolute(): d.set_size(round(d.get_size() * antes / 96))
    aj.props.gtk_xft_dpi = 96 * 1024; aj.props.gtk_font_name = d.to_string()


def soffice():
    """Ruta de LibreOffice o None."""
    r = shutil.which('soffice')
    if r or not MAC: return r
    return next((p for b in ('/Applications', os.path.expanduser('~/Applications')) if os.path.exists(p := b + '/LibreOffice.app/Contents/MacOS/soffice')), None)


def enchant():
    """Nombres con los que puede estar la biblioteca de ortografía."""
    if not MAC: return ['libenchant-2.so.2']
    return [f for b in (os.environ.get('HOMEBREW_PREFIX'), '/opt/homebrew', '/usr/local') if b for f in sorted(glob.glob(b + '/lib/libenchant-2*.dylib'))]


def idioma():
    l = locale.getlocale()[0] or os.environ.get('LANG', '')
    if MAC and not re.match(r'[a-z]{2}_[A-Z]{2}', l):      # abierta desde el Finder no hay LANG
        try: l = subprocess.run(['defaults', 'read', '-g', 'AppleLocale'], capture_output=True, text=True, timeout=5).stdout.strip().replace('-', '_')
        except (OSError, subprocess.TimeoutExpired): pass
    m = re.match(r'[a-z]{2}(_[A-Z]{2})?', l); return m.group() if m else 'es_MX'


def abrir_vista_previa(f):
    """En Mac se imprime desde Vista Previa. Devuelve si se pudo abrir."""
    try: return subprocess.run(['open', '-a', 'Preview', f], capture_output=True, timeout=20).returncode == 0
    except (OSError, subprocess.TimeoutExpired): return False
