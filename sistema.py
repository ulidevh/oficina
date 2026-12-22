"""Lo que cambia entre Linux y macOS. El resto del código no pregunta en qué sistema está."""
import glob, hashlib, locale, os, re, shutil, subprocess, sys, tempfile
from gi.repository import Gdk, GLib, Pango

MAC = sys.platform == 'darwin'
MANDO = Gdk.ModifierType.META_MASK if MAC else Gdk.ModifierType.CONTROL_MASK      # ⌘ o Ctrl


def propios(mac=MAC):
    """(Configuración, subíndice). En Mac ⌘, abre siempre las preferencias y el subíndice usa ⌃⌘−, como Pages;
    en Linux Ctrl+coma es el subíndice y Configuración usa Alt+F12, como LibreOffice."""
    return ('<Ctrl>comma', '<Control><Meta>minus') if mac else ('<Alt>F12', '<Ctrl>comma')


CONFIGURACION, SUBINDICE = propios()
TEXTO_CONFIGURACION, TEXTO_SUBINDICE = ('⌘,', '⌃⌘−') if MAC else ('Alt+F12', 'Ctrl+,')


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


_letras = {'dir': None, 'mapa': None}


def _coretext(ruta):
    """Registra una letra solo para este proceso. El Pango de Mac no sabe agregar archivos."""
    import ctypes, ctypes.util
    cf, ct = ctypes.CDLL(ctypes.util.find_library('CoreFoundation')), ctypes.CDLL(ctypes.util.find_library('CoreText'))
    cf.CFURLCreateFromFileSystemRepresentation.restype = ctypes.c_void_p; cf.CFURLCreateFromFileSystemRepresentation.argtypes = [ctypes.c_void_p, ctypes.c_char_p, ctypes.c_long, ctypes.c_bool]
    ct.CTFontManagerRegisterFontsForURL.restype = ctypes.c_bool; ct.CTFontManagerRegisterFontsForURL.argtypes = [ctypes.c_void_p, ctypes.c_uint32, ctypes.c_void_p]; cf.CFRelease.argtypes = [ctypes.c_void_p]
    r = ruta.encode(); u = cf.CFURLCreateFromFileSystemRepresentation(None, r, len(r), False)
    try: return ct.CTFontManagerRegisterFontsForURL(u, 1, None)      # 1: solo este proceso
    finally: cf.CFRelease(u)


def registrar_letras(letras):
    """Deja usar las letras incrustadas de un documento. Devuelve el mapa de letras que debe usar su vista, o None si sirve el de siempre."""
    from gi.repository import PangoCairo
    if not letras: return _letras['mapa']
    _letras['dir'] = _letras['dir'] or tempfile.mkdtemp(prefix='oficina-letras-'); nuevas = []
    for datos in letras:
        p = os.path.join(_letras['dir'], hashlib.sha1(datos).hexdigest() + '.ttf')
        if os.path.exists(p): continue
        with open(p, 'wb') as f: f.write(datos)
        nuevas.append(p)
    if MAC:
        if any([_coretext(p) for p in nuevas]): _letras['mapa'] = PangoCairo.FontMap.new()      # el mapa viejo no ve las nuevas
        return _letras['mapa']
    for p in nuevas:
        try: PangoCairo.FontMap.get_default().add_font_file(p)
        except (AttributeError, GLib.Error): pass      # Pango < 1.56 o archivo que no es una letra
    return None


def abrir_vista_previa(f):
    """En Mac se imprime desde Vista Previa. Devuelve si se pudo abrir."""
    try: return subprocess.run(['open', '-a', 'Preview', f], capture_output=True, timeout=20).returncode == 0
    except (OSError, subprocess.TimeoutExpired): return False


def instalar_diccionario(idioma, mac=MAC, datos=None):
    """Qué hacer para tener el diccionario de ortografía de un idioma ('es', 'en'…) en este sistema."""
    if mac: return 'brew reinstall aspell enchant'      # el aspell de Homebrew trae los diccionarios
    if datos is None:
        try: datos = open('/etc/os-release', encoding='utf-8').read()
        except OSError: datos = ''
    s = ' '.join(re.findall(r'^ID(?:_LIKE)?="?([^"\n]*)', datos, re.M)).lower()
    if 'debian' in s or 'ubuntu' in s: return 'sudo apt install hunspell-' + {'en': 'en-us', 'pt': 'pt-br', 'de': 'de-de'}.get(idioma, idioma)
    if 'fedora' in s or 'rhel' in s: return 'sudo dnf install hunspell-' + idioma
    if 'suse' in s: return 'sudo zypper install myspell-' + idioma
    if 'arch' in s: return 'sudo pacman -S hunspell-' + {'es': 'es_any', 'en': 'en_us', 'de': 'de'}.get(idioma, idioma)
    return 'instala el paquete hunspell-' + idioma
