"""Copias de respaldo de lo que no está guardado, para recuperarlo si la app se cierra de golpe. Sin GTK.

Cada proceso tiene su carpeta en borradores/ con un archivo «vivo» que mantiene bloqueado. El sistema suelta ese bloqueo
cuando el proceso termina, como sea: una carpeta sin bloqueo es de un cierre anormal; una bloqueada, de otra instancia."""
import contextlib, fcntl, json, os, shutil, time, uuid

VIVO = 'vivo'


class Borrador:
    """Copia que quedó de un cierre anormal."""

    def __init__(s, archivo):
        s.archivo = archivo
        s.clave, s.ext = os.path.splitext(os.path.basename(archivo))
        try:
            with open(archivo[:-len(s.ext)] + '.json', encoding='utf-8') as f:
                d = json.load(f)
        except (OSError, ValueError):
            d = {}
        d = d if isinstance(d, dict) else {}
        texto = lambda k: d[k] if isinstance(d.get(k), str) and d[k] else None
        s.nombre, s.ruta = texto('nombre'), texto('ruta')
        s.sello = tuple(d['sello']) if isinstance(d.get('sello'), list) else None
        s.riesgos = [r for r in d['riesgos'] if isinstance(r, str)] if isinstance(d.get('riesgos'), list) else []
        try:
            s.hora = os.path.getmtime(archivo)
        except OSError:
            s.hora = time.time()


class Borradores:
    def __init__(s, raiz):
        s.raiz = raiz
        s.propia = None
        s._vivo = None
        s._ajenas = {}               # carpetas de cierres anormales que esta instancia ya apartó -> bloqueo

    # ----- sesión -----
    def _carpeta(s, c):
        os.makedirs(c, mode=0o700, exist_ok=True)
        os.chmod(c, 0o700)

    @contextlib.contextmanager
    def _turno(s):
        """Una instancia a la vez crea o revisa carpetas."""
        s._carpeta(s.raiz)
        fd = os.open(os.path.join(s.raiz, '.turno'), os.O_RDWR | os.O_CREAT, 0o600)
        try:
            fcntl.flock(fd, fcntl.LOCK_EX)
            yield
        finally:
            os.close(fd)

    def _sesion(s):
        if s.propia and os.path.isdir(s.propia):
            return s.propia
        if s._vivo is not None:
            os.close(s._vivo)
            s._vivo = s.propia = None
        with s._turno():
            c = os.path.join(s.raiz, uuid.uuid4().hex)
            s._carpeta(c)
            fd = os.open(os.path.join(c, VIVO), os.O_RDWR | os.O_CREAT, 0o600)
            try:
                fcntl.flock(fd, fcntl.LOCK_EX | fcntl.LOCK_NB)
            except OSError:
                os.close(fd)
                raise
            s._vivo, s.propia = fd, c
        return c

    # ----- guardar y borrar -----
    def preparar(s, clave, ext, datos):
        """Devuelve guardar(escribir): deja la copia completa o conserva la anterior. Se puede usar en otro hilo."""
        base = os.path.join(s._sesion(), clave)

        def guardar(escribir):
            nuevo = os.path.join(os.path.dirname(base), '.nuevo-' + clave)
            try:
                escribir(nuevo + ext)
                os.chmod(nuevo + ext, 0o600)
                fd = os.open(nuevo + '.json', os.O_WRONLY | os.O_CREAT | os.O_TRUNC, 0o600)
                with open(fd, 'w', encoding='utf-8') as f:
                    json.dump(datos, f)
                os.replace(nuevo + ext, base + ext)
                os.replace(nuevo + '.json', base + '.json')
            finally:
                for e in (ext, '.json'):
                    with contextlib.suppress(OSError):
                        os.unlink(nuevo + e)
        return guardar

    def borrar(s, clave):
        """Quita la copia de una página de esta sesión."""
        if clave and s.propia:
            s._quitar(s.propia, clave)

    @staticmethod
    def _quitar(carpeta, clave):
        try:
            nombres = os.listdir(carpeta)
        except OSError:
            return
        for n in sorted(nombres, key=lambda n: n.endswith('.json')):       # el archivo primero, sus datos después
            if os.path.splitext(n)[0] == clave:
                with contextlib.suppress(OSError):
                    os.unlink(os.path.join(carpeta, n))

    # ----- recuperar -----
    @staticmethod
    def _copias(carpeta):
        return [os.path.join(carpeta, n) for n in sorted(os.listdir(carpeta))
                if n != VIVO and n[0] != '.' and not n.endswith('.json')]

    def huerfanos(s):
        """Copias de cierres anormales, la más reciente primero. Quedan apartadas para esta instancia."""
        if not os.path.isdir(s.raiz):
            return []
        with s._turno():
            for n in os.listdir(s.raiz):
                c = os.path.join(s.raiz, n)
                if c == s.propia or c in s._ajenas or os.path.islink(c) or not os.path.isdir(c):
                    continue
                fd = os.open(os.path.join(c, VIVO), os.O_RDWR | os.O_CREAT, 0o600)
                try:
                    fcntl.flock(fd, fcntl.LOCK_EX | fcntl.LOCK_NB)
                except OSError:                # sigue viva, o no se puede saber
                    os.close(fd)
                    continue
                s._ajenas[c] = fd
        r = [Borrador(a) for c in list(s._ajenas) for a in s._copias(c)]
        s._limpiar()
        return sorted(r, key=lambda b: -b.hora)

    def adoptar(s, b):
        """La copia recuperada pasa a esta sesión: sigue protegida hasta que se guarde o se descarte."""
        de, a = b.archivo[:-len(b.ext)], os.path.join(s._sesion(), b.clave)
        os.replace(de + b.ext, a + b.ext)
        with contextlib.suppress(FileNotFoundError):
            os.replace(de + '.json', a + '.json')
        b.archivo = a + b.ext
        s._limpiar()

    def descartar(s, b):
        s._quitar(os.path.dirname(b.archivo), b.clave)
        s._limpiar()

    def _limpiar(s):
        """Quita las carpetas apartadas que ya no tienen copias."""
        for c, fd in list(s._ajenas.items()):
            if not os.path.isdir(c) or not s._copias(c):
                shutil.rmtree(c, ignore_errors=True)
                os.close(fd)
                del s._ajenas[c]

    def cerrar(s):
        """Al salir. Si quedó alguna copia, se conserva y se ofrece la próxima vez."""
        if s._vivo is None:
            return
        if os.path.isdir(s.propia) and not s._copias(s.propia):
            shutil.rmtree(s.propia, ignore_errors=True)
        os.close(s._vivo)
        s._vivo = s.propia = None
