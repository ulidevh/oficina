/* Ejecutable de Oficina.app. Lleva Python dentro del mismo proceso: así macOS le da a la app su nombre,
   su ícono y los archivos que se abren desde el Finder. Lo compila instalar-mac.sh. */
#include <Python.h>
#include <mach-o/dyld.h>
#include <limits.h>
#include <stdlib.h>
#include <string.h>

int main(int argc, char **argv) {
    char exe[PATH_MAX], real[PATH_MAX], guion[PATH_MAX + 64];
    uint32_t n = sizeof exe;
    if (_NSGetExecutablePath(exe, &n) || !realpath(exe, real)) return 1;
    for (int i = 0; i < 2; i++) { char *p = strrchr(real, '/'); if (!p) return 1; *p = 0; }      /* .../Contents */
    snprintf(guion, sizeof guion, "%s/Resources/app/oficina.py", real);
    setenv("HOMEBREW_PREFIX", BREW, 1);
    setenv("XDG_DATA_DIRS", BREW "/share:/usr/local/share:/usr/share", 0);
    setenv("PYTHONDONTWRITEBYTECODE", "1", 1);      /* no cambiar el paquete ya firmado */
    char **a = calloc(argc + 2, sizeof *a); int k = 0;
    if (!a) return 1;
    a[k++] = PYTHON; a[k++] = guion;
    for (int i = 1; i < argc; i++) if (strncmp(argv[i], "-psn_", 5)) a[k++] = argv[i];
    return Py_BytesMain(k, a);
}
