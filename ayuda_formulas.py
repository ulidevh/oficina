"""Firmas y descripciones de las funciones que calcula Oficina."""
import re

import formulas as F


# Nombres internos, argumentos en español y descripción breve.
FUNCIONES = dict(l.split('|', 1) for l in '''
ABS|número|Devuelve el valor absoluto de un número.
AND|lógico1; [lógico2]; …|Devuelve VERDADERO si todas las condiciones se cumplen.
AVERAGE|número1; [número2]; …|Calcula la media aritmética de los valores numéricos.
AVERAGEIF|rango; criterio; [rango_promedio]|Promedia los valores que cumplen un criterio.
AVERAGEIFS|rango_promedio; rango1; criterio1; …|Promedia los valores que cumplen todos los criterios.
CHOOSE|índice; valor1; [valor2]; …|Devuelve el valor que ocupa la posición indicada.
CLEAN|texto|Quita del texto los primeros 32 caracteres de control ASCII.
COLUMN|[referencia]|Devuelve el número de columna de una referencia o de la celda actual.
COLUMNS|rango|Cuenta las columnas de un rango.
CONCAT|texto1; [texto2]; …|Une textos y valores de rangos sin añadir separadores.
CONCATENATE|texto1; [texto2]; …|Une varios valores de texto en uno solo.
CORREL|rango1; rango2|Calcula la correlación lineal de dos conjuntos de valores.
COS|radianes|Devuelve el coseno de un ángulo en radianes.
COUNT|valor1; [valor2]; …|Cuenta los valores numéricos.
COUNTA|valor1; [valor2]; …|Cuenta las celdas que tienen un valor.
COUNTBLANK|rango|Cuenta las celdas vacías o con texto vacío.
COUNTIF|rango; criterio|Cuenta las celdas que cumplen un criterio.
COUNTIFS|rango1; criterio1; …|Cuenta las celdas que cumplen todos los criterios.
DATE|año; mes; día|Construye una fecha a partir de sus componentes.
DATEDIF|inicio; fin; unidad|Calcula la diferencia entre fechas en días, meses o años completos.
DAY|fecha|Devuelve el día del mes, del 1 al 31.
DAYS|fin; inicio|Calcula cuántos días separan dos fechas.
DEGREES|radianes|Convierte radianes a grados.
EDATE|inicio; meses|Desplaza una fecha el número de meses indicado.
EOMONTH|inicio; meses|Devuelve el último día de un mes a partir de una fecha.
EXACT|texto1; texto2|Comprueba si dos textos son idénticos, incluidas las mayúsculas.
EXP|número|Eleva la constante e a la potencia indicada.
FACT|número|Calcula el factorial de un entero no negativo.
FALSE||Devuelve el valor lógico FALSO.
FIND|texto_buscado; texto; [inicio]|Busca texto y devuelve su posición. Distingue mayúsculas.
FV|tasa; períodos; pago; [valor_actual]; [tipo]|Calcula el valor futuro con pagos y una tasa constantes.
GCD|número1; [número2]; …|Calcula el máximo común divisor de varios enteros.
HLOOKUP|valor; tabla; fila; [aproximado]|Busca en la primera fila de una tabla y devuelve un valor de otra fila.
HOUR|hora|Devuelve la hora, de 0 a 23.
IF|condición; [si_verdadero]; [si_falso]|Elige un resultado según se cumpla o no una condición.
IFERROR|valor; si_error|Devuelve un valor alternativo si el cálculo da un error.
IFNA|valor; si_no_disponible|Devuelve un valor alternativo si el cálculo da #N/A.
IFS|condición1; resultado1; …|Devuelve el resultado asociado a la primera condición verdadera.
INDEX|rango; fila; [columna]|Obtiene el valor de una posición dentro de un rango.
INT|número|Redondea hacia abajo al entero más cercano.
ISBLANK|valor|Comprueba si la celda está vacía.
ISERR|valor|Comprueba si el valor es un error distinto de #N/A.
ISERROR|valor|Comprueba si el valor es un error.
ISLOGICAL|valor|Comprueba si el valor es VERDADERO o FALSO.
ISNA|valor|Comprueba si el valor es el error #N/A.
ISNUMBER|valor|Comprueba si el valor es numérico.
ISOWEEKNUM|fecha|Devuelve el número de semana ISO de una fecha.
ISTEXT|valor|Comprueba si el valor es texto.
LARGE|rango; posición|Devuelve el enésimo valor más grande de un rango.
LCM|número1; [número2]; …|Calcula el mínimo común múltiplo de varios enteros.
LEFT|texto; [cantidad]|Extrae caracteres del principio del texto.
LEN|texto|Cuenta los caracteres del texto, incluidos los espacios.
LN|número|Calcula el logaritmo natural de un número.
LOG|número; [base]|Calcula el logaritmo en la base indicada, o en base 10.
LOG10|número|Calcula el logaritmo en base 10.
LOWER|texto|Convierte el texto a minúsculas.
MATCH|valor; rango; [tipo]|Busca un valor y devuelve su posición dentro del rango.
MAX|número1; [número2]; …|Devuelve el mayor de los valores numéricos.
MAXIFS|rango_máximo; rango1; criterio1; …|Devuelve el mayor valor que cumple todos los criterios.
MEDIAN|número1; [número2]; …|Devuelve el valor central de un conjunto ordenado de números.
MID|texto; inicio; cantidad|Extrae caracteres a partir de una posición del texto.
MIN|número1; [número2]; …|Devuelve el menor de los valores numéricos.
MINIFS|rango_mínimo; rango1; criterio1; …|Devuelve el menor valor que cumple todos los criterios.
MINUTE|hora|Devuelve el minuto, de 0 a 59.
MOD|número; divisor|Devuelve el residuo de una división.
MODE|número1; [número2]; …|Devuelve el valor numérico que más se repite.
MONTH|fecha|Devuelve el número de mes, del 1 al 12.
MROUND|número; múltiplo|Redondea al múltiplo indicado más cercano.
NA||Devuelve el error #N/A para indicar que un dato falta.
NETWORKDAYS|inicio; fin; [festivos]|Cuenta los días de lunes a viernes entre dos fechas, descontando festivos.
NOT|lógico|Invierte el valor lógico recibido.
NOW||Devuelve la fecha y la hora actuales.
NPV|tasa; valor1; [valor2]; …|Calcula el valor actual neto de una serie de flujos periódicos.
OR|lógico1; [lógico2]; …|Devuelve VERDADERO si al menos una condición se cumple.
PERCENTILE|rango; proporción|Calcula el percentil de un rango para una proporción entre 0 y 1.
PI||Devuelve el número π.
PMT|tasa; períodos; valor_actual; [valor_futuro]; [tipo]|Calcula un pago periódico de importe y tasa constantes.
POWER|base; exponente|Eleva un número a la potencia indicada.
PRODUCT|número1; [número2]; …|Multiplica los valores numéricos.
PROPER|texto|Pone en mayúscula la primera letra de cada palabra.
PV|tasa; períodos; pago; [valor_futuro]; [tipo]|Calcula el valor actual con pagos y una tasa constantes.
QUARTILE|rango; cuartil|Devuelve un cuartil de un rango, del mínimo (0) al máximo (4).
QUOTIENT|numerador; denominador|Devuelve la parte entera del cociente de una división.
RADIANS|grados|Convierte grados a radianes.
RANK|número; rango; [orden]|Devuelve la posición de un número al ordenar los valores del rango.
REPLACE|texto; inicio; cantidad; texto_nuevo|Reemplaza un tramo de texto por el texto indicado.
REPT|texto; veces|Repite el texto el número de veces indicado.
RIGHT|texto; [cantidad]|Extrae caracteres del final del texto.
ROUND|número; [decimales]|Redondea un número a la cantidad indicada de decimales.
ROUNDDOWN|número; [decimales]|Redondea un número hacia cero.
ROUNDUP|número; [decimales]|Redondea un número alejándolo de cero.
ROW|[referencia]|Devuelve el número de fila de una referencia o de la celda actual.
ROWS|rango|Cuenta las filas de un rango.
SEARCH|texto_buscado; texto; [inicio]|Busca texto y devuelve su posición sin distinguir mayúsculas.
SECOND|hora|Devuelve el segundo, de 0 a 59.
SIGN|número|Devuelve −1, 0 o 1 según el signo del número.
SIN|radianes|Devuelve el seno de un ángulo en radianes.
SMALL|rango; posición|Devuelve el enésimo valor más pequeño de un rango.
SQRT|número|Calcula la raíz cuadrada de un número no negativo.
STDEV|número1; [número2]; …|Calcula la desviación estándar de una muestra.
STDEVP|número1; [número2]; …|Calcula la desviación estándar de toda la población.
SUBSTITUTE|texto; texto_anterior; texto_nuevo; [aparición]|Sustituye todas las apariciones de un texto o solo la indicada.
SUM|número1; [número2]; …|Suma números, referencias y rangos de celdas.
SUMIF|rango; criterio; [rango_suma]|Suma los valores que cumplen un criterio.
SUMIFS|rango_suma; rango1; criterio1; …|Suma los valores que cumplen todos los criterios.
SUMPRODUCT|rango1; [rango2]; …|Multiplica los valores correspondientes de los rangos y suma los productos.
SUMSQ|número1; [número2]; …|Suma los cuadrados de los valores numéricos.
TAN|radianes|Devuelve la tangente de un ángulo en radianes.
TEXT|valor; formato|Muestra un número o una fecha como texto con el formato indicado.
TEXTAFTER|texto; delimitador; [aparición]; [modo]; [extremo]; [si_no_hay]|Extrae el texto que está después de un delimitador.
TEXTBEFORE|texto; delimitador; [aparición]; [modo]; [extremo]; [si_no_hay]|Extrae el texto que está antes de un delimitador.
TEXTJOIN|separador; omitir_vacíos; texto1; …|Une textos y rangos con el separador indicado y puede omitir los vacíos.
TIME|hora; minuto; segundo|Construye una hora a partir de sus componentes.
TODAY||Devuelve la fecha de hoy.
TRIM|texto|Quita espacios iniciales, finales y repetidos entre palabras.
TRUE||Devuelve el valor lógico VERDADERO.
TRUNC|número; [decimales]|Corta los decimales sobrantes sin redondear.
UNICHAR|código|Devuelve el carácter asociado a un número Unicode.
UNICODE|texto|Devuelve el número Unicode del primer carácter.
UPPER|texto|Convierte el texto a mayúsculas.
VALUE|texto|Convierte a número un texto que representa un valor numérico.
VAR|número1; [número2]; …|Calcula la varianza de una muestra.
VARP|número1; [número2]; …|Calcula la varianza de toda la población.
VLOOKUP|valor; tabla; columna; [aproximado]|Busca en la primera columna de una tabla y devuelve un valor de otra columna.
WEEKDAY|fecha; [tipo]|Devuelve el número del día de la semana.
WORKDAY|inicio; días; [festivos]|Desplaza una fecha en días laborables, descontando los festivos.
XLOOKUP|valor; rango_búsqueda; rango_resultado; [si_no_hay]; [coincidencia]; [orden]|Busca un valor en un rango y devuelve el correspondiente de otro rango.
XOR|lógico1; [lógico2]; …|Devuelve VERDADERO si se cumple un número impar de condiciones.
YEAR|fecha|Devuelve el año de una fecha.
'''.strip().splitlines())

for moderno, clasico in [('PERCENTILE.INC', 'PERCENTILE'), ('QUARTILE.INC', 'QUARTILE'), ('STDEV.S', 'STDEV'),
                         ('STDEV.P', 'STDEVP'), ('VAR.S', 'VAR'), ('VAR.P', 'VARP')]:
    FUNCIONES[moderno] = FUNCIONES[clasico]


def normalizar(nombre):
    return re.sub(r'^_XLFN\.(_XLWS\.)?', '', nombre.upper()).translate(F._sin_acento)


_nombres = {normalizar(n): n for n in FUNCIONES}
_nombres.update({normalizar(esp): ing for esp, ing in F.ES.items() if ing in FUNCIONES})
_prefijos = sorted(_nombres, key=lambda n: (len(n), n))
_nombre = re.compile(r'[^\W\d][\w.]*')
_tokens = re.compile(r'''"(?:[^"]|"")*(?:"|$)|'(?:[^']|'')*(?:'|$)|[^\W\d][\w.]*|[^\s]''')


def ficha(ingles, visible=None):
    argumentos, descripcion = FUNCIONES[ingles].split('|', 1)
    nombre = visible or F.EN.get(ingles, ingles)
    return f'{nombre}({argumentos})', descripcion


def sugerir(formula, cursor):
    """Describe el nombre en edición o la llamada más cercana al cursor."""
    if not formula.startswith('=') or cursor <= 1:
        return None
    prefijo = formula[1:cursor]
    pila, anterior, final = [], '', 0
    delante = ''
    for token in _tokens.finditer(prefijo):
        texto = token[0]
        if texto == '(':
            ingles = _nombres.get(normalizar(anterior))
            pila.append((ingles, normalizar(anterior) if anterior.upper().startswith('_XLFN.') else anterior.upper()) if ingles else None)
        elif texto == ')' and pila:
            pila.pop()
        delante, anterior, final = anterior, texto, token.end()

    activa = next((v for v in reversed(pila) if v is not None), None)
    if final == len(prefijo) and delante not in ('!', '$', ':') and _nombre.fullmatch(anterior):
        clave = normalizar(anterior)
        if clave in _nombres:
            visible = clave if anterior.upper().startswith('_XLFN.') else anterior.upper()
            return ficha(_nombres[clave], visible)
        if clave and (not activa or len(clave) >= 2):
            for posible in _prefijos:
                if posible.startswith(clave):
                    ingles = _nombres[posible]
                    esp = F.EN.get(ingles, ingles)
                    return ficha(ingles, esp if normalizar(esp).startswith(clave) else posible)
    return ficha(*activa) if activa else None
