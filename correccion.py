"""Corrección automática al escribir: errores frecuentes e inequívocos del español y mayúscula al empezar oración. Sin GTK.

La lista está revisada a mano y con los diccionarios de España y México: si la forma sin acento también es una palabra
(esta, mas, solo, publico, ingles, linea, numero…), no está aquí. Lo dudoso solo se subraya."""
import re
from ortografia import idioma_de, puntos_idioma, sin_acentos, token_raro

# Palabras correctas: el error es escribirlas sin acento (o sin diéresis).
ACENTOS = '''
acá académica académico académicos acción ácido ácidos actuación además administración aérea aéreas aéreo aéreos afirmación ágil ágiles ahí alegría
alegrías alemán algodón algún alimentación allá allí ampliación análisis ángulos antigüedad aplicación aprobación aquí árbol árboles área áreas árido
artículos asesoría asesorías así asociación ataúd atención atrás automática automáticamente automáticas automático automáticos automóvil autorización
avión azúcar balón básica básicamente básicas básico básicos batería baterías baúl bibliografía bilingüe bilingües biología botón brújula buzón café
cafés cafetería caído cajón cálculos cálida cálido calificación cámara cámaras camión canción capacitación capítulos cárcel carnicería catálogos
categoría categorías cédula cédulas celebración célula células centímetro centímetros certificación científica científicas científico científicos
cigüeña cinturón circulación círculos clásica clásico clasificación códice código códigos colaboración colección combinación comisión cómoda
cómodamente cómodo cómodos comparación compañía compañías competición composición comprobación común comunicación concentración conclusión condición
conexión configuración confirmación confusión conservación consideración constitución construcción consultoría contaminación contratación contribución
conversación conversión coordinación corazón corrección cotización creación créditos creía creían creído crímenes currículum danés deberá deberán
debería deberíamos deberían deberías debía debíamos debían débil débiles débito década décadas decía decíamos decían decías decisión declaración
definición demás democrática democrático demostración depósitos descripción después destrucción determinación detrás devolución día diálogos días
dieciséis difícil difíciles difícilmente dimensión dinámica dinámico diplomático dirá dirán dirección diría dirían discusión disposición distribución
división documentación donación duración ecología ecológica ecológico economía economías económica económicamente económicas económico económicos
edición educación ejecución ejércitos elaboración elección electrodoméstico electrónica electrónicas electrónico electrónicos eliminación emisión
emoción energética energético energía energías énfasis época épocas equivocación éramos escalón escocés esdrújula específicamente específicos espíritu
espíritus espontánea espontáneo estábamos estación estadía estadística estadísticas estadístico están estará estarán estarás estaría estaríamos
estarían estarías estéril estratégica estratégico estrés estúpido estuviéramos evaluación evolución exámenes excepción existía existían éxito éxitos
expansión explicación explosión exportación exposición expresión extensión fácil fáciles fácilmente facturación federación fértil filosofía finlandés
física físico físicos formación fotografía fotografías frágil francés fuéramos función fundación ganadería garantía garantías generación genérica
genérico géneros geografía geográfica geográfico gráfico gráficos gramática guía guías gustaría gustarían había habíamos habían habías hábil hábiles
habitación hábitos habrá habrán habría habríamos habrían habrías hacíamos hacían hacías hará harán harás haría haríamos harían harías héroe héroes
hiciéramos higiénico hipótesis histórica históricamente histórico históricos holandés húmeda húmedo íbamos idéntica idéntico idénticos identificación
iluminación ilusión ilustración imágenes imaginación importación impresión inauguración inclinación inclusión indicación índice índices inflación
información informática informático ingeniería innovación inscripción inspección instalación instantánea instantáneo institución instrucción
integración intención interés interpretación introducción inútil inversión investigación invitación irán irlandés irónico jamás japonés jardín jóvenes
jurídica jurídico justificación kilómetro kilómetros lámpara lámparas lápices lápiz legislación leían leído leídos liberación librería librerías líder
limitación lingüística lingüístico líquidos localización lógicamente lógico lógicos lotería mágica mágico maíz manifestación matemática matemáticas
matemático máximas máximo máximos mayoría mecánica mecánico medicación médicos mediodía melón mensajería méritos método metodología métodos miércoles
milímetro milímetros millón minería mínima mínimo mínimos minoría misión modificación módulos montón motivación móvil móviles murciélago murciélagos
músicos nación navegación negociación ningún notificación numérica numérico números obligación observación ocasión océano océanos oído oídos opción
operación opinión oposición óptica ópticas oración organización orientación orígenes ortografía país países pájaro pájaros pálida pálido panadería
pantalón parálisis parecía parecían paréntesis párrafo párrafos participación pasión patrón película películas pensión perdón perfección periódico
periódicos permisión pésimo petición petróleo pingüino pingüinos plástico plásticos plátano plátanos población podía podíamos podían podías podrá
podrán podrás podría podríamos podrían podrías policía policías político políticos portátil portugués posición prácticamente prácticos precaución
precisión preocupación preparación presentación presión prevención previsión problemático producción profesión programación prohibición promoción
pronunciación propósito propósitos protección provisión próxima próximamente próximas próximo próximos psicología psicológica psicológico publicación
públicamente públicos pudiéramos quería queríamos querían querías querría química químicos quizás raíces raíz rápida rápidamente rápidas rápido
rápidos ratón razón reacción realización recepción recién recomendación récord recuperación reducción reflexión región relación relámpago relámpagos
religión renovación reparación representación reproducción república repúblicas reservación resolución restauración resúmenes reunión revisión
revolución ridículo rincón robótica romántica romántico sábado sábados sabíamos sabían sabiduría salón satisfacción sección según selección semáforo
semáforos sensación separación serán sesión sílaba sílabas símbolo símbolos simpática simpático simulación síntesis sistemática sistemático situación
sociología sofá sólidos solución supervisión suspensión sustitución también técnicamente técnico técnicos tecnología tecnologías tecnológica
tecnológico tecnológicos telefónica telefónico teléfono teléfonos televisión tendrá tendrán tendrás tendría tendríamos tendrían tendrías teníais
teníamos tenían tenías tensión teoría teorías teórica teóricamente teórico terminación términos tesorería tiburón tímida tímido típica típicamente
típico títulos todavía traducción trágico traía traían traído transacción transformación transición transmisión transportación través triángulo
triángulos tubería tuberías turística turístico turísticos tuviéramos ubicación últimamente últimos única únicamente únicas único únicos unión útil
útiles utilización vacación vacío validación valoración variación vegetación vehículo vehículos veintidós veintiséis veintitrés vendrá vendrán vendría
vendrían veníamos venían vergüenza verificación versión vértice vértices víctima víctimas vírgenes visión vivía vivían volúmenes votación
'''.split()

# Error -> palabra correcta.
CAMBIOS = '''
absorver absorber, adquicicion adquisición, adquiciones adquisiciones, adquisicion adquisición, agradescer agradecer, agradesco agradezco,
agredecer agradecer, analisar analizar, analizis análisis, analísis análisis, anexsar anexar, apesar a pesar, aprobechar aprovechar,
aprobecho aprovecho, asique así que, atencíon atención, atravez a través, atravieza atraviesa, atravéz a través, aveces a veces, avisame avísame,
basicamnete básicamente, bein bien, canbiar cambiar, canbio cambio, canbios cambios, canpo campo, caundo cuando, cno con, comenso comenzó,
comite comité, comites comités, companero compañero, companeros compañeros, compania compañía, companias compañías, conciente consciente,
concientes conscientes, condolensias condolencias, conosco conozco, conose conoce, conoser conocer, conpañia compañía, conpra compra, conprar comprar,
contrasena contraseña, contrasenas contraseñas, convinacion combinación, convinar combinar, correcion corrección, correción corrección, corrreo correo,
crímen crimen, cuadno cuando, cuanod cuando, derrepente de repente, desarollar desarrollar, desarollo desarrollo, desarrolo desarrollo,
desicion decisión, desiciones decisiones, desición decisión, desir decir, desirle decirle, desision decisión, devido debido, diferensia diferencia,
diferiencia diferencia, digame dígame, diganme díganme, dijieron dijeron, direccion dirección, direcion dirección, disculpeme discúlpeme,
disenar diseñar, diseno diseño, disenos diseños, dió dio, dle del, empesar empezar, empeso empezó, enpezar empezar, enpresa empresa, enpresas empresas,
enserio en serio, entocnes entonces, entonses entonces, envez en vez, envieme envíeme, escrivio escribió, escrivir escribir, espanol español,
espanola española, espanoles españoles, espectativa expectativa, espectativas expectativas, estava estaba, estavan estaban, estube estuve,
estubieron estuvieron, estubo estuvo, etnonces entonces, excelnte excelente, exelente excelente, exelentes excelentes, exepcion excepción,
exepción excepción, exepto excepto, extrangero extranjero, extrangeros extranjeros, exámen examen, fué fue, fuí fui, gracais gracias, grasias gracias,
grcias gracias, haci así, hacér hacer, hagamoslo hagámoslo, haser hacer, hechar echar, hiba iba, hiban iban, hize hice, hizieron hicieron,
hizimos hicimos, hobjetivo objetivo, importnate importante, improtante importante, imágen imagen, inforamcion información, informasion información,
informcion información, infromacion información, inportante importante, inportantes importantes, jeneral general, jente gente, jóven joven,
llameme llámeme, llendo yendo, lso los, manana mañana, mucoh mucho, muhco mucho, márgen margen, nadien nadie, naser nacer, necesairo necesario,
necesrio necesario, nescesario necesario, nesecario necesario, nesecita necesita, nesesario necesario, nesesidad necesidad, nesesita necesita,
nesesito necesito, obejtivo objetivo, objetibo objetivo, objetibos objetivos, objetvo objetivo, ocacion ocasión, ocaciones ocasiones, ocación ocasión,
ocn con, ofresco ofrezco, organisar organizar, orígen origen, paresco parezco, parese parece, pequena pequeña, pequeno pequeño, pequenos pequeños,
permitame permítame, perosna persona, perosnas personas, porblema problema, porfavor por favor, porqe porque, porqeu porque, poruqe porque,
poryecto proyecto, pra para, praa para, presona persona, presonas personas, preveer prever, probelma problema, problmea problema, proque porque,
provable probable, provablemente probablemente, provar probar, proyecot proyecto, proyetco proyecto, proyeto proyecto, psicologo psicólogo,
psicologos psicólogos, qe que, qeu que, quimíca química, quizo quiso, rapído rápido, realisar realizar, recivi recibí, recivido recibido,
recivio recibió, recivir recibir, reciviste recibiste, resúmen resumen, reunio reunió, reunon reunión, rrecibir recibir, senor señor, senora señora,
senores señores, siempe siempre, sienpre siempre, siepmre siempre, sigueinte siguiente, siguente siguiente, solamnete solamente,
suceptible susceptible, sucesivamnete sucesivamente, sugerencía sugerencia, tabmien también, tamano tamaño, tamanos tamaños, tambein también,
tambine también, tambíen también, tamvien también, tanbien también, tanpoco tampoco, teimpo tiempo, tiemop tiempo, tienpo tiempo, tmabien también,
trabajao trabajo, trabao trabajo, trabjo trabajo, trajieron trajeron, tranferencia transferencia, trasnferencia transferencia, travajar trabajar,
travajo trabajo, tubieron tuvieron, tí ti, uan una, uqe que, usario usuario, usaurio usuario, usuairo usuario, utilisar utilizar, vicitar visitar,
visitár visitar, vizitar visitar, vió vio, volúmen volumen
'''
LISTA = {sin_acentos(p): p for p in ACENTOS}
LISTA.update({p[:-2] + 'ónes': p[:-2] + 'ones' for p in ACENTOS if p.endswith('ión')})      # «informaciónes»
LISTA.update(x.split(None, 1) for x in CAMBIOS.replace('\n', ' ').split(','))
LISTA = {k: v.strip() for k, v in LISTA.items()}

# Errores en español que en inglés son palabras: solo se corrigen si el párrafo se ve escrito en español.
INGLES = frozenset('''area areas avion cafe cafes cafeteria camion conclusion confusion conversion curriculum decision dimension division
electronica expansion explosion extension heroes inclusion indices inversion medicos melon minima opinion patron pension politico politicos
precision prevision provision proximo record region religion reunion revision salon simpatico sofa supervision suspension television tenias
tension traves union version vertices vision manana provable senor senora senores'''.split())

ABREVIATURAS = frozenset('''a.c d.c a.m p.m aa.vv admón afmo apdo aprox art arts atte av avda bco blvd c.v c/u cap caps cía cia col comp coord cta
dept depto dir doc dr dra dres dto ed edif ee ej esp esq etc excmo ext fdo fig figs fr gral hnos ibíd ibid íd id ilmo ing izq
jr kg km lic lics ltda máx mín min mr mrs ms mtra mtro n.b no nº núm num nums núms ntra ob op p pág pag págs pags párr pbro pdte pl pp ppal prof profa
prol prov pte pza rte s.a s.l sec sig sigs sr sra sras sres srta srtas ss sta sto subdir tel tels tít tomo trad ud uds uu v vd vds vid vol vols vs'''.split())

SEPARADORES = frozenset(' \n\t\u2028,;!?…»”')      # lo que, al teclearse, termina una palabra (el punto espera: puede ser «algo.txt»)
ABRE, CIERRA = '¿¡"\'“‘«([', '.,;:!?…"\'”’»)]'


def _como(p, n):
    """Pone la corrección n con las mayúsculas de p."""
    return n.upper() if p.isupper() and len(p) > 1 else n[0].upper() + n[1:] if p[0].isupper() else n


def de_lista(p):
    """Corrección segura de una palabra suelta, o None."""
    n = LISTA.get(p.lower())
    return _como(p, n) if n else None


def empieza_oracion(antes, previo=''):
    """Si lo que sigue a `antes` (el párrafo hasta la palabra) empieza una oración. `previo` es el párrafo anterior."""
    t = antes.rstrip(' \t\u00a0')
    if not t:      # una lista en minúsculas o una frase que viene del renglón anterior se dejan como están
        previo = previo.strip()
        return not previo or not (previo[-1] in ',;:' or previo.lstrip(ABRE + '-–— ')[:1].islower())
    if t == antes or t[-1] not in '.?!' or t.endswith('..'): return False
    if t[-1] != '.': return True
    ultimo = t.split()[-1][:-1].lstrip(ABRE).lower()
    return bool(ultimo) and not (ultimo in ABREVIATURAS or len(ultimo) == 1 or ultimo[-1].isdigit() or '.' in ultimo)


def corregir(texto, previo='', lista=True, oracion=True, rechazadas=(), no_mayus=()):
    """Corrige la última palabra de `texto`, el párrafo hasta donde se acaba de escribir sin el separador.
    Devuelve (inicio, palabra, corregida) o None."""
    m = re.search(r'[^\s\ufffc]+$', texto)
    if not m: return None
    crudo = m[0]
    p = crudo.lstrip(ABRE)
    ini = m.start() + len(crudo) - len(p)
    p = p.rstrip(CIERRA)
    sobra = texto[ini + len(p):]
    if not p or not p.isalpha() or token_raro(p): return None
    antes = texto[:m.start()]
    empieza = empieza_oracion(antes, previo)
    n = p
    if lista and p.lower() not in rechazadas:
        c = LISTA.get(p.lower())
        capital = p[0].isupper() and p[1:].islower()
        if c and (p.islower() or capital and (empieza or crudo[0] in ABRE) or p.isupper() and len(p) >= 5) and _espanol(texto, p.lower()): n = _como(p, c)
    corta = len(p) == 1 and sobra or sobra[:1] == '.' and p.lower() in ABREVIATURAS      # «a)», «p. 5»
    if oracion and empieza and p.islower() and not corta and (p, antes) not in no_mayus: n = n[0].upper() + n[1:]
    return (ini, p, n) if n != p else None


def _espanol(texto, p):
    """El párrafo no está en otro idioma; las palabras que también son inglesas piden además alguna señal de español."""
    if idioma_de(texto) not in (None, 'es'): return False
    if p not in INGLES: return True
    n = puntos_idioma(texto)
    return n['es'] > n['en']


def minimo(viejo, nuevo):
    """(a, z, texto): el trozo más chico de `viejo` que hay que cambiar para que quede `nuevo`; así se conserva el formato del resto."""
    a, z, tope = 0, 0, min(len(viejo), len(nuevo))
    while a < tope and viejo[a] == nuevo[a]: a += 1
    while z < tope - a and viejo[-1 - z] == nuevo[-1 - z]: z += 1
    return a, len(viejo) - z, nuevo[a:len(nuevo) - z]


def en_trozos(trozos, a, z, nuevo):
    """Cambia [a, z) por `nuevo` en un texto repartido en trozos con formatos distintos. Devuelve los trozos nuevos."""
    x, y, t = minimo(''.join(trozos)[a:z], nuevo)
    a, z = a + x, a + y
    r, o, puesto = [], 0, False
    for i, q in enumerate(trozos):
        fin = o + len(q)
        corte = q[:max(a - o, 0)], q[max(z - o, 0):]
        aqui = not puesto and (a < fin or a == fin and (z == a or i == len(trozos) - 1))
        r.append(corte[0] + (t if aqui else '') + corte[1] if aqui or z > o and a < fin else q)
        puesto, o = puesto or aqui, fin
    return r
