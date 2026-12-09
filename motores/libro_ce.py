"""Libro de trabajo de los Censos Económicos 2024 de una industria (diseño 9.60 a, PR #141).

Por ahora arma las hojas Fuente (diseño §3 «Salida» y §4 paso 6 «Copiar los renglones a la
hoja Fuente»): una hoja por cuadro con los renglones nacionales que entrega el lector
(motores/tabulados_ce.py) para los códigos del catálogo, copiados sin cambios; y la hoja
Valores_Absolutos (§4 paso 7), con su nota en la hoja Notas (ver escribir_valores_absolutos). Las
otras hojas Valores, Porcentajes, Plantilla, Origen y Pendientes vendrán después.

Contrato de cada hoja Fuente (PASO 45.2 y 45.3, 2 dic 2026; diagnóstico del libro manual de
Gráfica, documentos/industria_grafica/IndustriaGrafica_3231_etapa2_final.xlsx, en el PASO 45.1):

- Filas 1 a 6: las filas de encabezado del tabulado, sin cambios, desde la primera no vacía
  después de la fila con el ID «Cuadro …» hasta la última no vacía antes de los datos (filas 5 a
  10 del tabulado 37). Si son menos de 6, las que sobran quedan vacías; si son más, error: no se
  recorta. No se copian la fila de identificación del INEGI ni la del título, ni se agrega la
  nota «Fuente: …» que trae a mano el libro de Gráfica.
- Desde la fila 7: los renglones del lector en el orden del tabulado (Renglon.fila), en las
  mismas columnas y sin cambios. No se agrega, quita, suma ni corrige nada.
- Lo único que cambia es lo que hace openpyxl al guardar (decisión de Alejandro, opción B del
  PASO 45.3, 2 dic 2026; no se modifica openpyxl ni el XML del libro): los números quedan con 16
  cifras significativas ("%.16g"; un decimal que necesita 17 pierde la última, con diferencia
  relativa menor que 5e-16, y uno de valor entero, como 9.0, vuelve como entero) y un texto vacío
  '' queda como celda vacía. En Gráfica: 115 decimales en Fuente_31, 16 en Fuente_80 y 26 en
  Fuente_18, y el estrato '' del renglón Total en Fuente_80 y Fuente_18. Esta regla debe
  aparecer en la hoja Origen cuando exista. Los cálculos en Python de las hojas siguientes
  deberán partir de los valores del lector, que no pierden cifras.
- Columna última + 1 vacía y en la última + 2 «Fila origen»: la fila del renglón en el tabulado,
  escrita como número (el libro manual usaba =AL7+1, que solo vale si los renglones son contiguos).
- Solo Fuente_37 y Fuente_31: «Código» y «Núm. estrato» en las dos columnas siguientes, con las
  fórmulas del libro manual ajustadas a cada fila. «Código» toma la etiqueta más fina entre Clase,
  Subrama y Rama (F, E y D); si el cuadro trae unidades de nivel Sector o Subsector, que solo
  llenan B o B y C, toda la hoja usa la fórmula extendida que sigue con C y B (8 dic 2026; en
  Gráfica y Química queda la del manual). Son las columnas por las que buscan los SUMIFS
  y COUNTIFS de Valores_Absolutos, Porcentajes, Valores_Informalidad, Porcentajes_Informalidad y
  Control_estratos_* del libro de Gráfica (unidades con clases y varios estratos); las otras
  cuatro hojas se leen con referencias directas a celdas y no las usan.

La hoja no hace ningún cálculo: las dos fórmulas solo leen la etiqueta y el número del estrato del
mismo renglón. Todas las comprobaciones se hacen antes de crear la hoja; si una falla, el libro
queda sin esa hoja y se avisa con tabulados_ce.ErrorTabulados.
"""
import re
from collections import OrderedDict

from openpyxl.cell.cell import TYPE_STRING
from openpyxl.utils import get_column_letter

import tabulados_ce as tce

# Hoja de cada cuadro. El número es el del archivo en la carpeta verificada de la tutora (el mismo
# que anota tabulados_ce.CUADROS) y el nombre, el del libro manual de Gráfica.
HOJA_FUENTE = OrderedDict([
    ("GENNCE24_02", "Fuente_37"),
    ("FORINCE24_01", "Fuente_31"),
    ("DISCNCE24_01", "Fuente_22"),
    ("TICSNCE24_01", "Fuente_80"),
    ("ECOMNCE24_02", "Fuente_25"),
    ("CREDNCE24_01", "Fuente_18"),
])

# Cuadros cuya hoja Fuente lleva «Código» y «Núm. estrato» (ver el docstring del módulo).
CON_AUXILIARES = {"GENNCE24_02", "FORINCE24_01"}

FILAS_ENCABEZADO = 6            # filas 1 a 6 de la hoja, como en el libro manual
PRIMERA_FILA_DATOS = FILAS_ENCABEZADO + 1
FILA_ORIGEN = "Fila origen"
CODIGO = "Código"
NUM_ESTRATO = "Núm. estrato"
# Niveles que lee la fórmula de «Código», del más fino al más grueso (ver _niveles_codigo).
NIVELES_CODIGO_MANUAL = ("Clase", "Subrama", "Rama")
NIVELES_CODIGO_EXTENDIDA = NIVELES_CODIGO_MANUAL + ("Subsector", "Sector")


def _trim_excel(v):
    """Lo que devuelve TRIM de Excel: sin espacios en los extremos y uno solo entre palabras."""
    return "" if v is None else re.sub(" +", " ", str(v)).strip(" ")


def _bloque_encabezado(cuadro):
    """Filas de encabezado del tabulado (tuplas tal como las guardó el lector): desde la primera
    no vacía después de la fila con el ID del cuadro hasta la última no vacía antes de los datos."""
    filas = cuadro.encabezados
    fila_id = next((i for i, f in enumerate(filas)
                    if any(tce.es_texto(v) and any(m.group(1) == cuadro.id for m in tce.PATRON_CUADRO.finditer(v))
                           for v in f)), None)
    if fila_id is None:
        raise tce.ErrorTabulados([f"{cuadro.ruta.name}: no se encontró en los encabezados la fila con "
                                  f"«Cuadro {cuadro.id}»; no se sabe dónde empiezan los encabezados."])
    con_texto = [i for i in range(fila_id + 1, len(filas)) if not all(tce.vacio(v) for v in filas[i])]
    if not con_texto:
        raise tce.ErrorTabulados([f"{cuadro.ruta.name}: no hay filas de encabezado entre «Cuadro "
                                  f"{cuadro.id}» y los datos."])
    bloque = filas[con_texto[0]:con_texto[-1] + 1]
    if len(bloque) > FILAS_ENCABEZADO:
        raise tce.ErrorTabulados([
            f"{cuadro.ruta.name}: los encabezados ocupan {len(bloque)} filas (de la {con_texto[0] + 1} "
            f"a la {con_texto[-1] + 1}) y la hoja {HOJA_FUENTE[cuadro.id]} tiene lugar para "
            f"{FILAS_ENCABEZADO}. No se recortan: hay que revisar el tabulado."])
    return bloque


def _niveles_codigo(cuadro, renglones):
    """Niveles que lee la fórmula de «Código», del más fino al más grueso. La del libro manual
    lee Clase, Subrama y Rama. Si algún renglón del cuadro no trae ninguna de esas tres (unidad de
    nivel Sector o Subsector: Construcción 23, Mensajería 492, Autotransporte 484), TODA la hoja
    usa la fórmula extendida, que sigue con Subsector y Sector (rasgo detectado en los datos;
    decisión de Alejandro del 8 dic 2026: una sola fórmula por hoja). Con Rama o más fino da lo
    mismo que la del manual, que se conserva tal cual en Gráfica y Química."""
    manual = [n for n in NIVELES_CODIGO_MANUAL if n in cuadro.columnas_codigo]
    if any(not any(_trim_excel(_valor(r, cuadro.columnas_codigo[n])) for n in manual) for r in renglones):
        return NIVELES_CODIGO_EXTENDIDA
    return NIVELES_CODIGO_MANUAL


def _formulas_auxiliares(cuadro, niveles):
    """Plantillas de las fórmulas de «Código» y «Núm. estrato» (Fuente_37!AM7 y AN7 del libro
    manual), con las columnas de código y de estrato que encontró el lector por su encabezado
    (B a F y G en los tabulados 37 y 31). «Código» toma la etiqueta del primer nivel con texto,
    del más fino al más grueso; con NIVELES_CODIGO_MANUAL es letra por letra la del manual."""
    faltan = [n for n in niveles if n not in cuadro.columnas_codigo]
    if "estrato" not in cuadro.columnas:
        faltan.append("estrato")
    if faltan:
        raise tce.ErrorTabulados([f"{cuadro.ruta.name}: no tiene columna de {', '.join(faltan)}; "
                                  "no se pueden escribir las fórmulas de «Código» y «Núm. estrato»."])
    letras = [get_column_letter(cuadro.columnas_codigo[n] + 1) for n in niveles]
    expresion = f"TRIM({letras[-1]}{{r}})"
    for letra in reversed(letras[:-1]):
        expresion = f'IF(TRIM({letra}{{r}})<>"",TRIM({letra}{{r}}),{expresion})'
    g = get_column_letter(cuadro.columnas["estrato"] + 1)
    num_estrato = f"=IF(ISNUMBER(VALUE(LEFT({g}{{r}},2))),VALUE(LEFT({g}{{r}},2)),0)"
    return "=" + expresion, num_estrato


def _codigo_vacio(cuadro, renglones, niveles):
    """Renglones en los que la fórmula de «Código» daría vacío: sin texto en ninguno de los
    niveles que lee."""
    columnas = [cuadro.columnas_codigo[n] for n in niveles if n in cuadro.columnas_codigo]
    return [r for r in renglones if not any(_trim_excel(_valor(r, c)) for c in columnas)]


def _escribir(ws, fila, columna, valor):
    """Escribe un valor sin cambios. Un texto que empieza con «=» queda como texto: openpyxl lo
    tomaría por fórmula y Excel la calcularía."""
    celda = ws.cell(row=fila, column=columna, value=valor)
    if isinstance(valor, str) and valor.startswith("="):
        celda.data_type = TYPE_STRING


def escribir_fuente(libro, cuadro):
    """Agrega al libro (openpyxl.Workbook) la hoja Fuente del cuadro que entregó el lector y la
    devuelve. Comprueba todo antes de crear la hoja; si algo falla, levanta
    tabulados_ce.ErrorTabulados y el libro queda como estaba."""
    if cuadro.id not in HOJA_FUENTE:
        raise tce.ErrorTabulados([f"El cuadro {cuadro.id} no tiene hoja Fuente en el libro de Censos."])
    nombre = HOJA_FUENTE[cuadro.id]
    if nombre in libro.sheetnames:
        raise tce.ErrorTabulados([f"El libro ya tiene la hoja {nombre}; no se escribe dos veces."])

    encabezado = _bloque_encabezado(cuadro)
    renglones = sorted((r for u in cuadro.unidades.values() for r in u.renglones()), key=lambda r: r.fila)
    formulas = None
    if cuadro.id in CON_AUXILIARES:
        niveles = _niveles_codigo(cuadro, renglones)
        formulas = _formulas_auxiliares(cuadro, niveles)
        vacios = _codigo_vacio(cuadro, renglones, niveles)
        if vacios:
            raise tce.ErrorTabulados([
                f"{cuadro.ruta.name}: en {len(vacios)} renglón(es) (filas {', '.join(str(r.fila) for r in vacios)}) "
                f"no hay etiqueta de {', '.join(niveles)}, y la fórmula de «Código» de la hoja "
                f"{nombre} daría vacío. No se escribe la hoja: las hojas que buscan por «Código» "
                "no encontrarían esos renglones."])

    # Última columna con contenido de los encabezados o de los datos; la siguiente queda vacía.
    ultima = max([c + 1 for f in encabezado for c, v in enumerate(f) if v is not None]
                 + [len(r.valores) for r in renglones])
    col_origen = ultima + 2

    ws = libro.create_sheet(nombre)
    for i, fila in enumerate(encabezado, 1):
        for c, v in enumerate(fila, 1):
            if v is not None:
                _escribir(ws, i, c, v)
    ws.cell(row=FILAS_ENCABEZADO, column=col_origen, value=FILA_ORIGEN)
    if formulas:
        ws.cell(row=FILAS_ENCABEZADO, column=col_origen + 1, value=CODIGO)
        ws.cell(row=FILAS_ENCABEZADO, column=col_origen + 2, value=NUM_ESTRATO)
    for i, renglon in enumerate(renglones, PRIMERA_FILA_DATOS):
        for c, v in enumerate(renglon.valores, 1):
            if v is not None:
                _escribir(ws, i, c, v)
        ws.cell(row=i, column=col_origen, value=renglon.fila)
        if formulas:
            ws.cell(row=i, column=col_origen + 1, value=formulas[0].format(r=i))
            ws.cell(row=i, column=col_origen + 2, value=formulas[1].format(r=i))
    return ws


# =========================================================================== Valores_Absolutos
# Decisiones de Alejandro del 8 dic 2026 (diagnóstico del libro manual de Gráfica, hoja
# Valores_Absolutos, filas 1 a 35, y acuerdo del #141): misma hoja que el libro manual, con la
# regla del estrato ausente escrita en la fórmula de «Disponible» (columna L).
HOJA_VALORES_ABSOLUTOS = "Valores_Absolutos"
HOJA_NOTAS = "Notas"
CUADRO_VALORES_ABSOLUTOS = "GENNCE24_02"       # tabulado 37: la única fuente de esta hoja

# Columnas C a H de la hoja: encabezado del libro manual, ruta del encabezado en el tabulado 37 tal
# como la arma el lector (tabulados_ce.analizar_encabezados; así se localiza la columna, no por su
# letra) y unidad de medida que debe traer. En Gráfica son las columnas I, X, Q, K y L del tabulado.
VARIABLES_ABSOLUTAS = OrderedDict([
    ("C", ("Unidades económicas", "total de unidades economicas", "numero")),
    ("D", ("Personal ocupado", "caracteristicas principales > personal ocupado > total",
           "numero de personas")),
    ("E", ("Producción bruta total (mdp)", "caracteristicas principales > produccion bruta total",
           "millones de pesos")),
    ("F", ("Remuneraciones (mdp)", "caracteristicas principales > remuneraciones", "millones de pesos")),
    ("G", ("Mujeres", "caracteristicas principales > personal ocupado > total > mujeres",
           "numero de personas")),
    ("H", ("Hombres", "caracteristicas principales > personal ocupado > total > hombres",
           "numero de personas")),
])
# Variables con las que se comprueba que los estratos presentes suman el Total (decisión 1 del
# 8 dic): unidades económicas, personal ocupado y producción bruta total, las tres que publica el
# tabulado 37 para cada estrato y que dicen si un estrato sin renglón tiene unidades.
VARIABLES_CUADRE = ("C", "D", "E")
# Remuneraciones, mujeres y hombres: si no cuadran solo se avisa (decisión del 8 dic, ajuste a la
# 2); no cambian «Disponible» ni ninguna cifra.
VARIABLES_SOLO_AVISO = ("F", "G", "H")
DECIMALES_CUADRE = 3          # se compara round(x, 3): el INEGI publica los millones con 3 decimales
ESTRATO_TOTAL = 0              # «Núm. estrato» del renglón Total (sin texto de estrato)
ESTRATO_AGRUPADOS = 13         # «13) Estratos Agrupados» del tabulado 37
# Los 6 estratos de la plantilla y el Total, con los números de estrato del INEGI que suma cada uno
# (diseño del #141, paso 7: 11 a 50 = 4 a 7; 51 a 250 = 8 y 9; 251 y más = 10 a 12). Los textos,
# con sus 3 espacios, son los del libro manual.
ESTRATOS_VALORES = [
    ("   Total de la actividad", 0, 0),
    ("   Hasta 2", 1, 1),
    ("   3 a 5", 2, 2),
    ("   De 6 a 10", 3, 3),
    ("   De 11 a 50", 4, 7),
    ("   De 51 a 250", 8, 9),
    ("   De 251 y más", 10, 12),
]
FILAS_POR_BLOQUE = len(ESTRATOS_VALORES) + 1   # los 7 renglones y el de comprobación
SI, NO, NO_DISPONIBLE = "Sí", "No", "No disponible"
COMPROBACION = "Comprobación (suma de estratos − total)"
SIN_COMPROBACION_AGRUPADOS = "Sin comprobación: estratos agrupados por confidencialidad"
SIN_COMPROBACION_NO_DISPONIBLES = "Sin comprobación: estratos no disponibles (ver Notas)"
# Artículo y plural de cada nivel para «Suma de los 3 subsectores», «suma de las 2 ramas −
# subsector (total)» (decisión de Alejandro del 8 dic 2026). Varios niveles: «las N unidades».
PLURAL_NIVEL = {"Sector": ("los", "sectores"), "Subsector": ("los", "subsectores"),
                "Rama": ("las", "ramas"), "Subrama": ("las", "subramas"), "Clase": ("las", "clases")}
PLURAL_VARIOS_NIVELES = ("las", "unidades")
ANCHOS_VALORES = {"A": 12.28515625, "B": 55.28515625, "C": 20.85546875, "D": 17.28515625,
                  "E": 27.0, "F": 22.0}             # los del libro manual

# Nota para quien herede el libro (hoja Notas; el diseño del #141, §3, pone ahí las notas que
# escribe el programa). Dice en palabras simples lo que hace la fórmula de «Disponible».
NOTA_VALORES_ABSOLUTOS = [
    "Valores_Absolutos: cada cifra es una suma con fórmula visible (SUMAR.SI.CONJUNTO) de los "
    "renglones de Fuente_37 del mismo código y de los estratos del INEGI que van de «Desde» a "
    "«Hasta». Los 12 estratos del INEGI se agrupan en los 6 de la plantilla (11 a 50 = estratos 4 "
    "a 7; 51 a 250 = 8 y 9; 251 y más = 10 a 12). No hay cifras escritas a mano.",
    "Columna «Disponible»: si dice «No», las seis cifras del renglón quedan «No disponible». Se "
    "decide así, en este orden:",
    "   1. Si algún renglón de Fuente_37 que entra en la suma trae texto (por ejemplo «C», "
    "confidencial) o una celda vacía en unidades, personal, mujeres, hombres, remuneraciones o "
    "producción, dice «No»: una suma con una cifra que falta no se presenta como completa.",
    "   2. Si están todos los estratos del INEGI que forman el renglón, dice «Sí».",
    "   3. Si falta alguno y el código tiene el renglón «13) Estratos Agrupados», dice «No»: lo que "
    "falta está dentro del grupo confidencial y no se reparte.",
    "   4. Si falta alguno y no hay renglón de agrupados, dice «Sí» solo si los estratos que sí "
    "vienen suman exactamente el Total en unidades económicas, personal ocupado y producción bruta "
    "total (comparado con 3 decimales): entonces el estrato que falta no tiene unidades y vale 0. "
    "Si no suman, dice «No».",
    "   Nunca se resta el Total menos los estratos que se ven ni se suma un grupo incompleto. En el "
    "bloque «Suma de …», un estrato dice «No» si cualquiera de las unidades sumadas dice «No» "
    "en ese estrato.",
    "   Remuneraciones, mujeres y hombres no deciden «Disponible». Si en un código sin renglón de "
    "agrupados sus estratos no suman el Total (con 3 decimales), se avisa abajo; eso no cambia "
    "ninguna cifra.",
    "   Si la industria tiene rector y desglose, el renglón «Comprobación: suma de … − … (total)» "
    "resta el Total del rector a la suma de los Totales del desglose. Si con 3 decimales no da "
    "cero, se avisa abajo; no se detiene el libro ni cambia ninguna cifra.",
]


def _es_cifra(v):
    """Lo que SUMIFS de Excel suma: un número (no un booleano ni un texto)."""
    return isinstance(v, (int, float)) and not isinstance(v, bool) and not (
        isinstance(v, float) and (v != v or v in (float("inf"), float("-inf"))))


def _sin_cifra(v):
    """Lo que cuentan los COUNTIFS con "*" (texto, también '' o « ») o "" (celda vacía). NaN e
    infinito quedan vacíos al guardar (esperado(v) de las pruebas)."""
    return v is None or isinstance(v, str) or (isinstance(v, float) and not _es_cifra(v))


def _num_estrato_de_la_formula(valor):
    """Lo que da la fórmula de «Núm. estrato» (=IF(ISNUMBER(VALUE(LEFT(G,2))),VALUE(LEFT(G,2)),0))
    con el texto de estrato del renglón."""
    t = ("" if valor is None else str(valor))[:2].strip()
    return int(t) if re.fullmatch(r"[0-9]+", t) else 0


def _codigo_de_la_formula(cuadro, renglon):
    """Lo que da la fórmula de «Código»: la etiqueta del primer nivel con texto, de Clase a Sector,
    con TRIM. Vale para las dos fórmulas: la del manual solo se usa en hojas donde todo renglón
    trae Rama o algo más fino, y ahí las dos dan lo mismo (_niveles_codigo)."""
    for nivel in NIVELES_CODIGO_EXTENDIDA:
        if nivel in cuadro.columnas_codigo:
            t = _trim_excel(_valor(renglon, cuadro.columnas_codigo[nivel]))
            if t:
                return t
    return ""


def _num_estrato_del_lector(unidad, renglon):
    """Número de estrato según la clasificación del lector: 0 el Total, 1 a 12 los estratos del
    esquema de 12 y 13 los agrupados."""
    if renglon is unidad.total:
        return ESTRATO_TOTAL
    if any(renglon is r for r in unidad.agrupados):
        return ESTRATO_AGRUPADOS
    est = next(e for e, r in unidad.estratos.items() if r is renglon)
    return tce.ESTRATOS_12.index(est) + 1


def _columnas_variables(cuadro):
    """{letra de Valores_Absolutos: índice (base 0) de la columna del tabulado}, por la ruta del
    encabezado; error si una ruta no aparece exactamente una vez o trae otra unidad de medida."""
    problemas, columnas = [], OrderedDict()
    for letra, (nombre, ruta, medida) in VARIABLES_ABSOLUTAS.items():
        halladas = [(c, m) for c, r, m in cuadro.variables if r == ruta]
        if len(halladas) != 1:
            problemas.append(f"{cuadro.ruta.name}: la columna de «{nombre}» (encabezado «{ruta}») "
                             f"aparece {len(halladas)} veces; tiene que aparecer una.")
        elif halladas[0][1] != medida:
            problemas.append(f"{cuadro.ruta.name}: «{nombre}» viene en «{halladas[0][1]}» y la hoja "
                             f"{HOJA_VALORES_ABSOLUTOS} la presenta en «{medida}».")
        else:
            columnas[letra] = halladas[0][0]
    if problemas:
        raise tce.ErrorTabulados(problemas)
    return columnas


def _columna_por_rotulo(ws, rotulo):
    halladas = [c.column for c in ws[FILAS_ENCABEZADO] if c.value == rotulo]
    if len(halladas) != 1:
        raise tce.ErrorTabulados([f"La hoja {ws.title} tiene {len(halladas)} columnas «{rotulo}» en "
                                  f"la fila {FILAS_ENCABEZADO}; tiene que tener una."])
    return get_column_letter(halladas[0])


def _valor(renglon, c):
    return renglon.valores[c] if c < len(renglon.valores) else None


def _bloques(cuadro, codigos, renglones):
    """Las unidades del catálogo en el orden de la hoja (rector primero, después las demás en el
    orden del catálogo), cada una con su etiqueta («Clase 325110», lo que da «Código») y sus
    renglones de Fuente_37 [(fila de la hoja, Renglon, núm. de estrato)]. Comprueba que la
    etiqueta de cada unidad agrupe exactamente sus renglones, como harán los SUMIFS."""
    fila_de = {id(r): i for i, r in enumerate(renglones, PRIMERA_FILA_DATOS)}
    por_etiqueta = OrderedDict()
    for r in renglones:
        por_etiqueta.setdefault(_codigo_de_la_formula(cuadro, r), []).append(r)
    problemas, bloques = [], []
    for entrada in codigos:
        cod = str(entrada["codigo"]).strip()
        cod = cod[:-2] if cod.endswith(".0") else cod
        unidad = cuadro.unidades.get(cod)
        if unidad is None or unidad.total is None:
            problemas.append(f"{cuadro.ruta.name}: la unidad {cod} del catálogo no tiene renglón Total "
                             f"en el cuadro {cuadro.id}; la hoja {HOJA_VALORES_ABSOLUTOS} no inventa "
                             "su total ni lo toma como cero.")
            continue
        etiqueta = _codigo_de_la_formula(cuadro, unidad.total)
        propios = unidad.renglones()
        if sorted(id(r) for r in por_etiqueta.get(etiqueta, [])) != sorted(id(r) for r in propios):
            problemas.append(f"{cuadro.ruta.name}: la etiqueta «{etiqueta}» de la unidad {cod} no agrupa "
                             "exactamente sus renglones en Fuente_37; los SUMIFS mezclarían unidades.")
            continue
        filas = []
        for r in sorted(propios, key=lambda x: x.fila):
            num = _num_estrato_de_la_formula(_valor(r, cuadro.columnas["estrato"]))
            if num != _num_estrato_del_lector(unidad, r):
                problemas.append(f"{cuadro.ruta.name}, fila {r.fila}: la fórmula de «Núm. estrato» daría "
                                 f"{num} para «{r.estrato}» y el lector lo clasificó como "
                                 f"{_num_estrato_del_lector(unidad, r)}.")
            filas.append((fila_de[id(r)], r, num))
        bloques.append({"codigo": cod, "rol": entrada.get("rol"), "nivel": unidad.nivel,
                        "etiqueta": etiqueta, "filas": filas})
    if problemas:
        raise tce.ErrorTabulados(problemas)
    rector = [b for b in bloques if b["rol"] == "rector"]
    return rector + [b for b in bloques if b["rol"] != "rector"]


def _disponible(filas, desde, hasta, columnas):
    """La regla de la columna L, en Python, con la misma lógica de COUNTIFS y SUMIFS que la fórmula
    (ver escribir_valores_absolutos). Devuelve «Sí» o «No»."""
    dentro = [(r, n) for _, r, n in filas if desde <= n <= hasta]
    if any(_sin_cifra(_valor(r, c)) for r, _ in dentro for c in sorted(columnas.values())):
        return NO
    if len(dentro) == hasta - desde + 1:
        return SI
    if any(n == ESTRATO_AGRUPADOS for _, _, n in filas):
        return NO
    return SI if not _sin_cuadre(filas, columnas) else NO


def _suma(filas, c, desde, hasta):
    """SUMIFS: suma solo los números de la columna c en los renglones con estrato de desde a hasta."""
    return sum(_valor(r, c) for _, r, n in filas if desde <= n <= hasta and _es_cifra(_valor(r, c)))


def _sin_cuadre(filas, columnas, variables=VARIABLES_CUADRE):
    """[(letra, suma de los estratos 1 a 12, Total)] de las variables que no cuadran con
    DECIMALES_CUADRE decimales."""
    n12 = len(tce.ESTRATOS_12)
    fallan = []
    for letra in variables:
        c = columnas[letra]
        estratos, total = _suma(filas, c, 1, n12), _suma(filas, c, ESTRATO_TOTAL, ESTRATO_TOTAL)
        if round(estratos, DECIMALES_CUADRE) != round(total, DECIMALES_CUADRE):
            fallan.append((letra, estratos, total))
    return fallan


def _formulas_unidad(rango, am, an, letras_fuente, letras_cuadre):
    """Plantillas (con {r}) de las fórmulas de C a H y de L de un renglón de unidad. C a H: las del
    libro manual. L: la regla aprobada el 8 dic 2026."""
    crit = f'{am},$A{{r}},{an},">="&$J{{r}},{an},"<="&$K{{r}}'
    valores = OrderedDict(
        (letra, f'=IF($L{{r}}="{NO}","{NO_DISPONIBLE}",SUMIFS({rango(col)},{crit}))')
        for letra, col in letras_fuente.items())
    texto = "+".join(f'COUNTIFS({crit},{rango(col)},"*")+COUNTIFS({crit},{rango(col)},"")'
                     for col in sorted(set(letras_fuente.values()), key=lambda x: (len(x), x)))
    n12 = len(tce.ESTRATOS_12)
    cuadre = ",".join(
        f'ROUND(SUMIFS({rango(letras_fuente[v])},{am},$A{{r}},{an},">=1",{an},"<={n12}"),{DECIMALES_CUADRE})'
        f'=ROUND(SUMIFS({rango(letras_fuente[v])},{am},$A{{r}},{an},{ESTRATO_TOTAL}),{DECIMALES_CUADRE})'
        for v in letras_cuadre)
    disponible = (f'=IF({texto}>0,"{NO}",IF(COUNTIFS({crit})=$K{{r}}-$J{{r}}+1,"{SI}",'
                  f'IF(COUNTIFS({am},$A{{r}},{an},{ESTRATO_AGRUPADOS})>0,"{NO}",'
                  f'IF(AND({cuadre}),"{SI}","{NO}"))))')
    return valores, disponible


def _avisos_unidad(bloque, columnas, hoja_fuente):
    """Avisos de una unidad: cada celda con texto o vacía (unidad, estrato y columna) y cada
    variable que no cuadra cuando faltan estratos y no hay agrupados."""
    avisos, etiqueta = [], bloque["etiqueta"]
    nombres = {c: VARIABLES_ABSOLUTAS[letra][0] for letra, c in columnas.items()}
    for fila, r, n in bloque["filas"]:
        estrato = "Total" if n == ESTRATO_TOTAL else f"estrato «{r.estrato}»"
        for c in sorted(columnas.values()):
            v = _valor(r, c)
            if _sin_cifra(v):
                que = "celda vacía" if v is None or (isinstance(v, str) and not v.strip()) else f"texto «{v}»"
                avisos.append(f"{etiqueta}, {estrato} ({hoja_fuente}!{get_column_letter(c + 1)}{fila}, "
                              f"{nombres[c]}): {que}. Los renglones de {HOJA_VALORES_ABSOLUTOS} que "
                              "incluyen este estrato quedan «No disponible».")
    presentes = {n for _, _, n in bloque["filas"]}
    ausentes = [n for n in range(1, len(tce.ESTRATOS_12) + 1) if n not in presentes]
    if ausentes and ESTRATO_AGRUPADOS not in presentes:
        texto_ausentes = ", ".join(f"{n:02d}) {tce.ESTRATOS_12[n - 1]}" for n in ausentes)
        for letra, estratos, total in _sin_cuadre(bloque["filas"], columnas):
            avisos.append(f"{etiqueta}: faltan los estratos {texto_ausentes} y no hay renglón de "
                          f"agrupados, pero los estratos presentes no suman el Total en "
                          f"{VARIABLES_ABSOLUTAS[letra][0]} ({round(estratos, DECIMALES_CUADRE)} contra "
                          f"{round(total, DECIMALES_CUADRE)}, con {DECIMALES_CUADRE} decimales). Los "
                          f"renglones de {HOJA_VALORES_ABSOLUTOS} con esos estratos quedan «No disponible».")
    if ESTRATO_AGRUPADOS not in presentes:
        # Sin agrupados, los estratos 1 a 12 deben sumar el Total también en estas tres; con
        # agrupados no se compara (los estratos solos nunca suman el Total). Si la variable ya trae
        # una celda con texto o vacía en la unidad, ya hay aviso de esa celda.
        completas = [letra for letra in VARIABLES_SOLO_AVISO
                     if not any(_sin_cifra(_valor(r, columnas[letra])) for _, r, _ in bloque["filas"])]
        for letra, estratos, total in _sin_cuadre(bloque["filas"], columnas, completas):
            avisos.append(f"{etiqueta}: los estratos presentes no suman el Total en "
                          f"{VARIABLES_ABSOLUTAS[letra][0]} ({round(estratos, DECIMALES_CUADRE)} contra "
                          f"{round(total, DECIMALES_CUADRE)}, con {DECIMALES_CUADRE} decimales). Solo se "
                          "avisa: no cambia «Disponible» ni ninguna cifra.")
    return avisos


def escribir_valores_absolutos(libro, cuadro, codigos):
    """Agrega al libro la hoja Valores_Absolutos (decisiones del 8 dic 2026) a partir de la hoja
    Fuente_37 que ya escribió escribir_fuente con el mismo cuadro, y su nota en la hoja Notas.
    `codigos` es la lista del catálogo de la industria (catalogo_industrias, entrada["codigos"]:
    diccionarios con «codigo» y, si lo tiene, «rol»).

    Devuelve {"hoja": la hoja, "filas": {fila: {"A", "B", "J", "K", "L", "C" … "H"}}, "avisos":
    [textos]}. Las cifras de "filas" las calcula Python con la misma regla que las fórmulas, a
    partir de los valores del lector (para la Plantilla, que llevará valores, y para las pruebas).

    Qué escribe (igual que el libro manual de Gráfica, salvo la columna L):
    - Fila 1: Código, Estrato, las seis variables, columna I vacía, Desde, Hasta, Disponible.
    - Un bloque por unidad, primero el rector o, si la industria no tiene rector y suma varias
      unidades, «Suma de las N clases»; después las unidades en el orden del catálogo. Cada bloque:
      el Total y los 6 estratos (A y B, texto fijo; J y K, los estratos del INEGI que suma) y un
      renglón de comprobación: «suma de estratos − total» con fórmulas si los 6 estratos y el Total
      están disponibles; si no, «Sin comprobación: estratos agrupados por confidencialidad» (con
      renglón agrupado) o «Sin comprobación: estratos no disponibles (ver Notas)».
    - C a H: SUMIFS de Fuente_37 por código y estratos, con un rango que termina en la última fila
      real de Fuente_37; en el bloque «Suma», la suma de los mismos renglones de cada unidad.
    - Con rector: un renglón vacío y «Comprobación: suma de las N clases − rama (total)», con el
      artículo y el plural del nivel del desglose («suma de los 3 subsectores − sector (total)»;
      igual en «Suma de los N …»). Si los Totales del desglose no suman el del rector con 3
      decimales, aviso en Notas; no se detiene el libro (el catálogo no dice si el desglose es
      exhaustivo).

    La regla de la columna L («Disponible»), en palabras simples. Se revisa en este orden:
    1. Si algún renglón de Fuente_37 que entra en la suma trae texto (por ejemplo «C») o una celda
       vacía en cualquiera de las seis variables, dice «No».
    2. Si están todos los estratos del INEGI que forman el renglón, dice «Sí».
    3. Si falta alguno y el código trae el renglón «13) Estratos Agrupados», dice «No»: lo que falta
       está dentro del grupo confidencial (regla del libro manual).
    4. Si falta alguno y no hay agrupados, dice «Sí» solo si los estratos 1 a 12 que sí vienen suman
       el Total en unidades económicas, personal ocupado y producción bruta total, comparados con
       3 decimales (round(x, 3) en Python, ROUND(x,3) en Excel; el INEGI publica los millones con 3
       decimales y en binario la suma puede diferir en la última cifra, como la producción de
       325130). Entonces el estrato que falta no tiene unidades y vale 0. Si no, dice «No».
    Si L dice «No», las seis cifras dicen «No disponible». Nunca se resta el Total menos los
    estratos visibles ni se suma un grupo incompleto. En «Suma de las N clases», L dice «No» si
    cualquier unidad dice «No» en ese estrato.
    Python aplica la misma regla y deja un aviso por cada celda con texto o vacía (unidad, estrato
    y columna) y por cada variable que no cuadra; los avisos van también a la hoja Notas. En una
    unidad sin agrupados también avisa si los estratos no suman el Total en remuneraciones, mujeres
    u hombres (con 3 decimales); ese aviso no cambia L ni ninguna cifra.

    Las comprobaciones se hacen antes de crear la hoja; si una falla, levanta
    tabulados_ce.ErrorTabulados y el libro queda como estaba."""
    if cuadro.id != CUADRO_VALORES_ABSOLUTOS:
        raise tce.ErrorTabulados([f"La hoja {HOJA_VALORES_ABSOLUTOS} sale del cuadro "
                                  f"{CUADRO_VALORES_ABSOLUTOS}, no del {cuadro.id}."])
    hoja_fuente = HOJA_FUENTE[cuadro.id]
    if hoja_fuente not in libro.sheetnames:
        raise tce.ErrorTabulados([f"Falta la hoja {hoja_fuente}: escribir_fuente va antes que "
                                  f"{HOJA_VALORES_ABSOLUTOS}."])
    if HOJA_VALORES_ABSOLUTOS in libro.sheetnames:
        raise tce.ErrorTabulados([f"El libro ya tiene la hoja {HOJA_VALORES_ABSOLUTOS}; no se escribe dos veces."])
    if cuadro.esquema != 12:
        raise tce.ErrorTabulados([f"{cuadro.ruta.name}: la hoja {HOJA_VALORES_ABSOLUTOS} necesita los 12 "
                                  f"estratos del tabulado 37 y el cuadro trae el esquema {cuadro.esquema}."])
    columnas = _columnas_variables(cuadro)
    ws_f = libro[hoja_fuente]
    renglones = sorted((r for u in cuadro.unidades.values() for r in u.renglones()), key=lambda r: r.fila)
    ultima = FILAS_ENCABEZADO + len(renglones)
    if ws_f.max_row != ultima:
        raise tce.ErrorTabulados([f"La hoja {hoja_fuente} termina en la fila {ws_f.max_row} y el cuadro "
                                  f"tiene {len(renglones)} renglones (última fila {ultima}): no es el mismo cuadro."])
    am = _columna_por_rotulo(ws_f, CODIGO)
    an = _columna_por_rotulo(ws_f, NUM_ESTRATO)
    bloques = _bloques(cuadro, codigos, renglones)

    def rango(col):
        return f"{hoja_fuente}!${col}${PRIMERA_FILA_DATOS}:${col}${ultima}"

    letras_fuente = OrderedDict((letra, get_column_letter(c + 1)) for letra, c in columnas.items())
    plantilla_valores, plantilla_l = _formulas_unidad(rango, rango(am), rango(an), letras_fuente,
                                                      VARIABLES_CUADRE)
    rector = bloques[0] if bloques[0]["rol"] == "rector" else None
    suma = rector is None and len(bloques) > 1

    def plural(bs):
        """«los 3 subsectores», «las 2 ramas», «las 15 clases»; «las N unidades» si son de varios niveles."""
        niveles = {b["nivel"] for b in bs}
        articulo, nombre = PLURAL_NIVEL[niveles.pop()] if len(niveles) == 1 else PLURAL_VARIOS_NIVELES
        return f"{articulo} {len(bs)} {nombre}"

    # Primero se calcula todo en Python (fila de la hoja -> A, B, J, K, L y C a H); después se escribe.
    bloque_suma = {"rol": "suma", "etiqueta": f"Suma de {plural(bloques)}"}
    orden = ([bloque_suma] if suma else []) + bloques
    inicio, fila = {}, 2
    for b in orden:
        inicio[id(b)] = fila
        fila += FILAS_POR_BLOQUE
    filas, avisos = OrderedDict(), []
    for b in bloques:
        avisos += _avisos_unidad(b, columnas, hoja_fuente)
        for k, (texto, desde, hasta) in enumerate(ESTRATOS_VALORES):
            disp = _disponible(b["filas"], desde, hasta, columnas)
            fila_b = inicio[id(b)] + k
            filas[fila_b] = OrderedDict([("A", b["etiqueta"]), ("B", texto), ("J", desde), ("K", hasta),
                                         ("L", disp)])
            for letra, c in columnas.items():
                filas[fila_b][letra] = NO_DISPONIBLE if disp == NO else _suma(b["filas"], c, desde, hasta)
    if suma:
        for k, (texto, desde, hasta) in enumerate(ESTRATOS_VALORES):
            partes = [filas[inicio[id(b)] + k] for b in bloques]
            disp = NO if any(p["L"] == NO for p in partes) else SI
            fila_s = inicio[id(bloque_suma)] + k
            filas[fila_s] = OrderedDict([("A", bloque_suma["etiqueta"]), ("B", texto), ("J", desde),
                                         ("K", hasta), ("L", disp)])
            for letra in columnas:
                filas[fila_s][letra] = NO_DISPONIBLE if disp == NO else sum(p[letra] for p in partes)
    filas = OrderedDict(sorted(filas.items()))
    # Identidad rector = desglose en los Totales (decisión de Alejandro del 8 dic 2026): solo se
    # avisa si no da cero con DECIMALES_CUADRE decimales; el catálogo no dice si el desglose cubre
    # todo el rector, así que no se detiene el libro ni cambia ninguna cifra.
    desglose = [b for b in bloques if b["rol"] == "desglose"]
    texto_rector = (f"suma de {plural(desglose)} − {rector['nivel'].lower()} (total)"
                    if rector and desglose else None)
    totales = [inicio[id(b)] for b in desglose]
    rector_disponible = bool(texto_rector) and all(
        filas[t]["L"] == SI for t in totales + [inicio[id(rector)]])
    if rector_disponible:
        for letra in columnas:
            partes = sum(filas[t][letra] for t in totales)
            total = filas[inicio[id(rector)]][letra]
            if round(partes, DECIMALES_CUADRE) != round(total, DECIMALES_CUADRE):
                avisos.append(f"Comprobación del desglose: {plural(desglose)} no suman el Total de "
                              f"{rector['etiqueta']} en {VARIABLES_ABSOLUTAS[letra][0]} "
                              f"({round(partes, DECIMALES_CUADRE)} contra {round(total, DECIMALES_CUADRE)}, "
                              f"con {DECIMALES_CUADRE} decimales). Solo se avisa: no cambia ninguna cifra.")

    # Escritura.
    posicion = next((i for i, n in enumerate(libro.sheetnames) if n in HOJA_FUENTE.values()), None)
    ws = libro.create_sheet(HOJA_VALORES_ABSOLUTOS, posicion)
    encabezado = (["Código", "Estrato"] + [v[0] for v in VARIABLES_ABSOLUTAS.values()]
                  + [None, "Desde", "Hasta", "Disponible"])
    for c, v in enumerate(encabezado, 1):
        if v is not None:
            ws.cell(row=1, column=c, value=v)
    for b in orden:
        r0 = inicio[id(b)]
        es_suma = b is bloque_suma
        partes_r = [inicio[id(x)] for x in bloques]
        for k in range(len(ESTRATOS_VALORES)):
            r = r0 + k
            datos = filas[r]
            for letra in ("A", "B", "J", "K"):
                ws[f"{letra}{r}"] = datos[letra]
            if es_suma:
                for letra in columnas:
                    ws[f"{letra}{r}"] = (f'=IF($L{r}="{NO}","{NO_DISPONIBLE}",'
                                         + "+".join(f"{letra}{p + k}" for p in partes_r) + ")")
                ws[f"L{r}"] = "=IF(OR(" + ",".join(f'L{p + k}="{NO}"' for p in partes_r) + f'),"{NO}","{SI}")'
            else:
                for letra in columnas:
                    ws[f"{letra}{r}"] = plantilla_valores[letra].format(r=r)
                ws[f"L{r}"] = plantilla_l.format(r=r)
        rc = r0 + len(ESTRATOS_VALORES)
        ws[f"A{rc}"] = filas[r0]["A"]
        if all(filas[r0 + k]["L"] == SI for k in range(len(ESTRATOS_VALORES))):
            ws[f"B{rc}"] = COMPROBACION
            for letra in columnas:
                ws[f"{letra}{rc}"] = f"=SUM({letra}{r0 + 1}:{letra}{rc - 1})-{letra}{r0}"
        else:
            agrupados = any(n == ESTRATO_AGRUPADOS for x in (bloques if es_suma else [b])
                            for _, _, n in x["filas"])
            ws[f"B{rc}"] = SIN_COMPROBACION_AGRUPADOS if agrupados else SIN_COMPROBACION_NO_DISPONIBLES
    if texto_rector:
        rc = fila + 1                                    # un renglón vacío antes, como el manual
        if rector_disponible:
            ws[f"B{rc}"] = f"Comprobación: {texto_rector}"
            for letra in columnas:
                ws[f"{letra}{rc}"] = "=" + "+".join(f"{letra}{t}" for t in totales) + f"-{letra}{inicio[id(rector)]}"
        else:
            ws[f"B{rc}"] = f"Sin comprobación: {texto_rector}; algún total no disponible (ver Notas)"
    for letra, ancho in ANCHOS_VALORES.items():
        ws.column_dimensions[letra].width = ancho

    notas = libro[HOJA_NOTAS] if HOJA_NOTAS in libro.sheetnames else libro.create_sheet(HOJA_NOTAS, 0)
    r = notas.max_row + 2 if notas.max_row > 1 or notas["A1"].value is not None else 1
    for texto in NOTA_VALORES_ABSOLUTOS + ([f"Avisos de {HOJA_VALORES_ABSOLUTOS}:"]
                                           + [f"   {a}" for a in avisos] if avisos else []):
        notas.cell(row=r, column=1, value=texto)
        r += 1
    notas.column_dimensions["A"].width = 248.140625    # la del libro manual
    return {"hoja": ws, "filas": filas, "avisos": avisos}
