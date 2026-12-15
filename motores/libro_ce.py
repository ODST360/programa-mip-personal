"""Libro de trabajo de los Censos Económicos 2024 de una industria (diseño 9.60 a, PR #141).

Por ahora arma las hojas Fuente (diseño §3 «Salida» y §4 paso 6 «Copiar los renglones a la
hoja Fuente»): una hoja por cuadro con los renglones nacionales que entrega el lector
(motores/tabulados_ce.py) para los códigos del catálogo, copiados sin cambios; y las hojas
Valores_Absolutos (§4 paso 7) y Valores_Informalidad, con su nota en la hoja Notas (ver
escribir_valores_absolutos y escribir_valores_informalidad; las dos comparten _hoja_valores); y
las cuatro hojas de temas que el INEGI solo publica por rama (Valores_Discapacidad, Valores_TIC,
Valores_Ventas_Internet y Valores_Financiamiento; ver escribir_valores_tema). Las hojas
Porcentajes, Plantilla, Origen y Pendientes vendrán después.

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
import math
import re
from collections import OrderedDict

from openpyxl.cell.cell import TYPE_STRING
from openpyxl.utils import get_column_letter

import catalogo_industrias as catalogo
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


# =========================================================================== hojas Valores
# Valores_Absolutos (tabulado 37) y Valores_Informalidad (tabulado 31) son la misma hoja con otro
# cuadro: un bloque por unidad con su Total y sus estratos, SUMIFS sobre la hoja Fuente por
# «Código» y «Núm. estrato», y la columna «Disponible» con la regla del estrato ausente. Lo que
# cambia de una a otra se describe con una HojaValores; el cálculo y la escritura son los mismos
# (_hoja_valores).
HOJA_NOTAS = "Notas"
DECIMALES_CUADRE = 3          # se compara round(x, 3): el INEGI publica los millones con 3 decimales
ESTRATO_TOTAL = 0              # «Núm. estrato» del renglón Total (sin texto de estrato)
SI, NO, NO_DISPONIBLE = "Sí", "No", "No disponible"
COMPROBACION = "Comprobación (suma de estratos − total)"
SIN_COMPROBACION_AGRUPADOS = "Sin comprobación: estratos agrupados por confidencialidad"
SIN_COMPROBACION_NO_DISPONIBLES = "Sin comprobación: estratos no disponibles (ver Notas)"
# Artículo y plural de cada nivel para «Suma de los 3 subsectores», «suma de las 2 ramas −
# subsector (total)» (decisión de Alejandro del 8 dic 2026). Varios niveles: «las N unidades».
PLURAL_NIVEL = {"Sector": ("los", "sectores"), "Subsector": ("los", "subsectores"),
                "Rama": ("las", "ramas"), "Subrama": ("las", "subramas"), "Clase": ("las", "clases")}
PLURAL_VARIOS_NIVELES = ("las", "unidades")
ANCHO_NOTAS = 248.140625       # la del libro manual


class HojaValores:
    """Lo que distingue una hoja Valores de otra.

    - nombre y cuadro: la hoja y el ID del cuadro del que sale (su hoja Fuente).
    - esquema y agrupados: 12 o 4 estratos del INEGI, y el «Núm. estrato» del renglón agrupado
      por confidencialidad («13) Estratos Agrupados» en el 37; «99) Todos» en los temáticos).
    - variables: {letra de la hoja: (encabezado, ruta del encabezado en el tabulado, unidad de
      medida)}; las columnas del tabulado se localizan por la ruta y la unidad, no por su letra.
    - cuadre: [(nombre, ruta, unidad)] de las variables con las que se decide si un estrato sin
      renglón tiene unidades (regla 4 de «Disponible»). Pueden no estar en la hoja.
    - solo_aviso: letras de la hoja cuyas cifras, si no cuadran, solo dan un aviso.
    - estratos: [(texto de la columna B, desde, hasta)], con los números de estrato del INEGI.
    - anchos y nota: anchos de columna del libro manual y la nota para la hoja Notas.

    Las columnas «Desde», «Hasta» y «Disponible» van después de las variables y de una columna
    vacía, como en el libro manual (J, K y L en Valores_Absolutos; H, I y J en
    Valores_Informalidad)."""

    def __init__(self, nombre, cuadro, esquema, agrupados, variables, cuadre, solo_aviso, estratos,
                 anchos, nota):
        self.nombre, self.cuadro, self.esquema, self.agrupados = nombre, cuadro, esquema, agrupados
        self.variables, self.cuadre, self.solo_aviso = variables, cuadre, solo_aviso
        self.estratos, self.anchos, self.nota = estratos, anchos, nota
        self.lista = tce.ESTRATOS_12 if esquema == 12 else tce.ESTRATOS_4
        n = len(variables)
        self.desde, self.hasta, self.disp = (get_column_letter(n + 4), get_column_letter(n + 5),
                                             get_column_letter(n + 6))
        self.filas_por_bloque = len(estratos) + 1     # los renglones y el de comprobación


# --------------------------------------------------------------------------- Valores_Absolutos
# Decisiones de Alejandro del 8 dic 2026 (diagnóstico del libro manual de Gráfica, hoja
# Valores_Absolutos, filas 1 a 35, y acuerdo del #141): misma hoja que el libro manual, con la
# regla del estrato ausente escrita en la fórmula de «Disponible» (columna L).
HOJA_VALORES_ABSOLUTOS = "Valores_Absolutos"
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

HOJA_VA = HojaValores(
    HOJA_VALORES_ABSOLUTOS, CUADRO_VALORES_ABSOLUTOS, 12, ESTRATO_AGRUPADOS, VARIABLES_ABSOLUTAS,
    [VARIABLES_ABSOLUTAS[letra] for letra in VARIABLES_CUADRE], VARIABLES_SOLO_AVISO,
    ESTRATOS_VALORES, ANCHOS_VALORES, NOTA_VALORES_ABSOLUTOS)


# --------------------------------------------------------------------------- Valores_Informalidad
# Propuesta del paso A aprobada por Alejandro el 9 dic 2026: la hoja del libro manual de Gráfica
# (filas 1 a 27) con la misma regla de «Disponible» que Valores_Absolutos, aplicada a los 4
# estratos del tabulado 31.
HOJA_VALORES_INFORMALIDAD = "Valores_Informalidad"
CUADRO_VALORES_INFORMALIDAD = "FORINCE24_01"   # tabulado 31: unidades formales e informales

# Columnas C a F: encabezado del libro manual, ruta del encabezado en el tabulado 31 y unidad de
# medida. En Gráfica son las columnas K, N, Q y T del tabulado (las «Informales» de unidades,
# personal ocupado, mujeres y hombres).
VARIABLES_INFORMALIDAD = OrderedDict([
    ("C", ("UE informales", "unidades economicas > informales", "numero")),
    ("D", ("Personal ocupado informal", "caracteristicas principales > personal ocupado > informales",
           "numero de personas")),
    ("E", ("Mujeres informales", "caracteristicas principales > personal ocupado > mujeres > informales",
           "numero de personas")),
    ("F", ("Hombres informales", "caracteristicas principales > personal ocupado > hombres > informales",
           "numero de personas")),
])
# Regla 4 de «Disponible» en el 31: el estrato sin renglón vale 0 solo si los estratos presentes
# suman el Total de TODAS las unidades económicas y de TODO el personal ocupado (formales más
# informales; columnas I y L en Gráfica). Son las que dicen si un estrato tiene unidades: la
# informalidad de un estrato puede ser cero aunque el estrato tenga unidades.
CUADRE_INFORMALIDAD = [
    ("Unidades económicas (total)", "unidades economicas > total", "numero"),
    ("Personal ocupado (total)", "caracteristicas principales > personal ocupado > total",
     "numero de personas"),
]
ESTRATO_TODOS = 99             # «99) Todos» de los tabulados temáticos: estratos agrupados
# El Total y los 4 estratos del tabulado 31, uno por uno: Hasta 2, 3 a 5 y 6 a 10 no existen en
# este tabulado («0 a 10» los trae juntos) y no se reparten. Textos del libro manual.
ESTRATOS_INFORMALIDAD = [
    ("Total de la actividad", 0, 0),
    ("0 a 10", 1, 1),
    ("De 11 a 50", 2, 2),
    ("De 51 a 250", 3, 3),
    ("De 251 y más", 4, 4),
]
ANCHOS_INFORMALIDAD = {"A": 12.28515625, "B": 54.28515625, "C": 13.28515625, "D": 25.42578125,
                       "E": 18.140625, "F": 19.140625, "G": 19.140625}   # los del libro manual

NOTA_VALORES_INFORMALIDAD = [
    "Valores_Informalidad: unidades económicas, personal ocupado, mujeres y hombres informales del "
    "tabulado 31 (cuadro FORINCE24_01). Cada cifra es una suma con fórmula visible "
    "(SUMAR.SI.CONJUNTO) de los renglones de Fuente_31 del mismo código y estrato. No hay cifras "
    "escritas a mano.",
    "   Estratos: los 4 que publica el INEGI en este tabulado (0 a 10, 11 a 50, 51 a 250 y 251 y "
    "más), uno por uno. Hasta 2, 3 a 5 y 6 a 10 no se pueden separar: vienen juntos en «0 a 10» y "
    "no se reparten. Un cero que publica el INEGI se escribe como 0.",
    "   Columna «Disponible»: la misma regla que en Valores_Absolutos. 1. Texto o celda vacía en "
    "las cuatro columnas de informales: «No». 2. Están todos los estratos que forman el renglón: "
    "«Sí». 3. Falta alguno y el código trae «99) Todos» (estratos agrupados por "
    "confidencialidad): «No». 4. Falta alguno y no hay «99) Todos»: «Sí» solo si los estratos "
    "presentes suman el Total de todas las unidades económicas y de todo el personal ocupado "
    "(formales más informales), con 3 decimales; entonces el estrato que falta no tiene unidades "
    "y vale 0. Si no, «No». Con «No», las cuatro cifras quedan «No disponible».",
    "   Antes de escribir la hoja se comprueba que el Total de unidades económicas de cada código "
    "sea el mismo en el tabulado 31 y en el 37; si no, el libro no se escribe.",
    "   Si mujeres más hombres informales no dan el personal ocupado informal, se avisa abajo; no "
    "cambia ninguna cifra.",
]

HOJA_VI = HojaValores(
    HOJA_VALORES_INFORMALIDAD, CUADRO_VALORES_INFORMALIDAD, 4, ESTRATO_TODOS, VARIABLES_INFORMALIDAD,
    CUADRE_INFORMALIDAD, tuple(VARIABLES_INFORMALIDAD), ESTRATOS_INFORMALIDAD, ANCHOS_INFORMALIDAD,
    NOTA_VALORES_INFORMALIDAD)


# --------------------------------------------------------------------------- cálculo común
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


def _num_estrato_del_lector(unidad, renglon, hoja):
    """Número de estrato según la clasificación del lector: 0 el Total, 1 a 12 (o 1 a 4) los
    estratos del esquema y hoja.agrupados (13 o 99) los agrupados."""
    if renglon is unidad.total:
        return ESTRATO_TOTAL
    if any(renglon is r for r in unidad.agrupados):
        return hoja.agrupados
    est = next(e for e, r in unidad.estratos.items() if r is renglon)
    return hoja.lista.index(est) + 1


def _columnas_variables(cuadro, entradas, hoja):
    """{clave: índice (base 0) de la columna del tabulado}, por la ruta del encabezado; error si
    una ruta no aparece exactamente una vez o trae otra unidad de medida. `entradas`: {clave:
    (nombre, ruta, unidad de medida)}."""
    problemas, columnas = [], OrderedDict()
    for clave, (nombre, ruta, medida) in entradas.items():
        halladas = [(c, m) for c, r, m in cuadro.variables if r == ruta]
        if len(halladas) != 1:
            problemas.append(f"{cuadro.ruta.name}: la columna de «{nombre}» (encabezado «{ruta}») "
                             f"aparece {len(halladas)} veces; tiene que aparecer una.")
        elif halladas[0][1] != medida:
            problemas.append(f"{cuadro.ruta.name}: «{nombre}» viene en «{halladas[0][1]}» y la hoja "
                             f"{hoja} la presenta en «{medida}».")
        else:
            columnas[clave] = halladas[0][0]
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


def _bloques(cuadro, codigos, renglones, hoja=HOJA_VA):
    """Las unidades del catálogo en el orden de la hoja (rector primero, después las demás en el
    orden del catálogo), cada una con su etiqueta («Clase 325110», lo que da «Código») y sus
    renglones de la hoja Fuente [(fila de la hoja, Renglon, núm. de estrato)]. Comprueba que la
    etiqueta de cada unidad agrupe exactamente sus renglones, como harán los SUMIFS."""
    fuente = HOJA_FUENTE[cuadro.id]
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
                             f"en el cuadro {cuadro.id}; la hoja {hoja.nombre} no inventa "
                             "su total ni lo toma como cero.")
            continue
        etiqueta = _codigo_de_la_formula(cuadro, unidad.total)
        propios = unidad.renglones()
        if sorted(id(r) for r in por_etiqueta.get(etiqueta, [])) != sorted(id(r) for r in propios):
            problemas.append(f"{cuadro.ruta.name}: la etiqueta «{etiqueta}» de la unidad {cod} no agrupa "
                             f"exactamente sus renglones en {fuente}; los SUMIFS mezclarían unidades.")
            continue
        filas = []
        for r in sorted(propios, key=lambda x: x.fila):
            num = _num_estrato_de_la_formula(_valor(r, cuadro.columnas["estrato"]))
            if num != _num_estrato_del_lector(unidad, r, hoja):
                problemas.append(f"{cuadro.ruta.name}, fila {r.fila}: la fórmula de «Núm. estrato» daría "
                                 f"{num} para «{r.estrato}» y el lector lo clasificó como "
                                 f"{_num_estrato_del_lector(unidad, r, hoja)}.")
            filas.append((fila_de[id(r)], r, num))
        bloques.append({"codigo": cod, "rol": entrada.get("rol"), "nivel": unidad.nivel,
                        "etiqueta": etiqueta, "unidad": unidad, "filas": filas})
    if problemas:
        raise tce.ErrorTabulados(problemas)
    rector = [b for b in bloques if b["rol"] == "rector"]
    return rector + [b for b in bloques if b["rol"] != "rector"]


def _disponible(filas, desde, hasta, columnas, columnas_cuadre, hoja):
    """La regla de «Disponible», en Python, con la misma lógica de COUNTIFS y SUMIFS que la
    fórmula (ver _formulas_unidad). Devuelve «Sí» o «No»."""
    dentro = [(r, n) for _, r, n in filas if desde <= n <= hasta]
    if any(_sin_cifra(_valor(r, c)) for r, _ in dentro for c in sorted(columnas.values())):
        return NO
    if len(dentro) == hasta - desde + 1:
        return SI
    if any(n == hoja.agrupados for _, _, n in filas):
        return NO
    return SI if not _sin_cuadre(filas, columnas_cuadre, len(hoja.lista)) else NO


def _sumar_exacto(valores):
    """Suma que no depende de la versión de Python. Si todos los valores son enteros (unidades
    económicas, personal ocupado), sum() ya es exacta y el resultado sigue siendo entero, como lo
    publica el INEGI. Si hay algún decimal se usa math.fsum, que da la suma exacta redondeada una
    sola vez y la misma en Python 3.8 a 3.13 (sum() compensa el redondeo solo desde 3.12). Así las
    cifras que guarda el programa no dependen de la versión; las celdas del libro son fórmulas y no
    cambian."""
    valores = list(valores)
    if all(isinstance(v, int) for v in valores):
        return sum(valores)
    return math.fsum(valores)


def _suma(filas, c, desde, hasta):
    """SUMIFS: suma solo los números de la columna c en los renglones con estrato de desde a hasta
    (con _sumar_exacto)."""
    return _sumar_exacto(_valor(r, c) for _, r, n in filas if desde <= n <= hasta and _es_cifra(_valor(r, c)))


def _sin_cuadre(filas, columnas, n_estratos):
    """[(nombre, suma de los estratos 1 a n_estratos, Total)] de las columnas ({nombre: columna
    del tabulado}) que no cuadran con DECIMALES_CUADRE decimales."""
    fallan = []
    for nombre, c in columnas.items():
        estratos, total = _suma(filas, c, 1, n_estratos), _suma(filas, c, ESTRATO_TOTAL, ESTRATO_TOTAL)
        if round(estratos, DECIMALES_CUADRE) != round(total, DECIMALES_CUADRE):
            fallan.append((nombre, estratos, total))
    return fallan


def _formulas_unidad(rango, am, an, letras_fuente, letras_cuadre, hoja):
    """Plantillas (con {r}) de las fórmulas de las variables y de «Disponible» de un renglón de
    unidad. Variables: las del libro manual. «Disponible»: la regla aprobada el 8 dic 2026.
    `letras_cuadre`: columnas de la hoja Fuente con las que se comprueba la regla 4."""
    d, h, disp = hoja.desde, hoja.hasta, hoja.disp
    crit = f'{am},$A{{r}},{an},">="&${d}{{r}},{an},"<="&${h}{{r}}'
    valores = OrderedDict(
        (letra, f'=IF(${disp}{{r}}="{NO}","{NO_DISPONIBLE}",SUMIFS({rango(col)},{crit}))')
        for letra, col in letras_fuente.items())
    texto = "+".join(f'COUNTIFS({crit},{rango(col)},"*")+COUNTIFS({crit},{rango(col)},"")'
                     for col in sorted(set(letras_fuente.values()), key=lambda x: (len(x), x)))
    n = len(hoja.lista)
    cuadre = ",".join(
        f'ROUND(SUMIFS({rango(col)},{am},$A{{r}},{an},">=1",{an},"<={n}"),{DECIMALES_CUADRE})'
        f'=ROUND(SUMIFS({rango(col)},{am},$A{{r}},{an},{ESTRATO_TOTAL}),{DECIMALES_CUADRE})'
        for col in letras_cuadre)
    disponible = (f'=IF({texto}>0,"{NO}",IF(COUNTIFS({crit})=${h}{{r}}-${d}{{r}}+1,"{SI}",'
                  f'IF(COUNTIFS({am},$A{{r}},{an},{hoja.agrupados})>0,"{NO}",'
                  f'IF(AND({cuadre}),"{SI}","{NO}"))))')
    return valores, disponible


def _avisos_unidad(bloque, columnas, columnas_cuadre, hoja, hoja_fuente):
    """Avisos de una unidad: cada celda con texto o vacía (unidad, estrato y columna), cada
    variable de cuadre que no cuadra cuando faltan estratos y no hay agrupados, y, sin agrupados,
    cada variable de hoja.solo_aviso que no cuadra."""
    avisos, etiqueta = [], bloque["etiqueta"]
    nombres = {c: hoja.variables[letra][0] for letra, c in columnas.items()}
    for fila, r, n in bloque["filas"]:
        estrato = "Total" if n == ESTRATO_TOTAL else f"estrato «{r.estrato}»"
        for c in sorted(columnas.values()):
            v = _valor(r, c)
            if _sin_cifra(v):
                que = "celda vacía" if v is None or (isinstance(v, str) and not v.strip()) else f"texto «{v}»"
                avisos.append(f"{etiqueta}, {estrato} ({hoja_fuente}!{get_column_letter(c + 1)}{fila}, "
                              f"{nombres[c]}): {que}. Los renglones de {hoja.nombre} que "
                              "incluyen este estrato quedan «No disponible».")
    presentes = {n for _, _, n in bloque["filas"]}
    n_estratos = len(hoja.lista)
    ausentes = [n for n in range(1, n_estratos + 1) if n not in presentes]
    if ausentes and hoja.agrupados not in presentes:
        texto_ausentes = ", ".join(f"{n:02d}) {hoja.lista[n - 1]}" for n in ausentes)
        for nombre, estratos, total in _sin_cuadre(bloque["filas"], columnas_cuadre, n_estratos):
            avisos.append(f"{etiqueta}: faltan los estratos {texto_ausentes} y no hay renglón de "
                          f"agrupados, pero los estratos presentes no suman el Total en "
                          f"{nombre} ({round(estratos, DECIMALES_CUADRE)} contra "
                          f"{round(total, DECIMALES_CUADRE)}, con {DECIMALES_CUADRE} decimales). Los "
                          f"renglones de {hoja.nombre} con esos estratos quedan «No disponible».")
    if hoja.agrupados not in presentes:
        # Sin agrupados, los estratos deben sumar el Total también en estas; con agrupados no se
        # compara (los estratos solos nunca suman el Total). Si la variable ya trae una celda con
        # texto o vacía en la unidad, ya hay aviso de esa celda.
        completas = OrderedDict(
            (hoja.variables[letra][0], columnas[letra]) for letra in hoja.solo_aviso
            if not any(_sin_cifra(_valor(r, columnas[letra])) for _, r, _ in bloque["filas"]))
        for nombre, estratos, total in _sin_cuadre(bloque["filas"], completas, n_estratos):
            avisos.append(f"{etiqueta}: los estratos presentes no suman el Total en "
                          f"{nombre} ({round(estratos, DECIMALES_CUADRE)} contra "
                          f"{round(total, DECIMALES_CUADRE)}, con {DECIMALES_CUADRE} decimales). Solo se "
                          "avisa: no cambia «Disponible» ni ninguna cifra.")
    return avisos


def _hoja_valores(libro, cuadro, codigos, hoja, comprobar=None):
    """Calcula y escribe una hoja Valores (ver escribir_valores_absolutos, que explica la hoja y
    la regla de «Disponible»). `comprobar(bloques, columnas, filas)`, si se da, se llama después
    del cálculo y antes de crear la hoja: puede levantar ErrorTabulados o devolver más avisos.
    Devuelve {"hoja", "filas", "avisos"}."""
    if cuadro.id != hoja.cuadro:
        raise tce.ErrorTabulados([f"La hoja {hoja.nombre} sale del cuadro {hoja.cuadro}, no del {cuadro.id}."])
    hoja_fuente = HOJA_FUENTE[cuadro.id]
    if hoja_fuente not in libro.sheetnames:
        raise tce.ErrorTabulados([f"Falta la hoja {hoja_fuente}: escribir_fuente va antes que {hoja.nombre}."])
    if hoja.nombre in libro.sheetnames:
        raise tce.ErrorTabulados([f"El libro ya tiene la hoja {hoja.nombre}; no se escribe dos veces."])
    if cuadro.esquema != hoja.esquema:
        raise tce.ErrorTabulados([f"{cuadro.ruta.name}: la hoja {hoja.nombre} necesita los {hoja.esquema} "
                                  f"estratos del cuadro {hoja.cuadro} y el cuadro trae el esquema "
                                  f"{cuadro.esquema}."])
    columnas = _columnas_variables(cuadro, hoja.variables, hoja.nombre)
    columnas_cuadre = _columnas_variables(cuadro, OrderedDict((e[0], e) for e in hoja.cuadre), hoja.nombre)
    ws_f = libro[hoja_fuente]
    renglones = sorted((r for u in cuadro.unidades.values() for r in u.renglones()), key=lambda r: r.fila)
    ultima = FILAS_ENCABEZADO + len(renglones)
    if ws_f.max_row != ultima:
        raise tce.ErrorTabulados([f"La hoja {hoja_fuente} termina en la fila {ws_f.max_row} y el cuadro "
                                  f"tiene {len(renglones)} renglones (última fila {ultima}): no es el mismo cuadro."])
    am = _columna_por_rotulo(ws_f, CODIGO)
    an = _columna_por_rotulo(ws_f, NUM_ESTRATO)
    bloques = _bloques(cuadro, codigos, renglones, hoja)

    def rango(col):
        return f"{hoja_fuente}!${col}${PRIMERA_FILA_DATOS}:${col}${ultima}"

    letras_fuente = OrderedDict((letra, get_column_letter(c + 1)) for letra, c in columnas.items())
    letras_cuadre = [get_column_letter(c + 1) for c in columnas_cuadre.values()]
    plantilla_valores, plantilla_disp = _formulas_unidad(rango, rango(am), rango(an), letras_fuente,
                                                         letras_cuadre, hoja)
    rector = bloques[0] if bloques[0]["rol"] == "rector" else None
    suma = rector is None and len(bloques) > 1
    D, H, DISP = hoja.desde, hoja.hasta, hoja.disp

    def plural(bs):
        """«los 3 subsectores», «las 2 ramas», «las 15 clases»; «las N unidades» si son de varios niveles."""
        niveles = {b["nivel"] for b in bs}
        articulo, nombre = PLURAL_NIVEL[niveles.pop()] if len(niveles) == 1 else PLURAL_VARIOS_NIVELES
        return f"{articulo} {len(bs)} {nombre}"

    # Primero se calcula todo en Python (fila de la hoja -> A, B, Desde, Hasta, Disponible y las
    # variables); después se escribe.
    bloque_suma = {"rol": "suma", "etiqueta": f"Suma de {plural(bloques)}"}
    orden = ([bloque_suma] if suma else []) + bloques
    inicio, fila = {}, 2
    for b in orden:
        inicio[id(b)] = fila
        fila += hoja.filas_por_bloque
    filas, avisos = OrderedDict(), []
    for b in bloques:
        avisos += _avisos_unidad(b, columnas, columnas_cuadre, hoja, hoja_fuente)
        for k, (texto, desde, hasta) in enumerate(hoja.estratos):
            disp = _disponible(b["filas"], desde, hasta, columnas, columnas_cuadre, hoja)
            fila_b = inicio[id(b)] + k
            filas[fila_b] = OrderedDict([("A", b["etiqueta"]), ("B", texto), (D, desde), (H, hasta),
                                         (DISP, disp)])
            for letra, c in columnas.items():
                filas[fila_b][letra] = NO_DISPONIBLE if disp == NO else _suma(b["filas"], c, desde, hasta)
    if suma:
        for k, (texto, desde, hasta) in enumerate(hoja.estratos):
            partes = [filas[inicio[id(b)] + k] for b in bloques]
            disp = NO if any(p[DISP] == NO for p in partes) else SI
            fila_s = inicio[id(bloque_suma)] + k
            filas[fila_s] = OrderedDict([("A", bloque_suma["etiqueta"]), ("B", texto), (D, desde),
                                         (H, hasta), (DISP, disp)])
            for letra in columnas:
                filas[fila_s][letra] = NO_DISPONIBLE if disp == NO else _sumar_exacto(p[letra] for p in partes)
    filas = OrderedDict(sorted(filas.items()))
    # Identidad rector = desglose en los Totales (decisión de Alejandro del 8 dic 2026): solo se
    # avisa si no da cero con DECIMALES_CUADRE decimales; el catálogo no dice si el desglose cubre
    # todo el rector, así que no se detiene el libro ni cambia ninguna cifra.
    desglose = [b for b in bloques if b["rol"] == "desglose"]
    texto_rector = (f"suma de {plural(desglose)} − {rector['nivel'].lower()} (total)"
                    if rector and desglose else None)
    totales = [inicio[id(b)] for b in desglose]
    rector_disponible = bool(texto_rector) and all(
        filas[t][DISP] == SI for t in totales + [inicio[id(rector)]])
    if rector_disponible:
        for letra in columnas:
            partes = _sumar_exacto(filas[t][letra] for t in totales)
            total = filas[inicio[id(rector)]][letra]
            if round(partes, DECIMALES_CUADRE) != round(total, DECIMALES_CUADRE):
                avisos.append(f"Comprobación del desglose: {plural(desglose)} no suman el Total de "
                              f"{rector['etiqueta']} en {hoja.variables[letra][0]} "
                              f"({round(partes, DECIMALES_CUADRE)} contra {round(total, DECIMALES_CUADRE)}, "
                              f"con {DECIMALES_CUADRE} decimales). Solo se avisa: no cambia ninguna cifra.")
    if comprobar:
        avisos += comprobar(bloques, columnas, filas)

    # Escritura.
    posicion = next((i for i, n in enumerate(libro.sheetnames) if n in HOJA_FUENTE.values()), None)
    ws = libro.create_sheet(hoja.nombre, posicion)
    encabezado = (["Código", "Estrato"] + [v[0] for v in hoja.variables.values()]
                  + [None, "Desde", "Hasta", "Disponible"])
    for c, v in enumerate(encabezado, 1):
        if v is not None:
            ws.cell(row=1, column=c, value=v)
    for b in orden:
        r0 = inicio[id(b)]
        es_suma = b is bloque_suma
        partes_r = [inicio[id(x)] for x in bloques]
        for k in range(len(hoja.estratos)):
            r = r0 + k
            datos = filas[r]
            for letra in ("A", "B", D, H):
                ws[f"{letra}{r}"] = datos[letra]
            if es_suma:
                for letra in columnas:
                    ws[f"{letra}{r}"] = (f'=IF(${DISP}{r}="{NO}","{NO_DISPONIBLE}",'
                                         + "+".join(f"{letra}{p + k}" for p in partes_r) + ")")
                ws[f"{DISP}{r}"] = ("=IF(OR(" + ",".join(f'{DISP}{p + k}="{NO}"' for p in partes_r)
                                    + f'),"{NO}","{SI}")')
            else:
                for letra in columnas:
                    ws[f"{letra}{r}"] = plantilla_valores[letra].format(r=r)
                ws[f"{DISP}{r}"] = plantilla_disp.format(r=r)
        rc = r0 + len(hoja.estratos)
        ws[f"A{rc}"] = filas[r0]["A"]
        if all(filas[r0 + k][DISP] == SI for k in range(len(hoja.estratos))):
            ws[f"B{rc}"] = COMPROBACION
            for letra in columnas:
                ws[f"{letra}{rc}"] = f"=SUM({letra}{r0 + 1}:{letra}{rc - 1})-{letra}{r0}"
        else:
            agrupados = any(n == hoja.agrupados for x in (bloques if es_suma else [b])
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
    for letra, ancho in hoja.anchos.items():
        ws.column_dimensions[letra].width = ancho

    notas = libro[HOJA_NOTAS] if HOJA_NOTAS in libro.sheetnames else libro.create_sheet(HOJA_NOTAS, 0)
    r = notas.max_row + 2 if notas.max_row > 1 or notas["A1"].value is not None else 1
    for texto in hoja.nota + ([f"Avisos de {hoja.nombre}:"] + [f"   {a}" for a in avisos] if avisos else []):
        notas.cell(row=r, column=1, value=texto)
        r += 1
    notas.column_dimensions["A"].width = ANCHO_NOTAS
    return {"hoja": ws, "filas": filas, "avisos": avisos}


# --------------------------------------------------------------------------- funciones públicas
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
    return _hoja_valores(libro, cuadro, codigos, HOJA_VA)


def escribir_valores_informalidad(libro, cuadro, codigos, cuadro_37):
    """Agrega al libro la hoja Valores_Informalidad (propuesta del paso A aprobada el 9 dic 2026) a
    partir de la hoja Fuente_31 que ya escribió escribir_fuente con el mismo cuadro, y su nota en
    la hoja Notas. `cuadro` es el del tabulado 31 (FORINCE24_01) y `cuadro_37`, el del 37
    (GENNCE24_02) leído para los mismos códigos: solo se usa para comprobar el Total de unidades
    económicas. `codigos`, como en escribir_valores_absolutos.

    Devuelve {"hoja", "filas": {fila: {"A", "B", "H", "I", "J", "C" … "F"}}, "avisos"}.

    Qué escribe (igual que el libro manual de Gráfica, salvo la columna J):
    - Fila 1: Código, Estrato, UE informales, Personal ocupado informal, Mujeres informales,
      Hombres informales, columna G vacía, Desde, Hasta, Disponible.
    - Los bloques de Valores_Absolutos con el Total y los 4 estratos del tabulado 31, uno por uno
      (0 a 10, De 11 a 50, De 51 a 250 y De 251 y más; Desde = Hasta = 1 a 4): no se agrupa ni se
      reparte nada. Hasta 2, 3 a 5 y 6 a 10 no existen en el 31; el texto «Solo en 0 a 10» lo
      escribirá la Plantilla, no esta hoja.
    - C a F: SUMIFS de Fuente_31 (en Gráfica, columnas K, N, Q y T) con el rango hasta su última
      fila real. Un cero publicado por el INEGI da 0; «No disponible» sale de la fórmula.
    - Los mismos renglones de comprobación, bloque «Suma de las N …» sin rector y comprobación
      «suma de … − … (total)» con rector.
    - No escribe la celda G9 del libro manual (un 1 suelto, sin encabezado ni fórmula): es la
      única diferencia aprobada con el manual (9 dic 2026).

    Columna J («Disponible»): la regla de la columna L de Valores_Absolutos, con «99) Todos» como
    renglón agrupado y, en la regla 4, el Total de unidades económicas y de personal ocupado
    (formales más informales) del tabulado 31 en lugar de las variables de la hoja: son las que
    dicen si un estrato tiene unidades. En Gráfica da lo mismo que la fórmula del manual.

    Antes de crear la hoja:
    - Para cada código del catálogo, el Total de unidades económicas del tabulado 31 tiene que
      ser igual al del 37 (con 3 decimales); si no, ErrorTabulados con la unidad, las dos cifras,
      su celda en cada tabulado y la diferencia, y la hoja no se escribe (diseño del #141, §4 paso
      11: los dos cuadros deben describir las mismas unidades).
    - Si en un renglón disponible mujeres más hombres informales no dan el personal ocupado
      informal, aviso en Notas; no cambia ninguna cifra."""
    if cuadro_37.id != CUADRO_VALORES_ABSOLUTOS:
        raise tce.ErrorTabulados([f"La comprobación de {HOJA_VALORES_INFORMALIDAD} usa el cuadro "
                                  f"{CUADRO_VALORES_ABSOLUTOS}, no el {cuadro_37.id}."])

    def comprobar(bloques, columnas, filas):
        ue_31 = _columnas_variables(cuadro, OrderedDict([("ue", CUADRE_INFORMALIDAD[0])]),
                                    HOJA_VALORES_INFORMALIDAD)["ue"]
        ue_37 = _columnas_variables(cuadro_37, OrderedDict([("ue", VARIABLES_ABSOLUTAS["C"])]),
                                    HOJA_VALORES_ABSOLUTOS)["ue"]
        problemas = []
        for b in bloques:
            u37 = cuadro_37.unidades.get(b["codigo"])
            if u37 is None or u37.total is None:
                problemas.append(f"{b['etiqueta']}: no tiene renglón Total en el tabulado 37 "
                                 f"({cuadro_37.ruta.name}); no se puede comprobar su Total de "
                                 "unidades económicas del tabulado 31.")
                continue
            t31, t37 = b["unidad"].total, u37.total
            v31, v37 = _valor(t31, ue_31), _valor(t37, ue_37)
            if not (_es_cifra(v31) and _es_cifra(v37)):
                problemas.append(f"{b['etiqueta']}: el Total de unidades económicas no es un número "
                                 f"(tabulado 31, {t31.celda(ue_31)}: «{v31}»; tabulado 37, "
                                 f"{t37.celda(ue_37)}: «{v37}»); no se puede comprobar.")
            elif round(v31, DECIMALES_CUADRE) != round(v37, DECIMALES_CUADRE):
                problemas.append(f"{b['etiqueta']}: el Total de unidades económicas es {v31} en el "
                                 f"tabulado 31 ({t31.celda(ue_31)}) y {v37} en el tabulado 37 "
                                 f"({t37.celda(ue_37)}); difieren en {round(v31 - v37, DECIMALES_CUADRE)}. "
                                 "Los dos cuadros tienen que describir las mismas unidades.")
        if problemas:
            raise tce.ErrorTabulados(problemas + [f"No se escribe la hoja {HOJA_VALORES_INFORMALIDAD}."])
        avisos = []
        for f in filas.values():
            if f[HOJA_VI.disp] == SI:
                suma_mh = f["E"] + f["F"]
                if round(suma_mh, DECIMALES_CUADRE) != round(f["D"], DECIMALES_CUADRE):
                    avisos.append(f"{f['A']}, {f['B']}: mujeres más hombres informales ({suma_mh}) no "
                                  f"dan el personal ocupado informal ({f['D']}). Solo se avisa: no "
                                  "cambia ninguna cifra.")
        return avisos

    return _hoja_valores(libro, cuadro, codigos, HOJA_VI, comprobar)


# =========================================================================== temas solo por rama
# Discapacidad (tabulado 22), tecnología digital (80), ventas por internet (25) y financiamiento
# (18). El INEGI publica estos cuatro cuadros hasta Rama: no hay renglones de Subrama ni de Clase
# (rasgo declarado «temas solo por rama», diseño del #141, §5, y decisión de Alejandro del 11 dic
# 2026; en los cuadros reales de Gráfica y Química el lector no encuentra ninguna clase). Cada
# hoja es la del libro manual de Gráfica (filas 1 a 8 de Valores_Discapacidad, Valores_TIC,
# Valores_Ventas_Internet y Valores_Financiamiento): referencias directas a las celdas de la hoja
# Fuente, sin sumas, y renglones de comprobación.
#
# Regla de las unidades (unidades_temas): un código del catálogo de nivel Rama o más grueso es su
# propia unidad; uno de Subrama o Clase se presenta con su rama (los 4 primeros dígitos), que es
# la rama COMPLETA: incluye todas sus clases, también las que no son de la industria (en Química,
# la 3254 incluye la 325412 de Farmacéutica). Por eso:
# - cada rama va por separado, con una nota de que es la rama completa;
# - el total de la industria queda vacío: nunca se suman ramas ni se reparte una rama entre
#   clases;
# - cada clase lleva «Solo a nivel rama»;
# - una celda con texto («C», confidencial) o vacía, o un estrato que no viene, dice «No
#   disponible». En estas hojas no se escribe ningún 0 que el INEGI no haya publicado.
NIVELES_SOLO_RAMA = ("Subrama", "Clase")      # niveles que estos cuadros no publican
DIGITOS_RAMA = 4
SOLO_RAMA = "Solo a nivel rama"
SIN_COMPROBACION = "Sin comprobación"         # celda de comprobación con un operando no disponible
COMPROBACION_37 = "Comprobación contra tabulado 37 (total)"
SIN_COMPROBACION_37 = "Sin comprobación contra tabulado 37: Valores_Absolutos no tiene esta unidad (ver Notas)"
SIN_CIFRAS_INDUSTRIA = ("Sin cifras: estos temas solo se publican por rama; no se suman ramas ni se "
                        "reparte una rama entre clases (ver Notas)")
# El Total y los 4 estratos de los tabulados temáticos, con el nombre normalizado del lector. Los
# textos, con sus 3 espacios, son los del libro manual.
ESTRATOS_TEMA = [
    ("   Total de la actividad", None),
    ("   0 a 10", "0 a 10"),
    ("   De 11 a 50", "11 a 50"),
    ("   De 51 a 250", "51 a 250"),
    ("   De 251 y más", "251 y mas"),
]
FILAS_POR_BLOQUE_TEMA = len(ESTRATOS_TEMA) + 2   # Total, 4 estratos y 2 comprobaciones
TOTAL_UE_TEMA = ("Total de unidades económicas", "total de unidades economicas", "numero")


class HojaTema:
    """Lo que distingue una hoja de tema de otra.

    - nombre y cuadro: la hoja y el ID del cuadro del que sale (su hoja Fuente).
    - variables: {letra: (encabezado del libro manual, ruta del encabezado en el tabulado, unidad
      de medida)}; la columna del tabulado se localiza por la ruta y la unidad, no por su letra.
    - por_fila: [(letra, encabezado, sumandos, total)] comprobaciones de cada renglón, a la
      derecha de las variables: «sumandos − total» = 0. `total` es ("hoja", letra) o ("fuente",
      (nombre, ruta, unidad)) para una columna de la hoja Fuente que no está en la hoja.
    - contra_37: [(letra, sumandos, letra de Valores_Absolutos)] del renglón «Comprobación contra
      tabulado 37 (total)»: suma de los Totales de `sumandos` − el Total de Valores_Absolutos.
    - anchos y nota: anchos de columna del libro manual y la nota para la hoja Notas."""

    def __init__(self, nombre, cuadro, variables, por_fila, contra_37, anchos, nota):
        self.nombre, self.cuadro, self.variables = nombre, cuadro, variables
        self.por_fila, self.contra_37, self.anchos, self.nota = por_fila, contra_37, anchos, nota


HOJA_DISCAPACIDAD = HojaTema(
    "Valores_Discapacidad", "DISCNCE24_01",
    OrderedDict([
        ("C", ("UE total", "unidades economicas > total", "numero")),
        ("D", ("UE que no contrataron personal con discapacidad",
               "unidades economicas > no contrataron personal con discapacidad", "numero")),
        ("E", ("UE que sí contrataron", "unidades economicas > si contrataron personal con discapacidad",
               "numero")),
        ("F", ("Personal ocupado total", "personal ocupado > total", "numero de personas")),
        ("G", ("Personal en UE que no contrataron",
               "personal ocupado > en unidades economicas que no contrataron personal con discapacidad",
               "numero de personas")),
        ("H", ("Personal en UE que sí contrataron",
               "personal ocupado > en unidades economicas que si contrataron personal con discapacidad",
               "numero de personas")),
    ]),
    [("I", "Comprobación UE (no + sí − total)", ["D", "E"], ("hoja", "C")),
     ("J", "Comprobación personal (no + sí − total)", ["G", "H"], ("hoja", "F"))],
    [("C", ["C"], "C"), ("F", ["F"], "D")],
    {"A": 38.0, "B": 37.7109375, "I": 30.7109375},
    ["Valores_Discapacidad: unidades económicas y personal ocupado según contrataron o no personal "
     "con discapacidad, del tabulado 22 (cuadro DISCNCE24_01; en Gráfica, columnas G a L de "
     "Fuente_22)."])

_TECNOLOGIA = "tipo de tecnologia digital utilizada > "
HOJA_TIC = HojaTema(
    "Valores_TIC", "TICSNCE24_01",
    OrderedDict([
        ("C", ("Utilizaron tecnología digital: Sí", "utilizaron algun tipo de tecnologia digital > si", "absoluto")),
        ("D", ("Utilizaron tecnología digital: No", "utilizaron algun tipo de tecnologia digital > no", "absoluto")),
        ("E", ("Tiendas en línea", _TECNOLOGIA + "tiendas en linea: amazon, uber, airbnb, ebay, mercado "
               "libre, aliexpress, walmart, liverpool, apple, etcetera", "absoluto")),
        ("F", ("Buscadores", _TECNOLOGIA + "buscadores: google, bing, yahoo!, baidu, duckduckgo, yandex, "
               "etcetera", "absoluto")),
        ("G", ("Repositorios", _TECNOLOGIA + "repositorios: youtube, spotify, wikipedia, patreon, etcetera",
               "absoluto")),
        ("H", ("Robótica avanzada", _TECNOLOGIA + "robotica avanzada", "absoluto")),
        ("I", ("Inteligencia artificial", _TECNOLOGIA + "sistemas de inteligencia artificial (ia)", "absoluto")),
        ("J", ("Dispositivos controlados a distancia",
               _TECNOLOGIA + "dispositivos que pueden ser controlados a distancia", "absoluto")),
        ("K", ("Servicios en la nube", _TECNOLOGIA + "servicios informaticos en la nube", "absoluto")),
        ("L", ("Análisis de datos masivos", _TECNOLOGIA + "uso de tecnicas, tecnologias y herramientas de "
               "software para analizar datos masivos", "absoluto")),
        ("M", ("Impresión 3D", _TECNOLOGIA + "impresion tridimensional o impresion 3d", "absoluto")),
    ]),
    [("N", "Comprobación (Sí + No − total UE)", ["C", "D"], ("fuente", TOTAL_UE_TEMA))],
    [("C", ["C", "D"], "C")],
    {"B": 37.7109375, "C": 28.28515625, "D": 29.28515625, "E": 15.42578125, "F": 20.140625, "H": 18.0,
     "I": 19.28515625, "J": 33.85546875, "K": 18.5703125, "L": 24.28515625, "M": 12.7109375, "N": 31.0},
    ["Valores_TIC: unidades económicas que utilizaron o no tecnología digital y tipo de tecnología, "
     "del tabulado 80 (cuadro TICSNCE24_01; en Gráfica, columnas Y a AI de Fuente_80). Los tipos "
     "de tecnología no se suman entre sí: una unidad puede usar varios."])

HOJA_VENTAS_INTERNET = HojaTema(
    "Valores_Ventas_Internet", "ECOMNCE24_02",
    OrderedDict([
        ("C", ("UE total", "unidades economicas > total", "numero")),
        ("D", ("UE que no realizaron ventas por internet",
               "unidades economicas > no realizaron ventas por internet", "numero")),
        ("E", ("UE que sí realizaron ventas por internet",
               "unidades economicas > si realizaron ventas por internet", "numero")),
        ("F", ("Ingresos por suministro de bienes y servicios: total (mdp)",
               "ingresos por suministro de bienes y servicios > total", "millones de pesos")),
        ("G", ("Ingresos de UE que no realizaron ventas por internet (mdp)",
               "ingresos por suministro de bienes y servicios > no realizaron ventas por internet",
               "millones de pesos")),
        ("H", ("Ingresos de UE que sí realizaron ventas por internet (mdp)",
               "ingresos por suministro de bienes y servicios > si realizaron ventas por internet",
               "millones de pesos")),
    ]),
    [("I", "Comprobación UE (no + sí − total)", ["D", "E"], ("hoja", "C")),
     ("J", "Comprobación ingresos (no + sí − total)", ["G", "H"], ("hoja", "F"))],
    [("C", ["C"], "C")],
    {"B": 37.7109375, "D": 36.42578125, "E": 35.7109375, "F": 52.42578125, "G": 53.42578125,
     "H": 52.7109375, "I": 30.7109375, "J": 36.140625},
    ["Valores_Ventas_Internet: unidades económicas e ingresos por suministro de bienes y servicios "
     "según realizaron o no ventas por internet, del tabulado 25 (cuadro ECOMNCE24_02; en Gráfica, "
     "columnas G a L de Fuente_25). Los ingresos son el total de las unidades que vendieron por "
     "internet, no el monto vendido por internet."])

_FUENTE_FIN = "fuente de financiamiento > "
HOJA_FINANCIAMIENTO = HojaTema(
    "Valores_Financiamiento", "CREDNCE24_01",
    OrderedDict([
        ("C", ("Obtuvieron financiamiento: No", "obtuvieron financiamiento > no", "numero")),
        ("D", ("Obtuvieron financiamiento: Sí", "obtuvieron financiamiento > si", "numero")),
        ("E", ("Bancos", _FUENTE_FIN + "bancos", "absoluto")),
        ("F", ("Cajas de ahorro popular", _FUENTE_FIN + "cajas de ahorro popular", "absoluto")),
        ("G", ("Proveedores", _FUENTE_FIN + "proveedores (incluye contado comercial)", "absoluto")),
        ("H", ("Familiares o amistades", _FUENTE_FIN + "familiares o amistades", "absoluto")),
        ("I", ("Gobierno", _FUENTE_FIN + "gobierno", "absoluto")),
        ("J", ("Prestamistas privados o agiotistas", _FUENTE_FIN + "prestamistas privados o agiotistas",
               "absoluto")),
        ("K", ("Emisión de títulos de deuda", _FUENTE_FIN + "emision de titulos de deuda, por ejemplo bonos",
               "absoluto")),
        ("L", ("Personas propietarias o socias", _FUENTE_FIN + "personas propietarias o socias", "absoluto")),
        ("M", ("Uniones de crédito", _FUENTE_FIN + "uniones de credito", "absoluto")),
        ("N", ("Sociedades financieras", _FUENTE_FIN + "sociedades financieras", "absoluto")),
        ("O", ("Casas de empeño o montepíos", _FUENTE_FIN + "casas de empeno o montepios", "absoluto")),
        ("P", ("FinTech", _FUENTE_FIN + "instituciones de tecnologia financiera (fintech)", "absoluto")),
        ("Q", ("Otra fuente", _FUENTE_FIN + "otra fuente", "absoluto")),
    ]),
    [("R", "Comprobación (No + Sí − total UE)", ["C", "D"], ("fuente", TOTAL_UE_TEMA))],
    [("C", ["C", "D"], "C")],
    {"B": 37.7109375, "C": 28.5703125, "D": 27.5703125, "F": 22.7109375, "H": 22.0, "J": 32.0,
     "K": 25.5703125, "L": 28.85546875, "M": 17.5703125, "N": 21.85546875, "O": 28.42578125, "R": 31.0},
    ["Valores_Financiamiento: unidades económicas que obtuvieron o no financiamiento y fuente del "
     "financiamiento, del tabulado 18 (cuadro CREDNCE24_01; en Gráfica, columnas H a V de "
     "Fuente_18). Las fuentes no se suman entre sí: una unidad puede tener varias."])

HOJAS_TEMA = OrderedDict((h.cuadro, h) for h in (HOJA_DISCAPACIDAD, HOJA_TIC, HOJA_VENTAS_INTERNET,
                                                  HOJA_FINANCIAMIENTO))

# Notas comunes de las cuatro hojas: se escriben una vez, con la primera hoja de tema.
NOTA_TEMAS = [
    "TEMAS SOLO A NIVEL RAMA: discapacidad (tabulado 22), tecnología digital (80), ventas por "
    "internet (25) y financiamiento (18). El INEGI publica estos cuadros hasta rama; no existen por "
    "subrama ni por clase.",
    "   Cada cifra es una referencia directa a una celda de la hoja Fuente del tabulado (sin "
    "sumas). Estratos: los 4 del INEGI (0 a 10, 11 a 50, 51 a 250 y 251 y más); Hasta 2, 3 a 5 y "
    "6 a 10 no se pueden separar y no se reparten.",
    "   «No disponible»: la celda del INEGI trae texto (por ejemplo «C», confidencial) o está "
    "vacía, o el estrato no viene en el tabulado. No se toma como 0, no se estima ni se calcula "
    "restando.",
    "   «Solo a nivel rama»: la clase no existe en estos tabulados. Si la industria tiene clases, "
    "cada rama que las contiene va completa y por separado; nunca se suman ramas ni se reparte "
    "una rama entre clases.",
    "   Comprobaciones: los estratos suman el Total; «no + sí» (o «Sí + No») es igual al total en "
    "cada renglón; el Total de unidades (y de personal en discapacidad) coincide con el tabulado "
    "37 cuando la unidad está en Valores_Absolutos. Si una de estas no da cero con 3 decimales, se "
    "avisa abajo; si el Total de unidades no coincide con el 37, el libro no se escribe.",
]


def _texto_codigo(codigo):
    codigo = str(codigo).strip()
    return codigo[:-2] if codigo.endswith(".0") else codigo


def unidades_temas(codigos):
    """Unidades con las que se leen y presentan los cuatro temas (rasgo «temas solo por rama»).

    `codigos`: la lista del catálogo (diccionarios con «codigo» y, si lo tiene, «rol»). Un código
    de nivel Rama o más grueso es su propia unidad; uno de Subrama o Clase se presenta con su rama
    (sus 4 primeros dígitos). Devuelve [{"codigo", "nivel", "rol", "completa", "clases"}] sin
    repetir, primero la unidad del rector y después en el orden del catálogo. «completa» dice que
    la rama no está en el catálogo: es la rama entera, no solo la parte de la industria; «clases»,
    los códigos del catálogo que caen en ella."""
    problemas, unidades = [], OrderedDict()
    entradas = sorted(codigos, key=lambda e: e.get("rol") != "rector")   # sort estable
    propios = {_texto_codigo(e["codigo"]) for e in codigos}
    for entrada in entradas:
        cod = _texto_codigo(entrada["codigo"])
        nivel = tce.nivel_de_codigo(cod)
        if nivel is None:
            problemas.append(f"El código «{cod}» del catálogo no tiene forma de código SCIAN.")
            continue
        unidad = cod[:DIGITOS_RAMA] if nivel in NIVELES_SOLO_RAMA else cod
        u = unidades.setdefault(unidad, {"codigo": unidad, "nivel": tce.nivel_de_codigo(unidad),
                                         "rol": entrada.get("rol"), "completa": unidad not in propios,
                                         "clases": []})
        if unidad != cod:
            u["clases"].append(cod)
    if problemas:
        raise tce.ErrorTabulados(problemas)
    return list(unidades.values())


def codigos_temas(codigos):
    """Códigos con los que hay que leer los cuadros 22, 80, 25 y 18 (ver unidades_temas)."""
    return [u["codigo"] for u in unidades_temas(codigos)]


def _clases_de_otras_industrias(rama, propios):
    """[(código, nombre de la industria)] de las subramas y clases de la rama que el catálogo
    asigna a otras industrias y que no son de esta. Solo sirve para la nota de la rama completa: no
    dice que la rama no tenga otras clases fuera del catálogo."""
    vistos = OrderedDict()
    for entrada in catalogo.CATALOGO.values():
        for c in entrada["codigos"]:
            cod = _texto_codigo(c["codigo"])
            if (tce.nivel_de_codigo(cod) in NIVELES_SOLO_RAMA and cod.startswith(rama)
                    and cod not in propios and cod not in vistos):
                vistos[cod] = entrada.get("nombre_editorial", "")
    return list(vistos.items())


def _notas_unidades(unidades, codigos, suma):
    """Líneas de la hoja Notas sobre las ramas completas, el total vacío y las clases."""
    propios = [_texto_codigo(e["codigo"]) for e in codigos]
    lineas = []
    for u in unidades:
        if not u["completa"]:
            continue
        clases = ", ".join(u["clases"])
        otras = _clases_de_otras_industrias(u["codigo"], set(propios))
        texto = (f"   Rama {u['codigo']}: es la rama completa. De esta rama, la industria tiene "
                 f"{'la clase' if len(u['clases']) == 1 else 'las clases'} {clases}; las cifras "
                 "incluyen todas las clases de la rama")
        if otras:
            texto += (", también " + ", ".join(f"{c} ({n})" if n else c for c, n in otras)
                      + " según el catálogo")
        lineas.append(texto + ". No se reparten entre clases.")
    if suma:
        lineas.append(f"   {suma}: queda sin cifras en estas hojas. No se suman ramas: una rama "
                      "completa incluye clases que no son de la industria.")
    clases = [c for u in unidades for c in u["clases"]]
    if clases:
        lineas.append(f"   {SOLO_RAMA}: {', '.join(clases)}.")
    return lineas


def _fila_va(ws_va, etiqueta):
    """Fila del Total de la unidad en Valores_Absolutos (columna A = etiqueta y B = «Total de la
    actividad»), o None."""
    total = ESTRATOS_VALORES[0][0]
    filas = [c.row for c in ws_va["A"] if c.value == etiqueta and ws_va[f"B{c.row}"].value == total]
    return filas[0] if len(filas) == 1 else None


def escribir_valores_tema(libro, cuadro, codigos, cuadro_37):
    """Agrega al libro la hoja de tema del cuadro (Valores_Discapacidad, Valores_TIC,
    Valores_Ventas_Internet o Valores_Financiamiento; HOJAS_TEMA) a partir de su hoja Fuente, que
    ya escribió escribir_fuente con el mismo cuadro, y su nota en la hoja Notas.

    - `cuadro`: el cuadro del tema leído con codigos_temas(codigos), no con los del catálogo.
    - `codigos`: la lista del catálogo de la industria, como en escribir_valores_absolutos.
    - `cuadro_37`: el del tabulado 37 (GENNCE24_02) leído para los códigos del catálogo; solo se
      usa para comprobar el Total de unidades (y de personal) de las unidades que están en él.
      Para esas, Valores_Absolutos tiene que estar ya en el libro.

    Devuelve {"hoja", "filas": {fila: {"A", "B", letras}}, "avisos"}. Las cifras de "filas" son
    los valores del lector (para la Plantilla y las pruebas); las comprobaciones, lo que darán
    sus fórmulas.

    Qué escribe (igual que el libro manual de Gráfica en las filas 1 a 8):
    - Fila 1: Código, Estrato, las variables y las comprobaciones por renglón.
    - Sin rector y con varias unidades en el catálogo: primero un bloque «Suma de las N …» (el
      mismo rótulo que Valores_Absolutos) con el Total y los 4 estratos sin cifras y un renglón
      que dice por qué (SIN_CIFRAS_INDUSTRIA).
    - Un bloque por unidad de unidades_temas: el Total y los 4 estratos con referencias directas
      a la hoja Fuente (=Fuente_22!G7) y las comprobaciones del renglón; «Comprobación (suma de
      estratos − total)»; y «Comprobación contra tabulado 37 (total)», con fórmulas contra
      Valores_Absolutos si la unidad está en el 37 o, si no, SIN_COMPROBACION_37.
    - Una celda sin cifra publicada dice «No disponible»; una comprobación con una celda «No
      disponible», «Sin comprobación».
    - Después de un renglón vacío, un renglón por subrama o clase del catálogo con «Solo a nivel
      rama» en Estrato y en cada variable.

    Antes de crear la hoja, si una unidad no tiene renglón Total en el cuadro o si el Total de
    unidades no coincide con el del tabulado 37 (con 3 decimales), levanta
    tabulados_ce.ErrorTabulados y el libro queda como estaba."""
    hoja = HOJAS_TEMA.get(cuadro.id)
    if hoja is None:
        raise tce.ErrorTabulados([f"El cuadro {cuadro.id} no tiene hoja de tema en el libro de Censos."])
    if cuadro_37.id != CUADRO_VALORES_ABSOLUTOS:
        raise tce.ErrorTabulados([f"La comprobación de {hoja.nombre} usa el cuadro "
                                  f"{CUADRO_VALORES_ABSOLUTOS}, no el {cuadro_37.id}."])
    hoja_fuente = HOJA_FUENTE[cuadro.id]
    if hoja_fuente not in libro.sheetnames:
        raise tce.ErrorTabulados([f"Falta la hoja {hoja_fuente}: escribir_fuente va antes que {hoja.nombre}."])
    if hoja.nombre in libro.sheetnames:
        raise tce.ErrorTabulados([f"El libro ya tiene la hoja {hoja.nombre}; no se escribe dos veces."])
    if cuadro.esquema != 4:
        raise tce.ErrorTabulados([f"{cuadro.ruta.name}: la hoja {hoja.nombre} necesita los 4 estratos de "
                                  f"los tabulados temáticos y el cuadro trae el esquema {cuadro.esquema}."])
    columnas = _columnas_variables(cuadro, hoja.variables, hoja.nombre)
    en_fuente = OrderedDict((t[1][0], t[1]) for _, _, _, t in hoja.por_fila if t[0] == "fuente")
    columnas_fuente = _columnas_variables(cuadro, en_fuente, hoja.nombre)
    renglones = sorted((r for u in cuadro.unidades.values() for r in u.renglones()), key=lambda r: r.fila)
    ultima = FILAS_ENCABEZADO + len(renglones)
    if libro[hoja_fuente].max_row != ultima:
        raise tce.ErrorTabulados([f"La hoja {hoja_fuente} termina en la fila {libro[hoja_fuente].max_row} y "
                                  f"el cuadro tiene {len(renglones)} renglones (última fila {ultima}): no es "
                                  "el mismo cuadro."])
    fila_de = {id(r): i for i, r in enumerate(renglones, PRIMERA_FILA_DATOS)}
    unidades = unidades_temas(codigos)

    problemas, bloques = [], []
    for u in unidades:
        unidad = cuadro.unidades.get(u["codigo"])
        if unidad is None or unidad.total is None:
            problemas.append(f"{cuadro.ruta.name}: la unidad {u['codigo']} no tiene renglón Total en el "
                             f"cuadro {cuadro.id}; la hoja {hoja.nombre} no inventa su total ni lo toma "
                             "como cero. (Estos cuadros se leen con codigos_temas.)")
            continue
        bloques.append(dict(u, unidad=unidad, etiqueta=_codigo_de_la_formula(cuadro, unidad.total)))
    if problemas:
        raise tce.ErrorTabulados(problemas)

    # Comprobación contra el 37: unidades que están en el cuadro 37 (y por tanto en Valores_Absolutos).
    va_letras = {va for _, _, va in hoja.contra_37}
    columnas_37 = _columnas_variables(cuadro_37, OrderedDict((v, VARIABLES_ABSOLUTAS[v]) for v in sorted(va_letras)),
                                      HOJA_VALORES_ABSOLUTOS)
    ws_va = libro[HOJA_VALORES_ABSOLUTOS] if HOJA_VALORES_ABSOLUTOS in libro.sheetnames else None
    for b in bloques:
        u37 = cuadro_37.unidades.get(b["codigo"])
        b["total_37"] = u37.total if u37 is not None else None
        b["fila_va"] = None
        if b["total_37"] is not None:
            if ws_va is None:
                problemas.append(f"Falta la hoja {HOJA_VALORES_ABSOLUTOS}: escribir_valores_absolutos va "
                                 f"antes que {hoja.nombre}.")
                break
            b["fila_va"] = _fila_va(ws_va, b["etiqueta"])
            if b["fila_va"] is None:
                problemas.append(f"{HOJA_VALORES_ABSOLUTOS} no tiene un único renglón Total de "
                                 f"«{b['etiqueta']}»; no se puede escribir la comprobación contra el 37.")
    if problemas:
        raise tce.ErrorTabulados(problemas)

    entradas = [dict(e, codigo=_texto_codigo(e["codigo"])) for e in codigos]
    suma = None
    if not any(e.get("rol") == "rector" for e in entradas) and len(entradas) > 1:
        niveles = {tce.nivel_de_codigo(e["codigo"]) for e in entradas}
        articulo, nombre = PLURAL_NIVEL[niveles.pop()] if len(niveles) == 1 else PLURAL_VARIOS_NIVELES
        suma = f"Suma de {articulo} {len(entradas)} {nombre}"

    # Cálculo en Python (fila de la hoja -> valores y fórmulas); después se escribe.
    filas, formulas, avisos = OrderedDict(), {}, []
    fila = 2
    if suma:
        for texto, _ in ESTRATOS_TEMA:
            filas[fila] = OrderedDict([("A", suma), ("B", texto)])
            fila += 1
        filas[fila] = OrderedDict([("A", suma), ("B", SIN_CIFRAS_INDUSTRIA)])
        fila += 1
    letras = list(hoja.variables)
    for b in bloques:
        unidad, etiqueta, r0 = b["unidad"], b["etiqueta"], fila
        for texto, est in ESTRATOS_TEMA:
            renglon = unidad.total if est is None else unidad.estratos.get(est)
            f = filas[fila] = OrderedDict([("A", etiqueta), ("B", texto)])
            if renglon is None:
                todos = " (el código trae «99) Todos»: estratos agrupados por confidencialidad)" if unidad.agrupados else ""
                avisos.append(f"{etiqueta}: el tabulado no trae el estrato «{texto.strip()}»{todos}; su "
                              "renglón queda «No disponible»: no se toma como 0 ni se reparte.")
            for letra in letras:
                v = _valor(renglon, columnas[letra]) if renglon is not None else None
                if renglon is not None and _es_cifra(v):
                    f[letra] = v
                    formulas[(fila, letra)] = (f"={hoja_fuente}!{get_column_letter(columnas[letra] + 1)}"
                                               f"{fila_de[id(renglon)]}")
                else:
                    f[letra] = NO_DISPONIBLE
                    if renglon is not None:
                        que = "celda vacía" if v is None or (isinstance(v, str) and not v.strip()) else f"texto «{v}»"
                        avisos.append(f"{etiqueta}, {texto.strip()} ({hoja_fuente}!"
                                      f"{get_column_letter(columnas[letra] + 1)}{fila_de[id(renglon)]}, "
                                      f"{hoja.variables[letra][0]}): {que}; queda «No disponible».")
            for letra, encabezado, sumandos, total in hoja.por_fila:
                if total[0] == "hoja":
                    t_valor, t_ref = f[total[1]], f"{total[1]}{fila}"
                else:
                    c = columnas_fuente[total[1][0]]
                    t_valor = _valor(renglon, c) if renglon is not None else None
                    t_ref = (f"{hoja_fuente}!{get_column_letter(c + 1)}{fila_de[id(renglon)]}"
                             if renglon is not None else None)
                partes = [f[s] for s in sumandos]
                if all(_es_cifra(x) for x in partes + [t_valor]):
                    f[letra] = _sumar_exacto(partes) - t_valor
                    formulas[(fila, letra)] = "=" + "+".join(f"{s}{fila}" for s in sumandos) + f"-{t_ref}"
                    if round(f[letra], DECIMALES_CUADRE) != 0:
                        avisos.append(f"{etiqueta}, {texto.strip()}: {encabezado} da "
                                      f"{round(f[letra], DECIMALES_CUADRE)}, no 0. Solo se avisa: no "
                                      "cambia ninguna cifra.")
                else:
                    f[letra] = SIN_COMPROBACION
            fila += 1
        # Comprobación (suma de estratos − total), solo de las variables.
        f = filas[fila] = OrderedDict([("A", etiqueta), ("B", COMPROBACION)])
        for letra in letras:
            col = [filas[r0 + k][letra] for k in range(len(ESTRATOS_TEMA))]
            if all(_es_cifra(x) for x in col):
                f[letra] = _sumar_exacto(col[1:]) - col[0]
                formulas[(fila, letra)] = f"=SUM({letra}{r0 + 1}:{letra}{fila - 1})-{letra}{r0}"
                if round(f[letra], DECIMALES_CUADRE) != 0:
                    avisos.append(f"{etiqueta}: los estratos no suman el Total en {hoja.variables[letra][0]} "
                                  f"({round(_sumar_exacto(col[1:]), DECIMALES_CUADRE)} contra "
                                  f"{round(col[0], DECIMALES_CUADRE)}, con {DECIMALES_CUADRE} decimales). "
                                  "Solo se avisa: no cambia ninguna cifra.")
            else:
                f[letra] = SIN_COMPROBACION
        fila += 1
        # Comprobación contra tabulado 37 (total).
        f = filas[fila] = OrderedDict([("A", etiqueta)])
        if b["fila_va"] is None:
            f["B"] = SIN_COMPROBACION_37
        else:
            f["B"] = COMPROBACION_37
            for letra, sumandos, va in hoja.contra_37:
                partes = [filas[r0][s] for s in sumandos]
                v37 = _valor(b["total_37"], columnas_37[va])
                if not all(_es_cifra(x) for x in partes):
                    f[letra] = SIN_COMPROBACION
                    continue
                if not _es_cifra(v37) or round(_sumar_exacto(partes), DECIMALES_CUADRE) != round(v37, DECIMALES_CUADRE):
                    problemas.append(
                        f"{etiqueta}: {' + '.join(hoja.variables[s][0] for s in sumandos)} del Total es "
                        f"{round(_sumar_exacto(partes), DECIMALES_CUADRE)} en {hoja.nombre} ({cuadro.ruta.name}) y "
                        f"{VARIABLES_ABSOLUTAS[va][0]} es «{v37}» en el tabulado 37 "
                        f"({b['total_37'].celda(columnas_37[va])}). Los dos cuadros tienen que describir las "
                        "mismas unidades.")
                    continue
                f[letra] = _sumar_exacto(partes) - v37
                formulas[(fila, letra)] = ("=" + "+".join(f"{s}{r0}" for s in sumandos)
                                           + f"-{HOJA_VALORES_ABSOLUTOS}!{va}{b['fila_va']}")
        fila += 1
    if problemas:
        raise tce.ErrorTabulados(problemas + [f"No se escribe la hoja {hoja.nombre}."])
    clases = [c for u in unidades for c in u["clases"]]
    if clases:
        fila += 1                                         # un renglón vacío antes de las clases
        for cod in clases:
            filas[fila] = OrderedDict([("A", f"{tce.nivel_de_codigo(cod)} {cod}"), ("B", SOLO_RAMA)]
                                      + [(letra, SOLO_RAMA) for letra in letras])
            fila += 1

    # Escritura.
    posicion = next((i for i, n in enumerate(libro.sheetnames) if n in HOJA_FUENTE.values()), None)
    ws = libro.create_sheet(hoja.nombre, posicion)
    encabezado = (["Código", "Estrato"] + [v[0] for v in hoja.variables.values()]
                  + [e for _, e, _, _ in hoja.por_fila])
    for c, v in enumerate(encabezado, 1):
        ws.cell(row=1, column=c, value=v)
    for r, f in filas.items():
        for letra, v in f.items():
            ws[f"{letra}{r}"] = formulas.get((r, letra), v)
    for letra, ancho in hoja.anchos.items():
        ws.column_dimensions[letra].width = ancho

    notas = libro[HOJA_NOTAS] if HOJA_NOTAS in libro.sheetnames else libro.create_sheet(HOJA_NOTAS, 0)
    r = notas.max_row + 2 if notas.max_row > 1 or notas["A1"].value is not None else 1
    comunes = [] if any(c.value == NOTA_TEMAS[0] for c in notas["A"]) else (
        NOTA_TEMAS + _notas_unidades(unidades, codigos, suma))
    for texto in comunes + hoja.nota + ([f"Avisos de {hoja.nombre}:"] + [f"   {a}" for a in avisos] if avisos else []):
        notas.cell(row=r, column=1, value=texto)
        r += 1
    notas.column_dimensions["A"].width = ANCHO_NOTAS
    return {"hoja": ws, "filas": filas, "avisos": avisos}
