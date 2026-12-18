"""Libro de trabajo de los Censos Económicos 2024 de una industria (diseño 9.60 a, PR #141).

Por ahora arma las hojas Fuente (diseño §3 «Salida» y §4 paso 6 «Copiar los renglones a la
hoja Fuente»): una hoja por cuadro con los renglones nacionales que entrega el lector
(motores/tabulados_ce.py) para los códigos del catálogo, copiados sin cambios; y las hojas
Valores_Absolutos (§4 paso 7) y Valores_Informalidad, con su nota en la hoja Notas (ver
escribir_valores_absolutos y escribir_valores_informalidad; las dos comparten _hoja_valores); y
las cuatro hojas de temas que el INEGI solo publica por rama (Valores_Discapacidad, Valores_TIC,
Valores_Ventas_Internet y Valores_Financiamiento; ver escribir_valores_tema); y la hoja
Plantilla_<código del rector> (o Plantilla_<clave> sin rector) con VALORES calculados en Python,
la que lee generar_base_limpia.py (ver escribir_plantilla). construir_libro arma el libro completo
de una industria (lo usa generar_libro_ce.py). Las hojas Porcentajes, Plantilla_*_Porcentajes,
Origen y Pendientes vendrán después.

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
from copy import copy

from openpyxl import Workbook
from openpyxl.cell.cell import TYPE_STRING
from openpyxl.styles import Alignment, Font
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
    # «bloques»: (etiqueta, código del catálogo o None en «Suma de …», fila del Total) en el orden
    # de la hoja; lo usa escribir_plantilla para leer cada unidad sin buscar textos.
    return {"hoja": ws, "filas": filas, "avisos": avisos,
            "bloques": [(b["etiqueta"], b.get("codigo"), inicio[id(b)]) for b in orden]}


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
        b["inicio"] = r0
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
    # «bloques»: cada unidad del tema con su código, nivel, etiqueta y fila del Total; «suma»: el
    # rótulo del bloque «Suma de …» sin cifras, o None. Los usa escribir_plantilla.
    return {"hoja": ws, "filas": filas, "avisos": avisos, "suma": suma,
            "bloques": [{"codigo": b["codigo"], "nivel": b["nivel"], "etiqueta": b["etiqueta"],
                         "inicio": b["inicio"]} for b in bloques]}


# =========================================================================== Plantilla
# Hoja Plantilla_<código del rector> (Plantilla_<clave del catálogo> si la industria no tiene
# rector), la que lee generar_base_limpia.py (contrato del 14 dic 2026, PR #169, y diseño del #141,
# §3 y §4 paso 10). Es el acomodo de la hoja Calzado de datos/VariablesCE Requeridas_02NOV25.xlsx
# con el formato de la hoja Plantilla_3231 del libro manual de Gráfica, pero con VALORES, no
# fórmulas (propuesta del EQUIPO WORD del 1 dic 2026, diseño §3, y pedido de Alejandro del 15 dic
# 2026): así la base se arma sin abrir Excel para calcular. Cada cifra es la MISMA que Python
# calculó para la celda de la hoja Valores_* de la que el manual la toma; la Plantilla no deriva
# nada, salvo el renglón «0 a 10» del tabulado 37 (ver ESTRATOS_PLANTILLA).
PREFIJO_PLANTILLA = "Plantilla_"
FILA_SECCIONES, FILA_ENCABEZADOS = 2, 3       # filas de la hoja Calzado que se copian
PRIMERA_FILA_PLANTILLA = FILA_ENCABEZADOS + 1
SOLO_CERO_A_DIEZ = "Solo en 0 a 10"
CERO_A_DIEZ = "0 a 10 (Hasta 2 + 3 a 5 + 6 a 10)"
MOTIVOS_PLANTILLA = (NO_DISPONIBLE, SOLO_RAMA, SOLO_CERO_A_DIEZ)   # los que acepta la base limpia
# Renglones de cada unidad, con los textos del libro manual (con los 3 espacios de «De 11 a   50»):
# (texto de Estrato, renglón del bloque en Valores_Absolutos, renglón del bloque en
# Valores_Informalidad y en las hojas de tema). Los renglones son la posición en ESTRATOS_VALORES
# (0 = Total … 6 = De 251 y más) y en ESTRATOS_INFORMALIDAD / ESTRATOS_TEMA (0 = Total, 1 = 0 a
# 10 … 4 = 251 y más). None en el tabulado 31 y en los temas: el estrato micro no se publica por
# separado y la celda dice «Solo en 0 a 10». En «0 a 10» el tabulado 37 trae los tres estratos micro
# por separado: la cifra es su suma (Hasta 2 + 3 a 5 + 6 a 10, la fórmula =SUM(D5:D7) del manual);
# es la única cifra que deriva la Plantilla y, si uno de los tres dice «No disponible», el renglón
# también (diseño §4 paso 7: un grupo con un componente no disponible no se suma parcialmente).
MICRO_VA = (1, 2, 3)
ESTRATOS_PLANTILLA = [
    ("Total de la actividad", 0, 0),
    ("Hasta 2", 1, None),
    ("3 a 5", 2, None),
    ("De 6 a 10", 3, None),
    ("De 11 a   50", 4, 2),
    ("De 51 a 250", 5, 3),
    ("De 251 y más", 6, 4),
    (CERO_A_DIEZ, MICRO_VA, 1),
]
# Columnas de la Plantilla: (sección de la fila 2, encabezado de la fila 3) de la hoja Calzado, y
# hoja Valores y columna de donde sale la cifra (las fórmulas del libro manual, Plantilla_3231,
# filas 4 a 35). La columna de la Plantilla se localiza por su encabezado en la referencia, no por
# su letra.
COLUMNAS_PLANTILLA = [
    (None, "Total de Unidades económicas", HOJA_VALORES_ABSOLUTOS, "C"),
    (None, "Personal ocupado total", HOJA_VALORES_ABSOLUTOS, "D"),
    (None, "Producción bruta Millones de pesos", HOJA_VALORES_ABSOLUTOS, "E"),
    (None, "Total de remuneraciones (millones de pesos)", HOJA_VALORES_ABSOLUTOS, "F"),
    (None, "Unidades económicas Informales", HOJA_VALORES_INFORMALIDAD, "C"),
    ("Personal ocupado", "Mujeres", HOJA_VALORES_ABSOLUTOS, "G"),
    ("Personal ocupado", "Hombres", HOJA_VALORES_ABSOLUTOS, "H"),
    ("Personal ocupado", "Total personal ocupado Informal", HOJA_VALORES_INFORMALIDAD, "D"),
    ("Personal ocupado", "Mujeres informales", HOJA_VALORES_INFORMALIDAD, "E"),
    ("Personal ocupado", "Hombres Informales", HOJA_VALORES_INFORMALIDAD, "F"),
    ("Unidades económicas", "Total", HOJA_DISCAPACIDAD.nombre, "C"),
    ("Unidades económicas", "No contrataron personal con discapacidad", HOJA_DISCAPACIDAD.nombre, "D"),
    ("Unidades económicas", "Si contrataron personal con discapacidad", HOJA_DISCAPACIDAD.nombre, "E"),
    ("Personal ocupado", "Total", HOJA_DISCAPACIDAD.nombre, "F"),
    ("Personal ocupado", "En unidades económicas que no contrataron personal con discapacidad",
     HOJA_DISCAPACIDAD.nombre, "G"),
    ("Personal ocupado", "En unidades económicas que si contrataron personal con discapacidad",
     HOJA_DISCAPACIDAD.nombre, "H"),
    ("UE que utilizaron algún tipo de tecnología digital", "Sí", HOJA_TIC.nombre, "C"),
    ("UE que utilizaron algún tipo de tecnología digital", "No", HOJA_TIC.nombre, "D"),
    ("Tipo de tecnología digital utilizada", "Tiendas en línea: Amazon, Uber, Airbnb, eBay, Mercado "
     "libre, AliExpress, Walmart, Liverpool, Apple, etcétera", HOJA_TIC.nombre, "E"),
    ("Tipo de tecnología digital utilizada", "Buscadores: Google, Bing, Yahoo!, Baidu, DuckDuckGo, "
     "Yandex, etcétera", HOJA_TIC.nombre, "F"),
    ("Tipo de tecnología digital utilizada", "Repositorios: YouTube, Spotify, Wikipedia, Patreon, "
     "etcétera", HOJA_TIC.nombre, "G"),
    ("Tipo de tecnología digital utilizada", "Robótica avanzada", HOJA_TIC.nombre, "H"),
    ("Tipo de tecnología digital utilizada", "Sistemas de inteligencia artificial (IA)", HOJA_TIC.nombre, "I"),
    ("Tipo de tecnología digital utilizada", "Dispositivos que pueden ser controlados a distancia",
     HOJA_TIC.nombre, "J"),
    ("Tipo de tecnología digital utilizada", "Servicios informáticos en la nube", HOJA_TIC.nombre, "K"),
    ("Tipo de tecnología digital utilizada", "Uso de técnicas, tecnologías y herramientas de software "
     "para analizar datos masivos", HOJA_TIC.nombre, "L"),
    ("Tipo de tecnología digital utilizada", "Impresión tridimensional o impresión 3D", HOJA_TIC.nombre, "M"),
    ("Unidades económicas", "Unidades económicas", HOJA_VENTAS_INTERNET.nombre, "C"),
    ("Unidades económicas", "No realizaron ventas por internet", HOJA_VENTAS_INTERNET.nombre, "D"),
    ("Unidades económicas", "Sí realizaron ventas por internet", HOJA_VENTAS_INTERNET.nombre, "E"),
    ("Ingresos por suministro de bienes y servicios Millones de pesos", "Total de los ingresos",
     HOJA_VENTAS_INTERNET.nombre, "F"),
    ("Ingresos por suministro de bienes y servicios Millones de pesos",
     "Ingresos de las UE que No realizaron ventas por internet", HOJA_VENTAS_INTERNET.nombre, "G"),
    ("Ingresos por suministro de bienes y servicios Millones de pesos",
     "Ingresos de las UE que Sí realizaron ventas por internet", HOJA_VENTAS_INTERNET.nombre, "H"),
    ("Obtuvieron financiamiento", "No", HOJA_FINANCIAMIENTO.nombre, "C"),
    ("Obtuvieron financiamiento", "Sí", HOJA_FINANCIAMIENTO.nombre, "D"),
    ("Fuente de financiamiento", "Bancos", HOJA_FINANCIAMIENTO.nombre, "E"),
    ("Fuente de financiamiento", "Cajas de ahorro popular", HOJA_FINANCIAMIENTO.nombre, "F"),
    ("Fuente de financiamiento", "Proveedores (incluye contado comercial)", HOJA_FINANCIAMIENTO.nombre, "G"),
    ("Fuente de financiamiento", "Familiares o amistades", HOJA_FINANCIAMIENTO.nombre, "H"),
    ("Fuente de financiamiento", "Gobierno", HOJA_FINANCIAMIENTO.nombre, "I"),
    ("Fuente de financiamiento", "Prestamistas privados o agiotistas", HOJA_FINANCIAMIENTO.nombre, "J"),
    ("Fuente de financiamiento", "Emision de titulos de deuda, por ejemplo bonos", HOJA_FINANCIAMIENTO.nombre, "K"),
    ("Fuente de financiamiento", "Personas propietarias o socias", HOJA_FINANCIAMIENTO.nombre, "L"),
    ("Fuente de financiamiento", "Uniones de crédito", HOJA_FINANCIAMIENTO.nombre, "M"),
    ("Fuente de financiamiento", "Sociedades financieras", HOJA_FINANCIAMIENTO.nombre, "N"),
    ("Fuente de financiamiento", "Casas de empeño o montepíos", HOJA_FINANCIAMIENTO.nombre, "O"),
    ("Fuente de financiamiento", "Instituciones de tecnología financiera (FinTech)", HOJA_FINANCIAMIENTO.nombre, "P"),
    ("Fuente de financiamiento", "Otra fuente", HOJA_FINANCIAMIENTO.nombre, "Q"),
]
# Columnas de control a la derecha, como en el libro manual (BA, BB, BD y BE): dos con la fila de
# la que sale cada renglón y dos comprobaciones. En el manual las comprobaciones son fórmulas
# (=SUMPRODUCT(--ISERROR(D4:AY35)) y =COUNTBLANK(D4:AY35)); aquí, el número que cuenta Python.
CONTROL_FILA_VI = "Fila en Valores_Informalidad"
CONTROL_FILA_TEMA = "Fila en hojas de rama"
CONTROL_ERRORES = "Comprobación: celdas con error (debe dar 0)"
CONTROL_VACIAS = "Comprobación: celdas vacías (debe dar 0)"
SEPARACION_CONTROL = (2, 1, 2, 1)     # saltos desde la última variable: BA, BB, BD y BE (AZ y BC vacías)
# Formato del libro manual (Plantilla_3231): anchos, inmovilizar en N4, zoom 70, Arial 12 en los
# datos con «#,##0», y alineación a la derecha con ajuste de texto en financiamiento (AK a AY). Los
# anchos van por posición respecto de la columna de Estrato (C en el manual).
ANCHOS_PLANTILLA = OrderedDict([
    ("A", 15.0), ("B", 66.0), ("C", 29.7109375), ("D", 27.28515625), ("E", 14.7109375), ("F", 15.0),
    ("G", 14.85546875), ("H", 15.7109375), ("I", 15.0), ("K", 15.7109375), ("N", 19.140625),
    ("O", 14.85546875), ("Q", 14.85546875), ("R", 19.7109375), ("T", 9.85546875), ("U", 11.5703125),
    ("V", 25.0), ("W", 17.85546875), ("X", 14.5703125), ("Y", 10.85546875), ("Z", 11.7109375),
    ("AA", 14.7109375), ("AB", 11.42578125), ("AC", 18.5703125), ("AD", 15.0), ("AE", 13.42578125),
    ("AF", 12.42578125), ("AG", 11.0), ("AH", 13.42578125), ("AI", 14.5703125), ("AJ", 13.5703125),
    ("AK", 7.7109375), ("AL", 9.0), ("AM", 8.85546875), ("AN", 10.28515625), ("AO", 14.140625),
    ("AP", 13.7109375), ("AQ", 10.7109375), ("AR", 14.5703125), ("AS", 12.42578125), ("AT", 15.0),
    ("AU", 12.42578125), ("AV", 13.42578125), ("AW", 12.42578125), ("AX", 14.5703125),
    ("AY", 19.140625), ("AZ", 15.0)])
ALTO_FILA_1 = 15.75
INMOVILIZAR_PLANTILLA = "N4"
ZOOM_PLANTILLA = 70
FORMATO_CIFRAS = "#,##0"
FUENTE_DATOS = ("Arial", 12)
FUENTE_TEXTO = ("Aptos Narrow", 11)          # la del libro manual en el título, A, B y control
SECCIONES_ALINEADAS_DERECHA = ("Obtuvieron financiamiento", "Fuente de financiamiento")   # como el manual: no en «Solo a nivel rama»
ARTICULOS = ("el ", "la ", "los ", "las ")
# En el SCIAN el número de dígitos dice el nivel (contrato del #169, el de generar_base_limpia.py):
# sector 2, subsector 3, rama 4, subrama 5 y clase 6. Los sectores con guion (31-33, 48-49) y sus
# partes sueltas (31, 32, 33, 48, 49) agrupan varios y el motor no los lee como una unidad.
SECTORES_CON_GUION = {"31": "31-33", "32": "31-33", "33": "31-33", "48": "48-49", "49": "48-49"}

NOTA_PLANTILLA = [
    "{hoja}: el acomodo de la hoja Calzado de datos/VariablesCE Requeridas_02NOV25.xlsx (encabezados "
    "copiados de ahí) con el formato de Plantilla_3231 del libro manual de Gráfica. Lleva VALORES, no "
    "fórmulas: cada cifra es la que calcula el programa para la celda de la hoja Valores_* que indica "
    "el manual (Valores_Absolutos, Valores_Informalidad y las cuatro hojas de tema), con las mismas "
    "reglas que sus fórmulas. Así generar_base_limpia.py la lee sin abrir Excel.",
    "   Renglón «0 a 10 (Hasta 2 + 3 a 5 + 6 a 10)»: en las columnas del tabulado 37 es la suma de los "
    "tres estratos micro de Valores_Absolutos; si alguno dice «No disponible», el renglón también. En "
    "informalidad y en los temas es el estrato «0 a 10» que publica el INEGI.",
    "   «Solo en 0 a 10»: el tabulado 31 y los temas no publican Hasta 2, 3 a 5 ni 6 a 10 por "
    "separado. «Solo a nivel rama»: los temas no se publican para la clase o subrama; en el bloque "
    "«Suma de …» de una industria sin rector, los temas no se suman (ver la nota de las hojas de "
    "tema). «No disponible»: la hoja Valores_* dice «No disponible».",
    "   Columnas de control: la fila de Valores_Informalidad y la de las hojas de tema de cada "
    "renglón, y dos comprobaciones contadas por el programa (celdas con error y celdas vacías; las "
    "dos deben dar 0, o el libro no se escribe).",
]


def _normalizar_rotulo(texto):
    """Rótulo para comparar encabezados: sin acentos, en minúsculas y con espacios simples."""
    return re.sub(r"\s+", " ", tce.quitar_acentos("" if texto is None else str(texto)).lower()).strip()


def nombre_plantilla(clave, codigos):
    """Nombre de la hoja según el contrato del #169: Plantilla_<código del rector> o, si la
    industria no tiene rector y suma varias unidades, Plantilla_<clave del catálogo>. Una industria
    sin rector con una sola unidad, o con más de un rector, es un caso sin decidir: se detiene; también
    un código que no es de 2 a 6 dígitos o un sector con guion (31-33, 48-49) o parte de uno."""
    problemas = []
    for e in codigos:
        cod = _texto_codigo(e["codigo"])
        nivel = tce.nivel_de_codigo(cod)
        if nivel is None or "-" in cod:
            problemas.append(f"«{clave}»: el código «{cod}» no es un código SCIAN de 2 a 6 dígitos (un sector "
                             "con guion, como 31-33 o 48-49, agrupa varios y el motor no lo lee como unidad).")
        elif nivel == "Sector" and cod in SECTORES_CON_GUION:
            problemas.append(f"«{clave}»: «Sector {cod}» es parte del sector {SECTORES_CON_GUION[cod]}; el motor "
                             "no lo lee como unidad.")
    if problemas:
        raise tce.ErrorTabulados(problemas + ["Caso sin decidir: no se escribe el libro."])
    rectores = [_texto_codigo(e["codigo"]) for e in codigos if e.get("rol") == "rector"]
    if len(rectores) > 1:
        raise tce.ErrorTabulados([f"La industria «{clave}» tiene {len(rectores)} rectores en el catálogo "
                                  f"({', '.join(rectores)}); la Plantilla lleva uno solo. Caso sin "
                                  "decidir: no se escribe el libro."])
    if rectores:
        return PREFIJO_PLANTILLA + rectores[0]
    if len(codigos) < 2:
        raise tce.ErrorTabulados([f"La industria «{clave}» no tiene rector y tiene una sola unidad en el "
                                  "catálogo. El contrato de la Plantilla (#169) solo prevé "
                                  "Plantilla_<código del rector> o Plantilla_<clave> con el bloque «Suma "
                                  "de las N …»; este caso está sin decidir: no se escribe el libro."])
    return PREFIJO_PLANTILLA + clave


def titulo_plantilla(entrada, clave):
    """Título de la fila 1 (el que ejecutar.py usa como nombre de la industria): el nombre
    editorial del catálogo sin el artículo inicial y con mayúscula («la industria gráfica» ->
    «Industria gráfica», el título del libro manual)."""
    nombre = (entrada or {}).get("nombre_editorial")
    if not nombre or not str(nombre).strip():
        raise tce.ErrorTabulados([f"La industria «{clave}» no tiene nombre_editorial en el catálogo; la "
                                  "Plantilla no inventa su título."])
    nombre = str(nombre).strip()
    for articulo in ARTICULOS:
        if nombre.lower().startswith(articulo):
            nombre = nombre[len(articulo):]
            break
    return nombre[:1].upper() + nombre[1:]


def denominaciones(cuadro_37, codigos):
    """{código: «Rama 3231 Impresión e industrias conexas»}: la columna «Denominación» del renglón
    Total de la unidad en el tabulado 37, con TRIM, tal como la publica el INEGI (ya empieza con el
    nivel y el código). Si falta o no empieza con la etiqueta de la unidad («Código» de Fuente_37,
    «Rama 3231»), se detiene: la Plantilla no inventa ni corrige el nombre."""
    col = cuadro_37.columnas.get("denominacion")
    problemas, salida = [], OrderedDict()
    for e in codigos:
        cod = _texto_codigo(e["codigo"])
        unidad = cuadro_37.unidades.get(cod)
        if unidad is None or unidad.total is None:
            problemas.append(f"{cuadro_37.ruta.name}: la unidad {cod} no tiene renglón Total.")
            continue
        nombre = _trim_excel(_valor(unidad.total, col)) if col is not None else ""
        etiqueta = _codigo_de_la_formula(cuadro_37, unidad.total)
        if not nombre.startswith(etiqueta + " "):
            problemas.append(f"{cuadro_37.ruta.name}: la denominación del renglón Total de {cod} (fila "
                             f"{unidad.total.fila}) es «{nombre}» y no empieza con «{etiqueta}».")
            continue
        salida[cod] = nombre
    if problemas:
        raise tce.ErrorTabulados(problemas)
    return salida


def _columnas_referencia(ws_ref):
    """{(sección, encabezado) normalizados: columna} de las filas 2 y 3 de la hoja de referencia,
    con la sección extendida a todo su rango combinado, y la columna de «Estrato»."""
    secciones = {}
    for c in range(1, ws_ref.max_column + 1):
        v = ws_ref.cell(FILA_SECCIONES, c).value
        if v is not None and str(v).strip():
            secciones[c] = v
    for rango in ws_ref.merged_cells.ranges:
        if rango.min_row <= FILA_SECCIONES <= rango.max_row:
            for c in range(rango.min_col, rango.max_col + 1):
                secciones[c] = ws_ref.cell(rango.min_row, rango.min_col).value
    columnas, estrato = {}, None
    for c in range(1, ws_ref.max_column + 1):
        enc = ws_ref.cell(FILA_ENCABEZADOS, c).value
        if enc is None or not str(enc).strip():
            continue
        if _normalizar_rotulo(enc) == "estrato":
            estrato = c
        columnas.setdefault((_normalizar_rotulo(secciones.get(c)), _normalizar_rotulo(enc)), []).append(c)
    return columnas, estrato


def _filas_de(resultado, hoja):
    """Bloques de una hoja Valores ya escrita: {código o None (Suma): fila del Total}."""
    if resultado is None:
        raise tce.ErrorTabulados([f"Falta la hoja {hoja}: la Plantilla se escribe después de las hojas Valores."])
    return OrderedDict((codigo, fila) for _, codigo, fila in resultado["bloques"])


def escribir_plantilla(libro, clave, codigos, ws_referencia, resultados, nombres):
    """Agrega al libro la hoja Plantilla_<código del rector> (o Plantilla_<clave>) con valores, y su
    nota en la hoja Notas. Va después de todas las hojas Valores.

    - `clave` y `codigos`: la clave y la lista de códigos del catálogo de la industria.
    - `ws_referencia`: la hoja Calzado de datos/VariablesCE Requeridas_02NOV25.xlsx (solo lectura):
      de ahí salen los encabezados de las filas 2 y 3, sus celdas combinadas y la posición de cada
      columna.
    - `resultados`: {nombre de la hoja Valores: lo que devolvió su función de escritura} con
      Valores_Absolutos, Valores_Informalidad y las cuatro hojas de tema.
    - `nombres`: {código: denominación} de denominaciones(cuadro_37, codigos).

    Un bloque por unidad en el orden de Valores_Absolutos (rector o «Suma de las N …» primero) con
    los 8 renglones de ESTRATOS_PLANTILLA. Columnas de COLUMNAS_PLANTILLA:
    - tabulado 37: el renglón del bloque en Valores_Absolutos; «0 a 10», la suma de los micro;
    - tabulado 31 y temas: el estrato del INEGI; Hasta 2, 3 a 5 y 6 a 10 dicen «Solo en 0 a 10»;
    - temas de una clase o subrama, y del bloque «Suma de …»: «Solo a nivel rama» (los temas se
      publican por rama y no se suman ramas; decisión del 11 dic 2026 en las hojas de tema).

    Se detiene (ErrorTabulados, sin crear la hoja) si: falta una columna en la referencia o está
    repetida; una unidad no está en alguna hoja Valores; las hojas de tema no ponen la unidad en la
    misma fila; una celda queda vacía o con un texto que no es uno de MOTIVOS_PLANTILLA; o el renglón
    «0 a 10» de una unidad trae cifras de los temas sin unidades económicas de «0 a 10» (la base no
    tiene columna para el total del tabulado del tema; sin decidir). Si solo trae informalidad, se
    avisa y se sigue (decisión del 15 dic 2026; Química 325220 y 325411). Devuelve {"hoja", "filas":
    {fila: {letra: valor}}, "errores": 0, "vacias": 0, "titulo", "avisos"}."""
    nombre = nombre_plantilla(clave, codigos)
    if nombre in libro.sheetnames:
        raise tce.ErrorTabulados([f"El libro ya tiene la hoja {nombre}; no se escribe dos veces."])
    titulo = titulo_plantilla(catalogo.obtener(clave), clave)
    por_rotulo, col_estrato = _columnas_referencia(ws_referencia)
    problemas, columnas, derecha = [], [], set()
    for seccion, encabezado, hoja, letra in COLUMNAS_PLANTILLA:
        halladas = por_rotulo.get((_normalizar_rotulo(seccion), _normalizar_rotulo(encabezado)), [])
        if len(halladas) != 1:
            problemas.append(f"La hoja {ws_referencia.title} de la referencia tiene {len(halladas)} columnas "
                             f"«{seccion + ' > ' if seccion else ''}{encabezado}»; tiene que tener una.")
        else:
            columnas.append((halladas[0], hoja, letra))
            if seccion in SECCIONES_ALINEADAS_DERECHA:
                derecha.add(halladas[0])
    if col_estrato is None:
        problemas.append(f"La hoja {ws_referencia.title} de la referencia no tiene la columna «Estrato».")
    if problemas:
        raise tce.ErrorTabulados(problemas)
    col_denom = col_estrato - 1
    primera, ultima = min(c for c, _, _ in columnas), max(c for c, _, _ in columnas)

    hojas_tema = [h.nombre for h in HOJAS_TEMA.values()]
    va = _filas_de(resultados.get(HOJA_VALORES_ABSOLUTOS), HOJA_VALORES_ABSOLUTOS)
    vi = _filas_de(resultados.get(HOJA_VALORES_INFORMALIDAD), HOJA_VALORES_INFORMALIDAD)
    temas = {}
    for h in hojas_tema:
        if resultados.get(h) is None:
            raise tce.ErrorTabulados([f"Falta la hoja {h}: la Plantilla se escribe después de las hojas Valores."])
        temas[h] = OrderedDict((b["codigo"], b["inicio"]) for b in resultados[h]["bloques"])
    unidades = list(va)                       # None = «Suma de …»; después los códigos
    for cod in unidades:
        if cod not in vi:
            problemas.append(f"{HOJA_VALORES_INFORMALIDAD} no tiene la unidad {cod or 'Suma de …'}.")
        if cod is not None and cod not in nombres:
            problemas.append(f"Falta la denominación de la unidad {cod}.")
    fila_tema = {}
    for cod in unidades:
        if cod is None or tce.nivel_de_codigo(cod) in NIVELES_SOLO_RAMA:
            continue
        filas_t = {h: temas[h].get(cod) for h in hojas_tema}
        if any(f is None for f in filas_t.values()):
            problemas.append(f"La unidad {cod} no está en "
                             + ", ".join(h for h, f in filas_t.items() if f is None) + ".")
        elif len(set(filas_t.values())) != 1:
            problemas.append(f"La unidad {cod} no está en la misma fila de las cuatro hojas de tema "
                             f"({filas_t}); la columna «{CONTROL_FILA_TEMA}» no puede ser una sola.")
        else:
            fila_tema[cod] = filas_t[hojas_tema[0]]
    if problemas:
        raise tce.ErrorTabulados(problemas + [f"No se escribe la hoja {nombre}."])

    def cifra(hoja, fila, letra):
        return resultados[hoja]["filas"][fila][letra]

    filas, control, fila = OrderedDict(), OrderedDict(), PRIMERA_FILA_PLANTILLA
    vacias, raras, sin_ue, avisos = [], [], [], []
    col_ue = next(c for c, h, l in columnas if (h, l) == (HOJA_VALORES_ABSOLUTOS, "C"))
    for cod in unidades:
        denominacion = nombres[cod] if cod is not None else resultados[HOJA_VALORES_ABSOLUTOS]["filas"][va[cod]]["A"]
        for k, (texto, k_va, k_tema) in enumerate(ESTRATOS_PLANTILLA):
            f = filas[fila] = OrderedDict()
            if k == 0:
                f[col_denom] = denominacion
            f[col_estrato] = texto
            for col, hoja, letra in columnas:
                if hoja == HOJA_VALORES_ABSOLUTOS:
                    if k_va == MICRO_VA:
                        partes = [cifra(hoja, va[cod] + m, letra) for m in MICRO_VA]
                        v = _sumar_exacto(partes) if all(_es_cifra(p) for p in partes) else NO_DISPONIBLE
                    else:
                        v = cifra(hoja, va[cod] + k_va, letra)
                elif hoja == HOJA_VALORES_INFORMALIDAD:
                    v = SOLO_CERO_A_DIEZ if k_tema is None else cifra(hoja, vi[cod] + k_tema, letra)
                elif cod is None or tce.nivel_de_codigo(cod) in NIVELES_SOLO_RAMA:
                    v = SOLO_RAMA
                else:
                    v = SOLO_CERO_A_DIEZ if k_tema is None else cifra(hoja, fila_tema[cod] + k_tema, letra)
                if v is None:
                    vacias.append(f"{get_column_letter(col)}{fila}")
                elif not _es_cifra(v) and v not in MOTIVOS_PLANTILLA:
                    raras.append(f"{get_column_letter(col)}{fila} («{v}», de {hoja}!{letra})")
                f[col] = v
            control[fila] = (None if k_tema is None else vi[cod] + k_tema,
                             None if k_tema is None or cod not in fila_tema else fila_tema[cod] + k_tema)
            # «0 a 10» con cifras que el INEGI publica solo en ese estrato (31 y temas) pero sin
            # unidades económicas de «0 a 10» (algún micro del 37 «No disponible»). Decisión del
            # 15 dic 2026: las unidades de «0 a 10» NO se despejan por resta (Total menos los
            # estratos grandes revelaría lo confidencial); el denominador de cada indicador de
            # «0 a 10» es el total de unidades del tabulado de su tema, y si ese tabulado no lo
            # trae, el indicador va «n.d.» y el programa sigue con aviso.
            # - Solo cifras del 31 (informalidad): el motor no tiene indicador de «0 a 10» para
            #   ellas (05 y 12 usan el Total y Hasta 2 + 3 a 5), así que D no es denominador de
            #   nada: se avisa y se sigue, con D «No disponible».
            # - Cifras de algún tema (80, 25, 18, 22; solo una rama o más gruesa): su tabulado sí
            #   publica su total, pero la base (acomodo de Calzado) tiene una sola columna de
            #   unidades (D) para 02, 03 y 04 y ninguna para el total del 80 ni del 18. Dónde
            #   llevarlo es un cambio del contrato de la base: sigue sin decidir y detiene.
            if k_va == MICRO_VA and not _es_cifra(f[col_ue]):
                con_tema = [get_column_letter(c) for c, h, _ in columnas
                            if h not in (HOJA_VALORES_ABSOLUTOS, HOJA_VALORES_INFORMALIDAD) and _es_cifra(f[c])]
                con_vi = [get_column_letter(c) for c, h, _ in columnas
                          if h == HOJA_VALORES_INFORMALIDAD and _es_cifra(f[c])]
                if con_tema:
                    sin_ue.append(f"{denominacion} (fila {fila}): «0 a 10» trae cifras de los temas "
                                  f"({', '.join(con_tema[:6])}{'…' if len(con_tema) > 6 else ''}) y las unidades "
                                  f"económicas de «0 a 10» dicen «{f[col_ue]}» (algún estrato micro del tabulado "
                                  "37 no está disponible). El denominador sería el total de unidades del tabulado "
                                  "del tema, pero la base no tiene columna para llevarlo.")
                elif con_vi:
                    avisos.append(f"{denominacion} (fila {fila}): «0 a 10» trae informalidad ({', '.join(con_vi)}) "
                                  f"y sus unidades económicas dicen «{f[col_ue]}» (algún estrato micro del "
                                  "tabulado 37 no está disponible). No se despejan por resta; ningún indicador "
                                  "del motor usa ese denominador (05 y 12 usan el Total y Hasta 2 + 3 a 5, que "
                                  "quedan «n.d.» si falta un micro).")
            fila += 1
    if vacias or raras or sin_ue:
        raise tce.ErrorTabulados(
            ([f"Celdas de la Plantilla sin cifra ni motivo: {', '.join(vacias[:20])}."] if vacias else [])
            + ([f"Celdas de la Plantilla con un texto que no es «No disponible», «Solo a nivel rama» ni «Solo "
                f"en 0 a 10»: {', '.join(raras[:20])}."] if raras else [])
            + sin_ue
            + [f"Caso sin decidir: no se escribe la hoja {nombre}."])

    # Escritura: encabezados de la referencia, datos, control y formato del manual.
    posicion = libro.sheetnames.index(HOJA_NOTAS) + 1 if HOJA_NOTAS in libro.sheetnames else 0
    ws = libro.create_sheet(nombre, posicion)
    for r in (FILA_SECCIONES, FILA_ENCABEZADOS):
        for c in range(1, ultima + 1):
            o, d = ws_referencia.cell(r, c), ws.cell(r, c)
            if type(o).__name__ != "MergedCell":
                d.value = o.value
            if o.has_style:
                d.font, d.fill, d.border = copy(o.font), copy(o.fill), copy(o.border)
                d.alignment, d.number_format = copy(o.alignment), o.number_format
        alto = ws_referencia.row_dimensions[r].height
        if alto:
            ws.row_dimensions[r].height = alto
    for rango in ws_referencia.merged_cells.ranges:
        if FILA_SECCIONES <= rango.min_row and rango.max_row <= FILA_ENCABEZADOS and rango.max_col <= ultima:
            ws.merge_cells(str(rango))
    ws.cell(1, col_denom, titulo).font = Font(name=FUENTE_TEXTO[0], size=FUENTE_TEXTO[1], bold=True)
    ws.row_dimensions[1].height = ALTO_FILA_1

    fuente_datos = Font(name=FUENTE_DATOS[0], size=FUENTE_DATOS[1])
    fuente_texto = Font(name=FUENTE_TEXTO[0], size=FUENTE_TEXTO[1])
    for r, f in filas.items():
        for c in range(col_denom, ultima + 1):
            celda = ws.cell(r, c)
            if c in f:
                celda.value = f[c]
            if c == col_denom:
                celda.font = fuente_texto
            else:
                celda.font = fuente_datos
                if c >= primera:
                    celda.number_format = FORMATO_CIFRAS
                if c in derecha and celda.value != SOLO_RAMA:
                    celda.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)

    c_control, rotulos = ultima, (CONTROL_FILA_VI, CONTROL_FILA_TEMA, CONTROL_ERRORES, CONTROL_VACIAS)
    cols_control = []
    for salto, rotulo in zip(SEPARACION_CONTROL, rotulos):
        c_control += salto
        cols_control.append(c_control)
        celda = ws.cell(FILA_ENCABEZADOS, c_control, rotulo)
        celda.font = fuente_texto
        celda.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for r, (f_vi, f_tema) in control.items():
        for c, v in zip(cols_control[:2], (f_vi, f_tema)):
            if v is not None:
                ws.cell(r, c, v).font = fuente_datos
    errores = sum(1 for f in filas.values() for c, _, _ in columnas
                  if isinstance(f[c], float) and not _es_cifra(f[c]))
    for c, v in zip(cols_control[2:], (errores, len(vacias))):
        ws.cell(PRIMERA_FILA_PLANTILLA, c, v).font = fuente_datos
    for letra, ancho in ANCHOS_PLANTILLA.items():
        ws.column_dimensions[letra].width = ancho
    ws.freeze_panes = INMOVILIZAR_PLANTILLA
    ws.sheet_view.zoomScale = ZOOM_PLANTILLA

    notas = libro[HOJA_NOTAS] if HOJA_NOTAS in libro.sheetnames else libro.create_sheet(HOJA_NOTAS, 0)
    r = notas.max_row + 2 if notas.max_row > 1 or notas["A1"].value is not None else 1
    for texto in [t.format(hoja=nombre) for t in NOTA_PLANTILLA] + [f"   Aviso: {a}" for a in avisos]:
        notas.cell(row=r, column=1, value=texto)
        r += 1
    notas.column_dimensions["A"].width = ANCHO_NOTAS
    return {"hoja": ws, "filas": filas, "errores": errores, "vacias": len(vacias), "titulo": titulo,
            "avisos": avisos}



# =========================================================================== libro completo
def leer_cuadros_industria(carpeta, codigos, avisar=None):
    """({ID: Cuadro}, avisos) de los seis cuadros de HOJA_FUENTE: el 37 y el 31 leídos con los
    códigos del catálogo y los cuatro de temas con codigos_temas (temas solo por rama). Los
    archivos se localizan una vez; los de universo parcial se excluyen con aviso y tiene que
    quedar uno por cuadro (tce.exigir_uno_por_cuadro). `avisar(texto)`, si se da, recibe el
    nombre de cada archivo antes de leerlo (la lectura del 37 toma minutos)."""
    candidatos, avisos = tce.localizar_cuadros(carpeta, OrderedDict((c, tce.CUADROS[c]) for c in HOJA_FUENTE))
    propios = [_texto_codigo(e["codigo"]) for e in codigos]
    de_temas = codigos_temas(codigos)
    validos = OrderedDict()
    for cid, fuentes in candidatos.items():
        validos[cid] = []
        for fuente in fuentes:
            if avisar:
                avisar(f"{fuente.ruta.name} ({cid})")
            cuadro = tce.leer_cuadro(fuente, propios if cid in CON_AUXILIARES else de_temas)
            if cuadro.universo_parcial:
                avisos.append(f"{fuente!r}: se excluye, universo parcial ({'; '.join(cuadro.universo_parcial)}).")
                continue
            validos[cid].append(cuadro)
    tce.exigir_uno_por_cuadro(validos)
    return OrderedDict((cid, v[0]) for cid, v in validos.items()), avisos


def construir_libro(clave, codigos, cuadros, ws_referencia):
    """El libro completo de una industria en memoria: Notas, la Plantilla, las seis hojas Valores
    y las seis hojas Fuente, en el orden del libro manual de Gráfica, sin la hoja vacía «Sheet» que
    crea openpyxl. `cuadros`: {ID: Cuadro} de leer_cuadros_industria. Devuelve (libro, resultados de
    las hojas Valores por nombre, resultado de la Plantilla). Si algo no se puede decidir, levanta
    tce.ErrorTabulados y no devuelve nada."""
    nombre_plantilla(clave, codigos)                     # se detiene antes de escribir nada
    c37 = cuadros[CUADRO_VALORES_ABSOLUTOS]
    libro = Workbook()
    vacia = libro.active
    for cid in HOJA_FUENTE:
        escribir_fuente(libro, cuadros[cid])
    resultados = OrderedDict([(HOJA_VALORES_ABSOLUTOS, escribir_valores_absolutos(libro, c37, codigos))])
    resultados[HOJA_VALORES_INFORMALIDAD] = escribir_valores_informalidad(
        libro, cuadros[CUADRO_VALORES_INFORMALIDAD], codigos, c37)
    for cid, hoja in HOJAS_TEMA.items():
        resultados[hoja.nombre] = escribir_valores_tema(libro, cuadros[cid], codigos, c37)
    plantilla = escribir_plantilla(libro, clave, codigos, ws_referencia, resultados,
                                   denominaciones(c37, codigos))
    libro.remove(vacia)
    return libro, resultados, plantilla
