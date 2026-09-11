# -*- coding: utf-8 -*-
"""
COMPARATIVOS — hoja de comparación de cinco conceptos
======================================================
Crea la hoja "Comparativos" dentro del Excel que arma
motores/mip_por_industria.py, junto con las Chartsheets Gvbpinsumos y Gvbpvab.

ALCANCE ACTUAL: SOLO EL BLOQUE B
---------------------------------
El prompt 02_Graficas_Excel.md especifica DOS bloques:

    A. Origen de los insumos (Insumos nacionales / Insumos importados)  -> PENDIENTE
    B. Componentes del valor de la producción (Insumos totales / VAB)   -> implementado

Aquí se implementa únicamente el bloque B, que es el único validado contra
prompts/referencias/Componentes_VBP_Cerv.xlsx. El bloque A necesita las
matrices Doméstica e Importada y todavía no se ha verificado contra ninguna
referencia numérica, así que sus filas se dejan reservadas y vacías para que
al implementarlo no se recorra nada.

MÉTODO DEL BLOQUE B (validado sep 2026)
----------------------------------------
Mismo criterio que la hoja VAB: valores ORIGINALES de la MIP, SIN ajuste de
comercio, porcentajes sobre VBP = Insumos + VAB. Los agregados suman los
valores ABSOLUTOS de sus sectores y el porcentaje se calcula al final; nunca
se promedian porcentajes.

Validación con Elaboración de cerveza (312120) contra la referencia:
    Industrias manufactureras  69.7 / 30.3   coincide
    Economía nacional          45.1 / 54.9   coincide
    Elaboración de cerveza     44.8 / 55.2   coincide
    Comercios                  21.6 / 78.4   coincide
    Servicios                  28.2 / 71.8   referencia 28.1 / 71.9

La décima de Servicios se aceptó como diferencia de redondeo: este programa
suma absolutos y redondea al final, que es la regla del proyecto.

AGRUPACIONES SCIAN (pendiente 9.3 de PLAN_EQUIPO.md)
-----------------------------------------------------
La MIP18 publica algunos grupos de sectores bajo el primer código del grupo:
las manufacturas completas están en la columna "31" (no "31-33") y transportes
en "48" (no "48-49"). Los códigos de abajo son los que la MIP publica
realmente, no los rangos del catálogo SCIAN. Estas agrupaciones se documentan
en la hoja Validacion, como pide el pendiente 9.3.
"""

from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList

import mip_por_industria as motor


# ------------------- agrupaciones (pendiente 9.3) -------------------

SECTOR_MANUFACTURERAS = ["31"]
SECTORES_COMERCIOS = ["43", "46"]
# Servicios: incluye electricidad/agua/gas (22) y transportes (48);
# NO incluye gobierno (93).
SECTORES_SERVICIOS = ["22", "48", "51", "52", "53", "54", "55",
                      "56", "61", "62", "71", "72", "81"]

# Texto que se documenta en Validacion (pendiente 9.3)
DOC_AGRUPACIONES = (
    "Industrias manufactureras = sector 31 (la MIP18 publica 31-33 completo en "
    "esa columna); Economía nacional = suma de todos los sectores publicados; "
    "Servicios = 22, 48, 51, 52, 53, 54, 55, 56, 61, 62, 71, 72 y 81 (sin "
    "gobierno 93); Comercios = 43 y 46. Validadas contra "
    "Componentes_VBP_Cerv.xlsx: 4 de 5 filas coinciden exactamente y Servicios "
    "difiere 0.1 por redondeo."
)


# ------------------- estructura fija de la hoja (prompt 02) -------------------

NOMBRE_HOJA = "Comparativos"
HOJA_PREVIA = "VAB"                 # la hoja va justo después de VAB
CHART_INSUMOS = "Gvbpinsumos"
CHART_VAB = "Gvbpvab"

FILA_BLOQUE_A = 3                   # A3: título del bloque A (reservado)
FILA_BLOQUE_B = 11                  # A11: título del bloque B
FILA_HDR_B = 12                     # A12: encabezados
FILA_INI_B = 13                     # A13..A17: los cinco conceptos

# Paleta. PENDIENTE P-5 del prompt 02: no está decidido si en los PNG manda la
# paleta morada del programa (#7030A0 / #D0ACBB) o la de la maqueta de la
# responsable (azul claro / durazno). Aquí se usa la de la maqueta porque es
# la del archivo de referencia del bloque B. Si el equipo decide lo contrario,
# se cambian estas dos constantes y nada más.
COLOR_INSUMOS = "BDD7EE"            # azul claro (maqueta)
COLOR_VAB = "F8CBAD"                # durazno (maqueta)


# ------------------- cálculo -------------------

def _insumos_y_vab(codigo, nivel):
    """Insumos totales y VAB de una columna de la MIP (valores originales).

    Usa las mismas funciones que la hoja VAB: denominador() para los insumos
    y filas_va() para el valor agregado bruto.
    """
    total = motor.matrices(nivel)[0]
    insumos = total.denominador(codigo)
    vab = motor.filas_va(total, codigo)["VAB"]
    return insumos, vab


def _sumar(codigos, nivel="Sector"):
    """Suma los absolutos de varios códigos. Devuelve (insumos, vab, faltantes)."""
    insumos = vab = 0.0
    faltantes = []
    for cod in codigos:
        try:
            i, v = _insumos_y_vab(cod, nivel)
            if i is None or v is None:
                faltantes.append(cod)
                continue
            insumos += i
            vab += v
        except Exception:
            faltantes.append(cod)
    return insumos, vab, faltantes


def _sectores_publicados():
    """Códigos de sector que la MIP publica realmente (detección dinámica)."""
    total = motor.matrices("Sector")[0]
    codigos = getattr(total, "col_by_code", None) or {}
    return sorted(codigos.keys())


def calcular_bloque_b(unidades, industria_nombre):
    """Las cinco filas del bloque B, en el orden fijo del prompt.

    unidades: la lista que arma build_industria (cada una con 'cod' y 'nivel').
    Devuelve ([(concepto, insumos_pct, vab_pct), ...], avisos).
    Un concepto que no se pueda calcular devuelve None, NO 0: la regla del
    prompt es dejar la celda vacía.
    """
    avisos = []

    def agregado(nombre, codigos, nivel="Sector"):
        if not codigos:
            avisos.append(f"Comparativos — {nombre}: sin códigos que sumar")
            return (nombre, None, None)
        insumos, vab, faltantes = _sumar(codigos, nivel)
        if faltantes:
            avisos.append(f"Comparativos — {nombre}: no se encontraron en la "
                          f"MIP los códigos {', '.join(faltantes)}")
        vbp = insumos + vab
        if not vbp:
            avisos.append(f"Comparativos — {nombre}: VBP cero, celdas vacías")
            return (nombre, None, None)
        return (nombre, round(insumos / vbp * 100, 1), round(vab / vbp * 100, 1))

    # La industria procesada: suma de sus unidades SCIAN, en su propio nivel.
    ins_ind = vab_ind = 0.0
    hubo_industria = False
    for u in unidades:
        try:
            i, v = _insumos_y_vab(u["cod"], u["nivel"])
            ins_ind += i or 0.0
            vab_ind += v or 0.0
            hubo_industria = True
        except Exception as e:
            avisos.append(f"Comparativos — industria {u.get('cod')}: {e}")
    vbp_ind = ins_ind + vab_ind
    if hubo_industria and vbp_ind:
        fila_industria = (industria_nombre,
                          round(ins_ind / vbp_ind * 100, 1),
                          round(vab_ind / vbp_ind * 100, 1))
    else:
        fila_industria = (industria_nombre, None, None)

    # Orden fijo del prompt: manufactureras, economía nacional, la industria,
    # servicios, comercios.
    return [
        agregado("Industrias manufactureras", SECTOR_MANUFACTURERAS),
        agregado("Economía nacional", _sectores_publicados()),
        fila_industria,
        agregado("Servicios", SECTORES_SERVICIOS),
        agregado("Comercios", SECTORES_COMERCIOS),
    ], avisos


# ------------------- hoja -------------------

def hoja_comparativos(ws, filas):
    """Escribe el bloque B en las celdas fijas del prompt y reserva el A.

    Devuelve (fila_inicial, fila_final) de los cinco conceptos.
    """
    motor._celda(ws, 1, 1, "Comparativos — cinco conceptos", bold=True)

    # Bloque A: reservado, todavía no implementado. Se deja el hueco para que
    # al agregarlo el bloque B no se recorra.
    motor._celda(ws, FILA_BLOQUE_A, 1,
                 "A. Origen de los insumos (porcentaje de los insumos totales) "
                 "— PENDIENTE: bloque no implementado en esta versión",
                 align="titulo")

    # Bloque B
    motor._celda(ws, FILA_BLOQUE_B, 1,
                 "B. Componentes del valor de la producción (porcentaje del VBP)",
                 bold=True)
    for col, texto in enumerate(
            ["Concepto", "Insumos totales", "Valor agregado bruto"], 1):
        motor._celda(ws, FILA_HDR_B, col, texto, header=True)

    r = FILA_INI_B
    for nombre, p_ins, p_vab in filas:
        motor._celda(ws, r, 1, nombre)
        # celda vacía (None), nunca 0, cuando el agregado no se pudo calcular
        motor._celda(ws, r, 2, p_ins, num=motor.FMT_PCT, align="r")
        motor._celda(ws, r, 3, p_vab, num=motor.FMT_PCT, align="r")
        r += 1
    fin = r - 1

    motor._celda(ws, fin + 2, 1,
                 "Valores originales de la MIP, sin ajuste de comercio. "
                 "Porcentajes sobre VBP = Insumos + VAB; cada fila suma 100.0. "
                 "Agrupaciones SCIAN documentadas en Validacion.",
                 align="titulo")

    motor._anchos_auto(ws, [30, 20, 24])
    return FILA_INI_B, fin


# ------------------- gráficas -------------------

def _columnas_verticales():
    """Columnas verticales: sin título, sin leyenda, eje de valores oculto,
    etiquetas de valor con un decimal, Arial. Formato tomado de la referencia
    del bloque B (gapWidth 35, overlap -27)."""
    ch = BarChart()
    ch.type = "col"
    ch.title = None
    ch.legend = None
    ch.y_axis.delete = True             # eje de valores oculto
    ch.y_axis.majorGridlines = None
    ch.x_axis.delete = False
    ch.x_axis.txPr = motor._texto_arial12()
    ch.gapWidth = 35
    ch.overlap = -27
    ch.dataLabels = DataLabelList(showVal=True, showSerName=False,
                                  showCatName=False, showLegendKey=False,
                                  showPercent=False, showBubbleSize=False,
                                  numFmt="0.0")
    ch.dataLabels.txPr = motor._texto_arial12()
    return ch


def agregar_comparativos(wb, unidades, industria_nombre):
    """Punto de entrada. Crea la hoja Comparativos y sus dos Chartsheets.

    Devuelve (descripciones, avisos) para documentarlos en Validacion.
    """
    filas, avisos = calcular_bloque_b(unidades, industria_nombre)

    ws = wb.create_sheet(NOMBRE_HOJA, wb.sheetnames.index(HOJA_PREVIA) + 1)
    r0, r1 = hoja_comparativos(ws, filas)

    descripciones = []
    previa = NOMBRE_HOJA
    # columna B = Insumos totales, columna C = Valor agregado bruto
    for col, nombre_chart, color, etiqueta in (
            (2, CHART_INSUMOS, COLOR_INSUMOS, "Insumos totales"),
            (3, CHART_VAB, COLOR_VAB, "Valor agregado bruto")):
        ch = _columnas_verticales()
        ch.add_data(Reference(ws, min_col=col, min_row=r0, max_row=r1),
                    titles_from_data=False)
        ch.set_categories(Reference(ws, min_col=1, min_row=r0, max_row=r1))
        motor._serie_sin_borde(ch.series[0], color)
        motor._chartsheet_tras(wb, nombre_chart, previa, ch)
        previa = nombre_chart
        letra = "B" if col == 2 else "C"
        descripciones.append(
            f"{nombre_chart} <- {NOMBRE_HOJA}!{letra}{r0}:{letra}{r1} "
            f"({etiqueta}, 5 conceptos)")

    avisos.append("AVISO: Comparativos bloque A (origen de los insumos) no "
                  "está implementado; sus filas quedan reservadas y vacías.")
    return descripciones, avisos
