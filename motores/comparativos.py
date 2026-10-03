# -*- coding: utf-8 -*-
"""
COMPARATIVOS — hoja de comparación de cinco conceptos
======================================================
Crea la hoja "Comparativos" dentro del Excel que arma
motores/mip_por_industria.py, junto con sus tres Chartsheets: Gorigencomp
(bloque A, barras apiladas) y Gvbpinsumos y Gvbpvab (bloque B, columnas).

ALCANCE ACTUAL: BLOQUES A Y B IMPLEMENTADOS
--------------------------------------------
El prompt 02_Graficas_Excel.md especifica DOS bloques:

    A. Origen de los insumos (Insumos nacionales / Insumos importados)  -> implementado
    B. Componentes del valor de la producción (Insumos totales / VAB)   -> implementado

Ambos bloques están implementados y validados con las referencias vigentes
del proyecto. El bloque A usa valores originales de la MIP para los cuatro
referentes y valores ajustados sin comercio para la industria analizada.
El bloque B usa valores originales de la MIP, sin ajuste de comercio.
En ambos casos los agregados suman valores absolutos y calculan el
porcentaje al final; nunca se promedian porcentajes.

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
    Servicios                  28.1 / 71.9   coincide

La diferencia de 0.1 que antes tenía Servicios no era redondeo: venía de la
agrupación (incluía el sector 22 y excluía el 93). Corregida en sep 2026.

AGRUPACIONES SCIAN (PLAN_EQUIPO.md 9.3, resuelto; confirmadas por la auditoría 9.15)
-------------------------------------------------------------------------------------
La MIP18 publica algunos grupos de sectores bajo el primer código del grupo:
las manufacturas completas están en la columna "31" (no "31-33") y transportes
en "48" (no "48-49"). Los códigos de abajo son los que la MIP publica
realmente, no los rangos del catálogo SCIAN. Estas agrupaciones se documentan
en la hoja Validacion, con los códigos sumados en cada fila (sección 3b).
"""

from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.legend import Legend

import mip_por_industria as motor


# ------------------- agrupaciones (PLAN_EQUIPO 9.3) -------------------

SECTOR_MANUFACTURERAS = ["31"]
SECTORES_COMERCIOS = ["43", "46"]
# Servicios = actividades terciarias sin comercio: transportes (48, que la
# MIP publica como 48-49), 51 a 81 y gobierno (93). NO incluye el 22, que
# es actividad secundaria. Validado sep 2026: Bloque A 77.4/22.6 (maqueta)
# y Bloque B 28.1/71.9 (Componentes_VBP_Cerv.xlsx).
SECTORES_SERVICIOS = ["48", "51", "52", "53", "54", "55", "56",
                      "61", "62", "71", "72", "81", "93"]

# Texto que se documenta en Validacion (PLAN_EQUIPO 9.3)
DOC_AGRUPACIONES = (
    "Industrias manufactureras = sector 31 (la MIP18 publica 31-33 completo en "
    "esa columna); Economía nacional = suma de todos los sectores publicados; "
    "Servicios = 48, 51, 52, 53, 54, 55, 56, 61, 62, 71, 72, 81 y 93 "
    "(actividades terciarias sin comercio; sin el 22, que es secundaria); "
    "Comercios = 43 y 46. Agrupaciones fijadas en sep 2026: con ellas la "
    "industria de cerveza (312120) reprodujo 5 de 5 filas de la referencia "
    "Componentes_VBP_Cerv.xlsx y la auditoría independiente (PLAN_EQUIPO 9.15) "
    "lo confirmó. Es una validación de referencia, no una prueba de esta corrida."
)


# ------------------- estructura fija de la hoja (prompt 02) -------------------

NOMBRE_HOJA = "Comparativos"
HOJA_PREVIA = "VAB"                 # la hoja va justo después de VAB
CHART_INSUMOS = "Gvbpinsumos"
CHART_VAB = "Gvbpvab"
CHART_ORIGEN_A = "Gorigencomp"
HOJA_DATOS_A = "DatosGorigencomp"

FILA_BLOQUE_A = 3                   # A3: título del bloque A
FILA_HDR_A = 4                      # A4: encabezados
FILA_INI_A = 5                      # A5..A9: los cinco conceptos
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
# PNG para el Word (02_Graficas_Excel.md): nombre fijo, 200 ppp, fondo
# blanco, sin título ni fuente (los pone el Word).
CARPETA_PNG = "graficas"
ARCHIVO_PNG_A = "origen_comparativo.png"
DPI_PNG = 200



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


def calcular_bloque_b(unidades, industria_nombre, absolutos=None):
    """Las cinco filas del bloque B, en el orden fijo del prompt.

    unidades: la lista que arma build_industria (cada una con 'cod' y 'nivel').
    Devuelve ([(concepto, insumos_pct, vab_pct), ...], avisos).
    Un concepto que no se pueda calcular devuelve None, NO 0: la regla del
    prompt es dejar la celda vacía.
    absolutos (opcional): dict que se llena con {concepto: {"B": (insumos, vab)}},
    los millones de pesos de los que salen los porcentajes, para que Validacion
    permita reproducirlos a mano. No cambia ningún cálculo.
    """
    avisos = []
    if absolutos is None:
        absolutos = {}

    def agregado(nombre, codigos, nivel="Sector"):
        if not codigos:
            avisos.append(f"Comparativos — {nombre}: sin códigos que sumar")
            return (nombre, None, None)
        insumos, vab, faltantes = _sumar(codigos, nivel)
        if faltantes:
            # Misma regla que el bloque A (PLAN_EQUIPO 5.2): si falta un código
            # del grupo, la fila queda VACÍA. Una suma parcial daría una cifra
            # que parece válida (cierra en 100) y no lo es.
            avisos.append(f"Comparativos — {nombre}: no se encontraron en la "
                          f"MIP los códigos {', '.join(faltantes)}; celdas vacías")
            return (nombre, None, None)
        vbp = insumos + vab
        if not vbp:
            avisos.append(f"Comparativos — {nombre}: VBP cero, celdas vacías")
            return (nombre, None, None)
        absolutos.setdefault(nombre, {})["B"] = (insumos, vab)
        return (nombre, round(insumos / vbp * 100, 1), round(vab / vbp * 100, 1))

    # La industria procesada: suma de sus unidades SCIAN, en su propio nivel.
    # Si a una unidad le falta el dato, la fila queda vacía: no se suma 0 ni se
    # reporta la industria con solo una parte de sus unidades.
    ins_ind = vab_ind = 0.0
    hubo_industria = bool(unidades)
    for u in unidades:
        try:
            i, v = _insumos_y_vab(u["cod"], u["nivel"])
        except Exception as e:
            avisos.append(f"Comparativos — industria {u.get('cod')}: {e}; celdas vacías")
            hubo_industria = False
            continue
        if i is None or v is None:
            avisos.append(f"Comparativos — industria {u.get('cod')}: sin insumos "
                          f"o sin VAB en la MIP; celdas vacías")
            hubo_industria = False
            continue
        ins_ind += i
        vab_ind += v
    vbp_ind = ins_ind + vab_ind
    if hubo_industria and vbp_ind:
        absolutos.setdefault(industria_nombre, {})["B"] = (ins_ind, vab_ind)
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

# ------------------- cálculo del bloque A -------------------

def _origen_original(codigo, nivel="Sector"):
    """Insumos ORIGINALES (sin ajuste de comercio) de una columna de la MIP
    en las tres matrices: (total, domestica, importada).

    Usa denominador(), la misma función con la que calcular_unidad() obtiene
    den0, den_d0 y den_i0 para la hoja Origen.
    """
    total, domestica, importada = motor.matrices(nivel)
    return (total.denominador(codigo),
            domestica.denominador(codigo),
            importada.denominador(codigo))


def _fila_origen(nombre, total, nacional, importado, avisos):
    """Absolutos -> (concepto, nacional %, importado %), un decimal.

    Controles: Nacional + Importado debe cuadrar con el Total y la fila
    debe cerrar en 100.0; si no, se registra un aviso.
    """
    if not total:
        avisos.append(f"Comparativos A — {nombre}: total cero, celdas vacías")
        return (nombre, None, None)
    if abs(nacional + importado - total) > 0.01:
        avisos.append(f"Comparativos A — {nombre}: Nacional + Importado "
                      f"({nacional + importado:,.3f}) no cuadra con el "
                      f"Total ({total:,.3f})")
    p_nac = motor.pct(nacional, total)
    p_imp = motor.pct(importado, total)
    if round(p_nac + p_imp, 1) != 100.0:
        avisos.append(f"Comparativos A — {nombre}: {p_nac} + {p_imp} "
                      f"no suma 100.0 (redondeo)")
    return (nombre, p_nac, p_imp)


def calcular_bloque_a(unidades, industria_nombre, absolutos=None):
    """Las cinco filas del bloque A, en el orden fijo del prompt.

    Metodología (validada sep 2026 contra la maqueta de cerveza y
    ratificada por la tutora):
      - Referentes (manufactureras, economía nacional, servicios y
        comercios): insumos ORIGINALES de la MIP, sin ajuste de comercio.
      - Industria analizada: insumos AJUSTADOS sin comercio, los mismos de
        la hoja Origen (u["origen"]: gen, dom, imp), sumando sus unidades.
    En todos los casos se suman absolutos y el porcentaje se calcula al final.

    Devuelve ([(concepto, nacional_pct, importado_pct), ...], avisos).
    Si falta un código de un agregado, la fila queda en None (celda vacía),
    nunca con una suma parcial.
    absolutos (opcional): dict que se llena con {concepto: {"A": (total,
    nacional, importado), "codigos": [...]}}, los millones de pesos de cada fila
    y los códigos SCIAN sumados, para Validacion.
    No cambia ningún cálculo.
    """
    avisos = []
    if absolutos is None:
        absolutos = {}

    def agregado(nombre, codigos, nivel="Sector"):
        if not codigos:
            avisos.append(f"Comparativos A — {nombre}: sin códigos que sumar")
            return (nombre, None, None)
        total = nacional = importado = 0.0
        faltantes = []
        for cod in codigos:
            try:
                t, d, i = _origen_original(cod, nivel)
            except Exception:
                faltantes.append(cod)
                continue
            if t is None or d is None or i is None:
                faltantes.append(cod)
                continue
            total += t
            nacional += d
            importado += i
        if faltantes:
            avisos.append(f"Comparativos A — {nombre}: no se encontraron en la "
                          f"MIP los códigos {', '.join(faltantes)}; celdas vacías")
            return (nombre, None, None)
        fila = _fila_origen(nombre, total, nacional, importado, avisos)
        if fila[1] is not None:
            absolutos.setdefault(nombre, {})["A"] = (total, nacional, importado)
            absolutos[nombre]["codigos"] = list(codigos)
        return fila

    # Industria analizada: ajustados sin comercio, igual que la hoja Origen
    if unidades:
        tot_ind = sum(u["origen"]["gen"] for u in unidades)
        nac_ind = sum(u["origen"]["dom"] for u in unidades)
        imp_ind = sum(u["origen"]["imp"] for u in unidades)
        fila_industria = _fila_origen(industria_nombre, tot_ind, nac_ind, imp_ind, avisos)
        if fila_industria[1] is not None:
            absolutos.setdefault(industria_nombre, {})["A"] = (tot_ind, nac_ind, imp_ind)
            absolutos[industria_nombre]["codigos"] = [u["cod"] for u in unidades]
    else:
        avisos.append("Comparativos A — industria: sin unidades calculadas")
        fila_industria = (industria_nombre, None, None)

    # Orden fijo del prompt (la gráfica se ordena aparte)
    return [
        agregado("Industrias manufactureras", SECTOR_MANUFACTURERAS),
        agregado("Economía nacional", _sectores_publicados()),
        fila_industria,
        agregado("Servicios", SECTORES_SERVICIOS),
        agregado("Comercios", SECTORES_COMERCIOS),
    ], avisos
# ------------------- hoja -------------------

# Fila de la industria dentro de cada bloque: la tercera, por el orden fijo del
# prompt 02 (manufactureras, economía nacional, LA INDUSTRIA, servicios, comercios).
FILA_INDUSTRIA = 2
ENCABEZADO_COMPARACION = "Comparación con la industria"


def comparacion_con_industria(filas, idx):
    """Columna D "Comparación con la industria" (PLAN_EQUIPO 5.4, tarea E1).

    En cada fila de agregado: "mayor", "menor" o "igual" según si LA INDUSTRIA
    es mayor, menor o igual que ese agregado en la columna idx de la tupla
    (1 = Insumos nacionales en el bloque A; 2 = Valor agregado bruto en el B).
    Se comparan los valores a un decimal, tal como quedan escritos en la hoja,
    que es lo que lee el Word para sus oraciones "mayor a … y menor a …" de las
    secciones 4 y 5. La fila de la industria y cualquier fila sin valor quedan
    vacías (None), nunca con una comparación inventada.
    Cerveza 312120: A y B dan "mayor" frente a manufactureras y economía
    nacional y "menor" frente a servicios y comercios, como en la maqueta.
    Lectura económica: A, si la industria está más o menos integrada a
    proveedores nacionales que cada agregado; B, si genera más o menos valor
    agregado por peso producido."""
    ind = filas[FILA_INDUSTRIA][idx] if len(filas) > FILA_INDUSTRIA else None
    salida = []
    for k, fila in enumerate(filas):
        v = fila[idx]
        if k == FILA_INDUSTRIA or ind is None or v is None:
            salida.append(None)
        elif ind > v:
            salida.append("mayor")
        elif ind < v:
            salida.append("menor")
        else:
            salida.append("igual")
    return salida


def _escribir_bloque(ws, fila_titulo, titulo, encabezados, fila_ini, filas,
                     comparaciones=None):
    """Título, encabezados y las cinco filas de un bloque; con `comparaciones`
    (lista paralela a `filas`), además la columna D "Comparación con la
    industria" (PLAN_EQUIPO 5.4).

    Devuelve (fila_inicial, fila_final) de los cinco conceptos.
    """
    motor._celda(ws, fila_titulo, 1, titulo, bold=True)
    if comparaciones is not None:
        encabezados = list(encabezados) + [ENCABEZADO_COMPARACION]
    for col, texto in enumerate(encabezados, 1):
        motor._celda(ws, fila_titulo + 1, col, texto, header=True)
    r = fila_ini
    for k, (nombre, p1, p2) in enumerate(filas):
        motor._celda(ws, r, 1, nombre)
        # celda vacía (None), nunca 0, cuando el agregado no se pudo calcular
        motor._celda(ws, r, 2, p1, num=motor.FMT_PCT, align="r")
        motor._celda(ws, r, 3, p2, num=motor.FMT_PCT, align="r")
        if comparaciones is not None:
            motor._celda(ws, r, 4, comparaciones[k])
        r += 1
    return fila_ini, r - 1


def hoja_comparativos(ws, filas_a, filas_b):
    """Escribe los bloques A y B en las celdas fijas del prompt.

    Devuelve ((ini_a, fin_a), (ini_b, fin_b)).
    """
    motor._celda(ws, 1, 1, "Comparativos — cinco conceptos", bold=True)

    rango_a = _escribir_bloque(
        ws, FILA_BLOQUE_A,
        "A. Origen de los insumos (porcentaje de los insumos totales)",
        ["Concepto", "Insumos nacionales", "Insumos importados"],
        FILA_INI_A, filas_a, comparacion_con_industria(filas_a, 1))

    rango_b = _escribir_bloque(
        ws, FILA_BLOQUE_B,
        "B. Componentes del valor de la producción (porcentaje del VBP)",
        ["Concepto", "Insumos totales", "Valor agregado bruto"],
        FILA_INI_B, filas_b, comparacion_con_industria(filas_b, 2))

    fin = rango_b[1]
    motor._celda(ws, fin + 2, 1,
                 "Bloque A: los cuatro referentes usan valores originales de la "
                 "MIP; la industria usa insumos sin comercio (igual que la hoja "
                 "Origen). Cada fila calculada suma 100.0.",
                 align="titulo")
    motor._celda(ws, fin + 3, 1,
                 "Bloque B: valores originales de la MIP, sin ajuste de comercio. "
                 "Porcentajes sobre VBP = Insumos + VAB; cada fila suma 100.0.",
                 align="titulo")
    motor._celda(ws, fin + 4, 1,
                 "Agrupaciones SCIAN documentadas en Validacion.",
                 align="titulo")

    motor._anchos_auto(ws, [30, 20, 24, 30])
    return rango_a, rango_b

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


def _barras_apiladas():
    """Barras horizontales apiladas al 100 % para el bloque A: sin título,
    eje de valores oculto, etiquetas con un decimal y leyenda abajo."""
    ch = BarChart()
    ch.type = "bar"
    ch.grouping = "stacked"
    ch.overlap = 100
    ch.gapWidth = 40
    ch.title = None
    ch.y_axis.delete = True
    ch.y_axis.majorGridlines = None
    # Cada barra suma 100: el eje va de 0 a 100 para que las barras lleguen al
    # borde derecho (con el máximo automático Excel dejaba un hueco, sep 2026).
    ch.y_axis.scaling.min = 0
    ch.y_axis.scaling.max = 100
    ch.x_axis.delete = False
    ch.x_axis.txPr = motor._texto_arial12()
    ch.x_axis.scaling.orientation = "maxMin"     # la mayor arriba
    ch.dataLabels = DataLabelList(showVal=True, showSerName=False,
                                  showCatName=False, showLegendKey=False,
                                  showPercent=False, showBubbleSize=False,
                                  numFmt="0.0")
    ch.dataLabels.txPr = motor._texto_arial12()
    ch.legend = Legend()
    ch.legend.position = "b"
    ch.legend.overlay = False
    ch.legend.layout = None
    ch.legend.txPr = motor._texto_arial12()
    return ch


def _chart_bloque_a(wb, filas):
    """Chartsheet del bloque A desde una hoja auxiliar OCULTA con los mismos
    datos de la hoja, ordenados de mayor a menor % nacional (como la maqueta).
    La hoja Comparativos no se toca. Devuelve cuántos conceptos se graficaron."""
    datos = sorted([f for f in filas if f[1] is not None and f[2] is not None],
                   key=lambda f: -f[1])
    if not datos:
        return None
    aux = wb.create_sheet(HOJA_DATOS_A)
    aux.sheet_state = "hidden"
    aux.cell(1, 1, "Concepto")
    aux.cell(1, 2, "Insumos nacionales")
    aux.cell(1, 3, "Insumos importados")
    for i, (nombre, nac, imp) in enumerate(datos, 2):
        aux.cell(i, 1, nombre)
        aux.cell(i, 2, nac).number_format = "0.0"
        aux.cell(i, 3, imp).number_format = "0.0"
    fin = len(datos) + 1
    ch = _barras_apiladas()
    ch.add_data(Reference(aux, min_col=2, max_col=3, min_row=1, max_row=fin),
                titles_from_data=True)
    ch.set_categories(Reference(aux, min_col=1, min_row=2, max_row=fin))
    motor._serie_sin_borde(ch.series[0], COLOR_INSUMOS)
    motor._serie_sin_borde(ch.series[1], COLOR_VAB)
    motor._chartsheet_tras(wb, CHART_ORIGEN_A, NOMBRE_HOJA, ch)
    return len(datos)

def agregar_comparativos(wb, unidades, industria_nombre, carpeta_png=None,
                         absolutos=None):
    """Punto de entrada. Crea la hoja Comparativos y sus tres Chartsheets
    (Gorigencomp, Gvbpinsumos y Gvbpvab).

    Devuelve (descripciones, avisos) para documentarlos en Validacion.
    absolutos (opcional): dict que se llena con las cifras en millones de pesos
    de cada fila (ver calcular_bloque_a y calcular_bloque_b).
    """
    filas_a, avisos = calcular_bloque_a(unidades, industria_nombre, absolutos)
    filas_b, avisos_b = calcular_bloque_b(unidades, industria_nombre, absolutos)
    avisos += avisos_b

    ws = wb.create_sheet(NOMBRE_HOJA, wb.sheetnames.index(HOJA_PREVIA) + 1)
    rango_a, (r0, r1) = hoja_comparativos(ws, filas_a, filas_b)

    descripciones = []
    previa = NOMBRE_HOJA
    if _chart_bloque_a(wb, filas_a):
        descripciones.append(
            f"{CHART_ORIGEN_A} <- {HOJA_DATOS_A} (oculta; copia de "
            f"{NOMBRE_HOJA}!A{rango_a[0]}:C{rango_a[1]}, filas completas, ordenadas "
            f"de mayor a menor % nacional)")
        previa = CHART_ORIGEN_A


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

    if carpeta_png is not None:
        ruta_png, aviso_png = png_origen_comparativo(filas_a, carpeta_png)
        if aviso_png:
            avisos.append(aviso_png)
        else:
            descripciones.append(
                f"{ARCHIVO_PNG_A} <- {NOMBRE_HOJA}!A{rango_a[0]}:C{rango_a[1]} "
                f"(bloque A, barras apiladas al 100 %, mayor arriba)")
       
    return descripciones, avisos

# ------------------- PNG del bloque A para el Word -------------------

def png_origen_comparativo(filas, carpeta):
    """Barras apiladas horizontales del bloque A -> graficas/origen_comparativo.png.

    Mismos datos que la hoja: no se recalcula nada. Las filas incompletas
    (celda vacía) no se dibujan y las barras van de mayor a menor
    participación nacional, como la maqueta. Devuelve (ruta, aviso).
    """
    datos = sorted([f for f in filas if f[1] is not None and f[2] is not None],
                   key=lambda f: f[1])
    if not datos:
        return None, ("Comparativos A: ninguna fila completa; no se generó "
                      f"{ARCHIVO_PNG_A}")
    try:
        # Se reutiliza _plt() de graficas_png para que este PNG use la misma
        # fuente (Arial) que los demás; antes salía con la de matplotlib por
        # omisión. graficas_png no importa nada del proyecto: sin import circular.
        import graficas_png
        plt = graficas_png._plt()
    except Exception as e:
        return None, f"Comparativos A: no se pudo usar matplotlib ({e}); sin PNG"

    azul, durazno = "#" + COLOR_INSUMOS, "#" + COLOR_VAB
    fig, ax = plt.subplots(figsize=(9, 0.9 + 0.95 * len(datos)), dpi=DPI_PNG)
    y = list(range(len(datos)))
    nacionales = [f[1] for f in datos]
    importados = [f[2] for f in datos]
    ax.barh(y, nacionales, color=azul, height=0.72)
    ax.barh(y, importados, left=nacionales, color=durazno, height=0.72)
    for i, (n, m) in enumerate(zip(nacionales, importados)):
        if n > 6:                        # etiqueta solo si cabe dentro de la barra
            ax.text(n / 2, i, f"{n:.1f}", ha="center", va="center", fontsize=14)
        if m > 6:
            ax.text(n + m / 2, i, f"{m:.1f}", ha="center", va="center", fontsize=14)
    ax.set_yticks(y)
    ax.set_yticklabels([f[0] for f in datos], fontsize=14)
    ax.set_xlim(0, 100)
    ax.set_xticks([])
    ax.tick_params(axis="y", length=0)
    for s in ("top", "right", "bottom"):
        ax.spines[s].set_visible(False)
    ax.spines["left"].set_color("#BFBFBF")
    ax.legend(["Insumos nacionales", "Insumos importados"], loc="upper center",
              bbox_to_anchor=(0.5, -0.02), ncol=2, frameon=False, fontsize=13)

    from pathlib import Path
    destino = Path(carpeta) / CARPETA_PNG
    destino.mkdir(parents=True, exist_ok=True)
    ruta = destino / ARCHIVO_PNG_A
    fig.savefig(ruta, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return ruta, None
