# -*- coding: utf-8 -*-
"""
GRÁFICAS PNG DE CENSOS ECONÓMICOS PARA EL WORD
(prompt 05, "Estructura según la maqueta" y "Lo que se pide al EQUIPO EXCEL", punto 1;
PLAN_EQUIPO.md 9.25 b y 5.3)
==================================================================================
Este archivo NO se ejecuta solo: lo llama motores/generar_indicadores_SELECTOR.py
(procesar_industria) cuando los 12 Excel CE ya están escritos Y verificar_ce no
encontró errores. Con errores no se dibuja nada: una gráfica de cifras con errores
no debe llegar al Word.

QUÉ HACE
    Deja en Indicadores_CE/graficas/ los PNG que el Word inserta tal cual, doce siempre:
        ce01_tamano.png                 01 TablasCon100  columnas, 3 series, 6 estratos (sin Total)
        ce02_tecnologia.png             02 Hoja1         columnas, Total + 6 estratos
        ce03_ventas_internet.png        03 Hoja1         columnas, Total y 6 estratos (maqueta VF
                                                         de Calzado, p. 59; PROPUESTA del 2 nov
                                                         2026: el prompt 05, fila 4, dice "sin
                                                         Total", que era la maqueta anterior)
        ce04_financiamiento.png         04 Hoja1         columnas, Total + 6 estratos
        ce05_informales.png             05 Tabla         columnas, una por renglón (agregado y clases)
        ce06_tipos_tecnologia.png       06 Tablas        tabla, tecnologías × Total + 6 estratos
        ce07_fuentes_financiamiento.png 07 Tablas        tabla, fuentes × Total + 6 estratos
        ce08_ingresos_internet.png      08 Tablas        columnas, Total + 6 estratos
        ce09_sexo.png                   09 Tablas        barras horizontales, mujeres y hombres por renglón
        ce10_sexo_estrato.png           10 Final         columnas, mujeres y hombres, Total + 6 estratos
        ce11_discapacidad.png           11 Final         columnas, Total + 6 estratos
        ce12_informales_sexo.png        12 Final         barras horizontales, mujeres y hombres por bloque
    y, solo si la industria tiene dos o más unidades (C-A2, 22 oct 2026, pedido P-18 del
    Word para la página 3), un decimotercero:
        ce13_importancia_clases.png     01 Importancia_clases  barras horizontales agrupadas,
                                        unidades económicas, personal ocupado y producción
                                        bruta de cada clase (maqueta VF de Calzado, p. 3)
    Salvo 05, 09, 12 y 13, se grafica el PRIMER bloque de cada hoja, que es el agregado de
    la industria (prompt 05, "Nivel de detalle").
    Las gráficas de columnas por estrato de la industria (02, 03, 04, 08, 10 y 11) llevan
    bajo el eje la fila de tamaños (Micros, Pequeñas, Medianas, Grandes; GRUPOS), como el
    01 y como las de cada unidad (prompt 05, C-4: "los dos a la vez"; maqueta VF p. 50 y 59).
    La barra Total no lleva tamaño.
    Si la hoja trae el estrato "0 a 10" en lugar de las tres micro (rasgo «micro solo en 0 a
    10» del motor, PLAN_EQUIPO 9.52 i), se dibujan Total, "0 a 10" y los tres estratos de 11
    personas o más, con un estrato por tamaño (STRATA_0A10, GRUPOS_0A10).
    Además, con dos o más unidades, un PNG de tamaño por unidad (piloto por clase de la
    maqueta VF de Calzado, p. 48 y 49; 2 nov 2026):
        ce01_tamano_<código>.png        01 TablasCon100  como ce01_tamano.png, para cada
                                        bloque del segundo en adelante (clase, rama o
                                        subsector); sin los estratos cuyas unidades
                                        económicas ABSOLUTAS (BaseCalcEstratos) son 0
    y, con el mismo criterio, un PNG por unidad de cada gráfica de columnas de POR_UNIDAD
    (VF p. 50 a 88), con la barra Total: ce03_ventas_internet_<código>.png, etc.
    Con el mismo criterio, una tabla por unidad de cada indicador de TABLAS_POR_UNIDAD
    (06 VF p. 54 a 58, 07 VF p. 69 a 73): ce06_tipos_tecnologia_<código>.png y
    ce07_fuentes_financiamiento_<código>.png, leídas de su bloque de la hoja Tablas (los
    bloques van lado a lado, uno por unidad).

    SOLO LEE las hojas finales ya escritas y verificadas: no calcula ni redondea nada.
    Cada cifra se busca por su rótulo (estrato, tecnología, fuente, encabezado), nunca
    por posición. Nunca se dibuja una cifra que la hoja no trae como 0:
      - celda con "—" (MARCAS_ESTATUS, no aplicable: estrato sin unidades económicas):
        sin barra y con "—" en lugar de la cifra, a una altura fija baja (ALTURA_RAYA),
        para que no se lea como un valor;
      - celda vacía (faltante, o sin universo): sin barra y sin cifra; el dato no se
        publica (nota del PR #118, pregunta 3). "n.d." ya no se usa aquí: significa
        confidencial. Con al menos una, el PNG lleva al pie NOTA_FALTANTE_GRAFICA
        (barras) o NOTA_BLANCO_TABLA (tablas 06 y 07);
      - si TODAS las celdas de un PNG están vacías, el PNG no se genera (gráfica
        bloqueada): se avisa en el resumen y el Word pone su [PENDIENTE]. Una gráfica
        vacía con nota no informa nada.

    Aspecto (medido en la maqueta, prompt 05): azul #156082 para una serie; en el 01,
    azul, naranja #E97132 y verde #196B24; en las de sexo, mujeres azul y hombres
    naranja, salvo el 09 (VF p. 77: mujeres naranja y hombres azul, renglones de mayor a
    menor % de mujeres; 15 dic 2026); una cifra con un decimal sobre cada barra; letra Arial; fondo blanco;
    200 ppp; sin título ni fuente dentro (los pone el Word). Cada PNG se dibuja al
    ancho de texto del Word (7.5" = 19.05 cm), así que el tamaño de letra de aquí es
    el que se imprime.
"""
import re
import textwrap
from pathlib import Path

from openpyxl import load_workbook

from generar_indicadores_SELECTOR import (MARCAS_ESTATUS, NOTA_BLANCO_TABLA,  # una sola definición
                                          NOTA_FALTANTE_GRAFICA)

CARPETA_PNG = "graficas"
DPI_PNG = 200
ANCHO = 7.5                     # pulgadas: ancho de texto del Word (19.05 cm)
TAM = 9                         # pt impresos
AZUL, NARANJA, VERDE = "#156082", "#E97132", "#196B24"
FUENTE = ["Arial", "Liberation Sans", "DejaVu Sans"]
NO_APLICABLE = MARCAS_ESTATUS["no_aplicable"]     # "—": estrato sin unidades económicas

STRATA = ["Hasta 2", "3 a 5", "De 6 a 10", "De 11 a 50", "De 51 a 250", "De 251 y más"]
TOTALES = {"Total", "Total de la actividad"}
GRUPOS = [("Micros", 3), ("Pequeñas", 1), ("Medianas", 1), ("Grandes", 1)]   # 01: 6 estratos en 4 tamaños
# Rasgo «micro solo en 0 a 10» (motor, sección 1-bis; PLAN_EQUIPO 9.52 i): si una tabla trae
# el estrato "0 a 10" en lugar de las tres micro, la gráfica dibuja Total, "0 a 10" y los
# tres estratos de 11 personas o más, con la fila de tamaños de un estrato por tamaño. Se
# decide por lo que trae la hoja (el renglón o la columna "0 a 10"), nunca por la industria.
ESTRATO_0A10 = "0 a 10"
MICRO = ("Hasta 2", "3 a 5", "De 6 a 10")
STRATA_0A10 = [ESTRATO_0A10] + STRATA[3:]
GRUPOS_0A10 = [("Micros", 1), ("Pequeñas", 1), ("Medianas", 1), ("Grandes", 1)]
ESTRATOS_TODOS = set(STRATA) | {ESTRATO_0A10}


def _orden(rotulos):
    """Estratos de una tabla en el orden de presentación: STRATA_0A10 si trae "0 a 10",
    STRATA en otro caso. `rotulos`: los estratos que trae (renglones o columnas)."""
    return STRATA_0A10 if ESTRATO_0A10 in rotulos else STRATA


def _grupos(orden):
    return GRUPOS_0A10 if orden == STRATA_0A10 else GRUPOS


def _con_0a10(orden, estratos):
    """Estratos por unidad cuando la tabla trae "0 a 10": `estratos` es la lista de
    estratos_con_ue (en STRATA); las tres micro se presentan como "0 a 10" si alguna de
    ellas tiene unidades económicas. Sin "0 a 10" en la tabla, `estratos` tal cual."""
    if orden != STRATA_0A10:
        return estratos
    return ([ESTRATO_0A10] if any(e in estratos for e in MICRO) else []) \
        + [e for e in estratos if e not in MICRO]

NOMBRES = {"01": "ce01_tamano.png", "02": "ce02_tecnologia.png", "03": "ce03_ventas_internet.png",
           "04": "ce04_financiamiento.png", "05": "ce05_informales.png",
           "06": "ce06_tipos_tecnologia.png", "07": "ce07_fuentes_financiamiento.png",
           "08": "ce08_ingresos_internet.png", "09": "ce09_sexo.png", "10": "ce10_sexo_estrato.png",
           "11": "ce11_discapacidad.png", "12": "ce12_informales_sexo.png",
           "13": "ce13_importancia_clases.png"}    # 13: solo con 2 o más unidades (C-A2)
HOJA_IMPORTANCIA = "Importancia_clases"            # hoja del Excel 01 que escribe E13
NOMBRE_01_UNIDAD = "ce01_tamano_{codigo}.png"     # un PNG de tamaño por unidad (VF p. 48 y 49)
# Columnas de las dos hojas del Excel 01 que lee el PNG por unidad, por el texto de su
# encabezado (renglón "Grupos"): porcentajes que se dibujan y absolutos que deciden qué
# estratos no tienen unidades económicas.
ENCAB_PCT_01 = ("Unidades económicas", "Personal ocupado", "Producción bruta")
ENCAB_ABS_01 = ("Total de Unidades económicas", "Personal ocupado total", "Producción bruta")
CODIGO_UNIDAD = re.compile(r"^(Clase|Rama|Subrama|Subsector|Sector)\s+(\d{2,6})\b")
# PNG por unidad de las gráficas de columnas (maqueta VF de Calzado, p. 50 a 88; 2 nov
# 2026). Por indicador: (hoja, columna del título del bloque, columna del tamaño, columna
# del estrato, columnas de valores, nombres de las series). Cada unidad lleva la barra
# Total, como la VF, y omite los estratos sin unidades económicas (regla del piloto).
# El PNG se llama como el de la industria más "_<código>" (ce03_ventas_internet_316211.png).
POR_UNIDAD = {
    "02": ("Hoja1", 1, 1, 2, (3,), ("",)),
    "03": ("Hoja1", 1, 1, 2, (3,), ("",)),
    "04": ("Hoja1", 1, 1, 2, (3,), ("",)),
    "08": ("Tablas", 4, 4, 5, (6,), ("",)),
    "10": ("Final", 1, 1, 2, (3, 4), ("Mujeres", "Hombres")),
    "11": ("Final", 1, 2, 3, (4,), ("",)),
}
TITULO_BLOQUE = re.compile(r"^(Clase|Rama|Subrama|Subsector|Sector|Suma)\b")
# Tablas por unidad (maqueta VF de Calzado, 06 p. 54 a 58 y 07 p. 69 a 73; 2 nov 2026):
# cada bloque de la hoja Tablas, del segundo en adelante, como la tabla de la industria y
# sin los estratos sin unidades económicas (regla del piloto). ce06_tipos_tecnologia_
# 316211.png, ce07_fuentes_financiamiento_316211.png, etc.
TABLAS_POR_UNIDAD = ("06", "07")


def _norm(v):
    return " ".join(str(v).split()) if v is not None else ""


def _num(v):
    return v if isinstance(v, (int, float)) and not isinstance(v, bool) else None


def _valor(v):
    """Lo que se dibuja de una celda de porcentaje de una hoja final: el número; la marca
    de no aplicable ("—") tal cual; None si la celda está vacía o trae otra cosa (faltante
    o sin universo: no se publica)."""
    if _num(v) is not None:
        return v
    return NO_APLICABLE if isinstance(v, str) and v.strip() == NO_APLICABLE else None


def _alto(v):
    """Altura de la barra: la cifra, o 0 (sin barra) si la celda no trae número."""
    return v if _num(v) is not None else 0


def _etiqueta(v):
    """Texto de la barra o de la celda de la tabla: la cifra con un decimal; "—" si el
    estrato no tiene unidades económicas; nada si falta el dato (no se publica)."""
    if _num(v) is not None:
        return f"{v:.1f}"
    return NO_APLICABLE if v == NO_APLICABLE else ""


ALTURA_RAYA = 0.09              # fracción del eje: la "—" va fija, un poco arriba del eje


def _pos_etiqueta(v, separacion, eje):
    """Posición de la etiqueta a lo largo del eje de valores: una cifra va al final de su
    barra (más `separacion`); la "—" va fija a ALTURA_RAYA del largo del eje (`eje`), no
    a la altura de las cifras, para que no se lea como un valor."""
    if v == NO_APLICABLE:
        return eje * ALTURA_RAYA
    return _alto(v) + separacion


class GraficaBloqueada(ValueError):
    """Ninguna celda del PNG trae cifra publicada: no se dibuja (el Word pone [PENDIENTE])."""


def _exigir_publicado(valores):
    """Detiene el dibujo si TODOS los valores faltan (None). Una cifra o una "—" bastan
    para dibujar: la "—" es un dato (el estrato no tiene unidades económicas)."""
    valores = list(valores)
    if valores and all(v is None for v in valores):
        raise GraficaBloqueada("bloqueada, ninguna cifra publicada (todas las celdas vacías); "
                               "no se dibuja una gráfica vacía y el Word pone [PENDIENTE]")


ALTO_NOTA = 0.22                # pulgadas al pie de la imagen para NOTA_FALTANTE_GRAFICA


def _acomodar(fig, valores):
    """tight_layout de una gráfica de barras. Si alguna barra no tiene dato publicado
    (None: faltante o sin universo), deja ALTO_NOTA al pie de la imagen y escribe ahí
    NOTA_FALTANTE_GRAFICA, en letra pequeña. La "—" no cuenta: se explica sola."""
    if not any(v is None for v in valores):
        fig.tight_layout()
        return
    alto = fig.get_figheight()
    fig.tight_layout(rect=(0, ALTO_NOTA / alto, 1, 1))
    fig.text(0.01, 0.04 / alto, NOTA_FALTANTE_GRAFICA, ha="left", va="bottom",
             fontsize=TAM - 2, color="#404040")


def _plt():
    import matplotlib
    matplotlib.use("Agg")
    matplotlib.rcParams["font.family"] = "sans-serif"
    matplotlib.rcParams["font.sans-serif"] = FUENTE + list(matplotlib.rcParams["font.sans-serif"])
    import matplotlib.pyplot as plt
    return plt


# ------------------------------------------------------------------ lectores
def _primer_bloque(ws, col_etq, cols, col_total=None):
    """{"Total": [...], "<estrato>": [...]} del PRIMER bloque de una hoja vertical:
    desde su primera fila Total hasta antes de la siguiente. col_total: columna donde
    está el rótulo del Total si no es col_etq (01: 'Total' en la A y estratos en la B)."""
    out, dentro = {}, False
    for r in range(1, ws.max_row + 1):
        e_tot = _norm(ws.cell(r, col_total or col_etq).value)
        e = _norm(ws.cell(r, col_etq).value)
        if e_tot in TOTALES:
            if dentro:
                break
            dentro = True
            out["Total"] = [_valor(ws.cell(r, c).value) for c in cols]
        elif dentro and e in ESTRATOS_TODOS:
            out[e] = [_valor(ws.cell(r, c).value) for c in cols]
    return out


def _bloques_01(ws, encabezados):
    """[(título, {estrato: (tamaño, [valores])})] de cada bloque de TablasCon100 o de
    BaseCalcEstratos (Excel 01), en el orden de la hoja. Cada bloque empieza en su
    renglón de encabezados (col A "Grupos"); el título es el renglón anterior. Las
    columnas se buscan por el texto del encabezado (la primera que empieza con cada
    texto, de izquierda a derecha); los estratos son los renglones con un rótulo de
    STRATA en la col B, y el tamaño (Micros, Pequeñas…) es su col A."""
    out, filas, cols = [], None, None
    for r in range(1, ws.max_row + 1):
        a, b = _norm(ws.cell(r, 1).value), _norm(ws.cell(r, 2).value)
        if a == "Grupos":
            cols = [_col_por_encabezado(ws, r, t) for t in encabezados]
            filas = {}
            out.append((_norm(ws.cell(r - 1, 1).value), filas))
        elif filas is not None and b in STRATA:
            filas[b] = (a, [_valor(ws.cell(r, c).value) for c in cols])
    return out


def _bloques_verticales(ws, col_tit, col_tam, col_etq, cols):
    """[(título, {"Total" | estrato: (tamaño, [valores])})] de cada bloque de una hoja
    vertical de los Excel CE (Hoja1, Tablas del 08, Final), en el orden de la hoja. Un
    bloque empieza en el renglón cuyo texto en col_tit es un título de unidad (Rama,
    Clase, Subsector… o "Suma de…"); sus renglones son los de rótulo Total o de STRATA
    en col_etq hasta el siguiente título (en el 11 el Total va en el renglón del título).
    El tamaño (Micros, Pequeñas…) se escribe solo en el primer estrato de cada tamaño:
    los siguientes heredan el anterior."""
    out, filas, tam = [], None, ""
    for r in range(1, ws.max_row + 1):
        t = _norm(ws.cell(r, col_tit).value)
        if TITULO_BLOQUE.match(t):
            filas, tam = {}, ""
            out.append((t, filas))
        if filas is None:
            continue
        e = _norm(ws.cell(r, col_etq).value)
        if e in TOTALES:
            filas["Total"] = ("", [_valor(ws.cell(r, c).value) for c in cols])
        elif e in ESTRATOS_TODOS:
            tam = _norm(ws.cell(r, col_tam).value) or tam
            filas[e] = (tam, [_valor(ws.cell(r, c).value) for c in cols])
    return out


def _col_por_encabezado(ws, fila, texto):
    for c in range(1, ws.max_column + 1):
        if _norm(ws.cell(fila, c).value).lower().startswith(texto.lower()):
            return c
    raise KeyError(f"no se encontró el encabezado '{texto}' en la fila {fila} de {ws.title}")


def _tabla_primer_bloque(ws):
    """06 y 07: (nombres, columnas, valores) del primer bloque de 'Tablas', en el orden
    de la hoja. Columnas = 'Total de la actividad' + los 6 estratos, leídas de sus
    encabezados; renglones = nombres de la columna B hasta el primer vacío."""
    fila_tot = next(r for r in range(1, 12) if _norm(ws.cell(r, 3).value) == "Total de la actividad")
    cols = {"Total de la actividad": 3}
    for c in range(4, 10):
        e = _norm(ws.cell(fila_tot + 1, c).value)
        if e in ESTRATOS_TODOS:
            cols[e] = c
    estratos = _orden(cols)
    faltan = [e for e in estratos if e not in cols]
    if faltan:
        raise KeyError(f"{ws.title}: faltan los encabezados de estrato {faltan}")
    orden = ["Total de la actividad"] + estratos
    nombres, valores = [], []
    r = fila_tot + 2
    while _norm(ws.cell(r, 2).value):
        nombres.append(_norm(ws.cell(r, 2).value))
        valores.append([_valor(ws.cell(r, cols[e]).value) for e in orden])
        r += 1
    return nombres, orden, valores


def _bloques_tabla(ws):
    """06 y 07: [(título, {estrato: tamaño}, nombres, valores)] de TODOS los bloques de
    'Tablas', de izquierda a derecha (uno por unidad, lado a lado). Cada bloque empieza
    en una celda 'Total de la actividad' del renglón de encabezados: su columna de
    nombres es la de la izquierda, el título va un renglón arriba de esa columna, los
    estratos en el renglón de abajo (hasta la columna de nombres del bloque siguiente) y
    el tamaño (Micros, Pequeñas…) en el renglón de encabezados, heredado a la derecha.
    Renglones = nombres hasta el primer vacío; valores = Total + estratos, en el orden
    de STRATA. Una celda vacía queda en None (sin cifra), nunca en 0; "—" se conserva.
    Si la hoja no trae el encabezado o un bloque viene incompleto, se detiene con
    KeyError: no salta bloques."""
    fila = next((r for r in range(1, 13) for c in range(1, ws.max_column + 1)
                 if _norm(ws.cell(r, c).value) == "Total de la actividad"), None)
    if fila is None:
        raise KeyError(f"{ws.title}: no se encontró el encabezado 'Total de la actividad' "
                       "en los primeros 12 renglones")
    inicios = [c for c in range(1, ws.max_column + 1)
               if _norm(ws.cell(fila, c).value) == "Total de la actividad"]
    out = []
    for k, c_tot in enumerate(inicios):
        c_nom = c_tot - 1
        fin = inicios[k + 1] - 1 if k + 1 < len(inicios) else ws.max_column + 1
        titulo = _norm(ws.cell(fila - 1, c_nom).value)
        cols, tamanos, tam = {}, {}, ""
        for c in range(c_tot + 1, fin):
            tam = _norm(ws.cell(fila, c).value) or tam
            e = _norm(ws.cell(fila + 1, c).value)
            if e in ESTRATOS_TODOS:
                cols[e], tamanos[e] = c, tam
        estratos = _orden(cols)
        faltan = [e for e in estratos if e not in cols]
        if not titulo or faltan:
            raise KeyError(f"{ws.title}: el bloque {k + 1} (columna {c_tot}) no trae título o "
                           f"le faltan los encabezados de estrato {faltan}")
        nombres, valores = [], []
        r = fila + 2
        while _norm(ws.cell(r, c_nom).value):
            nombres.append(_norm(ws.cell(r, c_nom).value))
            valores.append([_valor(ws.cell(r, c_tot).value)]
                           + [_valor(ws.cell(r, cols[e]).value) for e in estratos])
            r += 1
        if not nombres:
            raise KeyError(f"{ws.title}: el bloque '{titulo}' no trae renglones")
        out.append((titulo, {e: tamanos[e] for e in estratos}, nombres, valores))
    return out


def _importancia_clases(ws):
    """13: (nombres, unidades, personal, produccion, vacias) de la hoja Importancia_clases
    del Excel 01, en el orden de la hoja. La fila de encabezados es la que trae
    'Denominación'; cada columna se busca por su texto. Renglones hasta la primera celda
    A vacía o la nota. Nombre = '<nivel> <código> <denominación>' (nivel = encabezado de
    la columna A: Clase, Rama, Subsector o Unidad), como la tabla del Word y la maqueta.
    Una cifra vacía o no numérica queda en None (sin barra ni cifra) y se lista en
    `vacias` para avisarla; nunca se dibuja como 0."""
    fila = next(r for r in range(1, 10)
                if any(_norm(ws.cell(r, c).value).lower().startswith("denominaci")
                       for c in range(1, ws.max_column + 1)))
    nivel = _norm(ws.cell(fila, 1).value)
    c_den = _col_por_encabezado(ws, fila, "Denominaci")
    cols = {"Unidades económicas": _col_por_encabezado(ws, fila, "Unidades económicas"),
            "Personal ocupado": _col_por_encabezado(ws, fila, "Personal ocupado"),
            "Producción bruta": _col_por_encabezado(ws, fila, "Producción bruta")}
    nombres, vals, vacias = [], {k: [] for k in cols}, []
    r = fila + 1
    while _norm(ws.cell(r, 1).value) and not _norm(ws.cell(r, 1).value).lower().startswith("nota"):
        nombre = f"{nivel} {_norm(ws.cell(r, 1).value)} {_norm(ws.cell(r, c_den).value)}"
        nombres.append(nombre)
        for k, c in cols.items():
            v = _num(ws.cell(r, c).value)
            vals[k].append(v)
            if v is None:
                vacias.append(f"{nombre}, {k} ({ws.cell(r, c).coordinate})")
        r += 1
    if not nombres:
        raise KeyError(f"{ws.title}: no hay renglones de unidades bajo los encabezados")
    return (nombres, vals["Unidades económicas"], vals["Personal ocupado"],
            vals["Producción bruta"], vacias)


# ------------------------------------------------------------------ dibujos
def _columnas(ruta, etiquetas, series, grupos=None, alto=3.0):
    """Columnas (agrupadas si hay varias series) con la cifra sobre cada barra.
    series: [(nombre, color, valores)]; un valor sin número no lleva barra (ver _etiqueta)."""
    _exigir_publicado(v for _, _, vals in series for v in vals)
    plt = _plt()
    fig, ax = plt.subplots(figsize=(ANCHO, alto), dpi=DPI_PNG)
    n, k = len(etiquetas), len(series)
    ancho = 0.8 / k
    tope = max([v for _, _, vals in series for v in vals if _num(v) is not None] + [1])
    y_max = tope * 1.15
    for i, (nombre, color, vals) in enumerate(series):
        xs = [x - 0.4 + ancho * (i + 0.5) for x in range(n)]
        ax.bar(xs, [_alto(v) for v in vals], width=ancho * 0.92, color=color, label=nombre)
        for x, v in zip(xs, vals):
            ax.text(x, _pos_etiqueta(v, tope * 0.02, y_max), _etiqueta(v), ha="center",
                    va="bottom", fontsize=TAM - (1 if k > 2 else 0))
    ax.set_xticks(range(n))
    ax.set_xticklabels(["\n".join(textwrap.wrap(e, 16)) for e in etiquetas], fontsize=TAM)
    ax.set_ylim(0, y_max)
    ax.get_yaxis().set_visible(False)
    for lado in ("top", "right", "left"):
        ax.spines[lado].set_visible(False)
    if grupos:
        x0 = 0
        for nombre, m in grupos:
            ax.annotate(nombre, xy=((x0 + x0 + m - 1) / 2, 0), xycoords=("data", "axes fraction"),
                        xytext=(0, -26), textcoords="offset points", ha="center", va="top",
                        fontsize=TAM, fontweight="bold")
            x0 += m
    if k > 1:
        ax.legend(frameon=False, fontsize=TAM, loc="upper center", bbox_to_anchor=(0.5, -0.2 if grupos else -0.12),
                  ncol=k)
    _acomodar(fig, [v for _, _, vals in series for v in vals])
    fig.savefig(ruta, facecolor="white")
    plt.close(fig)


def _barras_pares(ruta, nombres, mujeres, hombres, colores=(AZUL, NARANJA)):
    """Barras horizontales, un par mujeres/hombres por renglón, en el orden recibido.
    colores: (mujeres, hombres); el 09 (p. 77) los lleva al revés que las demás de sexo."""
    _exigir_publicado(list(mujeres) + list(hombres))
    plt = _plt()
    n = len(nombres)
    fig, ax = plt.subplots(figsize=(ANCHO, 0.55 * n + 0.9), dpi=DPI_PNG)
    alto = 0.38
    x_max = 112                                     # porcentajes: 100 más espacio para la cifra
    ys = list(range(n))[::-1]                       # el primer renglón arriba
    for desp, color, nombre, vals in ((alto / 2, colores[0], "Mujeres", mujeres),
                                      (-alto / 2, colores[1], "Hombres", hombres)):
        y = [v + desp for v in ys]
        ax.barh(y, [_alto(v) for v in vals], height=alto * 0.95, color=color, label=nombre)
        for yy, v in zip(y, vals):
            ax.text(_pos_etiqueta(v, 1, x_max), yy, _etiqueta(v), va="center", fontsize=TAM)
    ax.set_yticks(ys)
    ax.set_yticklabels(["\n".join(textwrap.wrap(x, 42)) for x in nombres], fontsize=TAM)
    ax.set_xlim(0, x_max)
    ax.get_xaxis().set_visible(False)
    for lado in ("top", "right", "bottom"):
        ax.spines[lado].set_visible(False)
    ax.legend(frameon=False, fontsize=TAM, loc="upper center", bbox_to_anchor=(0.5, 0), ncol=2)
    _acomodar(fig, list(mujeres) + list(hombres))
    fig.savefig(ruta, facecolor="white")
    plt.close(fig)


def _barras_agrupadas_h(ruta, nombres, series):
    """13: barras horizontales agrupadas, una barra por serie en cada renglón, con la
    cifra al final de la barra. Orden de la maqueta VF de Calzado (p. 3): el primer
    renglón queda ABAJO y, dentro de cada grupo, la primera serie abajo; la leyenda va
    abajo, en orden inverso. series: [(nombre, color, valores)]. Un valor sin número no
    se dibuja (sin barra) y su etiqueta es la de _etiqueta; nunca se dibuja como 0."""
    _exigir_publicado(v for _, _, vals in series for v in vals)
    plt = _plt()
    n, k = len(nombres), len(series)
    alto = 0.8 / k
    fig, ax = plt.subplots(figsize=(ANCHO, 0.75 * n + 1.0), dpi=DPI_PNG)
    tope = max([v for _, _, vals in series for v in vals if _num(v) is not None] + [1])
    x_max = tope * 1.12
    for i, (nombre, color, vals) in enumerate(series):
        ys = [y - 0.4 + alto * (i + 0.5) for y in range(n)]
        con_dato = [(y, v) for y, v in zip(ys, vals) if _num(v) is not None]
        ax.barh([y for y, _ in con_dato], [v for _, v in con_dato], height=alto * 0.92,
                color=color, label=nombre)
        for y, v in zip(ys, vals):
            ax.text(_pos_etiqueta(v, tope * 0.01, x_max), y, _etiqueta(v), va="center",
                    fontsize=TAM)
    ax.set_yticks(range(n))
    ax.set_yticklabels(["\n".join(textwrap.wrap(x, 34)) for x in nombres], fontsize=TAM)
    ax.set_ylim(-0.6, n - 0.4)
    ax.set_xlim(0, x_max)
    ax.get_xaxis().set_visible(False)
    for lado in ("top", "right", "bottom"):
        ax.spines[lado].set_visible(False)
    manejadores, rotulos = ax.get_legend_handles_labels()
    ax.legend(manejadores[::-1], rotulos[::-1], frameon=False, fontsize=TAM,
              loc="upper center", bbox_to_anchor=(0.5, 0), ncol=k)
    _acomodar(fig, [v for _, _, vals in series for v in vals])
    fig.savefig(ruta, facecolor="white")
    plt.close(fig)


def _tabla(ruta, nombres, columnas, valores, titulo_col, estratos=None, grupos=None):
    """Tabla con encabezado de dos niveles (tamaño / estrato) y cifras con un decimal.
    Los nombres largos se parten en líneas y su renglón crece: nada se sale de su celda.
    La columna Total ocupa los dos niveles del encabezado. `estratos` y `grupos` (tablas
    por unidad sin algún estrato) reemplazan a STRATA y GRUPOS; la columna de nombres
    toma el ancho de las columnas que faltan. Sin ellos la tabla es la de la industria.
    Con al menos una celda en blanco (None; la "—" no cuenta), deja ALTO_NOTA al pie de la
    imagen y escribe ahí NOTA_BLANCO_TABLA, como la nota de las gráficas de barras."""
    _exigir_publicado(v for fila in valores for v in fila)
    con_blanco = any(v is None for fila in valores for v in fila)
    plt = _plt()
    estratos, grupos = estratos or STRATA, grupos or GRUPOS
    anchos = [0.30 + 0.10 * (len(STRATA) - len(estratos))] + [0.10] * (1 + len(estratos))
    xs = [sum(anchos[:i]) for i in range(len(anchos))]
    linea, pad = 0.15, 0.09                            # pulgadas por línea de texto y margen
    nombres_partidos = ["\n".join(textwrap.wrap(n, 40)) for n in nombres]
    altos_cuerpo = [linea * (t.count("\n") + 1) + pad for t in nombres_partidos]
    h1, h2 = linea + pad, linea + pad                  # dos niveles de encabezado
    alto_total = h1 + h2 + sum(altos_cuerpo)
    pie = ALTO_NOTA if con_blanco else 0               # pulgadas para la nota
    alto_fig = alto_total + 0.05 + pie
    fig = plt.figure(figsize=(ANCHO, alto_fig), dpi=DPI_PNG)
    ax = fig.add_axes([0, pie / alto_fig, 1, 1 - pie / alto_fig]); ax.axis("off")
    if con_blanco:
        fig.text(0.01, 0.04 / alto_fig, NOTA_BLANCO_TABLA, ha="left", va="bottom",
                 fontsize=TAM - 2, color="#404040")
    ax.set_xlim(0, 1); ax.set_ylim(0, alto_total + 0.05)

    def celda(x, y, w, h, texto, negrita=False, fondo="white", ha="center", tam=TAM - 1):
        ax.add_patch(plt.Rectangle((x, y), w, h, facecolor=fondo, edgecolor="#BFBFBF", lw=0.6))
        tx = x + (0.008 if ha == "left" else w / 2)
        ax.text(tx, y + h / 2, texto, ha=ha, va="center", fontsize=tam, linespacing=1.15,
                fontweight="bold" if negrita else "normal", color="white" if fondo == AZUL else "black")

    y_top = alto_total
    # Columna de nombres y columna Total: abarcan los dos niveles del encabezado
    celda(xs[0], y_top - h1 - h2, anchos[0], h1 + h2, "", True, AZUL)
    celda(xs[1], y_top - h1 - h2, anchos[1], h1 + h2, "Total de la\nactividad", True, AZUL)
    c = 2                                              # nivel 1: tamaños
    for g, m in grupos:
        celda(xs[c], y_top - h1, sum(anchos[c:c + m]), h1, g, True, AZUL); c += m
    for k, e in enumerate(estratos):                   # nivel 2: estratos
        celda(xs[2 + k], y_top - h1 - h2, anchos[2 + k], h2, e, True, AZUL, tam=TAM - 1.5)
    y = y_top - h1 - h2
    for nom, vals, h in zip(nombres_partidos, valores, altos_cuerpo):
        y -= h
        celda(xs[0], y, anchos[0], h, nom, ha="left")
        for i, v in enumerate(vals, 1):
            celda(xs[i], y, anchos[i], h, _etiqueta(v))
    fig.savefig(ruta, facecolor="white")
    plt.close(fig)


# ------------------------------------------------------------------ entrada
def generar_graficas_ce(files, carpeta=CARPETA_PNG):
    """Dibuja los 12 PNG a partir de las hojas finales de `files` (los 12 Excel CE de
    UNA industria, en la carpeta actual), más ce13 si el Excel 01 trae la hoja
    Importancia_clases (dos o más unidades) y un ce01_tamano_<código>.png por unidad
    cuando hay dos o más bloques. Devuelve (generados, avisos): un PNG que no
    se puede dibujar (falta su Excel, su hoja o un rótulo) o que está bloqueado (ninguna
    cifra publicada, GraficaBloqueada) no se genera y se avisa; nunca se rellena con una
    cifra inventada. Devuelve también, en `datos`, lo que se
    dibujó en cada PNG, para que las pruebas lo comparen contra su origen."""
    destino = Path(carpeta); destino.mkdir(exist_ok=True)
    for viejo in destino.glob("ce*.png"):               # nunca dejar un PNG de otra corrida
        viejo.unlink()
    por_num = {Path(f).name[:2]: f for f in files}
    generados, avisos, datos = [], [], {}

    def hoja(num, nombre):
        return load_workbook(por_num[num], data_only=True)[nombre]

    def tarea(num, fn):
        try:
            datos[num] = fn(destino / NOMBRES[num])
            generados.append(NOMBRES[num])
        except Exception as e:                           # se avisa; el Word pone su [PENDIENTE]
            avisos.append(f"{NOMBRES[num]} no se generó: {type(e).__name__}: {e}")

    def g01(ruta):
        b = _primer_bloque(hoja("01", "TablasCon100"), 2, (3, 4, 5), col_total=1)
        vals = [b[e] for e in STRATA]
        series = [("Unidades económicas", AZUL, [v[0] for v in vals]),
                  ("Personal ocupado", NARANJA, [v[1] for v in vals]),
                  ("Producción bruta", VERDE, [v[2] for v in vals])]
        _columnas(ruta, STRATA, series, grupos=GRUPOS, alto=3.4)
        return {s[0]: s[2] for s in series}

    def g01_unidades():
        """Un ce01_tamano_<código>.png por unidad: bloques del segundo en adelante del
        Excel 01 (el primero es el agregado, que dibuja g01), mismas tres series y mismo
        aspecto (maqueta VF de Calzado, p. 48 y 49). Un estrato cuyas unidades económicas
        ABSOLUTAS son 0 no se dibuja: la unidad no tiene establecimientos de ese tamaño y
        la maqueta omite la columna (316214 y 316219, sin grandes). Un 0.0 % con unidades
        sí se dibuja: es una cifra que redondea a cero, no una ausencia."""
        if "01" not in por_num:
            return
        wb = load_workbook(por_num["01"], data_only=True)
        pct = _bloques_01(wb["TablasCon100"], ENCAB_PCT_01)
        absol = _bloques_01(wb["BaseCalcEstratos"], ENCAB_ABS_01)
        if len(pct) < 2:
            return                                      # una sola unidad: no hay páginas por clase
        if [t for t, _ in pct] != [t for t, _ in absol]:
            avisos.append("ce01_tamano por unidad no se generó: TablasCon100 y "
                          "BaseCalcEstratos no traen los mismos bloques")
            return
        for (titulo, filas), (_t, filas_abs) in zip(pct[1:], absol[1:]):
            m = CODIGO_UNIDAD.match(titulo)
            if not m:
                avisos.append(f"ce01_tamano por unidad: el bloque '{titulo}' no trae código; "
                              "no se dibuja")
                continue
            codigo = m.group(2)
            nombre = NOMBRE_01_UNIDAD.format(codigo=codigo)
            try:
                faltan = [e for e in STRATA if e not in filas or e not in filas_abs]
                if faltan:
                    raise KeyError(f"al bloque '{titulo}' le faltan los estratos {faltan}")
                sin_ue = [e for e in STRATA if filas_abs[e][1][0] == 0]
                con_otros = [e for e in sin_ue if any(v for v in filas_abs[e][1][1:])]
                for e in con_otros:                     # dato raro: se dibuja y se avisa
                    avisos.append(f"{nombre}: el estrato {e} tiene 0 unidades económicas pero "
                                  "personal o producción distintos de 0; se dibuja")
                estratos = [e for e in STRATA if e not in sin_ue or e in con_otros]
                grupos = []                             # tamaños de los estratos dibujados
                for e in estratos:
                    if grupos and grupos[-1][0] == filas[e][0]:
                        grupos[-1] = (grupos[-1][0], grupos[-1][1] + 1)
                    else:
                        grupos.append((filas[e][0], 1))
                series = [("Unidades económicas", AZUL, [filas[e][1][0] for e in estratos]),
                          ("Personal ocupado", NARANJA, [filas[e][1][1] for e in estratos]),
                          ("Producción bruta", VERDE, [filas[e][1][2] for e in estratos])]
                _columnas(destino / nombre, estratos, series, grupos=grupos, alto=3.4)
                datos[f"01_{codigo}"] = {"estratos": estratos, **{s[0]: s[2] for s in series}}
                generados.append(nombre)
            except Exception as e:                       # se avisa; nunca se inventa la gráfica
                avisos.append(f"{nombre} no se generó: {type(e).__name__}: {e}")

    def estratos_con_ue(nombre, filas_abs):
        """Estratos que se dibujan para una unidad (regla del piloto, VF p. 48 a 88): los
        de STRATA salvo los que tienen 0 unidades económicas ABSOLUTAS en su bloque de
        BaseCalcEstratos (Excel 01). Un estrato con 0 unidades pero personal o producción
        distintos de 0 es un dato raro: se dibuja y se avisa."""
        sin_ue = [e for e in STRATA if e in filas_abs and filas_abs[e][1][0] == 0]
        con_otros = [e for e in sin_ue if any(v for v in filas_abs[e][1][1:])]
        for e in con_otros:
            avisos.append(f"{nombre}: el estrato {e} tiene 0 unidades económicas pero "
                          "personal o producción distintos de 0; se dibuja")
        return [e for e in STRATA if e not in sin_ue or e in con_otros]

    def tablas_unidades(num):
        """Una tabla por unidad del 06 o el 07 (TABLAS_POR_UNIDAD): bloques del segundo en
        adelante de su hoja Tablas, con Total y los estratos de estratos_con_ue; la tabla
        de la industria (bloque 1) la sigue dibujando g_tabla. Si el lector no encuentra
        los bloques, o no son exactamente las unidades del Excel 01 (mismos títulos, mismo
        orden), no se dibuja la tabla de NINGUNA unidad y se avisa: nunca se salta un
        bloque en silencio ni se dibuja una tabla con la unidad equivocada."""
        if num not in por_num or "01" not in por_num:
            return
        try:
            unidades_01 = _bloques_01(hoja("01", "BaseCalcEstratos"), ENCAB_ABS_01)
            bloques = _bloques_tabla(hoja(num, "Tablas"))
            t_01, t_num = [t for t, _ in unidades_01], [b[0] for b in bloques]
            if t_num != t_01:
                raise ValueError(f"la hoja Tablas trae {len(t_num)} bloque(s) {t_num} y el Excel "
                                 f"01 (BaseCalcEstratos) {len(t_01)} unidad(es) {t_01}; no coinciden")
        except Exception as e:
            avisos.append(f"{NOMBRES[num]} por unidad: SE DETUVO, no se generó la tabla de "
                          f"ninguna unidad. {type(e).__name__}: {e}")
            return
        absol = dict(unidades_01)
        for titulo, tamanos, nombres, valores in bloques[1:]:
            m = CODIGO_UNIDAD.match(titulo)
            if not m:
                avisos.append(f"{NOMBRES[num]} por unidad: el bloque '{titulo}' no trae código; "
                              "no se dibuja")
                continue
            codigo = m.group(2)
            nombre = NOMBRES[num].replace(".png", f"_{codigo}.png")
            try:
                orden_b = list(tamanos)                 # estratos de la tabla, en su orden
                estratos = _con_0a10(_orden(orden_b), estratos_con_ue(nombre, absol[titulo]))
                grupos = []                             # tamaños de los estratos que quedan
                for e in estratos:
                    if grupos and grupos[-1][0] == tamanos[e]:
                        grupos[-1] = (grupos[-1][0], grupos[-1][1] + 1)
                    else:
                        grupos.append((tamanos[e], 1))
                pos = [0] + [1 + orden_b.index(e) for e in estratos]  # Total + estratos dibujados
                vals = [[v[i] for i in pos] for v in valores]
                columnas = ["Total de la actividad"] + estratos
                _tabla(destino / nombre, nombres, columnas, vals, "Total de la actividad",
                       estratos=estratos, grupos=grupos)
                datos[f"{num}_{codigo}"] = {"columnas": columnas,
                                            "filas": list(zip(nombres, vals))}
                generados.append(nombre)
            except Exception as e:                       # se avisa; nunca se inventa la tabla
                avisos.append(f"{nombre} no se generó: {type(e).__name__}: {e}")

    def unidades(num):
        """Un PNG por unidad de la gráfica de columnas `num` (POR_UNIDAD): bloques del
        segundo en adelante de su hoja, con Total y los estratos que tienen unidades
        económicas ABSOLUTAS (BaseCalcEstratos del Excel 01, el mismo criterio que
        ce01_tamano_<código>.png); la industria (bloque 1) la sigue dibujando su tarea."""
        if num not in por_num or "01" not in por_num:
            return
        nombre_hoja, c_tit, c_tam, c_etq, cols, nombres_serie = POR_UNIDAD[num]
        bloques = _bloques_verticales(hoja(num, nombre_hoja), c_tit, c_tam, c_etq, cols)
        if len(bloques) < 2:
            return                                      # una sola unidad: no hay páginas por clase
        absol = dict(_bloques_01(hoja("01", "BaseCalcEstratos"), ENCAB_ABS_01))
        for titulo, filas in bloques[1:]:
            m = CODIGO_UNIDAD.match(titulo)
            if not m:
                avisos.append(f"{NOMBRES[num]} por unidad: el bloque '{titulo}' no trae código; "
                              "no se dibuja")
                continue
            codigo = m.group(2)
            nombre = NOMBRES[num].replace(".png", f"_{codigo}.png")
            try:
                filas_abs = absol.get(titulo)
                if filas_abs is None:
                    raise KeyError(f"el Excel 01 no trae el bloque '{titulo}'")
                orden_b = _orden(filas)
                faltan = [e for e in ["Total"] + orden_b if e not in filas]
                if faltan:
                    raise KeyError(f"al bloque '{titulo}' le faltan {faltan}")
                etiquetas = ["Total"] + _con_0a10(orden_b, estratos_con_ue(nombre, filas_abs))
                grupos = [("", 1)]                      # la barra Total no lleva tamaño
                for e in etiquetas[1:]:
                    if len(grupos) > 1 and grupos[-1][0] == filas[e][0]:
                        grupos[-1] = (grupos[-1][0], grupos[-1][1] + 1)
                    else:
                        grupos.append((filas[e][0], 1))
                series = [(s, (AZUL, NARANJA)[i], [filas[e][1][i] for e in etiquetas])
                          for i, s in enumerate(nombres_serie)]
                _columnas(destino / nombre,
                          ["Total de la actividad" if e == "Total" else e for e in etiquetas],
                          series, grupos=grupos, alto=3.4)
                datos[f"{num}_{codigo}"] = {"etiquetas": etiquetas, **{s[0]: s[2] for s in series}}
                generados.append(nombre)
            except Exception as e:                       # se avisa; nunca se inventa la gráfica
                avisos.append(f"{nombre} no se generó: {type(e).__name__}: {e}")

    def una_serie(num, nombre_hoja, col_etq, col_val, con_total=True):
        def g(ruta):
            b = _primer_bloque(hoja(num, nombre_hoja), col_etq, (col_val,))
            orden = _orden(b)                                    # STRATA o "0 a 10" y 11+
            etq = (["Total"] if con_total else []) + orden
            vals = [b[e][0] for e in etq]
            grupos = ([("", 1)] if con_total else []) + _grupos(orden)   # Total sin tamaño
            _columnas(ruta, ["Total de la actividad" if e == "Total" else e for e in etq],
                      [("", AZUL, vals)], grupos=grupos, alto=3.4)
            return dict(zip(etq, vals))
        return g

    def g05(ruta):
        ws = hoja("05", "Tabla")
        filas = [(_norm(ws.cell(r, 1).value), _valor(ws.cell(r, 2).value))
                 for r in range(2, ws.max_row + 1) if _norm(ws.cell(r, 1).value)]
        _columnas(ruta, [n for n, _ in filas], [("", AZUL, [v for _, v in filas])], alto=3.4)
        return dict(filas)

    def g_tabla(num, titulo):
        def g(ruta):
            nombres, cols, vals = _tabla_primer_bloque(hoja(num, "Tablas"))
            estratos = cols[1:]
            _tabla(ruta, nombres, cols, vals, titulo, estratos=estratos, grupos=_grupos(estratos))
            return {n: dict(zip(cols, v)) for n, v in zip(nombres, vals)}
        return g

    def g09(ruta):
        ws = hoja("09", "Tablas")
        cm, ch = _col_por_encabezado(ws, 1, "Mujeres"), _col_por_encabezado(ws, 1, "Hombres")
        filas = [(_norm(ws.cell(r, 1).value), _valor(ws.cell(r, cm).value), _valor(ws.cell(r, ch).value))
                 for r in range(2, ws.max_row + 1) if _norm(ws.cell(r, 1).value)]
        # Maqueta VF de Calzado, p. 77: la industria y sus clases de mayor a menor % de mujeres
        # (orden estable: en un empate, el de la hoja); sin cifra de mujeres, al final.
        filas.sort(key=lambda f: (_num(f[1]) is None, -(_num(f[1]) or 0)))
        _barras_pares(ruta, [f[0] for f in filas], [f[1] for f in filas], [f[2] for f in filas],
                      colores=(NARANJA, AZUL))
        return {f[0]: (f[1], f[2]) for f in filas}

    def g10(ruta):
        b = _primer_bloque(hoja("10", "Final"), 2, (3, 4))
        orden = _orden(b)
        etq = ["Total"] + orden
        series = [("Mujeres", AZUL, [b[e][0] for e in etq]), ("Hombres", NARANJA, [b[e][1] for e in etq])]
        _columnas(ruta, ["Total de la actividad" if e == "Total" else e for e in etq], series,
                  grupos=[("", 1)] + _grupos(orden), alto=3.4)
        return {e: (b[e][0], b[e][1]) for e in etq}

    def g12(ruta):
        ws = hoja("12", "Final")
        cm, ch = _col_por_encabezado(ws, 2, "% Mujeres"), _col_por_encabezado(ws, 2, "% Hombres")
        filas, bloque = [], None
        for r in range(3, ws.max_row + 1):
            if _norm(ws.cell(r, 1).value):
                bloque = _norm(ws.cell(r, 1).value)
            if _norm(ws.cell(r, 2).value) == "Total de la actividad":
                filas.append((bloque, _valor(ws.cell(r, cm).value), _valor(ws.cell(r, ch).value)))
        _barras_pares(ruta, [f[0] for f in filas], [f[1] for f in filas], [f[2] for f in filas])
        return {f[0]: (f[1], f[2]) for f in filas}

    def g13(ruta):
        nombres, ue, po, pb, vacias = _importancia_clases(hoja("01", HOJA_IMPORTANCIA))
        for v in vacias:                                 # barra vacía, nunca 0
            avisos.append(f"{NOMBRES['13']}: cifra vacía o no numérica en "
                          f"{HOJA_IMPORTANCIA}: {v}; se deja sin barra ni cifra")
        _barras_agrupadas_h(ruta, nombres, [("Unidades económicas", AZUL, ue),
                                            ("Personal ocupado", NARANJA, po),
                                            ("Producción bruta", VERDE, pb)])
        return {n: (a, b, c) for n, a, b, c in zip(nombres, ue, po, pb)}

    def tiene_importancia():
        """13 solo si el Excel 01 trae Importancia_clases, que E13 escribe con dos o más
        unidades. El libro se abre solo para mirar sus hojas y se cierra enseguida: en
        Windows un libro read_only abierto puede dejar el archivo bloqueado."""
        if "01" not in por_num:
            return False
        wb = load_workbook(por_num["01"], read_only=True)
        try:
            return HOJA_IMPORTANCIA in wb.sheetnames
        finally:
            wb.close()

    tarea("01", g01)
    g01_unidades()
    tarea("02", una_serie("02", "Hoja1", 2, 3))
    # Con la barra Total, como la maqueta VF (p. 59, 3.9 en Calzado) y como las demás gráficas
    # por estrato: el total de la industria es la referencia contra la que se lee cada estrato.
    tarea("03", una_serie("03", "Hoja1", 2, 3))
    tarea("04", una_serie("04", "Hoja1", 2, 3))
    tarea("05", g05)
    tarea("06", g_tabla("06", "Total de la actividad"))
    tarea("07", g_tabla("07", "Total de la actividad"))
    tarea("08", una_serie("08", "Tablas", 5, 6))
    tarea("09", g09)
    tarea("10", g10)
    tarea("11", una_serie("11", "Final", 3, 4))
    tarea("12", g12)
    # Con una sola unidad (Cerveza) no hay hoja Importancia_clases: no se dibuja y no
    # se avisa, porque no falta nada.
    if tiene_importancia():
        tarea("13", g13)
    for num in POR_UNIDAD:                              # gráficas por unidad (VF p. 50 a 88)
        unidades(num)
    for num in TABLAS_POR_UNIDAD:                       # tablas por unidad (VF p. 54 a 73)
        tablas_unidades(num)
    return generados, avisos, datos
