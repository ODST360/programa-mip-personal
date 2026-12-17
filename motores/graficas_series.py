# -*- coding: utf-8 -*-
"""
GRÁFICAS PNG DEL EXCEL DE SERIES (paso 1b, familia mensual; EQUIPO EXCEL)
=========================================================================
Contrato: prompts/07_Series_INEGI.md, "Gráficas"; plan de trabajo del 2 nov 2026, paso 2.
Nombres y carpeta, los que busca el Word (word/series.py, IMAGENES_SERIES):
`resultados/<Industria>/Series/graficas/`.

    PNG                         Hoja del Excel           Qué dibuja                    Página VF
    s01_pib_trimestral.png      S1_PIB_trimestral        PIB a precios de 2018, barras 4
    s02_participacion.png       S2_PIB_manufacturas      participación (%), línea       6
    s03_ranking.png             S3_Ranking_ramas         tabla del ranking de ramas    7
    s04_emim_volumen.png        S4_EMIM_volumen          índices, toda la serie        5
    s05_emim_personal.png       S5_EMIM_personal         índices, toda la serie        76
    s06_emim_remuneraciones.png S6_EMIM_remuneraciones   medias reales, líneas          91
    s07_puestos.png             S7_Puestos               total de puestos, barras       75
    s08_remuneraciones_anuales.png S8_Remuneraciones_anuales  remuneración media mensual
                                                         a pesos de 2018, barras        90
    s09_inpc_variacion.png      S9_INPC                  columnas derivadas, desde 2020 92
    s09_inpc_indice.png         S9_INPC                  índices, desde 2020            93
    s10_inpp_variacion.png      S10_INPP                 columnas derivadas, desde 2020 94
    s10_inpp_indice.png         S10_INPP                 índices, desde 2020            95

SOLO LEE el Excel de series ya escrito (motores/excel_series.py): no calcula ni redondea.
Las series son las columnas entre `Marca` y `Unidad` (la marca p1/r1 no es una serie); las
variaciones de las pp. 92 y 94 son las columnas derivadas "Variación anual (%): <serie>"
que escribe excel_series.py. Una hoja "Sin datos: …" no se dibuja y se avisa: el Word pone
su [PENDIENTE] por el PNG. Una celda vacía es un hueco en la línea, nunca un 0.

Aspecto de la maqueta VF de Calzado: líneas sin marcadores, colores de Office en el orden de
la leyenda (manufacturas o índice general, industria, clases), sin título dentro de la
imagen (el título y la unidad los pone el Word), 300 ppp, fondo blanco. Las de la EMIM van
desde el primer mes del tabulado (2007) con el eje "2007 Ene"; las de precios, desde enero
de 2020 con el eje "Ene 2020", que es la ventana de las pp. 92 a 95 (regla de presentación,
no de cálculo: las hojas conservan toda la serie). Las variaciones llevan la línea de cero.
Las del PIB trimestral van desde el primer trimestre con dato (1993) con el eje "1993 1T",
una marca cada tres trimestres como la maqueta: la p. 4 en columnas azules con miles
separados por coma; la p. 6 en línea naranja con la columna derivada "Participación de
<código> en 31-33 (%)" que escribe motores/series_pib.py (cuatro decimales; aquí solo se
dibuja). Las dos llevan una sola serie y van sin leyenda: el título del Word la nombra.
s01 y s02 las escribió el EQUIPO WORD con revisión del EQUIPO EXCEL (acuerdo del 3 nov 2026).

s03 (8 dic 2026) no es una gráfica sino la TABLA de la p. 7, que en las maquetas es una imagen:
el total de las manufacturas (100.0), los lugares 1 al de la industria, con su renglón en
amarillo, y «Resto de las ramas». Lee la hoja S3_Ranking_ramas que escribe motores/series_
scnm.py: los renglones hasta el marcado en «Industria» y su pie (total y Resto); no calcula,
no ordena ni redondea; solo da formato de un decimal a las participaciones, que ya vienen con
un decimal. Mide 6.5" de ancho (el Word la inserta a ese ancho) y renglones de 0.15"; si no
cabe en 6.8" de alto, se achican los renglones y la letra. Pasado el lugar 59 (lo más largo
que muestra la VF) se dibuja igual, con aviso: la tabla puede quedar poco legible.
"""
from pathlib import Path

from openpyxl import load_workbook

import excel_series as es
import series_mensuales as sm
import series_pib as sp
import series_scnm as ss

# --- Tabla del ranking de las ramas (s03_ranking.png, VF p. 7). Estilo que indicó Alejandro el
# 8 dic 2026 a partir del modelo estético de la tutora (ModeloMaqueta_2_1.docx): Arial, encabezado
# #94DCF8 con borde negro y sin líneas entre renglones. De la VF se conservan el amarillo del
# renglón de la industria (desde «Concepto», como la VF) y el orden: total de las manufacturas,
# lugares 1 al de la industria y «Resto de las ramas». El EQUIPO WORD puede ajustar estas
# constantes sin tocar el código que dibuja.
LETRA_TABLA = "Arial"
COLOR_ENCABEZADO_TABLA = "#94DCF8"
COLOR_BORDE_TABLA = "#000000"
GROSOR_BORDE_TABLA = 0.75                 # puntos
COLOR_INDUSTRIA_TABLA = "#FFFF00"
COLOR_TEXTO_TABLA = "#000000"
PESO_ENCABEZADO_TABLA = "normal"          # la VF no pone el encabezado en negrita
ENCABEZADOS_TABLA = ("Lugar", "Concepto", "%")
ANCHO_TABLA = 6.5                         # pulgadas: el ancho con que el Word inserta los PNG de series
COLUMNAS_TABLA = (0.07, 0.85, 0.08)       # fracción del ancho: Lugar, Concepto, %
ALTO_RENGLON_TABLA = 0.15                 # pulgadas, como las tablas de Cemento26 y Hule26
ALTO_MAXIMO_TABLA = 6.8                   # pulgadas: el alto de la tabla en la p. 7 de la VF
LETRA_POR_RENGLON = 0.62                  # tamaño de la letra (puntos) = alto del renglón × 72 × esto
MARGEN_CELDA = 0.05                       # pulgadas a cada lado del texto
LUGAR_MAXIMO_VF = 59                      # la tabla más larga que muestra la VF (Calzado)
PNG_RANKING = "s03_ranking.png"

COLORES = ("#156082", "#E97132", "#196B24", "#0F9ED5", "#A02B93", "#4EA72E")
FUENTE = ["Arial", "Liberation Sans", "DejaVu Sans"]
MESES_CORTOS = ("Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep", "Oct", "Nov", "Dic")
DESDE_PRECIOS = "2020/01"           # ventana de las gráficas de precios (VF pp. 92 a 95)
ANCHO, ALTO, DPI = 7.5, 4.2, 300    # pulgadas: el Word la inserta a 6.5" de ancho
# Encabezado de la columna derivada de S2 (motores/series_pib.py, hoja_participacion).
PREFIJO_PARTICIPACION = "Participación de "
# Eje vertical automático de Excel, que es el que muestran las pp. 75 y 90 de la VF: empieza en 0 salvo
# que el mínimo pase de 5/6 del máximo; entonces empieza en mínimo − (máximo − mínimo) / 2, bajado a la
# marca del eje. Con Calzado da 0 en la p. 75 (101,521 < 5/6 de 144,636) y 6,000 en la p. 90 (6,699 >
# 5/6 de 7,940; 6,699 − 620.5 = 6,078.5 → 6,000). Es presentación, no cálculo: las cifras no cambian.
EJE_EXCEL_PROPORCION = 5 / 6
MARCAS_EJE = 11                     # marcas del eje vertical como las de la VF (0 a 160,000 de 20,000)
TAMANO_ETIQUETA = 5.5               # puntos, la cifra arriba de cada columna
# (PNG, hoja, qué columnas, desde, formato del eje, periodos entre marcas, leyenda, línea de
# cero). Leyenda None: sin leyenda.
GRAFICAS = (
    ("s01_pib_trimestral.png", sp.HOJA_S1, "series", None, "anio_trim", 3, None, False),
    ("s02_participacion.png", sp.HOJA_S2, "participacion", None, "anio_trim", 3, None, False),
    ("s04_emim_volumen.png", sm.HOJA_S4, "series", None, "anio_mes", 4, "arriba", False),
    ("s05_emim_personal.png", sm.HOJA_S5, "series", None, "anio_mes", 4, "abajo", False),
    ("s06_emim_remuneraciones.png", sm.HOJA_S6, "series", None, "anio_mes", 4, "abajo", False),
    ("s09_inpc_variacion.png", sm.HOJA_S9, "variacion", DESDE_PRECIOS, "mes_anio", 3, "abajo", True),
    ("s09_inpc_indice.png", sm.HOJA_S9, "series", DESDE_PRECIOS, "mes_anio", 3, "abajo", False),
    ("s10_inpp_variacion.png", sm.HOJA_S10, "variacion", DESDE_PRECIOS, "mes_anio", 3, "abajo", True),
    ("s10_inpp_indice.png", sm.HOJA_S10, "series", DESDE_PRECIOS, "mes_anio", 3, "abajo", False),
    # S7 y S8 (9 dic 2026): una sola columna, la que calcula la etapa 1b, elegida por el inicio de su
    # encabezado (motores/series_scnm.py); un año por marca.
    ("s07_puestos.png", ss.HOJA_S7, "prefijo:" + ss.ENCABEZADO_TOTAL_PUESTOS, None, "anio", 1, None, False),
    ("s08_remuneraciones_anuales.png", ss.HOJA_S8, "prefijo:" + ss.ENCABEZADO_REMUNERACION_REAL, None, "anio",
     1, None, False),
)
# Aspecto que no es el de línea con los colores en orden (maqueta VF pp. 4, 6, 75 y 90).
ASPECTO = {
    "s01_pib_trimestral.png": {"tipo": "barras", "color": COLORES[0], "miles": True},
    # Una participación se lee desde cero (la maqueta va de 0.0 a 1.4): así no exagera la caída.
    "s02_participacion.png": {"tipo": "lineas", "color": COLORES[1], "desde_cero": True},
    # S6, p. 91 (9 dic 2026; comparada con la VF de Calzado y la maqueta de Cemento): líneas con los
    # colores en orden, miles con coma y sin rejilla; eje automático de Excel (Cemento 0 a 70,000 de
    # 10,000, como su maqueta). Los meses, como la VF ("2018 Ene"), igual que s04 y s05.
    "s06_emim_remuneraciones.png": {"tipo": "lineas", "miles": True, "sin_rejilla": True, "eje": "excel"},
    # VF p. 75 (comparada el 9 dic 2026): columnas azules con la cifra arriba, miles con coma, eje desde
    # 0, años a 45 grados, sin rejilla.
    "s07_puestos.png": {"tipo": "barras", "color": COLORES[0], "miles": True, "etiquetas": True,
                        "rotacion": 45, "sin_rejilla": True, "ancho_barra": 0.75, "eje": "excel"},
    # VF p. 90: lo mismo con los años en vertical. Su eje va de 6,000 a 8,200, no desde 0: es el eje
    # automático de Excel (EJE_EXCEL_PROPORCION), que también da el 0 de la p. 75. Se usa la misma regla
    # para las dos, así cada industria tiene el eje que Excel le habría puesto.
    "s08_remuneraciones_anuales.png": {"tipo": "barras", "color": COLORES[0], "miles": True, "etiquetas": True,
                                       "rotacion": 90, "sin_rejilla": True, "ancho_barra": 0.75, "eje": "excel"},
}


def _plt():
    import matplotlib
    matplotlib.use("Agg")
    matplotlib.rcParams["font.family"] = "sans-serif"
    matplotlib.rcParams["font.sans-serif"] = FUENTE + list(matplotlib.rcParams["font.sans-serif"])
    import matplotlib.pyplot as plt
    return plt


def etiqueta_periodo(periodo, formato):
    """"2007/01" → "2007 Ene" (EMIM, VF p. 5) o "Ene 2020" (precios, VF p. 92); con formato
    "anio_trim", "1993/01" → "1993 1T" (PIB trimestral, VF pp. 4 y 6); otro texto se deja
    tal cual."""
    partes = str(periodo).split("/")
    if formato == "anio_trim":
        if len(partes) == 2 and partes[1].isdigit() and 1 <= int(partes[1]) <= 4:
            return f"{partes[0]} {int(partes[1])}T"
        return str(periodo)
    if len(partes) != 2 or not partes[1].isdigit() or not 1 <= int(partes[1]) <= 12:
        return str(periodo)
    mes = MESES_CORTOS[int(partes[1]) - 1]
    return f"{partes[0]} {mes}" if formato == "anio_mes" else f"{mes} {partes[0]}"


def eje_excel(valores):
    """(inferior, superior, paso) del eje vertical como lo pone Excel solo (VF pp. 75 y 90): desde 0
    salvo que el mínimo pase de EJE_EXCEL_PROPORCION del máximo, y entonces desde mínimo − (máximo −
    mínimo) / 2; paso de 1, 2 o 5 por potencia de 10 (Excel no usa 2.5); los dos extremos en marcas
    del eje, y una marca más arriba si el máximo queda a menos del 5 % del alto del eje del borde
    (cabe la cifra de la columna más alta). Calzado: 0 a 160,000 de 20,000 (p. 75) y 6,000 a 8,200
    de 200 (p. 90), los ejes de la VF. (None, None, None) si no hay valores positivos."""
    import math
    from matplotlib.ticker import MaxNLocator
    if not valores or max(valores) <= 0:
        return None, None, None
    minimo, maximo = min(valores), max(valores)
    inferior = 0 if minimo < EJE_EXCEL_PROPORCION * maximo else minimo - (maximo - minimo) / 2
    marcas = MaxNLocator(nbins=MARCAS_EJE - 1, steps=[1, 2, 5, 10]).tick_values(inferior, maximo)
    paso = marcas[1] - marcas[0]
    inferior = math.floor(inferior / paso) * paso
    superior = (math.floor(maximo / paso) + 1) * paso
    if superior - maximo < 0.05 * (superior - inferior):
        superior += paso
    return inferior, superior, paso


def leer_hoja(ws, columnas):
    """(periodos, [(etiqueta, valores)]) de una hoja de serie del Excel, o (None, motivo) si
    está "Sin datos" o no trae las columnas esperadas. columnas = "series" (entre Marca y
    Unidad), "variacion" (las derivadas, después de Unidad) o "participacion" (la derivada
    de S2, entre Marca y Unidad, cuyo encabezado empieza con PREFIJO_PARTICIPACION)."""
    filas = [list(f) for f in ws.iter_rows(values_only=True)]
    primera = str(filas[0][0]) if filas and filas[0] and filas[0][0] is not None else ""
    if not filas or primera.startswith(es.PREFIJO_SIN_DATOS.strip()):
        return None, primera or "hoja vacía"
    encabezados = [str(e) if e is not None else "" for e in filas[0]]
    if "Marca" not in encabezados or "Unidad" not in encabezados:
        return None, "la hoja no trae las columnas Marca y Unidad"
    j_marca, j_unidad = encabezados.index("Marca"), encabezados.index("Unidad")
    if columnas == "series":
        cols = [(encabezados[j], j) for j in range(j_marca + 1, j_unidad)
                if not encabezados[j].startswith(PREFIJO_PARTICIPACION)]
        # Notas de alcance (15 dic 2026, series_pib.py regla B): si la industria es la suma de varias
        # series, la gráfica es la de la suma; las series sumadas quedan en la hoja como respaldo.
        if any(n.startswith(sp.PREFIJO_SUMA) for n, _j in cols):
            cols = [(n, j) for n, j in cols if n.startswith(sp.PREFIJO_SUMA)]
    elif columnas == "participacion":
        cols = [(encabezados[j], j) for j in range(j_marca + 1, j_unidad)
                if encabezados[j].startswith(PREFIJO_PARTICIPACION)]
    elif columnas.startswith("prefijo:"):      # S7 y S8: la columna cuyo encabezado empieza así
        prefijo = columnas[len("prefijo:"):]
        cols = [(encabezados[j], j) for j in range(j_marca + 1, j_unidad) if encabezados[j].startswith(prefijo)]
    else:
        cols = [(e[len(es.PREFIJO_VARIACION):], j) for j, e in enumerate(encabezados)
                if j > j_unidad and e.startswith(es.PREFIJO_VARIACION)]
    if not cols:
        return None, f"la hoja no trae columnas de {columnas}"
    datos = [f for f in filas[1:] if f and f[0] is not None]
    periodos = [str(f[0]) for f in datos]
    numero = lambda v: v if isinstance(v, (int, float)) and not isinstance(v, bool) else None
    return periodos, [(nombre, [numero(f[j]) for f in datos]) for nombre, j in cols]


def _dibujar(ruta, periodos, series, formato, cada, leyenda, linea_cero, aspecto=None):
    aspecto = aspecto or {}
    plt = _plt()
    fig, ax = plt.subplots(figsize=(ANCHO, ALTO), dpi=DPI)
    x = list(range(len(periodos)))
    barras = aspecto.get("tipo") == "barras"
    for k, (nombre, valores) in enumerate(series):
        color = aspecto.get("color", COLORES[k % len(COLORES)])
        if barras:     # un hueco es una columna que no se dibuja, nunca un 0
            columnas = ax.bar(x, [v if v is not None else float("nan") for v in valores],
                              width=aspecto.get("ancho_barra", 0.6), label=nombre, color=color)
            if aspecto.get("etiquetas"):   # la cifra de la hoja arriba de cada columna; un hueco, sin cifra
                ax.bar_label(columnas, labels=[f"{v:,.0f}" if v is not None else "" for v in valores],
                             fontsize=TAMANO_ETIQUETA, padding=1.5, color="#404040")
        else:
            ax.plot(x, valores, label=nombre, color=color, linewidth=1.2)
    if linea_cero:
        ax.axhline(0, color="black", linewidth=1.0)
    marcas = list(range(0, len(periodos), cada))
    vertical = formato == "anio_mes" or barras
    rotacion = aspecto.get("rotacion", 90 if vertical else 45)
    # Años a 45 grados de S7 (VF p. 75): el final de cada año queda bajo su columna ("anchor"). Las
    # demás PNG conservan el giro que ya tenían.
    modo_giro = "anchor" if aspecto.get("rotacion") == 45 else "default"
    ax.set_xticks(marcas)
    ax.set_xticklabels([etiqueta_periodo(periodos[i], formato) for i in marcas], rotation=rotacion,
                       ha="right" if rotacion == 45 else "center", rotation_mode=modo_giro, fontsize=5.5)
    ax.tick_params(axis="y", labelsize=7)
    if aspecto.get("miles"):
        from matplotlib.ticker import FuncFormatter
        ax.yaxis.set_major_formatter(FuncFormatter(lambda v, _pos: f"{v:,.0f}"))
    if aspecto.get("desde_cero"):
        ax.set_ylim(bottom=0)
    if aspecto.get("eje") == "excel":
        inferior, superior, paso = eje_excel([v for _n, valores in series for v in valores if v is not None])
        if paso:
            from matplotlib.ticker import MultipleLocator
            ax.set_ylim(inferior, superior)
            ax.yaxis.set_major_locator(MultipleLocator(paso))
    ax.set_xlim(-0.5, len(periodos) - 0.5)
    for lado in ("top", "right"):
        ax.spines[lado].set_visible(False)
    if not aspecto.get("sin_rejilla"):
        ax.grid(axis="y", color="#E0E0E0", linewidth=0.5)
    if leyenda == "arriba":
        ax.legend(loc="lower left", bbox_to_anchor=(0.1, 1.0), frameon=False, fontsize=7, ncol=1)
    elif leyenda == "abajo":
        ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.22), frameon=False, fontsize=7, ncol=1)
    fig.tight_layout()
    fig.savefig(ruta, facecolor="white", bbox_inches="tight")
    plt.close(fig)


def _vacio(v):
    return v is None or (isinstance(v, str) and not v.strip())


def leer_ranking(ws):
    """(datos, "") de la hoja S3_Ranking_ramas, o (None, motivo) si está "Sin datos" o no trae lo
    que necesita la tabla. Columnas por su encabezado. datos: renglones [(lugar, concepto, %,
    es_industria)] del 1 al de la industria, total (concepto, %), resto (concepto, %) o None."""
    filas = [list(f) for f in ws.iter_rows(values_only=True)]
    primera = str(filas[0][0]) if filas and filas[0] and filas[0][0] is not None else ""
    if not filas or primera.startswith(es.PREFIJO_SIN_DATOS.strip()):
        return None, primera or "hoja vacía"
    encabezados = [str(e).strip() if e is not None else "" for e in filas[0]]
    # La columna del concepto se llama «Rama» o, en el ranking por subsectores (maqueta de Textil,
    # 15 dic 2026), «Subsector».
    encabezados = ["Rama" if e == "Subsector" else e for e in encabezados]
    necesarios = ("Lugar", "Código", "Rama", "Participación %", "Industria")
    faltan = [n for n in necesarios if n not in encabezados]
    if faltan:
        return None, f"la hoja no trae las columnas {faltan}"
    j = {n: encabezados.index(n) for n in necesarios}

    def celda(f, n):
        return f[j[n]] if j[n] < len(f) else None

    cuerpo, pie, en_pie = [], [], False
    for f in filas[1:]:
        if all(_vacio(v) for v in f):
            if cuerpo and not en_pie:
                en_pie = True
                continue
            break                                   # después del pie viene la nota de origen
        (pie if en_pie else cuerpo).append(f)
    pie = [f for f in pie if not _vacio(celda(f, "Rama"))]       # la nota solo ocupa la columna A
    marcadas = [i for i, f in enumerate(cuerpo) if celda(f, "Industria") == ss.MARCA_INDUSTRIA]
    if len(marcadas) != 1:
        return None, f"la hoja marca {len(marcadas)} ramas como la industria; tiene que marcar una"
    total = next((f for f in pie if celda(f, "Código") == ss.TOTAL_MANUFACTURAS), None)
    if total is None:
        return None, f"la hoja no trae en su pie el total {ss.TOTAL_MANUFACTURAS}"
    resto = next((f for f in pie if celda(f, "Rama") == ss.RESTO), None)
    # Con «Resto» en el pie, la tabla va del lugar 1 al de la industria y el resto (VF p. 7); sin él
    # van todos los renglones de la hoja (la industria es la última, o la maqueta de Textil, que los
    # muestra todos). Un renglón sin código (la industria como suma) va solo con su nombre.
    hasta = marcadas[0] + 1 if resto else len(cuerpo)
    renglones = [(celda(f, "Lugar"),
                  f"{celda(f, 'Código')} - {celda(f, 'Rama')}" if not _vacio(celda(f, "Código")) else celda(f, "Rama"),
                  celda(f, "Participación %"), i == marcadas[0]) for i, f in enumerate(cuerpo[:hasta])]
    return {"renglones": renglones,
            "total": (f"{celda(total, 'Código')} - {celda(total, 'Rama')}", celda(total, "Participación %")),
            "resto": (ss.RESTO, celda(resto, "Participación %")) if resto else None,
            "lugar": celda(cuerpo[marcadas[0]], "Lugar")}, ""


def _familia_tabla():
    """LETRA_TABLA si está instalada; si no, la primera de FUENTE que lo esté (una sola, para que
    matplotlib no avise en cada texto por las que faltan)."""
    from matplotlib import font_manager
    instaladas = {f.name for f in font_manager.fontManager.ttflist}
    return next((n for n in [LETRA_TABLA] + FUENTE if n in instaladas), "sans-serif")


def _partir(texto, ancho, tamano, fig, familia):
    """Líneas del texto que caben en `ancho` pulgadas con la letra de la tabla."""
    renderer = fig.canvas.get_renderer()
    lineas, actual = [], ""
    for palabra in str(texto).split():
        prueba = f"{actual} {palabra}".strip()
        t = fig.text(0, 0, prueba, fontsize=tamano, family=familia)
        cabe = t.get_window_extent(renderer).width / fig.dpi <= ancho
        t.remove()
        if cabe or not actual:
            actual = prueba
        else:
            lineas.append(actual)
            actual = palabra
    return lineas + [actual]


def _dibujar_ranking(ruta, datos):
    """Dibuja la tabla de la p. 7. Devuelve (alto en pulgadas, alto del renglón, tamaño de letra)."""
    plt = _plt()
    from matplotlib.patches import Rectangle
    filas = [("encabezado",) + ENCABEZADOS_TABLA, ("total", "") + tuple(datos["total"])]
    filas += [("industria" if es_ind else "rama", str(lugar), concepto, pct)
              for lugar, concepto, pct, es_ind in datos["renglones"]]
    if datos["resto"]:
        filas.append(("resto", "") + tuple(datos["resto"]))
    x0, x1 = COLUMNAS_TABLA[0] * ANCHO_TABLA, (COLUMNAS_TABLA[0] + COLUMNAS_TABLA[1]) * ANCHO_TABLA
    fig = plt.figure(figsize=(ANCHO_TABLA, 1), dpi=DPI)
    familia = _familia_tabla()
    alto_renglon = ALTO_RENGLON_TABLA
    for _vuelta in range(4):        # renglones más bajos → letra más chica → menos líneas
        tamano = alto_renglon * 72 * LETRA_POR_RENGLON
        lineas = [_partir(f[2], x1 - x0 - 2 * MARGEN_CELDA, tamano, fig, familia) for f in filas]
        alto = sum(len(l) for l in lineas) * alto_renglon
        if alto <= ALTO_MAXIMO_TABLA + 1e-9:
            break
        alto_renglon = ALTO_MAXIMO_TABLA / sum(len(l) for l in lineas)
    fig.set_size_inches(ANCHO_TABLA, alto)
    ax = fig.add_axes([0, 0, 1, 1])
    ax.set_xlim(0, ANCHO_TABLA)
    ax.set_ylim(alto, 0)
    ax.axis("off")
    letra = {"fontsize": tamano, "family": familia, "color": COLOR_TEXTO_TABLA, "va": "center"}
    y = 0.0
    for (tipo, lugar, concepto, pct), partes in zip(filas, lineas):
        h = len(partes) * alto_renglon
        if tipo == "encabezado":
            ax.add_patch(Rectangle((0, y), ANCHO_TABLA, h, facecolor=COLOR_ENCABEZADO_TABLA,
                                   edgecolor=COLOR_BORDE_TABLA, linewidth=GROSOR_BORDE_TABLA))
            for x in (x0, x1):
                ax.plot([x, x], [y, y + h], color=COLOR_BORDE_TABLA, linewidth=GROSOR_BORDE_TABLA)
        elif tipo == "industria":
            ax.add_patch(Rectangle((x0, y), ANCHO_TABLA - x0, h, facecolor=COLOR_INDUSTRIA_TABLA,
                                   edgecolor="none"))
        peso = PESO_ENCABEZADO_TABLA if tipo == "encabezado" else "normal"
        centro = y + h / 2
        ax.text(x0 / 2, centro, lugar, ha="center", fontweight=peso, **letra)
        texto_pct = pct if isinstance(pct, str) else f"{pct:.1f}"
        if tipo == "encabezado":
            ax.text(ANCHO_TABLA - (ANCHO_TABLA - x1) / 2, centro, texto_pct, ha="center", fontweight=peso, **letra)
        else:
            ax.text(ANCHO_TABLA - MARGEN_CELDA, centro, texto_pct, ha="right", **letra)
        for k, linea in enumerate(partes):
            yk = y + (k + 0.5) * alto_renglon
            if tipo in ("encabezado", "total"):          # la VF centra el encabezado y el total
                ax.text((x0 + x1) / 2, yk, linea, ha="center", fontweight=peso, **letra)
            else:
                ax.text(x0 + MARGEN_CELDA, yk, linea, ha="left", **letra)
        y += h
    fig.savefig(ruta, dpi=DPI, facecolor="white")
    plt.close(fig)
    return alto, alto_renglon, tamano


def generar_graficas_series(ruta_excel, carpeta=None, cortes=None):
    """Dibuja los PNG de la familia mensual a partir del Excel de series. carpeta: por
    omisión `graficas/` junto al Excel. cortes: {nombre del PNG: último periodo} para
    dibujar solo hasta ese mes (lo usa la prueba contra la maqueta VF, cada página con su
    fecha de corte; en la corrida normal no hay corte: siempre el último periodo publicado).
    Devuelve (generados, avisos, datos): un PNG que no se puede dibujar no se genera y se
    avisa; en `datos` va lo dibujado (series, primer y último periodo, último valor de cada
    serie) para que las pruebas lo comparen."""
    ruta_excel = Path(ruta_excel)
    destino = Path(carpeta) if carpeta else ruta_excel.parent / "graficas"
    destino.mkdir(parents=True, exist_ok=True)
    for png in [g[0] for g in GRAFICAS] + [PNG_RANKING]:     # nunca dejar un PNG de otra corrida
        (destino / png).unlink(missing_ok=True)
    cortes = cortes or {}
    generados, avisos, datos = [], [], {}
    wb = load_workbook(ruta_excel, read_only=True, data_only=True)
    try:
        for png, hoja, columnas, desde, formato, cada, leyenda, linea_cero in GRAFICAS:
            if hoja not in wb.sheetnames:
                avisos.append(f"{png} no se generó: el Excel no trae la hoja {hoja}")
                continue
            periodos, series = leer_hoja(wb[hoja], columnas)
            if periodos is None:
                avisos.append(f"{png} no se generó: {hoja}: {series}")
                continue
            hasta = cortes.get(png)
            idx = [i for i, p in enumerate(periodos)
                   if (desde is None or p >= desde) and (hasta is None or p <= hasta)]
            if not idx:
                avisos.append(f"{png} no se generó: {hoja} no tiene periodos en la ventana")
                continue
            periodos = [periodos[i] for i in idx]
            series = [(n, [v[i] for i in idx]) for n, v in series]
            _dibujar(destino / png, periodos, series, formato, cada, leyenda, linea_cero, ASPECTO.get(png))
            generados.append(png)
            datos[png] = {"hoja": hoja, "series": [n for n, _ in series], "primer": periodos[0],
                          "ultimo": periodos[-1], "ultimos": {n: v[-1] for n, v in series}}
        # s03: la tabla del ranking de las ramas (p. 7).
        if ss.HOJA_S3 not in wb.sheetnames:
            avisos.append(f"{PNG_RANKING} no se generó: el Excel no trae la hoja {ss.HOJA_S3}")
        else:
            ranking, motivo = leer_ranking(wb[ss.HOJA_S3])
            if ranking is None:
                avisos.append(f"{PNG_RANKING} no se generó: {ss.HOJA_S3}: {motivo}")
            else:
                if ranking["lugar"] > LUGAR_MAXIMO_VF:
                    avisos.append(f"{PNG_RANKING}: la industria está en el lugar {ranking['lugar']}; la tabla "
                                  f"lista todos los lugares hasta ella (regla de la VF) y pasa del lugar "
                                  f"{LUGAR_MAXIMO_VF}, lo más largo que muestra la VF: revisar que se lea")
                alto, alto_renglon, tamano = _dibujar_ranking(destino / PNG_RANKING, ranking)
                generados.append(PNG_RANKING)
                datos[PNG_RANKING] = dict(ranking, hoja=ss.HOJA_S3, series=[c for _l, c, _p, _i in ranking["renglones"]],
                                          alto=alto, alto_renglon=alto_renglon, tamano_letra=tamano)
    finally:
        wb.close()
    return generados, avisos, datos
