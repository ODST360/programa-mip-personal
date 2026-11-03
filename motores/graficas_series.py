# -*- coding: utf-8 -*-
"""
GRÁFICAS PNG DEL EXCEL DE SERIES (paso 1b, familia mensual; EQUIPO EXCEL)
=========================================================================
Contrato: prompts/07_Series_INEGI.md, "Gráficas"; plan de trabajo del 2 nov 2026, paso 2.
Nombres y carpeta, los que busca el Word (word/series.py, IMAGENES_SERIES):
`resultados/<Industria>/Series/graficas/`.

    PNG                         Hoja del Excel           Qué dibuja                    Página VF
    s04_emim_volumen.png        S4_EMIM_volumen          índices, toda la serie        5
    s05_emim_personal.png       S5_EMIM_personal         índices, toda la serie        76
    s06_emim_remuneraciones.png S6_EMIM_remuneraciones   (hoy "Sin datos": no se dibuja) 91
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
"""
from pathlib import Path

from openpyxl import load_workbook

import excel_series as es
import series_mensuales as sm

COLORES = ("#156082", "#E97132", "#196B24", "#0F9ED5", "#A02B93", "#4EA72E")
FUENTE = ["Arial", "Liberation Sans", "DejaVu Sans"]
MESES_CORTOS = ("Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep", "Oct", "Nov", "Dic")
DESDE_PRECIOS = "2020/01"           # ventana de las gráficas de precios (VF pp. 92 a 95)
ANCHO, ALTO, DPI = 7.5, 4.2, 300    # pulgadas: el Word la inserta a 6.5" de ancho
# (PNG, hoja, qué columnas, desde, formato del eje, meses entre marcas, leyenda, línea de cero)
GRAFICAS = (
    ("s04_emim_volumen.png", sm.HOJA_S4, "series", None, "anio_mes", 4, "arriba", False),
    ("s05_emim_personal.png", sm.HOJA_S5, "series", None, "anio_mes", 4, "abajo", False),
    ("s06_emim_remuneraciones.png", sm.HOJA_S6, "series", None, "anio_mes", 4, "abajo", False),
    ("s09_inpc_variacion.png", sm.HOJA_S9, "variacion", DESDE_PRECIOS, "mes_anio", 3, "abajo", True),
    ("s09_inpc_indice.png", sm.HOJA_S9, "series", DESDE_PRECIOS, "mes_anio", 3, "abajo", False),
    ("s10_inpp_variacion.png", sm.HOJA_S10, "variacion", DESDE_PRECIOS, "mes_anio", 3, "abajo", True),
    ("s10_inpp_indice.png", sm.HOJA_S10, "series", DESDE_PRECIOS, "mes_anio", 3, "abajo", False),
)


def _plt():
    import matplotlib
    matplotlib.use("Agg")
    matplotlib.rcParams["font.family"] = "sans-serif"
    matplotlib.rcParams["font.sans-serif"] = FUENTE + list(matplotlib.rcParams["font.sans-serif"])
    import matplotlib.pyplot as plt
    return plt


def etiqueta_periodo(periodo, formato):
    """"2007/01" → "2007 Ene" (EMIM, VF p. 5) o "Ene 2020" (precios, VF p. 92); otro texto
    se deja tal cual."""
    partes = str(periodo).split("/")
    if len(partes) != 2 or not partes[1].isdigit() or not 1 <= int(partes[1]) <= 12:
        return str(periodo)
    mes = MESES_CORTOS[int(partes[1]) - 1]
    return f"{partes[0]} {mes}" if formato == "anio_mes" else f"{mes} {partes[0]}"


def leer_hoja(ws, columnas):
    """(periodos, [(etiqueta, valores)]) de una hoja de serie del Excel, o (None, motivo) si
    está "Sin datos" o no trae las columnas esperadas. columnas = "series" (entre Marca y
    Unidad) o "variacion" (las derivadas, después de Unidad)."""
    filas = [list(f) for f in ws.iter_rows(values_only=True)]
    primera = str(filas[0][0]) if filas and filas[0] and filas[0][0] is not None else ""
    if not filas or primera.startswith(es.PREFIJO_SIN_DATOS.strip()):
        return None, primera or "hoja vacía"
    encabezados = [str(e) if e is not None else "" for e in filas[0]]
    if "Marca" not in encabezados or "Unidad" not in encabezados:
        return None, "la hoja no trae las columnas Marca y Unidad"
    j_marca, j_unidad = encabezados.index("Marca"), encabezados.index("Unidad")
    if columnas == "series":
        cols = [(encabezados[j], j) for j in range(j_marca + 1, j_unidad)]
    else:
        cols = [(e[len(es.PREFIJO_VARIACION):], j) for j, e in enumerate(encabezados)
                if j > j_unidad and e.startswith(es.PREFIJO_VARIACION)]
    if not cols:
        return None, f"la hoja no trae columnas de {columnas}"
    datos = [f for f in filas[1:] if f and f[0] is not None]
    periodos = [str(f[0]) for f in datos]
    numero = lambda v: v if isinstance(v, (int, float)) and not isinstance(v, bool) else None
    return periodos, [(nombre, [numero(f[j]) for f in datos]) for nombre, j in cols]


def _dibujar(ruta, periodos, series, formato, cada, leyenda, linea_cero):
    plt = _plt()
    fig, ax = plt.subplots(figsize=(ANCHO, ALTO), dpi=DPI)
    x = list(range(len(periodos)))
    for k, (nombre, valores) in enumerate(series):
        ax.plot(x, valores, label=nombre, color=COLORES[k % len(COLORES)], linewidth=1.2)
    if linea_cero:
        ax.axhline(0, color="black", linewidth=1.0)
    marcas = list(range(0, len(periodos), cada))
    ax.set_xticks(marcas)
    ax.set_xticklabels([etiqueta_periodo(periodos[i], formato) for i in marcas],
                       rotation=90 if formato == "anio_mes" else 45,
                       ha="center" if formato == "anio_mes" else "right", fontsize=5.5)
    ax.tick_params(axis="y", labelsize=7)
    ax.set_xlim(-0.5, len(periodos) - 0.5)
    for lado in ("top", "right"):
        ax.spines[lado].set_visible(False)
    ax.grid(axis="y", color="#E0E0E0", linewidth=0.5)
    if leyenda == "arriba":
        ax.legend(loc="lower left", bbox_to_anchor=(0.1, 1.0), frameon=False, fontsize=7, ncol=1)
    else:
        ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.22), frameon=False, fontsize=7, ncol=1)
    fig.tight_layout()
    fig.savefig(ruta, facecolor="white", bbox_inches="tight")
    plt.close(fig)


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
    for png, *_ in GRAFICAS:                     # nunca dejar un PNG de otra corrida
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
            _dibujar(destino / png, periodos, series, formato, cada, leyenda, linea_cero)
            generados.append(png)
            datos[png] = {"hoja": hoja, "series": [n for n, _ in series], "primer": periodos[0],
                          "ultimo": periodos[-1], "ultimos": {n: v[-1] for n, v in series}}
    finally:
        wb.close()
    return generados, avisos, datos
