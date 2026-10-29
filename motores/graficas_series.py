# -*- coding: utf-8 -*-
"""Gráficas PNG de las series EMIM del producto de Calzado."""

from pathlib import Path

from openpyxl import load_workbook


NOMBRES_GRAFICAS = {
    "S4_EMIM_volumen": "s04_emim_volumen.png",
    "S5_EMIM_personal": "s05_emim_personal.png",
}
COLORES = ("#156082", "#E97132", "#196B24", "#0F9ED5")


def _plt():
    import matplotlib

    matplotlib.use("Agg")
    matplotlib.rcParams["font.family"] = "sans-serif"
    matplotlib.rcParams["font.sans-serif"] = [
        "Arial", "Liberation Sans", "DejaVu Sans"
    ] + list(matplotlib.rcParams["font.sans-serif"])
    import matplotlib.pyplot as plt

    return plt


def _leer_tabla(hoja):
    encabezados = [celda.value for celda in hoja[1]]
    if len(encabezados) < 3 or encabezados[0] != "Periodo":
        raise ValueError(f"La hoja {hoja.title} no cumple el contrato de series.")
    periodos = []
    columnas = {encabezado: [] for encabezado in encabezados[1:-1]}
    for fila in hoja.iter_rows(min_row=2, values_only=True):
        if fila[0] is None:
            continue
        periodos.append(str(fila[0]))
        for indice, encabezado in enumerate(encabezados[1:-1], start=1):
            valor = fila[indice]
            columnas[encabezado].append(
                float(valor) if isinstance(valor, (int, float)) else None
            )
    unidad = next(
        (str(fila[-1]) for fila in hoja.iter_rows(min_row=2, values_only=True)
         if fila[-1] not in (None, "")),
        "",
    )
    return periodos, columnas, unidad


def _dibujar(plt, ruta, periodos, columnas, unidad, nombre_archivo):
    series_con_datos = {
        nombre: valores for nombre, valores in columnas.items()
        if any(valor is not None for valor in valores)
    }
    if not periodos or not series_con_datos:
        raise ValueError(
            f"No hay observaciones para generar la gráfica {nombre_archivo}."
        )

    figura, eje = plt.subplots(figsize=(10.5, 5.2))
    posiciones = list(range(len(periodos)))
    for indice, (nombre, valores) in enumerate(series_con_datos.items()):
        eje.plot(
            posiciones,
            valores,
            label=nombre,
            color=COLORES[indice % len(COLORES)],
            linewidth=1.8,
        )
    paso = max(1, (len(periodos) + 11) // 12)
    marcas = list(range(0, len(periodos), paso))
    if marcas[-1] != len(periodos) - 1:
        marcas.append(len(periodos) - 1)
    eje.set_xticks(marcas)
    eje.set_xticklabels(
        [periodos[indice] for indice in marcas],
        rotation=45,
        ha="right",
    )
    eje.set_ylabel(unidad)
    eje.grid(axis="y", color="#D9E2F3", linewidth=0.7)
    eje.spines["top"].set_visible(False)
    eje.spines["right"].set_visible(False)
    eje.legend(loc="best", frameon=False)
    figura.tight_layout()
    figura.savefig(ruta, dpi=300, facecolor="white", bbox_inches="tight")
    plt.close(figura)


def generar_graficas_emim(ruta_xlsx, carpeta_salida):
    """Genera S4/S5 como PNG sin títulos ni rangos de filas fijos."""
    carpeta = Path(carpeta_salida)
    carpeta.mkdir(parents=True, exist_ok=True)
    plt = _plt()
    generadas = []
    libro = load_workbook(ruta_xlsx, read_only=True, data_only=True)
    try:
        for nombre_hoja, nombre_archivo in NOMBRES_GRAFICAS.items():
            if nombre_hoja not in libro.sheetnames:
                raise ValueError(f"No existe la hoja {nombre_hoja} en el Excel de series.")
            periodos, columnas, unidad = _leer_tabla(libro[nombre_hoja])
            ruta = carpeta / nombre_archivo
            _dibujar(plt, ruta, periodos, columnas, unidad, nombre_archivo)
            generadas.append(ruta)
    finally:
        libro.close()
    return generadas
