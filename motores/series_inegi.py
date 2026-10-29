# -*- coding: utf-8 -*-
"""Armado del libro Excel de series EMIM para Calzado, SCIAN 3162."""

from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

from motores.lector_emim_xlsx import leer_emim_conjunto
from motores.series_mensuales import (
    CODIGOS_BASE,
    CODIGOS_CLASE,
    DESCRIPCIONES,
    INDICE_PERSONAL,
    INDICE_PRODUCCION,
    preparar_series_emim,
)


NOMBRE_HOJA = "Tabulado"
NOMBRE_ARCHIVO = "Series_Calzado_Resultados.xlsx"
ENCABEZADOS_VALIDACION = [
    "Archivo fuente",
    "Hoja fuente",
    "Indicador",
    "Código SCIAN",
    "Descripción SCIAN",
    "Unidad",
    "Observaciones numéricas",
    "Primer periodo",
    "Último periodo",
    "Periodos faltantes",
    "Periodos faltantes en variación publicada",
    "Periodos sin columna",
    "Faltantes: guion",
    "Faltantes: celdas vacías",
    "No disponibles (ND/NC)",
    "Valores inválidos",
    "Filas duplicadas",
    "Periodo comparado",
    "Variación calculada (%)",
    "Variación INEGI (%)",
    "Diferencia (pp)",
    "Estado de serie",
    "Estado de comparación",
    "Detalle",
]


def _ajustar_hoja(hoja, encabezado=True):
    hoja.freeze_panes = "A2" if encabezado else "A1"
    hoja.sheet_view.showGridLines = False
    if encabezado and hoja.max_column:
        hoja.auto_filter.ref = hoja.dimensions
        for celda in hoja[1]:
            celda.font = Font(bold=True, color="FFFFFF")
            celda.fill = PatternFill("solid", fgColor="156082")
            celda.alignment = Alignment(wrap_text=True, vertical="center")
        hoja.row_dimensions[1].height = 30
    for columna in hoja.columns:
        letra = columna[0].column_letter
        ancho = max(
            (len(str(celda.value)) for celda in columna if celda.value is not None),
            default=10,
        )
        hoja.column_dimensions[letra].width = min(max(ancho + 2, 12), 52)


def _escribir_hoja_series(hoja, nombre_hoja, codigos, periodos, resultado):
    indicador = (
        INDICE_PRODUCCION if nombre_hoja == "S4_EMIM_volumen"
        else INDICE_PERSONAL
    )
    unidades = {
        resultado.series[(indicador, codigo)].unidad
        for codigo in codigos
        if resultado.series[(indicador, codigo)].unidad
    }
    if len(unidades) > 1:
        raise ValueError(
            f"Las series de {nombre_hoja} tienen unidades incompatibles: "
            + ", ".join(sorted(unidades))
        )
    unidad = next(iter(unidades), "")
    encabezados = ["Periodo"]
    encabezados.extend(
        f"{codigo} - {resultado.series[(indicador, codigo)].descripcion_scian or DESCRIPCIONES[codigo]}"
        for codigo in codigos
    )
    encabezados.append("Unidad")
    hoja.append(encabezados)

    for periodo in periodos:
        fila = [periodo]
        for codigo in codigos:
            fila.append(resultado.series[(indicador, codigo)].valores.get(periodo))
        fila.append(unidad)
        hoja.append(fila)

    _ajustar_hoja(hoja)


def _escribir_oraciones(hoja, oraciones):
    hoja.append([
        "Sección del Word", "Rótulo", "Valor", "Regla", "Origen (serie, periodo)"
    ])
    for fila in oraciones:
        hoja.append([
            fila["seccion"],
            fila["rotulo"],
            fila["valor"],
            fila["regla"],
            fila["origen"],
        ])
    _ajustar_hoja(hoja)


def _escribir_validacion(hoja, archivo, nombre_hoja, filas):
    hoja.append(ENCABEZADOS_VALIDACION)
    for fila in filas:
        hoja.append([
            Path(archivo).name,
            nombre_hoja,
            fila["indicador"],
            fila["codigo"],
            fila["descripcion"],
            fila["unidad"],
            fila["observaciones"],
            fila["primer_periodo"],
            fila["ultimo_periodo"],
            fila["periodos_faltantes"],
            fila["periodos_faltantes_variacion"],
            fila["periodos_sin_columna"],
            fila["faltantes_guion"],
            fila["faltantes_vacios"],
            fila["no_disponibles"],
            fila["valores_invalidos"],
            fila["filas_duplicadas"],
            fila["periodo_comparado"],
            float(fila["variacion_calculada"])
            if fila["variacion_calculada"] is not None else None,
            fila["variacion_inegi"],
            fila["diferencia_pp"],
            fila["estado_serie"],
            fila["estado_comparacion"],
            fila["detalle"],
        ])
    _ajustar_hoja(hoja)


def generar_excel_emim(ruta_xlsx, salida):
    """Genera S4/S5, Oraciones y Validacion a partir del tabulado XLSX externo."""
    indicadores = [INDICE_PRODUCCION, INDICE_PERSONAL]
    codigos = [*CODIGOS_BASE, *CODIGOS_CLASE]
    lectura = leer_emim_conjunto(
        ruta_xlsx,
        codigos=codigos,
        nombre_hoja=NOMBRE_HOJA,
        indicadores=indicadores,
    )
    resultado = preparar_series_emim(lectura)

    libro = Workbook()
    libro.remove(libro.active)
    for nombre in ("S4_EMIM_volumen", "S5_EMIM_personal"):
        hoja = libro.create_sheet(nombre)
        _escribir_hoja_series(
            hoja,
            nombre,
            resultado.columnas[nombre],
            resultado.periodos,
            resultado,
        )
    _escribir_oraciones(libro.create_sheet("Oraciones"), resultado.oraciones)
    _escribir_validacion(
        libro.create_sheet("Validacion"),
        lectura.archivo,
        lectura.hoja,
        resultado.validacion,
    )

    ruta_salida = Path(salida)
    ruta_salida.parent.mkdir(parents=True, exist_ok=True)
    libro.save(ruta_salida)
    return ruta_salida, resultado.avisos
