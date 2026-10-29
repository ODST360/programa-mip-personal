# -*- coding: utf-8 -*-
"""Cálculos y controles de las series mensuales EMIM de la primera fase."""

from dataclasses import dataclass
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from typing import Dict, List, Optional, Tuple

from motores.lector_emim_xlsx import ResultadoEMIMConjunto, SerieEMIM


INDICE_PRODUCCION = "Índice de volumen físico de la producción"
INDICE_PERSONAL = "Índice de personal ocupado total"
INDICADORES_EMIM = (INDICE_PRODUCCION, INDICE_PERSONAL)
CODIGOS_BASE = ("31-33", "3162")
CODIGOS_CLASE = ("316211", "316213")
DESCRIPCIONES = {
    "31-33": "Industrias manufactureras",
    "3162": "Fabricación de calzado",
    "316211": "Fabricación de calzado con corte de piel y cuero",
    "316213": "Fabricación de calzado de plástico",
}
TOLERANCIA_VARIACION = Decimal("0.1")
REGLA_VARIACION = (
    "(valor del mes / valor del mismo mes del año anterior - 1) × 100; "
    "redondeo a un decimal"
)


@dataclass
class ResultadoSeriesMensuales:
    periodos: List[str]
    columnas: Dict[str, List[str]]
    series: Dict[Tuple[str, str], SerieEMIM]
    variaciones: Dict[Tuple[str, str], SerieEMIM]
    oraciones: List[dict]
    validacion: List[dict]
    avisos: List[str]


def _orden_periodo(periodo):
    anio, mes = periodo.split("/")
    return int(anio), int(mes)


def _periodo_anterior(periodo):
    anio, mes = _orden_periodo(periodo)
    return f"{anio - 1:04d}/{mes:02d}"


def _variacion(valor_actual, valor_anterior):
    try:
        actual = Decimal(str(valor_actual))
        anterior = Decimal(str(valor_anterior))
    except (InvalidOperation, ValueError):
        return None
    if anterior == 0:
        return None
    resultado = ((actual / anterior) - Decimal("1")) * Decimal("100")
    return resultado.quantize(Decimal("0.1"), rounding=ROUND_HALF_UP)


def calcular_variacion_anual(serie, periodo):
    """Calcula la variación interanual únicamente cuando existen ambos índices."""
    anterior = _periodo_anterior(periodo)
    if periodo not in serie.valores or anterior not in serie.valores:
        return None
    return _variacion(serie.valores[periodo], serie.valores[anterior])


def _codigos_por_indicador(resultado, indicador):
    publicados = [
        codigo for codigo in CODIGOS_CLASE
        if resultado.series[(indicador, codigo)].variable_origen
        or resultado.series[(indicador, codigo)].duplicados
    ]
    return [*CODIGOS_BASE, *publicados]


def _ultimo_periodo_comparable(serie):
    periodos = sorted(serie.valores, key=_orden_periodo, reverse=True)
    for periodo in periodos:
        if _periodo_anterior(periodo) in serie.valores:
            return periodo
    return None


def _fila_validacion(indicador, codigo, serie, variacion, periodo_comparable):
    valor_calculado = (
        calcular_variacion_anual(serie, periodo_comparable)
        if periodo_comparable else None
    )
    valor_publicado = (
        variacion.valores.get(periodo_comparable)
        if periodo_comparable and variacion.variable_origen else None
    )
    if valor_calculado is None or valor_publicado is None:
        estado_comparacion = "NO DISPONIBLE"
        diferencia = None
    else:
        diferencia = abs(valor_calculado - Decimal(str(valor_publicado)))
        estado_comparacion = (
            "COINCIDE" if diferencia <= TOLERANCIA_VARIACION else "DIFIERE"
        )

    if not serie.variable_origen:
        estado_serie = "NO PUBLICADA"
    elif serie.duplicados or variacion.duplicados:
        estado_serie = "DUPLICADA"
    elif (
        serie.faltantes
        or serie.faltantes_invalidos
        or serie.discrepancias
        or variacion.faltantes
        or variacion.faltantes_invalidos
    ):
        estado_serie = "AVISO"
    else:
        estado_serie = "OK"

    detalle = [*serie.discrepancias, *variacion.discrepancias]
    return {
        "indicador": indicador,
        "codigo": codigo,
        "descripcion": serie.descripcion_scian or DESCRIPCIONES[codigo],
        "unidad": serie.unidad,
        "observaciones": len(serie.valores),
        "primer_periodo": min(serie.valores, key=_orden_periodo) if serie.valores else None,
        "ultimo_periodo": max(serie.valores, key=_orden_periodo) if serie.valores else None,
        "periodos_faltantes": ", ".join(serie.faltantes),
        "periodos_faltantes_variacion": ", ".join(variacion.faltantes),
        "periodos_sin_columna": "",
        "faltantes_guion": serie.faltantes_guion + variacion.faltantes_guion,
        "faltantes_vacios": serie.faltantes_vacios + variacion.faltantes_vacios,
        "no_disponibles": (
            serie.faltantes_no_disponibles + variacion.faltantes_no_disponibles
        ),
        "valores_invalidos": serie.faltantes_invalidos + variacion.faltantes_invalidos,
        "filas_duplicadas": serie.duplicados + variacion.duplicados,
        "periodo_comparado": periodo_comparable,
        "variacion_calculada": (
            float(valor_calculado) if valor_calculado is not None else None
        ),
        "variacion_inegi": (
            valor_publicado if valor_publicado is not None else None
        ),
        "diferencia_pp": float(diferencia) if diferencia is not None else None,
        "estado_serie": estado_serie,
        "estado_comparacion": estado_comparacion,
        "detalle": "; ".join(detalle),
    }


def preparar_series_emim(resultado):
    """Prepara las tablas S4/S5, oraciones y controles sin estimar datos."""
    columnas = {}
    oraciones = []
    validacion = []
    avisos = list(resultado.avisos)

    for indicador in INDICADORES_EMIM:
        if indicador == INDICE_PRODUCCION:
            nombre_hoja = "S4_EMIM_volumen"
            seccion = "Producción"
            rotulo_base = "Variación anual volumen EMIM"
        else:
            nombre_hoja = "S5_EMIM_personal"
            seccion = "Personal ocupado"
            rotulo_base = "Variación anual personal EMIM"

        codigos_publicados = _codigos_por_indicador(resultado, indicador)
        columnas[nombre_hoja] = codigos_publicados
        for codigo in [*CODIGOS_BASE, *CODIGOS_CLASE]:
            clave = (indicador, codigo)
            serie = resultado.series[clave]
            variacion = resultado.variaciones[clave]
            periodo = _ultimo_periodo_comparable(serie)
            valor = calcular_variacion_anual(serie, periodo) if periodo else None
            if valor is not None:
                anterior = _periodo_anterior(periodo)
                origen = f"{indicador}; SCIAN {codigo}; {periodo} y {anterior}"
                valor_salida = float(valor)
            else:
                origen = (
                    f"{indicador}; SCIAN {codigo}; no hay dos observaciones "
                    "comparables consecutivas por año"
                )
                valor_salida = None
            oraciones.append({
                "seccion": seccion,
                "rotulo": f"{rotulo_base}, código {codigo}",
                "valor": valor_salida,
                "regla": REGLA_VARIACION,
                "origen": origen,
            })

            fila = _fila_validacion(
                indicador, codigo, serie, variacion, periodo
            )
            fila["periodos_sin_columna"] = ", ".join(
                resultado.periodos_sin_columna
            )
            validacion.append(fila)
            if fila["estado_serie"] not in ("OK",):
                avisos.append(
                    f"{nombre_hoja}, SCIAN {codigo}: {fila['estado_serie']}."
                )
            if fila["estado_comparacion"] in ("DIFIERE", "NO DISPONIBLE"):
                avisos.append(
                    f"{nombre_hoja}, SCIAN {codigo}: "
                    f"comparación {fila['estado_comparacion']}."
                )

    return ResultadoSeriesMensuales(
        periodos=list(resultado.periodos),
        columnas=columnas,
        series=resultado.series,
        variaciones=resultado.variaciones,
        oraciones=oraciones,
        validacion=validacion,
        avisos=sorted(set(avisos)),
    )
