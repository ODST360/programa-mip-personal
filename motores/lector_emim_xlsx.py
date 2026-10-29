# -*- coding: utf-8 -*-
"""Lector de solo lectura para el tabulado ancho EMIM entregado en Excel."""

from dataclasses import dataclass
from datetime import date, datetime
import re
from pathlib import Path
from typing import Dict, List, Optional, Tuple
import unicodedata

from openpyxl import load_workbook


NOMBRES_INDICES = {
    "indice de personal ocupado total": "Índice de personal ocupado total",
    "indice de volumen fisico de la produccion":
        "Índice de volumen físico de la producción",
    "indice de volumen fisico de ventas": "Índice de volumen físico de ventas",
    "indice de remuneraciones medias reales del personal ocupado remunerado":
        "Índice de remuneraciones medias reales del personal ocupado remunerado",
}
MESES = {
    "enero": 1,
    "febrero": 2,
    "marzo": 3,
    "abril": 4,
    "mayo": 5,
    "junio": 6,
    "julio": 7,
    "agosto": 8,
    "septiembre": 9,
    "octubre": 10,
    "noviembre": 11,
    "diciembre": 12,
}
CODIGO_RE = re.compile(r"^\s*(\d+)(?:\.0)?(?:\s|$)")


class FormatoEMIMError(ValueError):
    """El libro no tiene la estructura necesaria para leer el tabulado EMIM."""


@dataclass
class SerieEMIM:
    nombre: str
    variable_origen: str
    codigo_scian: str
    descripcion_scian: str
    unidad: str
    frecuencia: str
    valores: Dict[str, float]
    faltantes: List[str]
    faltantes_guion: int
    faltantes_vacios: int
    discrepancias: List[str]
    duplicados: int
    faltantes_no_disponibles: int = 0
    faltantes_invalidos: int = 0


@dataclass
class ResultadoEMIM:
    archivo: str
    hoja: str
    codigo_scian: str
    inicio: str
    fin: str
    series: Dict[str, SerieEMIM]
    periodos_esperados_sin_columna: List[str]
    discrepancias: List[str]


@dataclass
class ResultadoEMIMConjunto:
    archivo: str
    hoja: str
    periodos: List[str]
    codigos_solicitados: List[str]
    series: Dict[Tuple[str, str], SerieEMIM]
    variaciones: Dict[Tuple[str, str], SerieEMIM]
    periodos_sin_columna: List[str]
    avisos: List[str]


def _sin_acentos(valor):
    texto = unicodedata.normalize("NFKD", str(valor))
    return "".join(c for c in texto if not unicodedata.combining(c)).strip().lower()


def _normalizar_codigo(valor):
    if valor is None:
        return None
    texto = str(valor).strip()
    if re.match(r"^31-33(?:\s|$)", texto):
        return "31-33"
    if texto.endswith(".0"):
        texto = texto[:-2]
    coincidencia = CODIGO_RE.match(texto)
    return coincidencia.group(1) if coincidencia else None


def _periodo_limite(valor):
    coincidencia = re.fullmatch(r"(\d{4})/(\d{2})", valor)
    if not coincidencia:
        raise ValueError(f"Periodo inválido '{valor}'; se esperaba AAAA/MM.")
    anio, mes = int(coincidencia.group(1)), int(coincidencia.group(2))
    if not 1 <= mes <= 12:
        raise ValueError(f"Mes inválido en el periodo '{valor}'.")
    return anio, mes


def _orden_periodo(periodo):
    anio, mes = _periodo_limite(periodo)
    return anio, mes


def _mes(valor):
    if isinstance(valor, (date, datetime)):
        return valor.month
    return MESES.get(_sin_acentos(valor))


def _anio(valor):
    if isinstance(valor, (date, datetime)):
        return valor.year
    if isinstance(valor, bool) or valor is None:
        return None
    texto = str(valor).strip()
    if re.fullmatch(r"\d{4}(?:\.0)?", texto):
        anio = int(float(texto))
        return anio if 1 <= anio <= 9999 else None
    return None


def _buscar_encabezados(filas):
    etiquetas = {
        "variable": "variable",
        "tipo de dato": "tipo de dato",
        "sector scian": "sector scian",
    }
    for indice, fila in enumerate(filas[:-1]):
        posiciones = {}
        for columna, valor in enumerate(fila):
            clave = _sin_acentos(valor) if valor is not None else ""
            if clave in etiquetas:
                posiciones[etiquetas[clave]] = columna
        if len(posiciones) == len(etiquetas):
            return indice, posiciones
    raise FormatoEMIMError(
        "No se localizaron los encabezados Variable, Tipo de dato y Sector SCIAN."
    )


def _mapear_periodos(filas, fila_encabezados, columna_sector, inicio, fin):
    fila_anios = filas[fila_encabezados]
    fila_meses = filas[fila_encabezados + 1]
    meses_validos = []
    anio_actual = None
    for columna in range(columna_sector + 1, max(len(fila_anios), len(fila_meses))):
        mes = _mes(fila_meses[columna] if columna < len(fila_meses) else None)
        if mes is None:
            continue
        anio = _anio(fila_anios[columna] if columna < len(fila_anios) else None)
        if anio is not None:
            anio_actual = anio
        if anio_actual is None:
            raise FormatoEMIMError(
                f"El mes de la columna {columna + 1} no tiene año identificable."
            )
        periodo = f"{anio_actual:04d}/{mes:02d}"
        meses_validos.append((periodo, columna))

    if not meses_validos:
        raise FormatoEMIMError("No se identificaron columnas de meses en el tabulado.")

    periodos = [p for p, _ in meses_validos]
    duplicados = sorted({p for p in periodos if periodos.count(p) > 1},
                        key=_orden_periodo)
    if duplicados:
        raise FormatoEMIMError(
            "Hay periodos duplicados en los encabezados: " + ", ".join(duplicados)
        )

    inicio_orden = _orden_periodo(inicio)
    fin_orden = _orden_periodo(fin)
    if inicio_orden > fin_orden:
        raise ValueError("El periodo inicial no puede ser posterior al periodo final.")

    seleccionados = [(p, c) for p, c in meses_validos
                     if inicio_orden <= _orden_periodo(p) <= fin_orden]
    esperados = []
    anio, mes = inicio_orden
    while (anio, mes) <= fin_orden:
        esperados.append(f"{anio:04d}/{mes:02d}")
        mes += 1
        if mes == 13:
            anio += 1
            mes = 1
    presentes = {p for p, _ in seleccionados}
    return seleccionados, [p for p in esperados if p not in presentes]


def _identificar_indice(variable):
    texto = _sin_acentos(variable)
    texto = texto.lstrip(" -–—")
    for clave, nombre in NOMBRES_INDICES.items():
        if texto.startswith(clave):
            return nombre
    return None


def _unidad(variable):
    grupos = re.findall(r"\(([^()]*)\)", str(variable))
    if not grupos:
        return ""
    unidad = grupos[-1].strip()
    return unidad


def _tipo_valor(valor):
    if valor is None or (isinstance(valor, str) and not valor.strip()):
        return "vacio", None
    if isinstance(valor, str) and valor.strip() in ("-", "–", "—"):
        return "guion", None
    if isinstance(valor, str) and _sin_acentos(valor) in ("nd", "nc"):
        return "no_disponible", None
    if isinstance(valor, bool) or not isinstance(valor, (int, float)):
        return "invalido", None
    return "numerico", float(valor)


def _periodos_tabla(filas, fila_encabezados, columna_sector,
                    inicio=None, fin=None):
    fila_anios = filas[fila_encabezados]
    fila_meses = filas[fila_encabezados + 1]
    columnas = []
    anio_actual = None
    for columna in range(columna_sector + 1, max(len(fila_anios), len(fila_meses))):
        mes = _mes(fila_meses[columna] if columna < len(fila_meses) else None)
        if mes is None:
            continue
        anio = _anio(fila_anios[columna] if columna < len(fila_anios) else None)
        if anio is not None:
            anio_actual = anio
        if anio_actual is None:
            raise FormatoEMIMError(
                f"El mes de la columna {columna + 1} no tiene año identificable."
            )
        columnas.append((f"{anio_actual:04d}/{mes:02d}", columna))

    if not columnas:
        raise FormatoEMIMError("No se identificaron columnas de meses en el tabulado.")

    periodos = [periodo for periodo, _ in columnas]
    duplicados = sorted(
        {periodo for periodo in periodos if periodos.count(periodo) > 1},
        key=_orden_periodo,
    )
    if duplicados:
        raise FormatoEMIMError(
            "Hay periodos duplicados en los encabezados: " + ", ".join(duplicados)
        )

    inicio = inicio or min(periodos, key=_orden_periodo)
    fin = fin or max(periodos, key=_orden_periodo)
    inicio_orden = _orden_periodo(inicio)
    fin_orden = _orden_periodo(fin)
    if inicio_orden > fin_orden:
        raise ValueError("El periodo inicial no puede ser posterior al periodo final.")

    esperados = []
    anio, mes = inicio_orden
    while (anio, mes) <= fin_orden:
        esperados.append(f"{anio:04d}/{mes:02d}")
        mes += 1
        if mes == 13:
            anio += 1
            mes = 1

    columnas_seleccionadas = [
        (periodo, columna) for periodo, columna in columnas
        if inicio_orden <= _orden_periodo(periodo) <= fin_orden
    ]
    columnas_por_periodo = dict(columnas_seleccionadas)
    sin_columna = [periodo for periodo in esperados if periodo not in columnas_por_periodo]
    return esperados, columnas_por_periodo, sin_columna


def _leer_registro_conjunto(nombre, codigo, filas_candidatas,
                            columnas_por_periodo, periodos, sin_columna):
    discrepancias = []
    valores = {}
    faltantes = []
    guiones = 0
    vacios = 0
    no_disponibles = 0
    invalidos = 0
    variable = ""
    descripcion = ""
    unidad = ""
    duplicados = max(0, len(filas_candidatas) - 1)

    if not filas_candidatas:
        discrepancias.append(f"No se publicó {nombre} para SCIAN {codigo}.")
    elif len(filas_candidatas) > 1:
        discrepancias.append(
            f"Se encontraron {len(filas_candidatas)} filas para {nombre} y "
            f"SCIAN {codigo}; no se eligió ninguna."
        )
    else:
        variable, descripcion_original, fila = filas_candidatas[0]
        descripcion = descripcion_original[len(codigo):].strip()
        unidad = _unidad(variable)
        if not unidad:
            discrepancias.append(f"No se identificó la unidad de {nombre}, SCIAN {codigo}.")
        for periodo in periodos:
            columna = columnas_por_periodo.get(periodo)
            if columna is None:
                faltantes.append(periodo)
                continue
            valor = fila[columna] if columna < len(fila) else None
            clase, numero = _tipo_valor(valor)
            if clase == "numerico":
                valores[periodo] = numero
            else:
                faltantes.append(periodo)
                if clase == "guion":
                    guiones += 1
                elif clase == "vacio":
                    vacios += 1
                elif clase == "no_disponible":
                    no_disponibles += 1
                else:
                    invalidos += 1
                    discrepancias.append(
                        f"Valor no numérico en {periodo}, SCIAN {codigo}: {valor!r}."
                    )
        if sin_columna:
            discrepancias.append(
                "Faltan columnas de periodo en el tabulado: " + ", ".join(sin_columna)
            )

    return SerieEMIM(
        nombre=nombre,
        variable_origen=variable,
        codigo_scian=codigo,
        descripcion_scian=descripcion,
        unidad=unidad,
        frecuencia="Mensual",
        valores=valores,
        faltantes=faltantes,
        faltantes_guion=guiones,
        faltantes_vacios=vacios,
        discrepancias=discrepancias,
        duplicados=duplicados,
        faltantes_no_disponibles=no_disponibles,
        faltantes_invalidos=invalidos,
    )


def leer_emim_conjunto(ruta, codigos, inicio=None, fin=None,
                       nombre_hoja="Tabulado", indicadores=None):
    """Lee varios índices y códigos, incluida la variación anual publicada por INEGI."""
    ruta = Path(ruta)
    if not ruta.is_file():
        raise FileNotFoundError(f"No se encontró el archivo EMIM: {ruta}")

    codigos_normalizados = []
    for codigo in codigos:
        codigo_normalizado = _normalizar_codigo(codigo)
        if codigo_normalizado is None:
            raise ValueError(f"Código SCIAN inválido: {codigo!r}.")
        if codigo_normalizado not in codigos_normalizados:
            codigos_normalizados.append(codigo_normalizado)
    if not codigos_normalizados:
        raise ValueError("Debe indicarse al menos un código SCIAN.")

    indicadores = list(indicadores or NOMBRES_INDICES.values())
    libro = load_workbook(ruta, read_only=True, data_only=True)
    try:
        if nombre_hoja not in libro.sheetnames:
            raise FormatoEMIMError(
                f"No se encontró la hoja '{nombre_hoja}' en {ruta.name}."
            )
        hoja = libro[nombre_hoja]
        filas = list(hoja.iter_rows(values_only=True))
    finally:
        libro.close()

    fila_encabezados, columnas = _buscar_encabezados(filas)
    periodos, columnas_por_periodo, sin_columna = _periodos_tabla(
        filas, fila_encabezados, columnas["sector scian"], inicio, fin
    )
    filas_indice = {}
    filas_variacion = {}
    for fila in filas[fila_encabezados + 2:]:
        ancho = max(columnas.values()) + 1
        if len(fila) < ancho:
            continue
        tipo = _sin_acentos(fila[columnas["tipo de dato"]] or "")
        codigo_descripcion = fila[columnas["sector scian"]]
        codigo = _normalizar_codigo(codigo_descripcion)
        if codigo not in codigos_normalizados:
            continue
        variable = fila[columnas["variable"]]
        nombre = _identificar_indice(variable or "")
        if nombre not in indicadores:
            continue
        registro = (str(variable), str(codigo_descripcion), fila)
        if tipo == "dato":
            filas_indice.setdefault((nombre, codigo), []).append(registro)
        elif tipo.startswith("variacion anual"):
            filas_variacion.setdefault((nombre, codigo), []).append(registro)

    series = {}
    variaciones = {}
    avisos = []
    for nombre in indicadores:
        for codigo in codigos_normalizados:
            clave = (nombre, codigo)
            series[clave] = _leer_registro_conjunto(
                nombre, codigo, filas_indice.get(clave, []),
                columnas_por_periodo, periodos, sin_columna,
            )
            variaciones[clave] = _leer_registro_conjunto(
                nombre, codigo, filas_variacion.get(clave, []),
                columnas_por_periodo, periodos, sin_columna,
            )
            if not filas_indice.get(clave):
                avisos.append(f"{nombre}, SCIAN {codigo}: no publicado.")
            if len(filas_indice.get(clave, [])) > 1:
                avisos.append(f"{nombre}, SCIAN {codigo}: filas duplicadas.")
            if len(filas_variacion.get(clave, [])) > 1:
                avisos.append(f"Variación anual de {nombre}, SCIAN {codigo}: duplicada.")

    if sin_columna:
        avisos.append("Periodos esperados sin columna: " + ", ".join(sin_columna))
    return ResultadoEMIMConjunto(
        archivo=str(ruta),
        hoja=nombre_hoja,
        periodos=periodos,
        codigos_solicitados=codigos_normalizados,
        series=series,
        variaciones=variaciones,
        periodos_sin_columna=sin_columna,
        avisos=avisos,
    )


def leer_emim_hoja(hoja, archivo="<memoria>", codigo_scian="3162",
                   inicio="2022/01", fin="2026/08"):
    """Interpreta una hoja Tabulado ya abierta; útil para prueba técnica en memoria."""
    filas = list(hoja.iter_rows(values_only=True))
    fila_encabezados, columnas = _buscar_encabezados(filas)
    periodos_columnas, periodos_sin_columna = _mapear_periodos(
        filas, fila_encabezados, columnas["sector scian"], inicio, fin
    )
    codigo_objetivo = _normalizar_codigo(codigo_scian)
    if codigo_objetivo is None:
        raise ValueError(f"Código SCIAN objetivo inválido: {codigo_scian!r}.")

    filas_serie = {nombre: [] for nombre in NOMBRES_INDICES.values()}
    for fila in filas[fila_encabezados + 2:]:
        ancho = max(columnas.values()) + 1
        if len(fila) < ancho:
            continue
        tipo = _sin_acentos(fila[columnas["tipo de dato"]] or "")
        if tipo != "dato":
            continue
        codigo_descripcion = fila[columnas["sector scian"]]
        codigo = _normalizar_codigo(codigo_descripcion)
        if codigo != codigo_objetivo:
            continue
        variable = fila[columnas["variable"]]
        nombre = _identificar_indice(variable or "")
        if nombre is not None:
            filas_serie[nombre].append((str(variable), str(codigo_descripcion), fila))

    series = {}
    discrepancias = []
    for nombre in NOMBRES_INDICES.values():
        candidatas = filas_serie[nombre]
        duplicados = max(0, len(candidatas) - 1)
        serie_discrepancias = []
        valores = {}
        faltantes = []
        guiones = 0
        vacios = 0
        if not candidatas:
            serie_discrepancias.append(
                f"No se encontró fila Dato para {nombre} y SCIAN {codigo_objetivo}."
            )
        elif len(candidatas) > 1:
            serie_discrepancias.append(
                f"Se encontraron {len(candidatas)} filas Dato para {nombre} y "
                f"SCIAN {codigo_objetivo}; no se eligió ninguna."
            )
        else:
            variable, descripcion, fila = candidatas[0]
            for periodo, columna in periodos_columnas:
                valor = fila[columna] if columna < len(fila) else None
                clase, numero = _tipo_valor(valor)
                if clase == "numerico":
                    valores[periodo] = numero
                else:
                    faltantes.append(periodo)
                    if clase == "guion":
                        guiones += 1
                    elif clase == "vacio":
                        vacios += 1
                    else:
                        serie_discrepancias.append(
                            f"Valor no numérico en {periodo}: {valor!r}."
                        )
            unidad = _unidad(variable)
            if not unidad:
                serie_discrepancias.append(
                    f"No se identificó la unidad en el rótulo de {nombre}."
                )
            for periodo in periodos_sin_columna:
                serie_discrepancias.append(
                    f"Falta la columna del periodo esperado {periodo}."
                )
            descripcion_scian = descripcion[len(codigo):].strip()
        if not candidatas or len(candidatas) > 1:
            variable = candidatas[0][0] if candidatas else ""
            descripcion_scian = ""
            unidad = _unidad(variable) if variable else ""
        serie = SerieEMIM(
            nombre=nombre,
            variable_origen=variable if candidatas else "",
            codigo_scian=codigo_objetivo,
            descripcion_scian=descripcion_scian,
            unidad=unidad,
            frecuencia="Mensual",
            valores=valores,
            faltantes=faltantes,
            faltantes_guion=guiones,
            faltantes_vacios=vacios,
            discrepancias=serie_discrepancias,
            duplicados=duplicados,
        )
        series[nombre] = serie
        discrepancias.extend(f"{nombre}: {detalle}" for detalle in serie_discrepancias)

    return ResultadoEMIM(
        archivo=str(archivo),
        hoja=hoja.title,
        codigo_scian=codigo_objetivo,
        inicio=inicio,
        fin=fin,
        series=series,
        periodos_esperados_sin_columna=periodos_sin_columna,
        discrepancias=discrepancias,
    )


def leer_emim_xlsx(ruta, codigo_scian="3162", inicio="2022/01",
                   fin="2026/08", nombre_hoja="Tabulado"):
    """Lee el libro EMIM original en modo de solo lectura y devuelve resultados en memoria."""
    ruta = Path(ruta)
    if not ruta.is_file():
        raise FileNotFoundError(f"No se encontró el archivo EMIM: {ruta}")
    libro = load_workbook(ruta, read_only=True, data_only=True)
    try:
        if nombre_hoja not in libro.sheetnames:
            raise FormatoEMIMError(
                f"No se encontró la hoja '{nombre_hoja}' en {ruta.name}."
            )
        return leer_emim_hoja(
            libro[nombre_hoja],
            archivo=str(ruta),
            codigo_scian=codigo_scian,
            inicio=inicio,
            fin=fin,
        )
    finally:
        libro.close()
