# -*- coding: utf-8 -*-
"""
ESCRITOR DEL EXCEL DE SERIES DEL INEGI (paso 1b; EQUIPO EXCEL; hoy, familia mensual)
==============================================================================
Contrato: PLAN_EQUIPO.md 5.7 (parte mensual) y prompts/07_Series_INEGI.md, "Especificación
del Excel de series"; plan de trabajo del 2 nov 2026, paso 1.

QUÉ HACE
    `escribir(resultado, ruta)` vuelca lo que devuelve `series_mensuales.series_mensuales`
    (motores/series_mensuales.py) en el libro `Series_<industria>_Resultados.xlsx`, con las
    hojas S4_EMIM_volumen, S5_EMIM_personal, S6_EMIM_remuneraciones, S9_INPC, S10_INPP,
    Oraciones y Validacion. Es el libro que lee el Word (word/series.py). No imprime nada:
    quien lo llama (el script de raíz del paso 1b) muestra los avisos en consola.

    Las cifras de Oraciones ya vienen calculadas por series_mensuales.py con su regla y su
    origen (columna Origen de Oraciones; fila de la hoja en Validacion). Aquí se pasa el
    texto que publica el INEGI a número de celda ("123.456" → 123.456) para que Excel y el
    Word lo lean como cifra; un "ND", un "-" o una celda vacía quedan vacíos, nunca en 0.

    ÚNICO CÁLCULO DE ESTE MÓDULO (decisión del 2 nov 2026): las COLUMNAS DERIVADAS de S9 y
    S10, "Variación anual (%): <serie>", una por serie y a la derecha de `Unidad`. Son la
    variación anual de cada mes, que dibujan las gráficas de las páginas 92 y 94 de la
    maqueta (las gráficas no calculan: leen estas columnas). Se calculan con
    `series_mensuales.variacion_anual`, la MISMA función y regla de las cifras de Oraciones:
    (valor del mes / valor del mismo mes del año anterior − 1) × 100, un decimal, mitad hacia
    arriba; vacía si falta alguno de los dos valores o el del año anterior es cero. Razón
    económica: es la inflación anual de cada mes, la lectura estándar de precios, que quita
    la estacionalidad. Validacion lo dice en su sección "Columnas derivadas".

FORMA DEL LIBRO (lo que lee word/series.py; no cambiar sin avisar al EQUIPO WORD)
    Hojas de serie: `Periodo` (tal como lo publica el INEGI: "2026/08"), `Marca` ("p1", "r1"
        o vacía), una columna por serie y `Unidad` al final. Encabezado de serie
        `<código> - <nombre>` cuando el nombre empieza con código SCIAN ("3162 - Fabricación
        de calzado"); el Word saca de ahí el nombre de cada clase. En S9 el nombre va tal
        como lo publica el INEGI ("Índice general", "38 Calzado"): el número de un genérico
        del INPC no es un código SCIAN. En S9 y S10, después de `Unidad`, las columnas
        derivadas "Variación anual (%): <encabezado de la serie>"; empiezan con texto, así
        que el Word no las toma por clases. Hoja sin datos: solo "Sin datos: <motivo>" en
        A1; el Word la reconoce por ese prefijo y pone el motivo en su [PENDIENTE].
    Hoja de tabla (no es serie de tiempo; hoy S3_Ranking_ramas, motores/series_scnm.py): la
        familia la entrega con "tipo": "tabla", sus encabezados (Lugar, Código, Rama, PIB del
        año, Participación %, Industria) y sus renglones; se escribe tal cual. Si trae "pie"
        (S3: el total de las manufacturas y «Resto de las ramas», 8 dic 2026), va después de
        un renglón vacío, y la nota de origen dos renglones abajo del último. El Word solo lee
        de ella si dice "Sin datos:" en A1; sus cifras las toma de Oraciones. El PNG de la p. 7
        lo dibuja motores/graficas_series.py leyendo esta hoja.
    Oraciones: encabezados `Sección del Word`, `Rótulo`, `Valor`, `Regla` y `Origen`, este
        último EXACTO (decisión del 2 nov 2026): word/series.py solo lee la columna si se
        llama así. Valor vacío = no se pudo calcular; Origen dice por qué.
    Validacion: una fila por hoja con el origen de sus cifras (archivo, dirección o libro,
        estado, fechas, periodos, unidad, base y códigos pedidos, recibidos y no
        publicados), las hojas sin datos con su motivo, los archivos que faltan y los avisos.
"""
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

import series_mensuales as sm

HOJAS_MENSUALES = (sm.HOJA_S4, sm.HOJA_S5, sm.HOJA_S6, sm.HOJA_S9, sm.HOJA_S10)
# Orden de las hojas en el libro (prompt 07, "Especificación del Excel de series"). Las de la
# familia mensual se escriben siempre (sin datos, con su motivo); las demás, solo si la
# familia que las produce ya está conectada (ejecutar_series.py, FAMILIAS).
ORDEN_HOJAS = ("S1_PIB_trimestral", "S2_PIB_manufacturas", "S3_Ranking_ramas", sm.HOJA_S4,
               sm.HOJA_S5, sm.HOJA_S6, "S7_Puestos", "S8_Remuneraciones_anuales", sm.HOJA_S9,
               sm.HOJA_S10)
HOJAS_SIN_CODIGO_SCIAN = (sm.HOJA_S9,)       # genéricos del INPC: número del INEGI, no SCIAN
HOJAS_CON_VARIACION = (sm.HOJA_S9, sm.HOJA_S10)   # gráficas de variación, pp. 92 y 94
PREFIJO_VARIACION = "Variación anual (%): "
NOTA_DERIVADAS = ("columnas derivadas, calculadas por motores/excel_series.py con "
                  "series_mensuales.variacion_anual (la misma regla de las cifras de Oraciones): "
                  "(valor del mes / valor del mismo mes del año anterior − 1) × 100, un decimal, "
                  "mitad hacia arriba; vacía si falta alguno de los dos valores o el del año "
                  "anterior es cero. Las dibujan las gráficas de las páginas 92 y 94")
HOJA_ORACIONES = "Oraciones"
HOJA_VALIDACION = "Validacion"
ENCABEZADOS_ORACIONES = ("Sección del Word", "Rótulo", "Valor", "Regla", "Origen")
PREFIJO_SIN_DATOS = "Sin datos: "
# Campos de cada fila de Validacion (series_mensuales._fila_validacion) con su rótulo.
CAMPOS_VALIDACION = (
    ("hoja", "Hoja"), ("archivo", "Archivo"), ("direccion", "Dirección consultada o libro"),
    ("estado", "Estado"), ("descarga", "Fecha y hora de la descarga"), ("copia", "Copia CSV usada"),
    ("fecha_datos", "Fecha de los datos"), ("observaciones", "Observaciones"),
    ("primer_periodo", "Primer periodo"), ("ultimo_periodo", "Último periodo"),
    ("unidad", "Unidad"), ("base", "Base"), ("codigos_pedidos", "Códigos pedidos"),
    ("codigos_recibidos", "Códigos recibidos"), ("codigos_no_publicados", "Códigos no publicados"),
    ("notas", "Notas del INEGI"))
NEGRITA = Font(bold=True)


def nombre_archivo(nombre_corto):
    """`Series_<industria>_Resultados.xlsx`, con el mismo nombre corto del Excel MIP
    (`MIP_calzado_Resultados.xlsx` → `Series_calzado_Resultados.xlsx`)."""
    return f"Series_{nombre_corto}_Resultados.xlsx"


def encabezado_serie(serie, hoja):
    """`<código> - <nombre>` si el nombre de la serie empieza con código SCIAN; si no (o en
    S9), el nombre tal como lo publica el INEGI."""
    nombre = str(serie["nombre"]).strip()
    codigo = None if hoja in HOJAS_SIN_CODIGO_SCIAN else sm.codigo_de(nombre)
    if not codigo:
        return nombre
    resto = nombre[len(codigo):].strip()
    return f"{codigo} - {resto}" if resto else codigo


def a_celda(texto):
    """Número de celda del texto que publica el INEGI, o None (celda vacía) si no es número."""
    d = sm.a_decimal(texto)
    return float(d) if d is not None else None


def variacion_del_periodo(valores, periodo):
    """Celda de una columna derivada: variación anual del periodo con
    series_mensuales.variacion_anual, o vacía si no se puede calcular (motivo: falta un
    valor o el del año anterior es cero; el motivo general va en Validacion)."""
    valor, _motivo = sm.variacion_anual(valores, periodo)
    return valor


def _texto_lista(valor):
    if isinstance(valor, (list, tuple)):
        return ", ".join(str(v) for v in valor)
    return valor


def _encabezado(ws, fila, textos):
    for c, t in enumerate(textos, 1):
        ws.cell(fila, c, t).font = NEGRITA


def _anchos(ws, anchos):
    for c, ancho in enumerate(anchos, 1):
        ws.column_dimensions[get_column_letter(c)].width = ancho


def _hoja_serie(wb, hoja, datos):
    """Una hoja de serie. Sin tabla: solo "Sin datos: <motivo>" en A1."""
    ws = wb.create_sheet(hoja)
    tabla = datos.get("tabla") if datos else None
    if tabla is None:
        motivo = (datos or {}).get("motivo") or "la etapa 1b no devolvió datos para esta hoja"
        ws.cell(1, 1, PREFIJO_SIN_DATOS + motivo)
        return
    if tabla.get("tipo") == "tabla":
        _hoja_tabla(ws, tabla)
        return
    series = tabla["series"]
    unidad = "; ".join(sorted({s["unidad"] for s in series if s.get("unidad")}))
    nombres = [encabezado_serie(s, hoja) for s in series]
    derivadas = hoja in HOJAS_CON_VARIACION
    _encabezado(ws, 1, ["Periodo", "Marca"] + nombres + ["Unidad"]
                + ([PREFIJO_VARIACION + n for n in nombres] if derivadas else []))
    valores = [sm.valores_por_periodo(tabla, s["columna"]) for s in series]
    for r, f in enumerate(tabla["filas"], 2):
        ws.cell(r, 1, str(f[0]))
        ws.cell(r, 2, str(f[1]) if f[1] else None)
        for c, s in enumerate(series, 3):
            ws.cell(r, c, a_celda(f[s["columna"]]))
        ws.cell(r, len(series) + 3, unidad)
        if derivadas:
            for k, v in enumerate(valores):
                ws.cell(r, len(series) + 4 + k, variacion_del_periodo(v, f[0]))
    _anchos(ws, [10, 7] + [22] * len(series) + [24] + ([22] * len(series) if derivadas else []))


def _hoja_tabla(ws, tabla):
    """Hoja que no es serie de tiempo (S3, ranking de las ramas): encabezados y renglones tal
    como los arma su familia; el pie, si lo trae, después de un renglón vacío; y la nota de
    origen dos renglones abajo del último. Aquí no se calcula ni se reordena nada."""
    _encabezado(ws, 1, tabla["encabezados"])
    ultima = 1
    for r, fila in enumerate(tabla["filas"], 2):
        for c, v in enumerate(fila, 1):
            ws.cell(r, c, v)
        ultima = r
    for r, fila in enumerate(tabla.get("pie") or [], ultima + 2):
        for c, v in enumerate(fila, 1):
            ws.cell(r, c, v)
        ultima = r
    if tabla.get("nota"):
        ws.cell(ultima + 2, 1, tabla["nota"])
    _anchos(ws, [8, 10, 60, 22, 16, 10][:len(tabla["encabezados"])])


def _hoja_oraciones(wb, oraciones):
    ws = wb.create_sheet(HOJA_ORACIONES)
    _encabezado(ws, 1, ENCABEZADOS_ORACIONES)
    for r, o in enumerate(oraciones, 2):
        ws.cell(r, 1, o["seccion"])
        ws.cell(r, 2, o["rotulo"])
        ws.cell(r, 3, o["valor"])            # número, texto o vacía (no se pudo calcular)
        ws.cell(r, 4, o["regla"])
        ws.cell(r, 5, o["origen"])
    _anchos(ws, [34, 52, 22, 60, 90])


def _hoja_validacion(wb, resultado, generado):
    ws = wb.create_sheet(HOJA_VALIDACION)
    ws.cell(1, 1, f"Excel de series del INEGI: {resultado['nombre_editorial']}").font = NEGRITA
    clases = ", ".join(resultado["clases"]) or "ninguna"
    familias = "; ".join(resultado.get("familias") or ["motores/series_mensuales.py"])
    ws.cell(2, 1, f"Generado el {generado:%Y-%m-%d %H:%M} con motores/excel_series.py a partir de "
                  f"{familias}. Industria del catálogo: {resultado['industria']}; "
                  f"código de la industria: {resultado['codigo_industria'] or 'sin código rector'}; "
                  f"clases: {clases}.")
    fila = 4
    _encabezado(ws, fila, [t for _, t in CAMPOS_VALIDACION])
    for v in resultado["validacion"]:
        fila += 1
        for c, (campo, _) in enumerate(CAMPOS_VALIDACION, 1):
            ws.cell(fila, c, _texto_lista(v.get(campo)))
    fila += 2
    ws.cell(fila, 1, "Hojas sin datos").font = NEGRITA
    sin_datos = [(h, d.get("motivo") or "") for h, d in resultado["hojas"].items() if d.get("tabla") is None]
    for hoja, motivo in sin_datos or [("ninguna", "")]:
        fila += 1
        ws.cell(fila, 1, hoja)
        ws.cell(fila, 2, motivo)
    fila += 2
    ws.cell(fila, 1, "Columnas derivadas").font = NEGRITA
    con_variacion = [h for h in HOJAS_CON_VARIACION if (resultado["hojas"].get(h) or {}).get("tabla")]
    for hoja in con_variacion or ["ninguna (S9 y S10 sin datos)"]:
        fila += 1
        ws.cell(fila, 1, hoja)
        if con_variacion:
            ws.cell(fila, 2, f'"{PREFIJO_VARIACION}<serie>": {NOTA_DERIVADAS}')
    fila += 2
    ws.cell(fila, 1, "Archivos que faltan en datos/series/comunes/").font = NEGRITA
    for nombre in resultado.get("archivos_faltantes") or ["ninguno"]:
        fila += 1
        ws.cell(fila, 1, nombre)
    fila += 2
    ws.cell(fila, 1, "Avisos").font = NEGRITA
    for aviso in resultado["avisos"] or ["ninguno"]:
        fila += 1
        ws.cell(fila, 1, aviso)
    _anchos(ws, [22, 40, 40, 20, 22, 30, 16, 14, 14, 14, 26, 26, 30, 30, 30, 40])


def escribir(resultado, ruta):
    """Escribe el libro de series en `ruta` (crea su carpeta) a partir del diccionario de
    `series_mensuales.series_mensuales`, o del que junta varias familias (ejecutar_series.py:
    mismas llaves, con sus hojas, oraciones y Validacion sumadas). Devuelve la ruta. Las
    hojas se escriben en el orden de ORDEN_HOJAS; las que la etapa no trae, como
    "Sin datos: …" con el motivo."""
    ruta = Path(ruta)
    ruta.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    wb.remove(wb.active)
    hojas = [h for h in ORDEN_HOJAS if h in HOJAS_MENSUALES or h in resultado["hojas"]]
    hojas += [h for h in resultado["hojas"] if h not in hojas]     # una hoja nueva, al final
    for hoja in hojas:
        _hoja_serie(wb, hoja, resultado["hojas"].get(hoja))
    _hoja_oraciones(wb, resultado["oraciones"])
    _hoja_validacion(wb, resultado, datetime.now())
    wb.save(ruta)
    return ruta
