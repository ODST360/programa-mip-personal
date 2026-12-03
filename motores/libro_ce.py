"""Libro de trabajo de los Censos Económicos 2024 de una industria (diseño 9.60 a, PR #141).

Por ahora arma solo las hojas Fuente (diseño §3 «Salida» y §4 paso 6 «Copiar los renglones a la
hoja Fuente»): una hoja por cuadro con los renglones nacionales que entrega el lector
(motores/tabulados_ce.py) para los códigos del catálogo, copiados sin cambios. Las hojas Valores,
Porcentajes, Plantilla, Origen y Pendientes vendrán después.

Contrato de cada hoja Fuente (PASO 45.2 y 45.3, 2 dic 2026; diagnóstico del libro manual de
Gráfica, documentos/industria_grafica/IndustriaGrafica_3231_etapa2_final.xlsx, en el PASO 45.1):

- Filas 1 a 6: las filas de encabezado del tabulado, sin cambios, desde la primera no vacía
  después de la fila con el ID «Cuadro …» hasta la última no vacía antes de los datos (filas 5 a
  10 del tabulado 37). Si son menos de 6, las que sobran quedan vacías; si son más, error: no se
  recorta. No se copian la fila de identificación del INEGI ni la del título, ni se agrega la
  nota «Fuente: …» que trae a mano el libro de Gráfica.
- Desde la fila 7: los renglones del lector en el orden del tabulado (Renglon.fila), en las
  mismas columnas y sin cambios. No se agrega, quita, suma ni corrige nada.
- Lo único que cambia es lo que hace openpyxl al guardar (decisión de Alejandro, opción B del
  PASO 45.3, 2 dic 2026; no se modifica openpyxl ni el XML del libro): los números quedan con 16
  cifras significativas ("%.16g"; un decimal que necesita 17 pierde la última, con diferencia
  relativa menor que 5e-16, y uno de valor entero, como 9.0, vuelve como entero) y un texto vacío
  '' queda como celda vacía. En Gráfica: 115 decimales en Fuente_31, 16 en Fuente_80 y 26 en
  Fuente_18, y el estrato '' del renglón Total en Fuente_80 y Fuente_18. Esta regla debe
  aparecer en la hoja Origen cuando exista. Los cálculos en Python de las hojas siguientes
  deberán partir de los valores del lector, que no pierden cifras.
- Columna última + 1 vacía y en la última + 2 «Fila origen»: la fila del renglón en el tabulado,
  escrita como número (el libro manual usaba =AL7+1, que solo vale si los renglones son contiguos).
- Solo Fuente_37 y Fuente_31: «Código» y «Núm. estrato» en las dos columnas siguientes, con las
  fórmulas del libro manual ajustadas a cada fila. Son las columnas por las que buscan los SUMIFS
  y COUNTIFS de Valores_Absolutos, Porcentajes, Valores_Informalidad, Porcentajes_Informalidad y
  Control_estratos_* del libro de Gráfica (unidades con clases y varios estratos); las otras
  cuatro hojas se leen con referencias directas a celdas y no las usan.

La hoja no hace ningún cálculo: las dos fórmulas solo leen la etiqueta y el número del estrato del
mismo renglón. Todas las comprobaciones se hacen antes de crear la hoja; si una falla, el libro
queda sin esa hoja y se avisa con tabulados_ce.ErrorTabulados.
"""
import re
from collections import OrderedDict

from openpyxl.cell.cell import TYPE_STRING
from openpyxl.utils import get_column_letter

import tabulados_ce as tce

# Hoja de cada cuadro. El número es el del archivo en la carpeta verificada de la tutora (el mismo
# que anota tabulados_ce.CUADROS) y el nombre, el del libro manual de Gráfica.
HOJA_FUENTE = OrderedDict([
    ("GENNCE24_02", "Fuente_37"),
    ("FORINCE24_01", "Fuente_31"),
    ("DISCNCE24_01", "Fuente_22"),
    ("TICSNCE24_01", "Fuente_80"),
    ("ECOMNCE24_02", "Fuente_25"),
    ("CREDNCE24_01", "Fuente_18"),
])

# Cuadros cuya hoja Fuente lleva «Código» y «Núm. estrato» (ver el docstring del módulo).
CON_AUXILIARES = {"GENNCE24_02", "FORINCE24_01"}

FILAS_ENCABEZADO = 6            # filas 1 a 6 de la hoja, como en el libro manual
PRIMERA_FILA_DATOS = FILAS_ENCABEZADO + 1
FILA_ORIGEN = "Fila origen"
CODIGO = "Código"
NUM_ESTRATO = "Núm. estrato"


def _trim_excel(v):
    """Lo que devuelve TRIM de Excel: sin espacios en los extremos y uno solo entre palabras."""
    return "" if v is None else re.sub(" +", " ", str(v)).strip(" ")


def _bloque_encabezado(cuadro):
    """Filas de encabezado del tabulado (tuplas tal como las guardó el lector): desde la primera
    no vacía después de la fila con el ID del cuadro hasta la última no vacía antes de los datos."""
    filas = cuadro.encabezados
    fila_id = next((i for i, f in enumerate(filas)
                    if any(tce.es_texto(v) and any(m.group(1) == cuadro.id for m in tce.PATRON_CUADRO.finditer(v))
                           for v in f)), None)
    if fila_id is None:
        raise tce.ErrorTabulados([f"{cuadro.ruta.name}: no se encontró en los encabezados la fila con "
                                  f"«Cuadro {cuadro.id}»; no se sabe dónde empiezan los encabezados."])
    con_texto = [i for i in range(fila_id + 1, len(filas)) if not all(tce.vacio(v) for v in filas[i])]
    if not con_texto:
        raise tce.ErrorTabulados([f"{cuadro.ruta.name}: no hay filas de encabezado entre «Cuadro "
                                  f"{cuadro.id}» y los datos."])
    bloque = filas[con_texto[0]:con_texto[-1] + 1]
    if len(bloque) > FILAS_ENCABEZADO:
        raise tce.ErrorTabulados([
            f"{cuadro.ruta.name}: los encabezados ocupan {len(bloque)} filas (de la {con_texto[0] + 1} "
            f"a la {con_texto[-1] + 1}) y la hoja {HOJA_FUENTE[cuadro.id]} tiene lugar para "
            f"{FILAS_ENCABEZADO}. No se recortan: hay que revisar el tabulado."])
    return bloque


def _formulas_auxiliares(cuadro):
    """Plantillas de las fórmulas de «Código» y «Núm. estrato» del libro manual (Fuente_37!AM7 y
    AN7), con las columnas de Rama, Subrama, Clase y estrato que encontró el lector por su
    encabezado (D, E, F y G en los tabulados 37 y 31)."""
    faltan = [n for n in ("Rama", "Subrama", "Clase") if n not in cuadro.columnas_codigo]
    if "estrato" not in cuadro.columnas:
        faltan.append("estrato")
    if faltan:
        raise tce.ErrorTabulados([f"{cuadro.ruta.name}: no tiene columna de {', '.join(faltan)}; "
                                  "no se pueden escribir las fórmulas de «Código» y «Núm. estrato»."])
    d, e, f = (get_column_letter(cuadro.columnas_codigo[n] + 1) for n in ("Rama", "Subrama", "Clase"))
    g = get_column_letter(cuadro.columnas["estrato"] + 1)
    codigo = (f'=IF(TRIM({f}{{r}})<>"",TRIM({f}{{r}}),'
              f'IF(TRIM({e}{{r}})<>"",TRIM({e}{{r}}),TRIM({d}{{r}})))')
    num_estrato = f"=IF(ISNUMBER(VALUE(LEFT({g}{{r}},2))),VALUE(LEFT({g}{{r}},2)),0)"
    return codigo, num_estrato


def _codigo_vacio(cuadro, renglones):
    """Renglones en los que la fórmula de «Código» daría vacío: sin texto en Clase, Subrama ni
    Rama (unidades de nivel Sector o Subsector)."""
    columnas = [cuadro.columnas_codigo[n] for n in ("Clase", "Subrama", "Rama")]
    return [r for r in renglones
            if not any(_trim_excel(r.valores[c] if c < len(r.valores) else None) for c in columnas)]


def _escribir(ws, fila, columna, valor):
    """Escribe un valor sin cambios. Un texto que empieza con «=» queda como texto: openpyxl lo
    tomaría por fórmula y Excel la calcularía."""
    celda = ws.cell(row=fila, column=columna, value=valor)
    if isinstance(valor, str) and valor.startswith("="):
        celda.data_type = TYPE_STRING


def escribir_fuente(libro, cuadro):
    """Agrega al libro (openpyxl.Workbook) la hoja Fuente del cuadro que entregó el lector y la
    devuelve. Comprueba todo antes de crear la hoja; si algo falla, levanta
    tabulados_ce.ErrorTabulados y el libro queda como estaba."""
    if cuadro.id not in HOJA_FUENTE:
        raise tce.ErrorTabulados([f"El cuadro {cuadro.id} no tiene hoja Fuente en el libro de Censos."])
    nombre = HOJA_FUENTE[cuadro.id]
    if nombre in libro.sheetnames:
        raise tce.ErrorTabulados([f"El libro ya tiene la hoja {nombre}; no se escribe dos veces."])

    encabezado = _bloque_encabezado(cuadro)
    renglones = sorted((r for u in cuadro.unidades.values() for r in u.renglones()), key=lambda r: r.fila)
    formulas = None
    if cuadro.id in CON_AUXILIARES:
        formulas = _formulas_auxiliares(cuadro)
        vacios = _codigo_vacio(cuadro, renglones)
        if vacios:
            raise tce.ErrorTabulados([
                f"{cuadro.ruta.name}: en {len(vacios)} renglón(es) (filas {', '.join(str(r.fila) for r in vacios)}) "
                "no hay etiqueta de Rama, Subrama ni Clase, y la fórmula de «Código» de la hoja "
                f"{nombre} daría vacío (unidad de nivel Sector o Subsector). No se escribe la hoja: "
                "las hojas que buscan por «Código» no encontrarían esos renglones."])

    # Última columna con contenido de los encabezados o de los datos; la siguiente queda vacía.
    ultima = max([c + 1 for f in encabezado for c, v in enumerate(f) if v is not None]
                 + [len(r.valores) for r in renglones])
    col_origen = ultima + 2

    ws = libro.create_sheet(nombre)
    for i, fila in enumerate(encabezado, 1):
        for c, v in enumerate(fila, 1):
            if v is not None:
                _escribir(ws, i, c, v)
    ws.cell(row=FILAS_ENCABEZADO, column=col_origen, value=FILA_ORIGEN)
    if formulas:
        ws.cell(row=FILAS_ENCABEZADO, column=col_origen + 1, value=CODIGO)
        ws.cell(row=FILAS_ENCABEZADO, column=col_origen + 2, value=NUM_ESTRATO)
    for i, renglon in enumerate(renglones, PRIMERA_FILA_DATOS):
        for c, v in enumerate(renglon.valores, 1):
            if v is not None:
                _escribir(ws, i, c, v)
        ws.cell(row=i, column=col_origen, value=renglon.fila)
        if formulas:
            ws.cell(row=i, column=col_origen + 1, value=formulas[0].format(r=i))
            ws.cell(row=i, column=col_origen + 2, value=formulas[1].format(r=i))
    return ws
