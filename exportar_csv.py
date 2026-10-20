#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
exportar_csv.py — Versión CSV, lista para exportar, de las tablas de cada industria.

Insumo : los Excel que genera ejecutar.py en resultados/<Industria>/MIP/ y en
         resultados/<Industria>/Indicadores_CE/ (también acepta el formato
         anterior resultados/MIP_por_industria/<industria>/).
Salida : resultados/<Industria>/CSV/ con DOS juegos de archivos y un origen_csv.txt:

  CSV/maqueta/      Las tablas del Word, para quien arma la maqueta, una por gráfica y
                    con el mismo título que lleva la gráfica en el Word. Capítulo de
                    cadenas de valor: proveedores, insumos nacionales e importados,
                    comparativo de insumos, componentes del VBP, demandas y clientes,
                    solo el agregado de la industria (formato de los CSV de referencia
                    de la tutora, 15 oct 2026). Capítulo de Censos: los doce
                    indicadores con lo que dibuja cada gráfica (prompt 05 y
                    motores/graficas_ce.py): el primer bloque de la hoja final, que es
                    el agregado, salvo 05 y 09 (todos los renglones) y 12 (todos los
                    bloques, uno por unidad). Más ImportanciaClases_<Ind>.csv (hoja
                    Importancia_clases del Excel 01, E13: la tabla del "Prompt
                    específico para Hoja 3" de la tutora), si la industria tiene más
                    de una unidad.
  CSV/hojas_excel/  El volcado completo de cada hoja de tabla de los Excel (todas las
                    unidades SCIAN y todos los bloques), por si se necesita el detalle:
                    InsTot, Origen, Demandas, Clientes, VAB y Comparativos del MIP y la
                    hoja final de cada uno de los 12 Excel de Censos (más la hoja
                    Importancia_clases del 01). La hoja Oraciones del 01 no se
                    exporta: son campos solo para el Word (E11).
  origen_csv.txt    De qué Excel, hoja y filas salió cada CSV, cuántas cifras se
                    comprobaron contra el Excel y qué se omitió.

Uso:
    python3 exportar_csv.py                       menú: una industria o TODAS (Enter)
    python3 exportar_csv.py resultados/Calzado    solo esa carpeta de industria
    python3 exportar_csv.py <archivo.xlsx> ...    solo esos Excel (CSV/ junto a ellos)
    python3 exportar_csv.py --outdir <carpeta>    deja los CSV en esa carpeta

Contrato: prompts/06_Exportacion_CSV.md. Este programa es de la etapa de
PRESENTACIÓN: no calcula, no normaliza, no redondea por su cuenta y no inventa
nada. Las tablas del Word se leen con los MISMOS lectores de reporte_mip.py
(parse_instot, parse_origen, parse_comparativos, parse_demandas, parse_clientes)
y los títulos de Censos salen de su diccionario TITULOS_GRAFICA_CE, así que cada
CSV de maqueta/ trae exactamente las filas y el título de la gráfica del Word.

Clave SCIAN (16 oct 2026, a partir de los CSV de Calzado de la tutora, que encabezan
cada tabla con "3162 - Fabricación de calzado"): las seis tablas de cadenas de valor de
maqueta/ llevan en el título "(SCIAN <código> - <nombre>)" y Demandas una primera
columna con el nivel ("Rama", "Clase"…) y esa misma etiqueta de fila. La clave se LEE de
las filas "Código rector", "Nombre rector" y "Nivel rector" de Validacion
(reporte_mip.rector_desde_validacion); si faltan, los títulos van sin clave, la
etiqueta queda vacía y se avisa. Los CSV de Censos no la llevan: su base es la rama de
los Censos Económicos, que no siempre coincide con la unidad de la MIP.

Reglas del formato CSV (prompt maestro de la tutora; el número es el de su regla):
  1  No inventa datos: solo copia celdas; una celda vacía es un campo vacío (nunca 0).
  2  No cambia nombres: títulos, encabezados y categorías salen con el texto de la
     fuente (solo se quitan saltos de línea y espacios sobrantes dentro del texto).
     Los rótulos de las filas Total se dejan como vienen del Excel ("Total",
     "Total ajustado (sin comercio)", "DI - Demanda intermedia ajustada"): si se
     quieren otros, se cambian en el Excel (pendiente 9.5 y prompt 06).
  3-6 No agrega notas, fuentes, observaciones ni metadatos: fuera las filas "Nota:",
     los pies de bloque, las filas de unidad sueltas, la hoja Validacion y la hoja
     Fuente. Lo omitido queda registrado en origen_csv.txt y en consola.
  7  Sin símbolo %: los valores van como número; "41.8 %" en una celda de texto se
     escribe 41.8. Los ENCABEZADOS llamados "%" se conservan por la regla 2.
  8  Punto decimal; sin separador de miles.
  9  Mismos decimales que la fuente: se escribe el valor tal como está guardado en
     la celda, sin ceros de relleno (100, 16, 2.7), igual que los CSV de referencia.
 10  Nombres de categorías exactos (regla 2).
 11  Varios bloques en un archivo: fila vacía entre bloques, título y encabezados
     repetidos en cada uno.
 12  La fila "Total" se incluye solo si existe en la fuente (no se suma nada).
 13  El CSV lleva únicamente título, encabezados y datos.

Qué NO se exporta en hojas_excel/ y por qué (detalle en el prompt 06):
  - Hojas que no son tablas de resultados: Validacion (memoria de cálculo), Fuente
    (ficha de fuente), Rama_y_clases_detectadas (detección de la base, absolutos),
    hojas de cálculo Base*/Calc*/BaseCalc* y las auxiliares ocultas de las gráficas.
  - Campos que existen solo para que el Word no calcule (PLAN_EQUIPO.md 5.4): filas
    "Mapa: ..." y "Principales proveedores (suma de los cuatro primeros)", columnas
    "Destacado" y "Comparación con la industria", y la columna "Nivel" del
    indicador 09 de Censos (marca el agregado para el Word y el PNG, tarea E4).
    La columna "Total" del bloque D de Demandas sí se conserva (regla 12).
  - Filas de unidad sueltas ("%", "(Porcentaje)") y filas "Nota: ...".

Detección en hojas_excel/: todo dinámico (CLAUDE.md). Bloques por filas y columnas
vacías; título = fila de una sola celda de texto antes de los encabezados;
encabezados = primera fila con dos o más celdas, todas de texto; un encabezado de
dos niveles (CE 06 y 07) se funde: "Micros (Hasta 2)". Nunca rangos fijos.

Comprobación: cada CSV se vuelve a leer y cada cifra se compara con el valor de
la celda del Excel de la que salió. Una discrepancia es ERROR en consola, en el
resumen y en origen_csv.txt.
"""

import sys

if sys.version_info < (3, 8):
    print("ERROR: este programa necesita Python 3.8 o más nuevo "
          f"(tienes {sys.version.split()[0]}).")
    sys.exit(1)

import argparse
import csv
import re
import shutil
from datetime import datetime
from pathlib import Path

try:
    from openpyxl import load_workbook
except ImportError:
    print("ERROR: falta la libreria 'openpyxl'.")
    print("       Instala los requisitos en ESTE Python:")
    print(f'       "{sys.executable}" -m pip install --user -r requirements.txt')
    sys.exit(1)

# Mensajes de consola legibles (consola.py, archivo COMPARTIDO en la raíz) y los
# lectores del Word (reporte_mip.py, EQUIPO WORD): las tablas de maqueta/ se leen
# con las mismas funciones que usa el Word, para que sean idénticas a sus gráficas.
sys.path.insert(0, str(Path(__file__).resolve().parent))
try:
    import consola as con
except ImportError:
    print("ERROR: falta el archivo consola.py junto a exportar_csv.py.")
    print("       Copia la carpeta completa del programa (o vuelve a descargar el ZIP).")
    sys.exit(1)
try:
    import reporte_mip as rm
except ImportError as e:
    print("ERROR: no se pudo cargar reporte_mip.py junto a exportar_csv.py "
          f"({e}). Las tablas de maqueta/ se leen con sus mismos lectores.")
    print("       Copia la carpeta completa del programa e instala requirements.txt.")
    sys.exit(1)


# ----------------------------------------------------------------------
# Contrato: qué hojas se exportan y qué se omite (prompt 06)
# ----------------------------------------------------------------------
CARPETA_CSV = "CSV"
SUB_MAQUETA = "maqueta"           # tablas del Word, una por gráfica
SUB_HOJAS = "hojas_excel"         # volcado completo de cada hoja de tabla
ARCHIVO_ORIGEN = "origen_csv.txt"

# Hojas de datos del Excel MIP (PLAN_EQUIPO.md 5.1 y 5.2).
HOJAS_MIP = ("InsTot", "Origen", "Demandas", "Clientes", "VAB", "Comparativos")
# Hojas finales de los 12 Excel de Censos (prompt 05, tabla "Ind. | Hoja").
HOJAS_CE = ("TablasCon100", "Hoja1", "Tabla", "Tablas", "Final")
# Hojas conocidas que NO se exportan. "Oraciones" (Excel 01 de Censos, E11) trae los
# campos de las oraciones comparativas del Word, con su regla: existe solo para que el
# Word no calcule (PLAN_EQUIPO.md 5.6), como las filas y columnas de 5.4.
HOJAS_OMITIDAS = ("Validacion", "Fuente", "Rama_y_clases_detectadas",
                  "DatosGorigen", "DatosGorigencomp", "Oraciones")
# Hoja "Importancia_clases" del Excel 01 de Censos (E13, 9.37): participación de cada
# unidad en el total de la industria. Se exporta aparte de HOJAS_CE porque no es la
# hoja de la gráfica ce01: va a maqueta/ como ImportanciaClases_<Ind>.csv (el
# "Prompt específico para Hoja 3" de la tutora, 15 oct 2026) y a hojas_excel/ completa.
HOJA_IMPORTANCIA = "Importancia_clases"
CSV_IMPORTANCIA = "ImportanciaClases"
# Prefijos de hojas de cálculo de Censos (conservan fórmulas o la base cruda).
PREFIJOS_CALCULO = ("Base", "Calc")
# Campos que existen solo para que el Word no calcule (PLAN_EQUIPO.md 5.4) y la
# columna "Nivel" de CE 09, que marca el agregado para el Word y el PNG (E4).
FILAS_SOLO_WORD = ("Mapa:", "Principales proveedores (suma de los cuatro primeros)")
COLUMNAS_SOLO_WORD = ("Destacado", "Comparación con la industria", "Nivel")
# Censos en maqueta/: qué parte de la hoja final dibuja la gráfica del Word
# (motores/graficas_ce.py): "primero" = el primer bloque, que es el agregado de la
# industria; "todos" = todos los renglones o bloques (05 y 09: un renglón por
# unidad; 12: un bloque por unidad).
BLOQUES_CE_MAQUETA = {"05": "todos", "09": "todos", "12": "todos"}
# Filas de unidad sueltas y filas de nota (reglas 3 a 7).
FILAS_UNIDAD = ("%", "(porcentaje)", "porcentaje")
PREFIJOS_NOTA = ("nota:", "nota.", "nota ")


# ----------------------------------------------------------------------
# Celdas: texto y números tal como están guardados
# ----------------------------------------------------------------------
def texto(v):
    """Texto de una celda sin saltos de línea ni espacios repetidos (regla 2)."""
    return re.sub(r"\s+", " ", str(v)).strip()


def es_vacio(v):
    return v is None or (isinstance(v, str) and not v.strip())


def es_texto(v):
    return isinstance(v, str) and bool(v.strip())


def numero_a_texto(v):
    """Número tal como está guardado, sin ceros de relleno ni ruido de coma
    flotante: 100 → '100', 16.0 → '16', 2.7 → '2.7', 625.363000000001 → '625.363'
    (reglas 8 y 9; mismo criterio que los CSV de referencia de la tutora)."""
    if isinstance(v, bool):
        return "1" if v else "0"
    if isinstance(v, int):
        return str(v)
    s = ("%.10f" % v).rstrip("0").rstrip(".")
    return s if s not in ("", "-0") else "0"


def celda_a_texto(valor):
    """Campo CSV de una celda: vacío, número o texto limpio. Un texto que sea un
    número con % ('41.8 %') se escribe sin el símbolo (regla 7)."""
    if es_vacio(valor):
        return ""
    if isinstance(valor, (int, float)):
        return numero_a_texto(valor)
    if isinstance(valor, datetime):
        return valor.strftime("%Y-%m-%d")
    t = texto(valor)
    m = re.fullmatch(r"(-?\d+(?:\.\d+)?)\s*%", t)
    if m:
        return m.group(1)
    if re.fullmatch(r"\d+\.0", t):             # código SCIAN que llegó como '3162.0'
        return t[:-2]
    return t


# ----------------------------------------------------------------------
# Juego hojas_excel/: lectura dinámica de una hoja completa
# ----------------------------------------------------------------------
def cuadricula(ws):
    """Matriz [fila][columna] de valores de toda la hoja."""
    return [[c.value for c in fila] for fila in ws.iter_rows()]


def grupos_de_columnas(matriz):
    """Columnas con algún dato, agrupadas en tramos contiguos separados por
    columnas totalmente vacías (CE 06 y 07 traen los bloques lado a lado)."""
    if not matriz:
        return []
    ncol = max(len(f) for f in matriz)
    con_dato = [any(j < len(f) and not es_vacio(f[j]) for f in matriz) for j in range(ncol)]
    grupos, actual = [], []
    for j, hay in enumerate(con_dato):
        if hay:
            actual.append(j)
        elif actual:
            grupos.append(actual)
            actual = []
    if actual:
        grupos.append(actual)
    return grupos


def celdas(matriz, i, cols):
    return [matriz[i][j] if j < len(matriz[i]) else None for j in cols]


def corridas(matriz, cols):
    """Tramos de filas consecutivas con algún dato dentro de las columnas `cols`."""
    tramos, actual = [], []
    for i in range(len(matriz)):
        if any(not es_vacio(v) for v in celdas(matriz, i, cols)):
            actual.append(i)
        elif actual:
            tramos.append(actual)
            actual = []
    if actual:
        tramos.append(actual)
    return tramos


def _clasifica_una_celda(t):
    """Fila de una sola celda de texto antes de los encabezados: 'notas',
    'unidades' o 'titulos' (la clave del registro donde se guarda)."""
    bajo = t.lower()
    if bajo.startswith(PREFIJOS_NOTA):
        return "notas"
    if bajo in FILAS_UNIDAD:
        return "unidades"
    return "titulos"


def _fila_es_encabezado(fila):
    llenas = [v for v in fila if not es_vacio(v)]
    return len(llenas) >= 2 and all(isinstance(v, str) for v in llenas)


def _segundo_nivel(fila_enc, fila_sig):
    """¿`fila_sig` es el segundo renglón de un encabezado de dos niveles? Sí
    cuando es solo texto y rellena huecos del primer renglón (CE 06 y 07)."""
    llenas = [v for v in fila_sig if not es_vacio(v)]
    if not llenas or not all(isinstance(v, str) for v in llenas):
        return False
    return any(es_vacio(a) and not es_vacio(b) for a, b in zip(fila_enc, fila_sig))


def fundir_encabezados(arriba, abajo):
    """'Micros' sobre 'Hasta 2' → 'Micros (Hasta 2)'. El nivel de arriba se
    extiende a la derecha mientras el de abajo tenga texto (celdas combinadas)."""
    nombres, memoria = [], None
    for a, b in zip(arriba, abajo):
        if not es_vacio(a):
            memoria = texto(a)
        if not es_vacio(b):
            nombres.append(f"{memoria} ({texto(b)})" if memoria else texto(b))
        else:
            nombres.append(texto(a) if not es_vacio(a) else "")
    return nombres


def analizar_corrida(matriz, filas, cols):
    """Separa un tramo de filas en títulos, notas, unidades, encabezados y datos."""
    r = {"titulos": [], "notas": [], "unidades": [], "encabezado": None, "datos": []}
    k = 0
    while k < len(filas):
        fila = celdas(matriz, filas[k], cols)
        llenas = [v for v in fila if not es_vacio(v)]
        if r["encabezado"] is None:
            if len(llenas) == 1 and isinstance(llenas[0], str):
                t = texto(llenas[0])
                r[_clasifica_una_celda(t)].append(t)
                k += 1
                continue
            if _fila_es_encabezado(fila):
                if k + 1 < len(filas) and _segundo_nivel(fila, celdas(matriz, filas[k + 1], cols)):
                    r["encabezado"] = fundir_encabezados(fila, celdas(matriz, filas[k + 1], cols))
                    k += 2
                else:
                    r["encabezado"] = [texto(v) if not es_vacio(v) else "" for v in fila]
                    k += 1
                continue
            # datos sin encabezado (no debería pasar): se conservan y se avisa
            r["encabezado"] = []
            continue
        r["datos"].append(fila)
        k += 1
    return r


def limpiar_bloque(encabezado, datos):
    """Quita columnas vacías y campos solo-Word; devuelve (encabezado, filas, omitidas)."""
    omitidas = {"filas_word": 0, "columnas_word": []}
    ncol = max([len(encabezado)] + [len(f) for f in datos]) if (encabezado or datos) else 0
    enc = list(encabezado) + [""] * (ncol - len(encabezado))
    filas = []
    for f in datos:
        primera = next((texto(v) for v in f if es_texto(v)), "")
        if primera.startswith(FILAS_SOLO_WORD):
            omitidas["filas_word"] += 1
            continue
        filas.append(list(f) + [None] * (ncol - len(f)))
    conservar = []
    for j in range(ncol):
        if enc[j] in COLUMNAS_SOLO_WORD:
            omitidas["columnas_word"].append(enc[j])
            continue
        if not enc[j] and all(es_vacio(f[j]) for f in filas):
            continue                              # columna sin encabezado ni datos
        conservar.append(j)
    return ([enc[j] for j in conservar],
            [[f[j] for j in conservar] for f in filas], omitidas)


def bloques_de_hoja(ws, titulo_respaldo=None):
    """Bloques exportables de una hoja completa: lista de dict(titulo, encabezado,
    filas) y un registro de lo omitido. `titulo_respaldo` (CE: la línea
    "Indicador:" de la hoja Fuente) se usa solo si la hoja no trae título general."""
    matriz = cuadricula(ws)
    bloques = []
    registro = {"notas": [], "unidades": [], "pies": [], "filas_word": 0,
                "columnas_word": set(), "sin_encabezado": 0}
    general = None
    for g, cols in enumerate(grupos_de_columnas(matriz)):
        for t, filas in enumerate(corridas(matriz, cols)):
            r = analizar_corrida(matriz, filas, cols)
            registro["notas"] += r["notas"]
            registro["unidades"] += r["unidades"]
            if r["encabezado"] is None:
                # corrida solo de texto: título general si es la primera de la
                # hoja; si no, pie de bloque (notas) que no se exporta
                if g == 0 and t == 0 and general is None and r["titulos"]:
                    general = r["titulos"]
                else:
                    registro["pies"] += r["titulos"]
                continue
            if r["encabezado"] == []:
                registro["sin_encabezado"] += 1
            titulos = r["titulos"]
            if general is None and g == 0 and t == 0:
                general = titulos[:-1]            # lo que precede al título del bloque
                titulos = titulos[-1:]
            partes = list(general or ([titulo_respaldo] if titulo_respaldo else [])) + titulos
            enc, filas_b, om = limpiar_bloque(r["encabezado"], r["datos"])
            registro["filas_word"] += om["filas_word"]
            registro["columnas_word"].update(om["columnas_word"])
            if not filas_b:
                continue
            bloques.append({"titulo": " — ".join(p for p in partes if p),
                            "subtitulo": " — ".join(titulos),
                            "encabezado": enc, "filas": filas_b})
    return bloques, registro


# ----------------------------------------------------------------------
# Juego maqueta/: las tablas del Word, con los lectores de reporte_mip.py
# ----------------------------------------------------------------------
def nombre_editorial(wb, industria_legible):
    """Nombre de la industria para los títulos, igual que el Word (tarea W6):
    la fila "Nombre editorial" de Validacion; si falta, el nombre adaptativo."""
    nombre = rm.nombre_editorial_desde_validacion(wb)
    if nombre:
        return nombre, None
    nombre_act, es_agregado = industria_legible, False
    if "InsTot" in wb.sheetnames:
        titulo, filas, _resto = rm.parse_instot(wb["InsTot"])
        if filas and titulo:
            es_agregado = titulo.lower().startswith("agregado")
            m = re.match(r"\s*(\d{2,6})\s*-\s*(.+)", titulo)
            if m:
                nombre_act = m.group(2).strip()
            elif es_agregado:
                nombre_act = f"la industria de {industria_legible}"
            else:
                nombre_act = titulo
    nombre = rm.nombre_industria(nombre_act, es_agregado,
                                 rm.nombre_desde_validacion(wb) or industria_legible)
    return nombre, ("Validacion no trae la fila \"Nombre editorial\"; los títulos usan "
                    f"el nombre adaptativo \"{nombre}\", igual que el Word.")


def _valor_total(ws, col_txt, col_val, prefijo):
    """Valor de la ÚLTIMA fila cuyo texto en col_txt empieza con `prefijo`
    (la fila Total del último bloque), o None. Solo lectura (regla 12)."""
    valor = None
    for r in rm.hoja_a_filas(ws):
        if rm._celda_txt(r, col_txt).startswith(prefijo):
            v = r[col_val] if len(r) > col_val else None
            valor = float(v) if rm.es_num(v) else None
    return valor


def _cod_con(cod, con):
    """'327213 - Fabricación de envases…' (una sola columna, como los CSV de referencia)."""
    return f"{cod} - {con}" if cod else con


def etiqueta_clave(clave):
    """'3162 - Fabricación de calzado' a partir de la clave de Validacion."""
    return f"{clave['codigo']} - {clave['nombre']}" if clave else ""


def tablas_word(wb, IND, clave=None):
    """Las tablas del capítulo de cadenas de valor del Word, en el orden de sus
    secciones. Devuelve [(nombre_base, [bloques], origen)] y avisos; una tabla
    que el Word dejaría en [PENDIENTE] no se escribe y se avisa. `clave` es la
    clave SCIAN de la industria (rector_desde_validacion): va en los títulos y
    como etiqueta de fila en Demandas; None = sin clave (se avisa)."""
    hojas = set(wb.sheetnames)
    tablas, avisos = [], []
    if clave is None:
        avisos.append("maqueta: Validacion no trae las filas \"Código rector\", \"Nombre "
                      "rector\" y \"Nivel rector\" con dato: títulos sin clave SCIAN y "
                      "Demandas con la etiqueta de unidad vacía.")

    def fila(*vals):
        return list(vals)

    def titulo(t):
        return f"{t} (SCIAN {etiqueta_clave(clave)})" if clave else t

    # 2. Proveedores estratégicos: InsTot, último bloque (Total + Top 10 + Resto)
    if "InsTot" in hojas:
        _t, datos, resto = rm.parse_instot(wb["InsTot"])
        if datos:
            filas = []
            total = _valor_total(wb["InsTot"], 1, 2, "Total")
            if total is not None:
                filas.append(fila("Total", total))
            filas += [fila(_cod_con(c, d), p) for c, d, p in datos]
            if resto:
                filas.append(fila(*resto))
            tablas.append(("InsumTot", [{"titulo": titulo(f"Proveedores estratégicos de {IND}"),
                                         "encabezado": ["Concepto", "%"], "filas": filas}],
                           "hoja InsTot, último bloque (parse_instot: Total + Top 10 + Resto)"))
        else:
            avisos.append("maqueta: sin tabla de proveedores (InsTot sin bloque Total…Resto).")
    else:
        avisos.append("maqueta: sin tabla de proveedores (falta la hoja InsTot).")

    # 3. Integración nacional e importada: Origen, último bloque
    if "Origen" in hojas:
        filas_o = rm.parse_origen(wb["Origen"])
        if filas_o:
            filas = [fila(_cod_con(c, d), nac, imp) for c, d, _tot, nac, imp in filas_o]
            tablas.append(("InsumosNacionalesImportados",
                           [{"titulo": titulo(f"Integración nacional e importada de insumos de {IND}"),
                             "encabezado": ["Concepto", "Nal", "Imp"], "filas": filas}],
                           "hoja Origen, último bloque (parse_origen: Total ajustado + Top 10 + Resto; "
                           "celda vacía = sin desglose, n.d.)"))
        else:
            avisos.append("maqueta: sin tabla nacional/importado (Origen sin fila Total ajustado).")
    else:
        avisos.append("maqueta: sin tabla nacional/importado (falta la hoja Origen).")

    # 4 y 5. Comparativos A (origen de insumos) y B (componentes del VBP)
    comp = rm.parse_comparativos(wb["Comparativos"]) if "Comparativos" in hojas else {}
    if comp.get("A"):
        tablas.append(("ComparativoInsumos",
                       [{"titulo": titulo("Comparativo de insumos: nacionales e importados"),
                         "encabezado": ["Concepto", "Insumos nacionales", "Insumos importados"],
                         "filas": [fila(c, nac, imp) for c, nac, imp, _cmp in comp["A"]]}],
                       "hoja Comparativos, bloque A (parse_comparativos), cinco conceptos"))
    else:
        avisos.append("maqueta: sin comparativo de insumos (Comparativos sin bloque A).")
    if comp.get("B"):
        tablas.append(("VAB",
                       [{"titulo": titulo("Componentes del Valor de la producción"),
                         "encabezado": ["Denominación", "Insumos totales", "Valor agregado bruto"],
                         "filas": [fila(c, ins, vab) for c, ins, vab, _cmp in comp["B"]]}],
                       "hoja Comparativos, bloque B (parse_comparativos), cinco conceptos"))
    else:
        avisos.append("maqueta: sin componentes del VBP (Comparativos sin bloque B).")

    # 6 y 7. Demandas: fila del agregado, bloque B (DI/DF) y bloque D (consumo/exportaciones)
    if "Demandas" in hojas:
        A, B, bloque, _total_D = rm.parse_demandas(wb["Demandas"])
        bloques = []
        # Primera columna como en los CSV de la tutora ("Rama" / "Clase" y
        # "3162 - Fabricación de calzado"); vacía si Validacion no trae la clave.
        col_unidad = (clave.get("nivel") or "Unidad SCIAN") if clave else "Unidad SCIAN"
        etiqueta = etiqueta_clave(clave)
        if A and A.get("Demanda intermedia") is not None and A.get("Demanda final") is not None:
            bloques.append({"titulo": titulo(f"Demanda final e intermedia de {IND}"),
                            "encabezado": [col_unidad, "Demanda intermedia", "Demanda final"],
                            "filas": [fila(etiqueta, A["Demanda intermedia"], A["Demanda final"])]})
        else:
            avisos.append("maqueta: Demandas sin bloque B (demanda final e intermedia).")
        if B and None not in B.values():
            bloques.append({"titulo": titulo(f"Componentes de la demanda final de {IND}"),
                            "encabezado": [col_unidad, rm.CONSUMO, "Exportaciones"],
                            "filas": [fila(etiqueta, B[rm.CONSUMO], B["Exportaciones"])]})
            if bloque != "D":
                avisos.append(f"maqueta: componentes de la demanda final tomados del bloque {bloque} "
                              "(no existe el bloque D); no suman 100.")
        else:
            avisos.append("maqueta: Demandas sin bloque de composición simplificada.")
        if bloques:
            tablas.append(("Demandas", bloques,
                           "hoja Demandas, fila del agregado: bloque B (DI y DF sobre la producción) "
                           f"y bloque {bloque or '-'} (consumo y exportaciones sobre la demanda final), "
                           "parse_demandas"))
    else:
        avisos.append("maqueta: sin tablas de demanda (falta la hoja Demandas).")

    # 8. Clientes estratégicos: Clientes, último bloque (DI + Top 10 + Resto)
    if "Clientes" in hojas:
        _t, cl, cresto = rm.parse_clientes(wb["Clientes"])
        if cl:
            filas = []
            total = _valor_total(wb["Clientes"], 0, 1, "DI - Demanda intermedia")
            if total is not None:
                filas.append(fila("DI - Demanda intermedia ajustada", total))
            filas += [fila(d, p) for d, p in cl]
            if cresto:
                filas.append(fila(*cresto))
            tablas.append(("Clientes", [{"titulo": titulo(f"Clientes estratégicos de {IND}"),
                                         "encabezado": ["Actividad", "%"], "filas": filas}],
                           "hoja Clientes, último bloque (parse_clientes: DI + Top 10 + Resto)"))
        else:
            avisos.append("maqueta: sin tabla de clientes (Clientes sin bloque DI…Resto).")
    else:
        avisos.append("maqueta: sin tabla de clientes (falta la hoja Clientes).")
    return tablas, avisos


def numero_ce(xls):
    """'01'…'12' del nombre del Excel de Censos (01_Estratos_…), o None."""
    m = re.match(r"(\d{2})_", xls.name)
    return m.group(1) if m and m.group(1) in rm.TITULOS_GRAFICA_CE else None


def tabla_importancia(ws, IND):
    """Tabla "Importancia de las clases que componen la industria" (hoja
    Importancia_clases del Excel 01, E13) con el formato del prompt de la tutora:
    título con el nombre editorial en lugar de "la industria" (la hoja termina con
    ese texto), y las dos primeras columnas (código y denominación) unidas en una,
    "316211 Fabricación de…", como InsumTot. Solo lee y une textos."""
    bloques, _reg = bloques_de_hoja(ws)
    salida = []
    for b in bloques:
        general = b["titulo"]
        sufijo = " — " + b["subtitulo"]
        if b["subtitulo"] and general.endswith(sufijo):
            general = general[:-len(sufijo)]
        titulo = re.sub(r"la industria$", IND, general) if general.endswith("la industria") \
            else f"{general} ({IND})"
        enc, filas = b["encabezado"], b["filas"]
        if len(enc) >= 2 and enc[1] == "Denominación":
            enc = [enc[0]] + enc[2:]
            filas = [[" ".join(texto(v) for v in f[:2] if not es_vacio(v))] + f[2:] for f in filas]
        salida.append({"titulo": titulo, "encabezado": enc, "filas": filas})
    return salida


def tabla_word_ce(num, ws, IND, respaldo):
    """La tabla de la gráfica del indicador `num` tal como la dibuja el Word:
    bloques de la hoja final (lectura dinámica de bloques_de_hoja) recortados a
    lo que grafica motores/graficas_ce.py (BLOQUES_CE_MAQUETA), con el título de
    la gráfica del Word (TITULOS_GRAFICA_CE). Devuelve ([bloques], detalle, registro)."""
    bloques, reg = bloques_de_hoja(ws, respaldo)
    titulo, _unidades = rm.titulo_grafica_ce(num, IND)
    modo = BLOQUES_CE_MAQUETA.get(num, "primero")
    if modo == "primero":
        bloques = bloques[:1]
        detalle = (f"hoja {ws.title}, primer bloque (el agregado de la industria, como la "
                   f"gráfica ce{num} del Word)")
    else:
        detalle = f"hoja {ws.title}, todos los bloques (como la gráfica ce{num} del Word)"
    salida = []
    for b in bloques:
        sub = b.get("subtitulo", "") if (modo == "todos" and len(bloques) > 1) else ""
        salida.append({"titulo": f"{titulo} — {sub}" if sub else titulo,
                       "encabezado": b["encabezado"], "filas": b["filas"]})
    return salida, detalle, reg


# ----------------------------------------------------------------------
# Escritura y comprobación del CSV
# ----------------------------------------------------------------------
def escribir_csv(ruta, bloques):
    """Un CSV con los bloques separados por fila vacía (regla 11). UTF-8 con BOM
    para que Excel en Windows muestre bien los acentos al abrirlo con doble clic."""
    with open(ruta, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        for n, b in enumerate(bloques):
            if n:
                w.writerow([])
            w.writerow([b["titulo"]])
            w.writerow(b["encabezado"])
            for fila in b["filas"]:
                w.writerow([celda_a_texto(v) for v in fila])


def comprobar_csv(ruta, bloques):
    """Vuelve a leer el CSV y compara cada campo con el valor del que salió.
    Devuelve (cifras comprobadas, lista de discrepancias)."""
    with open(ruta, encoding="utf-8-sig", newline="") as f:
        lineas = list(csv.reader(f))
    esperadas = []
    for n, b in enumerate(bloques):
        if n:
            esperadas.append(("sep", []))
        esperadas.append(("txt", [b["titulo"]]))
        esperadas.append(("txt", list(b["encabezado"])))
        for fila in b["filas"]:
            esperadas.append(("datos", fila))
    problemas, cifras = [], 0
    if len(lineas) != len(esperadas):
        return 0, [f"el CSV tiene {len(lineas)} líneas y debía tener {len(esperadas)}"]
    for i, (leida, (tipo, esp)) in enumerate(zip(lineas, esperadas), 1):
        if tipo == "datos":
            for j, (v, campo) in enumerate(zip(esp, leida), 1):
                if isinstance(v, (int, float)) and not isinstance(v, bool):
                    try:
                        ok = abs(float(campo) - v) < 1e-9
                    except ValueError:
                        ok = False
                    if not ok:
                        problemas.append(f"línea {i}, campo {j}: CSV '{campo}' ≠ fuente {v!r}")
                    cifras += 1
                elif celda_a_texto(v) != campo:
                    problemas.append(f"línea {i}, campo {j}: CSV '{campo}' ≠ fuente {v!r}")
        elif [str(x) for x in esp] != leida:
            problemas.append(f"línea {i}: '{' | '.join(leida)}' ≠ '{' | '.join(str(x) for x in esp)}'")
    return cifras, problemas


# ----------------------------------------------------------------------
# Qué Excel se exportan y a dónde
# ----------------------------------------------------------------------
def relativa(p, raiz):
    """Ruta corta para mensajes: relativa a la carpeta del programa si se puede."""
    try:
        return Path(p).resolve().relative_to(raiz)
    except ValueError:
        return Path(p)


def es_mip(xls):
    return re.match(r"MIP[_ ].+[_ ]Resultados", xls.stem, re.I) is not None


def es_ce(xls):
    return re.match(r"\d{2}_", xls.name) is not None


def titulo_fuente(wb):
    """Nombre del indicador CE según su hoja Fuente ('Indicador: ...'); None si no está."""
    if "Fuente" not in wb.sheetnames:
        return None
    for fila in wb["Fuente"].iter_rows(values_only=True):
        for v in fila:
            if isinstance(v, str) and v.strip().lower().startswith("indicador:"):
                return texto(v.split(":", 1)[1])
    return None


def hojas_exportables(wb, tipo):
    """(hojas que se exportan en hojas_excel/, avisos) según el tipo ('mip' o 'ce')."""
    permitidas = HOJAS_MIP if tipo == "mip" else HOJAS_CE
    elegidas, avisos = [], []
    for ws in wb.worksheets:
        if ws.sheet_state != "visible":
            continue
        if ws.title in permitidas:
            elegidas.append(ws)
        elif ws.title in HOJAS_OMITIDAS or ws.title.startswith(PREFIJOS_CALCULO) \
                or (tipo == "ce" and ws.title == HOJA_IMPORTANCIA):
            continue                              # Importancia_clases se exporta aparte
        else:
            avisos.append(f"hoja '{ws.title}' no está en la lista de hojas de tabla del "
                          "prompt 06; no se exporta (si debe salir, hay que agregarla).")
    return elegidas, avisos


def nombre_csv_hoja(xls, hoja, tipo, industria, varias):
    """hojas_excel/: MIP → <Hoja>_<Industria>.csv; CE → el nombre del Excel (ya
    trae número de indicador e industria), más _<Hoja> si tuviera varias."""
    if tipo == "mip":
        return f"{hoja}_{industria}.csv"
    return f"{xls.stem}_{hoja}.csv" if varias else f"{xls.stem}.csv"


def excels_de_carpeta(carpeta):
    """Excel exportables de una carpeta de industria (opción 3 de ejecutar.py:
    MIP/ e Indicadores_CE/; formato anterior: los MIP_*_Resultados.xlsx sueltos)."""
    lista = []
    for sub in ("MIP", "Indicadores_CE"):
        if (carpeta / sub).is_dir():
            lista += sorted(p for p in (carpeta / sub).glob("*.xlsx")
                            if not p.name.startswith("~$") and (es_mip(p) or es_ce(p)))
    lista += sorted(p for p in carpeta.glob("MIP_*_Resultados.xlsx") if not p.name.startswith("~$"))
    return lista


def carpetas_industria(raiz):
    """Carpetas de industria con resultados: resultados/<Industria>/ (MIP/ o
    Indicadores_CE/) y resultados/MIP_por_industria/<industria>/."""
    res = raiz / "resultados"
    if not res.is_dir():
        return []
    carpetas = [d for d in sorted(res.iterdir())
                if d.is_dir() and ((d / "MIP").is_dir() or (d / "Indicadores_CE").is_dir())]
    viejo = res / "MIP_por_industria"
    if viejo.is_dir():
        carpetas += [d for d in sorted(viejo.iterdir())
                     if d.is_dir() and list(d.glob("MIP_*_Resultados.xlsx"))]
    return [c for c in carpetas if excels_de_carpeta(c)]


def elegir_carpetas(raiz):
    lista = carpetas_industria(raiz)
    if not lista:
        con.caja_alerta("No hay Excel de resultados que exportar",
                        ["Primero corre el paso 1:  python3 ejecutar.py  (opción 3, Enter).",
                         "Ese paso deja los Excel MIP y de Censos en resultados/<Industria>/;",
                         "este programa solo los convierte a CSV."], con.ROJO)
        sys.exit(1)
    con.seccion("¿De qué industria quieres los CSV?")
    print("  0) TODAS")
    for i, c in enumerate(lista, 1):
        print(f"  {i}) {c.relative_to(raiz)}")
    resp = con.pregunta("Escribe el número (Enter = TODAS): ", "")
    if resp.isdigit() and 1 <= int(resp) <= len(lista):
        return [lista[int(resp) - 1]]
    if resp not in ("", "0"):
        con.aviso(f"Opción '{resp}' no reconocida; se exportarán TODAS.")
    return lista


# ----------------------------------------------------------------------
# Exportar
# ----------------------------------------------------------------------
def _escribir_y_comprobar(ruta, bloques, destino, origen, rel, detalle_origen, cuenta):
    """Escribe un CSV, lo comprueba, lo anota en origen_csv.txt y en consola.
    `cuenta` acumula [n_csv, n_cifras, errores]."""
    escribir_csv(ruta, bloques)
    cifras, problemas = comprobar_csv(ruta, bloques)
    cuenta[0] += 1
    cuenta[1] += cifras
    nombre = str(ruta.relative_to(destino))
    n_filas = sum(len(b["filas"]) for b in bloques)
    origen.append(f"{nombre}  <-  {rel}, {detalle_origen}: {len(bloques)} bloque(s), "
                  f"{n_filas} filas de datos, {cifras} cifras comprobadas")
    if problemas:
        cuenta[2].append(f"{nombre}: {len(problemas)} cifra(s) no coinciden; primera: {problemas[0]}")
        con.error(f"{nombre}: {len(problemas)} discrepancia(s): {problemas[0]}")
    else:
        con.ok(f"{nombre}  ({len(bloques)} bloque(s), {cifras} cifras comprobadas)")


def exportar_excel(xls, destino, industria, IND, origen, raiz, cuenta, clave=None):
    """CSV de UN Excel: maqueta/ y hojas_excel/. `IND` es el nombre editorial de
    la industria (nombre_editorial), el mismo que usa el Word; `clave`, la clave
    SCIAN de Validacion (solo la usan las tablas del MIP). Devuelve avisos."""
    tipo = "mip" if es_mip(xls) else "ce"
    wb = load_workbook(xls, data_only=True)
    rel = relativa(xls, raiz)
    avisos = []
    (destino / SUB_MAQUETA).mkdir(parents=True, exist_ok=True)
    hojas, av = hojas_exportables(wb, tipo)
    avisos += av
    respaldo = titulo_fuente(wb) if tipo == "ce" else None

    # ---- maqueta/: las tablas del Word
    if tipo == "mip":
        tablas, av = tablas_word(wb, IND, clave)
        avisos += av
        for base, bloques, detalle in tablas:
            _escribir_y_comprobar(destino / SUB_MAQUETA / f"{base}_{industria}.csv", bloques,
                                  destino, origen, rel, detalle, cuenta)
    else:
        num = numero_ce(xls)
        if num is None:
            avisos.append(f"{xls.name}: no es uno de los 12 indicadores de Censos; sin CSV de maqueta.")
        for ws in hojas:
            if num is None:
                break
            bloques, detalle, _reg = tabla_word_ce(num, ws, IND, respaldo)
            if not bloques:
                avisos.append(f"maqueta: {xls.name}, hoja {ws.title} sin bloques con datos.")
                continue
            nombre = nombre_csv_hoja(xls, ws.title, tipo, industria, len(hojas) > 1)
            _escribir_y_comprobar(destino / SUB_MAQUETA / nombre, bloques,
                                  destino, origen, rel, detalle, cuenta)
        # Importancia de las clases (E13): hoja aparte del Excel 01, solo si la
        # industria tiene más de una unidad (si no, el motor no la escribe).
        if HOJA_IMPORTANCIA in wb.sheetnames and wb[HOJA_IMPORTANCIA].sheet_state == "visible":
            ws_imp = wb[HOJA_IMPORTANCIA]
            bloques = tabla_importancia(ws_imp, IND)
            if bloques:
                _escribir_y_comprobar(destino / SUB_MAQUETA / f"{CSV_IMPORTANCIA}_{industria}.csv",
                                      bloques, destino, origen, rel,
                                      f"hoja {HOJA_IMPORTANCIA} (participación de cada unidad en el "
                                      "total de la industria; título con el nombre editorial, código "
                                      "y denominación en una columna)", cuenta)
            else:
                avisos.append(f"maqueta: {xls.name}, hoja {HOJA_IMPORTANCIA} sin bloques con datos.")
            hojas = hojas + [ws_imp]              # y completa en hojas_excel/

    # ---- hojas_excel/: volcado completo de cada hoja de tabla
    if not hojas:
        avisos.append(f"{xls.name}: ninguna hoja de tabla reconocida para hojas_excel/.")
    (destino / SUB_HOJAS).mkdir(parents=True, exist_ok=True)
    for ws in hojas:
        bloques, reg = bloques_de_hoja(ws, respaldo)
        if not bloques:
            avisos.append(f"{xls.name}, hoja {ws.title}: sin bloques con datos; no se exportó.")
            continue
        omit = []
        if reg["filas_word"]:
            omit.append(f"{reg['filas_word']} fila(s) solo para el Word (5.4)")
        if reg["columnas_word"]:
            omit.append("columna(s) solo para el Word: " + ", ".join(sorted(reg["columnas_word"])))
        if reg["notas"]:
            omit.append(f"{len(reg['notas'])} nota(s)")
        if reg["pies"]:
            omit.append(f"{len(reg['pies'])} línea(s) de pie de bloque")
        if reg["unidades"]:
            omit.append(f"{len(reg['unidades'])} fila(s) de unidad ('%' / '(Porcentaje)')")
        detalle = f"hoja {ws.title} completa" + ("; omitido: " + "; ".join(omit) if omit else "")
        if reg["sin_encabezado"]:
            avisos.append(f"{xls.name}, hoja {ws.title}: {reg['sin_encabezado']} bloque(s) sin fila "
                          "de encabezados; se exportaron solo con título y datos.")
        varias = len(hojas) > 1 and ws.title == HOJA_IMPORTANCIA   # 01: TablasCon100 conserva su nombre
        ruta = destino / SUB_HOJAS / nombre_csv_hoja(xls, ws.title, tipo, industria, varias)
        _escribir_y_comprobar(ruta, bloques, destino, origen, rel, detalle, cuenta)
    return avisos


def exportar_carpeta(nombre, excels, destino, raiz):
    """CSV de todos los Excel de una industria. Devuelve (estado, detalle)."""
    industria = re.sub(r"^\d+[\s._-]*", "", nombre) or nombre
    if destino.exists():
        shutil.rmtree(destino)
        con.nota(f"Se reemplaza la carpeta CSV de una corrida anterior: {relativa(destino, raiz)}")
    destino.mkdir(parents=True, exist_ok=True)
    origen = [f"ORIGEN DE CADA CSV — {industria} — generado por exportar_csv.py el "
              f"{datetime.now():%Y-%m-%d %H:%M}",
              f"{SUB_MAQUETA}/: las tablas del Word, una por gráfica, solo el agregado, leídas con "
              "los lectores de reporte_mip.py. "
              f"{SUB_HOJAS}/: cada hoja de tabla completa (todas las unidades y bloques).",
              "Ningún CSV calcula nada; formato: prompts/06_Exportacion_CSV.md.", ""]
    cuenta = [0, 0, []]                 # n_csv, n_cifras, errores
    avisos = []
    # Nombre editorial para los títulos, una vez por industria: del Excel MIP
    # (igual que el Word). Sin Excel MIP se usa el nombre adaptativo y se avisa.
    mips = [x for x in excels if es_mip(x)]
    clave = None
    if mips:
        wb_mip = load_workbook(mips[0], data_only=True)
        IND, aviso_nombre = nombre_editorial(wb_mip, rm.nombre_limpio(industria))
        # Clave SCIAN para los títulos de maqueta/ (filas Código/Nombre/Nivel
        # rector de Validacion); si falta, tablas_word lo avisa.
        clave = rm.rector_desde_validacion(wb_mip)
        origen.insert(3, "Clave SCIAN de la industria (Validacion, filas Código/Nombre/Nivel "
                         "rector): " + (f"{etiqueta_clave(clave)} ({clave.get('nivel') or 'nivel no indicado'})"
                                        if clave else "sin clave (ver avisos)"))
    else:
        IND = rm.nombre_industria(rm.nombre_limpio(industria), False, rm.nombre_limpio(industria))
        aviso_nombre = ("sin Excel MIP en la carpeta: los títulos de Censos usan el nombre "
                        f"adaptativo \"{IND}\" en lugar del nombre editorial de Validacion.")
    if aviso_nombre:
        avisos.append(aviso_nombre)
    for xls in excels:
        con.paso(f"{xls.parent.name}/{xls.name}")
        avisos += exportar_excel(xls, destino, industria, IND, origen, raiz, cuenta, clave)
    for a in avisos:
        con.aviso(a)
    if avisos:
        origen += ["", "AVISOS:"] + [f"  - {a}" for a in avisos]
    if cuenta[2]:
        origen += ["", "ERRORES (el CSV no coincide con la fuente):"] + [f"  - {e}" for e in cuenta[2]]
    (destino / ARCHIVO_ORIGEN).write_text("\n".join(origen) + "\n", encoding="utf-8")
    detalle = f"{cuenta[0]} CSV, {cuenta[1]} cifras comprobadas, en {relativa(destino, raiz)}"
    if cuenta[2]:
        return "error", detalle + f"; {len(cuenta[2])} archivo(s) con discrepancias"
    if avisos:
        return "aviso", detalle + f"; {len(avisos)} aviso(s) (ver {ARCHIVO_ORIGEN})"
    return "ok", detalle


def main():
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[1])
    ap.add_argument("rutas", nargs="*",
                    help="carpetas de industria o archivos .xlsx (si se omite, muestra un menú)")
    ap.add_argument("--outdir", default=None,
                    help="carpeta donde dejar los CSV (por defecto, <industria>/CSV/)")
    args = ap.parse_args()
    raiz = Path(__file__).resolve().parent
    outdir = Path(args.outdir).resolve() if args.outdir else None

    con.portada("CSV DE RESULTADOS POR INDUSTRIA — tablas del Word (maqueta) y hojas del Excel",
                subtitulo="python3 exportar_csv.py (después de python3 ejecutar.py)")

    trabajos = []                                   # (nombre, excels, destino)
    if args.rutas:
        for r in args.rutas:
            p = Path(r).resolve()
            if p.is_dir():
                excels = excels_de_carpeta(p)
                if not excels:
                    con.error(f"En {p} no hay Excel de resultados (MIP/ o Indicadores_CE/).")
                    sys.exit(1)
                trabajos.append((p.name, excels, outdir or p / CARPETA_CSV))
            elif p.is_file() and p.suffix.lower() == ".xlsx":
                # un Excel suelto: la industria es la carpeta de su resultado y los
                # CSV van a CSV/ junto a él, salvo --outdir
                ind = p.parent.parent if p.parent.name in ("MIP", "Indicadores_CE") else p.parent
                trabajos.append((ind.name, [p], outdir or p.parent / CARPETA_CSV))
            else:
                con.error(f"No existe o no es carpeta ni .xlsx: {p}")
                sys.exit(1)
    else:
        for c in elegir_carpetas(raiz):
            trabajos.append((c.name, excels_de_carpeta(c), outdir or c / CARPETA_CSV))
        print()
        con.nota(f"Los CSV se guardan en resultados/<Industria>/{CARPETA_CSV}/ "
                 f"({SUB_MAQUETA}/ y {SUB_HOJAS}/; se reemplazan en cada corrida).", sangria=3)

    marcador = []
    for i, (nombre, excels, destino) in enumerate(trabajos, 1):
        t0 = con.nivel(i, len(trabajos), nombre)
        estado, detalle = exportar_carpeta(nombre, excels, destino, raiz)
        marcador.append((nombre, estado, detalle))
        con.fin_nivel(t0)
    con.completo(len(trabajos), f"{len(trabajos)} industria(s) exportada(s)")
    con.resumen(marcador, "RESUMEN DE LOS CSV")
    return 1 if any(m[1] == "error" for m in marcador) else 0


if __name__ == "__main__":
    sys.exit(main())
