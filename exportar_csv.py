#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
exportar_csv.py — Versión CSV, lista para exportar, de las tablas validadas de
cada Excel de resultados (MIP y Censos Económicos).

Insumo : los Excel que genera ejecutar.py en resultados/<Industria>/MIP/ y en
         resultados/<Industria>/Indicadores_CE/ (también acepta el formato
         anterior resultados/MIP_por_industria/<industria>/).
Salida : resultados/<Industria>/CSV/, un .csv por hoja de tabla, más el archivo
         origen_csv.txt que dice de qué Excel, hoja y filas salió cada CSV.

Uso:
    python3 exportar_csv.py                       menú: una industria o TODAS (Enter)
    python3 exportar_csv.py resultados/Calzado    solo esa carpeta de industria
    python3 exportar_csv.py <archivo.xlsx> ...    solo esos Excel (CSV junto a ellos, en CSV/)
    python3 exportar_csv.py --outdir <carpeta>    deja todos los CSV en esa carpeta

Contrato: prompts/06_Exportacion_CSV.md (formato pedido por la tutora, 15 oct 2026).
Este programa es de la etapa de PRESENTACIÓN: no calcula, no normaliza, no
redondea por su cuenta y no inventa nada. Toma cada celda tal como el Excel la
muestra (mismos decimales que el formato de la celda) y la escribe en texto.

Reglas del formato CSV (prompt maestro de la tutora, adaptado a estos Excel;
el número es el de la regla original):
  1  No inventa datos: solo copia celdas; si una celda está vacía, el campo va vacío.
  2  No cambia nombres: títulos, encabezados y categorías salen con el texto del Excel
     (solo se quitan saltos de línea y espacios sobrantes dentro del texto).
  3-6 No agrega notas, fuentes, observaciones ni metadatos: las filas "Nota: ..." y
     los pies de bloque de las hojas, la hoja Fuente y la hoja Validacion no se
     exportan; lo que se omite queda registrado en origen_csv.txt y en consola.
  7  Sin símbolo %: los valores van como número; si una celda de texto trae "41.8 %"
     se escribe 41.8. (Los ENCABEZADOS que se llaman "%" se conservan tal cual por
     la regla 2; está anotado como pendiente en el prompt 06.)
  8  Punto decimal (es el que escribe Python; no se usa coma decimal ni separador
     de miles).
  9  Mismos decimales que muestra el Excel: se leen del formato de número de la
     celda ("0.0" → un decimal, "#,##0.000" → tres). Si la celda no tiene formato
     de decimales ("General") se escribe el valor sin ceros de más.
 10  Nombres de categorías exactos (regla 2).
 11  Varios bloques en una hoja (un bloque por unidad SCIAN, o bloques A, B, C...)
     van en un mismo CSV, separados por una fila vacía y cada uno con su título y
     sus encabezados repetidos.
 12  La fila "Total" se incluye solo si existe en la hoja (no se suma nada).
 13  El CSV lleva únicamente título, encabezados y datos.

Qué NO se exporta y por qué (todo documentado en el prompt 06):
  - Hojas que no son tablas de resultados: Validacion (MIP; es la memoria de
    cálculo), Fuente (CE; es la ficha de fuente), Rama_y_clases_detectadas (CE 01;
    detección de la base, en valores absolutos, no es un indicador), las hojas de
    cálculo Base*, Calc*, BaseCalc* (conservan fórmulas o la base cruda) y las
    hojas auxiliares ocultas de las gráficas (DatosGorigen, DatosGorigencomp).
    Se exportan las hojas de datos del MIP (InsTot, Origen, Demandas, Clientes,
    VAB, Comparativos) y las hojas finales de los 12 Excel CE que fija el prompt
    05 (TablasCon100, Hoja1, Tabla, Tablas, Final). Una hoja visible que no esté
    en ninguna lista se avisa y no se exporta.
  - Campos que el EQUIPO EXCEL escribe SOLO para que el Word no calcule
    (PLAN_EQUIPO.md 5.4): filas "Mapa: ..." y "Principales proveedores (suma de
    los cuatro primeros)" y columnas "Destacado" y "Comparación con la industria";
    y la columna "Nivel" del indicador 09 de Censos, que marca el agregado para el
    Word y el PNG (tarea E4). No son parte de la tabla publicada. La columna "Total" del bloque D de
    Demandas sí se conserva: es una columna explícita de la tabla (regla 12).
  - Filas de unidad sueltas ("%", "(Porcentaje)") y filas "Nota: ...".

Detección: todo es dinámico (PLAN_EQUIPO.md y CLAUDE.md). Los bloques se
reconocen por filas y columnas vacías; el título es la fila de una sola celda de
texto que precede a los encabezados; los encabezados son la primera fila con dos
o más celdas, todas de texto; un encabezado de dos niveles (hojas 06 y 07 de CE:
"Micros" sobre "Hasta 2, 3 a 5, De 6 a 10") se funde en uno: "Micros (Hasta 2)".
Nunca se usan rangos ni posiciones fijas.

Comprobación: al terminar cada CSV el programa lo vuelve a leer y compara cada
cifra con la celda del Excel de la que salió (misma cifra con los decimales del
Excel). Si alguna no coincide, lo marca como ERROR y lo dice en el resumen.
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

# Mensajes de consola legibles (consola.py, archivo COMPARTIDO en la raíz; no
# necesita instalar nada). Si alguien copió solo este archivo, se le dice qué falta.
try:
    sys.path.insert(0, str(Path(__file__).resolve().parent))
    import consola as con
except ImportError:
    print("ERROR: falta el archivo consola.py junto a exportar_csv.py.")
    print("       Copia la carpeta completa del programa (o vuelve a descargar el ZIP).")
    sys.exit(1)


# ----------------------------------------------------------------------
# Contrato: qué hojas se exportan y qué se omite (prompt 06)
# ----------------------------------------------------------------------
# Hojas de datos del Excel MIP (PLAN_EQUIPO.md 5.1 y 5.2).
HOJAS_MIP = ("InsTot", "Origen", "Demandas", "Clientes", "VAB", "Comparativos")
# Hojas finales de los 12 Excel de Censos (prompt 05, tabla "Ind. | Hoja").
HOJAS_CE = ("TablasCon100", "Hoja1", "Tabla", "Tablas", "Final")
# Hojas que se conocen y NO se exportan, con la razón que se muestra en consola.
HOJAS_OMITIDAS = {
    "Validacion": "memoria de cálculo de la MIP (metadatos, regla 6)",
    "Fuente": "ficha de fuente del indicador (regla 4)",
    "Rama_y_clases_detectadas": "detección de la base en valores absolutos; no es un indicador",
    "DatosGorigen": "hoja auxiliar de la gráfica Gorigen",
    "DatosGorigencomp": "hoja auxiliar de la gráfica Gorigencomp",
}
# Prefijos de hojas de cálculo de Censos (conservan fórmulas o la base cruda).
PREFIJOS_CALCULO = ("Base", "Calc")
# Campos que existen solo para que el Word no calcule (PLAN_EQUIPO.md 5.4).
FILAS_SOLO_WORD = ("Mapa:", "Principales proveedores (suma de los cuatro primeros)")
# "Nivel" (CE 09) marca la fila del agregado para el Word y el PNG (tarea E4,
# bitácora del 2 oct 2026): mismo papel que "Destacado", no es parte de la tabla.
COLUMNAS_SOLO_WORD = ("Destacado", "Comparación con la industria", "Nivel")
# Filas de unidad sueltas que no forman parte de la tabla.
FILAS_UNIDAD = ("%", "(porcentaje)", "porcentaje")
# Filas de nota (regla 3).
PREFIJOS_NOTA = ("nota:", "nota.", "nota ")

ARCHIVO_ORIGEN = "origen_csv.txt"
CARPETA_CSV = "CSV"


# ----------------------------------------------------------------------
# Celdas: texto y números tal como los muestra el Excel
# ----------------------------------------------------------------------
def texto(v):
    """Texto de una celda sin saltos de línea ni espacios repetidos. No cambia
    palabras ni signos (regla 2)."""
    return re.sub(r"\s+", " ", str(v)).strip()


def es_vacio(v):
    return v is None or (isinstance(v, str) and not v.strip())


def es_texto(v):
    return isinstance(v, str) and bool(v.strip())


def decimales_de(formato):
    """Decimales que muestra Excel según el formato de número de la celda:
    '0.0' → 1, '#,##0.000' → 3, '0' → 0, 'General' u otro → None."""
    if not formato or formato == "General":
        return None
    seccion = formato.split(";")[0]          # formato de los positivos
    m = re.search(r"[0#,]*0?\.([0#]+)", seccion)
    if m:
        return len(m.group(1))
    if re.search(r"(^|[^.])[0#](?![.])", seccion) and "." not in seccion:
        return 0
    return None


def numero_a_texto(v, formato):
    """Número con los decimales que muestra el Excel (regla 9) y punto decimal
    (regla 8). Sin separador de miles ni símbolo %."""
    if isinstance(v, bool):
        return "1" if v else "0"
    d = decimales_de(formato)
    if d is None:
        if isinstance(v, int):
            return str(v)
        s = ("%.10f" % v).rstrip("0").rstrip(".")
        return s if s not in ("", "-0") else "0"
    s = "%.*f" % (d, v)
    return s


def celda_a_texto(valor, formato):
    """Campo CSV de una celda: vacío, número con sus decimales o texto limpio.
    Un texto que sea un número con % ('41.8 %') se escribe sin el símbolo (regla 7)."""
    if es_vacio(valor):
        return ""
    if isinstance(valor, (int, float)):
        return numero_a_texto(valor, formato)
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
# Lectura dinámica de una hoja: grupos de columnas, corridas de filas, bloques
# ----------------------------------------------------------------------
def cuadricula(ws):
    """Matriz [fila][columna] de (valor, formato) de toda la hoja."""
    return [[(c.value, c.number_format) for c in fila] for fila in ws.iter_rows()]


def grupos_de_columnas(matriz):
    """Columnas con algún dato, agrupadas en tramos contiguos separados por
    columnas totalmente vacías (hojas 06 y 07 de CE traen los bloques lado a lado)."""
    if not matriz:
        return []
    ncol = max(len(f) for f in matriz)
    con_dato = [any(j < len(f) and not es_vacio(f[j][0]) for f in matriz) for j in range(ncol)]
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
    return [matriz[i][j] if j < len(matriz[i]) else (None, None) for j in cols]


def corridas(matriz, cols):
    """Tramos de filas consecutivas con algún dato dentro de las columnas `cols`."""
    tramos, actual = [], []
    for i in range(len(matriz)):
        if any(not es_vacio(v) for v, _f in celdas(matriz, i, cols)):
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
    llenas = [v for v, _f in fila if not es_vacio(v)]
    return len(llenas) >= 2 and all(isinstance(v, str) for v in llenas)


def _segundo_nivel(fila_enc, fila_sig):
    """¿`fila_sig` es el segundo renglón de un encabezado de dos niveles? Sí
    cuando es solo texto y rellena huecos del primer renglón (06 y 07 de CE)."""
    llenas = [v for v, _f in fila_sig if not es_vacio(v)]
    if not llenas or not all(isinstance(v, str) for v in llenas):
        return False
    return any(es_vacio(a) and not es_vacio(b)
               for (a, _fa), (b, _fb) in zip(fila_enc, fila_sig))


def fundir_encabezados(arriba, abajo):
    """'Micros' sobre 'Hasta 2' → 'Micros (Hasta 2)'. El nivel de arriba se
    extiende a la derecha mientras el de abajo tenga texto (celdas combinadas)."""
    nombres, memoria = [], None
    for (a, _fa), (b, _fb) in zip(arriba, abajo):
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
        llenas = [v for v, _f in fila if not es_vacio(v)]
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
                    r["encabezado"] = [texto(v) if not es_vacio(v) else "" for v, _f in fila]
                    k += 1
                continue
            # datos sin encabezado (no debería pasar): se conservan y se avisa
            r["encabezado"] = []
            continue
        r["datos"].append(fila)
        k += 1
    return r


def limpiar_bloque(encabezado, datos):
    """Quita columnas vacías y campos solo-Word; devuelve (encabezado, filas,
    omitidas) con filas como listas de (valor, formato)."""
    omitidas = {"filas_word": 0, "columnas_word": []}
    ncol = max([len(encabezado)] + [len(f) for f in datos]) if (encabezado or datos) else 0
    enc = list(encabezado) + [""] * (ncol - len(encabezado))
    filas = []
    for f in datos:
        primera = next((texto(v) for v, _f in f if es_texto(v)), "")
        if primera.startswith(FILAS_SOLO_WORD):
            omitidas["filas_word"] += 1
            continue
        filas.append(list(f) + [(None, None)] * (ncol - len(f)))
    conservar = []
    for j in range(ncol):
        if enc[j] in COLUMNAS_SOLO_WORD:
            omitidas["columnas_word"].append(enc[j])
            continue
        if not enc[j] and all(es_vacio(f[j][0]) for f in filas):
            continue                              # columna sin encabezado ni datos
        conservar.append(j)
    return ([enc[j] for j in conservar],
            [[f[j] for j in conservar] for f in filas], omitidas)


def bloques_de_hoja(ws, titulo_respaldo=None):
    """Bloques exportables de una hoja: lista de dict(titulo, encabezado, filas)
    y un registro de lo omitido. `titulo_respaldo` (CE: la línea "Indicador:"
    de la hoja Fuente) se usa solo cuando la hoja no trae título general."""
    matriz = cuadricula(ws)
    bloques, registro = [], {"notas": [], "unidades": [], "pies": [], "filas_word": 0,
                             "columnas_word": set(), "sin_encabezado": 0}
    general = None
    for g, cols in enumerate(grupos_de_columnas(matriz)):
        for t, filas in enumerate(corridas(matriz, cols)):
            r = analizar_corrida(matriz, filas, cols)
            registro["notas"] += r["notas"]
            registro["unidades"] += r["unidades"]
            if r["encabezado"] is None:
                # corrida solo de texto: título general de la hoja si es la
                # primera; si no, pie de bloque (notas) que no se exporta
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
                            "encabezado": enc, "filas": filas_b})
    return bloques, registro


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
                w.writerow([celda_a_texto(v, fmt) for v, fmt in fila])


def comprobar_csv(ruta, bloques):
    """Vuelve a leer el CSV y compara cada cifra con la celda del Excel de la
    que salió. Devuelve (cifras comprobadas, lista de discrepancias)."""
    with open(ruta, encoding="utf-8-sig", newline="") as f:
        lineas = list(csv.reader(f))
    esperadas = []
    for n, b in enumerate(bloques):
        if n:
            esperadas.append([])
        esperadas.append([b["titulo"]])
        esperadas.append(list(b["encabezado"]))
        for fila in b["filas"]:
            esperadas.append(fila)
    problemas, cifras = [], 0
    if len(lineas) != len(esperadas):
        return 0, [f"el CSV tiene {len(lineas)} líneas y debía tener {len(esperadas)}"]
    for i, (leida, esp) in enumerate(zip(lineas, esperadas), 1):
        if esp and isinstance(esp[0], tuple):          # fila de datos
            for j, ((v, fmt), campo) in enumerate(zip(esp, leida), 1):
                if isinstance(v, (int, float)) and not isinstance(v, bool):
                    d = decimales_de(fmt)
                    try:
                        ok = abs(float(campo) - (round(v, d) if d is not None else v)) < 1e-9
                    except ValueError:
                        ok = False
                    if not ok:
                        problemas.append(f"línea {i}, campo {j}: CSV '{campo}' ≠ Excel {v!r}")
                    cifras += 1
                elif celda_a_texto(v, fmt) != campo:
                    problemas.append(f"línea {i}, campo {j}: CSV '{campo}' ≠ Excel {v!r}")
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
    """(hojas que se exportan, avisos) según el tipo de Excel ('mip' o 'ce')."""
    permitidas = HOJAS_MIP if tipo == "mip" else HOJAS_CE
    elegidas, avisos = [], []
    for ws in wb.worksheets:
        if ws.sheet_state != "visible":
            continue
        if ws.title in permitidas:
            elegidas.append(ws)
        elif ws.title in HOJAS_OMITIDAS or ws.title.startswith(PREFIJOS_CALCULO):
            continue
        else:
            avisos.append(f"hoja '{ws.title}' no está en la lista de hojas de tabla del "
                          "prompt 06; no se exporta (si debe salir, hay que agregarla).")
    return elegidas, avisos


def nombre_csv(xls, hoja, tipo, industria, varias):
    """MIP: <Hoja>_<Industria>.csv (patrón de los CSV de referencia: ClientesCerv.csv).
    CE: el nombre del Excel (ya trae número de indicador e industria)."""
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
# Exportar una industria
# ----------------------------------------------------------------------
def exportar_excel(xls, destino, industria, origen, raiz):
    """CSV de cada hoja de tabla de UN Excel. Devuelve (n_csv, n_cifras, avisos, errores)."""
    tipo = "mip" if es_mip(xls) else "ce"
    wb = load_workbook(xls, data_only=True)
    hojas, avisos = hojas_exportables(wb, tipo)
    errores, n_csv, n_cifras = [], 0, 0
    respaldo = titulo_fuente(wb) if tipo == "ce" else None
    if not hojas:
        avisos.append(f"{xls.name}: ninguna hoja de tabla reconocida; no se exportó nada.")
    for ws in hojas:
        bloques, reg = bloques_de_hoja(ws, respaldo)
        if not bloques:
            avisos.append(f"{xls.name}, hoja {ws.title}: sin bloques con datos; no se exportó.")
            continue
        ruta = destino / nombre_csv(xls, ws.title, tipo, industria, len(hojas) > 1)
        escribir_csv(ruta, bloques)
        cifras, problemas = comprobar_csv(ruta, bloques)
        n_csv += 1
        n_cifras += cifras
        rel = relativa(xls, raiz)
        detalle = (f"{ruta.name}  <-  {rel}, hoja {ws.title}: {len(bloques)} bloque(s), "
                   f"{sum(len(b['filas']) for b in bloques)} filas de datos, {cifras} cifras comprobadas")
        omit = []
        if reg["filas_word"]:
            omit.append(f"{reg['filas_word']} fila(s) solo para el Word (5.4: Mapa/Principales proveedores)")
        if reg["columnas_word"]:
            omit.append("columna(s) solo para el Word: " + ", ".join(sorted(reg["columnas_word"])))
        if reg["notas"]:
            omit.append(f"{len(reg['notas'])} nota(s)")
        if reg["pies"]:
            omit.append(f"{len(reg['pies'])} línea(s) de pie de bloque")
        if reg["unidades"]:
            omit.append(f"{len(reg['unidades'])} fila(s) de unidad ('%' / '(Porcentaje)')")
        if omit:
            detalle += "; omitido: " + "; ".join(omit)
        if reg["sin_encabezado"]:
            avisos.append(f"{ruta.name}: {reg['sin_encabezado']} bloque(s) sin fila de encabezados; "
                          "se exportaron solo con título y datos.")
        origen.append(detalle)
        if problemas:
            errores.append(f"{ruta.name}: {len(problemas)} cifra(s) no coinciden con el Excel; "
                           "primera: " + problemas[0])
            con.error(f"{ruta.name}: {len(problemas)} discrepancia(s) con el Excel: {problemas[0]}")
        else:
            con.ok(f"{ruta.name}  ({len(bloques)} bloque(s), {cifras} cifras comprobadas)")
    return n_csv, n_cifras, avisos, errores


def exportar_carpeta(carpeta, destino, raiz):
    """CSV de todos los Excel de una industria. Devuelve (estado, detalle)."""
    industria = re.sub(r"^\d+[\s._-]*", "", carpeta.name) or carpeta.name
    excels = excels_de_carpeta(carpeta)
    if destino.exists():
        shutil.rmtree(destino)
        con.nota(f"Se reemplaza la carpeta CSV de una corrida anterior: {relativa(destino, raiz)}")
    destino.mkdir(parents=True, exist_ok=True)
    origen = [f"ORIGEN DE CADA CSV — {industria} — generado por exportar_csv.py el "
              f"{datetime.now():%Y-%m-%d %H:%M}",
              "Cada CSV copia celda por celda la hoja indicada del Excel (sin cálculos); "
              "formato: prompts/06_Exportacion_CSV.md. Lo omitido se detalla por archivo.", ""]
    total_csv, total_cifras, avisos, errores = 0, 0, [], []
    for xls in excels:
        con.paso(f"{xls.parent.name}/{xls.name}")
        n, c, av, er = exportar_excel(xls, destino, industria, origen, raiz)
        total_csv += n
        total_cifras += c
        avisos += av
        errores += er
    for a in avisos:
        con.aviso(a)
    if avisos:
        origen += ["", "AVISOS:"] + [f"  - {a}" for a in avisos]
    if errores:
        origen += ["", "ERRORES (el CSV no coincide con el Excel):"] + [f"  - {e}" for e in errores]
    (destino / ARCHIVO_ORIGEN).write_text("\n".join(origen) + "\n", encoding="utf-8")
    detalle = f"{total_csv} CSV, {total_cifras} cifras comprobadas, en {relativa(destino, raiz)}"
    if errores:
        return "error", detalle + f"; {len(errores)} archivo(s) con discrepancias"
    if avisos:
        return "aviso", detalle + f"; {len(avisos)} aviso(s) (ver {ARCHIVO_ORIGEN})"
    return "ok", detalle


def main():
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[1])
    ap.add_argument("rutas", nargs="*",
                    help="carpetas de industria o archivos .xlsx (si se omite, muestra un menú)")
    ap.add_argument("--outdir", default=None,
                    help="carpeta donde dejar todos los CSV (por defecto, <industria>/CSV/)")
    args = ap.parse_args()
    if args.outdir:
        args.outdir = str(Path(args.outdir).resolve())
    raiz = Path(__file__).resolve().parent

    con.portada("CSV DE RESULTADOS POR INDUSTRIA — tablas del MIP y de Censos listas para exportar",
                subtitulo="python3 exportar_csv.py (después de python3 ejecutar.py)")

    # qué se exporta: carpetas de industria (menú o argumentos) o Excel sueltos
    trabajos = []                                   # (nombre, carpeta_o_None, excels, destino)
    if args.rutas:
        sueltos = []
        for r in args.rutas:
            p = Path(r).resolve()
            if p.is_dir():
                if not excels_de_carpeta(p):
                    con.error(f"En {p} no hay Excel de resultados (MIP/ o Indicadores_CE/).")
                    sys.exit(1)
                trabajos.append((p.name, p, Path(args.outdir) if args.outdir else p / CARPETA_CSV))
            elif p.is_file() and p.suffix.lower() == ".xlsx":
                sueltos.append(p.resolve())
            else:
                con.error(f"No existe o no es carpeta ni .xlsx: {p}")
                sys.exit(1)
        for x in sueltos:
            # un Excel suelto: la industria es la carpeta de su resultado y los
            # CSV van a CSV/ junto a él, salvo --outdir
            ind = x.parent.parent if x.parent.name in ("MIP", "Indicadores_CE") else x.parent
            trabajos.append((ind.name, None, [x], Path(args.outdir) if args.outdir else x.parent / CARPETA_CSV))
    else:
        for c in elegir_carpetas(raiz):
            trabajos.append((c.name, c, Path(args.outdir) if args.outdir else c / CARPETA_CSV))
        print()
        con.nota("Los CSV se guardan en resultados/<Industria>/CSV/ "
                 "(se reemplazan en cada corrida).", sangria=3)

    marcador = []
    for i, trabajo in enumerate(trabajos, 1):
        nombre = trabajo[0]
        t0 = con.nivel(i, len(trabajos), nombre)
        if trabajo[1] is not None:
            estado, detalle = exportar_carpeta(trabajo[1], trabajo[2], raiz)
        else:
            excels, destino = trabajo[2], trabajo[3]
            destino.mkdir(parents=True, exist_ok=True)
            origen, avisos, errores = [], [], []
            for x in excels:
                con.paso(x.name)
                _c, _k, av, er = exportar_excel(x, destino, re.sub(r"^\d+[\s._-]*", "", nombre), origen, raiz)
                avisos += av
                errores += er
            for a in avisos:
                con.aviso(a)
            (destino / ARCHIVO_ORIGEN).write_text("\n".join(origen) + "\n", encoding="utf-8")
            estado = "error" if errores else ("aviso" if avisos else "ok")
            detalle = f"{len(origen)} CSV en {destino}"
        marcador.append((nombre, estado, detalle))
        con.fin_nivel(t0)
    con.completo(len(trabajos), f"{len(trabajos)} industria(s) exportada(s)")
    con.resumen(marcador, "RESUMEN DE LOS CSV")
    return 1 if any(m[1] == "error" for m in marcador) else 0


if __name__ == "__main__":
    sys.exit(main())
