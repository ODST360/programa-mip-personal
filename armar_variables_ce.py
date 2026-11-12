#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
armar_variables_ce.py — Arma la base de "variables requeridas" de UNA industria nueva
====================================================================================
(EQUIPO WORD, 10 nov 2026; PLAN_EQUIPO.md sección 6.4 y pendiente 9.52.)

PARA QUÉ. `ejecutar.py` calcula los 12 indicadores de Censos Económicos a partir de las bases
`datos/VariablesCE*.xlsx`: una hoja por industria, con un renglón "Total de la actividad" y los
seis estratos de personal ocupado por cada unidad SCIAN, y las variables en columnas fijas (D a
AY). Una industria que no viene en esas bases (la tutora pidió la gráfica, rama 3231, el 5 nov
2026) no se puede calcular. Este programa toma el libro que el EQUIPO EXCEL arma con los
tabulados públicos de los Censos Económicos 2024 y lo acomoda en ese formato, sin calcular nada.

INSUMO. Un libro de Excel del EQUIPO EXCEL con UNA de estas dos hojas (se reconoce sola):
  a) Hoja con formato de plantilla (por omisión "Plantilla_3231", 12 nov 2026): el mismo acomodo
     que la hoja de Calzado de la base (fila de encabezados con "Denominación" y "Estrato",
     secciones combinadas arriba). Cada columna se reconoce por su encabezado y su sección, igual
     que en la base, no por su letra. Los textos "Solo en 0 a 10", "Solo a nivel rama" y "No
     disponible" son datos que no existen o no se publican, no ceros. Los renglones que no son
     uno de los estratos del motor (el renglón extra "0 a 10 (Hasta 2 + 3 a 5 + 6 a 10)") y las
     columnas de control ("Fila en…", "Comprobación…") no se copian y se anotan.
  b) Hoja de valores (formato del 9 nov 2026, "Valores_Absolutos"):
         Código | Estrato | <una columna por variable> …
     `Código` es la unidad ("Rama 3231"); `Estrato`, "Total de la actividad" o uno de los seis.
En los dos casos cada cifra es una fórmula a la vista sobre los renglones del tabulado del INEGI
copiados en otra hoja del mismo libro: la agregación de los estratos del INEGI en los de la base
la hace y la documenta el EQUIPO EXCEL en su libro.

QUÉ HACE (solo acomoda; no suma, no reparte, no estima, no redondea):
    1. Copia los encabezados (filas 1 a 3) de una base vigente de datos/ (solo lectura): así el
       texto de cada columna es exactamente el que valida el motor.
    2. Reconoce cada columna del insumo por su ENCABEZADO (nunca por su posición) y la lleva a
       la columna de la base que le corresponde. Un encabezado que no reconoce no se usa y se
       avisa: no se adivina a qué variable corresponde.
    3. Escribe un bloque por unidad, en el orden del insumo, con el valor tal cual.
    4. DATO FALTANTE. Una celda que no es un número (por ejemplo "No disponible": el INEGI
       agrupó esos estratos por confidencialidad) NO es un cero. Si a un estrato de una unidad
       no le queda NINGUNA cifra, su renglón no se escribe: el motor ya sabe tratar un estrato
       que la base no trae (deja vacías sus celdas en las tablas y lo avisa), mientras que una
       celda vacía la lee como 0 y publicaría un 0.0 % falso (probado el 10 nov 2026 con la
       clase 323120). Si al renglón le quedan otras cifras, la celda sin dato se deja vacía y
       se avisa. Todo queda anotado, con su motivo, en el libro de origen.
    5. Comprueba la hoja con `validar_estructura` del motor y relee cada cifra escrita contra
       la celda del insumo.

SALIDA, en resultados/Variables_CE_armadas/ (nunca escribe en datos/):
    VariablesCE_<Hoja>_<AAAA-MM-DD>.xlsx          la base, una sola hoja (la industria)
    VariablesCE_<Hoja>_<AAAA-MM-DD>_origen.xlsx   de dónde salió cada celda: archivo, hoja y celda
                                                  del insumo, su fórmula, y lo que quedó vacío
Para calcular la industria, UNA PERSONA copia la base a datos/ y corre `python3 ejecutar.py`.
El libro de origen no se copia: una hoja sin encabezados en una base hace avisar al paso 1.

USO, desde la raíz del proyecto (en Windows se escribe python):
    python3 armar_variables_ce.py <insumo.xlsx> --industria "Industria gráfica" --hoja Grafica
    python3 armar_variables_ce.py <insumo.xlsx> --industria "…" --hoja … --hoja-insumo Valores_Absolutos
Sin `--hoja-insumo` busca "Plantilla_3231" y, si no está, "Valores_Absolutos".
`--industria` es el título de la hoja (celda B1, como "Industria del calzado") y `--hoja` el
nombre de la pestaña, que el paso 1 usa como nombre de la industria: debe ser la clave con que
el EQUIPO EXCEL la dé de alta en el catálogo (motores/catalogo_industrias.py).
"""
import argparse
import math
import re
import sys
import unicodedata
from copy import copy
from datetime import datetime
from pathlib import Path

if sys.version_info < (3, 8):
    print("ERROR: este programa necesita Python 3.8 o superior "
          f"(el que estás usando es {sys.version.split()[0]}).")
    sys.exit(1)

AQUI = Path(__file__).resolve().parent
sys.path.insert(0, str(AQUI / "motores"))
import consola as con  # noqa: E402  (compartido: solo presenta mensajes)

try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.utils import get_column_letter
except ImportError:
    con.error("Falta la librería openpyxl. Instálala con:  "
              f"{sys.executable} -m pip install -r requirements.txt")
    sys.exit(1)

# Del motor de Censos (EQUIPO EXCEL) solo se LEEN el mapa de columnas, los nombres de los
# estratos y la validación de encabezados: este programa no tiene una segunda copia de ese
# contrato, así que si el motor cambia una columna, la base armada cambia con él.
import generar_indicadores_SELECTOR as ce  # noqa: E402

DATOS = AQUI / "datos"
SALIDA = AQUI / "resultados" / "Variables_CE_armadas"
# Hojas que se buscan, en este orden, si no se indica otra con --hoja-insumo.
HOJAS_INSUMO = ("Plantilla_3231", "Valores_Absolutos")
TOTAL = "Total de la actividad"

# ENCABEZADOS DEL INSUMO QUE SE ACEPTAN, además del texto exacto de la base. Llave: el
# encabezado del insumo normalizado (sin acentos, minúsculas). Valor: el encabezado de la base
# (fila 3) al que corresponde, también normalizado. Es una equivalencia DECLARADA, no una
# búsqueda aproximada: un encabezado que no esté aquí ni sea idéntico al de la base no se usa.
# "(mdp)" = millones de pesos, la misma unidad que piden las columnas F y G de la base.
EQUIVALENCIAS = {
    "unidades economicas": "total de unidades economicas",
    "personal ocupado": "personal ocupado total",
    "produccion bruta total (mdp)": "produccion bruta millones de pesos",
    "remuneraciones (mdp)": "total de remuneraciones (millones de pesos)",
}
# Columnas del insumo que son anotaciones del EQUIPO EXCEL sobre el renglón (de qué estratos
# del INEGI sale y si está disponible), no variables: se leen para el libro de origen.
ANOTACIONES = ("desde", "hasta", "disponible")
# En la hoja con formato de plantilla, columnas de control del EQUIPO EXCEL (fila de origen de
# cada renglón y comprobaciones): empiezan con estos textos y no son variables.
PREFIJOS_CONTROL = ("fila en", "comprobacion")


def sin_acentos(texto):
    """Texto en minúsculas, sin acentos y con un solo espacio entre palabras."""
    t = "".join(ch for ch in unicodedata.normalize("NFD", str(texto or ""))
                if not unicodedata.combining(ch))
    return re.sub(r"\s+", " ", t).strip().lower()


def es_numero(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


# ------------------------------------------------------------------ plantilla (base vigente)
def plantilla():
    """(archivo, hoja, fila de encabezados) de la primera base vigente de datos/ con la
    estructura que espera el motor. De ahí se copian los encabezados; no se le escribe nada."""
    for f in sorted(DATOS.glob("VariablesCE*.xlsx")):
        if f.name.startswith("~$"):
            continue
        wb = load_workbook(f)
        for ws in wb.worksheets:
            fila = ce.fila_encabezados(ws)
            if fila is not None and not ce.validar_estructura(ws):
                return f, ws, fila
    return None, None, None


def columnas_plantilla(ws, fila):
    """{clave: columna} de la base. La clave es el encabezado normalizado; los encabezados que
    se repiten ("Total", "Sí", "No", "Unidades económicas") se distinguen con su sección (la
    fila de arriba, que viene en celdas combinadas): "<sección> > <encabezado>". Una clave que
    aun así se repita no se ofrece: no hay forma segura de saber cuál es."""
    seccion_de = {}
    for rango in ws.merged_cells.ranges:
        if rango.min_row <= fila - 1 <= rango.max_row:
            texto = ws.cell(rango.min_row, rango.min_col).value
            for c in range(rango.min_col, rango.max_col + 1):
                seccion_de[c] = texto
    simples, calificadas = {}, {}
    for c in range(ce.C["estrato"] + 1, ws.max_column + 1):
        h = sin_acentos(ws.cell(fila, c).value)
        if not h:
            continue
        simples.setdefault(h, []).append(c)
        sec = sin_acentos(seccion_de.get(c) or ws.cell(fila - 1, c).value)
        if sec:
            calificadas.setdefault(f"{sec} > {h}", []).append(c)
    claves = {k: v[0] for k, v in simples.items() if len(v) == 1}
    claves.update({k: v[0] for k, v in calificadas.items() if len(v) == 1})
    return claves


def clave_por_columna(claves):
    """{columna: clave} con UNA clave por columna: la que lleva sección si existe (es la que
    distingue "Obtuvieron financiamiento > Sí" de "Tecnología > Sí"), si no la sencilla."""
    por_col = {}
    for k, c in claves.items():
        if c not in por_col or (" > " in k and " > " not in por_col[c]):
            por_col[c] = k
    return por_col


# ------------------------------------------------------------------ insumo
def hoja_por_nombre(wb, nombre):
    """La hoja cuyo nombre coincide sin importar acentos, mayúsculas ni guiones bajos."""
    quiero = sin_acentos(nombre).replace("_", " ")
    for ws in wb.worksheets:
        if sin_acentos(ws.title).replace("_", " ") == quiero:
            return ws
    return None


def encabezados_insumo(ws):
    """(fila, {encabezado normalizado: columna}, columna de Código, columna de Estrato) de la
    hoja de valores: la fila, entre las 10 primeras, que tiene "Código" y "Estrato"."""
    for r in range(1, 11):
        fila = {sin_acentos(ws.cell(r, c).value): c for c in range(1, ws.max_column + 1)
                if ws.cell(r, c).value is not None}
        if "codigo" in fila and "estrato" in fila:
            return r, fila, fila["codigo"], fila["estrato"]
    return None, {}, None, None


def denominaciones(wb, hoja_valores, codigos):
    """{código: denominación completa} ("Rama 3231" → "Rama 3231 Impresión e industrias
    conexas"), tomada de las hojas del insumo que copian el tabulado del INEGI (las que tienen
    una columna "Denominación"). Si no aparece, la unidad se queda con su código y se avisa."""
    halladas = {}
    for ws in wb.worksheets:
        if ws.title == hoja_valores.title:
            continue
        col = None
        for r in range(1, 11):
            for c in range(1, ws.max_column + 1):
                if sin_acentos(ws.cell(r, c).value) == "denominacion":
                    col = c
                    break
            if col:
                break
        if not col:
            continue
        for r in range(1, ws.max_row + 1):
            texto = ce.norm(ws.cell(r, col).value)
            for cod in codigos:
                if cod not in halladas and texto.lower().startswith(cod.lower() + " "):
                    halladas[cod] = texto
    return halladas


def leer_insumo(ruta, nombre_hoja):
    """Lee la hoja del insumo (formato de plantilla o de valores; ver el encabezado del
    programa). Devuelve un diccionario con las unidades en orden, sus renglones y, por celda,
    el valor (ya calculado) y la fórmula tal como está escrita en el libro."""
    wb_v = load_workbook(ruta, data_only=True)      # valores que Excel dejó calculados
    wb_f = load_workbook(ruta, data_only=False)     # fórmulas, para el libro de origen
    nombres = (nombre_hoja,) if nombre_hoja else HOJAS_INSUMO
    ws_v = next((hoja_por_nombre(wb_v, n) for n in nombres if hoja_por_nombre(wb_v, n)), None)
    if ws_v is None:
        return None, (f"el insumo no tiene la hoja «{'» ni «'.join(nombres)}». Hojas que trae: "
                      + ", ".join(wb_v.sheetnames))
    ws_f = wb_f[ws_v.title]
    estratos_validos = {sin_acentos(e): e for e in [TOTAL] + ce.STRATA}
    anot, control = {}, []
    fila_p = ce.fila_encabezados(ws_v)
    if fila_p is not None:
        # a) Formato de plantilla: la unidad es la Denominación del renglón "Total de la
        # actividad" ("Rama 3231 Impresión…" → código "Rama 3231"); los estratos cuelgan de ella.
        formato, fila_h = "plantilla", fila_p
        c_den, c_est = ce.C["denom"], ce.C["estrato"]
        variables = {}
        for c, k in clave_por_columna(columnas_plantilla(ws_v, fila_p)).items():
            if k.split(" > ")[-1].startswith(PREFIJOS_CONTROL):
                control.append(ce.norm(ws_v.cell(fila_p, c).value))
            else:
                variables[k] = c
    else:
        fila_h, cols, c_cod, c_est = encabezados_insumo(ws_v)
        if fila_h is None:
            return None, (f"la hoja «{ws_v.title}» no tiene encabezados de plantilla («Denominación» "
                          "y «Estrato») ni de valores («Código» y «Estrato») entre las 10 primeras filas")
        formato = "valores"
        variables = {h: c for h, c in cols.items() if c not in (c_cod, c_est) and h not in ANOTACIONES}
        anot = {h: c for h, c in cols.items() if h in ANOTACIONES}
    unidades, renglones, ignorados, sin_calcular, denoms = [], {}, [], [], {}
    cod = None
    for r in range(fila_h + 1, ws_v.max_row + 1):
        est_txt = ce.norm(ws_v.cell(r, c_est).value)
        est = estratos_validos.get(sin_acentos(est_txt))
        if formato == "plantilla":
            den = ce.norm(ws_v.cell(r, c_den).value)
            if den and est == TOTAL:
                cod = " ".join(den.split()[:2])       # "Rama 3231", "Clase 323111"
                denoms[cod] = den
        else:
            cod = ce.norm(ws_v.cell(r, c_cod).value)
        if not cod or est is None:
            if est_txt:    # renglones de comprobación o el extra "0 a 10": no son estratos del motor
                ignorados.append((r, cod, est_txt))
            continue
        if cod not in renglones:
            unidades.append(cod)
            renglones[cod] = {}
        celdas = {}
        for h, c in variables.items():
            v, f = ws_v.cell(r, c).value, ws_f.cell(r, c).value
            if v is None and isinstance(f, str) and f.startswith("="):
                sin_calcular.append(f"{get_column_letter(c)}{r}")
            celdas[h] = {"valor": v, "formula": f if isinstance(f, str) and f.startswith("=") else None,
                         "celda": f"{get_column_letter(c)}{r}"}
        renglones[cod][est] = {"fila": r, "celdas": celdas,
                               "anot": {h: ws_v.cell(r, c).value for h, c in anot.items()}}
    if sin_calcular:
        return None, ("el insumo tiene fórmulas sin su resultado guardado (por ejemplo "
                      f"{', '.join(sin_calcular[:4])}). Ábrelo en Excel, guárdalo y vuelve a correr")
    if not unidades:
        return None, f"la hoja «{ws_v.title}» no tiene ningún renglón de «{TOTAL}» ni de estrato"
    if formato == "valores":
        denoms = denominaciones(wb_v, ws_v, unidades)
    return {"hoja": ws_v.title, "formato": formato, "unidades": unidades, "renglones": renglones,
            "variables": variables, "ignorados": ignorados, "control": control,
            "denominaciones": denoms}, None


# ------------------------------------------------------------------ armado
def copiar_encabezados(ws_p, fila_p, ws, titulo):
    """Filas 1 a la de encabezados de la base vigente, con su formato y sus celdas
    combinadas; la celda del título de la industria (B1) lleva el de la industria nueva."""
    for r in range(1, fila_p + 1):
        for c in range(1, ws_p.max_column + 1):
            origen, destino = ws_p.cell(r, c), ws.cell(r, c)
            destino.value = origen.value
            if origen.has_style:
                destino.font, destino.fill = copy(origen.font), copy(origen.fill)
                destino.border, destino.alignment = copy(origen.border), copy(origen.alignment)
                destino.number_format = origen.number_format
        ws.row_dimensions[r].height = ws_p.row_dimensions[r].height
    for rango in ws_p.merged_cells.ranges:
        if rango.max_row <= fila_p:
            ws.merge_cells(str(rango))
    for c in range(1, ws_p.max_column + 1):
        letra = get_column_letter(c)
        ws.column_dimensions[letra].width = ws_p.column_dimensions[letra].width
    ws.cell(1, ce.C["denom"]).value = titulo


def armar(insumo, ruta_insumo, ws_p, fila_p, titulo, nombre_hoja):
    """Arma la hoja de la industria y la lista de origen. Devuelve (libro, origen, resumen)."""
    claves = columnas_plantilla(ws_p, fila_p)
    destino_de, no_reconocidos = {}, []
    for h in insumo["variables"]:
        clave = h if insumo["formato"] == "plantilla" else EQUIVALENCIAS.get(h, h)
        if clave in claves:
            destino_de[h] = claves[clave]
        else:
            no_reconocidos.append(h)
    # Dos encabezados del insumo no pueden caer en la misma columna de la base.
    usados = {}
    for h, c in destino_de.items():
        usados.setdefault(c, []).append(h)
    repetidos = {c: hs for c, hs in usados.items() if len(hs) > 1}
    if repetidos:
        detalle = "; ".join(f"columna {get_column_letter(c)}: {', '.join(hs)}" for c, hs in repetidos.items())
        raise ValueError(f"dos encabezados del insumo corresponden a la misma columna de la base ({detalle})")

    wb = Workbook()
    ws = wb.active
    ws.title = nombre_hoja
    copiar_encabezados(ws_p, fila_p, ws, titulo)

    encabezado_base = {c: ce.norm(ws_p.cell(fila_p, c).value) for c in range(1, ws_p.max_column + 1)}
    # Columnas de la base que el motor lee (COLUMNAS_LEIDAS) y el insumo no trae.
    leidas = {col: nombre for nombre, col in ce.COLUMNAS_LEIDAS}
    sin_variable = sorted(c for c in leidas if c not in destino_de.values())

    origen, escritas, faltantes, sin_denominacion, sin_estrato, sin_renglon = [], 0, [], [], [], []
    r = fila_p + 1
    for cod in insumo["unidades"]:
        denom = insumo["denominaciones"].get(cod)
        if denom is None:
            sin_denominacion.append(cod)
            denom = cod
        for est in [TOTAL] + ce.STRATA:
            reng = insumo["renglones"][cod].get(est)
            if reng is None:
                # El insumo no trae el renglón: no se escribe (el motor deja vacía la celda
                # de un estrato que no está, sin recorrer los demás) y se avisa.
                sin_estrato.append((cod, est))
                continue
            if est != TOTAL and not any(es_numero(reng["celdas"][h]["valor"]) for h in destino_de):
                # Estrato sin ninguna cifra (p. ej. agrupado por confidencialidad): el renglón
                # no se escribe, para que el motor lo trate como estrato que la base no trae y
                # no como ceros. Queda anotado, celda por celda del insumo, en el origen.
                motivos = sorted({ce.norm(reng["celdas"][h]["valor"]) or "celda vacía en el insumo"
                                  for h in destino_de})
                sin_renglon.append((cod, est, "; ".join(motivos)))
                for h, c in sorted(destino_de.items(), key=lambda par: par[1]):
                    celda = reng["celdas"][h]
                    origen.append({"celda_base": None, "unidad": cod, "estrato": est,
                                   "variable": encabezado_base[c], "hoja_insumo": insumo["hoja"],
                                   "celda_insumo": celda["celda"], "formula": celda["formula"],
                                   "valor": None,
                                   "estado": "RENGLÓN NO ESCRITO en la base (estrato sin ninguna "
                                             f"cifra): {ce.norm(celda['valor']) or 'celda vacía en el insumo'}"})
                continue
            if est == TOTAL:
                ws.cell(r, ce.C["denom"]).value = denom
            ws.cell(r, ce.C["estrato"]).value = est
            for h, c in sorted(destino_de.items(), key=lambda par: par[1]):
                celda = reng["celdas"][h]
                v = celda["valor"]
                base = {"celda_base": f"{get_column_letter(c)}{r}", "unidad": cod, "estrato": est,
                        "variable": encabezado_base[c], "hoja_insumo": insumo["hoja"],
                        "celda_insumo": celda["celda"], "formula": celda["formula"]}
                if es_numero(v):
                    ws.cell(r, c).value = v
                    escritas += 1
                    origen.append(dict(base, valor=v, estado="copiada"))
                else:
                    motivo = ce.norm(v) or "celda vacía en el insumo"
                    faltantes.append((cod, est, encabezado_base[c], motivo))
                    origen.append(dict(base, valor=None, estado=f"VACÍA en la base: {motivo}"))
            r += 1
    resumen = {"escritas": escritas, "faltantes": faltantes, "no_reconocidos": no_reconocidos,
               "sin_variable": [(get_column_letter(c), encabezado_base[c] or leidas[c]) for c in sin_variable],
               "sin_denominacion": sin_denominacion, "sin_estrato": sin_estrato,
               "sin_renglon": sin_renglon,
               "columnas": {h: get_column_letter(c) for h, c in destino_de.items()},
               "ignorados": insumo["ignorados"], "insumo": ruta_insumo.name,
               "hoja": insumo["hoja"], "formato": insumo["formato"], "control": insumo["control"]}
    return wb, origen, resumen


def libro_origen(origen, resumen, ruta_base, ruta_insumo, plantilla_txt):
    """Libro aparte con el origen de cada celda de la base y lo que quedó vacío."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Origen"
    ws.append(["Celda de la base", "Unidad", "Estrato", "Variable de la base", "Valor escrito",
               "Estado", "Archivo insumo", "Hoja del insumo", "Celda del insumo",
               "Fórmula de la celda del insumo (texto)"])
    for o in origen:
        # La fórmula va con un apóstrofo delante para que Excel la muestre como texto.
        ws.append([o["celda_base"] or "(sin renglón)", o["unidad"], o["estrato"], o["variable"], o["valor"], o["estado"],
                   ruta_insumo.name, o["hoja_insumo"], o["celda_insumo"],
                   ("'" + o["formula"]) if o["formula"] else "valor escrito, sin fórmula"])
    for letra, ancho in zip("ABCDEFGHIJ", (16, 16, 22, 44, 16, 44, 40, 20, 16, 70)):
        ws.column_dimensions[letra].width = ancho

    wn = wb.create_sheet("Notas")
    notas = [
        f"Base armada: {ruta_base.name} ({datetime.now():%Y-%m-%d %H:%M}), por armar_variables_ce.py.",
        f"Insumo: {ruta_insumo.name}. Encabezados copiados de: {plantilla_txt}.",
        "El programa solo acomoda: cada valor es el de la celda del insumo, sin sumar, repartir, "
        "estimar ni redondear. La agregación de los 12 estratos del INEGI en los 6 de la base es "
        "del insumo (EQUIPO EXCEL) y está en la fórmula de cada celda (columna J de «Origen»).",
        f"Celdas copiadas: {resumen['escritas']}. Celdas que quedaron VACÍAS porque el insumo no "
        f"trae un número: {len(resumen['faltantes'])} (hoja «Origen», columna Estado). Una celda "
        "vacía NO es un cero: es un dato que no se tiene.",
        "Columnas de la base con dato: " + ", ".join(f"{letra} ← «{h}»" for h, letra in
                                                      sorted(resumen["columnas"].items(), key=lambda p: p[1])),
        "Columnas que el motor lee y el insumo NO trae (vacías en toda la hoja): "
        + ("; ".join(f"{letra} {nombre}" for letra, nombre in resumen["sin_variable"]) or "ninguna"),
        f"Hoja leída del insumo: «{resumen['hoja']}» (formato de {resumen['formato']}). Columnas de "
        "control del insumo que no se copian: " + (", ".join(f"«{c}»" for c in resumen["control"]) or "ninguna"),
        "Encabezados del insumo que no se reconocieron y no se usaron: "
        + (", ".join(f"«{h}»" for h in resumen["no_reconocidos"]) or "ninguno"),
        "Renglones del insumo que no son datos y no se copiaron: "
        + ("; ".join(f"fila {r} ({cod}): {t[:60]}" for r, cod, t in resumen["ignorados"]) or "ninguno"),
        "Estratos que el insumo no trae para una unidad (sin renglón en la base): "
        + ("; ".join(f"{cod}, {est}" for cod, est in resumen["sin_estrato"]) or "ninguno"),
        "Estratos sin ninguna cifra en el insumo, cuyo renglón NO se escribió en la base (no son "
        "ceros; el motor los trata como estratos que la base no trae): "
        + ("; ".join(f"{cod}, {est} («{m}»)" for cod, est, m in resumen["sin_renglon"]) or "ninguno"),
    ]
    for n in notas:
        wn.append([n])
    wn.column_dimensions["A"].width = 150
    return wb


def verificar(ruta_base, nombre_hoja, origen, ruta_insumo, hoja_insumo):
    """Relee la base ya guardada: estructura que espera el motor y cada cifra contra la celda
    del insumo. Devuelve la lista de problemas (vacía si todo coincide)."""
    ws = load_workbook(ruta_base)[nombre_hoja]
    problemas = list(ce.validar_estructura(ws))
    ws_i = hoja_por_nombre(load_workbook(ruta_insumo, data_only=True), hoja_insumo)
    for o in origen:
        if o["celda_base"] is None:      # renglón no escrito: no hay celda que releer
            continue
        escrito = ws[o["celda_base"]].value
        if o["valor"] is None:
            if escrito is not None:
                problemas.append(f"{o['celda_base']} debía quedar vacía y tiene {escrito!r}")
        elif not math.isclose(escrito, ws_i[o["celda_insumo"]].value, rel_tol=1e-12, abs_tol=0.0):
            # Excel guarda 15 cifras significativas: 38274.626000000004 (resultado de una suma
            # del insumo) se guarda como 38274.626. Es el mismo número; una diferencia mayor
            # que esa (una parte en un billón) sí es un error.
            problemas.append(f"{o['celda_base']} = {escrito!r} y el insumo ({o['celda_insumo']}) "
                             f"dice {ws_i[o['celda_insumo']].value!r}")
    return problemas


# ------------------------------------------------------------------ programa
def main(argv=None):
    ap = argparse.ArgumentParser(description="Arma la base de variables requeridas de una industria nueva.")
    ap.add_argument("insumo", help="Libro de Excel del EQUIPO EXCEL con la hoja de valores absolutos")
    ap.add_argument("--industria", required=True, help='Título de la industria (celda B1), p. ej. "Industria gráfica"')
    ap.add_argument("--hoja", required=True, help="Nombre de la pestaña = nombre de la industria en el paso 1")
    ap.add_argument("--hoja-insumo", default=None,
                    help=f"Hoja del insumo (por omisión, la primera que exista de: {', '.join(HOJAS_INSUMO)})")
    args = ap.parse_args(argv)

    con.portada("ARMAR LA BASE DE VARIABLES REQUERIDAS DE UNA INDUSTRIA")
    ruta_insumo = Path(args.insumo)
    if not ruta_insumo.is_file():
        con.error(f"No existe el archivo de insumo: {ruta_insumo}")
        return 1
    f_p, ws_p, fila_p = plantilla()
    if ws_p is None:
        con.error("No hay en datos/ ninguna base VariablesCE*.xlsx con la estructura que espera el "
                  "motor: de ella se copian los encabezados.")
        return 1
    plantilla_txt = f"{f_p.name}, hoja «{ws_p.title}», filas 1 a {fila_p}"
    con.paso(f"Insumo: {ruta_insumo.name}")
    con.nota(f"Encabezados de la base tomados de {plantilla_txt} (solo lectura).")

    insumo, problema = leer_insumo(ruta_insumo, args.hoja_insumo)
    if problema:
        con.error(f"No se pudo leer el insumo: {problema}.")
        return 1
    con.nota(f"Hoja leída: «{insumo['hoja']}» (formato de {insumo['formato']}).")
    try:
        wb, origen, res = armar(insumo, ruta_insumo, ws_p, fila_p, args.industria, args.hoja)
    except ValueError as e:
        con.error(f"No se armó la base: {e}.")
        return 1
    if not res["escritas"]:
        con.error("Ningún encabezado del insumo se reconoció como variable de la base; no se escribe nada.")
        con.lista([f"«{h}»" for h in res["no_reconocidos"]])
        return 1

    SALIDA.mkdir(parents=True, exist_ok=True)
    sello = datetime.now().strftime("%Y-%m-%d")
    ruta_base = SALIDA / f"VariablesCE_{ce.safe_name(args.hoja)}_{sello}.xlsx"
    ruta_origen = SALIDA / f"VariablesCE_{ce.safe_name(args.hoja)}_{sello}_origen.xlsx"
    wb.save(ruta_base)
    libro_origen(origen, res, ruta_base, ruta_insumo, plantilla_txt).save(ruta_origen)

    problemas = verificar(ruta_base, args.hoja, origen, ruta_insumo, insumo["hoja"])
    if problemas:
        con.error("La base escrita NO pasó la comprobación; no la uses:")
        con.lista(problemas[:12])
        return 1

    con.ok(f"Base armada: {len(insumo['unidades'])} unidades, {res['escritas']} cifras copiadas y "
           "comprobadas una por una contra el insumo; estructura aceptada por el motor.")
    con.lista([insumo["denominaciones"].get(u, u) for u in insumo["unidades"]])
    con.nota("Columnas con dato: " + ", ".join(
        f"{letra} «{h}»" for h, letra in sorted(res["columnas"].items(), key=lambda p: p[1])))
    if res["faltantes"]:
        por_unidad = {}
        for cod, est, _var, motivo in res["faltantes"]:
            por_unidad.setdefault((cod, motivo), set()).add(est)
        con.aviso(f"{len(res['faltantes'])} celdas quedaron VACÍAS porque el insumo no trae un número "
                  "(no son ceros):")
        con.lista([f"{cod}: {', '.join(e for e in [TOTAL] + ce.STRATA if e in ests)} — «{motivo}»"
                   for (cod, motivo), ests in por_unidad.items()])
    if res["sin_renglon"]:
        por_unidad = {}
        for cod, est, motivo in res["sin_renglon"]:
            por_unidad.setdefault((cod, motivo), []).append(est)
        con.aviso("Estratos SIN NINGUNA cifra en el insumo: su renglón no se escribió en la base (no son "
                  "ceros; el paso 1 dejará vacías sus celdas y lo avisará):")
        con.lista([f"{cod}: {', '.join(ests)} — «{motivo}»" for (cod, motivo), ests in por_unidad.items()])
    if res["sin_variable"]:
        con.aviso(f"El insumo todavía no trae {len(res['sin_variable'])} de las columnas que lee el motor "
                  "(quedan vacías en toda la hoja):")
        con.lista([f"{letra}  {nombre}" for letra, nombre in res["sin_variable"]])
    if res["no_reconocidos"]:
        con.aviso("Encabezados del insumo que no se reconocieron y NO se usaron (no se adivina a qué "
                  "variable corresponden):")
        con.lista([f"«{h}»" for h in res["no_reconocidos"]])
    if res["ignorados"]:
        con.nota("Renglones del insumo que no son estratos del motor y no se copian: "
                 + "; ".join(sorted({t for _r, _c, t in res["ignorados"]})))
    if res["sin_denominacion"]:
        con.aviso("Sin denominación completa en el insumo (van solo con su código): "
                  + ", ".join(res["sin_denominacion"]))
    if res["sin_estrato"]:
        con.aviso("Estratos sin renglón en el insumo: " + "; ".join(f"{c}, {e}" for c, e in res["sin_estrato"]))
    con.nota(f"Base:   {ruta_base}", sangria=3)
    con.nota(f"Origen: {ruta_origen}", sangria=3)
    con.nota("Para calcular la industria: copia la BASE a datos/ (el libro de origen no) y corre "
             "python3 ejecutar.py.", sangria=3)
    return 0


if __name__ == "__main__":
    sys.exit(main())
