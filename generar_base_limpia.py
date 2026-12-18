#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
generar_base_limpia.py — base limpia de variables requeridas de Censos (EQUIPO EXCEL)
====================================================================================
Acuerdo Lázaro–Alejandro del 12 nov 2026 (PLAN_EQUIPO.md, sección 6.4, y 9.52 l): quien ARMA
la base y quien la REVISA son programas distintos. Este programa la ARMA a partir del libro
del EQUIPO EXCEL; `revisar_variables_ce.py` (EQUIPO WORD) la revisa. Este programa no lee ni
usa el revisor, y del motor solo usa `validar_estructura` para comprobar que el motor acepta
la base.

QUÉ HACE
    Lee la hoja `Plantilla_<código>` (o `Plantilla_<clave>` en una industria sin rector; ver
    NOMBRE DE LA HOJA) del libro del EQUIPO EXCEL (por ejemplo `Plantilla_3231`
    de IndustriaGrafica_3231_etapa2_final.xlsx), que ya tiene el acomodo de la hoja de Calzado
    de datos/VariablesCE Requeridas_02NOV25.xlsx pero con textos, un renglón extra "0 a 10" y
    columnas de control, y escribe una base que el motor de Censos puede leer:
        resultados/base_limpia/VariablesCE_<Industria>_<AAAA-MM-DD>.xlsx
    Nunca escribe en datos/ ni en el libro: copiar la base a datos/ lo hace una persona,
    después de que el revisor la apruebe.

DE DÓNDE SALE CADA CIFRA (CLAUDE.md, origen de los datos)
    Cada número de la base es el valor que Excel calculó y guardó en la MISMA celda (unidad,
    estrato y columna) de la hoja Plantilla_<código>. Esa celda es una fórmula que apunta a
    las hojas Valores_* del libro, y estas a las copias Fuente_* de los tabulados del INEGI
    (Censos Económicos 2024); la hoja Notas del libro dice qué tabulado y qué filas. Este
    programa no deriva ninguna cifra: no suma, no resta, no reparte ni redondea.
    Renglón "0 a 10" (rasgo «micro solo en 0 a 10», PLAN_EQUIPO 9.52 i; acuerdo del 17 nov
    2026): se copia SOLO con las columnas que el INEGI publica únicamente en "0 a 10" (las de
    la unidad cuyas tres micro dicen "Solo en 0 a 10" en la plantilla), más la columna de
    unidades económicas (D), que el motor usa como denominador de 02, 03 y 04. Las demás
    columnas de ese renglón son sumas de las micro del tabulado 37 y no se copian. La D de "0
    a 10" es la única cifra derivada de la base: en el libro es Hasta 2 + 3 a 5 + De 6 a 10
    del tabulado 37, y coincide con el universo que publican los tabulados 80, 25, 18 y 22
    para "0 a 10" (comprobaciones del libro); el motor y el revisor vuelven a comprobar la
    suma. Si ninguna columna se publica solo en "0 a 10", el renglón no se escribe.
    Unidades de "0 a 10" no disponibles (algún micro del 37 confidencial; decisión del 15 dic
    2026): nunca se despejan por resta, porque revelarían lo confidencial. El denominador de
    cada indicador de "0 a 10" es el total de unidades del tabulado de su tema, y si ese
    tabulado no lo trae, el indicador va «n.d.» y el programa sigue con aviso. Si el renglón
    solo trae informalidad (tabulado 31), se escribe sin D y con aviso: ningún indicador del
    motor la divide entre D. Si trae cifras de un tema, se detiene: la base (acomodo de
    Calzado) no tiene columna para el total de unidades del 80 ni del 18 (sin decidir).

REGLAS DE LA BASE (sección 6.4, incisos a a g)
    a) Una sola hoja, con la clave de la industria como pestaña (--industria). Las filas de
       encabezados (1 a 3) se copian de la hoja de Calzado con sus celdas combinadas; el
       título de la fila 1 se toma de la plantilla, porque ejecutar.py junta las pestañas que
       tienen el mismo título como si fueran una sola industria.
    b) Solo números en las columnas de variables. "Solo en 0 a 10", "Solo a nivel rama" y "No
       disponible" dejan la celda vacía. Cualquier otro texto, un error de Excel o un número
       escrito como texto detienen el programa sin escribir nada: no se adivina.
    c) El renglón "0 a 10 (...)" se escribe como "0 a 10" solo con las columnas descritas
       arriba (desde el 17 nov 2026; antes no se copiaba). No se copian las columnas de
       control (las que no existen en la hoja de Calzado).
    d) El renglón de un estrato sin NINGUNA cifra no se escribe: si quedara vacío, el motor
       lo publicaría como 0.0 %. Un renglón todo en ceros sí se escribe: el 0 es una cifra.
    e) Solo valores: la base no lleva fórmulas.
    f) El cero real se copia como 0 numérico; nunca se confunde con una celda vacía.
    g) Nombre fijo: VariablesCE_<Industria>_<AAAA-MM-DD>.xlsx, con la fecha del día.
    Una celda vacía en la plantilla sin texto que diga por qué falta queda vacía y se avisa
    (revisión humana); no detiene el programa.

NOMBRE DE LA HOJA Y CÓDIGO DE CADA UNIDAD (14 dic 2026; contrato para la parte 1 del #151)
    La hoja se llama de una de dos formas, según un rasgo de la industria en el catálogo:
    - Plantilla_<código del rector>, de 2 a 6 dígitos: Plantilla_3231 (Gráfica), Plantilla_23
      (Construcción), Plantilla_484 (Autotransporte de carga), Plantilla_492 (Mensajería). La
      primera unidad de la hoja es la de ese código.
    - Plantilla_<clave del catálogo> si la industria NO tiene rector, con la clave escrita como
      en motores/catalogo_industrias.py (minúsculas, sin acentos): Plantilla_quimica. Su primer
      bloque es el agregado «Suma de las N clases» y después van las clases (diseño del #141,
      documentos/arquitectura/Diseno_generar_libro_ce_2026-11-30.md). La clave tiene que estar
      en el catálogo y ser la misma industria que --industria; si el catálogo le da rector a
      esa industria, la hoja se llama con el código del rector, no con la clave.
    Cualquier otro nombre (Plantilla_3231_Porcentajes, Plantilla_Quimica, Plantilla_31-33) no
    es la plantilla. Es la misma regla que es_plantilla de revisar_variables_ce.py, salvo que
    aquí la clave se escribe exactamente como en el catálogo, para que haya un solo nombre.
    El código de cada unidad sale del nivel y el número al inicio de la denominación, con la
    forma de _RE_UNIDAD del motor («Rama 3231 …», «Subsector 484 …», «Sector 23 …»), y el
    número de dígitos tiene que ser el de su nivel en el SCIAN (sector 2, subsector 3, rama 4,
    subrama 5, clase 6). Así no se toman como código los números de un estrato («De 11 a 50»),
    de un año ni el de «Suma de las 15 clases», y «Sector 31-33» o «Sector 48-49» (sectores
    con guion, que el motor no lee como unidad) detienen el programa en vez de leerse como 31
    o 48; tampoco vale «Sector 31» (ni 32, 33, 48 o 49) solo. Si la clave ya está en el catálogo, cada código tiene que estar en él (abajo).

COMPROBACIONES
    Las columnas se reconocen por su ENCABEZADO y su sección (fila de arriba, extendida a todo
    su rango combinado), no por su letra; los renglones por su unidad (código en la
    denominación, como se explica arriba) y su estrato. Si la clave de --industria ya está en
    motores/catalogo_industrias.py, sus códigos tienen que coincidir con los de la plantilla.
    Antes de guardar la base con su nombre definitivo se vuelve a abrir y se comprueba: una
    sola hoja, encabezados iguales a la referencia, ninguna fórmula, solo números, ningún
    renglón de estrato vacío, las mismas cifras leídas y `validar_estructura` sin problemas.
    En consola sale el SHA-256 del libro leído, para que el revisor confirme que leyó el mismo.

Uso, desde la raíz del proyecto (en Windows se escribe python):
    python generar_base_limpia.py --industria Grafica
    python generar_base_limpia.py <ruta del libro> --industria Grafica
Sin ruta, busca en documentos/industria_grafica/ el único libro con una hoja Plantilla_<código>
o Plantilla_<clave>.
"""
import argparse
import hashlib
import math
import os
import re
import sys
import unicodedata
from collections import Counter
from copy import copy
from datetime import date
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.formula import ArrayFormula, DataTableFormula

AQUI = Path(__file__).resolve().parent
sys.path.insert(0, str(AQUI))
sys.path.insert(0, str(AQUI / "motores"))
import consola as con  # noqa: E402  (compartido: solo presenta mensajes)
import catalogo_industrias as catalogo  # noqa: E402
from generar_indicadores_SELECTOR import C, validar_estructura  # noqa: E402

# Columna de unidades económicas en el acomodo de la hoja de Calzado (mapa C del motor, "ue").
COL_UE = C["ue"]

DATOS = AQUI / "datos"
# La hoja de Calzado es el formato acordado de "variables requeridas" (regla a): de ahí salen
# los encabezados, las celdas combinadas y la lista de estratos que acepta el motor.
REFERENCIA = DATOS / "VariablesCE Requeridas_02NOV25.xlsx"
HOJA_REFERENCIA = "Calzado"
CARPETA_LIBROS = AQUI / "documentos" / "industria_grafica"
SALIDA = AQUI / "resultados" / "base_limpia"

# Nombre de la hoja (ver NOMBRE DE LA HOJA Y CÓDIGO DE CADA UNIDAD): Plantilla_<código del
# rector, de 2 a 6 dígitos> o Plantilla_<clave del catálogo> si la industria no tiene rector.
PATRON_HOJA_PLANTILLA = re.compile(r"^Plantilla_(\S+)$")
PATRON_CODIGO_HOJA = re.compile(r"^\d{2,6}$")
# Código de una unidad: el nivel y el número al inicio de la denominación, con la misma forma
# que _RE_UNIDAD del motor de Censos ("Rama 3231 Impresión…", "Subsector 484 Autotransporte…",
# "Sector 23 Construcción"). Un número suelto en otra parte del texto no cuenta.
PATRON_UNIDAD = re.compile(r"^(Clase|Rama|Subrama|Subsector|Sector)\s+(\d+)\s+(.+)$")
# En el SCIAN el número de dígitos dice el nivel: sector 2, subsector 3, rama 4, subrama 5 y
# clase 6. Un número con otra longitud (un año, un estrato) no es el código de esa unidad.
DIGITOS_POR_NIVEL = {"Sector": 2, "Subsector": 3, "Rama": 4, "Subrama": 5, "Clase": 6}
# Sectores que el SCIAN publica con guion (31-33 manufacturas, 48-49 transportes): agrupan
# varios sectores y el motor no los lee como unidad; no se confunden con el sector 31 o 48.
PATRON_CODIGO_CON_GUION = re.compile(r"^(Clase|Rama|Subrama|Subsector|Sector)\s+\d+-\d+")
SECTORES_CON_GUION = {"31": "31-33", "32": "31-33", "33": "31-33", "48": "48-49", "49": "48-49"}
# Bloque agregado de una industria sin rector («Suma de las 15 clases», acuerdo del #141):
# no es una unidad SCIAN; solo puede ser el primer bloque de una hoja Plantilla_<clave>.
AGREGADO = "Suma de"
TOTAL = "Total de la actividad"
# Renglón extra del libro con los tres estratos micro juntos, "0 a 10 (Hasta 2 + 3 a 5 + 6 a
# 10)". Es un rasgo de la fuente (temas que el INEGI publica solo en "0 a 10"), no de una
# industria: se reconoce por su etiqueta y se escribe en la base como "0 a 10", solo con las
# columnas que la fuente publica así (ver DE DÓNDE SALE CADA CIFRA).
PATRON_CERO_A_DIEZ = re.compile(r"^0 a 10\b")
ESTRATO_CERO_A_DIEZ = "0 a 10"
# Columnas de informalidad (tabulado 31) del mapa C del motor: ningún indicador del motor las
# divide entre las unidades de "0 a 10" (05 y 12 usan el Total y Hasta 2 + 3 a 5).
COLS_INFORMALIDAD = {C[k] for k in ("inf_ue", "inf_pers", "inf_muj", "inf_hom")}
MICRO = ("hasta 2", "3 a 5", "de 6 a 10")          # normalizados, como los de la referencia
SOLO_EN_CERO_A_DIEZ = "Solo en 0 a 10"

# Textos con los que el libro dice por qué falta un dato. La celda queda vacía en la base.
TEXTOS_SIN_DATO = {
    "solo en 0 a 10": "Solo en 0 a 10",
    "solo a nivel rama": "Solo a nivel rama",
    "no disponible": "No disponible",
}
ERRORES_EXCEL = {"#n/a", "#ref!", "#div/0!", "#value!", "#name?", "#num!", "#null!",
                 "#spill!", "#calc!", "#getting_data"}
PATRON_NUMERO_COMO_TEXTO = re.compile(r"^[-+]?[\d\s.,]*\d[\d\s.,]*%?$")
CARACTERES_PROHIBIDOS_EN_PESTANA = set("[]:*?/\\")


class BaseNoGenerada(Exception):
    """La base no se escribe. `problemas` explica cada motivo, en español."""

    def __init__(self, problemas):
        self.problemas = list(problemas)
        super().__init__("; ".join(self.problemas))


# ------------------------------------------------------------------ utilidades
def normalizar(texto):
    """Minúsculas, sin acentos y con un solo espacio entre palabras (para comparar textos)."""
    s = unicodedata.normalize("NFD", "" if texto is None else str(texto))
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    return re.sub(r"\s+", " ", s).strip().lower()


def es_formula(contenido):
    return (isinstance(contenido, (ArrayFormula, DataTableFormula))
            or (isinstance(contenido, str) and contenido.startswith("=")))


def sha256(ruta):
    h = hashlib.sha256()
    with open(ruta, "rb") as f:
        for bloque in iter(lambda: f.read(1 << 16), b""):
            h.update(bloque)
    return h.hexdigest()


def dentro_de(ruta, carpeta):
    try:
        Path(ruta).resolve().relative_to(Path(carpeta).resolve())
        return True
    except ValueError:
        return False


def letra(col):
    return get_column_letter(col)


def identificar_hoja(nombre):
    """Qué identifica a una hoja Plantilla_<…>: ("codigo", "3231") si lleva el código del
    rector (2 a 6 dígitos), ("clave", "quimica") si lleva una clave del catálogo, escrita
    como la escribe el catálogo, o None si no es la plantilla ("Plantilla_3231_Porcentajes",
    "Plantilla_Quimica" o "Plantilla_31-33" no lo son)."""
    m = PATRON_HOJA_PLANTILLA.match(str(nombre).strip())
    if not m:
        return None
    sufijo = m.group(1)
    if PATRON_CODIGO_HOJA.match(sufijo):
        return "codigo", sufijo
    if sufijo in catalogo.CATALOGO:
        return "clave", sufijo
    return None


def unidad_de(denominacion):
    """Código de la unidad que nombra una denominación: (código, None), (AGREGADO, None) para
    el bloque «Suma de …», o (None, motivo) si no se reconoce. El código sale solo del nivel y
    el número al inicio (PATRON_UNIDAD), así que los números de un estrato ("De 11 a 50"), de
    un año o de «Suma de las 15 clases» nunca se toman como código."""
    t = " ".join(str(denominacion).split())
    if t.startswith(AGREGADO + " "):
        return AGREGADO, None
    m = PATRON_UNIDAD.match(t)
    if m:
        nivel, codigo = m.group(1), m.group(2)
        if len(codigo) != DIGITOS_POR_NIVEL[nivel]:
            return None, (f"dice «{nivel} {codigo}», pero en el SCIAN un código de "
                          f"{nivel.lower()} tiene {DIGITOS_POR_NIVEL[nivel]} dígitos")
        if nivel == "Sector" and codigo in SECTORES_CON_GUION:
            return None, (f"dice «Sector {codigo}», pero en el SCIAN ese sector es el "
                          f"{SECTORES_CON_GUION[codigo]}, que agrupa varios; el motor no lo "
                          "lee como una unidad")
        return codigo, None
    if PATRON_CODIGO_CON_GUION.match(t):
        return None, ("trae un código con guion (como 31-33 o 48-49), que agrupa varios "
                      "sectores; el motor no lo lee como una unidad")
    return None, ("no empieza con el nivel y el código SCIAN (por ejemplo «Rama 3231 …», "
                  "«Subsector 484 …» o «Sector 23 …»)")


def como_se_guarda(valor):
    """El número tal como openpyxl lo escribe en el archivo: con 16 cifras significativas
    ("%.16g", openpyxl.compat.strings.safe_string). Excel guarda a veces 17 (p. ej.
    38274.626000000004, ruido binario de una suma, que Excel muestra como 38274.626); esa
    cifra 17 no llega a la base. No es un redondeo de este programa: es el límite del
    escritor. La comprobación final compara contra este valor, sin tolerancia, y la consola
    lista las celdas donde pasa."""
    if isinstance(valor, float):
        return float("%.16g" % valor)
    return valor


# ------------------------------------------------------------------ encabezados
def localizar_encabezados(ws, quien):
    """(fila, columna de 'Denominación', columna de 'Estrato'), buscados por contenido."""
    for r in range(1, min(ws.max_row, 10) + 1):
        col_denom = col_estrato = None
        for c in range(1, ws.max_column + 1):
            v = normalizar(ws.cell(r, c).value)
            if v == "denominacion" and col_denom is None:
                col_denom = c
            elif v == "estrato" and col_estrato is None:
                col_estrato = c
        if col_denom and col_estrato:
            return r, col_denom, col_estrato
    raise BaseNoGenerada([f"{quien}: no se encontró la fila de encabezados ('Denominación' y "
                          "'Estrato') en las primeras 10 filas."])


def secciones(ws, fila):
    """{columna: texto de la sección} de la fila de secciones, con cada celda combinada
    extendida a todas las columnas que cubre ("Personal ocupado" de I2:M2 vale de I a M)."""
    if fila < 1:
        return {}
    sec = {}
    for c in range(1, ws.max_column + 1):
        v = ws.cell(fila, c).value
        if v is not None and str(v).strip():
            sec[c] = v
    for rango in ws.merged_cells.ranges:
        if rango.min_row <= fila <= rango.max_row:
            v = ws.cell(rango.min_row, rango.min_col).value
            for c in range(rango.min_col, rango.max_col + 1):
                sec[c] = v
    return sec


def columnas_de_variables(ws, fila_enc, col_estrato):
    """Columnas con encabezado a la derecha de 'Estrato'. Cada una se identifica por el par
    (sección, encabezado): los encabezados solos se repiten ("Total", "Sí", "No")."""
    sec = secciones(ws, fila_enc - 1)
    cols = []
    for c in range(col_estrato + 1, ws.max_column + 1):
        enc = ws.cell(fila_enc, c).value
        if enc is None or not str(enc).strip():
            continue
        cols.append({"col": c, "clave": (normalizar(sec.get(c)), normalizar(enc)),
                     "encabezado": str(enc).strip(), "seccion": sec.get(c)})
    return cols


def describir_columna(c):
    sec = f"{str(c['seccion']).strip()} > " if c["seccion"] else ""
    return f"{letra(c['col'])} «{sec}{' '.join(c['encabezado'].split())}»"


# ------------------------------------------------------------------ referencia (Calzado)
def leer_referencia(ruta):
    ruta = Path(ruta)
    if not ruta.is_file():
        raise BaseNoGenerada([f"No se encontró la base de referencia: {ruta}"])
    wb = load_workbook(ruta)
    ws = next((h for h in wb.worksheets if normalizar(h.title) == normalizar(HOJA_REFERENCIA)), None)
    if ws is None:
        raise BaseNoGenerada([f"{ruta.name} no tiene la hoja '{HOJA_REFERENCIA}', que da el "
                              "formato de la base (regla a)."])
    fila, col_denom, col_estrato = localizar_encabezados(ws, f"Referencia '{ws.title}'")
    if fila < 2:
        raise BaseNoGenerada([f"Referencia '{ws.title}': los encabezados están en la fila 1 y "
                              "no queda lugar para el título."])
    cols = columnas_de_variables(ws, fila, col_estrato)
    repetidas = [k for k, n in Counter(c["clave"] for c in cols).items() if n > 1]
    if repetidas:
        raise BaseNoGenerada([f"Referencia '{ws.title}': dos columnas tienen la misma sección y "
                              f"el mismo encabezado {repetidas}; no se pueden distinguir."])
    estratos = []
    for r in range(fila + 1, ws.max_row + 1):
        v = ws.cell(r, col_estrato).value
        n = normalizar(v)
        if n and n not in [e[0] for e in estratos]:
            estratos.append((n, v))
    if normalizar(TOTAL) not in [e[0] for e in estratos]:
        raise BaseNoGenerada([f"Referencia '{ws.title}': no trae el estrato '{TOTAL}'."])
    # Títulos (celda de la fila 1 sobre 'Denominación', la que lee el motor) de todas las
    # pestañas de la referencia: la base nueva no puede repetir ninguno (ver comprobar_titulo).
    titulos = {normalizar(h.cell(1, col_denom).value): h.title for h in wb.worksheets
               if normalizar(h.cell(1, col_denom).value)}
    return {"ruta": ruta, "ws": ws, "fila": fila, "col_denom": col_denom,
            "col_estrato": col_estrato, "columnas": cols, "estratos": estratos,
            "titulos": titulos}


# ------------------------------------------------------------------ libro del EQUIPO EXCEL
def buscar_libro(carpeta=CARPETA_LIBROS):
    """El único libro de la carpeta con una hoja Plantilla_<código> o Plantilla_<clave>."""
    carpeta = Path(carpeta)
    candidatos = []
    for f in sorted(carpeta.glob("*.xlsx")):
        if f.name.startswith("~$"):
            continue
        wb = load_workbook(f, read_only=True)
        nombres = wb.sheetnames
        wb.close()
        if any(identificar_hoja(n) for n in nombres):
            candidatos.append(f)
    uso = "python generar_base_limpia.py <ruta del libro> --industria <Clave>"
    if not candidatos:
        raise BaseNoGenerada([f"No hay en {carpeta} ningún libro con una hoja Plantilla_<código>.",
                              f"Indica la ruta del libro: {uso}"])
    if len(candidatos) > 1:
        raise BaseNoGenerada([f"Hay {len(candidatos)} libros con una hoja Plantilla_<código> en "
                              f"{carpeta}: {', '.join(f.name for f in candidatos)}.",
                              f"Indica cuál se usa: {uso}"])
    return candidatos[0]


def clasificar(formula, valor):
    """Qué es una celda de la plantilla. `formula` es su contenido escrito y `valor` el que
    Excel calculó y guardó. Devuelve (tipo, dato): 'cifra' (el número), 'sin_dato' (el texto
    del motivo), 'vacio' o 'error' (la explicación)."""
    if valor is None:
        if es_formula(formula):
            return "error", ("es una fórmula sin valor calculado guardado: abre el libro en "
                             "Excel, deja que calcule y guárdalo")
        return "vacio", None
    if isinstance(valor, bool):
        return "error", f"trae un valor lógico ({valor}), no un número"
    if isinstance(valor, (int, float)):
        if isinstance(valor, float) and not math.isfinite(valor):
            return "error", f"trae un número no válido ({valor})"
        return "cifra", valor
    if isinstance(valor, str):
        t = valor.strip()
        if not t:
            return "vacio", None
        n = normalizar(t)
        if n in TEXTOS_SIN_DATO:
            return "sin_dato", TEXTOS_SIN_DATO[n]
        if n in ERRORES_EXCEL:
            return "error", f"trae el error de Excel {t}"
        if PATRON_NUMERO_COMO_TEXTO.match(t):
            return "error", (f"trae el número '{t}' escrito como texto; no se convierte: "
                             "corrígelo en el libro")
        return "error", (f"trae el texto '{t}', que no es uno de los motivos reconocidos "
                         f"({', '.join(TEXTOS_SIN_DATO.values())})")
    return "error", f"trae un valor de tipo {type(valor).__name__}, no un número"


def leer_plantilla(ruta, ref):
    """Lee la hoja Plantilla_<código> y clasifica cada celda de cada renglón."""
    wb_f = load_workbook(ruta)                  # lo escrito en cada celda (fórmulas)
    wb_v = load_workbook(ruta, data_only=True)  # lo que Excel calculó y guardó
    hojas = [h for h in wb_f.sheetnames if identificar_hoja(h)]
    if len(hojas) != 1:
        raise BaseNoGenerada([f"{Path(ruta).name}: se esperaba UNA hoja Plantilla_<código> o "
                              f"Plantilla_<clave del catálogo> y hay {len(hojas)} "
                              f"({', '.join(hojas) or 'ninguna'})."])
    nombre = hojas[0]
    tipo_hoja, ident_hoja = identificar_hoja(nombre)
    ws_f, ws_v = wb_f[nombre], wb_v[nombre]
    quien = f"Hoja '{nombre}'"
    if tipo_hoja == "clave":
        rectores = [c.get("codigo") for c in catalogo.CATALOGO[ident_hoja].get("codigos", [])
                    if c.get("rol") == "rector"]
        if rectores:
            raise BaseNoGenerada([f"{quien}: la industria '{ident_hoja}' tiene rector "
                                  f"({', '.join(rectores)}) en el catálogo; su hoja se llama "
                                  f"Plantilla_{rectores[0]}. Plantilla_<clave> es solo para una "
                                  "industria sin rector."])
    fila, col_denom, col_estrato = localizar_encabezados(ws_f, quien)

    # Columnas: cada variable de la referencia, buscada por (sección, encabezado).
    problemas = []
    de_referencia = {c["clave"]: c for c in ref["columnas"]}
    mapa, control, vistas = {}, [], set()
    for c in columnas_de_variables(ws_f, fila, col_estrato):
        if c["clave"] not in de_referencia:
            control.append(c)
        elif c["clave"] in vistas:
            problemas.append(f"{quien}: la columna {describir_columna(c)} está repetida.")
        else:
            vistas.add(c["clave"])
            mapa[de_referencia[c["clave"]]["col"]] = c["col"]
    for rc in ref["columnas"]:
        if rc["col"] not in mapa:
            problemas.append(f"{quien}: falta la columna {describir_columna(rc)} de la referencia.")
    if problemas:
        raise BaseNoGenerada(problemas)

    estratos_ref = dict(ref["estratos"])
    total = normalizar(TOTAL)
    unidades, actual, cero_a_diez, vacios = [], None, [], []
    for r in range(fila + 1, ws_f.max_row + 1):
        denom = ws_v.cell(r, col_denom).value
        estrato = ws_v.cell(r, col_estrato).value
        denom_t = "" if denom is None else str(denom).strip()
        est_n = normalizar(estrato)
        if not denom_t and not est_n:
            ocupadas = [letra(c) for c in mapa.values()
                        if ws_f.cell(r, c).value is not None and str(ws_f.cell(r, c).value).strip()]
            if ocupadas:
                problemas.append(f"{quien}, fila {r}: tiene datos en {', '.join(ocupadas[:5])}"
                                 f"{'…' if len(ocupadas) > 5 else ''} pero no dice a qué unidad "
                                 "ni a qué estrato pertenecen.")
            continue
        if denom_t:
            codigo, motivo = unidad_de(denom_t)
            if est_n != total:
                problemas.append(f"{quien}, fila {r}: la unidad '{denom_t}' empieza con el estrato "
                                 f"'{estrato}'; debe empezar con '{TOTAL}'.")
                actual = None
                continue
            if codigo is None:
                problemas.append(f"{quien}, fila {r}: la denominación '{denom_t}' {motivo}.")
                actual = None
                continue
            if codigo == AGREGADO and (tipo_hoja != "clave" or unidades):
                problemas.append(f"{quien}, fila {r}: el bloque '{denom_t}' solo puede ser el "
                                 "primer bloque de una hoja Plantilla_<clave del catálogo> "
                                 "(industria sin rector).")
                actual = None
                continue
            actual = {"codigo": codigo, "denominacion": denom, "fila": r, "renglones": {}}
            unidades.append(actual)
        elif actual is None:
            problemas.append(f"{quien}, fila {r}: el estrato '{estrato}' no tiene arriba una "
                             "unidad válida (renglón con denominación y 'Total de la actividad').")
            continue
        if PATRON_CERO_A_DIEZ.match(est_n):
            if "cero_a_diez" in actual:
                problemas.append(f"{quien}, fila {r}: la unidad {actual['codigo']} trae dos "
                                 "renglones '0 a 10'.")
                continue
            actual["cero_a_diez"] = {"fila": r, "clasif": {
                col_ref: clasificar(ws_f.cell(r, col).value, ws_v.cell(r, col).value)
                for col_ref, col in mapa.items()}}
            continue
        if est_n not in estratos_ref:
            problemas.append(f"{quien}, fila {r}: el estrato '{estrato}' no existe en la "
                             "referencia ni es el renglón '0 a 10'.")
            continue
        if est_n in actual["renglones"]:
            problemas.append(f"{quien}, fila {r}: el estrato '{estrato}' de la unidad "
                             f"{actual['codigo']} está repetido.")
            continue
        valores, motivos, vacias = {}, {}, []
        for col_ref, col in mapa.items():
            tipo, dato = clasificar(ws_f.cell(r, col).value, ws_v.cell(r, col).value)
            if tipo == "cifra":
                valores[col_ref] = dato
            elif tipo == "sin_dato":
                motivos[col_ref] = dato
            elif tipo == "vacio":
                vacias.append(f"{letra(col)}{r}")
            else:
                problemas.append(f"{quien}, celda {letra(col)}{r} (unidad {actual['codigo']}, "
                                 f"{' '.join(str(estrato).split())}): {dato}.")
        actual["renglones"][est_n] = {"fila": r, "estrato": estratos_ref[est_n],
                                      "valores": valores, "motivos": motivos, "vacias": vacias}
        vacios += [(actual["codigo"], estratos_ref[est_n], c) for c in vacias]

    if not unidades:
        problemas.append(f"{quien}: no tiene ninguna unidad (renglón con denominación y '{TOTAL}').")
    elif tipo_hoja == "codigo" and unidades[0]["codigo"] != ident_hoja:
        problemas.append(f"{quien}: la primera unidad es la {unidades[0]['codigo']} y la hoja dice "
                         f"{ident_hoja}.")
    elif tipo_hoja == "clave" and unidades[0]["codigo"] != AGREGADO:
        problemas.append(f"{quien}: una industria sin rector empieza con el bloque «{AGREGADO} "
                         f"las N clases» y la primera unidad es la {unidades[0]['codigo']}.")
    elif tipo_hoja == "clave" and len(unidades) < 2:
        problemas.append(f"{quien}: después del bloque «{AGREGADO} …» no hay ninguna unidad SCIAN.")
    repetidas = [k for k, n in Counter(u["codigo"] for u in unidades).items() if n > 1]
    if repetidas:
        problemas.append(f"{quien}: las unidades {', '.join(repetidas)} aparecen más de una vez.")
    for u in unidades:
        ren_total = u["renglones"].get(total)
        if ren_total is not None and not ren_total["valores"]:
            problemas.append(f"{quien}, fila {u['fila']}: el total de la unidad {u['codigo']} no "
                             "tiene ninguna cifra.")
    # Renglón "0 a 10" de cada unidad: qué columnas se copian (ver DE DÓNDE SALE CADA CIFRA).
    for u in unidades:
        c10 = u.pop("cero_a_diez", None)
        if c10 is None:
            continue
        micros = [u["renglones"].get(m) for m in MICRO]
        solo10 = [c for c in mapa
                  if all(m is not None and m["motivos"].get(c) == SOLO_EN_CERO_A_DIEZ for m in micros)]
        valores, sin_cifra = {}, []
        for c in solo10:
            tipo, dato = c10["clasif"][c]
            if tipo == "cifra":
                valores[c] = dato
            elif tipo == "error":
                problemas.append(f"{quien}, celda {letra(mapa[c])}{c10['fila']} (unidad "
                                 f"{u['codigo']}, 0 a 10): {dato}.")
            else:
                sin_cifra.append(f"{letra(mapa[c])}{c10['fila']} ({dato or 'vacía'})")
        if valores:
            tipo, dato = c10["clasif"].get(COL_UE, ("vacio", None))
            if tipo == "cifra":
                valores[COL_UE] = dato
            # Solo informalidad y sin D (decisión del 15 dic 2026, ver DE DÓNDE SALE CADA CIFRA):
            # D no se despeja por resta y queda vacía; generar() lo avisa ("sin_ue").
            elif not set(valores) <= COLS_INFORMALIDAD:
                problemas.append(f"{quien}, fila {c10['fila']} (unidad {u['codigo']}, 0 a 10): "
                                 "trae cifras de los temas que solo se publican en '0 a 10', pero no "
                                 "las unidades económicas (columna D), que el motor usa de denominador; "
                                 "la base no tiene columna para el total de unidades del tabulado del "
                                 "tema (caso sin decidir).")
        cero_a_diez.append({"codigo": u["codigo"], "fila": c10["fila"], "valores": valores,
                            "columnas": [letra(c) for c in sorted(valores)], "sin_cifra": sin_cifra,
                            "sin_ue": bool(valores) and COL_UE not in valores})
        if valores:
            u["renglones"][normalizar(ESTRATO_CERO_A_DIEZ)] = {
                "fila": c10["fila"], "estrato": ESTRATO_CERO_A_DIEZ, "valores": valores,
                "motivos": {}, "vacias": []}
    if problemas:
        raise BaseNoGenerada(problemas)

    titulo = ws_v.cell(1, col_denom).value
    return {"hoja": nombre, "tipo_hoja": tipo_hoja, "identificador": ident_hoja,
            "titulo": titulo, "unidades": unidades,
            "control": control, "cero_a_diez": cero_a_diez, "vacios": vacios}


# ------------------------------------------------------------------ comprobaciones previas
def comprobar_clave(clave):
    if not clave or not clave.strip():
        return ["Falta la clave de la industria: --industria <Clave> (por ejemplo, Grafica)."]
    malos = sorted(set(clave) & CARACTERES_PROHIBIDOS_EN_PESTANA)
    problemas = []
    if clave != clave.strip() or len(clave) > 31 or malos or clave.startswith("'"):
        problemas.append(f"La clave '{clave}' no sirve como nombre de pestaña de Excel (hasta 31 "
                         "caracteres, sin espacios al inicio o al final y sin [ ] : * ? / \\).")
    return problemas


def comprobar_titulo(titulo, ref):
    """ejecutar.py junta como UNA industria las pestañas con el mismo título (fila 1 sobre
    'Denominación'), así que el título de la base no puede repetir el de otra industria."""
    if titulo is None or not str(titulo).strip():
        return ["La plantilla no tiene título en la fila 1 sobre 'Denominación' (p. ej. "
                "'Industria gráfica'); el motor lo usa para identificar la industria."]
    otra = ref["titulos"].get(normalizar(titulo))
    if otra:
        return [f"El título de la plantilla, '{titulo}', es el mismo de la pestaña '{otra}' de "
                f"{ref['ruta'].name}: ejecutar.py las tomaría como la misma industria."]
    return []


def comprobar_catalogo(clave, codigos):
    """Solo si la clave ya está en el catálogo, sus códigos tienen que coincidir con los de la
    plantilla. Devuelve (problemas, avisos, estado para la consola)."""
    llave = clave.lower()
    entrada = catalogo.obtener(llave)
    rama = codigos[0]
    con_rama = sorted(k for k, m in catalogo.CATALOGO.items()
                      if rama in {c.get("codigo") for c in m.get("codigos", [])})
    canonica = catalogo.ALIASES.get(llave, llave)
    if entrada is None:
        if con_rama:
            return ([f"La clave '{clave}' no está en motores/catalogo_industrias.py, pero el código "
                     f"{rama} sí, con la clave {', '.join(con_rama)}: revisa --industria."], [], "")
        return [], [], (f"'{llave}' aún no está en motores/catalogo_industrias.py: no se comprobó "
                        "contra el catálogo")
    registrados = [c.get("codigo") for c in entrada.get("codigos", [])]
    fuera = [c for c in codigos if c not in registrados]
    if fuera:
        return ([f"El catálogo registra para '{canonica}' los códigos {', '.join(registrados)}; "
                 f"la plantilla trae {', '.join(fuera)}, que no están: revisa --industria o el "
                 "catálogo."], [], "")
    avisos = [f"El catálogo registra para '{canonica}' el código {c}, que la plantilla no trae."
              for c in registrados if c not in codigos]
    return [], avisos, f"coincide con el catálogo ('{canonica}': {', '.join(codigos)})"


# ------------------------------------------------------------------ escritura
def escribir(ruta, clave, ref, plant):
    """Escribe la base: encabezados de la referencia y, debajo, un bloque por unidad con su
    total y sus estratos, separados por un renglón en blanco, como en la hoja de Calzado."""
    wr = ref["ws"]
    ultima = max(c["col"] for c in ref["columnas"])
    wb = Workbook()
    ws = wb.active
    ws.title = clave
    for r in range(1, ref["fila"] + 1):
        for c in range(1, ultima + 1):
            o, d = wr.cell(r, c), ws.cell(r, c)
            if type(o).__name__ != "MergedCell":
                d.value = o.value
            if o.has_style:
                d.font, d.alignment = copy(o.font), copy(o.alignment)
                d.fill, d.border = copy(o.fill), copy(o.border)
                d.number_format = o.number_format
        if wr.row_dimensions[r].height:
            ws.row_dimensions[r].height = wr.row_dimensions[r].height
    ws.cell(1, ref["col_denom"]).value = plant["titulo"]
    for rango in wr.merged_cells.ranges:
        if rango.max_row <= ref["fila"] and rango.max_col <= ultima:
            ws.merge_cells(str(rango))
    for c in range(1, ultima + 1):
        ancho = wr.column_dimensions[letra(c)].width
        if ancho:
            ws.column_dimensions[letra(c)].width = ancho

    formatos = {c["col"]: wr.cell(ref["fila"] + 1, c["col"]).number_format for c in ref["columnas"]}
    r = ref["fila"] + 1
    for i, u in enumerate(plant["unidades"]):
        if i:
            r += 1
        for est_n, literal in ref["estratos"] + [(normalizar(ESTRATO_CERO_A_DIEZ), ESTRATO_CERO_A_DIEZ)]:
            ren = u["renglones"].get(est_n)
            if ren is None or not ren["valores"]:
                continue
            if est_n == normalizar(TOTAL):
                ws.cell(r, ref["col_denom"]).value = u["denominacion"]
            ws.cell(r, ref["col_estrato"]).value = literal
            for col, v in ren["valores"].items():
                celda = ws.cell(r, col)
                celda.value = v
                celda.number_format = formatos[col]
            r += 1
    wb.save(ruta)


def verificar(ruta, clave, ref, plant):
    """Vuelve a abrir la base escrita y la compara con lo leído. Lista de problemas."""
    problemas = []
    wb = load_workbook(ruta)
    if wb.sheetnames != [clave]:
        problemas.append(f"La base tiene las hojas {wb.sheetnames}; debe tener solo '{clave}'.")
    ws = wb[wb.sheetnames[0]]
    wr = ref["ws"]
    cols = [c["col"] for c in ref["columnas"]]
    ultima = max(cols)
    for r in range(1, ref["fila"] + 1):
        for c in range(1, ultima + 1):
            esperado = (plant["titulo"] if (r, c) == (1, ref["col_denom"])
                        else wr.cell(r, c).value)
            if ws.cell(r, c).value != esperado:
                problemas.append(f"Encabezado {letra(c)}{r}: dice '{ws.cell(r, c).value}' y la "
                                 f"referencia '{esperado}'.")
    comb_ref = {str(m) for m in wr.merged_cells.ranges
                if m.max_row <= ref["fila"] and m.max_col <= ultima}
    if {str(m) for m in ws.merged_cells.ranges} != comb_ref:
        problemas.append("Las celdas combinadas de los encabezados no son las de la referencia.")
    for fila in ws.iter_rows():
        for celda in fila:
            if es_formula(celda.value):
                problemas.append(f"{celda.coordinate}: tiene una fórmula.")
            elif celda.value is not None and celda.column > ultima:
                problemas.append(f"{celda.coordinate}: hay contenido después de la última variable.")

    estratos_ref = dict(ref["estratos"])
    leidos, unidad = {}, None
    for r in range(ref["fila"] + 1, ws.max_row + 1):
        den = ws.cell(r, ref["col_denom"]).value
        est = ws.cell(r, ref["col_estrato"]).value
        if est is None:
            if den is not None or any(ws.cell(r, c).value is not None for c in cols):
                problemas.append(f"Fila {r}: tiene datos sin estrato.")
            continue
        if den is not None:
            unidad = unidad_de(den)[0]
        en = normalizar(est)
        if en not in estratos_ref and est != ESTRATO_CERO_A_DIEZ:
            problemas.append(f"Fila {r}: el estrato '{est}' no es de la referencia ni '0 a 10'.")
        numeros = {}
        for c in cols:
            v = ws.cell(r, c).value
            if v is None:
                continue
            if isinstance(v, bool) or not isinstance(v, (int, float)):
                problemas.append(f"{letra(c)}{r}: '{v}' no es un número.")
            else:
                numeros[c] = v
        if not numeros:
            problemas.append(f"Fila {r}: el estrato '{est}' no tiene ninguna cifra.")
        leidos[(unidad, en)] = numeros
    esperados = {(u["codigo"], en): {c: como_se_guarda(v) for c, v in ren["valores"].items()}
                 for u in plant["unidades"] for en, ren in u["renglones"].items() if ren["valores"]}
    if leidos != esperados:
        distintas = sorted(set(leidos) ^ set(esperados)) + sorted(
            k for k in set(leidos) & set(esperados) if leidos[k] != esperados[k])
        problemas.append("Las cifras escritas no son las leídas en: "
                         + "; ".join(f"{u} {e}" for u, e in distintas[:10]))
    problemas += validar_estructura(ws)
    return problemas


# ------------------------------------------------------------------ programa
def generar(ruta_libro, clave, ruta_referencia=REFERENCIA, carpeta_salida=SALIDA, fecha=None):
    """Arma la base limpia. Devuelve un diccionario con lo que hizo (para la consola) o lanza
    BaseNoGenerada sin dejar ningún archivo."""
    ruta_libro = Path(ruta_libro).resolve()
    carpeta_salida = Path(carpeta_salida).resolve()
    problemas = comprobar_clave(clave)
    if dentro_de(carpeta_salida, DATOS):
        problemas.append(f"La carpeta de salida {carpeta_salida} está dentro de datos/: ningún "
                         "programa escribe ahí (CLAUDE.md).")
    if not ruta_libro.is_file():
        problemas.append(f"No se encontró el libro: {ruta_libro}")
    if problemas:
        raise BaseNoGenerada(problemas)

    huella = sha256(ruta_libro)
    ref = leer_referencia(ruta_referencia)
    plant = leer_plantilla(ruta_libro, ref)
    # El bloque «Suma de …» no es una unidad SCIAN: no se compara con el catálogo.
    codigos = [u["codigo"] for u in plant["unidades"] if u["codigo"] != AGREGADO]
    problemas = comprobar_titulo(plant["titulo"], ref)
    if (plant["tipo_hoja"] == "clave"
            and catalogo.obtener(clave) is not catalogo.CATALOGO[plant["identificador"]]):
        problemas.append(f"La hoja {plant['hoja']} es de la industria '{plant['identificador']}' "
                         f"del catálogo y --industria dice '{clave}': revisa --industria.")
    p_cat, avisos, estado_cat = comprobar_catalogo(clave, codigos)
    problemas += p_cat
    if problemas:
        raise BaseNoGenerada(problemas)

    fecha = fecha or date.today()
    nombre = f"VariablesCE_{clave}_{fecha:%Y-%m-%d}.xlsx"
    carpeta_salida.mkdir(parents=True, exist_ok=True)
    destino = carpeta_salida / nombre
    temporal = carpeta_salida / f"_temporal_{nombre}"
    reemplazado = destino.exists()
    try:
        escribir(temporal, clave, ref, plant)
        problemas = verificar(temporal, clave, ref, plant)
        if sha256(ruta_libro) != huella:
            problemas.append(f"El libro {ruta_libro.name} cambió mientras se leía; vuelve a correr.")
        if problemas:
            raise BaseNoGenerada(["La base escrita no pasó la comprobación final; no se guardó:"]
                                 + problemas)
        os.replace(temporal, destino)
    finally:
        if temporal.exists():
            temporal.unlink()

    total = normalizar(TOTAL)
    cifras = ceros = 0
    sin_dato, omitidos, por_unidad, digito17 = Counter(), [], [], []
    for u in plant["unidades"]:
        escritos = 0
        for en, ren in u["renglones"].items():
            if not ren["valores"]:
                motivos = sorted(set(ren["motivos"].values()))
                causa = ", ".join(motivos) if motivos else "celdas vacías sin explicación"
                omitidos.append((u["codigo"], ren["estrato"], causa))
                continue
            escritos += 1
            cifras += len(ren["valores"])
            ceros += sum(1 for v in ren["valores"].values() if v == 0)
            sin_dato.update(ren["motivos"].values())
            digito17 += [(u["codigo"], ren["estrato"],
                          f"columna {letra(c)} de la base, fila {ren['fila']} de la plantilla", v)
                         for c, v in ren["valores"].items() if como_se_guarda(v) != v]
        por_unidad.append((u["codigo"], escritos))
        if total not in u["renglones"]:
            avisos.append(f"La unidad {u['codigo']} no trae el renglón '{TOTAL}'.")
        avisos += [f"La unidad {u['codigo']} trae informalidad en '0 a 10' (fila {x['fila']} del libro), "
                   "pero no sus unidades económicas (algún estrato micro del tabulado 37 no está "
                   "disponible): la columna D de '0 a 10' queda vacía; no se despeja por resta y "
                   "ningún indicador del motor la usa para la informalidad."
                   for x in plant["cero_a_diez"] if x["codigo"] == u["codigo"] and x["sin_ue"]]
        faltan = [lit for en, lit in ref["estratos"] if en not in u["renglones"]]
        if faltan and total in u["renglones"]:
            avisos.append(f"La unidad {u['codigo']} no trae en la plantilla los estratos: "
                          + ", ".join(" ".join(str(f).split()) for f in faltan) + ".")
    return {"destino": destino, "reemplazado": reemplazado, "libro": ruta_libro,
            "sha256": huella, "hoja": plant["hoja"], "titulo": plant["titulo"], "clave": clave,
            "catalogo": estado_cat, "unidades": por_unidad, "cifras": cifras, "ceros": ceros,
            "sin_dato": sin_dato, "omitidos": omitidos, "cero_a_diez": plant["cero_a_diez"],
            "control": [describir_columna(c) for c in plant["control"]],
            "vacios": plant["vacios"], "digito17": digito17, "avisos": avisos}


def mostrar(res):
    con.ok(f"Base limpia escrita: {res['destino']}")
    if res["reemplazado"]:
        con.aviso("Ya había una base con ese nombre (misma industria y fecha); se reemplazó.")
    con.nota(f"Libro leído: {res['libro']} (hoja {res['hoja']})")
    con.nota(f"Título (fila 1): {res['titulo']}")
    con.nota(f"Pestaña: {res['clave']}; catálogo: {res['catalogo']}")
    con.nota("Renglones escritos por unidad: "
             + "; ".join(f"{c} {n}" for c, n in res["unidades"]))
    con.nota(f"Cifras copiadas: {res['cifras']} (de ellas, {res['ceros']} ceros reales, escritos como 0)")
    if res["sin_dato"]:
        con.nota("Celdas en blanco por motivo: "
                 + "; ".join(f"«{m}» {n}" for m, n in sorted(res["sin_dato"].items())))
    escritos = [x for x in res["cero_a_diez"] if x["valores"]]
    no_escritos = [x for x in res["cero_a_diez"] if not x["valores"]]
    con.nota(f"Renglones '0 a 10' escritos: {len(escritos)}"
             + "".join(f"; {x['codigo']} (fila {x['fila']} del libro, columnas "
                       f"{', '.join(x['columnas'])})" for x in escritos))
    if no_escritos:
        con.nota("Renglones '0 a 10' no escritos (ninguna columna se publica solo en '0 a 10'): "
                 + ", ".join(f"{x['codigo']} fila {x['fila']}" for x in no_escritos))
    for x in res["cero_a_diez"]:
        if x["sin_cifra"]:
            con.nota(f"{x['codigo']} '0 a 10': columnas que solo se publican en '0 a 10' y no traen "
                     f"cifra en el libro (quedan vacías): {', '.join(x['sin_cifra'])}")
    if res["omitidos"]:
        con.nota("Renglones sin ninguna cifra, no escritos (regla d):")
        con.lista([f"{c} {' '.join(str(e).split())} ({causa})" for c, e, causa in res["omitidos"]],
                  sangria=7)
    con.nota("Columnas de control no copiadas: "
             + (", ".join(res["control"]) if res["control"] else "ninguna"))
    con.nota("Comprobación final: una hoja, solo números, sin fórmulas, mismas cifras; "
             "validar_estructura del motor sin problemas.")
    if res["digito17"]:
        con.nota(f"{len(res['digito17'])} cifra(s) con 17 dígitos significativos en el libro; "
                 "openpyxl guarda 16 (como_se_guarda):")
        con.lista([f"{c} {' '.join(str(e).split())} ({celda}): {v!r} -> "
                   f"{como_se_guarda(v)!r}" for c, e, celda, v in res["digito17"]], sangria=7)
    if res["vacios"]:
        con.aviso(f"{len(res['vacios'])} celda(s) vacías en la plantilla SIN texto que diga por qué "
                  "falta el dato. Quedan vacías en la base; revísalas:")
        con.lista([f"{c} {' '.join(str(e).split())}: {celda}" for c, e, celda in res["vacios"][:30]])
        if len(res["vacios"]) > 30:
            con.nota(f"… y {len(res['vacios']) - 30} más.")
    for a in res["avisos"]:
        con.aviso(a)
    estado = "aviso" if (res["vacios"] or res["avisos"]) else "ok"
    con.resumen([(res["clave"], estado,
                  f"{res['destino'].name}: {res['cifras']} cifras. SHA-256 del libro: {res['sha256']}")],
                titulo="RESUMEN")


def main(argv=None):
    p = argparse.ArgumentParser(
        description="Arma la base limpia de variables requeridas de Censos a partir de la hoja "
                    "Plantilla_<código> del libro del EQUIPO EXCEL.")
    p.add_argument("libro", nargs="?",
                   help="ruta del libro (por omisión, el de documentos/industria_grafica/)")
    p.add_argument("--industria", help="clave de la industria; es el nombre de la pestaña (p. ej. Grafica)")
    a = p.parse_args(argv)
    con.portada("Base limpia de variables requeridas de Censos")
    try:
        if not a.industria:
            raise BaseNoGenerada(comprobar_clave(a.industria))
        libro = Path(a.libro) if a.libro else buscar_libro()
        con.paso(f"Leyendo {libro} ...")
        res = generar(libro, a.industria)
    except BaseNoGenerada as e:
        con.caja_alerta("NO se generó la base.", e.problemas, color=con.ROJO)
        return 1
    except PermissionError as e:
        con.error(f"No se pudo escribir o leer un archivo: {e.filename}. Si está abierto en "
                  "Excel, ciérralo y vuelve a correr.")
        return 1
    mostrar(res)
    return 0


if __name__ == "__main__":
    sys.exit(main())
