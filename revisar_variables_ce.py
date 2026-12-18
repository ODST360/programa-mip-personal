#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
revisar_variables_ce.py — Revisa la base limpia de variables requeridas de Censos (EQUIPO WORD)
=============================================================================================
Acuerdo Lázaro–Alejandro del 12 nov 2026 (PLAN_EQUIPO.md, sección 6.4, y 9.52 m): quien ARMA la
base y quien la REVISA son personas y programas distintos. El EQUIPO EXCEL la arma con
`generar_base_limpia.py` a partir de su libro de trabajo; este programa la REVISA. No la
modifica, no la arma y no usa el generador: lee los dos archivos por su cuenta y compara.
(Hasta el 12 nov este archivo se llamaba `armar_variables_ce.py` y armaba la base; el armado
pasó al EQUIPO EXCEL.)

QUÉ COMPARA
    1. La BASE LIMPIA (la que irá a datos/ y leerá ejecutar.py): una hoja con el acomodo de la
       hoja de Calzado de `VariablesCE Requeridas_02NOV25.xlsx`, solo números.
    2. El LIBRO DE TRABAJO del EQUIPO EXCEL, hoja `Plantilla_<código>` (código SCIAN de 2 a 6
       dígitos: sector, subsector, rama o clase) o, en una industria sin código rector,
       `Plantilla_<clave del catálogo>` (p. ej. `Plantilla_quimica`; decisión 2 del #141, 1 dic
       2026): el mismo acomodo, pero con texto donde no hay dato ("No disponible", "Solo a nivel
       rama", "Solo en 0 a 10", "n.p."), un renglón extra "0 a 10" por unidad y columnas de
       control.
    Las celdas se emparejan por UNIDAD (código de la denominación, p. ej. "Rama 3231"), ESTRATO
    y COLUMNA (encabezado más su sección de la fila de arriba), nunca por número de fila ni por
    letra: la base deja un renglón en blanco entre unidades y no lleva los renglones de estratos
    sin ninguna cifra, así que sus filas no coinciden con las de la plantilla.

CÓMO CLASIFICA CADA CELDA (estatus del dato; sección 4.1 del documento rector v4.3 de la tutora)
    En la plantilla           En la base            Estatus
    número                    el mismo número       cifra publicada (o cero real si es 0)
    0 en un estrato sin UE    0                     no aplicable (estrato sin unidades económicas)
    "No disponible"           vacía                 confidencial
    "Solo a nivel rama",
    "Solo en 0 a 10" o "n.p." vacía                 solo agregado
    vacía                     vacía                 faltante sin explicación (AVISO)
    cualquier otra combinación                      ERROR

    RENGLÓN "0 a 10" (rasgo «micro solo en 0 a 10», PLAN_EQUIPO 9.52 i; desde el 17 nov 2026)
    En la plantilla es el renglón extra "0 a 10 (Hasta 2 + 3 a 5 + 6 a 10)"; en la base, "0 a
    10". Una columna "se publica solo en 0 a 10" si las tres micro de esa unidad dicen «Solo en
    0 a 10» en la plantilla. En ese renglón:
    columna publicada solo en "0 a 10"   como cualquier otra celda (tabla de arriba)
    unidades económicas (D)              si el renglón se escribe: la misma cifra, y además igual a
                                         Hasta 2 + 3 a 5 + De 6 a 10 de la plantilla → cifra
                                         derivada (la única de la base; denominador del motor)
    cualquier otra columna               es una suma de las micro del tabulado 37: vacía en la
                                         base → suma no copiada; con cifra → ERROR
    El renglón debe estar en la base si alguna columna publicada solo en "0 a 10" tiene cifra, y
    no debe estar si ninguna la tiene.
    "El mismo número": con tolerancia relativa de una parte en un billón (1e-12). Excel guarda
    hasta 17 cifras significativas (38274.626000000004) y openpyxl escribe 16 (38274.626): es el
    mismo número; una diferencia mayor sí es un error.

OTRAS COMPROBACIONES DE LA BASE (reglas a a g de la sección 6.4)
    Una sola hoja; encabezados que acepta el motor (`validar_estructura`); ninguna fórmula;
    ningún texto en las columnas de variables; ningún renglón de estrato todo vacío (el motor lo
    publicaría en 0.0 %); ningún renglón que no esté en la plantilla; el renglón de un estrato
    sin ninguna cifra en la plantilla no debe estar en la base. Además informa, sin detener: el
    título de la fila 1 frente al de la plantilla y si la pestaña está en el catálogo de
    industrias (motores/catalogo_industrias.py).

VEREDICTO
    APROBADA   ningún error ni faltante: una persona puede copiar la base a datos/.
    REVISAR    ningún error, pero hay celdas vacías sin motivo en el libro: alguien decide antes.
    NO USAR    hay al menos un error: la base no se copia a datos/.
    Código de salida: 0 APROBADA, 2 REVISAR, 1 NO USAR (o si no se pudo leer algún archivo).

SALIDA (nunca escribe en datos/ ni en el libro):
    resultados/revision_variables_ce/Revision_<base>.xlsx   hojas Resumen, Problemas y Celdas
                                                             (una fila por celda revisada)
    En consola, el veredicto, los conteos por estatus y el SHA-256 de los dos archivos, para
    confirmar que se revisó lo mismo que generó el EQUIPO EXCEL.

USO, desde la raíz del proyecto (en Windows se escribe python):
    python3 revisar_variables_ce.py                         la base más reciente de
                                                            resultados/base_limpia/ contra el único
                                                            libro con hoja Plantilla_ de documentos/
    python3 revisar_variables_ce.py <base.xlsx> <libro.xlsx>
"""
import argparse
import hashlib
import math
import re
import sys
import unicodedata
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
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter
except ImportError:
    con.error("Falta la librería openpyxl. Instálala con:  "
              f"{sys.executable} -m pip install -r requirements.txt")
    sys.exit(1)

# Del motor de Censos (EQUIPO EXCEL) solo se LEEN el mapa de columnas, los estratos y la
# validación de encabezados; del catálogo, si la pestaña está dada de alta. Nada se modifica.
import generar_indicadores_SELECTOR as ce  # noqa: E402
import catalogo_industrias as catalogo  # noqa: E402

BASES = AQUI / "resultados" / "base_limpia"
DOCUMENTOS = AQUI / "documentos"
SALIDA = AQUI / "resultados" / "revision_variables_ce"
TOTAL = "Total de la actividad"
ESTRATO_0A10 = ce.ESTRATO_0A10                 # "0 a 10" (rasgo del motor, sección 1-bis)
MICRO = tuple(ce.MICRO)
ESTRATOS = [TOTAL] + list(ce.STRATA) + [ESTRATO_0A10]
PATRON_PLANTILLA = re.compile(r"^plantilla_(\S+)$", re.IGNORECASE)
PATRON_FECHA = re.compile(r"(\d{4}-\d{2}-\d{2})")
TOLERANCIA = 1e-12

# Estatus del dato (documento rector v4.3, sección 4.1) más los de la revisión.
CIFRA = "cifra publicada"
CERO = "cero real"
NO_APLICA = "no aplicable"
CONFIDENCIAL = "confidencial"
AGREGADO = "solo agregado"
FALTANTE = "faltante sin explicación"
DERIVADA = "cifra derivada (suma de las micro)"
SUMA_NO_COPIADA = "suma de las micro, no va en la base"
ERROR = "ERROR"
ORDEN_ESTATUS = (CIFRA, CERO, NO_APLICA, CONFIDENCIAL, AGREGADO, DERIVADA, SUMA_NO_COPIADA,
                 FALTANTE, ERROR)
SOLO_EN_0A10 = "solo en 0 a 10"
# Texto del libro del EQUIPO EXCEL → estatus (acuerdo del 12 nov, sección 6.4). «n.p.» (dato que
# solo se publica agregado, marca aprobada por la tutora el 13 nov 2026) es el texto para un tema
# que solo existe a nivel subsector o sector, donde «Solo a nivel rama» no describe el caso
# (decisión 3 del #141, reunión Lázaro–Alejandro del 1 dic 2026).
TEXTOS = {"no disponible": CONFIDENCIAL, "solo a nivel rama": AGREGADO,
          "solo en 0 a 10": AGREGADO, "n.p.": AGREGADO}
# Columnas de control del libro (fila de origen y comprobaciones): no son variables.
PREFIJOS_CONTROL = ("fila en", "comprobacion")


def es_plantilla(nombre):
    """True si la hoja se llama Plantilla_<código SCIAN de 2 a 6 dígitos> o Plantilla_<clave de
    una industria del catálogo>. Así «Plantilla_3231», «Plantilla_23» y «Plantilla_quimica» son la
    plantilla, y «Plantilla_3231_Porcentajes» o «Plantilla_quimica_Porcentajes» no lo son (no hay
    ninguna industria con esa clave)."""
    m = PATRON_PLANTILLA.match(str(nombre))
    if not m:
        return False
    sufijo = m.group(1)
    return bool(re.fullmatch(r"\d{2,6}", sufijo)) or catalogo.obtener(sufijo) is not None


def sin_acentos(texto):
    """Texto en minúsculas, sin acentos y con un solo espacio entre palabras."""
    t = "".join(ch for ch in unicodedata.normalize("NFD", str(texto or ""))
                if not unicodedata.combining(ch))
    return re.sub(r"\s+", " ", t).strip().lower()


def es_numero(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def mismo_numero(a, b):
    return math.isclose(a, b, rel_tol=TOLERANCIA, abs_tol=0.0)


def sha256(ruta):
    h = hashlib.sha256()
    with open(ruta, "rb") as fh:
        for bloque in iter(lambda: fh.read(1 << 20), b""):
            h.update(bloque)
    return h.hexdigest()


# ------------------------------------------------------------------ columnas por encabezado
def claves_columnas(ws, fila):
    """{columna: clave} de las columnas de variables (después de la de Estrato). La clave es el
    encabezado normalizado; si se repite en la hoja ("Total", "Sí", "No"…), se le antepone su
    sección, que es la celda combinada de la fila de arriba: "<sección> > <encabezado>". Una
    columna cuya clave siga repetida, o que no tenga encabezado, se queda sin clave."""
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
    por_col = {}
    for claves in (simples, calificadas):
        for k, cols in claves.items():
            if len(cols) == 1:
                c = cols[0]
                # La clave con sección es la que distingue "Obtuvieron financiamiento > Sí" de
                # "UE que utilizaron algún tipo de tecnología digital > Sí".
                if c not in por_col or (" > " in k and " > " not in por_col[c]):
                    por_col[c] = k
    return por_col


def estrato_canonico(texto):
    """'De 11 a   50' → 'De 11 a 50'; '0 a 10 (Hasta 2 + 3 a 5 + 6 a 10)' → '0 a 10'; None si
    no es el total, uno de los seis estratos ni "0 a 10"."""
    t = sin_acentos(texto)
    if ce.PATRON_0A10.match(t):
        return ESTRATO_0A10
    return next((e for e in ESTRATOS if sin_acentos(e) == t), None)


def leer_hoja(ws, valores):
    """Renglones de una hoja con el acomodo de la base: {(código, estrato): {"fila", "celdas"}},
    más el título de la fila 1, la fila de encabezados, las claves de columna y los renglones que
    no son estratos del motor (renglones de comprobación). `valores` es la misma hoja
    abierta con los valores calculados (data_only).
    La unidad es la denominación del renglón «Total de la actividad» hasta la segunda palabra
    («Rama 3231», «Clase 323111», «Suma de» para el bloque «Suma de las N clases» de una
    industria sin rector). Si dos unidades dan la misma clave, o una unidad repite un estrato,
    el renglón NO se guarda encima del anterior: va a `repetidos` y el revisor lo marca como
    error (revisión de Alejandro al #145, 2 dic 2026: antes el segundo pisaba al primero sin
    aviso). Así se hace cumplir lo acordado en el #141: ninguna otra unidad empieza con «Suma de»."""
    fila_enc = ce.fila_encabezados(ws)
    if fila_enc is None:
        return None
    claves = claves_columnas(ws, fila_enc)
    renglones, otros, repetidos, unidad = {}, [], [], None
    for r in range(fila_enc + 1, ws.max_row + 1):
        den = ce.norm(ws.cell(r, ce.C["denom"]).value)
        est_txt = ce.norm(ws.cell(r, ce.C["estrato"]).value)
        est = estrato_canonico(est_txt)
        if den and est == TOTAL:
            unidad = " ".join(den.split()[:2])     # "Rama 3231", "Clase 323111", "Suma de"
        if not est_txt:
            continue
        if est is None or unidad is None:
            otros.append((r, unidad, est_txt))
            continue
        if (unidad, est) in renglones:
            repetidos.append((r, unidad, est, renglones[(unidad, est)]["fila"]))
            continue
        renglones[(unidad, est)] = {
            "fila": r, "denominacion": den if est == TOTAL else None,
            "celdas": {c: valores.cell(r, c).value for c in claves},
            "formulas": {c: ws.cell(r, c).value for c in claves}}
    return {"titulo": ce.norm(ws.cell(1, ce.C["denom"]).value), "fila": fila_enc,
            "claves": claves, "renglones": renglones, "otros": otros, "repetidos": repetidos}


# ------------------------------------------------------------------ archivos de entrada
def base_mas_reciente(carpeta=BASES):
    candidatas = [f for f in carpeta.glob("VariablesCE_*.xlsx") if not f.name.startswith("~$")]
    if not candidatas:
        return None
    def orden(f):
        m = PATRON_FECHA.search(f.name)
        return (m.group(1) if m else "", f.stat().st_mtime)
    return max(candidatas, key=orden)


def buscar_libros(carpeta=DOCUMENTOS):
    """Libros de documentos/ (y sus subcarpetas) con una hoja Plantilla_<código>."""
    libros = []
    for f in sorted(carpeta.rglob("*.xlsx")):
        if f.name.startswith("~$"):
            continue
        try:
            nombres = load_workbook(f, read_only=True).sheetnames
        except Exception:      # un archivo que no abre no es candidato; se sigue buscando
            continue
        if any(es_plantilla(n) for n in nombres):
            libros.append(f)
    return libros


# ------------------------------------------------------------------ revisión
def revisar(ruta_base, ruta_libro):
    """Compara la base contra la plantilla del libro. Devuelve un diccionario con las celdas
    clasificadas, los problemas y el veredicto. No escribe nada."""
    res = {"base": ruta_base, "libro": ruta_libro, "celdas": [], "errores": [], "avisos": [],
           "info": [], "sha_base": sha256(ruta_base), "sha_libro": sha256(ruta_libro)}
    err, avi, inf = res["errores"].append, res["avisos"].append, res["info"].append

    # --- la base
    wb_bf = load_workbook(ruta_base)                    # fórmulas
    wb_bv = load_workbook(ruta_base, data_only=True)    # valores
    if len(wb_bf.worksheets) != 1:
        err(f"La base tiene {len(wb_bf.worksheets)} hojas ({', '.join(wb_bf.sheetnames)}); debe tener "
            "una sola: el paso 1 toma cada hoja como una industria (regla a)")
    ws_bf = wb_bf.worksheets[0]
    ws_bv = wb_bv[ws_bf.title]
    res["pestana"] = ws_bf.title
    for problema in ce.validar_estructura(ws_bf):
        err(f"Estructura que el motor no acepta: {problema}")
    base = leer_hoja(ws_bf, ws_bv)
    if base is None:
        err("La base no tiene la fila de encabezados con «Denominación» y «Estrato»")
        return cerrar(res)

    # --- el libro
    wb_lf = load_workbook(ruta_libro)
    wb_lv = load_workbook(ruta_libro, data_only=True)
    hojas = [n for n in wb_lf.sheetnames if es_plantilla(n)]
    if len(hojas) != 1:
        err(f"El libro debe tener una sola hoja Plantilla_<código> o Plantilla_<clave del catálogo>; tiene {len(hojas)}: "
            + (", ".join(hojas) or "ninguna"))
        return cerrar(res)
    res["hoja_plantilla"] = hojas[0]
    plant = leer_hoja(wb_lf[hojas[0]], wb_lv[hojas[0]])
    if plant is None:
        err(f"La hoja {hojas[0]} no tiene la fila de encabezados con «Denominación» y «Estrato»")
        return cerrar(res)

    # --- informativo: título, catálogo, renglones que no son estratos del motor
    if base["titulo"] != plant["titulo"]:
        avi(f"Título de la fila 1 distinto: base «{base['titulo']}», plantilla «{plant['titulo']}». "
            "ejecutar.py junta las pestañas que tienen el mismo título: acordar uno (sección 6.4)")
    if not base["titulo"]:
        err("La base no tiene título de industria en la fila 1 (columna B)")
    if catalogo.obtener(sin_acentos(ws_bf.title).replace(" ", "_")) is None:
        avi(f"La pestaña «{ws_bf.title}» no está en motores/catalogo_industrias.py: el Word usará el "
            "nombre de respaldo y las series no reconocerán la industria")
    if base["otros"]:
        for r, u, t in base["otros"]:
            err(f"Base, fila {r} ({u or 'sin unidad'}): «{t}» no es un estrato del motor (regla c)")
    for nombre, hoja in (("Base", base), (f"Plantilla ({hojas[0]})", plant)):
        for r, u, e, primera in hoja["repetidos"]:
            err(f"{nombre}, fila {r}: el renglón «{u}», «{e}» ya apareció en la fila {primera}. Dos "
                "unidades cuya denominación empieza igual (p. ej. dos «Suma de …») o un estrato "
                "repetido: no se sabe cuál comparar")
    inf("Renglones de la plantilla que no son estratos del motor y no deben estar en la base: "
        + ("; ".join(sorted({t for _r, _u, t in plant["otros"]})) or "ninguno"))

    # --- columnas: cada columna de la base debe tener su par en la plantilla
    clave_a_col_p = {k: c for c, k in plant["claves"].items()}
    pares = {}
    for c, k in base["claves"].items():
        if k in clave_a_col_p:
            pares[c] = clave_a_col_p[k]
        else:
            err(f"La columna {get_column_letter(c)} de la base («{k}») no tiene par en la plantilla")
    cols_control = [k for k in plant["claves"].values() if k.split(" > ")[-1].startswith(PREFIJOS_CONTROL)]
    inf("Columnas de control de la plantilla (no se comparan): "
        + (", ".join(f"«{k}»" for k in cols_control) or "ninguna"))
    col_ue_p = clave_a_col_p.get("total de unidades economicas")
    encabezado = {c: ce.norm(ws_bf.cell(base["fila"], c).value) for c in base["claves"]}

    # --- renglones de la base que no están en la plantilla
    for llave, rb in base["renglones"].items():
        if llave not in plant["renglones"]:
            err(f"Base, fila {rb['fila']}: {llave[0]}, {llave[1]} no existe en la plantilla")
        if any(isinstance(v, str) and v.startswith("=") for v in rb["formulas"].values()):
            err(f"Base, fila {rb['fila']} ({llave[0]}, {llave[1]}): tiene fórmulas; la base solo lleva valores (regla e)")
        if llave[1] != TOTAL and all(rb["celdas"][c] is None for c in pares):
            err(f"Base, fila {rb['fila']} ({llave[0]}, {llave[1]}): renglón todo vacío; el motor lo "
                "publicaría en 0.0 % (regla d)")

    # --- celda por celda, recorriendo la plantilla (el orden de su libro)
    for llave, rp in plant["renglones"].items():
        rb = base["renglones"].get(llave)
        if llave[1] == ESTRATO_0A10:
            revisar_0a10(res, llave, rp, rb, plant, pares, col_ue_p, encabezado)
            continue
        con_cifras = any(es_numero(rp["celdas"][cp]) for cp in pares.values())
        if rb is None and con_cifras and llave[1] != TOTAL:
            err(f"Falta en la base el renglón {llave[0]}, {llave[1]} (en la plantilla, fila "
                f"{rp['fila']}, tiene cifras)")
        if rb is None and llave[1] == TOTAL:
            err(f"Falta en la base el renglón «{TOTAL}» de {llave[0]}")
        if rb is not None and not con_cifras and llave[1] != TOTAL:
            err(f"Base, fila {rb['fila']} ({llave[0]}, {llave[1]}): ese estrato no tiene ninguna cifra "
                "en la plantilla; su renglón no debe escribirse (regla d)")
        sin_ue = col_ue_p is not None and rp["celdas"].get(col_ue_p) == 0
        for cb, cp in sorted(pares.items()):
            vp = rp["celdas"][cp]
            vb = rb["celdas"][cb] if rb is not None else None
            estatus, detalle = clasificar(vp, vb, sin_ue, rb is None)
            res["celdas"].append({
                "unidad": llave[0], "estrato": llave[1], "variable": encabezado[cb],
                "celda_base": f"{get_column_letter(cb)}{rb['fila']}" if rb else "(renglón no escrito)",
                "celda_plantilla": f"{get_column_letter(cp)}{rp['fila']}",
                "valor_base": vb, "valor_plantilla": vp, "estatus": estatus, "detalle": detalle})
            if estatus == ERROR:
                err(f"{llave[0]}, {llave[1]}, «{encabezado[cb]}»: {detalle} "
                    f"(base {get_column_letter(cb)}{rb['fila'] if rb else '—'}, plantilla "
                    f"{get_column_letter(cp)}{rp['fila']})")
            elif estatus == FALTANTE:
                avi(f"{llave[0]}, {llave[1]}, «{encabezado[cb]}»: vacía en la base y en la plantilla, "
                    f"sin texto que diga por qué (plantilla {get_column_letter(cp)}{rp['fila']})")
    return cerrar(res)


def revisar_0a10(res, llave, rp, rb, plant, pares, col_ue_p, encabezado):
    """Renglón "0 a 10" de una unidad (ver RENGLÓN "0 a 10" arriba). Agrega sus celdas y
    problemas a `res`."""
    err, avi = res["errores"].append, res["avisos"].append
    micros = [plant["renglones"].get((llave[0], m)) for m in MICRO]
    solo10 = {cp for cp in pares.values()
              if all(m is not None and sin_acentos(m["celdas"][cp]) == SOLO_EN_0A10 for m in micros)}
    debe = any(es_numero(rp["celdas"][cp]) for cp in solo10)
    if rb is None and debe:
        err(f"Falta en la base el renglón «{ESTRATO_0A10}» de {llave[0]}: la plantilla (fila "
            f"{rp['fila']}) tiene cifras que solo se publican en «{ESTRATO_0A10}»")
    if rb is not None and not debe:
        err(f"Base, fila {rb['fila']} ({llave[0]}, {ESTRATO_0A10}): ninguna columna se publica solo en "
            f"«{ESTRATO_0A10}» para esa unidad; el renglón no debe escribirse")
    for cb, cp in sorted(pares.items()):
        vp = rp["celdas"][cp]
        vb = rb["celdas"][cb] if rb is not None else None
        if cp in solo10:
            estatus, detalle = clasificar(vp, vb, False, rb is None)
        elif cp == col_ue_p and debe and not es_numero(vp):
            # Una micro confidencial: el libro dice "No disponible" en las unidades de "0 a 10"
            # porque la suma revelaría el estrato oculto (clase 325411, 17 dic 2026). Se revisa
            # como cualquier otra celda: vacía en la base es confidencial; con cifra, ERROR.
            estatus, detalle = clasificar(vp, vb, False, False)
        elif cp == col_ue_p and debe:
            suma = [m["celdas"][cp] if m else None for m in micros]
            if not es_numero(vb):
                estatus, detalle = ERROR, (f"falta la cifra {vp!r} (unidades económicas de «{ESTRATO_0A10}», "
                                           "denominador del motor)")
            elif not es_numero(vp) or not mismo_numero(vp, vb):
                estatus, detalle = ERROR, f"la base dice {vb!r} y la plantilla {vp!r}"
            elif not all(es_numero(x) for x in suma) or not mismo_numero(vp, sum(suma)):
                estatus, detalle = ERROR, (f"{vp!r} no es Hasta 2 + 3 a 5 + De 6 a 10 de la plantilla "
                                           f"({suma})")
            else:
                estatus, detalle = DERIVADA, "Hasta 2 + 3 a 5 + De 6 a 10 (tabulado 37)"
        elif vb is not None:
            estatus, detalle = ERROR, (f"la base trae {vb!r}, pero esa columna se publica por estrato: "
                                       f"en «{ESTRATO_0A10}» es una suma de las micro y no se copia")
        elif es_numero(vp):
            estatus, detalle = SUMA_NO_COPIADA, "se publica por estrato (Hasta 2, 3 a 5, De 6 a 10)"
        else:
            estatus, detalle = clasificar(vp, None, False, rb is None)
        res["celdas"].append({
            "unidad": llave[0], "estrato": llave[1], "variable": encabezado[cb],
            "celda_base": f"{get_column_letter(cb)}{rb['fila']}" if rb else "(renglón no escrito)",
            "celda_plantilla": f"{get_column_letter(cp)}{rp['fila']}",
            "valor_base": vb, "valor_plantilla": vp, "estatus": estatus, "detalle": detalle})
        if estatus == ERROR:
            err(f"{llave[0]}, {llave[1]}, «{encabezado[cb]}»: {detalle} "
                f"(base {get_column_letter(cb)}{rb['fila'] if rb else '—'}, plantilla "
                f"{get_column_letter(cp)}{rp['fila']})")
        elif estatus == FALTANTE:
            avi(f"{llave[0]}, {llave[1]}, «{encabezado[cb]}»: vacía en la base y en la plantilla, "
                f"sin texto que diga por qué (plantilla {get_column_letter(cp)}{rp['fila']})")


def clasificar(vp, vb, sin_ue, renglon_no_escrito):
    """(estatus, detalle) de una celda: vp en la plantilla, vb en la base."""
    if es_numero(vp):
        if es_numero(vb):
            if not mismo_numero(vp, vb):
                return ERROR, f"la base dice {vb!r} y la plantilla {vp!r}"
            if vp == 0:
                return (NO_APLICA, "estrato sin unidades económicas") if sin_ue else (CERO, "")
            return CIFRA, ""
        if vb is None:
            return ERROR, f"falta la cifra {vp!r} de la plantilla"
        return ERROR, f"texto en la base ({vb!r}); la plantilla tiene {vp!r}"
    if vb is not None:
        if es_numero(vb):
            motivo = f"«{vp}»" if vp is not None else "vacía y sin motivo"
            return ERROR, f"la base trae {vb!r} y la plantilla no tiene cifra ({motivo})"
        return ERROR, f"texto en la base ({vb!r}); solo lleva números (regla b)"
    if vp is None:
        return FALTANTE, "vacía en las dos, sin motivo"
    estatus = TEXTOS.get(sin_acentos(vp))
    if estatus is None:
        return ERROR, f"texto desconocido en la plantilla («{vp}»): no se sabe qué estatus tiene"
    nota = "renglón no escrito en la base (regla d); " if renglon_no_escrito else ""
    return estatus, f"{nota}«{ce.norm(vp)}»"


def cerrar(res):
    conteo = {e: 0 for e in ORDEN_ESTATUS}
    for c in res["celdas"]:
        conteo[c["estatus"]] += 1
    res["conteo"] = conteo
    if res["errores"]:
        res["veredicto"] = "NO USAR"
    elif conteo[FALTANTE]:
        res["veredicto"] = "REVISAR"
    else:
        res["veredicto"] = "APROBADA"
    return res


# ------------------------------------------------------------------ reporte
def escribir_reporte(res, ruta):
    wb = Workbook()
    negrita = Font(bold=True)
    color = {"APROBADA": "C6EFCE", "REVISAR": "FFEB9C", "NO USAR": "FFC7CE"}[res["veredicto"]]
    ws = wb.active
    ws.title = "Resumen"
    filas = [
        ("Veredicto", res["veredicto"]),
        ("Revisado", f"{datetime.now():%Y-%m-%d %H:%M}, por revisar_variables_ce.py (EQUIPO WORD)"),
        ("Base", str(res["base"])), ("SHA-256 de la base", res["sha_base"]),
        ("Pestaña de la base", res.get("pestana", "")),
        ("Libro del EQUIPO EXCEL", str(res["libro"])), ("SHA-256 del libro", res["sha_libro"]),
        ("Hoja comparada", res.get("hoja_plantilla", "")),
        ("Celdas revisadas", len(res["celdas"])),
    ] + [(f"  {e}", res["conteo"][e]) for e in ORDEN_ESTATUS] + [
        ("Errores", len(res["errores"])), ("Avisos", len(res["avisos"])),
        ("Cómo se lee", "Cada celda de la base se compara con la misma unidad, estrato y columna de la "
                        "plantilla del libro. Cifra publicada y cero real: el número coincide. Confidencial "
                        "(«No disponible») y solo agregado («Solo a nivel rama», «Solo en 0 a 10», «n.p.»): vacía en "
                        "la base con su motivo en el libro. No aplicable: 0 en un estrato sin unidades "
                        "económicas. Renglón «0 a 10»: lleva las columnas que solo se publican así; "
                        "cifra derivada = sus unidades económicas, comprobadas contra Hasta 2 + 3 a 5 + "
                        "De 6 a 10; suma de las micro = columna que se publica por estrato y no va en la "
                        "base. Faltante: vacía sin motivo (revisión humana). ERROR: la base no se usa."),
    ]
    for f in filas:
        ws.append(list(f))
    ws["B1"].fill = PatternFill("solid", fgColor=color)
    ws["A1"].font = ws["B1"].font = negrita
    ws.column_dimensions["A"].width, ws.column_dimensions["B"].width = 26, 110

    wp = wb.create_sheet("Problemas")
    wp.append(["Tipo", "Detalle"])
    for tipo, lista in (("ERROR", res["errores"]), ("AVISO", res["avisos"]), ("INFORMACIÓN", res["info"])):
        for d in lista:
            wp.append([tipo, d])
    wp.column_dimensions["A"].width, wp.column_dimensions["B"].width = 14, 150

    wc = wb.create_sheet("Celdas")
    wc.append(["Unidad", "Estrato", "Variable", "Celda en la base", "Celda en la plantilla",
               "Valor en la base", "Valor en la plantilla", "Estatus", "Detalle"])
    for c in res["celdas"]:
        wc.append([c["unidad"], c["estrato"], c["variable"], c["celda_base"], c["celda_plantilla"],
                   c["valor_base"], c["valor_plantilla"], c["estatus"], c["detalle"]])
    for h in (wp, wc):
        for celda in h[1]:
            celda.font = negrita
    for letra, ancho in zip("ABCDEFGHI", (14, 22, 50, 18, 20, 16, 20, 24, 60)):
        wc.column_dimensions[letra].width = ancho
    wc.freeze_panes = "A2"
    ruta.parent.mkdir(parents=True, exist_ok=True)
    wb.save(ruta)


def mostrar(res, ruta_reporte):
    con.nota(f"Base:   {res['base']}  (SHA-256 {res['sha_base'][:16]}…)", sangria=3)
    con.nota(f"Libro:  {res['libro']}  (SHA-256 {res['sha_libro'][:16]}…, hoja "
             f"{res.get('hoja_plantilla', '—')})", sangria=3)
    if res["celdas"]:
        con.nota("Celdas revisadas: " + str(len(res["celdas"])) + " — "
                 + "; ".join(f"{e}: {n}" for e, n in res["conteo"].items() if n), sangria=3)
    for e in res["errores"][:15]:
        con.error(e)
    if len(res["errores"]) > 15:
        con.nota(f"… y {len(res['errores']) - 15} errores más (hoja Problemas del reporte)")
    for a in res["avisos"][:10]:
        con.aviso(a)
    if len(res["avisos"]) > 10:
        con.nota(f"… y {len(res['avisos']) - 10} avisos más (hoja Problemas del reporte)")
    con.nota(f"Reporte: {ruta_reporte}", sangria=3)
    v = res["veredicto"]
    texto = {"APROBADA": "BASE APROBADA: una persona puede copiarla a datos/ y correr python3 ejecutar.py.",
             "REVISAR": "BASE POR REVISAR: no hay errores, pero hay celdas vacías sin motivo; alguien debe "
                        "decidir antes de copiarla a datos/.",
             "NO USAR": "BASE NO USAR: tiene errores; no se copia a datos/."}[v]
    {"APROBADA": con.ok, "REVISAR": con.aviso, "NO USAR": con.error}[v](texto)


def main(argv=None):
    ap = argparse.ArgumentParser(description="Revisa la base limpia de variables requeridas contra el libro del EQUIPO EXCEL.")
    ap.add_argument("base", nargs="?", help="Base limpia (por omisión, la más reciente de resultados/base_limpia/)")
    ap.add_argument("libro", nargs="?", help="Libro con la hoja Plantilla_<código> o Plantilla_<clave> (por omisión, el único de documentos/)")
    args = ap.parse_args(argv)

    con.portada("REVISAR LA BASE LIMPIA DE VARIABLES REQUERIDAS")
    ruta_base = Path(args.base) if args.base else base_mas_reciente()
    if ruta_base is None or not ruta_base.is_file():
        con.error("No encontré la base limpia. Pásala como primer argumento o genérala con "
                  "generar_base_limpia.py (queda en resultados/base_limpia/).")
        return 1
    if args.libro:
        ruta_libro = Path(args.libro)
    else:
        libros = buscar_libros()
        if len(libros) != 1:
            con.error("Pasa el libro como segundo argumento: en documentos/ hay "
                      f"{len(libros)} libros con hoja Plantilla_ "
                      + ("(" + ", ".join(str(l.relative_to(AQUI)) for l in libros) + ")" if libros else ""))
            return 1
        ruta_libro = libros[0]
    if not ruta_libro.is_file():
        con.error(f"No existe el libro: {ruta_libro}")
        return 1
    con.paso(f"Revisando {ruta_base.name} contra {ruta_libro.name}")
    res = revisar(ruta_base, ruta_libro)
    ruta_reporte = SALIDA / f"Revision_{ruta_base.stem}.xlsx"
    escribir_reporte(res, ruta_reporte)
    mostrar(res, ruta_reporte)
    return {"APROBADA": 0, "REVISAR": 2, "NO USAR": 1}[res["veredicto"]]


if __name__ == "__main__":
    sys.exit(main())
