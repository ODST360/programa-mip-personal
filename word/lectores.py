#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
word/lectores.py — Módulo del Word (EQUIPO WORD, PLAN_EQUIPO.md sección 3):
lectores de las hojas del Excel MIP, nombres de industria y textos fijos.

Se separó de reporte_mip.py el 22 oct 2026 (tarea W-A, sección 6.3 del plan)
para que el programa principal no siga creciendo con los capítulos nuevos.
NO calcula nada: solo lee celdas (contrato del 28 sep 2026). exportar_csv.py
usa estos mismos lectores a través de reporte_mip.py.

Contenido, en el mismo orden que tenía en reporte_mip.py:
  - constantes de diseño (colores, fuente al pie, niveles SCIAN);
  - utilidades (f1, scian_str, es_num, wrap, hoja_a_filas);
  - lectores: parse_instot, principales_instot, mapa_resto_total, unidades_instot,
    parse_origen, destacados_origen, parse_demandas, parse_clientes, parse_vab,
    parse_comparativos, comparacion_leida, oracion_comparativa, lista_y;
  - nombre de la industria (nombre_limpio, nombre_industria,
    nombre_desde_validacion, nombre_editorial_desde_validacion,
    rector_desde_validacion, sin_codigo, es_bien) y las notas al pie NOTA_*.
"""

import re
import sys
import textwrap
from pathlib import Path

# Mensajes de consola (consola.py, archivo COMPARTIDO en la raíz, un nivel arriba de word/).
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import consola as con  # noqa: E402

# ----------------------------------------------------------------------
# §3 — Constantes de diseño del prompt
# ----------------------------------------------------------------------
# Morado y rosa idénticos a las Chartsheets del Excel (prompt
# prompts/02_Graficas_Excel.md); el reporte debe verse igual que las del Excel.
MORADO = "#7030A0"
ROSA = "#D0ACBB"
GRIS_HDR = "#D9D9D9"
GRIS_BARRA = "#BFBFBF"
AZUL_PORTADA = "17365D"
GRIS_SUB = "444444"
FUENTE_PIE = "Fuente: INEGI. Elaborado con base en la Matriz de Insumo-Producto, 2018."
NIVEL_SCIAN = {2: "Sector", 3: "Subsector", 4: "Rama", 5: "Subrama", 6: "Clase"}
NUMERO_EN_LETRA = {1: "una", 2: "dos", 3: "tres", 4: "cuatro"}

# ----------------------------------------------------------------------
# Utilidades
# ----------------------------------------------------------------------
def f1(x):
    """Formato a un decimal (§10)."""
    return f"{float(x):.1f}"


def scian_str(v):
    """Código SCIAN sin '.0' (§10)."""
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def es_num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def wrap(texto, ancho):
    return textwrap.wrap(str(texto), width=ancho) or [""]


def hoja_a_filas(ws):
    return [list(r) for r in ws.iter_rows(values_only=True)]


# ----------------------------------------------------------------------
# Parsers por hoja (§§5–9). Todos toman el ÚLTIMO bloque de la hoja — el
# mismo que grafican las Chartsheets del Excel: el agregado de industria
# cuando hay 2+ unidades SCIAN, la unidad única si no. No calculan nada.
# ----------------------------------------------------------------------
def _celda_txt(r, j):
    return str(r[j]).strip() if len(r) > j and r[j] is not None else ""


def parse_instot(ws):
    """(titulo_bloque, [(cod, concepto, pct)], resto) del último bloque:
    exactamente las filas de la Chartsheet Gproveedores (Top 10 + Resto).
    Origen: hoja InsTot. Anclaje: fila con col B = "Total" y la siguiente
    que empieza con "Resto de las actividades"; entre ellas col A = código
    SCIAN, col B = concepto, col C = % de los insumos totales sin comercio
    (etapa 1: matriz Total, columna de la industria, base UETONI menos
    comercio 43/46). Título del bloque: col A, dos filas arriba de Total."""
    filas = hoja_a_filas(ws)
    bloques, i_total = [], None
    for i, r in enumerate(filas):
        b = _celda_txt(r, 1)
        if b == "Total":
            i_total = i
        elif b.startswith("Resto de las actividades") and i_total is not None:
            bloques.append((i_total, i))
            i_total = None
    if not bloques:
        return None, [], None
    i_total, i_resto = bloques[-1]
    # layout: título del bloque, encabezados, Total, Top 10, Resto
    titulo = _celda_txt(filas[max(i_total - 2, 0)], 0)
    datos = [(scian_str(r[0]), _celda_txt(r, 1), float(r[2]))
             for r in filas[i_total + 1 : i_resto]
             if _celda_txt(r, 1) and es_num(r[2] if len(r) > 2 else None)]
    v = filas[i_resto][2] if len(filas[i_resto]) > 2 else None
    resto = ("Resto de las actividades", float(v)) if es_num(v) else None
    return titulo, datos, resto


def _filas_tras_resto(ws, col_txt, col_val):
    """{rótulo en minúsculas: valor} de las filas que la etapa 1 escribe justo
    debajo de la ÚLTIMA fila "Resto de las actividades" de la hoja, hasta la
    primera fila vacía (PLAN_EQUIPO.md 5.4). col_txt y col_val cuentan desde 0:
    InsTot rotula en col B y pone el % en col C; Clientes, en col A y col B.
    Celda vacía → None, nunca 0."""
    filas = hoja_a_filas(ws)
    i_resto = None
    for i, r in enumerate(filas):
        if _celda_txt(r, col_txt).startswith("Resto de las actividades"):
            i_resto = i
    if i_resto is None:
        return {}
    out = {}
    for r in filas[i_resto + 1:]:
        if not any(c is not None and str(c).strip() for c in r):
            break
        v = r[col_val] if len(r) > col_val else None
        out[_celda_txt(r, col_txt).lower()] = float(v) if es_num(v) else None
    return out


def principales_instot(ws):
    """Porcentaje que concentran los principales proveedores del último bloque
    de InsTot, tal como lo escribe la etapa 1 (decisión del equipo, 28 sep
    2026: el Word no calcula; antes esta cifra era una suma hecha aquí).
    Origen: hoja InsTot, fila que sigue a "Resto de las actividades" del
    último bloque, con col B que empieza con "Principales proveedores" y el %
    en col C (PLAN_EQUIPO.md, 5.1 y 9.22). None si la etapa 1 aún no la
    escribe: entonces la oración va sin cifra y se avisa."""
    for rotulo, v in _filas_tras_resto(ws, 1, 2).items():
        if rotulo.startswith("principales proveedores"):
            return v
    return None


def mapa_resto_total(ws, col_txt, col_val):
    """(resto, total) del bloque del mapa de encadenamientos, tal como los
    escribe la etapa 1 bajo el último "Resto de las actividades" (PLAN_EQUIPO.md
    5.4, tarea E1): "Mapa: resto desde el séptimo" = 100 menos los seis
    primeros % ya redondeados, y "Mapa: total" = seis primeros + ese resto.
    InsTot: col B y col C (col_txt=1, col_val=2); Clientes: col A y col B
    (0, 1). None en lo que falte: el mapa lo dibuja sin esa cifra y lo avisa."""
    resto = total = None
    for rotulo, v in _filas_tras_resto(ws, col_txt, col_val).items():
        if rotulo.startswith("mapa: resto"):
            resto = v
        elif rotulo.startswith("mapa: total"):
            total = v
    return resto, total


def unidades_instot(ws):
    """Títulos de los bloques por unidad SCIAN de InsTot ("312120 - Elaboración
    de cerveza"), en el orden de la hoja y sin el bloque "Agregado de
    industria": son las unidades que integran la industria y van en la
    columna central del mapa de encadenamientos. Se detectan por su forma
    (código, guion y nombre, sin cifras en la fila), nunca por posición."""
    out = []
    for r in hoja_a_filas(ws):
        a = _celda_txt(r, 0)
        if re.match(r"^\d{2,6}\s*[-–—]\s*\S", a) and not _celda_txt(r, 1) \
                and not (len(r) > 2 and es_num(r[2])):
            out.append(a)
    return out


def parse_origen(ws):
    """[(cod, concepto, total, nac, imp)] del último bloque, empezando por la
    fila "Total ajustado": exactamente las filas de la Chartsheet Gorigen
    (Total ajustado + Top 15). nac/imp pueden ser None (sin desglose).
    Origen: hoja Origen, desde la ÚLTIMA fila cuya col B empieza con "Total
    ajustado" hasta la primera col B vacía: col A código, col B concepto,
    col C total en millones de pesos (no se usa en el Word), col D Nacional %
    y col E Importada % (etapa 1: matrices Doméstica e Importada sobre la
    matriz Total, sin comercio)."""
    filas = hoja_a_filas(ws)
    i_ta = None
    for i, r in enumerate(filas):
        if _celda_txt(r, 1).startswith("Total ajustado"):
            i_ta = i
    if i_ta is None:
        return []
    out = []
    for r in filas[i_ta:]:
        con = _celda_txt(r, 1)
        if not con:
            break
        tot = r[2] if len(r) > 2 else None
        nac = r[3] if len(r) > 3 else None
        imp = r[4] if len(r) > 4 else None
        out.append((scian_str(r[0]), con,
                    float(tot) if es_num(tot) else None,
                    float(nac) if es_num(nac) else None,
                    float(imp) if es_num(imp) else None))
    return out


def destacados_origen(ws):
    """[(cod, concepto, nacional_pct)] de las filas del último bloque de Origen
    que la etapa 1 marca con "Sí" en la columna "Destacado" (PLAN_EQUIPO.md
    5.4, tarea E1), en el orden de la tabla. None si el bloque no trae esa
    columna. La regla de selección (entre los diez primeros, bienes de los
    sectores 11, 21, 22 y 31-33 antes que servicios, de mayor a menor Nacional
    %, nunca 5613 ni filas n.d.) es de la etapa 1 (prompt 01, Origen): el Word
    no elige ni ordena, solo lee las filas marcadas.
    Origen: hoja Origen; la columna se busca por su encabezado en la fila que
    precede a la última "Total ajustado"; Nacional % en col D."""
    filas = hoja_a_filas(ws)
    i_ta = None
    for i, r in enumerate(filas):
        if _celda_txt(r, 1).startswith("Total ajustado"):
            i_ta = i
    if not i_ta:
        return None
    encab = [_celda_txt(filas[i_ta - 1], j).lower() for j in range(len(filas[i_ta - 1]))]
    if "destacado" not in encab:
        return None
    j_dest = encab.index("destacado")
    out = []
    for r in filas[i_ta + 1:]:
        con = _celda_txt(r, 1)
        if not con:
            break
        if _celda_txt(r, j_dest).lower() in ("sí", "si"):
            nac = r[3] if len(r) > 3 else None
            out.append((scian_str(r[0]), con, float(nac) if es_num(nac) else None))
    return out


def _buscar_bloque(filas, patron):
    """Índice de la fila-título de bloque que cumple el patrón regex."""
    for i, r in enumerate(filas):
        c0 = r[0]
        if isinstance(c0, str) and re.search(patron, c0, re.I):
            return i
    return None


def _fila_datos_bloque(filas, i_titulo, columnas):
    """Tras el título de bloque: header + filas de datos. Devuelve dict
    {nombre_col: valor} de la ÚLTIMA fila del bloque, que en la hoja
    Demandas del programa es siempre el agregado de industria."""
    header = [str(c).strip() if c is not None else "" for c in filas[i_titulo + 1]]
    idx = {}
    for nombre in columnas:
        for j, h in enumerate(header):
            if h.lower() == nombre.lower():
                idx[nombre] = j
                break
    fila = None
    for r in filas[i_titulo + 2:]:
        if not _celda_txt(r, 0):
            break
        fila = r
    if fila is None:
        return {}
    out = {}
    for nombre, j in idx.items():
        v = fila[j] if j < len(fila) else None
        out[nombre] = float(v) if es_num(v) else None
    return out


# Consumo del bloque D de Demandas (CP + CG). Nombre en el Word y rótulos del
# Excel que se aceptan, del vigente al más antiguo (decisión 7 de la revisión
# del programa de la tutora, 3 oct 2026).
CONSUMO = "Consumo privado y de gobierno"
ROTULOS_CONSUMO = ("Consumo privado y de gobierno", "Consumo Privado",
                   "Consumo privado + gobierno")


def parse_demandas(ws):
    """(A, B, bloque_usado, total_D) de la hoja Demandas, fila del agregado de
    cada bloque. Etapa 1: fila de la industria en la matriz Doméstica, sin
    ajuste de comercio. OJO con las letras: "A" de este código = bloque A de la
    hoja (sin FBKF ni VarExist, universo DI + consumo + exportaciones; desde el
    23 oct 2026, antes el bloque B) con Demanda intermedia y Demanda final; "B"
    de este código = bloque D de la hoja (base CP + CG + P.6) con Consumo
    Privado y Exportaciones, o el bloque C si el D no existe (entonces no suman
    100 porque faltan FBKF y VarExist). El consumo del Excel es CP + CG: el
    Word la nombra "consumo privado y de gobierno" (decisión del 3 oct 2026,
    PLAN_EQUIPO.md 6.2, W7). Acepta el rótulo nuevo del Excel ("Consumo
    privado y de gobierno", tarea E10) y los anteriores. total_D es la
    columna "Total" del bloque D (Consumo Privado + Exportaciones, PLAN_EQUIPO.md
    5.4): la línea Total del bloque Demanda final del mapa. None si el bloque
    usado no es el D o no trae esa columna."""
    filas = hoja_a_filas(ws)
    # §7A — desde el 23 oct 2026 (revisión de Alejandro, PLAN 9.47 y decisión 6 de W9):
    # bloque A de la hoja, "Sin FBKF ni VarExist — sobre el universo DI + Consumo +
    # Exportaciones", que es el que usan la maqueta VF (16.4 / 83.6 en Calzado) y los
    # CSV de la tutora. Si un Excel viejo no lo trae, el bloque B (con FBKF y
    # VarExist, base UPPB) sigue sirviendo de respaldo.
    iA = _buscar_bloque(filas, r"sin\s+FBKF")
    if iA is None:
        iA = _buscar_bloque(filas, r"con\s+FBKF.*utilizaci[oó]n")
    A = None
    if iA is not None:
        A = _fila_datos_bloque(filas, iA, ["Demanda intermedia", "Demanda final"])
    # §7B: composición simplificada (bloque D del programa) o el comparable.
    # El encabezado del consumo varía por formato y por versión del Excel: el
    # nuevo (E10, 3 oct 2026) y los anteriores; se toma el primero que traiga dato.
    B, bloque_usado, total_D = None, None, None
    for patron, nombre in [
        (r"composici[oó]n\s+simplificada", "D"),
        (r"composici[oó]n\s+interna", "C"),
    ]:
        i = _buscar_bloque(filas, patron)
        if i is not None:
            fila = _fila_datos_bloque(
                filas, i,
                list(ROTULOS_CONSUMO) + ["Exportaciones", "Total"])
            consumo = next((fila[k] for k in ROTULOS_CONSUMO
                            if fila.get(k) is not None), None)
            if consumo is not None and fila.get("Exportaciones") is not None:
                B = {CONSUMO: consumo,
                     "Exportaciones": fila["Exportaciones"]}
                bloque_usado = nombre
                total_D = fila.get("Total") if nombre == "D" else None
                break
    return A, B, bloque_usado, total_D


def composicion_interna_agregado(ws):
    """{"FBKF": x, "VarExist": y} de la fila del agregado en el bloque "C.
    Composición interna de la demanda final" (porcentajes de la demanda final),
    o {} si el bloque no existe. Lo usa la nota de la sección 7 (23 oct 2026,
    propuesta de Alejandro): la composición mostrada (bloque D) deja fuera la
    inversión y la variación de existencias, y cuando la inversión no es 0.0
    tal como viene del Excel, el Word lo dice con las dos cifras de este bloque.
    No calcula nada: regla de redacción contra 0.0, como en 5.4."""
    filas = hoja_a_filas(ws)
    i = _buscar_bloque(filas, r"composici[oó]n\s+interna")
    if i is None:
        return {}
    return _fila_datos_bloque(filas, i, ["FBKF", "VarExist"])


def parse_clientes(ws):
    """(titulo_bloque, [(denominacion, pct)], resto) del último bloque:
    exactamente las filas de la Chartsheet Gclientes (Top 10 + Resto).
    Origen: hoja Clientes. Anclaje: fila con col A que empieza con "DI -
    Demanda intermedia" y la siguiente "Resto de las actividades"; entre
    ellas col A = "código - denominación" y col B = % de la demanda
    intermedia sin comercio (etapa 1: matriz Doméstica, fila de la
    industria, columnas de DI). El título del bloque se lee y no se usa."""
    filas = hoja_a_filas(ws)
    bloques, i_di = [], None
    for i, r in enumerate(filas):
        a = _celda_txt(r, 0)
        if a.startswith("DI - Demanda intermedia"):
            i_di = i
        elif a.startswith("Resto de las actividades") and i_di is not None:
            bloques.append((i_di, i))
            i_di = None
    if not bloques:
        return None, [], None
    i_di, i_resto = bloques[-1]
    titulo = _celda_txt(filas[max(i_di - 2, 0)], 0)
    datos = [(_celda_txt(r, 0), float(r[1]))
             for r in filas[i_di + 1 : i_resto]
             if _celda_txt(r, 0) and es_num(r[1] if len(r) > 1 else None)]
    v = filas[i_resto][1] if len(filas[i_resto]) > 1 else None
    resto = ("Resto de las actividades", float(v)) if es_num(v) else None
    return titulo, datos, resto


def parse_vab(ws):
    """Bloques A (absolutos) y B (porcentajes) de VAB, tomando la ÚLTIMA
    columna con número de cada fila: el agregado de industria.
    Origen: hoja VAB, títulos "A. Valores absolutos" y "B. Porcentajes (sobre
    VBP = Insumos + VAB)"; las filas Insumos, VAB y VBP van de título+2 a
    título+4, clave en col A. Etapa 1: Insumos = UETONI y VAB = B.1bV de la
    matriz Total, en millones de pesos. Al Word solo llegan los porcentajes;
    los absolutos se usan para validar en consola."""
    filas = hoja_a_filas(ws)
    iB = _buscar_bloque(filas, r"^B\..*porcentaje")
    iA = _buscar_bloque(filas, r"^A\..*absolut")
    pct, absol = {}, {}
    def leer(desde, destino):
        if desde is None:
            return
        for r in filas[desde + 2 : desde + 6]:
            den = r[0] if len(r) > 0 else None
            vals = [v for v in r[1:] if es_num(v)]
            if isinstance(den, str) and den.strip() and vals:
                destino[den.strip()] = float(vals[-1])
    leer(iB, pct)
    leer(iA, absol)
    return pct, absol


# ----------------------------------------------------------------------
# Gráficas (§4): matplotlib, sin fuente incrustada (D3)
# ----------------------------------------------------------------------


# ----------------------------------------------------------------------
# Hoja "Comparativos" (PLAN_EQUIPO.md, 5.2) — la produce el EQUIPO EXCEL.
# Bloque A: origen de los insumos (nacional / importado) para la industria y
# cuatro agregados; bloque B: componentes del VBP (insumos / VAB) para los
# mismos cinco conceptos. Si la hoja no existe, las páginas que la usan
# quedan marcadas como pendientes: nunca se inventan cifras.
# ----------------------------------------------------------------------
AGREGADOS = {
    "industrias manufactureras": "las industrias manufactureras",
    "economía nacional": "la economía nacional",
    "economia nacional": "la economía nacional",
    "servicios": "los servicios",
    "comercios": "los comercios",
}


def parse_comparativos(ws):
    """{"A": [(concepto, nac, imp, comparacion)], "B": [(concepto, insumos,
    vab, comparacion)]}.
    Etapa 1 (motores/comparativos.py): los cuatro agregados salen de las
    hojas de nivel Sector de la MIP; la fila de la industria, de sus propios
    cálculos (en A, sin comercio, igual que la hoja Origen).
    Cada bloque: título en col A ("A. ... origen" / "B. ... valor de la
    producción"), fila de encabezados y una fila por concepto hasta la
    primera vacía. Celda vacía → None (el agregado no se pudo calcular).
    `comparacion` es el texto de la columna "Comparación con la industria"
    ("mayor", "menor" o "igual", PLAN_EQUIPO.md 5.4), buscada por su
    encabezado; None si la celda está vacía o el bloque no trae la columna."""
    filas = hoja_a_filas(ws)
    out = {}
    for clave, patron in (("A", r"^A\..*origen"),
                          ("B", r"^B\..*valor\s+de\s+la\s+producci")):
        i = _buscar_bloque(filas, patron)
        if i is None:
            continue
        encab = [_celda_txt(filas[i + 1], j).lower() for j in range(len(filas[i + 1]))] \
            if i + 1 < len(filas) else []
        j_cmp = next((j for j, h in enumerate(encab)
                      if re.match(r"^comparaci[oó]n con la industria", h)), None)
        datos = []
        for r in filas[i + 2:]:
            con = _celda_txt(r, 0)
            if not con:
                break
            v1 = r[1] if len(r) > 1 else None
            v2 = r[2] if len(r) > 2 else None
            cmp_txt = _celda_txt(r, j_cmp).lower() if j_cmp is not None else ""
            datos.append((con, float(v1) if es_num(v1) else None,
                          float(v2) if es_num(v2) else None, cmp_txt or None))
        if datos:
            out[clave] = datos
    return out


def comparacion_leida(filas):
    """(mayores, iguales, menores): los agregados frente a los que la industria
    es mayor, igual o menor, tal como lo escribe la etapa 1 en la columna
    "Comparación con la industria" de Comparativos (PLAN_EQUIPO.md 5.4, tarea
    E1). El Word no compara cifras: solo lee el texto de cada fila de agregado,
    en el orden de la hoja. None si ningún agregado trae esa celda llena
    (la etapa 1 aún no la escribe): la oración se omite y se marca."""
    out = {"mayor": [], "igual": [], "menor": []}
    for con, _v1, _v2, cmp_txt in filas:
        nombre = AGREGADOS.get(con.strip().lower())
        if nombre and cmp_txt in out:
            out[cmp_txt].append(nombre)
    if not any(out.values()):
        return None
    return out["mayor"], out["igual"], out["menor"]


def oracion_comparativa(mayores, iguales, menores, art):
    """Redacción de la comparación leída: "mayor a la que generaron X, igual a
    la de Y y menor a la de Z" (art="a la", sección 4) o con "al" (art="al",
    sección 5). Solo une textos; no decide ninguna relación."""
    partes = []
    for rel, nombres in (("mayor", mayores), ("igual", iguales), ("menor", menores)):
        if nombres:
            enlace = f"{art} que generaron" if not partes else f"{art} de"
            partes.append(f"{rel} {enlace} {lista_y(nombres)}")
    return lista_y(partes)


def lista_y(items):
    """'a, b, c y d' (con "e" si el último empieza con i/hi: 'agua e industria')."""
    items = [str(i) for i in items if i]
    if not items:
        return ""
    if len(items) == 1:
        return items[0]
    ult = items[-1].strip().lower()
    conj = " e " if re.match(r"^(i|hi)(?![aeo])", ult) else " y "
    return ", ".join(items[:-1]) + conj + items[-1]

# ----------------------------------------------------------------------
# Nombre de la industria para la prosa (adaptativo, sin archivos por
# industria): una sola unidad SCIAN → la actividad ("la elaboración de
# cerveza"); agregado → "la industria Calzado" (nombre de la carpeta o del
# archivo de parámetros, limpiado con nombre_limpio).
# ----------------------------------------------------------------------
def nombre_limpio(texto):
    """Quita lo que no es nombre: el número de orden pegado al inicio
    ("4Lavanderías" → "Lavanderías"), los guiones bajos del archivo de
    parámetros ("textil_y_confeccion" → "Textil y confeccion") y las
    mayúsculas pegadas ("TextilConfecc" → "Textil Confecc"). Solo limpia:
    no agrega acentos ni cambia palabras (pendiente 9.8 / P-8)."""
    t = re.sub(r"^\s*\d+[\s._-]*", "", str(texto)).replace("_", " ")
    t = re.sub(r"(?<=[a-záéíóúñ])(?=[A-ZÁÉÍÓÚÑ])", " ", t)
    t = re.sub(r"\s+", " ", t).strip()
    if not t:
        return str(texto).strip()
    return t[0].upper() + t[1:]


def nombre_industria(nombre_act, es_agregado, industria_legible):
    """Nombre ADAPTATIVO de la industria (PLAN_EQUIPO.md 7). Desde W6 (5 oct
    2026) es solo el respaldo cuando Validacion no trae "Nombre editorial":
    una unidad → "la industria de <actividad>"; agregado → "la industria
    <Nombre>" limpiado con nombre_limpio."""
    if not es_agregado and nombre_act:
        return "la industria de " + nombre_act[0].lower() + nombre_act[1:]
    return f"la industria {nombre_limpio(industria_legible)}"


def nombre_desde_validacion(wb):
    """Nombre de la industria tal como lo escribió ejecutar.py en la hoja
    Validacion (fila "Industria"): conserva mayúsculas y acentos de la
    carpeta ("TextilConfecc", "4Lavanderías"), que el nombre del archivo
    pierde. None si no está."""
    if "Validacion" not in wb.sheetnames:
        return None
    for r in wb["Validacion"].iter_rows(values_only=True):
        if r and isinstance(r[0], str) and r[0].strip().lower() == "industria" \
                and len(r) > 1 and isinstance(r[1], str) and r[1].strip():
            return r[1].strip()
    return None


def nombre_editorial_desde_validacion(wb):
    """Nombre editorial de la industria, tal como lo escribe la etapa 1 en la
    hoja Validacion (sección 1, fila "Nombre editorial", columna B) desde el
    catálogo versionado motores/catalogo_industrias.py (EQUIPO EXCEL, tarea
    E8; contrato en PLAN_EQUIPO.md 5.5). Ya trae artículo y preposición
    ("la industria de la cerveza", "los servicios de mensajería y
    paquetería"): el Word lo usa tal cual y no mantiene una segunda tabla.
    None si la hoja, la fila o el texto faltan; entonces el Word recurre al
    nombre adaptativo y lo avisa en consola (decisión 9.8, 3 oct 2026)."""
    if "Validacion" not in wb.sheetnames:
        return None
    for r in wb["Validacion"].iter_rows(values_only=True):
        if r and isinstance(r[0], str) and r[0].strip().lower() == "nombre editorial":
            if len(r) > 1 and isinstance(r[1], str) and r[1].strip():
                return r[1].strip()
            return None
    return None


ROTULOS_RECTOR = {"código rector": "codigo", "codigo rector": "codigo",
                  "nombre rector": "nombre", "nivel rector": "nivel"}


def rector_desde_validacion(wb):
    """Clave SCIAN de la industria, tal como la escribe la etapa 1 en la hoja
    Validacion (sección 1, filas "Código rector", "Nombre rector" y "Nivel
    rector", columna B; motores/mip_por_industria.py, unidad_clave; acuerdo
    del 16 oct 2026 a partir de los CSV de Calzado de la tutora). Devuelve
    {"codigo", "nombre", "nivel"} o None si falta la hoja, alguna fila o el
    código está vacío (industria con varias unidades y sin rector): entonces
    el Word y los CSV van sin clave y lo avisan; nunca se deduce una."""
    if "Validacion" not in wb.sheetnames:
        return None
    clave = {}
    for r in wb["Validacion"].iter_rows(values_only=True):
        if r and isinstance(r[0], str) and r[0].strip().lower() in ROTULOS_RECTOR:
            v = r[1] if len(r) > 1 and r[1] is not None else ""
            clave[ROTULOS_RECTOR[r[0].strip().lower()]] = str(v).strip()
    if not clave.get("codigo") or not clave.get("nombre"):
        return None
    clave.setdefault("nivel", "")
    return clave


def sin_codigo(denominacion):
    """'721111 - Hoteles con otros servicios integrados' → 'hoteles con...'."""
    d = re.sub(r"^\d{2,6}\s*[-–—]\s*", "", denominacion).strip()
    return d[0].lower() + d[1:] if d else d


# Sección 3: qué proveedores se destacan por su contenido nacional. La
# responsable pidió (24 sep 2026) que esa oración hable de los insumos y la
# maquinaria y no del suministro de personal. Desde la tarea W2 (1 oct 2026)
# los elige la etapa 1 y los marca con "Sí" en la columna "Destacado" de
# Origen (ver destacados_origen); el Word solo los lee. Los sectores de bienes
# se usan aquí únicamente para redactar el sujeto de la oración ("Entre los
# bienes utilizados como insumos…" cuando los tres son bienes).
SECTORES_BIENES = ("11", "21", "22", "31", "32", "33")


def es_bien(cod):
    return str(cod)[:2] in SECTORES_BIENES


# Notas al pie fijas de la maqueta (iguales para todas las industrias).
# Origen: copiadas de prompts/referencias/ModeloMaqueta_2.docx; NOTA_DF sin el
# comentario "SUGIERO REPENSAR ESTO" que la maqueta trae al final (9.6).
NOTA_MIP = ("* Las cadenas de valor se identifican en la Matriz de Insumo-Producto "
            "(MIP), las cuales permiten conocer las interacciones económicas entre los "
            "distintos sectores de una economía, muestran cómo la producción de un "
            "sector es utilizada como insumo en otros sectores. Es una herramienta "
            "fundamental para el análisis de la estructura productiva de un país y para "
            "estudiar el impacto de cambios en la demanda o la oferta de un sector en el "
            "resto de la economía. La MIP también se utiliza para calcular indicadores "
            "económicos clave, como el valor agregado, los multiplicadores económicos y "
            "las cadenas de valor. La MIP se actualiza cada cinco años para reflejar los "
            "cambios en la estructura productiva de una economía.")
NOTA_VAB = ("* El valor agregado bruto es el valor que se añade a los bienes o servicios "
            "durante el proceso productivo y se utiliza para pagar las remuneraciones, "
            "las ganancias (excedente bruto de operación) y los impuestos a la "
            "producción (impuestos netos de subsidios).")
NOTA_DI = ("** La demanda intermedia se refiere a aquellos bienes o servicios que se "
           "incorporan a otros procesos de producción, en los cuales experimentan "
           "cambios en su estado, composición, forma o simplemente se integran a otros "
           "bienes o servicios, con el fin de crear un nuevo producto.")
NOTA_DF = ("* La demanda final está integrada por los gastos de las familias, el "
           "gobierno, las exportaciones, la variación de existencias y la formación "
           "bruta de capital fijo.")
