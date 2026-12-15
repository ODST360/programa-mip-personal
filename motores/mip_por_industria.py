# -*- coding: utf-8 -*-
"""
MIP POR INDUSTRIA — implementación del "Prompt Autónomo MIP por Industria"
===========================================================================
Genera, por cada industria definida en el archivo de parámetros, UN Excel
MIP_[Industria]_Resultados.xlsx con seis hojas de datos:
  InsTot | Origen | Demandas | Clientes | VAB | Validacion
más la hoja Comparativos, seis Chartsheets y dos hojas auxiliares ocultas: 15
hojas en el orden de ORDEN_CON_GRAFICAS (prompts/02_Graficas_Excel.md), y la
carpeta graficas/ con los PNG para el Word. Con todas las industrias, ejecutar.py
empaqueta los Excel en ZIP_FINAL_MIP_TODAS_LAS_INDUSTRIAS.zip.

Reemplaza el esquema anterior de productos A-E por clase. Sin Producto E.

REGLAS CLAVE (del prompt del proyecto):
- Parámetros: hoja "Parametros" (o la primera), columnas codigo_scian,
  nombre_completo_ref, nombre_corto. Códigos como texto, sin ".0".
- Agrupación por industria vía nombre_corto (prefijo o nombre común).
- Nivel SCIAN por código: 2 díg. (o 31-33/48-49)=Sector, 3=Subsector,
  4=Rama, 6=Clase -> selecciona las hojas Total/Doméstica/Importada del nivel.
- Ajuste de comercio (sectores 43/46, identificados por código) SOLO en
  InsTot, Origen y Clientes: se resta el comercio positivo del denominador
  y se excluye del ranking. Demandas y VAB usan valores originales.
- Agregado de industria: usa el código rector documentado cuando existe; en
  otro caso suma absolutos y luego calcula %; nunca promedia porcentajes.

DECISIÓN METODOLÓGICA RATIFICADA POR LA RESPONSABLE DEL PROYECTO (ago 2026):
- La hoja Clientes usa la matriz DOMÉSTICA (quién compra la producción
  nacional), con denominador DI doméstica menos comercio positivo. Es la
  metodología validada 46/46 contra la referencia NAQ del proyecto (Hule).
  El prompt dice "Demanda Intermedia" sin fijar matriz; se adopta la validada.

CÓMO SE USA
Este archivo NO se ejecuta solo: lo importa ejecutar.py (python3 ejecutar.py),
que fija ARCHIVO_MIP_COMPLETO y ARCHIVO_PARAMETROS con las rutas de datos/ y
llama a leer_parametros_industrias(), build_industria() y verificar_excel().
Reutiliza el lector de matrices (MIPMatrix) de motores/lector_mip.py.

Insumos: datos/MIP18Completa.xlsx (12 hojas: Total/Doméstica/Importada x
Sector/Subsector/Rama/Clase) y un datos/Parametros*.xlsx.
"""

import posixpath
import re
import sys
import unicodedata
import zipfile
from datetime import datetime
from pathlib import Path
from xml.etree import ElementTree as ET

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.legend import Legend
from openpyxl.chart.text import RichText
from openpyxl.drawing.text import CharacterProperties, Font as FontGrafica, Paragraph, ParagraphProperties
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import column_index_from_string

# ------------------- CONFIG (la fija ejecutar.py antes de llamar al motor) -------------------
ARCHIVO_MIP_COMPLETO = "MIP18Completa.xlsx"
ARCHIVO_PARAMETROS = "Parametros_Industrias.xlsx"

AQUI = Path(__file__).resolve().parent
sys.path.insert(0, str(AQUI))
import lector_mip as base  # MIPMatrix + es_comercio (lector validado de la MIP)
import comparativos as comp        # hoja Comparativos (bloques A y B) y sus tres Chartsheets
import graficas_png as png         # PNG para el Word (02_Graficas_Excel.md, carpeta graficas/)
import catalogo_industrias as catalogo  # metadatos versionados por industria (E8)

# ------------------- formato -------------------
F_N = Font(name="Arial", size=12)
F_B = Font(name="Arial", size=12, bold=True)
FILL_H = PatternFill("solid", start_color="DCE6F1")
# NINGUNA celda lleva "ajustar texto" (pedido de la responsable del proyecto, ago 2026: con el
# ajuste activado los textos se apilaban en varios renglones y se veían raros).
# Lo que no cabe se resuelve con el ancho de la columna, no partiendo el texto:
# ver _anchos_auto.
AL_L = Alignment(horizontal="left", vertical="center")
AL_R = Alignment(horizontal="right", vertical="center")
AL_C = Alignment(horizontal="center", vertical="center")
AL_T = Alignment(horizontal="left", vertical="center")
BORDE_HDR = Border(bottom=Side(style="thin", color="7F7F7F"))
FMT_PCT = "0.0"
FMT_ABS = "#,##0.0"

# --- gráficas (prompts/02_Graficas_Excel.md) ---
COLOR_NACIONAL = "7030A0"      # relleno de barras (Gproveedores, Gclientes y serie Nacional)
COLOR_IMPORTADA = "D0ACBB"     # relleno de la serie Importada en Gorigen
HOJA_DATOS_GORIGEN = "DatosGorigen"   # hoja auxiliar OCULTA con los datos de Gorigen
HOJAS_GRAFICAS = ["Gproveedores", "Gorigen", "Gclientes"]


def _celda(ws, r, c, v, *, bold=False, header=False, num=None, align=None):
    cell = ws.cell(r, c, v)
    cell.font = F_B if (bold or header) else F_N
    if header:
        cell.fill = FILL_H
        cell.alignment = AL_C
        cell.border = BORDE_HDR
    elif align == "r":
        cell.alignment = AL_R
    elif bold or align == "titulo":
        # títulos de hoja/bloque y notas: sin ajuste de texto (se extienden
        # sobre las celdas vacías de al lado en vez de apilarse en renglones)
        cell.alignment = AL_T
    else:
        cell.alignment = AL_L
    if num:
        cell.number_format = num
    return cell


def _anchos(ws, anchos):
    from openpyxl.utils import get_column_letter
    for i, w in enumerate(anchos, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


# Tope de ancho, en caracteres del texto: los nombres SCIAN llegan a 145
# caracteres y una columna así vuelve la hoja imposible de leer e imprimir.
# Con 90 se ve completo el 97% de los nombres; los poquísimos más largos
# quedan cortados en pantalla (el texto completo sigue en la celda).
TOPE_CARACTERES = 90
# La unidad de ancho de columna cuenta caracteres de la fuente por omisión;
# Arial 12 es más ancha, de ahí el factor (y +2 de holgura por los márgenes).
FACTOR_ARIAL12 = 1.15
ANCHO_MINIMO = 12


def _ancho_de(texto):
    return min(round(len(texto) * FACTOR_ARIAL12) + 2,
               round(TOPE_CARACTERES * FACTOR_ARIAL12) + 2)


def _anchos_auto(ws, base):
    """Ancho de cada columna según lo ya escrito en la hoja.

    Sin "ajustar texto" una celda solo se ve completa si puede desbordarse
    sobre celdas vacías, así que cada columna se ensancha hasta el contenido
    más largo que NO puede hacerlo: el que tiene algo escrito a su derecha,
    los números (que si no caben muestran ######) y los encabezados (con
    relleno, que se vería más angosto que su texto). Los títulos y las notas,
    únicos en su renglón, sí se extienden sobre las celdas vacías de al lado
    y por eso no piden ancho. `base` son los anchos mínimos de la hoja."""
    anchos = list(base)
    fusionadas = {c for rango in ws.merged_cells.ranges for c in rango.cells}
    for fila in ws.iter_rows():
        llenas = [c for c in fila if c.value not in (None, "")]
        for i, celda in enumerate(llenas):
            if (celda.row, celda.column) in fusionadas:
                continue          # el texto se reparte entre las celdas combinadas
            if isinstance(celda.value, str):
                if i == len(llenas) - 1 and celda.fill.patternType is None:
                    continue      # texto suelto al final del renglón: se desborda
                texto = celda.value
            elif isinstance(celda.value, float):
                texto = f"{celda.value:,.1f}"
            else:
                texto = str(celda.value)
            col = celda.column - 1
            # una columna fuera de `base` arranca en el mínimo, nunca en 0:
            # con ancho 0 Excel la ocultaría
            anchos += [ANCHO_MINIMO] * (col + 1 - len(anchos))
            anchos[col] = max(anchos[col], _ancho_de(texto))
    _anchos(ws, anchos)


# ------------------- parámetros e industrias -------------------


def limpiar_codigo(x):
    s = str(x).strip()
    if s.endswith(".0"):
        s = s[:-2]
    return s


def nivel_de(cod):
    c = limpiar_codigo(cod)
    if re.match(r"^\d{2}-\d{2}$", c) or len(c) == 2:
        return "Sector"
    return {3: "Subsector", 4: "Rama", 6: "Clase"}.get(len(c))


def leer_parametros_industrias(path):
    """Lee el archivo de parámetros y agrupa por industria (nombre_corto).

    Acepta dos esquemas:
      - Sectores/subsectores/ramas: hoja 'Parametros' con columnas
        codigo_scian, nombre_completo_ref, nombre_corto.
      - Clases SCIAN (lote): hoja 'ClasesObjetivo' con columnas
        codigo_clase, nombre_clase, titulo_clase, nombre_corto.
        Si existe 'titulo_clase' se usa como industria (agrupa todas las
        clases con el mismo título); si no, se infiere del nombre_corto.

    Devuelve dict ordenado {industria: [(codigo, nombre_completo, nombre_corto)]}"""
    wb = load_workbook(path, data_only=True)
    for candidata in ("Parametros", "ClasesObjetivo"):
        if candidata in wb.sheetnames:
            ws = wb[candidata]
            break
    else:
        ws = wb[wb.sheetnames[0]]
    hdr = {}
    for c in range(1, ws.max_column + 1):
        v = str(ws.cell(1, c).value or "").strip().lower()
        if v:
            hdr[v] = c
    col_cod = hdr.get("codigo_scian") or hdr.get("codigo_clase")
    col_nom = hdr.get("nombre_completo_ref") or hdr.get("nombre_clase")
    col_corto = hdr.get("nombre_corto")
    col_titulo = hdr.get("titulo_clase")
    faltan = []
    if col_cod is None:
        faltan.append("codigo_scian|codigo_clase")
    if col_nom is None:
        faltan.append("nombre_completo_ref|nombre_clase")
    if col_corto is None:
        faltan.append("nombre_corto")
    if faltan:
        raise ValueError(f"Al archivo de parámetros le faltan columnas: {faltan}")
    industrias = {}
    for r in range(2, ws.max_row + 1):
        cod = ws.cell(r, col_cod).value
        if cod is None or not str(cod).strip():
            continue
        cod = limpiar_codigo(cod)
        nombre = str(ws.cell(r, col_nom).value or "").strip()
        corto = str(ws.cell(r, col_corto).value or "").strip()
        if not corto:
            corto = f"{nombre}_{cod}"
        if col_titulo is not None:
            titulo = str(ws.cell(r, col_titulo).value or "").strip()
            industria = titulo or corto
        else:
            # regla de agrupación: nombre común; si trae "Prefijo 1234", agrupar por el prefijo
            m = re.match(r"^(.*?)[\s_]+\d{2,6}$", corto)
            industria = (m.group(1) if m else corto).strip()
        industrias.setdefault(industria, []).append((cod, nombre, corto))
    return industrias


# ------------------- matrices por nivel (carga perezosa) -------------------
class ErrorEstructural(RuntimeError):
    """Falla global (faltan hojas completas de un nivel en la MIP): detiene la
    corrida del lote en lugar de tratarse como error de una sola industria."""


_HOJAS_MIP = None
_CACHE = {}


def _sin_acentos(s):
    return "".join(ch for ch in unicodedata.normalize("NFD", s) if not unicodedata.combining(ch)).lower()


def matrices(nivel):
    """(total, domestica, importada) del nivel; carga una sola vez por nivel."""
    global _HOJAS_MIP
    if nivel in _CACHE:
        return _CACHE[nivel]
    if _HOJAS_MIP is None:
        wb = load_workbook(ARCHIVO_MIP_COMPLETO, read_only=True)
        _HOJAS_MIP = wb.sheetnames
        wb.close()
    def hoja(tipo):
        for h in _HOJAS_MIP:
            hn = _sin_acentos(h)
            if tipo in hn and nivel.lower() in hn:
                return h
        return None
    h_t, h_d, h_i = hoja("total"), hoja("domestica"), hoja("importada")
    if not (h_t and h_d and h_i):
        raise ErrorEstructural(f"Faltan hojas de nivel {nivel} en {ARCHIVO_MIP_COMPLETO} "
                               f"(Total={h_t}, Doméstica={h_d}, Importada={h_i})")
    print(f"    cargando matrices nivel {nivel}...")
    trio = (base.MIPMatrix(ARCHIVO_MIP_COMPLETO, hoja=h_t),
            base.MIPMatrix(ARCHIVO_MIP_COMPLETO, hoja=h_d),
            base.MIPMatrix(ARCHIVO_MIP_COMPLETO, hoja=h_i))
    _CACHE[nivel] = trio
    return trio


def filas_va(mat, code):
    """Lee las filas B.1bV (VAB) y P.1 (Producción) de la columna del código.
    Tolera prefijos de formato en las etiquetas (p. ej. '__cB.1bV - ...')."""
    col = mat.column_for(code)
    out = {"VAB": None, "PB": None}
    for r in range(mat.closure_row + 1, len(mat.grid)):
        lbl = base._norm(mat.grid[r][mat.concept_col])
        if not lbl:
            continue
        if "B.1bV" in lbl:
            out["VAB"] = mat._num(r, col)
        elif re.search(r"P\.1\s*-", lbl) and "B.1b" not in lbl:
            out["PB"] = mat._num(r, col)
    return out


def codigo_absorbido(cod, nivel):
    """Un código ausente de la MIP no siempre es un dato faltante.

    La MIP18 no desagrega todas las actividades: hay subsectores publicados en
    UNA sola columna, etiquetada con el primer código del grupo en cada nivel.
    Verificado en autotransporte de carga, donde Subsector 484, Rama 4841 y
    Clase 484111 son la misma columna (insumos 378,485.995; VAB 855,057.105;
    P.1 1,246,249.597). Como en SCIAN el subsector 484 = 4841 + 4842, lo que la
    MIP reporta bajo 4841 ya incluye a 4842.

    Devuelve el código hermano que absorbe a 'cod', o None si de verdad falta.
    """
    c = limpiar_codigo(cod)
    if len(c) < 4:
        return None                      # sector/subsector: no hay hermano mayor
    sub = c[:3]
    try:
        den_sub = matrices("Subsector")[0].denominador(sub)
        tot = matrices(nivel)[0]
    except Exception:
        return None
    if not den_sub:
        return None
    for h in sorted(x for x in tot.col_by_code if x != c and x.startswith(sub)):
        try:
            if abs(tot.denominador(h) - den_sub) < 1e-6:
                return h                 # ese hermano vale el subsector completo
        except Exception:
            continue
    return None


def componentes_df(ag):
    """Mapea los componentes de demanda final por sigla/etiqueta.

    Solo se toman CP, CG, P.51b, P.52 y P.6. Lo demás que el lector trae del
    bloque de demanda final se descarta a propósito (PLAN_EQUIPO 9.22 f):
      - YA0 (discrepancia estadística): partida de cuadre del INEGI, no un
        destino de la producción; vale 0 en las 12 hojas de la MIP 2018
        (comprobado el 2026-10-20). Si algún día no vale 0, el bloque B de
        Demandas deja de cerrar en 100 y verificar_excel lo avisa.
      - P.7 (importaciones): solo existe en las hojas Total; Demandas lee
        la matriz Doméstica.
      - "a Total" de DomésticaRama y DomésticaClase: el lector lo trae como
        componente (9.22 m); ninguna regla de abajo lo toma.
    """
    out = {"CP": 0.0, "CG": 0.0, "P51b": 0.0, "P52": 0.0, "P6": 0.0}
    for sigla, etiqueta, valor in ag["componentes"]:
        s = f"{sigla} {etiqueta}".upper()
        if "P.51B" in s or "FBKF" in s or "FORMACION BRUTA" in _sin_acentos(s).upper():
            out["P51b"] = valor or 0.0
        elif "P.52" in s or "EXISTENCIA" in _sin_acentos(s).upper():
            out["P52"] = valor or 0.0
        elif "P.6" in s and "P.61" not in s and "P.62" not in s:
            out["P6"] = valor or 0.0
        elif re.search(r"\bCP\b", s) or "CONSUMO PRIVADO" in _sin_acentos(s).upper():
            out["CP"] = valor or 0.0
        elif re.search(r"\bCG\b", s) or "GOBIERNO" in _sin_acentos(s).upper():
            out["CG"] = valor or 0.0
    return out


def pct(v, den):
    return round(v / den * 100, 1) if v is not None and den else None

def principales_proveedores(top, n=4):
    """% que concentran los n primeros proveedores del Top (PLAN_EQUIPO 5.1 y 5.4,
    tarea E1). Es la cifra "El X% ... proviene de" de la sección 2 del Word.

    Suma los porcentajes YA REDONDEADOS del Top, igual que el Resto, para que la
    cifra se compruebe sumando la tabla. Todos, si hay menos de n. None (celda
    vacía) si falta algún porcentaje: nunca un 0 inventado.
    Verificado con Cerveza 312120: 29.2 + 16.4 + 16.0 + 6.1 = 67.7 (maqueta).
    Lectura económica: qué tanto se concentran las compras de insumos (sin
    comercio) en pocas actividades proveedoras."""
    primeros = [p for _c, _n, p in top[:n]]
    if not primeros or any(p is None for p in primeros):
        return None
    return round(sum(primeros), 1)


def mapa_resto_y_total(top, n=6):
    """Resto y Total del mapa de encadenamientos (PLAN_EQUIPO 5.4, tarea E1).
    El mapa del Word muestra los n primeros del Top; aquí se calcula lo que
    falta para cerrar el bloque en 100, con los % YA REDONDEADOS (igual que el
    Resto de la tabla): resto = 100 − suma de los n primeros; total = n primeros
    + resto, suma de control que debe dar 100.0. Con n filas o menos, el resto
    del mapa es el Resto de la tabla. (None, None) si falta algún %.
    Verificado con Cerveza 312120: 100 − 74.2 = 25.8 y total 100.0, igual
    que el mapa que hoy dibuja el Word.
    Lectura económica: ninguna nueva; es presentación, para que el bloque del
    mapa cierre en 100 sobre su propia base (de cada 100 pesos de insumos o de
    ventas intermedias)."""
    primeros = [p for _c, _n, p in top[:n]]
    if any(p is None for p in primeros):
        return None, None
    suma = round(sum(primeros), 1)
    resto = round(100 - suma, 1)
    return resto, round(suma + resto, 1)


# Proveedores "Destacado" de la hoja Origen (PLAN_EQUIPO 5.4 y 9.61 c, 25 nov 2026).
# Regla de la maqueta de la matriz de la tutora (24 nov 2026, sección 3: «Destacan por
# ser 100% insumos nacionales: …»): se marcan las actividades del cuadro que se abastecen
# por completo en el país. La etapa 1 las elige y el Word solo lee la columna (contrato
# del 28 sep 2026: el Word no compara celdas). Sustituye a la regla de la tarea E1 (tres
# proveedores, bienes antes que servicios y nunca 5613, pedido de la responsable del 24 sep
# 2026), que no reproduce la maqueta. Si el suministro de personal (5613) se excluye o no
# lo decide la tutora (pregunta D-7); mientras tanto no se excluye.


# Suministro de personal: nunca se marca como «Destacado» (decisión de la tutora del 3 dic
# 2026, pregunta D-7: «Se excluye de la presentación»). Códigos con los que aparece en la MIP
# 2018: la rama 5613 «Servicios de empleo» cuando se trabaja por rama, la subrama 56133 y la
# clase 561330 «Suministro de personal permanente». La exclusión es solo de la presentación:
# la actividad sigue en el cuadro de Origen y en todos los cálculos; solo deja de citarse entre
# las actividades destacadas.
SUMINISTRO_PERSONAL = ("5613", "56133", "561330")


def destacados_origen(top):
    """Índices (dentro de `top`, en el orden de la tabla) de las actividades que llevan
    "Sí" en la columna "Destacado" de Origen: todas las filas del cuadro con código SCIAN
    cuya Nacional % vale 100.0 tal como se escribe en la columna D (ya redondeada a un
    decimal por pct(), así que 100.0 equivale a 99.95 % o más), salvo el suministro de
    personal (SUMINISTRO_PERSONAL). Sin máximo; una lista vacía si ninguna vale 100.0 (el
    Word lo marca como pendiente, pregunta D-2). El Total ajustado y el Resto no están en
    `top`, así que nunca se marcan. Una fila sin Nacional % (n.d.) no se marca.
    Lectura económica: qué insumos de la industria se abastecen por completo en el país."""
    return [k for k, (c, _n, _v, nd, _ni) in enumerate(top)
            if c and nd == 100.0 and str(c).strip() not in SUMINISTRO_PERSONAL]


# ------------------- cálculo por unidad -------------------
def calcular_unidad(cod, nombre, nivel):
    tot, dom, imp = matrices(nivel)
    u = {"cod": cod, "nombre": nombre, "nivel": nivel}

    # --- InsTot (matriz Total; denominador UETONI - comercio proveedor positivo)
    prov = tot.insumos(cod)
    den0 = tot.denominador(cod)
    com_prov_det = [(c, v) for c, _n, v in prov if base.es_comercio(c) and v > 0]
    com_prov = sum(v for _c, v in com_prov_det)
    den_aj = den0 - com_prov
    ranking = sorted([p for p in prov if not (base.es_comercio(p[0]) and p[2] > 0)],
                     key=lambda p: -abs(p[2]))
    top_vals = ranking[:10]
    top10 = [(c, n, pct(v, den_aj)) for c, n, v in top_vals]
    # Resto = 100 - suma de los porcentajes YA REDONDEADOS, igual que Clientes.
    # Es la convención del tutor: en su hoja Clientes de lavanderías el cálculo
    # quedó a la vista (suma 93.6 en una celda y Resto = 100 - 93.6), y su
    # InsTot de lavanderías da 21.4 por lo mismo. Así la columna cierra en 100
    # exacto; el residual desde absolutos daría 21.2 y la dejaría en 99.8.
    u["instot"] = {"den0": den0, "com": com_prov, "com_det": com_prov_det,
                   "den": den_aj, "top": top10,
                   "resto": round(100 - sum(p for _c, _n, p in top10), 1)}

    # --- Origen (Total/Doméstica/Importada; totales sin comercio)
    den_d0, den_i0 = dom.denominador(cod), imp.denominador(cod)
    com_d = sum(v for c, _n, v in dom.insumos(cod) if base.es_comercio(c) and v > 0)
    com_i = sum(v for c, _n, v in imp.insumos(cod) if base.es_comercio(c) and v > 0)
    gen_sc, dom_sc, imp_sc = den_aj, den_d0 - com_d, den_i0 - com_i
    desg_origen = {c: (dom.valor_proveedor(c, cod), imp.valor_proveedor(c, cod))
                   for c, _n, _v in ranking}
    top_origen = []
    for c, n, v in ranking[:10]:
        vd, vi = desg_origen[c]
        top_origen.append((c, n, v, pct(vd, v), pct(vi, v)))
    restantes = ranking[10:]
    desg_resto = [desg_origen[c] for c, _n, _v in restantes]
    resto_completo = all(vd is not None and vi is not None for vd, vi in desg_resto)
    resto_total = sum(v for _c, _n, v in restantes)
    resto_dom = sum(vd for vd, _vi in desg_resto) if resto_completo else None
    resto_imp = sum(vi for _vd, vi in desg_resto) if resto_completo else None
    u["origen"] = {"gen0": den0, "gen": gen_sc, "dom0": den_d0, "dom": dom_sc,
                   "imp0": den_i0, "imp": imp_sc, "com_d": com_d, "com_i": com_i,
                   "nac_pct": pct(dom_sc, gen_sc), "imp_pct": pct(imp_sc, gen_sc),
                   "top": top_origen,
                   "resto": (resto_total, pct(resto_dom, resto_total),
                             pct(resto_imp, resto_total)),
                   "resto_incompleto": bool(restantes) and not resto_completo}
    u["_origen_desglose"] = desg_origen

    # --- Demandas (matriz DOMÉSTICA, valores originales, SIN ajuste de comercio)
    # Validado contra la referencia 03_Demandas: el universo del bloque
    # principal es DI + Consumo + Exportaciones (sin FBKF ni VarExist) de la
    # matriz Doméstica; la columna "UTPB" de la matriz Total es idéntica a PB
    # en esta MIP y NO reproduce la referencia.
    ag_d = dom.agregados_fila(cod)
    comps = componentes_df(ag_d)
    u["dem_abs"] = {"UPPB": ag_d["denom"], "DI": ag_d["di"], **comps}

    # --- Clientes (matriz DOMÉSTICA; DI dom - comercio cliente positivo)
    dem = dom.clientes(cod)
    di_dom = dom.agregados_fila(cod)["di"]
    com_cli_det = [(c, v) for c, _n, v in dem if base.es_comercio(c) and v > 0]
    com_cli = sum(v for _c, v in com_cli_det)
    di_aj = di_dom - com_cli if com_cli > 0 else di_dom
    rank_cli = sorted([p for p in dem if not (base.es_comercio(p[0]) and p[2] > 0)],
                      key=lambda p: -abs(p[2]))
    top_cli = [(c, n, pct(v, di_aj)) for c, n, v in rank_cli[:10]]
    # No rellenar el Top 10 con clientes que redondean a 0.0%: se corta en el
    # último cliente con porcentaje mayor a cero.
    top_cli = [t for t in top_cli if t[2] is not None and t[2] > 0]
    u["clientes"] = {"di0": di_dom, "com": com_cli, "com_det": com_cli_det,
                     "di": di_aj, "top": top_cli,
                     "resto": round(100 - sum(p for _c, _n, p in top_cli), 1)}

    # --- VAB (matriz Total, valores originales)
    # VBP = Insumos + VAB, misma base que el denominador de los porcentajes
    # (convención de la referencia VAB.xlsx del tutor: 5,570.213 + 10,341.773 =
    # 15,911.986 = 100 %). NO se usa la fila P.1 de la MIP (15,939.183 en 8122),
    # que incluye impuestos netos sobre los productos; se guarda aparte para
    # documentarla en Validacion.
    va = filas_va(tot, cod)
    u["vab"] = {"Insumos": den0, "VAB": va["VAB"],
                "VBP": (den0 or 0) + (va["VAB"] or 0)}
    u["pb_mip"] = va["PB"]

    # Valores crudos para el bloque "Agregado de industria" (suma de absolutos)
    u["_prov_tot"] = prov
    u["_prov_dom"] = dom.insumos(cod)
    u["_prov_imp"] = imp.insumos(cod)
    u["_cli_dom"] = dem
    return u


# ------------------- hojas -------------------
def hoja_instot(ws, unidades):
    """Devuelve (fila_inicial, fila_final) del Top 10 + Resto del ÚLTIMO bloque
    (el agregado de industria si hay 2+ unidades), fuente de Gproveedores."""
    _celda(ws, 1, 1, "InsTot — Estructura porcentual de insumos totales (denominador sin comercio)", bold=True)
    r = 3
    rango_graf = None
    for u in unidades:
        _celda(ws, r, 1, f"{u['cod']} - {u['nombre']}" if u.get("cod") else u["nombre"], bold=True); r += 1
        for c, h in enumerate(["Codigo SCIAN", "Concepto", "%"], 1):
            _celda(ws, r, c, h, header=True)
        r += 1
        _celda(ws, r, 2, "Total"); _celda(ws, r, 3, 100.0, num=FMT_PCT, align="r"); r += 1
        r_ini = r
        for c, n, p in u["instot"]["top"]:
            _celda(ws, r, 1, c); _celda(ws, r, 2, n)
            _celda(ws, r, 3, p, num=FMT_PCT, align="r"); r += 1
        _celda(ws, r, 2, "Resto de las actividades")
        _celda(ws, r, 3, u["instot"]["resto"], num=FMT_PCT, align="r")
        rango_graf = (r_ini, r)
        # Fila del contrato 5.1/5.4 (E1): va DESPUÉS de fijar rango_graf, así que
        # Gproveedores no cambia; su rótulo no empieza con "Total" ni "Resto".
        r += 1
        _celda(ws, r, 2, "Principales proveedores (suma de los cuatro primeros)")
        _celda(ws, r, 3, principales_proveedores(u["instot"]["top"]),
               num=FMT_PCT, align="r")
        # Resto y Total del mapa de encadenamientos (5.4): rótulos con "resto" y
        # "total" en minúscula y después de "Mapa:", para que ningún lector los
        # tome por las filas Total o Resto de la tabla.
        resto_m, total_m = mapa_resto_y_total(u["instot"]["top"])
        r += 1
        _celda(ws, r, 2, "Mapa: resto desde el séptimo")
        _celda(ws, r, 3, resto_m, num=FMT_PCT, align="r")
        r += 1
        _celda(ws, r, 2, "Mapa: total")
        _celda(ws, r, 3, total_m, num=FMT_PCT, align="r")
        r += 2
    _anchos_auto(ws, [16, 58, 10])
    return rango_graf


def hoja_origen(ws, unidades):
    """Devuelve [(concepto, nacional_pct, importada_pct), ...] del ÚLTIMO bloque
    (Total ajustado + Top 10 + Resto), datos de la gráfica divergente Gorigen."""
    _celda(ws, 1, 1, "Origen — Composición del origen de los insumos principales (sin comercio)", bold=True)
    r = 3
    datos_graf = None
    for u in unidades:
        _celda(ws, r, 1, f"{u['cod']} - {u['nombre']}" if u.get("cod") else u["nombre"], bold=True); r += 1
        for c, h in enumerate(["Codigo SCIAN", "Concepto", "Total", "Nacional %", "Importada %",
                               "Destacado"], 1):
            _celda(ws, r, c, h, header=True)
        r += 1
        o = u["origen"]
        destacados = destacados_origen(o["top"])
        _celda(ws, r, 2, "Total ajustado (sin comercio)", bold=True)
        _celda(ws, r, 3, o["gen"], num=FMT_ABS, align="r")
        _celda(ws, r, 4, o["nac_pct"], num=FMT_PCT, align="r")
        _celda(ws, r, 5, o["imp_pct"], num=FMT_PCT, align="r"); r += 1
        datos_graf = [("Total ajustado (sin comercio)", o["nac_pct"], o["imp_pct"])]
        for k, (c, n, v, nd, ni) in enumerate(o["top"]):
            _celda(ws, r, 1, c); _celda(ws, r, 2, n)
            _celda(ws, r, 3, v, num=FMT_ABS, align="r")
            _celda(ws, r, 4, nd, num=FMT_PCT, align="r")
            _celda(ws, r, 5, ni, num=FMT_PCT, align="r")
            _celda(ws, r, 6, "Sí" if k in destacados else None); r += 1
            datos_graf.append((n, nd, ni))
        rv, rnd, rni = o["resto"]
        _celda(ws, r, 2, "Resto de las actividades")
        _celda(ws, r, 3, rv, num=FMT_ABS, align="r")
        _celda(ws, r, 4, rnd, num=FMT_PCT, align="r")
        _celda(ws, r, 5, rni, num=FMT_PCT, align="r")
        datos_graf.append(("Resto de las actividades", rnd, rni))
        r += 2
    _anchos_auto(ws, [16, 54, 16, 13, 13, 12])
    return datos_graf


def hoja_demandas(ws, unidades, agregado):
    _celda(ws, 1, 1, "Demandas — Composición de la demanda (matriz Doméstica, valores originales, sin ajuste de comercio)", bold=True)
    filas = unidades + [agregado] if len(unidades) > 1 else unidades

    def bloque(r, titulo, cols, fn):
        _celda(ws, r, 1, titulo, bold=True); r += 1
        for c, h in enumerate(["Unidad SCIAN"] + cols, 1):
            _celda(ws, r, c, h, header=True)
        r += 1
        for u in filas:
            d = u["dem_abs"]
            nombre = u.get("cod") and f"{u['cod']} - {u['nombre']}" or u["nombre"]
            _celda(ws, r, 1, nombre, bold=(u is agregado))
            for c, val in enumerate(fn(d), 2):
                _celda(ws, r, c, val, num=FMT_PCT, align="r", bold=(u is agregado))
            r += 1
        return r + 1

    # Universo del bloque principal (validado contra la referencia 03_Demandas):
    # DI + Consumo + Exportaciones, sin FBKF ni VarExist.
    uni = lambda d: d["DI"] + d["CP"] + d["CG"] + d["P6"]
    df = lambda d: d["CP"] + d["CG"] + d["P51b"] + d["P52"] + d["P6"]
    r = 3
    r = bloque(r, "A. Sin FBKF ni VarExist — sobre el universo DI + Consumo + Exportaciones",
               ["Demanda intermedia", "Demanda final", png.ROTULO_CONSUMO, "Exportaciones"],
               lambda d: [pct(d["DI"], uni(d)), pct(d["CP"] + d["CG"] + d["P6"], uni(d)),
                          pct(d["CP"] + d["CG"], uni(d)), pct(d["P6"], uni(d))])
    r = bloque(r, "B. Con FBKF y VarExist — sobre la utilización de la producción (UPPB)",
               ["Demanda intermedia", "Demanda final", png.ROTULO_CONSUMO, "FBKF", "VarExist", "Exportaciones"],
               lambda d: [pct(d["DI"], d["UPPB"]), pct(df(d), d["UPPB"]), pct(d["CP"] + d["CG"], d["UPPB"]),
                          pct(d["P51b"], d["UPPB"]), pct(d["P52"], d["UPPB"]), pct(d["P6"], d["UPPB"])])
    r = bloque(r, "C. Composición interna de la demanda final (con FBKF y VarExist)",
               [png.ROTULO_CONSUMO, "FBKF", "VarExist", "Exportaciones"],
               lambda d: [pct(d["CP"] + d["CG"], df(d)), pct(d["P51b"], df(d)),
                          pct(d["P52"], df(d)), pct(d["P6"], df(d))])
    def bloque_d(d):
        """Consumo privado y de gobierno, Exportaciones y "Total" (PLAN_EQUIPO 5.4, tarea E1).
        Total = suma de los dos porcentajes YA REDONDEADOS: es la línea Total del
        bloque Demanda final del mapa del Word, que muestra la suma de lo dibujado
        (puede dar 99.9 o 100.1 por redondeo; no se fuerza a 100). Celda vacía si
        falta alguno. Cerveza 312120: 41.7 + 58.3 = 100.0."""
        base_d = d["CP"] + d["CG"] + d["P6"]
        cp, ex = pct(d["CP"] + d["CG"], base_d), pct(d["P6"], base_d)
        total = round(cp + ex, 1) if cp is not None and ex is not None else None
        return [cp, ex, total]

    bloque(r, "D. Composición simplificada de la demanda final (sin FBKF ni VarExist)",
           [png.ROTULO_CONSUMO, "Exportaciones", "Total"], bloque_d)
    _anchos_auto(ws, [44, 22, 22, 22, 22, 22, 22])


def hoja_clientes(ws, unidades):
    """Devuelve (fila_inicial, fila_final) del Top 10 + Resto del ÚLTIMO bloque
    (el agregado de industria si hay 2+ unidades), fuente de Gclientes."""
    _celda(ws, 1, 1, "Clientes — Principales demandantes por Demanda Intermedia "
                     "(matriz Doméstica; DI ajustada sin comercio)", bold=True)
    r = 3
    rango_graf = None
    for u in unidades:
        _celda(ws, r, 1, f"{u['cod']} - {u['nombre']}" if u.get("cod") else u["nombre"], bold=True); r += 1
        for c, h in enumerate(["Denominacion", "%"], 1):
            _celda(ws, r, c, h, header=True)
        r += 1
        _celda(ws, r, 1, "DI - Demanda intermedia ajustada")
        _celda(ws, r, 2, 100.0, num=FMT_PCT, align="r"); r += 1
        r_ini = r
        for c, n, p in u["clientes"]["top"]:
            _celda(ws, r, 1, f"{c} - {n}")
            _celda(ws, r, 2, p, num=FMT_PCT, align="r"); r += 1
        _celda(ws, r, 1, "Resto de las actividades")
        _celda(ws, r, 2, u["clientes"]["resto"], num=FMT_PCT, align="r")
        rango_graf = (r_ini, r)
        # Resto y Total del bloque Clientes del mapa de encadenamientos
        # (PLAN_EQUIPO 5.4, tarea E1): misma regla que InsTot, en las columnas
        # de esta hoja (texto en A, % en B). Van DESPUÉS de fijar rango_graf, así
        # que Gclientes no cambia. Cerveza 312120: 100 − 79.3 = 20.7 y 100.0.
        resto_m, total_m = mapa_resto_y_total(u["clientes"]["top"])
        r += 1
        _celda(ws, r, 1, "Mapa: resto desde el séptimo")
        _celda(ws, r, 2, resto_m, num=FMT_PCT, align="r")
        r += 1
        _celda(ws, r, 1, "Mapa: total")
        _celda(ws, r, 2, total_m, num=FMT_PCT, align="r")
        r += 2
    _anchos_auto(ws, [66, 10])
    return rango_graf


def hoja_vab(ws, unidades, agregado):
    _celda(ws, 1, 1, "VAB — Estructura productiva (valores originales de la MIP)", bold=True)
    _celda(ws, 2, 1, "Nota: VBP = Insumos + VAB y los porcentajes se normalizan sobre esa base "
                     "(convención de la referencia). No se usa la fila P.1 de la MIP, que incluye "
                     "impuestos netos sobre los productos (su valor queda documentado en Validacion).",
           align="titulo")
    cols = unidades + [agregado] if len(unidades) > 1 else unidades
    den_iv = lambda u: (u["vab"]["Insumos"] or 0) + (u["vab"]["VAB"] or 0)
    r = 3
    for titulo, fmt, fn in [
        ("A. Valores absolutos", FMT_ABS, lambda v, u: v),
        ("B. Porcentajes (sobre VBP = Insumos + VAB)", FMT_PCT, lambda v, u: pct(v, den_iv(u))),
    ]:
        _celda(ws, r, 1, titulo, bold=True); r += 1
        _celda(ws, r, 1, "Denominacion", header=True)
        for i, u in enumerate(cols, 2):
            nombre = u.get("cod") and f"{u['cod']} - {u['nombre']}" or u["nombre"]
            _celda(ws, r, i, nombre, header=True)
        r += 1
        for fila in ("Insumos", "VAB", "VBP"):
            _celda(ws, r, 1, fila)
            for i, u in enumerate(cols, 2):
                v = u["vab"][fila]
                _celda(ws, r, i, fn(v, u), num=fmt, align="r", bold=(u is agregado))
            r += 1
        r += 1
    _anchos_auto(ws, [18] + [24] * len(cols))


# ------------------- gráficas (Chartsheets nativas) -------------------
# Reglas de prompts/02_Graficas_Excel.md: cada gráfica vive en una
# Chartsheet nativa (no incrustada en una hoja de datos), sin título, con el
# eje de valores oculto y con etiquetas de valor; textos en Arial 12; barras
# moradas 7030A0 sin borde. Los rangos B7:B17 / B6:B21 del prompt describen su
# maqueta de una unidad; aquí se resuelven dinámicamente porque el layout del
# programa corre los bloques (título + encabezados) y una industria puede
# graficarse por su agregado. El contenido es el que fija el prompt del
# reporte: Top 10 + Resto (InsTot y Clientes) y Total ajustado + Top 15 (Origen).


def _texto_arial12():
    """Propiedades de texto Arial 12 para ejes, etiquetas y leyenda."""
    prop = CharacterProperties(latin=FontGrafica(typeface="Arial"), sz=1200)
    return RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=prop))])


def _barras_base():
    """Barras horizontales: sin título, sin leyenda, eje de valores (las "X")
    oculto y sin rejilla, categorías en Arial 12 con el ranking de mayor
    (arriba) a menor (abajo), etiquetas de valor tomando el formato de celda."""
    ch = BarChart()
    ch.type = "bar"
    ch.title = None
    ch.legend = None
    ch.y_axis.delete = True            # eje de valores oculto (regla del prompt)
    ch.y_axis.majorGridlines = None
    ch.x_axis.delete = False
    ch.x_axis.txPr = _texto_arial12()
    ch.x_axis.scaling.orientation = "maxMin"   # el mayor arriba, como el ranking
    ch.dataLabels = DataLabelList(showVal=True, showSerName=False, showCatName=False, showLegendKey=False, showPercent=False, showBubbleSize=False, numFmt="0.0;0.0")
    ch.dataLabels.txPr = _texto_arial12()
    return ch


def _serie_sin_borde(serie, color):
    serie.graphicalProperties.solidFill = color
    serie.graphicalProperties.line.noFill = True
    serie.invertIfNegative = False


def _chartsheet_tras(wb, nombre, hoja_previa, chart):
    """Crea una Chartsheet nativa con dimensiones explícitas."""
    from openpyxl.drawing.spreadsheet_drawing import AbsoluteAnchor
    from openpyxl.drawing.xdr import XDRPoint2D, XDRPositiveSize2D
    from openpyxl.utils.units import cm_to_EMU

    cs = wb.create_chartsheet(nombre, wb.sheetnames.index(hoja_previa) + 1)
    from openpyxl.worksheet.page import PrintPageSetup, PageMargins

    cs.pageSetup = PrintPageSetup(
        paperSize="9", orientation="landscape", usePrinterDefaults=False
    )
    cs.pageMargins = PageMargins(
        left=0.25, right=0.25, top=0.25, bottom=0.25, header=0, footer=0
    )
    cs.sheetViews.sheetView[0].zoomToFit = True
    cs.sheetViews.sheetView[0].zoomScale = 100
    cs.add_chart(chart)
    # add_chart crea un anclaje sin tamaño; asignarlo después evita gráficas diminutas.
    chart.anchor = AbsoluteAnchor(
        pos=XDRPoint2D(x=0, y=0),
        ext=XDRPositiveSize2D(cx=cm_to_EMU(32), cy=cm_to_EMU(22)),
    )
    return cs



def agregar_graficas(wb, ws_ins, ws_cli, rng_ins, datos_org, rng_cli):
    """Crea Gproveedores, Gorigen y Gclientes. Devuelve las descripciones que
    se documentan en la hoja Validacion. Se grafica el último bloque de cada
    hoja: el agregado de industria cuando hay 2+ unidades, la unidad si no."""
    descripciones = []

    # --- Gproveedores: barras del Top 10 + Resto de InsTot (columnas B y C)
    r0, r1 = rng_ins
    ch = _barras_base()
    ch.add_data(Reference(ws_ins, min_col=3, min_row=r0, max_row=r1), titles_from_data=False)
    ch.set_categories(Reference(ws_ins, min_col=2, min_row=r0, max_row=r1))
    _serie_sin_borde(ch.series[0], COLOR_NACIONAL)
    _chartsheet_tras(wb, "Gproveedores", "InsTot", ch)
    descripciones.append(f"Gproveedores <- InsTot!B{r0}:C{r1} (Top 10 + Resto)")

    # --- Gorigen: divergente Nacional/Importada desde la hoja auxiliar oculta.
    # La hoja Origen NO se toca: la auxiliar copia las categorías, guarda
    # Nacional multiplicada por -1 (barras hacia la izquierda) e Importada en
    # positivo (hacia la derecha); el formato "0.0;0.0" muestra las etiquetas
    # de la serie Nacional sin el signo.
    aux = wb.create_sheet(HOJA_DATOS_GORIGEN)
    aux.sheet_state = "hidden"
    aux.cell(1, 1, "Concepto"); aux.cell(1, 2, "Nacional"); aux.cell(1, 3, "Importada")
    for i, (concepto, nac, imp) in enumerate(datos_org, 2):
        aux.cell(i, 1, concepto)
        aux.cell(i, 2, -nac if nac is not None else None).number_format = "0.0;0.0"
        aux.cell(i, 3, imp).number_format = "0.0"
    fin = len(datos_org) + 1
    ch = _barras_base()
    ch.add_data(Reference(aux, min_col=2, max_col=3, min_row=1, max_row=fin), titles_from_data=True)
    ch.set_categories(Reference(aux, min_col=1, min_row=2, max_row=fin))
    ch.overlap = 100                    # superposición 100 % (regla del prompt)
    ch.gapWidth = 30                    # ancho del intervalo 30 %
    ch.x_axis.tickLblPos = "low"        # categorías al lado izquierdo de la gráfica
    _serie_sin_borde(ch.series[0], COLOR_NACIONAL)
    _serie_sin_borde(ch.series[1], COLOR_IMPORTADA)
    ch.legend = Legend()
    ch.legend.position = "b"
    ch.legend.overlay = False           # la leyenda no se encima sobre las barras
    ch.legend.layout = None             # sin layout manual: Excel reserva el espacio
    ch.legend.txPr = _texto_arial12()
    _chartsheet_tras(wb, "Gorigen", "Origen", ch)
    descripciones.append(f"Gorigen <- {HOJA_DATOS_GORIGEN} (oculta; copia de Origen: "
                         f"Total ajustado + Top 10 + Resto, Nacional x -1)")

    # --- Gclientes: barras del Top 10 + Resto de Clientes (columnas A y B)
    r0, r1 = rng_cli
    ch = _barras_base()
    ch.add_data(Reference(ws_cli, min_col=2, min_row=r0, max_row=r1), titles_from_data=False)
    ch.set_categories(Reference(ws_cli, min_col=1, min_row=r0, max_row=r1))
    _serie_sin_borde(ch.series[0], COLOR_NACIONAL)
    _chartsheet_tras(wb, "Gclientes", "Clientes", ch)
    descripciones.append(f"Gclientes <- Clientes!A{r0}:B{r1} (Top 10 + Resto)")
    return descripciones


def unidad_clave(unidades, unidad_rector=None):
    """Unidad SCIAN que identifica a la industria ante el lector (clave para los
    títulos de los CSV y del Word; acuerdo Lázaro–Alejandro del 16 oct 2026, a
    partir de los CSV de Calzado de la tutora, que encabezan cada tabla con
    "3162 - Fabricación de calzado"). Es el código rector documentado en el
    catálogo (E7) o, con una sola unidad SCIAN, esa unidad: es la que
    representa a la industria en la MIP y la que se grafica (prompt 02). Con
    dos o más unidades y sin rector no hay clave: devuelve None y Validacion
    lo avisa; nunca se elige una por cuenta del programa."""
    if unidad_rector:
        return unidad_rector
    if len(unidades) == 1:
        return unidades[0]
    return None


def hoja_validacion(ws, industria, unidades, agregado, errores, graficas=(),
                    comparativos_abs=None, nombre_editorial="",
                    aviso_catalogo=None, unidad_rector=None):
    """Hoja Validacion rediseñada (pedido de la responsable del proyecto, ago 2026): solo lo
    que un lector necesita para confiar en los números y reproducirlos.
    Cuatro secciones: qué se corrió, cómo se calculó, el ajuste de comercio
    con cifras, y gráficas/avisos. Fuera la jerga interna del desarrollo."""
    _celda(ws, 1, 1, f"Validacion — {industria}", bold=True)
    _celda(ws, 2, 1, "Cómo se generaron estos resultados y cómo comprobarlos.", align="titulo")
    r = 4

    def linea(k, v=""):
        nonlocal r
        _celda(ws, r, 1, k)
        # el valor se extiende sobre las celdas vacías de al lado (sin ajuste)
        _celda(ws, r, 2, str(v), align="titulo")
        r += 1

    def seccion(titulo):
        nonlocal r
        _celda(ws, r, 1, titulo, bold=True)
        r += 1

    # ---- 1. Qué se corrió -------------------------------------------------
    seccion("1. Qué se corrió")
    unidades_mip = unidades + ([unidad_rector] if unidad_rector else [])
    linea("Fecha de generación", f"{datetime.now():%Y-%m-%d %H:%M}")
    linea("Industria", industria)
    linea("Nombre editorial", nombre_editorial or "")
    # Clave SCIAN de la industria (16 oct 2026): tres filas con rótulo EXACTO
    # que el EQUIPO WORD busca por texto (reporte_mip.py y exportar_csv.py)
    # para encabezar las tablas como lo hace la tutora: "3162 - Fabricación
    # de calzado". Origen: unidad_clave (código rector del catálogo o la única
    # unidad); el nombre es el que publica la MIP para ese código, salvo que el catálogo
    # declare otro (campo "nombre", 15 dic 2026; aviso en la sección 4). Vacías, con
    # AVISO en la sección 4, si no hay clave: no se inventa (PLAN_EQUIPO 5.5).
    clave = unidad_clave(unidades, unidad_rector) if unidades else None
    linea("Código rector", clave["cod"] if clave else "")
    linea("Nombre rector", clave["nombre"] if clave else "")
    linea("Nivel rector", clave["nivel"] if clave else "")
    linea("Archivo MIP utilizado", Path(ARCHIVO_MIP_COMPLETO).name)
    linea("Unidad monetaria", "Millones de pesos a precios básicos, 2018")
    if unidades:
        codigos_txt = ", ".join(u["cod"] for u in unidades)
        codigos_txt += f" — desglose ({', '.join(sorted({u['nivel'] for u in unidades}))})"
        if unidad_rector:
            codigos_txt += (f"; rector: {unidad_rector['cod']} — "
                            f"{unidad_rector['nivel']}")
    else:
        codigos_txt = "ninguno (ver avisos y errores en la sección 4)"
    linea("Codigos SCIAN procesados y nivel", codigos_txt)
    linea("Hojas de la MIP consultadas",
          (", ".join(f"Total{n} / Doméstica{n} / Importada{n}"
                     for n in sorted({u["nivel"] for u in unidades_mip})) or "ninguna")
          + ("; además TotalSector / DomésticaSector / ImportadaSector para los cuatro "
             "agregados de Comparativos (manufactureras, economía nacional, servicios y "
             "comercios)" if comparativos_abs else ""))
    if not str(ARCHIVO_PARAMETROS).startswith("(no aplica"):
        linea("Archivo de parámetros", Path(ARCHIVO_PARAMETROS).name)
    else:
        linea("Unidades SCIAN tomadas de", str(ARCHIVO_PARAMETROS)[11:].strip(": )").strip())
    r += 1

    # ---- 2. Cómo se calculó ----------------------------------------------
    seccion("2. Cómo se calculó — decisiones metodológicas ratificadas por la responsable del proyecto")
    linea("InsTot y Origen", "Porcentajes sobre los insumos totales SIN comercio: al total se le "
          "resta el comercio con valor positivo (sectores SCIAN 43 y 46) y esos códigos se "
          "excluyen del ranking de proveedores.")
    linea("Fuente MIP — InsTot y Origen",
      "Insumos totales: fila de cierre UETONI en matriz Total; origen nacional: UON en matriz Doméstica; "
      "origen importado: UOIET en matriz Importada. Se usa la columna SCIAN de cada unidad; "
      "el agregado usa directamente el código rector documentado cuando existe.")
    linea("Clientes", "Matriz DOMÉSTICA (a quién le vende la producción nacional). Denominador: "
          "demanda intermedia doméstica menos el comercio positivo.")
    linea("Fuente MIP — Clientes",
      "Fila SCIAN de cada unidad en la matriz Doméstica; los clientes se leen de las columnas SCIAN "
      "del bloque de demanda intermedia. El denominador parte de DI y se ajusta restando comercio positivo; "
      "el agregado usa directamente el código rector documentado cuando existe.")
    linea("Demandas", "Matriz DOMÉSTICA con valores originales; el ajuste de comercio no aplica "
          "en esta hoja. 'Consumo privado y de gobierno' = CP + CG: consumo final de los hogares "
          "y del gobierno (rótulo del 3 oct 2026; antes 'Consumo Privado', que no decía que "
          "incluye al gobierno).")
    linea("Fuente MIP — Demandas",
      "Fila SCIAN de cada unidad en la matriz Doméstica: UPPB como denominador y, de esa misma fila, "
      "DI, CP, CG, P.51b, P.52 y P.6 para construir los bloques de demanda; "
      "el agregado usa directamente el código rector documentado cuando existe.")
    pb_txt = ", ".join(f"{u['cod']} = {u['pb_mip']:,.3f}" for u in unidades_mip
                       if u.get("pb_mip") is not None)
    linea("VAB", "Porcentajes sobre VBP = Insumos + VAB; el ajuste de comercio no aplica. "
          "NO se usa la fila P.1 de la MIP porque incluye impuestos netos sobre los productos"
          + (f" (P.1 de referencia: {pb_txt})." if pb_txt else "."))
    linea("Fuente MIP — VAB",
      "Columna SCIAN de cada unidad en la matriz Total: UETONI para Insumos y fila B.1bV para VAB. "
      "VBP se obtiene como Insumos + VAB; la fila P.1 se conserva solo como referencia informativa. "
      "El agregado usa directamente el código rector documentado cuando existe.")
    linea("Comparativos — bloque A (origen de los insumos)",
          "Porcentajes sobre los insumos totales. Los cuatro referentes usan los "
          "valores ORIGINALES de la MIP (Doméstica e Importada sobre el Total); la "
          "industria usa los insumos AJUSTADOS sin comercio, los mismos de la hoja "
          "Origen. Para la industria se usa directamente el código rector documentado "
          "cuando existe; en otro caso se suman los valores absolutos de sus unidades "
          "y el porcentaje se calcula al final. Método ratificado por la tutora; su justificación "
          "económica está pendiente con la responsable del proyecto (PLAN_EQUIPO "
          "9.22 i). Con él, la industria de cerveza reprodujo 5 de 5 filas de la "
          "maqueta (sep 2026). Cifras de esta corrida en la sección 3b.")
    linea("Comparativos — bloque B (componentes del VBP)",
          "Porcentajes sobre VBP = Insumos + VAB con valores ORIGINALES de la matriz "
          "Total (UETONI para Insumos y fila B.1bV para VAB), sin ajuste de comercio, "
          "en las cinco filas: el mismo criterio que la hoja VAB. Para la industria se "
          "usa directamente el código rector documentado cuando existe; en otro caso se "
          "suman los valores absolutos de sus unidades y el porcentaje se calcula al final. Si falta un "
          "código de un grupo, la fila queda vacía (nunca una suma parcial).")
    linea("Comparativos — agrupaciones SCIAN", comp.DOC_AGRUPACIONES)
    linea("Redondeo", "Un decimal. 'Resto de las actividades' = 100 menos la suma de los "
          "porcentajes ya redondeados, para que cada bloque cierre en 100.0 exacto.")
    linea("InsTot — Principales proveedores",
          "Fila bajo 'Resto de las actividades' de cada bloque: suma de los cuatro primeros "
          "porcentajes del Top tal como están redondeados en la tabla (todos, si hay menos de "
          "cuatro). Se suman los redondeados, igual que el Resto, para que la cifra se compruebe "
          "sumando la tabla. Mide qué tanto se concentran las compras de insumos en pocas "
          "actividades proveedoras.")
    linea("InsTot — Mapa: resto y total",
          "Dos filas bajo 'Principales proveedores' de cada bloque, para el mapa de "
          "encadenamientos del Word, que muestra solo los seis primeros proveedores: 'Mapa: "
          "resto desde el séptimo' = 100 menos la suma de los seis primeros porcentajes ya "
          "redondeados; 'Mapa: total' = seis primeros + ese resto (suma de control, 100.0). "
          "No es una cifra económica nueva: hace que el bloque del mapa cierre en 100.")
    linea("Clientes — Mapa: resto y total",
          "Dos filas bajo 'Resto de las actividades' de cada bloque (texto en la columna A, % "
          "en la B), con la misma regla que InsTot: 'Mapa: resto desde el séptimo' = 100 menos "
          "la suma de los seis primeros clientes ya redondeados; 'Mapa: total' = seis primeros "
          "+ ese resto (100.0). Si hay seis clientes o menos, el resto del mapa es el Resto de "
          "la tabla. Es presentación del mapa, no una cifra económica nueva.")
    linea("Demandas — columna Total del bloque D",
          "Consumo privado y de gobierno + Exportaciones del bloque D, sumando los porcentajes ya "
          "redondeados: es la línea Total del bloque Demanda final del mapa de "
          "encadenamientos. Puede dar 99.9 o 100.1 por redondeo y no se corrige: muestra "
          "la suma real de lo que se dibuja.")
    linea("Comparativos — columna Comparación con la industria",
          "Columna D de los bloques A y B: en cada fila de agregado, 'mayor', 'menor' o "
          "'igual' según si la industria es mayor, menor o igual que ese agregado (A: Insumos "
          "nacionales; B: Valor agregado bruto), comparando los valores a un decimal tal como "
          "están escritos. La fila de la industria y las filas sin valor quedan vacías.")
    linea("Origen — columna Destacado",
          "'Sí' en cada actividad del cuadro de cada bloque (filas con código; no el Total "
          "ajustado ni el Resto) cuya Nacional % vale 100.0 tal como está escrita, en el orden "
          "de la tabla y sin máximo; ninguna si ninguna vale 100.0. Regla de la maqueta de la "
          "matriz de la tutora (24 nov 2026): muestra qué insumos se abastecen por completo "
          "en el país. Nunca se marca el suministro de personal (5613, 56133 y 561330): la "
          "tutora decidió excluirlo el 3 dic 2026 (pregunta D-7).")
    linea("Origen — Top 10 y Resto",
          "Después de los diez proveedores principales se escribe 'Resto de las actividades'. "
          "Su Total es la suma de los montos de todos los proveedores restantes; Nacional % e "
          "Importada % se calculan después de sumar sus montos domésticos e importados. No se "
          "suman porcentajes de proveedores distintos.")
    r += 1

    # ---- 3. Ajuste de comercio, con números -------------------------------
    seccion("3. Ajuste de comercio, con números")
    _celda(ws, r, 1, "Con estas cifras se reproducen a mano los porcentajes: cada % de InsTot y "
                     "Origen se calcula sobre los insumos ajustados; cada % de Clientes, sobre la "
                     "demanda intermedia ajustada.", align="titulo"); r += 2
    # encabezado en dos filas: grupos combinados arriba, columnas abajo
    for c0, c1, titulo in [(2, 6, "Insumos totales — InsTot y Origen (matriz Total)"),
                           (7, 9, "Demanda intermedia — Clientes (matriz Doméstica)")]:
        for c in range(c0, c1 + 1):
            _celda(ws, r, c, titulo if c == c0 else "", header=True)
        ws.merge_cells(start_row=r, start_column=c0, end_row=r, end_column=c1)
    _celda(ws, r, 1, "Codigo SCIAN", header=True)
    ws.merge_cells(start_row=r, start_column=1, end_row=r + 1, end_column=1)
    r += 1
    for c, h in enumerate(["", "Originales", "Comercio restado", "Ajustados",
                           "Nacionales*", "Importados*",
                           "Original", "Comercio restado", "Ajustada"], 1):
        if h:
            _celda(ws, r, c, h, header=True)
    r += 1
    for u in unidades:
        vals = [u["instot"]["den0"], u["instot"]["com"], u["instot"]["den"],
                u["origen"]["dom"], u["origen"]["imp"],
                u["clientes"]["di0"], u["clientes"]["com"], u["clientes"]["di"]]
        _celda(ws, r, 1, u["cod"])
        for c, v in enumerate(vals, 2):
            _celda(ws, r, c, round(v, 3) if isinstance(v, float) else v,
                   num=FMT_ABS, align="r")
        r += 1
    if not unidades:
        _celda(ws, r, 1, "(sin unidades procesadas: ver la sección 4)"); r += 1
    # Fila del agregado solo con 2+ unidades: con una sola repetiría sus cifras
    # (Cerveza), y sin unidades no hay nada que sumar.
    if len(unidades) > 1:
        if unidad_rector:
            vals = [unidad_rector["instot"]["den0"], unidad_rector["instot"]["com"],
                    unidad_rector["instot"]["den"], unidad_rector["origen"]["dom"],
                    unidad_rector["origen"]["imp"], unidad_rector["clientes"]["di0"],
                    unidad_rector["clientes"]["com"], unidad_rector["clientes"]["di"]]
        else:
            vals = [
                sum(u["instot"]["den0"] for u in unidades),
                sum(u["instot"]["com"] for u in unidades),
                sum(u["instot"]["den"] for u in unidades),
                sum(u["origen"]["dom"] for u in unidades),
                sum(u["origen"]["imp"] for u in unidades),
                sum(u["clientes"]["di0"] for u in unidades),
                sum(u["clientes"]["com"] for u in unidades),
                sum(u["clientes"]["di"] for u in unidades),
            ]
        _celda(ws, r, 1, "Agregado de industria", bold=True)
        for c, v in enumerate(vals, 2):
            _celda(ws, r, c, round(v, 3), num=FMT_ABS, align="r", bold=True)
        r += 1
    _celda(ws, r, 1, "* Nacionales + Importados = Ajustados: son los numeradores de los "
                     "porcentajes de la hoja Origen.", align="titulo"); r += 2
    for u in unidades_mip:
        det_p = "; ".join(f"{c} = {v:,.1f}" for c, v in u["instot"]["com_det"]) \
                or "ninguno (sin comercio positivo)"
        det_c = "; ".join(f"{c} = {v:,.1f}" for c, v in u["clientes"]["com_det"]) \
                or "ninguno (sin comercio positivo)"
        linea(f"{u['cod']} — comercio restado a proveedores", det_p)
        linea(f"{u['cod']} — comercio restado a clientes", det_c)
    r += 1

    # ---- 3b. Comparativos con números -------------------------------------
    # Las cifras de las que salen los porcentajes de Comparativos, para comprobarlos
    # a mano: Nacional % = Nacionales / Insumos (A); VAB % = VAB / VBP (B).
    if comparativos_abs:
        seccion("3b. Comparativos con números (millones de pesos a precios básicos, 2018)")
        _celda(ws, r, 1, "Bloque A: insumos de origen nacional e importado sobre los insumos "
                         "totales. Bloque B: insumos y VAB sobre VBP = Insumos + VAB. La fila "
                         "de la industria usa en A sus insumos SIN comercio (los de la hoja "
                         "Origen) y en B sus insumos originales (los de la hoja VAB): por eso "
                         "su total de insumos no es el mismo en A y en B.", align="titulo")
        r += 2
        for c, h in enumerate(["Concepto", "A: Insumos totales", "A: Nacionales",
                               "A: Importados", "B: Insumos totales", "B: VAB",
                               "B: VBP", "Códigos SCIAN sumados"], 1):
            _celda(ws, r, c, h, header=True)
        r += 1
        fijos = ["Industrias manufactureras", "Economía nacional", "Servicios", "Comercios"]
        industria_fila = [k for k in comparativos_abs if k not in fijos]
        for concepto in fijos[:2] + industria_fila + fijos[2:]:
            datos = comparativos_abs.get(concepto, {})
            a_vals = datos.get("A", (None, None, None))
            b_vals = datos.get("B", (None, None))
            b_vbp = (b_vals[0] + b_vals[1]) if None not in b_vals else None
            # El rótulo lleva el prefijo para que ninguna fila de esta tabla empiece
            # con "Industria" en la columna A (esa etiqueta ya la usa la sección 1).
            _celda(ws, r, 1, f"Comparativos — {concepto}")
            for c, v in enumerate(list(a_vals) + list(b_vals) + [b_vbp], 2):
                _celda(ws, r, c, round(v, 3) if isinstance(v, float) else v,
                       num=FMT_ABS, align="r")
            _celda(ws, r, 8, ", ".join(datos.get("codigos", [])) or
                   "no calculable (ver avisos)")
            r += 1
        r += 1

    # ---- 4. Gráficas y avisos ---------------------------------------------
    seccion("4. Gráficas y avisos")
    for g in graficas:
        nombre, _, fuente = g.partition(" <- ")
        linea(f"Gráfica {nombre}", fuente)
    # PNG temporales (C9; PLAN_EQUIPO 5.3, acuerdo del 20 oct 2026): los .png de
    # esta lista son de trabajo, no entregables. Dos filas aparte para no cambiar
    # los rótulos "Gráfica …" ni ninguna fila que el Word lea por texto.
    if any(g.partition(" <- ")[0].endswith(".png") for g in graficas):
        linea("PNG para el Word",
              "Temporales: cada corrida los dibuja en la carpeta graficas/, junto a "
              "este Excel, y no entran al PAQUETE ZIP.")
        linea("PNG después del Word",
              "El paso 2 (reporte_mip.py) los pega en el Word y borra graficas/ al "
              "guardarlo con todas sus gráficas; si la carpeta ya no existe, la vuelve "
              "a dibujar desde este Excel con las mismas funciones de motores/.")
    if graficas:
        if unidad_rector:
            bloque_graficado = (f"Agregado de industria (código rector "
                                f"{unidad_rector['cod']}, nivel {unidad_rector['nivel']})")
        else:
            bloque_graficado = ("Agregado de industria (suma de sus unidades SCIAN)"
                                if len(unidades) > 1 else "Unidad única de la industria")
        linea("Bloque graficado", bloque_graficado)
    for e in errores:
        # Los AVISO documentan cobertura o una decisión (código incluido en otra
        # columna de la MIP, Resto de Origen sin desglose, industria sin código
        # rector: PLAN_EQUIPO 9.42), no fallas; se etiquetan distinto para que no se
        # lean como errores, y ejecutar.py los cuenta como avisos.
        es_aviso = str(e).startswith("AVISO:")
        linea("AVISO" if es_aviso else "ERROR/ADVERTENCIA",
              str(e)[6:].strip() if es_aviso else e)
    if aviso_catalogo:
        linea("AVISO DE CATALOGO", aviso_catalogo)
    if not errores and not aviso_catalogo:
        linea("Errores o advertencias", "Ninguno")
    _anchos_auto(ws, [42] + [20] * 8)


# ------------------- industria completa -------------------
def safe_name(s):
    s = _sin_acentos(s)
    return re.sub(r"[^A-Za-z0-9]+", "_", s).strip("_") or "industria"


def agregado_bloques(unidades):
    """Pseudo-unidad 'Agregado de industria' para InsTot, Origen y Clientes:
    suma los valores ABSOLUTOS de las unidades y calcula los % al final
    (nunca promedia porcentajes). Mismas reglas de comercio que por unidad."""
    def suma(listas):
        vals, nombres = {}, {}
        for lst in listas:
            for c, n, v in lst:
                vals[c] = vals.get(c, 0.0) + v
                nombres.setdefault(c, n)
        return vals, nombres

    # InsTot: proveedores agregados (matriz Total), denominador = suma de ajustados
    vals, nombres = suma([u["_prov_tot"] for u in unidades])
    den = sum(u["instot"]["den"] for u in unidades)
    ranking = sorted([(c, nombres[c], v) for c, v in vals.items()
                      if not (base.es_comercio(c) and v > 0)], key=lambda p: -abs(p[2]))
    top_vals = ranking[:10]
    top_agg = [(c, n, pct(v, den)) for c, n, v in top_vals]
    instot = {"den0": sum(u["instot"]["den0"] for u in unidades),
              "com": sum(u["instot"]["com"] for u in unidades), "com_det": [],
              "den": den, "top": top_agg,
              "resto": round(100 - sum(p for _c, _n, p in top_agg), 1)}

    # Origen: totales ajustados sumados; Nacional/Importada por proveedor agregado.
    # Para cada proveedor solo se exige desglose en las unidades donde su Total es
    # distinto de cero; así un cero real no se confunde con información faltante.
    total_por_unidad = [{c: v for c, _n, v in u["_prov_tot"]} for u in unidades]

    def desglose_agregado(cod_prov):
        dom_vals, imp_vals = [], []
        for u, tot_u in zip(unidades, total_por_unidad):
            if tot_u.get(cod_prov, 0.0) == 0:
                continue
            desg = u["_origen_desglose"].get(cod_prov)
            if desg is None or desg[0] is None or desg[1] is None:
                return None, None
            dom_vals.append(desg[0])
            imp_vals.append(desg[1])
        return sum(dom_vals), sum(imp_vals)

    gen = sum(u["origen"]["gen"] for u in unidades)
    dom_t = sum(u["origen"]["dom"] for u in unidades)
    imp_t = sum(u["origen"]["imp"] for u in unidades)
    top_origen = []
    for c, n, v in ranking[:10]:
        vd_c, vi_c = desglose_agregado(c)
        top_origen.append((c, n, v, pct(vd_c, v), pct(vi_c, v)))
    restantes = ranking[10:]
    desg_resto = [desglose_agregado(c) for c, _n, _v in restantes]
    resto_completo = all(vd is not None and vi is not None for vd, vi in desg_resto)
    resto_total = sum(v for _c, _n, v in restantes)
    resto_dom = sum(vd for vd, _vi in desg_resto) if resto_completo else None
    resto_imp = sum(vi for _vd, vi in desg_resto) if resto_completo else None
    origen = {"gen0": sum(u["origen"]["gen0"] for u in unidades), "gen": gen,
              "dom0": sum(u["origen"]["dom0"] for u in unidades), "dom": dom_t,
              "imp0": sum(u["origen"]["imp0"] for u in unidades), "imp": imp_t,
              "com_d": sum(u["origen"]["com_d"] for u in unidades),
              "com_i": sum(u["origen"]["com_i"] for u in unidades),
              "nac_pct": pct(dom_t, gen), "imp_pct": pct(imp_t, gen),
              "top": top_origen,
              "resto": (resto_total, pct(resto_dom, resto_total),
                        pct(resto_imp, resto_total)),
              "resto_incompleto": bool(restantes) and not resto_completo}

    # Clientes: demandantes agregados (matriz Doméstica), DI = suma de ajustadas
    cv, cn = suma([u["_cli_dom"] for u in unidades])
    di = sum(u["clientes"]["di"] for u in unidades)
    rank_cli = sorted([(c, cn[c], v) for c, v in cv.items()
                       if not (base.es_comercio(c) and v > 0)], key=lambda p: -abs(p[2]))
    top_cli = [(c, n, pct(v, di)) for c, n, v in rank_cli[:10]]
    top_cli = [t for t in top_cli if t[2] is not None and t[2] > 0]
    clientes = {"di0": sum(u["clientes"]["di0"] for u in unidades),
                "com": sum(u["clientes"]["com"] for u in unidades), "com_det": [],
                "di": di, "top": top_cli,
                "resto": round(100 - sum(p for _c, _n, p in top_cli), 1)}

    return {"cod": "", "nombre": "Agregado de industria",
            "instot": instot, "origen": origen, "clientes": clientes}


def agregar_industria(unidades):
    """Agregado: suma de absolutos de las unidades; los % se calculan después."""
    agg = {"nombre": "Agregado de industria", "cod": None,
           "dem_abs": {k: sum(u["dem_abs"][k] for u in unidades) for k in unidades[0]["dem_abs"]},
           "vab": {k: sum((u["vab"][k] or 0) for u in unidades) for k in ("Insumos", "VAB", "VBP")}}
    return agg


def nombre_en_comparativos(unidades, industria):
    """Rótulo de la fila de la industria en Comparativos (PLAN_EQUIPO 5.2 y 9.22 j).
    Es la etiqueta que la industria lleva en Gorigencomp, Gvbpinsumos, Gvbpvab y en
    sus PNG, que el Word inserta en las secciones 4 y 5.

    Con una sola unidad SCIAN, su nombre tal como viene de la MIP ("Elaboración de
    cerveza"): es el texto del último bloque de InsTot (contrato 5.2) y el de la
    maqueta en la sección 5. Con dos o más, la fila suma todas las unidades y
    ninguna lo nombra (con la primera, Automotriz se rotulaba "Fabricación de
    automóviles y camiones" aunque sume las tres ramas): se usa "Industria" y el
    nombre de la carpeta, limpio igual que el Word lo limpia para su prosa
    (reporte_mip.py, nombre_limpio: sin número de orden pegado, guiones bajos como
    espacios y mayúsculas pegadas separadas), para que gráfica y texto digan lo
    mismo: "TextilConfecc" → "Industria Textil Confecc". Solo limpia: no agrega
    acentos ni cambia palabras (pendiente 9.8 / P-8)."""
    if len(unidades) == 1:
        return unidades[0]["nombre"]
    t = re.sub(r"^\s*\d+[\s._-]*", "", str(industria)).replace("_", " ")
    t = re.sub(r"(?<=[a-záéíóúñ])(?=[A-ZÁÉÍÓÚÑ])", " ", t)
    t = re.sub(r"\s+", " ", t).strip() or str(industria).strip()
    return "Industria " + t[0].upper() + t[1:] if t else "Industria"


def nombre_codigo_mip(codigo, nivel):
    """Denominación publicada por la MIP para un código SCIAN."""
    total = matrices(nivel)[0]
    fila = total.fila_de(codigo)
    return base._limpia_nombre(total.grid[fila][total.concept_col])


def build_industria(industria, registros, out_dir="."):
    """registros: [(codigo, nombre_completo, nombre_corto)] -> ruta del Excel."""
    meta = catalogo.obtener(safe_name(industria))
    nombre_editorial = meta.get("nombre_editorial") if meta else None
    aviso_catalogo = None
    if not nombre_editorial:
        aviso_catalogo = (f"No se encontró nombre editorial para '{industria}' en "
                           "catalogo_industrias.py; se deja vacío.")
        print(f"    AVISO: {aviso_catalogo}")
    rectores = ([x["codigo"] for x in meta.get("codigos", [])
                 if x.get("rol") == "rector"] if meta else [])
    if len(rectores) > 1:
        raise ErrorEstructural(f"Catálogo de '{industria}': más de un código rector "
                               f"({', '.join(rectores)}).")
    codigo_rector = rectores[0] if rectores else None
    # Nombre del rector declarado en el catálogo (campo "nombre", 15 dic 2026): el de la maqueta
    # de la tutora cuando no coincide con el que publica la MIP. Solo cambia el texto de Validacion.
    nombre_rector_catalogo = next((x.get("nombre") for x in meta.get("codigos", [])
                                   if x.get("rol") == "rector" and x.get("nombre")), None) if meta else None
    errores = []
    unidades = []
    for cod, nombre, _corto in registros:
        nivel = nivel_de(cod)
        if not nivel:
            errores.append(f"Código '{cod}': longitud no válida para nivel SCIAN; se omite.")
            continue
        try:
            unidades.append(calcular_unidad(cod, nombre, nivel))
        except ErrorEstructural:
            raise
        except Exception as e:
            # Un código ausente puede estar incluido en la columna de un
            # hermano (la MIP18 publica algunos subsectores completos en una
            # sola columna). Eso es un aviso, no un error: no falta información.
            absorbe = codigo_absorbido(cod, nivel)
            if absorbe:
                errores.append(
                    f"AVISO: código '{cod}' ({nombre}) no se publica por separado en la "
                    f"MIP18; su información YA ESTÁ incluida en la columna '{absorbe}', "
                    f"que vale el subsector {limpiar_codigo(cod)[:3]} completo. "
                    f"No falta información; la industria se reporta con {absorbe}.")
            else:
                errores.append(f"Código '{cod}' ({nivel}): {e}")
    unidad_rector = None
    if unidades and codigo_rector:
        nivel_rector = nivel_de(codigo_rector)
        if not nivel_rector:
            raise ErrorEstructural(f"Código rector '{codigo_rector}': longitud no válida "
                                   "para nivel SCIAN.")
        try:
            nombre_rector = nombre_codigo_mip(codigo_rector, nivel_rector)
            unidad_rector = calcular_unidad(codigo_rector, nombre_rector, nivel_rector)
        except Exception as e:
            raise ErrorEstructural(f"No se pudo calcular el código rector "
                                   f"'{codigo_rector}' de '{industria}': {e}") from e
        if nombre_rector_catalogo and nombre_rector_catalogo != nombre_rector:
            unidad_rector["nombre"] = nombre_rector_catalogo
            errores.append(f"AVISO: el nombre del código rector {codigo_rector} es el del catálogo de "
                           f"industrias, copiado de la maqueta de la tutora («{nombre_rector_catalogo}»); "
                           f"la MIP lo publica como «{nombre_rector}». Las cifras no cambian.")
    wb = Workbook()
    ws = wb.active; ws.title = "InsTot"
    hojas = {"Origen": None, "Demandas": None, "Clientes": None, "VAB": None, "Validacion": None}
    for h in hojas:
        hojas[h] = wb.create_sheet(h)
    if unidades:
        if unidad_rector:
            agg = dict(unidad_rector)
            agg["cod"] = None
            agg["nombre"] = "Agregado de industria"
            bloque_agregado = agg
        else:
            agg = agregar_industria(unidades)
            bloque_agregado = agregado_bloques(unidades)
        # Bloque "Agregado de industria" en InsTot/Origen/Clientes solo cuando
        # la industria tiene 2+ unidades (con una sola sería un duplicado).
        ext = unidades + [bloque_agregado] if len(unidades) > 1 else unidades
        for u in ext:
            if u["origen"].get("resto_incompleto"):
                errores.append(
                    f"AVISO: Origen ({u['nombre']}): el Resto no tiene desglose completo "
                    "Doméstica/Importada; Nacional % e Importada % quedan vacíos.")
        rng_ins = hoja_instot(ws, ext)
        datos_org = hoja_origen(hojas["Origen"], ext)
        hoja_demandas(hojas["Demandas"], unidades, agg)
        rng_cli = hoja_clientes(hojas["Clientes"], ext)
        hoja_vab(hojas["VAB"], unidades, agg)
        graficas = agregar_graficas(wb, ws, hojas["Clientes"], rng_ins, datos_org, rng_cli)
        unidades_comparativos = [unidad_rector] if unidad_rector else unidades
        comparativos_abs = {}   # millones de pesos de cada fila, para la sección 3b de Validacion
        desc_comp, avisos_comp = comp.agregar_comparativos(
            wb, unidades_comparativos, nombre_en_comparativos(unidades, industria), carpeta_png=out_dir,
            absolutos=comparativos_abs)
        graficas += desc_comp
        errores += avisos_comp
        # Los siete PNG restantes para el Word (02_Graficas_Excel.md): salen de las
        # hojas ya escritas, no recalculan nada; si falta un dato, aviso y sin PNG.
        desc_png, avisos_png = png.exportar_graficas(wb, out_dir)
        graficas += desc_png
        errores += avisos_png
    else:
        agg = None
        graficas = []
        comparativos_abs = None
        for nombre_h, wsx in [("InsTot", ws)] + list(hojas.items()):
            if nombre_h != "Validacion":
                _celda(wsx, 1, 1, f"No se generaron cálculos para '{industria}': "
                                  "error de localización o estructura (ver Validacion).", bold=True)
    if unidades and not unidad_clave(unidades, unidad_rector):
        errores.append(
            "AVISO: la industria tiene dos o más unidades SCIAN y el catálogo "
            "(motores/catalogo_industrias.py) no documenta un código rector; las filas "
            "'Código rector', 'Nombre rector' y 'Nivel rector' de Validacion quedan "
            "vacías y los CSV y el Word van sin clave SCIAN; la industria se identifica "
            "por su nombre editorial y la lista de sus unidades (PLAN_EQUIPO 9.42).")
    hoja_validacion(hojas["Validacion"], industria, unidades, agg, errores, graficas,
                    comparativos_abs, nombre_editorial=nombre_editorial,
                    aviso_catalogo=aviso_catalogo, unidad_rector=unidad_rector)
    ruta = Path(out_dir) / f"MIP_{safe_name(industria)}_Resultados.xlsx"
    wb.save(ruta)
    return str(ruta), unidades, errores


HOJAS_OBLIGATORIAS = ["InsTot", "Origen", "Demandas", "Clientes", "VAB", "Validacion"]
# Orden completo del Excel normal: cada Chartsheet va después de su hoja de
# datos y la hoja auxiliar oculta de Gorigen queda al final.
ORDEN_CON_GRAFICAS = ["InsTot", "Gproveedores", "Origen", "Gorigen", "Demandas",
                      "Clientes", "Gclientes", "VAB", "Comparativos",
                      "Gorigencomp", "Gvbpinsumos", "Gvbpvab", "Validacion",
                      HOJA_DATOS_GORIGEN, "DatosGorigencomp"]
CODIGOS_COMERCIO_PREFIJOS = ("43", "46")
RE_NOMBRE_MIP = re.compile(r"^MIP_.+_Resultados\.xlsx$")
RE_RANGO_GRAF = re.compile(r"^'?([^'!]+)'?!\$([A-Z]+)\$(\d+):\$([A-Z]+)\$(\d+)$")

_NS_C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
_NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
_NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_NS_S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


def _rels_de(z, parte):
    """dict rId -> ruta destino (normalizada) de la parte dada del XLSX."""
    carpeta = posixpath.dirname(parte)
    ruta = f"{carpeta}/_rels/{posixpath.basename(parte)}.rels"
    out = {}
    if ruta not in z.namelist():
        return out
    for rel in ET.fromstring(z.read(ruta)):
        destino = rel.get("Target")
        # openpyxl escribe algunos destinos absolutos ("/xl/...") y otros
        # relativos a la carpeta de la parte: se aceptan los dos.
        out[rel.get("Id")] = (destino.lstrip("/") if destino.startswith("/")
                              else posixpath.normpath(posixpath.join(carpeta, destino)))
    return out


def _valores_rango(wb, formula):
    """Valores de un rango tipo 'Hoja'!$C$6:$C$16 leídos del propio Excel."""
    m = RE_RANGO_GRAF.match(formula or "")
    if not m or m.group(1) not in wb.sheetnames:
        return None
    ws = wb[m.group(1)]
    c1, c2 = column_index_from_string(m.group(2)), column_index_from_string(m.group(4))
    r1, r2 = int(m.group(3)), int(m.group(5))
    return [ws.cell(r, c).value for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)]


def _verificar_graficas(ruta, wb):
    """Sigue la cadena real del XLSX (workbook -> chartsheet -> drawing ->
    chart) y confirma que cada gráfica tiene series apuntando a rangos con
    números, colores, etiquetas y eje de valores oculto. La regla del prompt
    de gráficas prohíbe dar por buena una Chartsheet 'registrada' pero vacía;
    la comprobación visual final se hace abriendo el archivo en Excel."""
    problemas = []
    c, a = f"{{{_NS_C}}}", f"{{{_NS_A}}}"
    r_id = f"{{{_NS_R}}}id"
    with zipfile.ZipFile(ruta) as z:
        rels_wb = _rels_de(z, "xl/workbook.xml")
        partes = {sh.get("name"): rels_wb.get(sh.get(r_id))
                  for sh in ET.fromstring(z.read("xl/workbook.xml")).iter(f"{{{_NS_S}}}sheet")}
        for nombre in HOJAS_GRAFICAS:
            parte_cs = partes.get(nombre)
            if not parte_cs or "chartsheets" not in parte_cs:
                problemas.append(f"gráfica {nombre}: no existe como Chartsheet nativa")
                continue
            dib = ET.fromstring(z.read(parte_cs)).find(f"{{{_NS_S}}}drawing")
            parte_dib = _rels_de(z, parte_cs).get(dib.get(r_id)) if dib is not None else None
            if not parte_dib:
                problemas.append(f"gráfica {nombre}: Chartsheet sin dibujo (hoja de gráfico en blanco)")
                continue
            ref = ET.fromstring(z.read(parte_dib)).find(f".//{c}chart")
            parte_ch = _rels_de(z, parte_dib).get(ref.get(r_id)) if ref is not None else None
            if not parte_ch:
                problemas.append(f"gráfica {nombre}: dibujo sin gráfica asignada")
                continue
            chx = ET.fromstring(z.read(parte_ch))
            barras = chx.find(f".//{c}barChart")
            if barras is None:
                problemas.append(f"gráfica {nombre}: no es una gráfica de barras")
                continue
            series = barras.findall(f"{c}ser")
            esperadas = 2 if nombre == "Gorigen" else 1
            if len(series) != esperadas:
                problemas.append(f"gráfica {nombre}: {len(series)} series (se esperaban {esperadas})")
            colores = []
            for s in series:
                f_val = s.find(f"{c}val//{c}f")
                vals = _valores_rango(wb, f_val.text if f_val is not None else None)
                if not [v for v in (vals or []) if isinstance(v, (int, float))]:
                    problemas.append(f"gráfica {nombre}: serie sin datos numéricos en "
                                     f"{f_val.text if f_val is not None else '(sin rango)'}")
                srgb = s.find(f"{c}spPr/{a}solidFill/{a}srgbClr")
                colores.append(srgb.get("val") if srgb is not None else None)
            if nombre == "Gorigen":
                if colores != [COLOR_NACIONAL, COLOR_IMPORTADA]:
                    problemas.append(f"gráfica Gorigen: colores {colores}; se esperaban "
                                     f"['{COLOR_NACIONAL}', '{COLOR_IMPORTADA}']")
                for etq, val in (("overlap", "100"), ("gapWidth", "30")):
                    nodo = barras.find(f"{c}{etq}")
                    if nodo is None or nodo.get("val") != val:
                        problemas.append(f"gráfica Gorigen: {etq} debe ser {val}")
            elif colores and any(col != COLOR_NACIONAL for col in colores):
                problemas.append(f"gráfica {nombre}: color {colores}; se esperaba '{COLOR_NACIONAL}'")
            if chx.find(f".//{c}title") is not None:
                problemas.append(f"gráfica {nombre}: trae título (la regla es sin título)")
            val_ax = chx.find(f".//{c}valAx")
            borrado = val_ax.find(f"{c}delete") if val_ax is not None else None
            if borrado is None or borrado.get("val") not in ("1", "true"):
                problemas.append(f"gráfica {nombre}: el eje de valores no está oculto")
            etiquetas = barras.find(f"{c}dLbls/{c}showVal")
            if etiquetas is None or etiquetas.get("val") not in ("1", "true"):
                problemas.append(f"gráfica {nombre}: sin etiqueta de valores")
    if HOJA_DATOS_GORIGEN in wb.sheetnames and wb[HOJA_DATOS_GORIGEN].sheet_state != "hidden":
        problemas.append(f"la hoja {HOJA_DATOS_GORIGEN} debe permanecer oculta")
    return problemas


def _ultimo_num(fila):
    """Último valor numérico de una fila (la columna del agregado o de la unidad única)."""
    nums = [c.value for c in fila if isinstance(c.value, (int, float))]
    return nums[-1] if nums else None


def _verificar_comparativos(ruta, wb):
    """Controles de la hoja Comparativos y de sus tres Chartsheets (Gorigencomp,
    Gvbpinsumos, Gvbpvab), que _verificar_graficas no recorre. Solo LEE el
    Excel: no cambia ninguna cifra. Comprueba:
      1. cada Chartsheet tiene gráfica de barras con sus series, colores, rangos
         con números, etiquetas, sin título y con el eje de valores oculto;
      2. la hoja auxiliar DatosGorigencomp está oculta;
      3. DatosGorigencomp trae los mismos conceptos y valores que el bloque A
         (la gráfica no puede mostrar otra cosa que la hoja);
      4. la fila de la industria coincide con la fuente que la produce: bloque A
         = fila "Total ajustado" del último bloque de Origen; bloque B = % de
         Insumos y VAB de la última columna de la hoja VAB;
      5. la columna D "Comparación con la industria" (PLAN_EQUIPO 5.4) dice lo
         que dicen los números de su fila, y está vacía en la fila de la industria.
    Las celdas vacías permitidas por PLAN_EQUIPO 5.2 (agregado no calculable)
    no son falla: se comprueba que la columna D también quede vacía."""
    problemas = []
    if "Comparativos" not in wb.sheetnames:
        return problemas
    ws = wb["Comparativos"]

    # 1. Las tres Chartsheets del comparativo: (nombre, series, colores esperados, agrupación)
    esperadas = [(comp.CHART_ORIGEN_A, 2, [comp.COLOR_INSUMOS, comp.COLOR_VAB], "stacked"),
                 (comp.CHART_INSUMOS, 1, [comp.COLOR_INSUMOS], None),
                 (comp.CHART_VAB, 1, [comp.COLOR_VAB], None)]
    c, a = f"{{{_NS_C}}}", f"{{{_NS_A}}}"
    r_id = f"{{{_NS_R}}}id"
    with zipfile.ZipFile(ruta) as z:
        rels_wb = _rels_de(z, "xl/workbook.xml")
        partes = {sh.get("name"): rels_wb.get(sh.get(r_id))
                  for sh in ET.fromstring(z.read("xl/workbook.xml")).iter(f"{{{_NS_S}}}sheet")}
        for nombre, n_series, colores_esp, agrupacion in esperadas:
            parte_cs = partes.get(nombre)
            if not parte_cs or "chartsheets" not in parte_cs:
                problemas.append(f"gráfica {nombre}: no existe como Chartsheet nativa")
                continue
            dib = ET.fromstring(z.read(parte_cs)).find(f"{{{_NS_S}}}drawing")
            parte_dib = _rels_de(z, parte_cs).get(dib.get(r_id)) if dib is not None else None
            ref = ET.fromstring(z.read(parte_dib)).find(f".//{c}chart") if parte_dib else None
            parte_ch = _rels_de(z, parte_dib).get(ref.get(r_id)) if ref is not None else None
            if not parte_ch:
                problemas.append(f"gráfica {nombre}: Chartsheet sin gráfica (hoja de gráfico en blanco)")
                continue
            chx = ET.fromstring(z.read(parte_ch))
            barras = chx.find(f".//{c}barChart")
            if barras is None:
                problemas.append(f"gráfica {nombre}: no es una gráfica de barras")
                continue
            series = barras.findall(f"{c}ser")
            if len(series) != n_series:
                problemas.append(f"gráfica {nombre}: {len(series)} series (se esperaban {n_series})")
            colores = []
            for s in series:
                f_val = s.find(f"{c}val//{c}f")
                vals = _valores_rango(wb, f_val.text if f_val is not None else None)
                if not [v for v in (vals or []) if isinstance(v, (int, float))]:
                    problemas.append(f"gráfica {nombre}: serie sin datos numéricos en "
                                     f"{f_val.text if f_val is not None else '(sin rango)'}")
                srgb = s.find(f"{c}spPr/{a}solidFill/{a}srgbClr")
                colores.append(srgb.get("val") if srgb is not None else None)
            if colores != colores_esp:
                problemas.append(f"gráfica {nombre}: colores {colores}; se esperaban {colores_esp}")
            if agrupacion:
                nodo = barras.find(f"{c}grouping")
                if nodo is None or nodo.get("val") != agrupacion:
                    problemas.append(f"gráfica {nombre}: agrupación debe ser '{agrupacion}'")
            if chx.find(f".//{c}title") is not None:
                problemas.append(f"gráfica {nombre}: trae título (la regla es sin título)")
            val_ax = chx.find(f".//{c}valAx")
            borrado = val_ax.find(f"{c}delete") if val_ax is not None else None
            if borrado is None or borrado.get("val") not in ("1", "true"):
                problemas.append(f"gráfica {nombre}: el eje de valores no está oculto")
            etiquetas = barras.find(f"{c}dLbls/{c}showVal")
            if etiquetas is None or etiquetas.get("val") not in ("1", "true"):
                problemas.append(f"gráfica {nombre}: sin etiqueta de valores")

    # Bloques A y B de la hoja: {clave: [(concepto, valor1, valor2, comparación, fila)]}
    bloques = {}
    for clave, patron in (("A", "A. Origen"), ("B", "B. Componentes")):
        fila = next((x.row for x in ws["A"] if str(x.value or "").startswith(patron)), None)
        if fila is not None:
            bloques[clave] = ([(ws.cell(r, 1).value, ws.cell(r, 2).value, ws.cell(r, 3).value,
                                ws.cell(r, 4).value, r) for r in range(fila + 2, fila + 7)],
                              ws.cell(fila + 1, 4).value)

    # 2 y 3. Hoja auxiliar de Gorigencomp: oculta y con los mismos datos que el bloque A
    aux_nombre = comp.HOJA_DATOS_A
    if aux_nombre in wb.sheetnames:
        aux = wb[aux_nombre]
        if aux.sheet_state != "hidden":
            problemas.append(f"la hoja {aux_nombre} debe permanecer oculta")
        if "A" in bloques:
            en_aux = {aux.cell(r, 1).value: (aux.cell(r, 2).value, aux.cell(r, 3).value)
                      for r in range(2, aux.max_row + 1) if aux.cell(r, 1).value}
            en_hoja = {n: (v1, v2) for n, v1, v2, _d, _r in bloques["A"][0]
                       if isinstance(v1, (int, float)) and isinstance(v2, (int, float))}
            if en_aux != en_hoja:
                problemas.append(f"gráfica {comp.CHART_ORIGEN_A}: {aux_nombre} no coincide con "
                                 f"Comparativos bloque A (gráfica {en_aux}; hoja {en_hoja})")

    # 4. Fila de la industria contra la hoja que la produce
    fuente_a = None
    if "Origen" in wb.sheetnames:
        for fila in wb["Origen"].iter_rows():
            if len(fila) > 4 and "Total ajustado" in str(fila[1].value or ""):
                fuente_a = (fila[3].value, fila[4].value)          # el último bloque gana
    fuente_b = None
    if "VAB" in wb.sheetnames:
        en_pct, ins_pct, vab_pct = False, None, None
        for fila in wb["VAB"].iter_rows():
            t = str(fila[0].value or "")
            if t.startswith("B. Porcentajes"):
                en_pct = True
            elif en_pct and t == "Insumos":
                ins_pct = _ultimo_num(fila)
            elif en_pct and t == "VAB":
                vab_pct = _ultimo_num(fila)
        # Solo hay fuente si se encontraron los dos porcentajes; si la hoja no trae
        # su bloque B, eso lo reporta el control propio de VAB, no este.
        fuente_b = (ins_pct, vab_pct) if ins_pct is not None and vab_pct is not None else None
    for clave, fuente, hoja_fuente in (("A", fuente_a, "Origen (Total ajustado)"),
                                       ("B", fuente_b, "VAB (porcentajes)")):
        if clave not in bloques or fuente is None:
            continue
        filas = bloques[clave][0]
        if len(filas) <= comp.FILA_INDUSTRIA:
            continue
        nombre, v1, v2, _d, r = filas[comp.FILA_INDUSTRIA]
        if (v1, v2) != fuente:
            problemas.append(f"hoja Comparativos!B{r}:C{r} ({nombre}): {v1} / {v2} no coincide "
                             f"con {hoja_fuente}: {fuente[0]} / {fuente[1]}")

    # 5. Columna D "Comparación con la industria" (A: Insumos nacionales; B: VAB)
    for clave, idx in (("A", 1), ("B", 2)):
        if clave not in bloques:
            continue
        filas, encabezado = bloques[clave]
        if encabezado != comp.ENCABEZADO_COMPARACION:
            problemas.append(f"hoja Comparativos bloque {clave}: falta el encabezado "
                             f"'{comp.ENCABEZADO_COMPARACION}' en la columna D")
            continue
        ind = filas[comp.FILA_INDUSTRIA][idx] if len(filas) > comp.FILA_INDUSTRIA else None
        for k, fila in enumerate(filas):
            nombre, valor, escrito, r = fila[0], fila[idx], fila[3], fila[4]
            if k == comp.FILA_INDUSTRIA or not isinstance(ind, (int, float)) \
                    or not isinstance(valor, (int, float)):
                esperado = None
            else:
                esperado = "mayor" if ind > valor else "menor" if ind < valor else "igual"
            if escrito != esperado:
                problemas.append(f"hoja Comparativos!D{r} ({nombre}): dice {escrito!r}; "
                                 f"según los números de la fila debe ser {esperado!r}")
    return problemas


def _es_comercio_codigo(v):
    """Comercio SCIAN por prefijo (43 mayoreo, 46 menudeo). Reimplementado
    aquí a propósito para que el auto-chequeo no dependa del detector del
    motor: si el motor tiene un bug de detección, este verificador lo debe
    exponer, no reproducir."""
    if v is None:
        return False
    c = str(v).strip()
    if c.endswith(".0") and c[:-2].isdigit():
        c = c[:-2]
    return len(c) >= 2 and c[:2].isdigit() and c[:2] in CODIGOS_COMERCIO_PREFIJOS


def verificar_excel(ruta):
    """Auto-chequeo previo al ZIP (regla 14 del prompt): reabre el Excel y
    verifica hojas, contenido y códigos limpios. Devuelve lista de problemas.

    No sustituye a la auditoría independiente descrita en prompts/04_Auditoria.md:
    es un smoke test barato que corre en cada corrida para atrapar regresiones
    obvias antes de empaquetar el ZIP."""
    problemas = []
    wb = load_workbook(ruta, data_only=True)

    # §16 — nombre de archivo respeta el patrón MIP_[Industria]_Resultados.xlsx
    if not RE_NOMBRE_MIP.match(Path(ruta).name):
        problemas.append(f"nombre de archivo fuera de patrón: {Path(ruta).name}")

    # §14.1-3 — hojas correctas y no vacías. El Excel normal lleva además las
    # tres Chartsheets y la hoja auxiliar oculta; el de una industria con error
    # (hojas con nota, sin cálculos) no lleva gráficas.
    sin_calculos = ("InsTot" in wb.sheetnames and
                    str(wb["InsTot"].cell(1, 1).value or "").startswith("No se generaron"))
    esperadas = HOJAS_OBLIGATORIAS if sin_calculos else ORDEN_CON_GRAFICAS
    if wb.sheetnames != esperadas:
        problemas.append(f"hojas = {wb.sheetnames}; se esperaban {esperadas}")
    if not sin_calculos:
        problemas += _verificar_graficas(ruta, wb)
        problemas += _verificar_comparativos(ruta, wb)
    for h in HOJAS_OBLIGATORIAS:
        if h not in wb.sheetnames:
            continue
        celdas = sum(1 for row in wb[h].iter_rows() for c in row if c.value is not None)
        if celdas == 0:
            problemas.append(f"hoja {h} vacía")

    # §14.4 — ningún código SCIAN termina en ".0" en NINGUNA hoja (antes solo
    # se revisaban tres; la regresión de un ".0" en Demandas o VAB también cuenta).
    for h in HOJAS_OBLIGATORIAS:
        if h not in wb.sheetnames:
            continue
        for row in wb[h].iter_rows():
            for cell in row:
                v = cell.value
                if isinstance(v, str) and v.endswith(".0") and v[:-2].isdigit():
                    problemas.append(f"hoja {h}!{cell.coordinate}: código con .0: {v}")

    # §5.2 y §5.3 — los códigos de comercio positivos se restan del denominador
    # y se excluyen del ranking. Si aparecen en la columna A de InsTot, Origen
    # o Clientes junto a un valor numérico, el filtro se rompió.
    for h in ("InsTot", "Origen", "Clientes"):
        if h not in wb.sheetnames:
            continue
        for row in wb[h].iter_rows(min_row=2):
            cod = row[0].value
            if not _es_comercio_codigo(cod):
                continue
            tiene_num = any(isinstance(c.value, (int, float)) for c in row[1:])
            if tiene_num:
                problemas.append(f"hoja {h}!{row[0].coordinate}: comercio en ranking: {cod}")

    # Rankings Top ordenados descendentemente en InsTot y Clientes. Tolerancia
    # amplia (0.5 pp) para no marcar por redondeo; una regresión del sort produce
    # saltos de varios puntos, no de décimas.
    for h, col_pct in (("InsTot", 3), ("Clientes", 2)):
        if h not in wb.sheetnames:
            continue
        bloque, en_bloque = [], False
        for row in wb[h].iter_rows(min_row=2):
            v = row[col_pct - 1].value if len(row) >= col_pct else None
            txt = str(row[0].value or "") + " " + (str(row[1].value or "") if len(row) > 1 else "")
            if isinstance(v, (int, float)) and v == 100.0 and ("Total" in txt or "DI -" in txt):
                bloque, en_bloque = [], True
            elif en_bloque and "Resto" in txt:
                for i in range(1, len(bloque)):
                    if bloque[i] > bloque[i - 1] + 0.5:
                        problemas.append(
                            f"hoja {h}: ranking no descendente "
                            f"({bloque[i-1]:.1f} antes de {bloque[i]:.1f})"
                        )
                        break
                bloque, en_bloque = [], False
            elif en_bloque and isinstance(v, (int, float)):
                bloque.append(v)

    # Sumas de control (regla 5.4): Top + Resto = 100 y Nacional + Importada = 100,
    # con tolerancia 0.1 por redondeo. Si el Excel es de una industria con error
    # (hojas con nota, sin bloques), estos chequeos simplemente no aplican.
    for h, col in (("InsTot", 3), ("Clientes", 2)):
        if h not in wb.sheetnames:
            continue
        bloque, en_bloque = [], False
        for row in wb[h].iter_rows(min_row=2):
            v = row[col - 1].value
            txt = str(row[0].value or "") + str(row[1].value if len(row) > 1 else "")
            if isinstance(v, (int, float)):
                if v == 100.0 and ("Total" in txt or "DI -" in txt):
                    bloque, en_bloque = [], True     # inicia bloque tras la fila Total/DI
                elif en_bloque:
                    bloque.append(v)
            if "Resto" in txt and en_bloque:
                s = sum(bloque)
                # El Resto se calcula como 100 - suma de los % redondeados, así
                # que el bloque debe cerrar en 100.0 exacto. Tolerancia mínima
                # solo por aritmética de punto flotante.
                tol = 0.1
                if round(abs(s - 100.0), 2) > tol:
                    problemas.append(f"hoja {h}: un bloque suma {s:.2f} en vez de 100.0 (tolerancia {tol:.2f})")
                bloque, en_bloque = [], False
    if "Origen" in wb.sheetnames:
        ws_o = wb["Origen"]
        for r in range(2, ws_o.max_row + 1):
            if "Total ajustado" not in str(ws_o.cell(r, 2).value or ""):
                continue
            total = ws_o.cell(r, 3).value
            nac, imp = ws_o.cell(r, 4).value, ws_o.cell(r, 5).value
            if isinstance(nac, (int, float)) and isinstance(imp, (int, float)) \
                    and round(abs(nac + imp - 100.0), 2) > 0.1:
                problemas.append(f"hoja Origen!D{r}: Nacional {nac} + Importada {imp} != 100.0")

            top_n, restos, suma = 0, 0, 0.0
            rr = r + 1
            while rr <= ws_o.max_row and any(ws_o.cell(rr, c).value is not None for c in range(1, 7)):
                cod = ws_o.cell(rr, 1).value
                concepto = str(ws_o.cell(rr, 2).value or "")
                valor = ws_o.cell(rr, 3).value
                rn, ri = ws_o.cell(rr, 4).value, ws_o.cell(rr, 5).value
                if concepto == "Resto de las actividades":
                    restos += 1
                    if cod not in (None, ""):
                        problemas.append(f"hoja Origen!A{rr}: la fila Resto debe dejar vacío el código SCIAN")
                elif cod not in (None, ""):
                    top_n += 1
                if isinstance(valor, (int, float)):
                    suma += valor
                if isinstance(rn, (int, float)) and isinstance(ri, (int, float)) \
                        and round(abs(rn + ri - 100.0), 2) > 0.1:
                    problemas.append(
                        f"hoja Origen!D{rr}: Nacional {rn} + Importada {ri} != 100.0")
                rr += 1

            if top_n > 10:
                problemas.append(f"hoja Origen: bloque con {top_n} proveedores; máximo 10")
            if restos != 1:
                problemas.append(f"hoja Origen: bloque con {restos} filas Resto; se esperaba 1")
            if isinstance(total, (int, float)) and round(abs(suma - total), 2) > 0.1:
                problemas.append(
                    f"hoja Origen: Top 10 + Resto = {suma:.2f}, Total ajustado = {total:.2f}")
    if "VAB" in wb.sheetnames:
        en_pct, fila_ins = False, None
        for row in wb["VAB"].iter_rows():
            t = str(row[0].value or "")
            if t.startswith("B. Porcentajes"):
                en_pct = True
            elif en_pct and t == "Insumos":
                fila_ins = [c.value for c in row[1:]]
            elif en_pct and t == "VAB" and fila_ins is not None:
                for i, c in enumerate(row[1:]):
                    a, b = fila_ins[i] if i < len(fila_ins) else None, c.value
                    if isinstance(a, (int, float)) and isinstance(b, (int, float)) \
                            and round(abs(a + b - 100.0), 2) > 0.1:
                        problemas.append(f"hoja VAB: Insumos% {a} + VAB% {b} != 100.0")
            elif en_pct and t == "VBP":
                # VBP es la base de los porcentajes: su renglón debe dar 100.0
                # exacto. Si aparece 100.2 es que se volvió a usar la fila P.1.
                for c in row[1:]:
                    if isinstance(c.value, (int, float)) \
                            and round(abs(c.value - 100.0), 2) > 0.1:
                        problemas.append(f"hoja VAB: VBP% {c.value} != 100.0 "
                                         f"(¿se está usando P.1 en vez de Insumos + VAB?)")
    # Demandas: DI + DF = 100 +-0.1 en todos los renglones de los bloques que
    # traen ambas columnas (criterio de aceptación de la referencia).
    if "Demandas" in wb.sheetnames:
        col_di = col_df = None
        for row in wb["Demandas"].iter_rows():
            celdas = [str(c.value or "") for c in row]
            if "Demanda intermedia" in celdas and "Demanda final" in celdas:
                col_di, col_df = celdas.index("Demanda intermedia"), celdas.index("Demanda final")
                continue
            if col_di is not None:
                if not celdas[0].strip():
                    col_di = col_df = None
                    continue
                di, df = row[col_di].value, row[col_df].value
                if isinstance(di, (int, float)) and isinstance(df, (int, float)) \
                        and round(abs(di + df - 100.0), 2) > 0.1:
                    problemas.append(f"hoja Demandas ({celdas[0][:30]}): DI {di} + DF {df} != 100.0")

    # §14.7-8 — Validacion documenta los elementos mínimos (archivo MIP,
    # industria, códigos y nivel, ajuste de comercio con cifras, gráficas).
    # No verifica el contenido, solo la presencia de la etiqueta; el texto se
    # normaliza sin acentos porque la hoja está redactada en español.
    if "Validacion" in wb.sheetnames:
        texto = _sin_acentos(" ".join(str(c.value or "")
                             for row in wb["Validacion"].iter_rows() for c in row))
        etiquetas = ("archivo mip", "industria", "codigos scian", "nivel",
                     "ajuste de comercio", "comercio restado", "graficas")
        for etiqueta in etiquetas:
            if etiqueta not in texto:
                problemas.append(f"hoja Validacion: sin documentar '{etiqueta}'")

    # Ninguna celda con "ajustar texto" (pedido de la responsable del proyecto, ago 2026): si
    # alguien reactiva el ajuste al tocar los estilos, la corrida lo avisa.
    for h in HOJAS_OBLIGATORIAS:
        if h not in wb.sheetnames:
            continue
        con_ajuste = [c.coordinate for row in wb[h].iter_rows() for c in row
                      if c.value is not None and c.alignment.wrap_text]
        if con_ajuste:
            problemas.append(f"hoja {h}: {len(con_ajuste)} celdas con 'ajustar texto' "
                             f"(p. ej. {', '.join(con_ajuste[:3])})")
    # Comparativos: los dos bloques, cinco conceptos, cada fila cierra en 100.0
    if "Comparativos" in wb.sheetnames:
        ws_c = wb["Comparativos"]
        for clave, patron in (("A", "A. Origen"), ("B", "B. Componentes")):
            fila = next((c.row for c in ws_c["A"]
                         if str(c.value or "").startswith(patron)), None)
            if fila is None:
                problemas.append(f"hoja Comparativos: falta el bloque {clave}")
                continue
            for r in range(fila + 2, fila + 7):
                nombre = ws_c.cell(r, 1).value
                v1, v2 = ws_c.cell(r, 2).value, ws_c.cell(r, 3).value
                if not nombre:
                    problemas.append(f"hoja Comparativos bloque {clave}: "
                                     f"falta el concepto de la fila {r}")
                elif isinstance(v1, (int, float)) and isinstance(v2, (int, float)):
                    if round(abs(v1 + v2 - 100.0), 2) > 0.1:
                        problemas.append(f"hoja Comparativos!A{r} ({nombre}): "
                                         f"{v1} + {v2} != 100.0")
                elif v1 is not None or v2 is not None:
                    problemas.append(f"hoja Comparativos!A{r} ({nombre}): "
                                     f"una celda vacía y la otra con valor")
    wb.close()
    return problemas
