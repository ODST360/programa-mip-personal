
# -*- coding: utf-8 -*-
"""
MOTOR DE INDICADORES DE CENSOS ECONÓMICOS (biblioteca interna)
==============================================================
Este archivo NO se ejecuta solo: lo importa ejecutar.py, que es el único
punto de entrada del proyecto (python3 ejecutar.py).

QUÉ HACE
    A partir de una hoja del Excel VariablesCE*.xlsx genera los 12 Excel de
    indicadores de una industria (estratos, TICs, ventas por internet,
    financiamiento, informalidad, sexo, discapacidad…), más el documento
    VALIDACION_FORMULAS.docx y el ZIP de la industria.

FUNCIONES QUE USA ejecutar.py
    fila_encabezados(ws)                localiza la fila de encabezados
    validar_estructura(ws)              verifica que las columnas sigan en su
                                        sitio; si no, la corrida se detiene
    read_blocks_ws(ws, hoja, ...)       lee los bloques de la industria
    sumar_bloques(partes, titulo)       suma industrias repartidas en varias hojas
    procesar_industria(blocks, ...)     escribe los 12 Excel + docx + ZIP
    safe_name(s)                        nombre de carpeta/archivo sin acentos

REGLA CENTRAL DE FORMATO
    Hojas de cálculo/soporte (Calc, BaseCalc, BaseCalcEstratos y Base cuando
    contiene cálculos)            -> se entregan CON FÓRMULAS vivas.
    Hojas finales/presentación (Tabla, Tablas, Final, Hoja1, TablasCon100)
                                  -> SOLO VALORES.

DEPENDE DE que el Excel de entrada conserve la estructura de columnas del mapa
de la sección 1; si el insumo cambia de formato, ahí es donde se ajusta.
"""

import math
import re
from pathlib import Path
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

# ============================================================
# 0. CONFIGURACIÓN
# ============================================================
# Nombre corto de la industria. Solo se usa cuando el Excel de entrada tiene
# UNA sola hoja; con varias hojas manda el nombre de la pestaña.
INDUSTRIA_CORTA = ""

# ============================================================
# 1. COLUMNAS DEL ARCHIVO BASE
# ============================================================
# Ajustar únicamente si cambia la estructura del insumo. Base: VariablesCE*.xlsx, una hoja
# por industria, encabezados en la fila 3 (validar_estructura los comprueba antes de
# calcular). Columna = letra de la base; todas son conteos o montos del estrato.
C = {
    "denom": 2,             # B  Denominación (rama, clase o "Suma de...")
    "estrato": 3,           # C  Estrato: "Total de la actividad" y los 6 de personal ocupado
    "ue": 4,                # D  Total de unidades económicas (UE). En la base 02NOV25,
                            #    D = N = AE = T + U en las 168 filas leídas (2 oct 2026)
    "personal": 5,          # E  Personal ocupado total (personas)
    "prod": 6,              # F  Producción bruta total (en la unidad de la base; los % no dependen de ella)
    "rem": 7,               # G  Remuneraciones (solo se valida el encabezado; no entra a ningún indicador)
    "inf_ue": 8,            # H  UE informales (solo existen en Hasta 2 y 3 a 5)
    "mujeres": 9,           # I  Mujeres en el personal ocupado
    "hombres": 10,          # J  Hombres en el personal ocupado (I + J = E en las 168 filas)
    "inf_pers": 11,         # K  Personal ocupado informal
    "inf_muj": 12,          # L  Mujeres informales
    "inf_hom": 13,          # M  Hombres informales (L + M = K)
    "disc_total_ue": 14,    # N  "Total" de la sección de discapacidad: UE que respondieron
                            #    (N = O + P; O = No contrataron, P = Sí). Denominador del 11
    "disc_si_ue": 16,       # P  UE que SÍ contrataron personal con discapacidad
    "digital_si": 20,       # T  UE que SÍ utilizaron algún tipo de tecnología digital
    "digital_no": 21,       # U  UE que NO utilizaron tecnología digital
    "internet_si_ue": 33,   # AG UE que SÍ realizaron ventas por internet
    "ing_total": 34,        # AH Total de los ingresos
    "ing_no": 35,           # AI Ingresos de las UE que NO venden por internet (fórmula =AH-AJ en Cerveza)
    "ing_si": 36,           # AJ Ingresos TOTALES de las UE que SÍ venden por internet
    "fin_si": 38,           # AL UE que SÍ obtuvieron financiamiento
}

TECH_COLS = [
    (22, "Tiendas en línea: Amazon, Uber, Airbnb, eBay, Mercado libre, AliExpress, Walmart, Liverpool, Apple, etcétera "),
    (23, "Buscadores: Google, Bing, Yahoo!, Baidu, DuckDuckGo, Yandex, etcétera"),
    (24, "Repositorios: YouTube, Spotify, Wikipedia, Patreon, etcétera"),
    (25, "Robótica avanzada"),
    (26, "Sistemas de inteligencia artificial (IA)"),
    (27, "Dispositivos que pueden ser controlados a distancia"),
    (28, "Servicios informáticos en la nube"),
    (29, "Uso de técnicas, tecnologías y herramientas de software para analizar datos masivos"),
    (30, "Impresión tridimensional o impresión 3D"),
]
TECH_NAMES = [x[1] for x in TECH_COLS]

SOURCE_COLS = [
    (39, "Bancos"), (40, "Cajas de ahorro popular"), (41, "Proveedores (incluye contado comercial) "),
    (42, "Familiares o amistades"), (43, "Gobierno"), (44, "Prestamistas privados o agiotistas"),
    (45, "Emision de titulos de deuda, por ejemplo bonos "), (46, "Personas propietarias o socias"),
    (47, "Uniones de crédito "), (48, "Sociedades financieras"), (49, "Casas de empeño o montepíos"),
    (50, "Instituciones de tecnología financiera (FinTech)"), (51, "Otra fuente"),
]
SOURCE_NAMES = [x[1] for x in SOURCE_COLS]

# Encabezados con otra redacción que se aceptan como LA MISMA variable.
# Equivalencia confirmada (ago 2026) para la hoja '1Juguete' del Excel de 6
# industrias, cuyas columnas 41 y 51 vienen redactadas distinto que en el resto
# de las hojas. Se declara aquí, y no se relaja la validación en general: toda
# otra diferencia de encabezado sigue deteniendo la corrida. Cada vez que se
# aplica una equivalencia el programa lo avisa, y el aviso queda registrado en
# resultados/registro.txt.
EQUIVALENCIAS_ENCABEZADOS = {
    41: ["los proveedores (incluye contado comercial)"],
    51: ["otro (especifique)"],
}

STRATA = ["Hasta 2", "3 a 5", "De 6 a 10", "De 11 a 50", "De 51 a 250", "De 251 y más"]

# ============================================================
# 1-bis. RASGO «MICRO SOLO EN 0 A 10» (PLAN_EQUIPO 9.52 i; aprobación verbal de la tutora,
# 13 nov 2026, opción A sujeta a ajuste; acuerdo Lázaro–Alejandro del 17 nov 2026)
# Algunos tabulados de los Censos 2024 (80 tecnología, 25 ventas por internet, 18
# financiamiento, 22 discapacidad, 31 informalidad) publican las micro JUNTAS, en un solo
# estrato "0 a 10", y no en Hasta 2, 3 a 5 y De 6 a 10. Cuando la base trae un renglón con
# el estrato "0 a 10" (generar_base_limpia.py lo copia solo con esas cifras), en cada tema
# cuyo numerador no tiene cifra en ninguna de las tres micro pero sí en "0 a 10", la tabla
# presenta "0 a 10" en lugar de las tres micro (filas_tema). Razón económica: es la cifra
# que el INEGI sí publica; con ella el Total se reconstruye (Total = 0 a 10 + De 11 a 50 +
# De 51 a 250 + De 251 y más) y la gráfica por tamaño queda completa, en vez de perder a
# las micro. El renglón no entra a b["rows"]: los temas que sí traen las micro separadas
# (01, 05, 09, 10, 12) y las industrias sin ese renglón no cambian en nada.
# ============================================================
ESTRATO_0A10 = "0 a 10"
PATRON_0A10 = re.compile(r"^0 a 10\b")
MICRO = ("Hasta 2", "3 a 5", "De 6 a 10")
STRATA_0A10 = [ESTRATO_0A10] + STRATA[3:]

# ============================================================
# 1a. MARCA DE CADA ESTATUS DE UN DATO
# Aprobadas por la tutora: nota del PR #118, pregunta 3 (PLAN_EQUIPO, 9.52 k y bitácora
# del 15 nov 2026). ÚNICO lugar donde se definen; herramientas/foto_celdas.py las importa.
# Razón económica: un 0 publicado afirma que el INEGI midió cero. Un dato que no existe no
# es cero, y publicarlo como 0.0 % cambia la lectura del indicador (el "cero falso").
# Hoy el motor solo reconoce "faltante" (celda vacía en la base): la base no trae la causa
# (generar_base_limpia.py, regla b), así que "n.d." y "n.p." no se escriben todavía; se
# escribirán cuando la causa viaje en la base (rama aparte, acordada con el EQUIPO WORD).
# "no_aplicable" lo llevan los porcentajes de un estrato sin unidades económicas en las
# hojas finales (pct_estrato). Es el ÚNICO lugar del motor donde se define su marca: si la
# tutora pide otra (por ejemplo, celda vacía; decisión 3, por confirmar), se cambia aquí y
# graficas_ce.py la toma de aquí. Ojo: el Word tiene su propia copia (word/censos.py,
# RAYA_NO_APLICA, EQUIPO WORD), y una celda vacía (None) se confundiría con "faltante".
# ============================================================
MARCAS_ESTATUS = {
    "cero_real": 0,           # el INEGI publica 0: se publica 0
    "confidencial": "n.d.",   # no disponible por confidencialidad (LSNIEG, arts. 37 y 38)
    "solo_agregado": "n.p.",  # el INEGI no lo publica a ese nivel (solo rama o solo "0 a 10")
    "no_aplicable": "—",      # estrato sin unidades económicas (raya, U+2014)
    "faltante": None,         # vacío sin explicación: no se publica y bloquea el indicador
}
MARCA_FALTANTE = MARCAS_ESTATUS["faltante"]
MARCA_NO_APLICABLE = MARCAS_ESTATUS["no_aplicable"]
# Notas al pie de los PNG de Censos (graficas_ce.py) con al menos una celda vacía: una
# gráfica de barras sin barra ni cifra, o una tabla (06, 07) con la celda en blanco. La
# celda vacía puede ser un faltante o un porcentaje sin universo (denominador 0 en un
# estrato con unidades); el texto es cierto en ambos casos. La "—" no lleva nota.
NOTA_FALTANTE_GRAFICA = "Sin barra ni cifra: no se publica cifra para ese estrato."
NOTA_BLANCO_TABLA = "Celda en blanco: no se publica cifra para ese estrato."


# ============================================================
# 1b. VALIDACIÓN DE ESTRUCTURA DEL ARCHIVO BASE
# El motor lee por POSICIÓN de columna (mapa C de arriba). Si INEGI o el
# archivo cambian una columna de lugar, sin esta validación los cálculos
# saldrían mal EN SILENCIO. Se coteja el texto del encabezado de cada
# columna usada contra lo que el motor espera encontrar ahí.
# ============================================================
def _norm_hdr(s):
    import unicodedata
    s = "".join(ch for ch in unicodedata.normalize("NFD", str(s or ""))
                if not unicodedata.combining(ch))
    return re.sub(r"\s+", " ", s).strip().lower()


def fila_encabezados(ws):
    """Fila de encabezados ('Denominación' y 'Estrato' en las columnas del mapa
    C), o None si la hoja no tiene esa estructura en absoluto; quien llama
    decide qué hacer con esa hoja (ejecutar.py la deja fuera del menú y avisa)."""
    for r in range(1, 11):
        if (_norm_hdr(ws.cell(r, C["denom"]).value) == "denominacion"
                and _norm_hdr(ws.cell(r, C["estrato"]).value) == "estrato"):
            return r
    return None


def validar_estructura(ws):
    """Verifica que los encabezados estén en las columnas que asume el mapa C.
    Devuelve lista de problemas (vacía si la estructura es la esperada)."""
    hdr_row = fila_encabezados(ws)
    if hdr_row is None:
        return [f"Hoja '{ws.title}': no se encontró la fila de encabezados "
                f"('Denominación' en la columna {C['denom']} y 'Estrato' en la {C['estrato']})."]

    # Fragmento esperado del encabezado por columna usada (cortos = coincidencia exacta)
    esperados = {
        C["ue"]: "unidades economicas",
        C["personal"]: "personal ocupado total",
        C["prod"]: "produccion bruta",
        C["rem"]: "remuneraciones",
        C["inf_ue"]: "informales",
        C["mujeres"]: "mujeres",
        C["hombres"]: "hombres",
        C["inf_pers"]: "personal ocupado informal",
        C["inf_muj"]: "mujeres informales",
        C["inf_hom"]: "hombres informales",
        C["disc_si_ue"]: "si contrataron",
        C["digital_si"]: "si",
        C["digital_no"]: "no",
        C["internet_si_ue"]: "si realizaron ventas",
        C["ing_total"]: "total de los ingresos",
        C["ing_no"]: "no realizaron ventas",
        C["ing_si"]: "si realizaron ventas",
        C["fin_si"]: "si",
    }
    problemas = []
    # Denominador del indicador 11 (columna N, 'disc_total_ue'). Su encabezado es solo
    # "Total", igual que el de la columna Q, y su sección (fila de arriba) dice solo
    # "Unidades económicas": ninguno basta. Se identifica por su sección de discapacidad:
    # N = "Total" EXACTO y la columna siguiente (O) = "No contrataron personal con
    # discapacidad"; P ("Sí contrataron…") se valida abajo. En la base real N = O + P
    # en las 168 filas leídas (2 oct 2026).
    col_n = C["disc_total_ue"]
    v_n = _norm_hdr(ws.cell(hdr_row, col_n).value)
    v_o = _norm_hdr(ws.cell(hdr_row, col_n + 1).value)
    if v_n != "total" or "no contrataron personal" not in v_o:
        problemas.append(f"Hoja '{ws.title}', columna {col_n}: se esperaba 'Total' (denominador "
                         f"del indicador 11) seguido de 'No contrataron personal con "
                         f"discapacidad'; dice '{v_n or '(vacío)'}' y '{v_o or '(vacío)'}'.")
    for col, frag in esperados.items():
        v = _norm_hdr(ws.cell(hdr_row, col).value)
        ok = (v == frag) if len(frag) <= 3 else (frag in v)
        if not ok:
            problemas.append(f"Hoja '{ws.title}', columna {col}: se esperaba un encabezado "
                             f"con '{frag}' y dice '{v or '(vacío)'}'.")
    # Columnas de tecnologías y de fuentes de financiamiento: texto completo
    for col, nombre in TECH_COLS + SOURCE_COLS:
        e, v = _norm_hdr(nombre), _norm_hdr(ws.cell(hdr_row, col).value)
        ok = bool(v) and (v == e or v.startswith(e[:25]) or e.startswith(v[:25]))
        if not ok and _es_equivalente(col, v):
            print(f"[AVISO] Hoja '{ws.title}', columna {col}: el encabezado dice "
                  f"'{v[:45]}' y se acepta como equivalente de "
                  f"'{nombre.strip()[:45]}' (equivalencia declarada en el motor).")
            ok = True
        if not ok:
            problemas.append(f"Hoja '{ws.title}', columna {col}: se esperaba "
                             f"'{nombre.strip()[:40]}...' y dice '{(v or '(vacío)')[:40]}'.")
    return problemas


def _es_equivalente(col, valor_norm):
    """¿El encabezado leído es una de las redacciones aceptadas para esa columna?"""
    for alias in EQUIVALENCIAS_ENCABEZADOS.get(col, []):
        a = _norm_hdr(alias)
        if valor_norm and (valor_norm == a or valor_norm.startswith(a[:25]) or a.startswith(valor_norm[:25])):
            return True
    return False

# ============================================================
# 2. ESTILOS
# ============================================================
FONT_NORMAL = Font(name="Arial", size=12)
FONT_BOLD = Font(name="Arial", size=12, bold=True)
FILL_HEADER = PatternFill(start_color="94DCF8", end_color="94DCF8", fill_type="solid")
FILL_TITLE = PatternFill(start_color="DDEBF7", end_color="DDEBF7", fill_type="solid")
FILL_TOTAL = PatternFill(start_color="EAF4FB", end_color="EAF4FB", fill_type="solid")
ALIGN_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
ALIGN_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
ALIGN_RIGHT = Alignment(horizontal="right", vertical="center", wrap_text=True)
BORDER = Border(
    left=Side(style="thin", color="BFBFBF"), right=Side(style="thin", color="BFBFBF"),
    top=Side(style="thin", color="BFBFBF"), bottom=Side(style="thin", color="BFBFBF")
)
PCT_FMT = "0.0"
NUM_FMT = "#,##0"
NUM_DEC_FMT = "#,##0.0"

# ============================================================
# 3. AUXILIARES
# ============================================================
def norm(x):
    return "" if x is None else re.sub(r"\s+", " ", str(x).strip())

def safe_name(text):
    """Convierte el nombre de industria en texto seguro para nombres de archivo."""
    text = norm(text) or "Industria"

    # Pendiente 9.12: quitar prefijos de orden en pestañas CE (1Juguete, 5Hule, etc.)
    text = re.sub(r"^\d+\s*", "", text)
    
    text = re.sub(r"[^A-Za-zÁÉÍÓÚÜÑáéíóúüñ0-9]+", "_", text)
    text = re.sub(r"_+", "_", text).strip("_")
    return text[:45] or "Industria"

def group_for(estrato):
    e = norm(estrato)
    if e in ["Hasta 2", "3 a 5", "De 6 a 10", ESTRATO_0A10]:
        return "Micros"
    if e == "De 11 a 50":
        return "Pequeñas"
    if e == "De 51 a 250":
        return "Medianas"
    if e == "De 251 y más":
        return "Grandes"
    if e == "Total de la actividad":
        return "Total"
    return ""

def label_fin(estrato):
    e = norm(estrato)
    return {
        "Hasta 2": "Hasta 2 (Micros)",
        "3 a 5": "3 a 5 (Micros)",
        "De 6 a 10": "De 6 a 10 (Micros)",
        ESTRATO_0A10: "0 a 10 (Micros)",
        "De 11 a 50": "11 a   50 (Pequeñas)",
        "De 51 a 250": "51 a 250  (Medianas)",
        "De 251 y más": "251 y más (Grandes empresas)",
    }.get(e, e)

def pct_value(num, den):
    """Porcentaje de las hojas FINALES con la misma regla que la fórmula
    =ROUND(num/den*100,1) de las hojas de cálculo (formula_pct): mitad hacia
    arriba, como Excel (_round_excel). Es la regla que publica la maqueta VF de
    Calzado (19 oct 2026): sus 4 cifras en las que round() de Python daba 0.1
    menos salen con esta regla (PLAN_EQUIPO 9.29).
    Falta el numerador o el denominador en la base (None): MARCA_FALTANTE; el
    indicador queda bloqueado y no se publica como 0.0 % (cero falso).
    Denominador 0 (sin universo): "#DIV/0!", que set_val deja como celda vacía."""
    if num is None or den is None:
        return MARCA_FALTANTE
    if den == 0:
        return "#DIV/0!"
    return _round_excel(num, den)

def pct_estrato(rec, num, den):
    """Porcentaje de un renglón de estrato en una hoja FINAL. Rasgo "estrato sin unidades
    económicas" (tutora, 3 nov 2026; marca aprobada en la nota del PR #118, pregunta 3): si
    las UE absolutas del renglón son 0 (cero real publicado por el INEGI, o el 0 que pone
    completar_estratos_vacios a un renglón vacío; decisión 6, 3 dic 2026), el porcentaje no
    tiene universo y lleva MARCA_NO_APLICABLE. Razón económica: no es 0 % (nadie dejó de
    vender ni de usar tecnología) ni un dato que falte; el estrato no existe en la unidad.
    Si UE falta (None) o es mayor que 0, pct_value. No se usa en el 01: ahí el % es la
    participación del estrato en el total, y 0 UE da un 0.0 % real."""
    if rec["ue"] == 0:
        return MARCA_NO_APLICABLE
    return pct_value(num, den)

# Columnas de las hojas "Tablas" del 06 y del 07, en el orden de sus encabezados.
COLUMNAS_TABLAS = ["Total de la actividad"] + STRATA

def por_estrato(rows, fn, columnas=None):
    """Valores de un bloque en el orden de `columnas` (por omisión COLUMNAS_TABLAS),
    buscando cada estrato por su NOMBRE. Si a un bloque le falta un estrato, su celda
    queda vacía (None): así ningún valor se recorre a la columna de otro estrato."""
    idx = {norm(r["estrato"]): r for r in rows}
    return [fn(idx[e]) if e in idx else None for e in (columnas or COLUMNAS_TABLAS)]


def filas_tema(b, claves):
    """Renglones con que se presenta un TEMA del bloque `b` (rasgo «micro solo en 0 a 10»,
    sección 1-bis). Si el bloque trae el renglón "0 a 10", ninguna de las tres micro tiene
    cifra en las `claves` del tema (su numerador) y "0 a 10" sí las tiene todas, devuelve
    Total, "0 a 10" y los estratos de 11 personas o más, en ese orden. En cualquier otro caso
    devuelve b["rows"] tal cual: así las industrias sin ese renglón no cambian."""
    filas = b["rows"]
    c10 = b.get("cero_a_diez")
    if c10 is None:
        return filas
    micros = [r for r in filas if norm(r["estrato"]) in MICRO]
    if any(r[k] is not None for r in micros for k in claves):
        return filas
    if any(c10[k] is None for k in claves):
        return filas
    return [filas[0], c10] + [r for r in filas[1:] if norm(r["estrato"]) not in MICRO]


def orden_estratos(filas):
    """Estratos (sin el Total) en el orden de presentación: STRATA_0A10 si las filas traen
    "0 a 10" (filas_tema), STRATA en otro caso."""
    return STRATA_0A10 if any(norm(r["estrato"]) == ESTRATO_0A10 for r in filas) else STRATA


def encabezado_tamanos(estratos):
    """Rótulo de tamaño (Micros, Pequeñas…) sobre cada columna de estrato de las tablas del 06
    y el 07: solo en la primera columna de cada tamaño; las demás, vacías (celdas de la
    misma fila de encabezado, como en la maqueta)."""
    out, previo = [], None
    for e in estratos:
        g = group_for(e)
        out.append(g if g != previo else "")
        previo = g
    return out


# Rasgo «informalidad solo en el total» (PLAN_EQUIPO 9.52 j; aprobación verbal de la tutora,
# 13 nov 2026, opción A sujeta a ajuste; acuerdo Lázaro–Alejandro del 17 nov 2026). Los Censos (C-8) solo cuentan como informales a unidades
# de hasta 5 personas ocupadas. Si el INEGI no publica la informalidad por estrato (tabulado 31
# de la industria gráfica: solo el total y "0 a 10"), los informales de "Hasta 5" son TODOS los
# informales de la unidad: se toma la cifra del Total de la actividad (cifra DERIVADA por
# definición censal, no una suma). El denominador sigue siendo Hasta 2 + 3 a 5 del estrato
# (tabulado 37). Se detecta en los datos, nunca por el nombre de la industria.
CAMPOS_INFORMALIDAD = ("inf_ue", "inf_pers", "inf_muj", "inf_hom")


def informalidad_solo_en_total(b):
    """True si el bloque `b` trae la informalidad solo en el total: las cuatro cifras de
    informalidad del Total de la actividad existen, Hasta 2 y 3 a 5 tienen renglón pero no traen
    ninguna, y ningún estrato de 6 personas o más trae una cifra distinta de 0 (la definición
    censal no admite informales ahí). Con las micro separadas (las demás industrias), False."""
    idx = {norm(r["estrato"]): r for r in b["rows"]}
    total = b["rows"][0]
    micros = [idx.get(e) for e in ("Hasta 2", "3 a 5")]
    if any(m is None for m in micros) or any(total[k] is None for k in CAMPOS_INFORMALIDAD):
        return False
    if any(m[k] is not None for m in micros for k in CAMPOS_INFORMALIDAD):
        return False
    return all(idx[e][k] in (None, 0) for e in STRATA[2:] if e in idx for k in CAMPOS_INFORMALIDAD)


def grupo_final(rec):
    """Tamaño que se escribe junto al estrato en las hojas finales verticales: solo en el
    primer estrato de cada tamaño (Hasta 2 o "0 a 10", De 11 a 50, De 51 a 250, De 251 y más)."""
    return rec["grupo"] if norm(rec["estrato"]) in ["Hasta 2", ESTRATO_0A10, "De 11 a 50", "De 51 a 250", "De 251 y más"] else ""

def formula_pct(num_ref, den_ref):
    # No usar IFERROR/SI.ERROR. Si el denominador es cero, Excel mostrará #DIV/0!.
    return f"=ROUND({num_ref}/{den_ref}*100,1)"

def formula_o_faltante(formula, *insumos):
    """La fórmula de una hoja de CÁLCULO, o MARCA_FALTANTE en su lugar si falta alguno de
    los insumos de la base que lee: Excel tomaría la celda vacía como 0 y mostraría un
    0 % (o una suma) que la base no publica."""
    return MARCA_FALTANTE if any(v is None for v in insumos) else formula

def suma_o_faltante(valores):
    """Suma de cifras de la base; si falta alguna (None), la suma también falta: no se
    completa con 0. Cifra DERIVADA: la usan el "Hasta 5" del 05 y del 12 y sumar_bloques
    (industria integrada)."""
    valores = list(valores)
    return None if any(v is None for v in valores) else sum(valores)

def set_val(cell, val, numfmt=PCT_FMT):
    # Hojas FINALES: un porcentaje sin universo (denominador 0) en un estrato CON
    # unidades económicas queda como celda VACÍA, no como el error #DIV/0! (no es 0 %;
    # mismo criterio que el Excel MIP, PLAN_EQUIPO 5.2, y el Word, prompt 05, 9.25 d).
    # El estrato SIN unidades llega ya con MARCA_NO_APLICABLE (pct_estrato) y se
    # escribe tal cual. Las hojas de CÁLCULO conservan su fórmula ROUND(...), que sí
    # muestra #DIV/0! para que se vea la división (ver formula_pct).
    if val == "#DIV/0!":
        cell.value = None
    else:
        cell.value = val
        if numfmt:
            cell.number_format = numfmt

def style_cell(cell, bold=False, fill=None, align=None, numfmt=None, border=True):
    cell.font = FONT_BOLD if bold else FONT_NORMAL
    cell.alignment = align or ALIGN_LEFT
    if fill:
        cell.fill = fill
    if numfmt:
        cell.number_format = numfmt
    if border:
        cell.border = BORDER

def title(ws, row, col, text, last_col=None):
    if last_col and last_col > col:
        ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=last_col)
    style_cell(ws.cell(row, col, text), bold=True, fill=FILL_TITLE, align=ALIGN_LEFT, border=False)

def headers(ws, row, vals, start_col=1):
    for i, h in enumerate(vals, start_col):
        style_cell(ws.cell(row, i, h), bold=True, fill=FILL_HEADER, align=ALIGN_CENTER)

def finish_workbook(wb):
    try:
        wb.calculation.fullCalcOnLoad = True
        wb.calculation.forceFullCalc = True
        wb.calculation.calcMode = "auto"
    except Exception:
        pass
    for ws in wb.worksheets:
        for r in range(1, ws.max_row + 1):
            ws.row_dimensions[r].height = 24
        for c in range(1, ws.max_column + 1):
            letter = get_column_letter(c)
            max_len = 0
            for cell in ws[letter]:
                if cell.value is not None:
                    max_len = max(max_len, len(str(cell.value)))
            ws.column_dimensions[letter].width = min(max(max_len + 3, 12), 70)

# Columnas numéricas que lee read_blocks_ws, para registrar sus celdas vacías (CE7).
CAMPOS_ABSOLUTOS = ["ue", "personal", "prod", "inf_ue", "inf_pers", "inf_muj", "inf_hom",
                    "mujeres", "hombres", "disc_total_ue", "disc_si_ue", "digital_si",
                    "digital_no", "internet_si_ue", "ing_total", "ing_no", "ing_si", "fin_si"]
COLUMNAS_LEIDAS = ([(k, C[k]) for k in CAMPOS_ABSOLUTOS]
                   + [(f"tecnología: {TECH_NAMES[i]}", col) for i, (col, _) in enumerate(TECH_COLS)]
                   + [(f"fuente: {SOURCE_NAMES[i]}", col) for i, (col, _) in enumerate(SOURCE_COLS)])

def first_activity_label(block):
    """Devuelve la denominación tal como aparece en el archivo base, sin hardcodear industria."""
    return block["denom_source"]

# ============================================================
# 3-bis. RASGO «ESTRATO VACÍO SIN UNIDADES» (decisión 6 de la tutora, 3 dic 2026; decisiones
# D1 y D2 de Alejandro, 7 dic 2026)
# Caso que lo originó: Hule, clase 326212, renglón "De 251 y más" vacío en la base, con los
# otros cinco estratos sumando las 53 unidades del Total. Respuesta de la tutora: «Se pone
# cero dentro del programa, no hay unidades de ese tamaño». La base NO se toca (datos/ es de
# solo lectura); el 0 lo pone el programa al leerla y es una CIFRA DERIVADA.
# Razón económica: si los estratos que sí traen cifras ya suman el Total en unidades
# económicas, personal ocupado y producción bruta (con los decimales que publica el INEGI,
# ver DECIMALES_CUADRE_ESTRATO_VACIO), no queda ninguna unidad, persona
# ni peso para el renglón vacío; sus cifras solo pueden ser 0. Es el mismo caso que las bases
# que ya traen el renglón en ceros (Calzado 316214 y 316219, Cemento 327399, Mezcal 312145).
# Si una sola condición falla, el renglón sigue como faltante (MARCA_FALTANTE) y bloquea lo
# que lo usa: un renglón vacío sin esa prueba puede ser confidencialidad o un error de captura.
# ============================================================
# Variables que deben cuadrar (decisión D2): las tres que publica el tabulado 37 para cada
# estrato y que suman el Total.
CAMPOS_CUADRE_ESTRATO_VACIO = ("ue", "personal", "prod")
# Cómo se comparan (D2 ajustada por Alejandro el 9 dic 2026, la misma regla que el generador
# del libro de Censos, #151, y la auditoría de Excel contra Python): suma de los estratos y
# Total se redondean los dos a 3 decimales antes de compararlos, round(suma, 3) == round(total,
# 3). Razón: el INEGI publica la producción bruta en millones de pesos con 3 decimales y las
# unidades y el personal en enteros (a los que el redondeo no les cambia nada). Comparar en
# float rechazaría cuadres verdaderos por el error de la última cifra binaria: en Construcción,
# subsector 237, «De 11 a 50», 7434.759 + 5923.308 + 22438.782 + 19556.092 da 55352.941 en
# decimal y 55352.941000000006 sumando en float una por una (como Excel o el sum() de Python
# anterior a 3.12; el de 3.12 o posterior compensa ese caso, no todos). Una diferencia
# publicada de 0.001 sigue sin cuadrar: el redondeo no oculta diferencias verdaderas.
DECIMALES_CUADRE_ESTRATO_VACIO = 3
_ETIQUETAS_CUADRE = {"ue": "unidades económicas", "personal": "personal ocupado",
                     "prod": "producción bruta"}


def _es_cifra(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def _cifra_texto(v):
    """Cifra de la base tal cual para un mensaje: entera sin decimales, decimal completa."""
    return str(int(v)) if float(v).is_integer() else repr(v)


def _renglon_vacio(rec):
    """True si TODAS las columnas que lee el motor (COLUMNAS_LEIDAS) vienen vacías."""
    return (all(rec[k] is None for k in CAMPOS_ABSOLUTOS)
            and all(v is None for v in rec["tech"]) and all(v is None for v in rec["sources"]))


def _renglon_ausente(e):
    """Renglón del estrato `e` que la base no trae (D3): todas sus columnas vacías (None, sin
    dato), igual que un renglón vacío de la base. No es una cifra: completar_estratos_vacios
    decide después si vale 0 (cuadre) o sigue como faltante."""
    rec = {"estrato": e, "grupo": group_for(e)}
    rec.update({k: None for k in CAMPOS_ABSOLUTOS})
    rec["tech"] = [None] * len(TECH_COLS)
    rec["sources"] = [None] * len(SOURCE_COLS)
    return rec


def completar_estratos_vacios(b):
    """Aplica el rasgo «estrato vacío sin unidades» a UN bloque recién leído. Un renglón de
    estrato (de b["rows"]; nunca el Total ni "0 a 10") con todas sus columnas vacías pasa a 0
    en todas sus variables si se cumple TODO lo siguiente:
      1. el Total de la actividad trae unidades económicas, personal ocupado y producción bruta;
      2. todos los demás estratos (los que no vienen vacíos) traen esas tres cifras;
      3. esos estratos suman el Total en las tres, con suma y Total redondeados los dos a 3
         decimales, los que publica el INEGI (sin otra tolerancia; DECIMALES_CUADRE_ESTRATO_VACIO);
      4. el bloque no trae un renglón «Estratos Agrupados» ni «99) Todos».
    Con dos o más renglones vacíos se ponen todos en 0 (decisión D1): si los demás ya suman el
    Total, ninguna cifra puede ser negativa y todos valen 0.
    Un estrato SIN renglón (la base no lo trae; decisión D3 de Alejandro, 14 dic 2026, caso
    Gráfica 323120) se agrega primero como renglón vacío (_renglon_ausente), en su lugar de
    STRATA, y sigue la MISMA regla: 0 si cuadra, faltante si no. Razón: que la base limpia no
    escriba un renglón sin ninguna cifra (generar_base_limpia.py, regla d) no dice nada más que
    un renglón vacío; así las hojas finales traen siempre los seis estratos (en blanco si
    faltan) y las gráficas y oraciones los tratan igual. Sus estratos quedan en
    b["estratos_sin_renglon"]; sus celdas no se avisan una por una (un aviso por estrato).
    Los estratos ausentes se completan solo si el bloque no trae «Estratos Agrupados» ni
    «99) Todos» (regla 4): con estratos agrupados, el que falta está dentro del grupo, no es
    un estrato sin renglón. Si el bloque trae «0 a 10» (sección 1-bis), los estratos esperados
    son los de STRATA_0A10 (no se agregan las tres micro) y «0 a 10» queda después del Total;
    un renglón que no es de STRATA ni «0 a 10» (por ejemplo, «Estratos Agrupados») va al final
    y nunca se pone en 0 (revisión de Lázaro al #168, 15 dic 2026).
    Si aplica: escribe los 0, quita sus celdas de b["vacios"] (ya no son faltantes) y deja en
    b["estratos_vacios_cero"] (estrato, fila de la base o None sin renglón, cuadre) para la
    hoja Fuente y la validación. Si hay renglones vacíos y no aplica, deja el motivo en
    b["estratos_vacios_sin_cero"] y los renglones siguen como faltantes. Devuelve el bloque."""
    rows = b["rows"]
    if not rows or norm(rows[0]["estrato"]) != "Total de la actividad":
        return b
    # Regla 4: el renglón agrupado puede venir en no_reconocidos (así lo deja read_blocks_ws) o
    # entre los renglones del bloque.
    agrupados = [str(t).strip() for t in ([t for _c, t in b.get("no_reconocidos", [])]
                                          + [r["estrato"] for r in rows[1:]])
                 if "agrupad" in str(t).lower() or "todos" in str(t).lower()]
    presentes = {norm(r["estrato"]) for r in rows[1:]}
    esperados = STRATA_0A10 if ESTRATO_0A10 in presentes else STRATA
    ausentes = [] if agrupados else [e for e in esperados if e not in presentes]
    if ausentes:
        orden = [ESTRATO_0A10] + STRATA
        rows[1:] = sorted(rows[1:] + [_renglon_ausente(e) for e in ausentes],
                          key=lambda r: (orden.index(norm(r["estrato"]))
                                         if norm(r["estrato"]) in orden else len(orden)))
        b["estratos_sin_renglon"] = ausentes
    vacios = [r for r in rows[1:] if norm(r["estrato"]) in STRATA and _renglon_vacio(r)]
    if not vacios:
        return b
    nombres = [norm(r["estrato"]) for r in vacios]
    filas = {}
    for celda, _var, e in b.get("vacios", []):
        filas.setdefault(e, int(re.sub(r"\D", "", celda)))
    total, otros = rows[0], [r for r in rows[1:] if not any(r is v for v in vacios)]
    motivo = None
    if agrupados:
        motivo = f"el bloque trae el renglón «{agrupados[0]}» (estratos agrupados por confidencialidad)"
    else:
        for k in CAMPOS_CUADRE_ESTRATO_VACIO:
            etiqueta = _ETIQUETAS_CUADRE[k]
            if not _es_cifra(total[k]):
                motivo = f"el Total no trae {etiqueta}"
            elif any(not _es_cifra(r[k]) for r in otros):
                motivo = f"otro estrato no trae {etiqueta}"
            else:
                suma = round(sum(r[k] for r in otros), DECIMALES_CUADRE_ESTRATO_VACIO)
                tot = round(total[k], DECIMALES_CUADRE_ESTRATO_VACIO)
                if suma != tot and ausentes:
                    # Sin cifras (D3): un estrato que la base no trae puede ser confidencial (323120);
                    # suma y Total juntos dejarían despejar lo que el INEGI protege (Lic., 10 dic 2026).
                    motivo = (f"los demás estratos no suman el Total de {etiqueta} (comparados con "
                              f"{DECIMALES_CUADRE_ESTRATO_VACIO} decimales)")
                elif suma != tot:
                    motivo = (f"los demás estratos suman {_cifra_texto(suma)} de {etiqueta} y el Total "
                              f"es {_cifra_texto(tot)} (comparados con "
                              f"{DECIMALES_CUADRE_ESTRATO_VACIO} decimales)")
            if motivo:
                break
    if motivo:
        b["estratos_vacios_sin_cero"] = [(e, filas.get(e), motivo) for e in nombres]
        return b
    cuadre = {k: total[k] for k in CAMPOS_CUADRE_ESTRATO_VACIO}
    for r in vacios:
        for k in CAMPOS_ABSOLUTOS:
            r[k] = 0
        r["tech"] = [0] * len(r["tech"])
        r["sources"] = [0] * len(r["sources"])
    b["vacios"] = [v for v in b.get("vacios", []) if v[2] not in nombres]
    b["estratos_vacios_cero"] = [(e, filas.get(e), cuadre) for e in nombres]
    return b


def donde_estrato_vacio(b, e, fila):
    """'(hoja …, fila … de la base): el renglón viene vacío en la base' o, si la base no trae
    el renglón (D3), '(hoja …): la base no trae el renglón'. Para la nota y la validación."""
    if e in b.get("estratos_sin_renglon", []):
        return f"(hoja '{b.get('hoja')}'): la base no trae el renglón"
    return f"(hoja '{b.get('hoja')}', fila {fila} de la base): el renglón viene vacío en la base"


def nota_estratos_vacios_cero(b):
    """Texto de una línea por renglón al que se aplicó el rasgo (hoja Fuente y validación)."""
    textos = []
    for e, fila, cuadre in b.get("estratos_vacios_cero", []):
        sumas = ", ".join(f"{_ETIQUETAS_CUADRE[k]} ({_cifra_texto(v)})" for k, v in cuadre.items())
        textos.append(
            f"'{b['title']}', estrato '{e}' {donde_estrato_vacio(b, e, fila)} "
            f"y los demás estratos suman el Total en {sumas} (comparados con "
            f"{DECIMALES_CUADRE_ESTRATO_VACIO} decimales, los que publica el INEGI), sin estratos "
            f"agrupados. El programa lo toma como estrato sin unidades económicas: todas sus "
            f"variables valen 0 (cifra derivada) y sus porcentajes llevan «{MARCA_NO_APLICABLE}». "
            f"Decisión 6 de la tutora, 3 dic 2026. La base no se modifica.")
    return textos

# ============================================================
# 4. LECTURA DEL ARCHIVO BASE
# ============================================================
def read_blocks_ws(ws, sheetname, single_sheet=False):
    """Lee UNA hoja (una industria) y arma sus bloques.

    Un bloque nuevo inicia en CUALQUIER fila cuya Denominación no esté vacía y
    cuyo Estrato sea 'Total de la actividad'. Gracias a esto se detectan por
    igual Rama, Clase, Subsector y los renglones de 'Suma de...' (el total de la
    industria), sin importar el nivel de agregación. Las filas de estrato
    (Hasta 2, 3 a 5, ... , De 251 y más) se cuelgan del bloque abierto.
    Un renglón con el estrato "0 a 10" (rasgo «micro solo en 0 a 10», sección 1-bis) se
    guarda aparte, en b["cero_a_diez"], y NO entra a b["rows"]: solo lo usan los temas
    que lo piden (filas_tema). Sus celdas vacías no se registran como faltantes: ese
    renglón solo trae las cifras que el INEGI publica en "0 a 10".
    Al cerrar cada bloque se aplica el rasgo «estrato vacío sin unidades»
    (completar_estratos_vacios, sección 3-bis).
    """
    industry = str(ws.cell(1, 2).value or sheetname or "Industria").strip()
    # Con una sola hoja se respeta INDUSTRIA_CORTA; con varias, manda la pestaña.
    short = safe_name((INDUSTRIA_CORTA if single_sheet else "") or sheetname or industry)
    blocks = []
    current = None

    for r in range(1, ws.max_row + 1):
        denom = ws.cell(r, C["denom"]).value
        estrato = ws.cell(r, C["estrato"]).value
        if norm(denom) and norm(estrato) == "Total de la actividad":
            if current:
                blocks.append(completar_estratos_vacios(current))
            d = norm(denom)
            # "vacios" y "no_reconocidos": metadatos para verificar_ce (CE7). Una celda
            # vacía se lee como None (MARCA_FALTANTE), NUNCA como 0: el cero real llega
            # como 0 numérico. Queda registrada para avisarlo. Los generadores no leen
            # estas llaves.
            current = {"denom_source": d, "title": d, "rows": [], "hoja": ws.title,
                       "vacios": [], "no_reconocidos": []}
            e = "Total de la actividad"
        elif current and estrato is not None and norm(estrato) in STRATA:
            e = norm(estrato)
        elif current and PATRON_0A10.match(norm(estrato)) and "cero_a_diez" not in current:
            e = ESTRATO_0A10
        else:
            if current and norm(estrato):
                current["no_reconocidos"].append(
                    (f"{get_column_letter(C['estrato'])}{r}", str(estrato).strip()))
            continue
        if e != ESTRATO_0A10:
            for nombre, col in COLUMNAS_LEIDAS:
                if ws.cell(r, col).value is None:
                    current["vacios"].append((f"{get_column_letter(col)}{r}", nombre, e))

        rec = {
            "estrato": e, "grupo": group_for(e),
            "ue": ws.cell(r, C["ue"]).value,
            "personal": ws.cell(r, C["personal"]).value,
            "prod": ws.cell(r, C["prod"]).value,
            "inf_ue": ws.cell(r, C["inf_ue"]).value,
            "inf_pers": ws.cell(r, C["inf_pers"]).value,
            "inf_muj": ws.cell(r, C["inf_muj"]).value,
            "inf_hom": ws.cell(r, C["inf_hom"]).value,
            "mujeres": ws.cell(r, C["mujeres"]).value,
            "hombres": ws.cell(r, C["hombres"]).value,
            "disc_total_ue": ws.cell(r, C["disc_total_ue"]).value,
            "disc_si_ue": ws.cell(r, C["disc_si_ue"]).value,
            "digital_si": ws.cell(r, C["digital_si"]).value,
            "digital_no": ws.cell(r, C["digital_no"]).value,
            "tech": [ws.cell(r, col).value for col, _ in TECH_COLS],
            "internet_si_ue": ws.cell(r, C["internet_si_ue"]).value,
            "ing_total": ws.cell(r, C["ing_total"]).value,
            "ing_no": ws.cell(r, C["ing_no"]).value,
            "ing_si": ws.cell(r, C["ing_si"]).value,
            "fin_si": ws.cell(r, C["fin_si"]).value,
            "sources": [ws.cell(r, col).value for col, _ in SOURCE_COLS],
        }
        if e == ESTRATO_0A10:
            current["cero_a_diez"] = rec
        else:
            current["rows"].append(rec)

    if current:
        blocks.append(completar_estratos_vacios(current))
    return industry, short, blocks

# ============================================================
# 5. GENERADORES DE ARCHIVOS
# ============================================================
def make_estratos(blocks, industry, short):
    filename = f"01_Estratos_{short}_COMPLETO_Formateado.xlsx"
    wb = Workbook(); ws = wb.active; ws.title = "TablasCon100"
    wbc = wb.create_sheet("BaseCalcEstratos"); wv = wb.create_sheet("Rama_y_clases_detectadas")
    row = 1
    for b in blocks:
        title(ws, row, 1, b["title"], 5); row += 1
        headers(ws, row, ["Grupos", "Estrato", "Unidades económicas", "Personal ocupado", "Producción bruta"]); row += 1
        for col, val in enumerate(["Total", "", 100, 100, 100], 1):
            style_cell(ws.cell(row, col, val), bold=True, fill=FILL_TOTAL, align=ALIGN_RIGHT if col >= 3 else ALIGN_LEFT, numfmt=PCT_FMT if col >= 3 else None)
        row += 1; total = b["rows"][0]
        for rec in b["rows"][1:]:
            style_cell(ws.cell(row, 1, rec["grupo"])); style_cell(ws.cell(row, 2, norm(rec["estrato"])))
            for col, key in zip([3, 4, 5], ["ue", "personal", "prod"]):
                set_val(ws.cell(row, col), pct_value(rec[key], total[key])); style_cell(ws.cell(row, col), align=ALIGN_RIGHT, numfmt=PCT_FMT)
            row += 1
        row += 2
    row = 1
    for b in blocks:
        title(wbc, row, 1, b["title"], 8); row += 1
        headers(wbc, row, ["Grupos", "Estrato", "Total de Unidades económicas", "Personal ocupado total", "Producción bruta Millones de pesos", "Unidades económicas %", "Personal ocupado %", "Producción bruta %"]); row += 1
        total_row = row
        vals = ["Total", "Total de la actividad", b["rows"][0]["ue"], b["rows"][0]["personal"], b["rows"][0]["prod"], 100, 100, 100]
        for col, val in enumerate(vals, 1):
            style_cell(wbc.cell(row, col, val), bold=True, fill=FILL_TOTAL, align=ALIGN_RIGHT if col >= 3 else ALIGN_LEFT, numfmt=PCT_FMT if col >= 6 else (NUM_DEC_FMT if col == 5 else (NUM_FMT if col >= 3 else None)))
        row += 1
        for rec in b["rows"][1:]:
            vals = [rec["grupo"], norm(rec["estrato"]), rec["ue"], rec["personal"], rec["prod"]]
            for col, val in enumerate(vals, 1):
                style_cell(wbc.cell(row, col, val), align=ALIGN_RIGHT if col >= 3 else ALIGN_LEFT, numfmt=NUM_DEC_FMT if col == 5 else (NUM_FMT if col >= 3 else None))
            tot = b["rows"][0]
            wbc.cell(row, 6).value = formula_o_faltante(formula_pct(f"C{row}", f"$C${total_row}"), rec["ue"], tot["ue"])
            wbc.cell(row, 7).value = formula_o_faltante(formula_pct(f"D{row}", f"$D${total_row}"), rec["personal"], tot["personal"])
            wbc.cell(row, 8).value = formula_o_faltante(formula_pct(f"E{row}", f"$E${total_row}"), rec["prod"], tot["prod"])
            for c in [6, 7, 8]: style_cell(wbc.cell(row, c), align=ALIGN_RIGHT, numfmt=PCT_FMT)
            row += 1
        row += 2
    headers(wv, 1, ["Orden", "Denominación detectada", "UE total", "Personal total", "Producción bruta total"])
    for i, b in enumerate(blocks, 2):
        vals = [i - 1, b["title"], b["rows"][0]["ue"], b["rows"][0]["personal"], b["rows"][0]["prod"]]
        for c, val in enumerate(vals, 1): style_cell(wv.cell(i, c, val), align=ALIGN_RIGHT if c != 2 else ALIGN_LEFT, numfmt=NUM_DEC_FMT if c == 5 else (NUM_FMT if c in [1, 3, 4] else None))
    hoja_importancia_clases(wb, blocks)      # E13 (sección 5b)
    hoja_oraciones(wb, blocks)               # E11 (sección 5b)
    finish_workbook(wb); wb.save(filename); return filename

def make_indicator(blocks, filename, title_text, value_key, den_key, pct_header):
    """02, 03 y 04: un porcentaje por estrato. Los renglones de cada bloque son los de
    filas_tema con el numerador como clave: "0 a 10" en lugar de las micro si la base solo
    publica el tema así (sección 1-bis)."""
    wb = Workbook(); calc = wb.active; calc.title = "Calc"; final = wb.create_sheet("Hoja1")
    row = 1
    for b in blocks:
        title(calc, row, 1, b["title"], 5); row += 1
        headers(calc, row, ["Grupos", "Estrato", "Denominador", "Numerador", pct_header]); row += 1
        for rec in filas_tema(b, (value_key,)):
            vals = ["" if rec["estrato"] == "Total de la actividad" else rec["grupo"], "Total" if rec["estrato"] == "Total de la actividad" else rec["estrato"], rec[den_key], rec[value_key]]
            for c, val in enumerate(vals, 1): style_cell(calc.cell(row, c, val), align=ALIGN_RIGHT if c >= 3 else ALIGN_LEFT, numfmt=NUM_FMT if c >= 3 else None)
            calc.cell(row, 5).value = formula_o_faltante(formula_pct(f"D{row}", f"C{row}"), rec[value_key], rec[den_key]); style_cell(calc.cell(row, 5), align=ALIGN_RIGHT, numfmt=PCT_FMT)
            row += 1
        row += 2
    row = 1; title(final, row, 1, title_text, 4); row += 1
    for b in blocks:
        title(final, row, 1, b["title"], 4); row += 1
        headers(final, row, ["Grupos", "Estrato", pct_header]); row += 1
        for rec in filas_tema(b, (value_key,)):
            g = "" if rec["estrato"] == "Total de la actividad" else grupo_final(rec)
            estr = "Total" if rec["estrato"] == "Total de la actividad" else rec["estrato"]
            style_cell(final.cell(row, 1, g)); style_cell(final.cell(row, 2, estr))
            set_val(final.cell(row, 3), pct_estrato(rec, rec[value_key], rec[den_key])); style_cell(final.cell(row, 3), align=ALIGN_RIGHT, numfmt=PCT_FMT)
            row += 1
        row += 2
    finish_workbook(wb); wb.save(filename); return filename

def make_uso_tics(blocks, short): return make_indicator(blocks, f"02_Uso_de_TICs_{short}.xlsx", "Uso de TICs", "digital_si", "ue", "Sí")
def make_ventas_internet(blocks, short): return make_indicator(blocks, f"03_Ventas_internet_{short}.xlsx", "Ventas internet", "internet_si_ue", "ue", "%")
def make_financiamiento(blocks, short): return make_indicator(blocks, f"04_Financiamiento_{short}.xlsx", "Financiamiento", "fin_si", "ue", "Sí")

def make_ue_informales(blocks, short):
    filename = f"05_UE_informales_{short}.xlsx"
    wb = Workbook(); bc = wb.active; bc.title = "BaseCalc"; tab = wb.create_sheet("Tabla")
    headers(bc, 2, ["Denominación", "Estrato", "Total de Unidades económicas", "Unidades económicas Informales", "%"], 2)
    row = 3; summary = []
    for b in blocks:
        start = row
        # Estratos micro seleccionados por NOMBRE, no por posición: si una base
        # viniera con estratos suprimidos, no debe tomarse otro renglón en su lugar.
        micros = [rec for rec in b["rows"][1:] if norm(rec["estrato"]) in ("Hasta 2", "3 a 5")]
        style_cell(bc.cell(row, 2, b["title"])); style_cell(bc.cell(row, 3, "Total de la actividad"))
        style_cell(bc.cell(row, 4, b["rows"][0]["ue"]), align=ALIGN_RIGHT, numfmt=NUM_FMT); style_cell(bc.cell(row, 5, b["rows"][0]["inf_ue"]), align=ALIGN_RIGHT, numfmt=NUM_FMT); row += 1
        for rec in micros:
            style_cell(bc.cell(row, 3, rec["estrato"])); style_cell(bc.cell(row, 4, rec["ue"]), align=ALIGN_RIGHT, numfmt=NUM_FMT); style_cell(bc.cell(row, 5, rec["inf_ue"]), align=ALIGN_RIGHT, numfmt=NUM_FMT); row += 1
        style_cell(bc.cell(row, 3, "Hasta 5"), bold=True, fill=FILL_TOTAL)
        # "Hasta 5" = Hasta 2 + 3 a 5 (cifra DERIVADA). Si falta un sumando, falta la suma.
        # Con la informalidad solo en el total, los informales de "Hasta 5" son los del Total
        # (informalidad_solo_en_total; la celda apunta al renglón del Total).
        solo_total = informalidad_solo_en_total(b)
        ue_h5 = suma_o_faltante(r["ue"] for r in micros)
        inf_h5 = b["rows"][0]["inf_ue"] if solo_total else suma_o_faltante(r["inf_ue"] for r in micros)
        if micros:
            bc.cell(row, 4).value = formula_o_faltante(f"=SUM(D{start+1}:D{start+len(micros)})", ue_h5)
            bc.cell(row, 5).value = (f"=E{start}" if solo_total else
                                     formula_o_faltante(f"=SUM(E{start+1}:E{start+len(micros)})", inf_h5))
            bc.cell(row, 6).value = formula_o_faltante(formula_pct(f"E{row}", f"D{row}"), ue_h5, inf_h5)
        for c in [4, 5, 6]: style_cell(bc.cell(row, c), bold=True, fill=FILL_TOTAL, align=ALIGN_RIGHT, numfmt=PCT_FMT if c == 6 else NUM_FMT)
        summary.append((b["title"], pct_value(inf_h5, ue_h5)))
        row += 2
    headers(tab, 1, ["Denominación", "%"])
    for r, (den, val) in enumerate(summary, 2): style_cell(tab.cell(r, 1, den)); set_val(tab.cell(r, 2), val); style_cell(tab.cell(r, 2), align=ALIGN_RIGHT, numfmt=PCT_FMT)
    finish_workbook(wb); wb.save(filename); return filename

def make_cuales_tics(blocks, short):
    filename = f"06_Cuales_TICs_{short}.xlsx"
    wb = Workbook(); wb.remove(wb.active); base = wb.create_sheet("Base"); calc = wb.create_sheet("Calc"); tab = wb.create_sheet("Tablas")
    row_b = 2; row_c = 2; title(calc, 1, 1, "UE que Utilizaron algún tipo de tecnología digital", 10)
    for b in blocks:
        title(base, row_b, 2, b["title"], 14); title(calc, row_c, 2, b["title"], 23)
        headers(base, row_b + 1, ["Estrato", "Unidades económicas", "Sí", "No "] + TECH_NAMES, 2)
        headers(calc, row_c + 1, ["Estrato", "Unidades económicas", "Sí"] + TECH_NAMES + ["Sí"] + TECH_NAMES, 2)
        for i, rec in enumerate(filas_tema(b, ("digital_si",))):
            rb = row_b + 2 + i; rc = row_c + 2 + i
            for c, val in enumerate([rec["estrato"], rec["ue"], rec["digital_si"], rec["digital_no"]] + rec["tech"], 2): style_cell(base.cell(rb, c, val), align=ALIGN_RIGHT if c >= 3 else ALIGN_LEFT, numfmt=NUM_FMT if c >= 3 else None)
            for c, val in enumerate([rec["estrato"], rec["ue"], rec["digital_si"]] + rec["tech"], 2): style_cell(calc.cell(rc, c, val), align=ALIGN_RIGHT if c >= 3 else ALIGN_LEFT, numfmt=NUM_FMT if c >= 3 else None)
            calc.cell(rc, 14).value = formula_o_faltante(formula_pct(f"D{rc}", f"$D{rc}"), rec["digital_si"]); style_cell(calc.cell(rc, 14), align=ALIGN_RIGHT, numfmt=PCT_FMT)
            for i, ac in enumerate(range(5, 14)):
                fc = 15 + i                     # columna del % de la tecnología i (insumo: columna ac)
                calc.cell(rc, fc).value = formula_o_faltante(formula_pct(f"{get_column_letter(ac)}{rc}", f"$D{rc}"), rec["tech"][i], rec["digital_si"]); style_cell(calc.cell(rc, fc), align=ALIGN_RIGHT, numfmt=PCT_FMT)
        row_b += 10; row_c += 10
    for b, start in zip(blocks, [2 + i * 9 for i in range(len(blocks))]):
        filas = filas_tema(b, ("digital_si",)); estratos = orden_estratos(filas)
        title(tab, 2, start, b["title"], start + 1 + len(estratos)); headers(tab, 3, ["Tipo de TIC´s", "Total de la actividad"] + encabezado_tamanos(estratos), start)
        for off, h in enumerate(["", ""] + estratos):
            if h: style_cell(tab.cell(4, start + off, h), bold=True, fill=FILL_HEADER, align=ALIGN_CENTER)
        vals = {name: por_estrato(filas, lambda rec, i=i: pct_estrato(rec, rec["tech"][i], rec["digital_si"]),
                                  ["Total de la actividad"] + estratos)
                for i, name in enumerate(TECH_NAMES)}
        order = sorted(TECH_NAMES, key=lambda nm: (-(vals[nm][0] if isinstance(vals[nm][0], (int, float)) else -999), TECH_NAMES.index(nm)))
        for r, name in enumerate(order, 5):
            style_cell(tab.cell(r, start, name))
            for off, val in enumerate(vals[name], 1): set_val(tab.cell(r, start + off), val); style_cell(tab.cell(r, start + off), align=ALIGN_RIGHT, numfmt=PCT_FMT)
    finish_workbook(wb); wb.save(filename); return filename

def make_fuentes_financiamiento(blocks, short):
    filename = f"07_Fuentes_financiamiento_{short}.xlsx"
    wb = Workbook(); wb.remove(wb.active); bc = wb.create_sheet("BaseCalc"); tab = wb.create_sheet("Tablas")
    bc.merge_cells(start_row=2, start_column=5, end_row=2, end_column=17); bc.merge_cells(start_row=2, start_column=18, end_row=2, end_column=30)
    style_cell(bc.cell(2, 5, "Fuente de financiamiento"), bold=True, fill=FILL_HEADER, align=ALIGN_CENTER); style_cell(bc.cell(2, 18, "Fuente de financiamiento"), bold=True, fill=FILL_HEADER, align=ALIGN_CENTER)
    headers(bc, 3, ["Denominación", "Estrato", "Sí"] + SOURCE_NAMES + SOURCE_NAMES, 2)
    row = 4
    for b in blocks:
        for rec in filas_tema(b, ("fin_si",)):
            if rec is b["rows"][0]: style_cell(bc.cell(row, 2, b["title"]))
            style_cell(bc.cell(row, 3, rec["estrato"])); style_cell(bc.cell(row, 4, rec["fin_si"]), align=ALIGN_RIGHT, numfmt=NUM_FMT)
            for c, val in enumerate(rec["sources"], 5): style_cell(bc.cell(row, c, val), align=ALIGN_RIGHT, numfmt=NUM_FMT)
            for i, (ac, pc) in enumerate(zip(range(5, 18), range(18, 31))): bc.cell(row, pc).value = formula_o_faltante(formula_pct(f"{get_column_letter(ac)}{row}", f"$D{row}"), rec["sources"][i], rec["fin_si"]); style_cell(bc.cell(row, pc), align=ALIGN_RIGHT, numfmt=PCT_FMT)
            row += 1
        row += 1
    title(tab, 1, 2, f"Fuente de financiamiento de las unidades económicas en {short}, según estrato", 12); style_cell(tab.cell(2, 2, "(Porcentaje)"), border=False)
    for b, start in zip(blocks, [2 + i * 9 for i in range(len(blocks))]):
        filas = filas_tema(b, ("fin_si",)); estratos = orden_estratos(filas)
        title(tab, 3, start, b["title"], start + 1 + len(estratos)); headers(tab, 4, ["Fuentes", "Total de la actividad"] + encabezado_tamanos(estratos), start)
        for off, h in enumerate(["", ""] + estratos):
            if h: style_cell(tab.cell(5, start + off, h), bold=True, fill=FILL_HEADER, align=ALIGN_CENTER)
        vals = {name: por_estrato(filas, lambda rec, i=i: pct_estrato(rec, rec["sources"][i], rec["fin_si"]),
                                  ["Total de la actividad"] + estratos)
                for i, name in enumerate(SOURCE_NAMES)}
        order = sorted(SOURCE_NAMES, key=lambda nm: (-(vals[nm][0] if isinstance(vals[nm][0], (int, float)) else -999), SOURCE_NAMES.index(nm)))
        for r, name in enumerate(order, 6):
            style_cell(tab.cell(r, start, name))
            for off, val in enumerate(vals[name], 1): set_val(tab.cell(r, start + off), val); style_cell(tab.cell(r, start + off), align=ALIGN_RIGHT, numfmt=PCT_FMT)
    finish_workbook(wb); wb.save(filename); return filename

def make_ingresos_internet(blocks, short):
    filename = f"08_Ingresos_Internet_{short}.xlsx"
    wb = Workbook(); bc = wb.active; bc.title = "BaseCalc"; tab = wb.create_sheet("Tablas")
    bc.merge_cells(start_row=2, start_column=4, end_row=2, end_column=6); style_cell(bc.cell(2, 4, "Ingresos por suministro de bienes y servicios Millones de pesos"), bold=True, fill=FILL_HEADER, align=ALIGN_CENTER)
    headers(bc, 3, ["Denominación", "Estrato", "Total de los ingresos", "Ingresos de las UE que NO realizaron ventas \npor internet", "Ingresos de las UE que SÍ realizaron ventas\npor internet", "%"], 2)
    row = 4
    for b in blocks:
        for rec in filas_tema(b, ("ing_si",)):
            if rec is b["rows"][0]: style_cell(bc.cell(row, 2, b["denom_source"]))
            style_cell(bc.cell(row, 3, rec["estrato"])); style_cell(bc.cell(row, 4, rec["ing_total"]), align=ALIGN_RIGHT, numfmt=NUM_DEC_FMT); style_cell(bc.cell(row, 5, rec["ing_no"]), align=ALIGN_RIGHT, numfmt=NUM_DEC_FMT); style_cell(bc.cell(row, 6, rec["ing_si"]), align=ALIGN_RIGHT, numfmt=NUM_DEC_FMT)
            bc.cell(row, 7).value = formula_o_faltante(formula_pct(f"F{row}", f"D{row}"), rec["ing_si"], rec["ing_total"]); style_cell(bc.cell(row, 7), align=ALIGN_RIGHT, numfmt=PCT_FMT); row += 1
        row += 1
    for b, start in zip(blocks, [2 + i * 10 for i in range(len(blocks))]):
        title(tab, start, 4, b["denom_source"], 6); headers(tab, start + 1, ["Grupos", "Estrato", "%"], 4)
        for i, rec in enumerate(filas_tema(b, ("ing_si",))):
            r = start + 2 + i
            if i == 0: style_cell(tab.cell(r, 5, "Total"))
            else:
                if grupo_final(rec): style_cell(tab.cell(r, 4, rec["grupo"]))
                style_cell(tab.cell(r, 5, norm(rec["estrato"])))
            set_val(tab.cell(r, 6), pct_estrato(rec, rec["ing_si"], rec["ing_total"])); style_cell(tab.cell(r, 6), align=ALIGN_RIGHT, numfmt=PCT_FMT)
    finish_workbook(wb); wb.save(filename); return filename

def make_por_sexo(blocks, short):
    filename = f"09_Por_sexo_{short}_ajustado_FINAL.xlsx"
    wb = Workbook(); base = wb.active; base.title = "Base"; tab = wb.create_sheet("Tablas")
    base_rows = []; records = []
    for i, b in enumerate(blocks):
        rec = b["rows"][0]; etiqueta = first_activity_label(b)
        base_rows.append([etiqueta, rec["personal"], rec["hombres"], rec["mujeres"]])
        nivel = "Agregado" if i == 0 else ""
        records.append([etiqueta, pct_value(rec["hombres"], rec["personal"]), pct_value(rec["mujeres"], rec["personal"]), nivel])
    # Orden (acuerdo Lázaro–Alejandro, 17 nov 2026; antes, de mayor a menor participación de
    # los hombres): primero el agregado de la industria (bloque 1, Nivel "Agregado") y después
    # las unidades que lo componen en el orden de la base, como en las demás tablas. Razón: el
    # lector busca la industria arriba y compara cada clase contra ella; ordenado por
    # participación, el agregado caía en cualquier renglón (segundo en la industria gráfica).
    headers(base, 1, ["Actividad económica", "Personal ocupado", "Hombres", "Mujeres", "Hombres", "Mujeres"])
    for r, rowdata in enumerate(base_rows, 2):
        for c, val in enumerate(rowdata, 1): style_cell(base.cell(r, c, val), align=ALIGN_LEFT if c == 1 else ALIGN_RIGHT, numfmt=None if c == 1 else NUM_FMT)
        _, pers_r, hom_r, muj_r = rowdata
        base.cell(r, 5).value = formula_o_faltante(formula_pct(f"C{r}", f"B{r}"), hom_r, pers_r); base.cell(r, 6).value = formula_o_faltante(formula_pct(f"D{r}", f"B{r}"), muj_r, pers_r)
        for c in [5, 6]: style_cell(base.cell(r, c), align=ALIGN_RIGHT, numfmt=PCT_FMT)
    headers(tab, 1, ["Actividad económica", "Hombres", "Mujeres", "Nivel"])
    for r, rowdata in enumerate(records, 2):
        for c, val in enumerate(rowdata, 1):
            is_pct = c in [2, 3]
            set_val(tab.cell(r, c), val, PCT_FMT if is_pct else None); style_cell(tab.cell(r, c), align=ALIGN_RIGHT if is_pct else ALIGN_LEFT, numfmt=PCT_FMT if is_pct else None)
    finish_workbook(wb); wb.save(filename); return filename

def make_po_sexo_estratos(blocks, short):
    filename = f"10_PO_Sexo_Estratos_{short}.xlsx"
    wb = Workbook(); base = wb.active; base.title = "Base"; calc = wb.create_sheet("Calc"); final = wb.create_sheet("Final")
    headers(base, 1, ["Denominación", "Estrato", "Personal ocupado total", "Mujeres", "Hombres"]); row = 2
    for b in blocks:
        for rec in b["rows"]:
            if rec is b["rows"][0]: style_cell(base.cell(row, 1, b["title"]))
            style_cell(base.cell(row, 2, rec["estrato"]));
            for c, key in zip([3, 4, 5], ["personal", "mujeres", "hombres"]): style_cell(base.cell(row, c, rec[key]), align=ALIGN_RIGHT, numfmt=NUM_FMT)
            row += 1
    row = 1
    for b in blocks:
        title(calc, row, 1, b["title"], 6); row += 1; style_cell(calc.cell(row, 1, "Abs"), bold=True, fill=FILL_HEADER, align=ALIGN_CENTER); style_cell(calc.cell(row, 5, "%"), bold=True, fill=FILL_HEADER, align=ALIGN_CENTER); row += 1
        headers(calc, row, ["Estrato", "Personal ocupado total", "Mujeres", "Hombres", "Mujeres", "Hombres"]); row += 1
        for rec in b["rows"]:
            style_cell(calc.cell(row, 1, rec["estrato"]));
            for c, key in zip([2, 3, 4], ["personal", "mujeres", "hombres"]): style_cell(calc.cell(row, c, rec[key]), align=ALIGN_RIGHT, numfmt=NUM_FMT)
            calc.cell(row, 5).value = formula_o_faltante(formula_pct(f"C{row}", f"B{row}"), rec["mujeres"], rec["personal"]); calc.cell(row, 6).value = formula_o_faltante(formula_pct(f"D{row}", f"B{row}"), rec["hombres"], rec["personal"])
            for c in [5, 6]: style_cell(calc.cell(row, c), align=ALIGN_RIGHT, numfmt=PCT_FMT)
            row += 1
        row += 1
    row = 1
    for b in blocks:
        title(final, row, 1, b["title"], 5); row += 1; style_cell(final.cell(row, 1, "%"), bold=True, fill=FILL_HEADER, align=ALIGN_CENTER); row += 1; headers(final, row, ["Grupos", "Estrato", "Mujeres", "Hombres"]); row += 1
        for rec in b["rows"]:
            g = "" if rec["estrato"] == "Total de la actividad" else (rec["grupo"] if norm(rec["estrato"]) in ["Hasta 2", "De 11 a 50", "De 51 a 250", "De 251 y más"] else "")
            style_cell(final.cell(row, 1, g)); style_cell(final.cell(row, 2, rec["estrato"])); set_val(final.cell(row, 3), pct_estrato(rec, rec["mujeres"], rec["personal"])); style_cell(final.cell(row, 3), align=ALIGN_RIGHT, numfmt=PCT_FMT); set_val(final.cell(row, 4), pct_estrato(rec, rec["hombres"], rec["personal"])); style_cell(final.cell(row, 4), align=ALIGN_RIGHT, numfmt=PCT_FMT); row += 1
        row += 1
    finish_workbook(wb); wb.save(filename); return filename

def make_discapacidad(blocks, short):
    filename = f"11_Discapacidad_{short}.xlsx"
    wb = Workbook(); base = wb.active; base.title = "Base"; calc = wb.create_sheet("Calc"); final = wb.create_sheet("Final")
    headers(base, 1, ["Denominación", "Estrato", "Total de Unidades económicas", " Si contrataron personal \ncon discapacidad"]); row = 2
    for b in blocks:
        for rec in filas_tema(b, ("disc_si_ue",)):
            if rec is b["rows"][0]: style_cell(base.cell(row, 1, b["title"]))
            style_cell(base.cell(row, 2, rec["estrato"])); style_cell(base.cell(row, 3, rec["disc_total_ue"]), align=ALIGN_RIGHT, numfmt=NUM_FMT); style_cell(base.cell(row, 4, rec["disc_si_ue"]), align=ALIGN_RIGHT, numfmt=NUM_FMT); row += 1
    style_cell(calc.cell(1, 1, "Abs"), bold=True, fill=FILL_HEADER, align=ALIGN_CENTER); style_cell(calc.cell(1, 6, "%"), bold=True, fill=FILL_HEADER, align=ALIGN_CENTER); headers(calc, 2, ["Denominación", "Estrato", "Total", " Si contrataron personal \ncon discapacidad", "Total", " Si contrataron personal \ncon discapacidad"]); row = 3
    for b in blocks:
        for rec in filas_tema(b, ("disc_si_ue",)):
            if rec is b["rows"][0]: style_cell(calc.cell(row, 1, b["title"]))
            style_cell(calc.cell(row, 2, rec["estrato"])); style_cell(calc.cell(row, 3, rec["disc_total_ue"]), align=ALIGN_RIGHT, numfmt=NUM_FMT); style_cell(calc.cell(row, 4, rec["disc_si_ue"]), align=ALIGN_RIGHT, numfmt=NUM_FMT)
            calc.cell(row, 5).value = formula_o_faltante(formula_pct(f"C{row}", f"C{row}"), rec["disc_total_ue"]); calc.cell(row, 6).value = formula_o_faltante(formula_pct(f"D{row}", f"C{row}"), rec["disc_si_ue"], rec["disc_total_ue"])
            for c in [5, 6]: style_cell(calc.cell(row, c), align=ALIGN_RIGHT, numfmt=PCT_FMT)
            row += 1
    style_cell(final.cell(1, 1, "%"), bold=True, fill=FILL_HEADER, align=ALIGN_CENTER); row = 2
    for b in blocks:
        headers(final, row, ["Denominación", "Grupos", "Estrato", " Si contrataron personal \ncon discapacidad"]); row += 1
        for rec in filas_tema(b, ("disc_si_ue",)):
            if rec is b["rows"][0]: style_cell(final.cell(row, 1, b["title"])); style_cell(final.cell(row, 3, "Total de la actividad"))
            else:
                g = grupo_final(rec); style_cell(final.cell(row, 2, g)); style_cell(final.cell(row, 3, rec["estrato"]))
            set_val(final.cell(row, 4), pct_estrato(rec, rec["disc_si_ue"], rec["disc_total_ue"])); style_cell(final.cell(row, 4), align=ALIGN_RIGHT, numfmt=PCT_FMT); row += 1
        row += 1
    finish_workbook(wb); wb.save(filename); return filename

def make_informales_sexo(blocks, short):
    """Indicador 12: personal ocupado informal por sexo.

    FUENTES (sección "Personal ocupado" del archivo base, columnas E, I-M):
      col E (5) Personal ocupado total | col I (9) Mujeres | col J (10) Hombres
      col K (11) Total personal ocupado Informal | col L (12) Mujeres informales
      col M (13) Hombres Informales.
    NO se usa ninguna columna de la sección de discapacidad (columnas N en adelante).

    Por instrucción del proyecto solo se usan los primeros tres renglones de cada
    bloque (Total de la actividad, Hasta 2 y 3 a 5): el INEGI únicamente reporta
    personal informal en los estratos micro, por lo que Hasta 2 + 3 a 5 = Total
    (verificado en las 12 industrias). Se agrega la fila "Hasta 5 (suma)".
    Porcentajes: composición del personal informal por sexo (Muj/Inf, Hom/Inf),
    tasa de informalidad por sexo (MujInf/MujTot, HomInf/HomTot) y tasa general
    (Inf/Personal).
    """
    filename = f"12_Informales_por_sexo_{short}.xlsx"
    wb = Workbook(); base = wb.active; base.title = "Base"; calc = wb.create_sheet("Calc"); final = wb.create_sheet("Final")

    CAMPOS_INFORMALES = ("personal", "mujeres", "hombres", "inf_pers", "inf_muj", "inf_hom")

    def escribir_pcts_informales(ws_calc, fila, v):
        """Las cinco fórmulas de % de un renglón de Calc (columnas I a M), o la marca del
        faltante en las que lean un insumo que la base no trae. `v`: cifras del renglón."""
        for c, (num, den, k_num, k_den) in enumerate((("G", "F", "inf_muj", "inf_pers"),
                                                      ("H", "F", "inf_hom", "inf_pers"),
                                                      ("G", "D", "inf_muj", "mujeres"),
                                                      ("H", "E", "inf_hom", "hombres"),
                                                      ("F", "C", "inf_pers", "personal")), 9):
            ws_calc.cell(fila, c).value = formula_o_faltante(formula_pct(f"{num}{fila}", f"{den}{fila}"), v[k_num], v[k_den])

    def hasta5_informales(b, filas):
        """Cifras del renglón "Hasta 5 (suma)": Hasta 2 + 3 a 5; con la informalidad solo en
        el total, el personal informal (y por sexo) es el del Total de la actividad."""
        agg = {k: suma_o_faltante(rec[k] for e, rec in filas[1:]) for k in CAMPOS_INFORMALES}
        if informalidad_solo_en_total(b):
            agg.update({k: b["rows"][0][k] for k in CAMPOS_INFORMALIDAD if k in agg})
        return agg

    def filas_bloque(b):
        idx = {norm(rec["estrato"]): rec for rec in b["rows"]}
        out = [("Total de la actividad", b["rows"][0])]
        for e in ("Hasta 2", "3 a 5"):
            if e in idx:
                out.append((e, idx[e]))
        return out

    style_cell(base.cell(1, 1, "Fuente: sección 'Personal ocupado' del archivo base — cols E (personal total), "
                               "I-J (mujeres/hombres) y K-M (informal total/mujeres/hombres). "
                               "No se usa la sección de discapacidad (cols N+)."), bold=True)
    headers(base, 2, ["Denominación", "Estrato", "Personal ocupado total", "Mujeres", "Hombres",
                      "Total personal ocupado Informal", "Mujeres informales", "Hombres Informales"]); row = 3
    for b in blocks:
        for i, (e, rec) in enumerate(filas_bloque(b)):
            if i == 0: style_cell(base.cell(row, 1, b["title"]))
            style_cell(base.cell(row, 2, e))
            for c, k in ((3, "personal"), (4, "mujeres"), (5, "hombres"), (6, "inf_pers"), (7, "inf_muj"), (8, "inf_hom")):
                style_cell(base.cell(row, c, rec[k]), align=ALIGN_RIGHT, numfmt=NUM_FMT)
            row += 1

    style_cell(calc.cell(1, 1, "Abs"), bold=True, fill=FILL_HEADER, align=ALIGN_CENTER)
    style_cell(calc.cell(1, 9, "%"), bold=True, fill=FILL_HEADER, align=ALIGN_CENTER)
    headers(calc, 2, ["Denominación", "Estrato", "Personal total", "Mujeres", "Hombres",
                      "Informal total", "Mujeres informales", "Hombres Informales",
                      "% Mujeres\n(del personal informal)", "% Hombres\n(del personal informal)",
                      "Tasa informalidad\nMujeres", "Tasa informalidad\nHombres", "Tasa informalidad\nTotal"]); row = 3
    for b in blocks:
        filas = filas_bloque(b)
        solo_total = informalidad_solo_en_total(b)
        estrato_rows = []
        fila_total = row
        for i, (e, rec) in enumerate(filas):
            if i == 0: style_cell(calc.cell(row, 1, b["title"]))
            style_cell(calc.cell(row, 2, e))
            for c, k in ((3, "personal"), (4, "mujeres"), (5, "hombres"), (6, "inf_pers"), (7, "inf_muj"), (8, "inf_hom")):
                style_cell(calc.cell(row, c, rec[k]), align=ALIGN_RIGHT, numfmt=NUM_FMT)
            escribir_pcts_informales(calc, row, rec)
            for c in range(9, 14): style_cell(calc.cell(row, c), align=ALIGN_RIGHT, numfmt=PCT_FMT)
            if i > 0: estrato_rows.append(row)
            row += 1
        if len(estrato_rows) == 2:
            r1, r2 = estrato_rows
            # "Hasta 5 (suma)" = Hasta 2 + 3 a 5 (cifra DERIVADA); si falta un sumando, falta la suma.
            # Con la informalidad solo en el total, el personal informal de "Hasta 5" es el del
            # Total (informalidad_solo_en_total): sus celdas apuntan al renglón del Total.
            suma = hasta5_informales(b, filas)
            style_cell(calc.cell(row, 2, "Hasta 5 (suma)"), bold=True)
            for col_letter, c, k in (("C", 3, "personal"), ("D", 4, "mujeres"), ("E", 5, "hombres"),
                                     ("F", 6, "inf_pers"), ("G", 7, "inf_muj"), ("H", 8, "inf_hom")):
                if solo_total and k in CAMPOS_INFORMALIDAD:
                    calc.cell(row, c).value = f"={col_letter}{fila_total}"
                else:
                    calc.cell(row, c).value = formula_o_faltante(f"={col_letter}{r1}+{col_letter}{r2}", suma[k])
                style_cell(calc.cell(row, c), bold=True, align=ALIGN_RIGHT, numfmt=NUM_FMT)
            escribir_pcts_informales(calc, row, suma)
            for c in range(9, 14): style_cell(calc.cell(row, c), bold=True, align=ALIGN_RIGHT, numfmt=PCT_FMT)
            row += 1
        row += 1

    style_cell(final.cell(1, 1, "%"), bold=True, fill=FILL_HEADER, align=ALIGN_CENTER); row = 2
    for b in blocks:
        headers(final, row, ["Denominación", "Estrato", "% Mujeres\n(del personal informal)",
                             "% Hombres\n(del personal informal)", "Tasa informalidad\nMujeres",
                             "Tasa informalidad\nHombres", "Tasa informalidad\nTotal"]); row += 1
        filas = filas_bloque(b)
        agg = hasta5_informales(b, filas)
        for i, (e, rec) in enumerate(filas):
            if i == 0: style_cell(final.cell(row, 1, b["title"]))
            style_cell(final.cell(row, 2, e))
            vals = [pct_estrato(rec, rec["inf_muj"], rec["inf_pers"]), pct_estrato(rec, rec["inf_hom"], rec["inf_pers"]),
                    pct_estrato(rec, rec["inf_muj"], rec["mujeres"]), pct_estrato(rec, rec["inf_hom"], rec["hombres"]),
                    pct_estrato(rec, rec["inf_pers"], rec["personal"])]
            for c, v in enumerate(vals, 3):
                set_val(final.cell(row, c), v); style_cell(final.cell(row, c), align=ALIGN_RIGHT, numfmt=PCT_FMT)
            row += 1
        if len(filas) == 3:
            style_cell(final.cell(row, 2, "Hasta 5 (suma)"), bold=True)
            vals = [pct_value(agg["inf_muj"], agg["inf_pers"]), pct_value(agg["inf_hom"], agg["inf_pers"]),
                    pct_value(agg["inf_muj"], agg["mujeres"]), pct_value(agg["inf_hom"], agg["hombres"]),
                    pct_value(agg["inf_pers"], agg["personal"])]
            for c, v in enumerate(vals, 3):
                set_val(final.cell(row, c), v); style_cell(final.cell(row, c), bold=True, align=ALIGN_RIGHT, numfmt=PCT_FMT)
            row += 1
        row += 1
    finish_workbook(wb); wb.save(filename); return filename

# ============================================================
# 6. VALIDACIÓN, WORD Y ZIP
# ============================================================
# ============================================================
# 5b. HOJAS DEL EXCEL 01 QUE SOLO LEEN EL WORD Y LOS CSV (19 oct 2026)
#     E11: hoja "Oraciones"           (PLAN_EQUIPO.md 5.6, prompt 05, decisión C-9)
#     E13: hoja "Importancia_clases"  (PLAN_EQUIPO.md 9.37, "Prompt específico para
#                                      Hoja 3" de la tutora, 15 oct 2026)
# Las dos son hojas de VALORES (sin fórmulas), fuera de HOJAS_FINALES: no cambian
# ninguna hoja final ni de cálculo, así que verificar_ce, las gráficas y el Word
# siguen leyendo lo mismo de siempre. Los criterios de "Oraciones" los acordaron
# Lázaro y Alejandro el 19 oct 2026 y FALTA que los revise la tutora (PLAN 9.43).
# ============================================================
HOJA_ORACIONES = "Oraciones"
HOJA_IMPORTANCIA = "Importancia_clases"

# Rótulos EXACTOS de la hoja Oraciones: el Word (reporte_mip.py) los busca por texto,
# igual que los campos de la sección 5.4. Un valor vacío = no se pudo decidir con los
# datos (falta un estrato o un denominador es 0); el Word deja [PENDIENTE] en su lugar.
R_CONCENTRACION = "Estratos que concentran producción y personal"
R_TEND_TIC = "Tendencia uso de tecnología por tamaño"
R_TIC_MAS = "Tecnología más utilizada"
R_TIC_MAS_PCT = "Tecnología más utilizada, porcentaje"
R_VENTAS = "Estratos con más ventas por internet"
R_TEND_FIN = "Tendencia financiamiento por tamaño"
R_FUENTES = "Fuentes principales de financiamiento"
R_SEXO = "Estratos con menor participación de mujeres que de hombres"
R_TEND_DISC = "Tendencia discapacidad por tamaño"
# Página 3 del Word, "Importancia de las clases" (C-A1, 23 oct 2026; pedido P-18 del
# prompt 03). Solo con dos o más unidades; los lee word_inicio.py.
R_CLASE_DESTACA = "Clase que destaca"
R_CLASE_DESTACA_CRITERIO = "Clase que destaca, criterio"
R_CLASE_DESTACA_UE = "Clase que destaca, unidades económicas"
R_CLASE_DESTACA_PB = "Clase que destaca, producción bruta"
R_CLASE_DESTACA_PO = "Clase que destaca, personal ocupado"
ARTICULO_NIVEL = {"Clase": "la clase", "Rama": "la rama", "Subrama": "la subrama",
                  "Subsector": "el subsector", "Sector": "el sector"}
# Propuesta por unidad para la p. 47 de la maqueta VF de Calzado (piloto por clase, 2 nov
# 2026). Es una HIPÓTESIS ajustada a las seis oraciones de esa página (reproduce cinco; en
# 316219 la VF omite el personal), POR CONFIRMAR con la tutora: no cambia la oración de la
# industria (R_CONCENTRACION, bloque 1) ni nada de lo que el Word lee hoy. Cada rótulo
# lleva el código de la unidad entre paréntesis para no repetir los del bloque 1: el Word
# lee la hoja como {rótulo: valor} y un rótulo repetido pisaría al de la industria.
R_U_UNIDAD = "Unidad"
R_U_TAMANOS = "Tamaños que concentran"
R_U_CON_PERSONAL = "Concentra también el personal ocupado"
R_U_SIN_UE = "Tamaños sin unidades económicas"
TAMANOS = (("micro", ("Hasta 2", "3 a 5", "De 6 a 10")), ("pequeñas", ("De 11 a 50",)),
           ("medianas", ("De 51 a 250",)), ("grandes", ("De 251 y más",)))

# Umbrales acordados el 19 oct 2026 (por revisar con la tutora, PLAN 9.43).
UMBRAL_CONCENTRACION = 50.0   # % acumulado de producción Y de personal que "concentra"
N_FUENTES = 2                 # fuentes "principales": las dos mayores del total
# Hipótesis por unidad (VF p. 47, 2 nov 2026; por confirmar con la tutora).
UMBRAL_TAMANOS_PB = 60.0      # % acumulado de producción bruta que "concentra"
UMBRAL_TAMANOS_PO = 50.0      # % del personal en esos tamaños para nombrarlo también

_RE_UNIDAD = re.compile(r"^(Clase|Rama|Subrama|Subsector|Sector)\s+(\d+)\s+(.+)$")
PLURAL_NIVEL = {"Clase": "las clases", "Rama": "las ramas", "Subrama": "las subramas",
                "Subsector": "los subsectores", "Sector": "los sectores"}


def _num(v):
    """El valor si es un número (lo que escribe pct_value en una hoja final); None si
    es '#DIV/0!' (sin universo) o no hay dato."""
    return v if isinstance(v, (int, float)) and not isinstance(v, bool) else None


def _por_estrato_dict(rows, fn):
    """{estrato: valor numérico o None} para los estratos de orden_estratos(rows) (los seis
    de STRATA, o "0 a 10" y los tres de 11 personas o más si las filas son las de
    filas_tema con ese renglón), buscados por NOMBRE (nunca por posición), con el mismo
    redondeo que la hoja final."""
    idx = {norm(r["estrato"]): r for r in rows}
    return {e: (_num(fn(idx[e])) if e in idx else None) for e in orden_estratos(rows)}


def _tendencia(valores, estratos=None):
    """Compara cada estrato con el anterior (orden del diccionario, de menor a mayor
    tamaño: el de _por_estrato_dict): 'creciente' si ninguno baja; 'decreciente' si
    ninguno sube; 'creciente con excepción de <estrato>' si baja exactamente uno; 'sin
    tendencia' en otro caso. None si falta algún estrato o alguno no tiene universo.
    `estratos`: los que se comparan (por unidad, solo los que tienen unidades económicas,
    E20); por omisión, todos los del diccionario."""
    estratos = list(valores) if estratos is None else list(estratos)
    v = [valores.get(e) for e in estratos]
    if len(v) < 2 or any(x is None for x in v):
        return None
    bajan = [estratos[i] for i in range(1, len(v)) if v[i] < v[i - 1]]
    suben = [estratos[i] for i in range(1, len(v)) if v[i] > v[i - 1]]
    if not bajan:
        return "creciente"
    if not suben:
        return "decreciente"
    if len(bajan) == 1:
        return f"creciente con excepción de {bajan[0]}"
    return "sin tendencia"


def _concentracion(rows):
    """Sección 1 del Word. Estratos ordenados por su % de producción bruta (01,
    TablasCon100), de mayor a menor, tomados hasta que el acumulado de producción Y el de
    personal ocupado alcancen UMBRAL_CONCENTRACION. 'a; b' en ese orden."""
    total = rows[0]
    prod = _por_estrato_dict(rows, lambda r: pct_value(r["prod"], total["prod"]))
    pers = _por_estrato_dict(rows, lambda r: pct_value(r["personal"], total["personal"]))
    if any(prod[e] is None or pers[e] is None for e in STRATA):
        return None
    acum_p = acum_e = 0.0
    elegidos = []
    for e in sorted(STRATA, key=lambda x: -prod[x]):     # empate: orden de STRATA
        elegidos.append(e)
        acum_p += prod[e]
        acum_e += pers[e]
        if acum_p >= UMBRAL_CONCENTRACION and acum_e >= UMBRAL_CONCENTRACION:
            break
    return "; ".join(elegidos)


def _concentracion_tamanos(rows):
    """Propuesta por unidad (VF p. 47). Los cuatro tamaños (micro = sus tres estratos),
    ordenados por su % de producción bruta de mayor a menor (empate: orden de TAMANOS),
    tomados hasta que el acumulado llega a UMBRAL_TAMANOS_PB; si esos mismos tamaños
    reúnen al menos UMBRAL_TAMANOS_PO % del personal ocupado, la oración nombra también
    el personal. Los % son los de la hoja final (pct_value, un decimal) sumados por
    tamaño, así que se comprueban a mano en TablasCon100. Un tamaño "no tiene unidades
    económicas" solo si las UE ABSOLUTAS de todos sus estratos son 0 (un 0.0 % con
    unidades es una cifra que redondea a cero). Devuelve (tamaños 'a; b' en orden de
    tamaño, 'sí' o 'no', tamaños sin unidades 'a; b' o 'ninguno'), o tres None si falta
    un estrato o un denominador es 0."""
    total = rows[0]
    idx = {norm(r["estrato"]): r for r in rows[1:]}
    prod = _por_estrato_dict(rows, lambda r: pct_value(r["prod"], total["prod"]))
    pers = _por_estrato_dict(rows, lambda r: pct_value(r["personal"], total["personal"]))
    if any(e not in idx or prod[e] is None or pers[e] is None for e in STRATA):
        return None, None, None
    orden = [t for t, _ in TAMANOS]
    pb = {t: round(sum(prod[e] for e in es), 1) for t, es in TAMANOS}
    po = {t: round(sum(pers[e] for e in es), 1) for t, es in TAMANOS}
    elegidos, acum = [], 0.0
    for t in sorted(orden, key=lambda x: -pb[x]):         # empate: orden de TAMANOS
        elegidos.append(t)
        acum = round(acum + pb[t], 1)
        if acum >= UMBRAL_TAMANOS_PB:
            break
    elegidos = [t for t in orden if t in elegidos]
    con_po = "sí" if round(sum(po[t] for t in elegidos), 1) >= UMBRAL_TAMANOS_PO else "no"
    sin_ue = [t for t, es in TAMANOS if all(idx[e]["ue"] == 0 for e in es)]
    return "; ".join(elegidos), con_po, "; ".join(sin_ue) or "ninguno"


def _estratos_con_unidades(rows):
    """Estratos del bloque cuyas unidades económicas ABSOLUTAS son mayores que 0, en el orden
    de STRATA. Rasgo "estratos sin unidades" (tutora, 3 nov 2026): un estrato sin unidades
    no tiene universo, así que por unidad las comparaciones se hacen sin él y no rompen la
    oración (316214 y 316219 no tienen grandes; la VF compara los demás). El orden es el de
    orden_estratos: con las filas de filas_tema que traen "0 a 10" (rasgo «micro solo en
    0 a 10», 9.52 i), ese estrato va en lugar de las tres micro.
    Un estrato SIN RENGLÓN solo se toma como "sin unidades" si los renglones presentes ya
    suman las unidades económicas del Total. Si no suman (323120: el INEGI agrupa por
    confidencialidad los estratos de 11 personas o más y la base trae solo el Total y las
    micro, 376 de 400 unidades), a la comparación le faltan estratos que SÍ tienen unidades:
    devuelve None y la oración no se escribe (decir "todos los estratos" con solo las micro
    sería falso; revisión de Alejandro al #108, 23 nov 2026). También None si el Total o un
    estrato presente no trae sus unidades (faltante: bloquea, no se adivina). Desde la D3
    (14 dic 2026) los bloques leídos de la base ya traen los seis renglones
    (completar_estratos_vacios): en 323120 los tres de 11 o más llegan sin unidades (faltantes)
    y el resultado es el mismo, None; la suma de arriba cubre los bloques armados de otro modo."""
    idx = {norm(r["estrato"]): r for r in rows[1:]}
    presentes = [e for e in orden_estratos(rows) if e in idx]
    ue_total = rows[0]["ue"] if rows else None
    if not isinstance(ue_total, (int, float)) or any(
            not isinstance(idx[e]["ue"], (int, float)) for e in presentes):
        return None
    if sum(idx[e]["ue"] for e in presentes) != ue_total:
        return None
    return [e for e in presentes if idx[e]["ue"] > 0]


def _tendencia_unidad(valores, filas):
    """Tendencia por unidad (E20): la de _tendencia sobre los estratos con unidades de
    `filas`; None si _estratos_con_unidades no puede decidir cuáles son."""
    estratos = _estratos_con_unidades(filas)
    return None if estratos is None else _tendencia(valores, estratos)


def _filas_comparativas_unidad(b, cod):
    """E20 (acuerdo del 3 nov 2026; las escribe el EQUIPO WORD con revisión del EQUIPO
    EXCEL): los ocho campos comparativos de la industria (secciones 2, 3, 4, 6, 7, 10 y
    11) para UNA unidad, con las MISMAS reglas y las mismas cifras de las hojas finales,
    sobre el bloque de la unidad y sin sus estratos sin unidades económicas. Rótulo = el de
    la industria con el código entre paréntesis. Fase 1: las variantes de la maqueta VF por
    clase ("sobresale el estrato…", "excepto en el de…") no se escriben todavía: quedan como
    hipótesis para la tutora. Cada tema usa las filas de filas_tema, como la industria: si el
    tema solo trae las micro juntas, se compara "0 a 10" con los estratos de 11 o más."""
    rows = b["rows"]
    total = rows[0]
    f_tic = filas_tema(b, ("digital_si",))
    f_fin = filas_tema(b, ("fin_si",))
    f_disc = filas_tema(b, ("disc_si_ue",))
    tic = _por_estrato_dict(f_tic, lambda r: pct_value(r["digital_si"], r["ue"]))
    fin = _por_estrato_dict(f_fin, lambda r: pct_value(r["fin_si"], r["ue"]))
    disc = _por_estrato_dict(f_disc, lambda r: pct_value(r["disc_si_ue"], r["disc_total_ue"]))
    estratos = _estratos_con_unidades(rows)
    mas, mas_pct = _mas_utilizada(total)
    regla = "la misma de la industria, sobre el bloque de la unidad y sin sus estratos sin unidades económicas"
    return [
        ("2, por unidad", f"{R_TEND_TIC} ({cod})", _tendencia_unidad(tic, f_tic), regla,
         "02, Hoja1 (columna Sí del bloque de la unidad)"),
        ("3, por unidad", f"{R_TIC_MAS} ({cod})", mas, regla, "06, Tablas (bloque de la unidad)"),
        ("3, por unidad", f"{R_TIC_MAS_PCT} ({cod})", mas_pct, regla, "06, Tablas (bloque de la unidad)"),
        ("4, por unidad", f"{R_VENTAS} ({cod})", _destacan_ventas(filas_tema(b, ("internet_si_ue",))), regla,
         "03, Hoja1 (columna % del bloque de la unidad)"),
        ("6, por unidad", f"{R_TEND_FIN} ({cod})", _tendencia_unidad(fin, f_fin), regla,
         "04, Hoja1 (columna Sí del bloque de la unidad)"),
        ("7, por unidad", f"{R_FUENTES} ({cod})", _fuentes_principales(total), regla,
         "07, Tablas (bloque de la unidad)"),
        ("10, por unidad", f"{R_SEXO} ({cod})", _menor_mujeres(rows, estratos), regla,
         "10, Final (bloque de la unidad)"),
        ("11, por unidad", f"{R_TEND_DISC} ({cod})", _tendencia_unidad(disc, f_disc), regla,
         "11, Final (columna 'Si contrataron…' del bloque de la unidad)"),
    ]


def _filas_por_unidad(blocks):
    """Filas de la propuesta por unidad (bloques 2 a n; nada con una sola unidad), con el
    mismo formato que las de hoja_oraciones: (sección, rótulo, valor, regla, origen). Por
    cada unidad, primero los cuatro de la sección 1 y después los ocho comparativos (E20)."""
    filas = []
    for b in blocks[1:] if len(blocks) > 1 else []:
        m = _RE_UNIDAD.match(norm(b["title"]))
        cod = m.group(2) if m else norm(b["title"])
        nombre = (f"{ARTICULO_NIVEL[m.group(1)]} {m.group(2)} {m.group(3)}" if m
                  else f"la unidad {norm(b['title'])}")
        tam, con_po, sin_ue = _concentracion_tamanos(b["rows"])
        sec = "1, por unidad"
        filas += [
            (sec, f"{R_U_UNIDAD} ({cod})", nombre,
             "nivel, código y nombre de la unidad, con artículo", "01, TablasCon100 (título del bloque)"),
            (sec, f"{R_U_TAMANOS} ({cod})", tam,
             f"tamaños (micro = Hasta 2, 3 a 5 y De 6 a 10) por % de producción bruta, de mayor "
             f"a menor, hasta que el acumulado llega a {UMBRAL_TAMANOS_PB:g} %; en orden de tamaño",
             "01, TablasCon100 (Producción bruta del bloque)"),
            (sec, f"{R_U_CON_PERSONAL} ({cod})", con_po,
             f"'sí' si esos tamaños reúnen al menos {UMBRAL_TAMANOS_PO:g} % del personal ocupado",
             "01, TablasCon100 (Personal ocupado del bloque)"),
            (sec, f"{R_U_SIN_UE} ({cod})", sin_ue,
             "tamaños cuyos estratos tienen 0 unidades económicas absolutas; 'ninguno' si no hay",
             "01, BaseCalcEstratos (Total de Unidades económicas del bloque)"),
        ]
        filas += _filas_comparativas_unidad(b, cod)
    return filas


def _mas_utilizada(total):
    """Sección 3. Fila mayor de la tabla del 06 en 'Total de la actividad' (% de las UE
    que usaron tecnología); empate: la primera en el orden de TECH_NAMES, igual que la
    tabla. Nombre corto = el texto antes de ':' (lo que sigue son ejemplos de marcas).
    Devuelve (nombre, %) o (None, None)."""
    vals = [_num(pct_value(total["tech"][i], total["digital_si"])) for i in range(len(TECH_NAMES))]
    if any(v is None for v in vals):
        return None, None
    i = max(range(len(vals)), key=lambda k: (vals[k], -k))
    return norm(TECH_NAMES[i].split(":")[0]), vals[i]


def _destacan_ventas(rows):
    """Sección 4. Estratos cuyo % de UE con ventas por internet (03, Hoja1) es
    ESTRICTAMENTE mayor que el promedio simple de los % de los estratos con dato, en
    el orden de STRATA; 'ninguno' si hay datos y ninguno lo supera; None si ningún
    estrato tiene dato. El Total de la actividad no entra en el promedio, ni los
    estratos sin dato o sin universo.
    Razón económica (C7a, 9.43, 22 oct 2026): el Total es un promedio ponderado por
    unidades económicas y lo dominan las micro, así que casi cualquier estrato mayor lo
    supera; el promedio simple compara cada estrato contra el estrato típico. Con la
    rama 3162 de la maqueta VF de Calzado (p. 59) el promedio es 14.15 y quedan De 51
    a 250 (24.2) y De 251 y más (43.4), las medianas y grandes que cita la maqueta.
    Los % son los mismos de la hoja final (pct_value, un decimal).
    Un faltante en la base (internet_si_ue o ue vacíos en un estrato con renglón) impide
    decidir y devuelve None: el promedio se calcularía sobre menos estratos y la oración
    no lo diría. Un estrato sin universo (denominador 0) sí se excluye, como antes."""
    pct = _por_estrato_dict(rows, lambda r: pct_value(r["internet_si_ue"], r["ue"]))
    idx = {norm(r["estrato"]): r for r in rows}
    estratos = orden_estratos(rows)
    if any(idx[e]["internet_si_ue"] is None or idx[e]["ue"] is None for e in estratos if e in idx):
        return None
    con_dato = [e for e in estratos if pct[e] is not None]
    if not con_dato:
        return None
    promedio = sum(pct[e] for e in con_dato) / len(con_dato)
    elegidos = [e for e in con_dato if pct[e] > promedio]
    return "; ".join(elegidos) if elegidos else "ninguno"


def _fuentes_principales(total):
    """Sección 7. Las N_FUENTES filas mayores de la tabla del 07 en 'Total de la
    actividad' (% de las UE con financiamiento), con % > 0; empate: orden de
    SOURCE_NAMES, igual que la tabla. 'ninguna' si ninguna fuente tiene UE."""
    vals = [_num(pct_value(total["sources"][i], total["fin_si"])) for i in range(len(SOURCE_NAMES))]
    if any(v is None for v in vals):
        return None
    orden = sorted(range(len(vals)), key=lambda k: (-vals[k], k))
    elegidas = [norm(SOURCE_NAMES[k]) for k in orden[:N_FUENTES] if vals[k] > 0]
    return "; ".join(elegidas) if elegidas else "ninguna"


def _menor_mujeres(rows, estratos=STRATA):
    """Sección 10. Estratos del 10 (Final) donde el % de mujeres es menor que el de
    hombres: 'todos', 'ninguno' o la lista. None si falta un estrato o su universo.
    `estratos`: los que se comparan (por unidad, solo los que tienen unidades, E20)."""
    m = _por_estrato_dict(rows, lambda r: pct_value(r["mujeres"], r["personal"]))
    h = _por_estrato_dict(rows, lambda r: pct_value(r["hombres"], r["personal"]))
    if not estratos or any(m[e] is None or h[e] is None for e in estratos):
        return None
    menores = [e for e in estratos if m[e] < h[e]]
    if len(menores) == len(estratos):
        return "todos"
    return "; ".join(menores) if menores else "ninguno"


def _clase_que_destaca(blocks):
    """Página 3 del Word (C-A1, pedido P-18): la unidad que destaca entre las que componen
    la industria (bloques 2 en adelante), con sus tres participaciones en el total del
    bloque 1: las MISMAS cifras de hoja_importancia_clases (pct_value, un decimal).

    Criterio: si una misma unidad tiene, ella sola, el % más alto en unidades económicas,
    personal ocupado y producción bruta, se elige esa y el criterio es "los tres
    porcentajes" (la oración de la maqueta VF de Calzado, p. 3). Si no, se elige la de
    mayor producción bruta y el criterio es "producción bruta". Razón económica: la
    producción bruta mide el peso económico de cada unidad (el valor de lo que produce);
    las unidades económicas solo cuentan establecimientos y las dominan las micro (en
    Calzado, la clase 316219 tiene 20.6 % de las unidades y 1.7 % de la producción). Es
    también la medida con la que se ordena la oración de concentración (sección 1).

    Empates, con las cifras a un decimal tal como se publican: un empate en el primer
    lugar de cualquiera de las tres medidas impide "los tres porcentajes"; en producción
    bruta desempata el mayor personal ocupado (el empleo) y, si persiste, la primera
    unidad de la tabla, como en las demás oraciones.

    Devuelve {rótulo: valor} con los cinco campos, o None si hay menos de dos unidades
    (sin página 3). Si a alguna unidad le falta una cifra (denominador 0), los cinco
    valores quedan vacíos: no se decide con datos incompletos y el Word deja [PENDIENTE]."""
    if len(blocks) < 2:
        return None
    total = blocks[0]["rows"][0]
    unidades = []                       # (nombre con artículo, UE %, personal %, producción %)
    for b in blocks[1:]:
        m = _RE_UNIDAD.match(norm(b["title"]))
        nombre = (f"{ARTICULO_NIVEL[m.group(1)]} {m.group(2)} {m.group(3)}" if m
                  else f"la unidad {norm(b['title'])}")
        rec = b["rows"][0]
        ue, po, pb = (_num(pct_value(rec[k], total[k])) for k in ("ue", "personal", "prod"))
        unidades.append((nombre, ue, po, pb))
    campos = {R_CLASE_DESTACA: None, R_CLASE_DESTACA_CRITERIO: None, R_CLASE_DESTACA_UE: None,
              R_CLASE_DESTACA_PB: None, R_CLASE_DESTACA_PO: None}
    if any(v is None for u in unidades for v in u[1:]):
        return campos

    def lider_unico(i):
        maximo = max(u[i] for u in unidades)
        lideres = [u for u in unidades if u[i] == maximo]
        return lideres[0] if len(lideres) == 1 else None

    ue_max, po_max, pb_max = (lider_unico(i) for i in (1, 2, 3))
    if ue_max is not None and ue_max is po_max is pb_max:
        elegida, criterio = ue_max, "los tres porcentajes"
    else:
        k = min(range(len(unidades)), key=lambda j: (-unidades[j][3], -unidades[j][2], j))
        elegida, criterio = unidades[k], "producción bruta"
    campos.update({R_CLASE_DESTACA: elegida[0], R_CLASE_DESTACA_CRITERIO: criterio,
                   R_CLASE_DESTACA_UE: elegida[1], R_CLASE_DESTACA_PB: elegida[3],
                   R_CLASE_DESTACA_PO: elegida[2]})
    return campos


def hoja_oraciones(wb, blocks):
    """E11: hoja 'Oraciones' en el Excel 01 con un campo por oración comparativa del
    capítulo de Censos (prompt 05, secciones 1, 2, 3, 4, 6, 7, 10 y 11). Solo el
    agregado de la industria (bloque 1), que es lo que el Word redacta. Cada fila:
    sección, rótulo, valor, regla y origen. Las cifras comparadas son las MISMAS de
    las hojas finales (pct_value, un decimal), así que lo que diga la oración se puede
    comprobar a mano en la tabla o gráfica de esa sección. Con dos o más unidades lleva
    además los cinco campos de "Clase que destaca" para la página 3 del Word (C-A1,
    _clase_que_destaca), con las cifras de la hoja Importancia_clases."""
    rows = blocks[0]["rows"]
    total = rows[0]
    # Cada tema con los renglones de su tabla (filas_tema): "0 a 10" en lugar de las micro
    # si la base solo publica el tema así; si no, los seis estratos de siempre.
    tic = _por_estrato_dict(filas_tema(blocks[0], ("digital_si",)), lambda r: pct_value(r["digital_si"], r["ue"]))
    fin = _por_estrato_dict(filas_tema(blocks[0], ("fin_si",)), lambda r: pct_value(r["fin_si"], r["ue"]))
    disc = _por_estrato_dict(filas_tema(blocks[0], ("disc_si_ue",)), lambda r: pct_value(r["disc_si_ue"], r["disc_total_ue"]))
    filas_ventas = filas_tema(blocks[0], ("internet_si_ue",))
    mas, mas_pct = _mas_utilizada(total)
    regla_tend = ("cada estrato comparado con el anterior (de menor a mayor tamaño): "
                  "'creciente' si ninguno baja, 'decreciente' si ninguno sube, 'creciente con "
                  "excepción de <estrato>' si baja solo uno, 'sin tendencia' en otro caso")
    filas = [
        (1, R_CONCENTRACION, _concentracion(rows),
         f"estratos por % de producción bruta, de mayor a menor, hasta que el acumulado de "
         f"producción Y el de personal ocupado llegan a {UMBRAL_CONCENTRACION:g} %",
         "01, TablasCon100 (Producción bruta y Personal ocupado del bloque 1)"),
        (2, R_TEND_TIC, _tendencia(tic), regla_tend, "02, Hoja1 (columna Sí del bloque 1)"),
        (3, R_TIC_MAS, mas,
         "fila mayor en 'Total de la actividad'; empate: la primera de la tabla; nombre = "
         "texto antes de ':'", "06, Tablas (bloque 1)"),
        (3, R_TIC_MAS_PCT, mas_pct, "el % de esa fila en 'Total de la actividad'",
         "06, Tablas (bloque 1)"),
        (4, R_VENTAS, _destacan_ventas(filas_ventas),
         "estratos con % estrictamente mayor que el promedio simple de los % de los "
         "estratos con dato (sin el Total), en el orden de la tabla; 'ninguno' si ninguno "
         "lo supera", "03, Hoja1 (columna % del bloque 1)"),
        (6, R_TEND_FIN, _tendencia(fin), regla_tend, "04, Hoja1 (columna Sí del bloque 1)"),
        (7, R_FUENTES, _fuentes_principales(total),
         f"las {N_FUENTES} filas mayores en 'Total de la actividad' con % > 0; empate: orden "
         "de la tabla; 'ninguna' si no hay", "07, Tablas (bloque 1)"),
        (10, R_SEXO, _menor_mujeres(rows),
         "estratos donde Mujeres < Hombres; 'todos' si son los seis, 'ninguno' si no hay",
         "10, Final (bloque 1)"),
        (11, R_TEND_DISC, _tendencia(disc), regla_tend,
         "11, Final (columna 'Si contrataron…' del bloque 1)"),
    ]
    destaca = _clase_que_destaca(blocks)
    if destaca is not None:                        # solo con dos o más unidades (C-A1)
        sec = "Importancia de las clases"
        origen_imp = "01, Importancia_clases (cada unidad sobre el total del bloque 1)"
        filas += [
            (sec, R_CLASE_DESTACA, destaca[R_CLASE_DESTACA],
             "la unidad sola con el % más alto en unidades económicas, personal ocupado y "
             "producción bruta; si no la hay, la de mayor producción bruta (empate: mayor "
             "personal ocupado, luego la primera de la tabla); con artículo, nivel y código",
             origen_imp),
            (sec, R_CLASE_DESTACA_CRITERIO, destaca[R_CLASE_DESTACA_CRITERIO],
             "'los tres porcentajes' o 'producción bruta'", origen_imp),
            (sec, R_CLASE_DESTACA_UE, destaca[R_CLASE_DESTACA_UE],
             "% de las unidades económicas de la industria", origen_imp),
            (sec, R_CLASE_DESTACA_PB, destaca[R_CLASE_DESTACA_PB],
             "% de la producción bruta de la industria", origen_imp),
            (sec, R_CLASE_DESTACA_PO, destaca[R_CLASE_DESTACA_PO],
             "% del personal ocupado de la industria", origen_imp),
        ]
    ws = wb.create_sheet(HOJA_ORACIONES)
    title(ws, 1, 1, "Oraciones comparativas del capítulo de Censos (las lee el Word; "
                    "criterios del 19 oct 2026, por revisar con la tutora)", 5)
    title(ws, 2, 1, blocks[0]["title"], 5)
    headers(ws, 3, ["Sección del Word", "Rótulo", "Valor", "Regla", "Origen (indicador, hoja)"])

    def escribir(i, sec, rot, val, regla, origen):
        style_cell(ws.cell(i, 1, sec), align=ALIGN_CENTER)
        style_cell(ws.cell(i, 2, rot), bold=True)
        if isinstance(val, (int, float)) and not isinstance(val, bool):
            style_cell(ws.cell(i, 3, val), align=ALIGN_RIGHT, numfmt=PCT_FMT)
        else:
            style_cell(ws.cell(i, 3, val))              # texto, o vacía si no se pudo decidir
        style_cell(ws.cell(i, 4, regla))
        style_cell(ws.cell(i, 5, origen))

    for i, fila in enumerate(filas, 4):
        escribir(i, *fila)
    style_cell(ws.cell(len(filas) + 5, 1, "Nota: celda de Valor vacía = no se pudo decidir con los "
               "datos (falta un estrato o un denominador es 0); el Word deja [PENDIENTE]."), border=False)
    # Propuesta por unidad (VF p. 47): debajo de la nota, con rótulos que llevan el código.
    por_unidad = _filas_por_unidad(blocks)
    if por_unidad:
        inicio = len(filas) + 7
        style_cell(ws.cell(inicio, 1, "Propuesta por unidad (VF de Calzado, pp. 47 a 88; sección 1 del "
                   "2 nov y comparativas E20 del 3 nov 2026): hipótesis por confirmar con la tutora; "
                   "la lee el Word (prompt 05, \"Secciones por clase\")."),
                   bold=True, border=False)
        for i, fila in enumerate(por_unidad, inicio + 1):
            escribir(i, *fila)
    return ws


def hoja_importancia_clases(wb, blocks):
    """E13: hoja 'Importancia_clases' en el Excel 01: participación de cada unidad que
    compone la industria (bloques 2 en adelante: clases, ramas o subsectores) en el
    total del bloque 1, en UE, producción bruta y personal ocupado (absolutos de
    Rama_y_clases_detectadas, un decimal). Es la tabla "Importancia de las clases que
    componen la industria" del prompt de la tutora (CSV-4 del prompt 06); la exporta
    exportar_csv.py. Si la industria tiene una sola unidad, la hoja no se escribe."""
    if len(blocks) < 2:
        return None
    total = blocks[0]["rows"][0]
    partes = []
    for b in blocks[1:]:
        m = _RE_UNIDAD.match(norm(b["title"]))
        partes.append((m.group(1), m.group(2), m.group(3)) if m else ("", "", norm(b["title"])))
    niveles = {p[0] for p in partes}
    nivel = niveles.pop() if len(niveles) == 1 else ""
    ws = wb.create_sheet(HOJA_IMPORTANCIA)
    title(ws, 1, 1, f"Importancia de {PLURAL_NIVEL.get(nivel, 'las unidades')} que componen la industria", 5)
    title(ws, 2, 1, blocks[0]["title"], 5)
    headers(ws, 3, [nivel or "Unidad", "Denominación", "Unidades económicas",
                    "Producción bruta", "Personal ocupado"])
    row = 4
    for (nivel_u, codigo, nombre), b in zip(partes, blocks[1:]):
        rec = b["rows"][0]
        style_cell(ws.cell(row, 1, codigo))             # código SCIAN como TEXTO
        style_cell(ws.cell(row, 2, nombre))
        for col, key in zip([3, 4, 5], ["ue", "prod", "personal"]):
            set_val(ws.cell(row, col), pct_value(rec[key], total[key]))
            style_cell(ws.cell(row, col), align=ALIGN_RIGHT, numfmt=PCT_FMT)
        row += 1
    style_cell(ws.cell(row + 1, 1, f"Nota: porcentaje de cada unidad respecto al total de "
               f"«{blocks[0]['title']}» (renglón 'Total de la actividad'), con los absolutos de "
               "Rama_y_clases_detectadas. Si las unidades no agotan el total, no suman 100."),
               border=False)
    return ws


def validate_workbooks(files):
    report = []
    for fn in files:
        wb = load_workbook(fn, data_only=False)
        calc_formulas = 0; final_formulas = 0; bad_formats = []
        for ws in wb.worksheets:
            is_calc = ws.title in ["Calc", "BaseCalc", "BaseCal", "BaseCalcEstratos"] or (Path(fn).name.startswith("09_") and ws.title == "Base")
            is_final = ws.title in ["Tabla", "Tablas", "Final", "Hoja1", "TablasCon100"]
            for row_cells in ws.iter_rows():
                for cell in row_cells:
                    if isinstance(cell.value, str) and cell.value.startswith("="):
                        if is_calc: calc_formulas += 1
                        if is_final: final_formulas += 1
                    if cell.number_format in ["0.000000", "0.0000000", "0.000000000000000"]: bad_formats.append(f"{ws.title}!{cell.coordinate}")
        if final_formulas != 0: raise ValueError(f"{fn} tiene fórmulas en hojas finales.")
        if bad_formats: raise ValueError(f"{fn} tiene formatos con demasiados decimales: {bad_formats[:5]}")
        report.append((fn, wb.sheetnames, calc_formulas, final_formulas))
    return report

HOJAS_FINALES = ["Tabla", "Tablas", "Final", "Hoja1", "TablasCon100"]
TOL_01 = 0.3       # 6 estratos redondeados a un decimal: hasta 6 × 0.05
TOL_SEXO = 0.1     # 2 valores redondeados a un decimal: hasta 2 × 0.05


HOJAS_CALCULO = ["Calc", "BaseCalc", "BaseCal", "BaseCalcEstratos"]   # y "Base" en el 09
_RE_ROUND = re.compile(r"^=ROUND\((\$?[A-Z]+\$?\d+)/(\$?[A-Z]+\$?\d+)\*100,1\)$")
_RE_REF = re.compile(r"\$?([A-Z]+)\$?(\d+)")


def _valor_celda(ws, ref, prof=0):
    """Valor numérico de una celda de hoja de cálculo. Evalúa las únicas fórmulas
    auxiliares que escribe el motor (=SUM(X:Y), =X+Y y =X, esta última en el "Hasta 5" de la
    informalidad solo en el total); None si no es número."""
    v = ws[ref.replace("$", "")].value
    if isinstance(v, str) and v.startswith("=") and prof < 3:
        m = re.match(r"^=SUM\((\$?[A-Z]+\$?\d+):(\$?[A-Z]+\$?\d+)\)$", v)
        if m:
            (c1, r1), (c2, r2) = _RE_REF.match(m.group(1)).groups(), _RE_REF.match(m.group(2)).groups()
            return sum((_valor_celda(ws, f"{c1}{r}", prof + 1) or 0) for r in range(int(r1), int(r2) + 1))
        partes = v[1:].split("+")
        if all(_RE_REF.fullmatch(x) for x in partes):     # =X+Y, o =X (una sola referencia)
            return sum((_valor_celda(ws, x, prof + 1) or 0) for x in partes)
        return None
    return v if isinstance(v, (int, float)) and not isinstance(v, bool) else None


def _round_excel(num, den):
    """ROUND(num/den*100,1) como lo calcula Excel: cociente en doble precisión,
    leído como texto con 15 cifras significativas (la precisión con la que trabaja
    Excel) y redondeado mitad hacia arriba con Decimal. Partir del texto evita los
    errores de la representación binaria. Ejemplo: 10/32*100 = 31.25 da 31.3, como
    Excel; round() de Python da 31.2 (mitad al par). La usan pct_value (hojas
    finales, 9.29) y comparar_final_con_calculo (verificación)."""
    from decimal import Decimal, ROUND_HALF_UP
    q = num / den * 100
    return float(Decimal(format(q, ".15g")).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP))


def _etiquetas_celda(ws, r, c, titulos, renglones):
    """Rótulos de una celda: (bloque, renglón, columna).
    bloque  = título de bloque conocido más cercano arriba (y, si empata, a la izquierda);
    renglón = primer texto a la izquierda que sea estrato, tecnología, fuente o bloque;
    columna = primer encabezado de texto hacia arriba en la misma columna."""
    bloque = None
    for rr in range(r, 0, -1):
        hits = [cc for cc in range(c, 0, -1) if norm(ws.cell(rr, cc).value) in titulos]
        if hits:
            bloque = norm(ws.cell(rr, max(hits)).value); break
    renglon = next((norm(ws.cell(r, cc).value) for cc in range(c - 1, 0, -1)
                    if norm(ws.cell(r, cc).value) in renglones), None)
    columna = None
    for rr in range(r - 1, 0, -1):
        v = ws.cell(rr, c).value
        if isinstance(v, str) and v.strip() and not v.startswith("="):
            columna = _norm_hdr(v); break
    return bloque, renglon, columna


def _llave(bloque, renglon, columna):
    """Llave sin orden entre renglón y columna: el 06 y el 07 están transpuestos
    (en la hoja de cálculo la tecnología es columna; en la final, renglón)."""
    # Renglón y columna se limpian IGUAL (en el 06 y el 07 un mismo rótulo es renglón de
    # un lado y columna del otro): minúsculas, sin acentos, sin "%" ni paréntesis (la hoja
    # de cálculo del 01 dice "Unidades económicas %" y la final "Unidades económicas"), y
    # "Total" = "Total de la actividad".
    def limpio(x):
        x = re.sub(r"[%()]", "", _norm_hdr(x or "")).strip()
        return "total de la actividad" if x in {"total", "total de la actividad"} else x
    return (bloque, frozenset({limpio(renglon), limpio(columna)}))


def comparar_final_con_calculo(blocks, files, res):
    """CE7-B: cada porcentaje de una hoja FINAL contra la fórmula que lo respalda en su
    hoja de CÁLCULO del mismo Excel, emparejados por rótulos (bloque, renglón, columna),
    nunca por posición. La fórmula se evalúa con la regla de Excel (mitad hacia arriba).
    Desde el 9.29 es también la regla de las hojas finales (pct_value):
      - igual                                      -> correcto
      - distinto, o sin pareja                     -> res["errores"]
    Desde el 9.29 no existen los avisos de redondeo: hasta entonces juntaban en
    res["redondeo"] las celdas en las que round() de Python y ROUND de Excel diferían en
    0.1; se retiraron en la limpieza de 9.22 (d) porque siempre quedaban vacíos.
    Se omiten las columnas de autodivisión (=ROUND(X/X*100,1), siempre 100) del 06 y el 11,
    que no pasan a la hoja final. Solo lee; no cambia ninguna cifra."""
    titulos = {norm(b["title"]) for b in blocks}
    # Normalizados igual que las celdas: algunos nombres de fuentes y tecnologías traen
    # un espacio al final ("Uniones de crédito ").
    renglones = {norm(x) for x in ({"Total", "Total de la actividad", "Hasta 5", "Hasta 5 (suma)", ESTRATO_0A10}
                                   | set(STRATA) | set(TECH_NAMES) | set(SOURCE_NAMES))} | titulos
    res["controles"].append("Hoja final = hoja de cálculo: cada porcentaje final contra su fórmula "
                            "ROUND(a/b*100,1), emparejados por bloque, renglón y columna; desde el 9.29 "
                            "las dos usan la regla de Excel (mitad hacia arriba) y una diferencia es error")
    res.setdefault("parejas", 0)
    for f in files:
        nombre = Path(f).name; num_ind = nombre[:2]
        wb = load_workbook(f, data_only=False)
        hojas_calc = [h for h in wb.sheetnames if h in HOJAS_CALCULO or (num_ind == "09" and h == "Base")]
        calc = {}
        for h in hojas_calc:
            ws = wb[h]
            cols_pct = {c.column for fila in ws.iter_rows() for c in fila
                        if isinstance(c.value, str) and _RE_ROUND.match(c.value)}
            for fila in ws.iter_rows():
                for c in fila:
                    if c.column not in cols_pct:
                        continue
                    m = _RE_ROUND.match(c.value) if isinstance(c.value, str) else None
                    if m and m.group(1).replace("$", "") == m.group(2).replace("$", ""):
                        continue                                    # autodivisión: siempre 100
                    if m:
                        a, b = _valor_celda(ws, m.group(1)), _valor_celda(ws, m.group(2))
                        if a is None or b is None:
                            res["errores"].append(f"{nombre} {h}!{c.coordinate}: la fórmula no se pudo evaluar")
                            continue
                        xl = None if b == 0 else _round_excel(a, b)
                        par = (xl, xl)
                    elif isinstance(c.value, (int, float)) and not isinstance(c.value, bool):
                        par = (c.value, c.value)                    # constante en columna de % (01: Total = 100)
                    else:
                        continue
                    bl, rn, co = _etiquetas_celda(ws, c.row, c.column, titulos, renglones)
                    if num_ind == "05":
                        rn = "Hasta 5"
                    calc[_llave(bl, rn, co)] = (f"{h}!{c.coordinate}",) + par
        usadas = set()
        for h in HOJAS_FINALES:
            if h not in wb.sheetnames:
                continue
            ws = wb[h]
            for fila in ws.iter_rows():
                for c in fila:
                    v = c.value
                    es_num = isinstance(v, (int, float)) and not isinstance(v, bool)
                    if not es_num:
                        continue
                    bl, rn, co = _etiquetas_celda(ws, c.row, c.column, titulos, renglones)
                    if num_ind == "05":
                        rn = "Hasta 5"
                    k = _llave(bl, rn, co)
                    if k not in calc:
                        res["errores"].append(f"{nombre} {h}!{c.coordinate}: {v} no tiene fórmula que lo "
                                              f"respalde en la hoja de cálculo ({bl}; {rn}; {co})")
                        continue
                    usadas.add(k); ref, py, xl = calc[k]; res["parejas"] += 1
                    if py is None:
                        res["errores"].append(f"{nombre} {h}!{c.coordinate} = {v}, pero su cálculo {ref} no tiene "
                                              f"universo (denominador 0): la celda debe quedar vacía")
                    elif not math.isclose(v, py, abs_tol=1e-9):
                        res["errores"].append(f"{nombre} {h}!{c.coordinate} = {v}, pero su cálculo {ref} da {xl}")
        # Fórmulas con valor que ningún porcentaje final usa: la hoja final perdió una cifra.
        # (Las de denominador 0 corresponden a celdas finales VACÍAS: es lo correcto.)
        for k, (ref, py, xl) in calc.items():
            if k not in usadas and py is not None:
                res["errores"].append(f"{nombre}: la fórmula {ref} da {xl} y no tiene porcentaje en la hoja final")
    return res


def verificar_ce(blocks, files):
    """Controles de cifras y de contrato de los 12 Excel CE de UNA industria (CE7).
    No sustituye a validate_workbooks (fórmulas y formatos): la complementa. Solo LEE;
    no cambia ninguna cifra. Devuelve un dict con listas de mensajes:
      errores       el programa produjo algo incorrecto o violó el contrato con el Word;
      datos         la anomalía ya está en la base del INEGI: se informa, NO se corrige;
      metodologicos decisiones conscientes del cálculo que el lector debe conocer;
      controles     qué se revisó (para el documento de validación).
    Cada control se describe junto a su código."""
    import math
    res = {"errores": [], "datos": [], "metodologicos": [], "controles": [], "parejas": 0}
    err, dat = res["errores"].append, res["datos"].append
    igual = lambda a, b: math.isclose(a, b, rel_tol=1e-9, abs_tol=1e-6)

    # --- 1. Estructura de cada bloque: Total de la actividad + los 6 estratos, sin duplicados
    res["controles"].append("Cada bloque: 'Total de la actividad' + los 6 estratos, sin duplicados ni estratos no reconocidos")
    for b in blocks:
        nombres = [norm(r["estrato"]) for r in b["rows"]]
        for e in sorted({x for x in nombres if nombres.count(x) > 1}):
            err(f"Bloque '{b['title']}': el estrato '{e}' aparece {nombres.count(e)} veces")
        for celda, texto in b.get("no_reconocidos", []):
            err(f"Hoja '{b.get('hoja')}' {celda}: estrato '{texto}' no reconocido; sus cifras no se leyeron")
        for e in STRATA:
            if e not in nombres:
                dat(f"Bloque '{b['title']}': la base no trae el estrato '{e}'; sus celdas quedan vacías")

    # --- 1-bis. Renglón "0 a 10" (rasgo «micro solo en 0 a 10», sección 1-bis). Dos identidades
    # de la base, comprobadas solo donde están todas las cifras (con un faltante se avisa):
    #   a) cada cifra de "0 a 10" + De 11 a 50 + De 51 a 250 + De 251 y más = el Total;
    #   b) unidades económicas de "0 a 10" = Hasta 2 + 3 a 5 + De 6 a 10 (tabulado 37).
    # Una diferencia es un aviso de datos: se publica lo que dice la base.
    con_0a10 = [b for b in blocks if b.get("cero_a_diez")]
    if con_0a10:
        res["controles"].append("Renglón «0 a 10»: sus cifras + las de 11 personas o más = Total de la "
                                "actividad; unidades económicas de «0 a 10» = Hasta 2 + 3 a 5 + De 6 a 10")
    for b in con_0a10:
        c10 = b["cero_a_diez"]
        idx = {norm(r["estrato"]): r for r in b["rows"]}
        grandes = [idx.get(e) for e in STRATA[3:]]
        campos = [(k, c10[k], [g[k] if g else None for g in grandes], idx["Total de la actividad"][k] if "Total de la actividad" in idx else None)
                  for k in CAMPOS_ABSOLUTOS]
        campos += [(f"tecnología: {TECH_NAMES[i]}", c10["tech"][i], [g["tech"][i] if g else None for g in grandes],
                    b["rows"][0]["tech"][i]) for i in range(len(TECH_NAMES))]
        campos += [(f"fuente: {SOURCE_NAMES[i]}", c10["sources"][i], [g["sources"][i] if g else None for g in grandes],
                    b["rows"][0]["sources"][i]) for i in range(len(SOURCE_NAMES))]
        for campo, v10, vg, vt in campos:
            if v10 is None:
                continue
            if vt is None or any(v is None for v in vg):
                dat(f"'{b['title']}', «0 a 10», {campo}: identidad no verificable (0 a 10 + estratos de "
                    "11 o más = Total): falta una cifra")
            elif not igual(v10 + sum(vg), vt):
                dat(f"'{b['title']}', {campo}: «0 a 10» + estratos de 11 o más = {v10 + sum(vg)} y el "
                    f"Total = {vt}. Se publica lo que dice la base")
        micros = [idx.get(e) for e in MICRO]
        if c10["ue"] is not None and all(m is not None and m["ue"] is not None for m in micros):
            if not igual(c10["ue"], sum(m["ue"] for m in micros)):
                dat(f"'{b['title']}': unidades económicas de «0 a 10» = {c10['ue']} y Hasta 2 + 3 a 5 + "
                    f"De 6 a 10 = {sum(m['ue'] for m in micros)}")

    # --- 2. Celdas vacías de la base: faltantes (no se leen como 0)
    res["controles"].append("Celdas vacías de la base en las columnas que usa el motor: faltantes que "
                            "bloquean los porcentajes que las usan (no se leen como 0)")
    for b in blocks:
        for celda, var, estrato in b.get("vacios", []):
            dat(f"Hoja '{b.get('hoja')}' {celda}: celda vacía, sin dato; los porcentajes que la usan "
                f"no se publican ({var}; '{b['title']}', {estrato})")

    # --- 2-bis. Rasgo «estrato vacío sin unidades» (sección 3-bis; decisión 6, 3 dic 2026).
    # Aplicado: aviso metodológico (cifra derivada). Renglón vacío completo sin aplicar: aviso
    # de datos con la condición que falló; sus celdas ya se avisaron arriba como faltantes.
    res["controles"].append("Renglón de estrato vacío completo: se toma como estrato sin unidades (0) solo "
                            "si los demás estratos suman exactamente el Total en unidades económicas, "
                            "personal ocupado y producción bruta, sin estratos agrupados")
    for b in blocks:
        res["metodologicos"].extend(nota_estratos_vacios_cero(b))
        for e, fila, motivo in b.get("estratos_vacios_sin_cero", []):
            if e in b.get("estratos_sin_renglon", []):      # D3: un aviso por estrato
                dat(f"'{b['title']}', estrato '{e}' (hoja '{b.get('hoja')}'): la base no trae el "
                    f"renglón y NO se toma como estrato sin unidades porque {motivo}; sus celdas "
                    f"quedan vacías (faltantes) en las hojas finales")
                continue
            dat(f"'{b['title']}', estrato '{e}' (hoja '{b.get('hoja')}', fila {fila} de la base): el "
                f"renglón viene vacío y NO se toma como estrato sin unidades porque {motivo}; sus "
                f"celdas siguen como faltantes")

    # --- 3. Identidades de la base: H + M = Personal; mujeres + hombres informales = personal informal
    # Con un faltante la identidad no se puede comprobar: se avisa cuál falta, no se salta en silencio.
    res["controles"].append("Base: Hombres + Mujeres = Personal ocupado; Mujeres + Hombres informales = Personal informal")
    sexo_ok = inf_ok = True
    for b in blocks:
        for r in b["rows"]:
            faltan = [k for k in ("hombres", "mujeres", "personal") if r[k] is None]
            if faltan:
                dat(f"'{b['title']}', {r['estrato']}: identidad no verificable (Hombres + Mujeres = "
                    f"Personal ocupado): falta {', '.join(faltan)}")
            elif not igual(r["hombres"] + r["mujeres"], r["personal"]):
                sexo_ok = False
                dat(f"'{b['title']}', {r['estrato']}: Hombres + Mujeres = {r['hombres'] + r['mujeres']} "
                    f"y Personal ocupado = {r['personal']}")
            faltan = [k for k in ("inf_muj", "inf_hom", "inf_pers") if r[k] is None]
            if faltan:
                dat(f"'{b['title']}', {r['estrato']}: identidad no verificable (Mujeres + Hombres "
                    f"informales = Personal informal): falta {', '.join(faltan)}")
            elif not igual(r["inf_muj"] + r["inf_hom"], r["inf_pers"]):
                inf_ok = False
                dat(f"'{b['title']}', {r['estrato']}: Mujeres + Hombres informales = "
                    f"{r['inf_muj'] + r['inf_hom']} y Personal informal = {r['inf_pers']}")

    # --- 4. Bloque 1 (agregado) = suma de los demás bloques, campo por campo y estrato por estrato
    integrada = bool(blocks) and blocks[0]["title"].startswith("Suma de las partes")
    if len(blocks) > 1 and not integrada:
        res["controles"].append("Bloque 1 (agregado) = suma de los demás bloques, en los 40 campos absolutos y los 7 renglones")
        idx = [{norm(r["estrato"]): r for r in b["rows"]} for b in blocks]
        for e, r1 in idx[0].items():
            otros = [(blocks[j]["title"], d[e]) for j, d in enumerate(idx) if j > 0 and e in d]
            pares = [(k, r1[k], [(t, o[k]) for t, o in otros]) for k in CAMPOS_ABSOLUTOS]
            pares += [(f"tecnología: {TECH_NAMES[i]}", r1["tech"][i], [(t, o["tech"][i]) for t, o in otros]) for i in range(len(TECH_NAMES))]
            pares += [(f"fuente: {SOURCE_NAMES[i]}", r1["sources"][i], [(t, o["sources"][i]) for t, o in otros]) for i in range(len(SOURCE_NAMES))]
            # Con un faltante en el agregado o en una parte no se puede comparar: se avisa cuál falta.
            for campo, agregado, partes in pares:
                faltan = (["el agregado"] if agregado is None else []) + [t for t, v in partes if v is None]
                if faltan:
                    dat(f"'{blocks[0]['title']}', {e}, {campo}: identidad no verificable (agregado = suma "
                        f"de los demás bloques): falta {'; '.join(faltan)}")
                    continue
                suma = sum(v for _, v in partes)
                if not igual(agregado, suma):
                    dat(f"'{blocks[0]['title']}', {e}, {campo}: el agregado dice {agregado} y la suma de "
                        f"los demás bloques da {suma}. Se publica lo que dice el agregado")
    elif integrada:
        res["controles"].append("Bloque 1 construido por el programa (industria integrada): no se compara contra sus partes")

    # --- 5. Avisos metodológicos fijos
    for b in blocks:
        if informalidad_solo_en_total(b):
            res["metodologicos"].append(
                f"Indicadores 05 y 12, '{b['title']}': el INEGI no publica la informalidad por estrato; "
                "como toda unidad informal tiene hasta 5 personas (definición censal), los informales de "
                "'Hasta 5' son los del Total de la actividad (cifra derivada; tutora, 13 nov 2026). El "
                "denominador es Hasta 2 + 3 a 5")
    res["metodologicos"].append("Indicadores 05 y 12: 'Hasta 5' = Hasta 2 + 3 a 5. La informalidad se mide "
                                "solo en las unidades de hasta 5 personas ocupadas, no en toda la industria")

    # --- 6. Hojas finales: cada porcentaje entre 0 y 100; sin errores escritos como dato
    por_num = {Path(f).name[:2]: f for f in files}
    res["controles"].append("Hojas finales: cada porcentaje entre 0 y 100 y ninguna celda de error (#DIV/0! etc.)")
    for f in files:
        wb = load_workbook(f, data_only=False)
        for h in HOJAS_FINALES:
            if h not in wb.sheetnames:
                continue
            for fila in wb[h].iter_rows():
                for c in fila:
                    v = c.value
                    if c.data_type == "e" or (isinstance(v, str) and v.startswith("#")):
                        err(f"{Path(f).name} {h}!{c.coordinate}: celda de error '{v}' (debe quedar vacía)")
                    elif isinstance(v, (int, float)) and not isinstance(v, bool) and not 0 <= v <= 100:
                        err(f"{Path(f).name} {h}!{c.coordinate}: {v} fuera de 0 a 100")

    def num(v):
        return isinstance(v, (int, float)) and not isinstance(v, bool)

    # --- 7. 01: los 6 estratos de cada columna suman ~100 (bajo cada fila 'Total')
    if "01" in por_num:
        res["controles"].append(f"01: en UE, personal y producción, los 6 estratos suman 100 ± {TOL_01}")
        base01_ok = True
        for b in blocks:
            for k in ("ue", "personal", "prod"):
                faltan = [norm(r["estrato"]) for r in b["rows"] if r[k] is None]
                if faltan:              # con un faltante no se puede comprobar: se avisa cuál falta
                    dat(f"01, '{b['title']}', {k}: identidad no verificable (los estratos suman el "
                        f"Total de la actividad): falta {'; '.join(faltan)}")
                elif not igual(sum(r[k] for r in b["rows"][1:]), b["rows"][0][k]):
                    base01_ok = False
        ws = load_workbook(por_num["01"])["TablasCon100"]
        for r in range(1, ws.max_row + 1):
            if ws.cell(r, 1).value != "Total":
                continue
            for col in (3, 4, 5):
                vals = [ws.cell(r + k, col).value for k in range(1, 7)]
                if all(num(v) for v in vals) and abs(sum(vals) - 100) > TOL_01:
                    msg = f"01 TablasCon100 columna {get_column_letter(col)}, bajo la fila {r}: los 6 estratos suman {round(sum(vals), 1)}"
                    (err if base01_ok else dat)(msg + ("" if base01_ok else " (en la base, los estratos no suman el Total)"))

    # --- 8. 09: un solo 'Agregado', que es el bloque 1; Hombres + Mujeres ~100 en cada renglón
    if "09" in por_num:
        res["controles"].append(f"09: exactamente un renglón con Nivel = 'Agregado' (el bloque 1) y Hombres + Mujeres = 100 ± {TOL_SEXO}")
        ws = load_workbook(por_num["09"])["Tablas"]
        if ws.cell(1, 4).value != "Nivel":
            err("09 Tablas: falta la columna 'Nivel' en D1")
        agregados = [r for r in range(2, ws.max_row + 1) if ws.cell(r, 4).value == "Agregado"]
        if len(agregados) != 1:
            err(f"09 Tablas: {len(agregados)} renglones con Nivel = 'Agregado' (debe haber exactamente uno)")
        elif blocks and ws.cell(agregados[0], 1).value != first_activity_label(blocks[0]):
            err(f"09 Tablas: el renglón 'Agregado' es '{ws.cell(agregados[0], 1).value}' y el bloque 1 es '{first_activity_label(blocks[0])}'")
        for r in range(2, ws.max_row + 1):
            h_, m_ = ws.cell(r, 2).value, ws.cell(r, 3).value
            if num(h_) and num(m_) and abs(h_ + m_ - 100) > TOL_SEXO:
                (err if sexo_ok else dat)(f"09 Tablas renglón {r}: Hombres + Mujeres = {round(h_ + m_, 1)}")

    # --- 9. 10: Mujeres + Hombres ~100 en cada estrato
    if "10" in por_num:
        res["controles"].append(f"10: Mujeres + Hombres = 100 ± {TOL_SEXO} en cada estrato")
        ws = load_workbook(por_num["10"])["Final"]
        for r in range(1, ws.max_row + 1):
            m_, h_ = ws.cell(r, 3).value, ws.cell(r, 4).value
            if num(m_) and num(h_) and abs(m_ + h_ - 100) > TOL_SEXO:
                (err if sexo_ok else dat)(f"10 Final renglón {r}: Mujeres + Hombres = {round(m_ + h_, 1)}")

    # --- 10. 12: % Mujeres + % Hombres del personal informal ~100
    if "12" in por_num:
        res["controles"].append(f"12: % Mujeres + % Hombres del personal informal = 100 ± {TOL_SEXO}")
        ws = load_workbook(por_num["12"])["Final"]
        for r in range(1, ws.max_row + 1):
            m_, h_ = ws.cell(r, 3).value, ws.cell(r, 4).value
            if num(m_) and num(h_) and abs(m_ + h_ - 100) > TOL_SEXO:
                (err if inf_ok else dat)(f"12 Final renglón {r}: % Mujeres + % Hombres = {round(m_ + h_, 1)}")

    # --- 11. Hoja final = hoja de cálculo (CE7-B)
    comparar_final_con_calculo(blocks, files, res)
    return res


def create_validation_docx(report, filename="VALIDACION_FORMULAS.docx", verif=None):
    """Documento de validación de UNA industria. report: conteo de fórmulas de
    validate_workbooks. verif: resultado de verificar_ce (CE7). El "Resultado" depende
    de lo que se encontró; ya no es una frase fija."""
    doc = Document(); section = doc.sections[0]
    section.top_margin = Inches(0.7); section.bottom_margin = Inches(0.7); section.left_margin = Inches(0.7); section.right_margin = Inches(0.7)
    doc.styles["Normal"].font.name = "Arial"; doc.styles["Normal"].font.size = Pt(10)
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; run = p.add_run("Validación de fórmulas y hojas finales"); run.bold = True; run.font.size = Pt(16)
    p = doc.add_paragraph(); p.add_run("Las hojas de cálculo ").bold = True; p.add_run("(Calc, BaseCalc, BaseCalcEstratos y Base en Por sexo) conservan fórmulas.")
    p = doc.add_paragraph(); p.add_run("Las hojas finales ").bold = True; p.add_run("(Tabla, Tablas, Final, Hoja1 y TablasCon100) no contienen fórmulas.")
    p = doc.add_paragraph(); p.add_run("Los porcentajes ").bold = True; p.add_run("se formatearon a un decimal: 0.0.")
    table = doc.add_table(rows=1, cols=4); table.alignment = WD_TABLE_ALIGNMENT.CENTER; table.style = "Table Grid"
    heads = ["Archivo", "Hojas", "Fórmulas en hojas de cálculo", "Fórmulas en hojas finales"]
    def shade_cell(cell, fill):
        tcPr = cell._tc.get_or_add_tcPr(); shd = OxmlElement("w:shd"); shd.set(qn("w:fill"), fill); tcPr.append(shd)
    for i, h in enumerate(heads): table.rows[0].cells[i].text = h; shade_cell(table.rows[0].cells[i], "94DCF8")
    for item in report:
        cells = table.add_row().cells
        for i, val in enumerate(item): cells[i].text = str(val)
    p = doc.add_paragraph(); p.add_run("Fórmulas: correcto. ").bold = True; p.add_run("Todos los archivos tienen fórmulas en sus hojas de cálculo y cero fórmulas en sus hojas finales.")
    if verif is None:
        p = doc.add_paragraph(); p.add_run("Este documento NO incluye la verificación de cifras.").bold = True
        doc.save(filename); return filename

    # --- Verificación de cifras (verificar_ce, CE7)
    p = doc.add_paragraph(); run = p.add_run("Verificación de cifras"); run.bold = True; run.font.size = Pt(13)
    clases = [("Errores", verif["errores"], "El programa produjo algo incorrecto o violó el contrato con el Word. Impide la entrega."),
              ("Avisos de datos", verif["datos"], "La anomalía ya está en la base del INEGI. Se informa; no se corrige."),
              ("Avisos metodológicos", verif["metodologicos"], "Decisión consciente del cálculo que el lector debe conocer.")]
    t = doc.add_table(rows=1, cols=3); t.alignment = WD_TABLE_ALIGNMENT.CENTER; t.style = "Table Grid"
    for i, h in enumerate(["Clase", "Cantidad", "Qué significa"]): t.rows[0].cells[i].text = h; shade_cell(t.rows[0].cells[i], "94DCF8")
    for nombre, lista, que in clases:
        c = t.add_row().cells; c[0].text = nombre; c[1].text = str(len(lista)); c[2].text = que
    p = doc.add_paragraph(); p.add_run("Porcentajes finales comparados con su fórmula: ").bold = True; p.add_run(str(verif.get("parejas", 0)))
    p = doc.add_paragraph(); p.add_run("Controles ejecutados").bold = True
    for ctl in verif["controles"]:
        doc.add_paragraph(ctl, style="List Bullet")
    for nombre, lista, _ in clases:
        if lista:
            p = doc.add_paragraph(); p.add_run(f"{nombre} ({len(lista)})").bold = True
            for m in lista:
                doc.add_paragraph(m, style="List Bullet")
    p = doc.add_paragraph()
    if verif["errores"]:
        p.add_run(f"Resultado: {len(verif['errores'])} ERRORES. ").bold = True
        p.add_run("Los Excel de esta industria no deben entregarse hasta corregirlos.")
    else:
        p.add_run("Resultado: 0 errores en los controles listados. ").bold = True
        p.add_run("Los avisos se informan para su revisión y no impiden la entrega.")
    doc.save(filename); return filename

# ============================================================
# 7. MAIN
# ============================================================
FUENTE_CE = "Fuente: INEGI. Censos Económicos (CE), 2024."

def _col(k):
    return get_column_letter(C[k])

# Ficha de cada indicador: qué mide, de qué columnas sale y cómo leerlo (PLAN 9.22 n, o, p).
FICHAS = {
    "01": ("Distribución por estrato de personal ocupado",
           f"Valor del estrato: UE ({_col('ue')}), personal ocupado ({_col('personal')}) y producción bruta ({_col('prod')})",
           "El mismo valor en 'Total de la actividad' del bloque",
           "Los 6 estratos suman 100 (± 0.3 por redondeo). Hojas Oraciones (E11: campos de las "
           "oraciones comparativas del Word, con su regla y origen en cada fila) e "
           "Importancia_clases (E13: participación de cada unidad en el total de la industria)."),
    "02": ("Unidades económicas que utilizaron tecnología digital",
           f"UE que sí utilizaron tecnología digital ({_col('digital_si')})",
           f"Total de UE del estrato ({_col('ue')})",
           f"En esta base {_col('ue')} = {_col('digital_si')} + {_col('digital_no')} (Sí + No)."),
    "03": ("Unidades económicas que realizaron ventas por internet",
           f"UE que sí realizaron ventas por internet ({_col('internet_si_ue')})",
           f"Total de UE del estrato ({_col('ue')})",
           f"El universo de la pregunta (AE) es igual a {_col('ue')} en esta base. No se usa AF + AG porque AF "
           "viene vacía en algunas hojas (Cerveza)."),
    "04": ("Unidades económicas que obtuvieron financiamiento",
           f"UE que sí obtuvieron financiamiento ({_col('fin_si')})",
           f"Total de UE del estrato ({_col('ue')})", ""),
    "05": ("Unidades económicas informales (hasta 5 personas)",
           f"UE informales ({_col('inf_ue')}) de los estratos Hasta 2 y 3 a 5",
           f"Total de UE ({_col('ue')}) de los mismos estratos",
           "Mide la informalidad SOLO en las unidades de hasta 5 personas ocupadas (definición de los "
           "Censos Económicos); no es la informalidad de toda la industria."),
    "06": ("Tipo de tecnología digital utilizada",
           f"UE que usaron cada tecnología ({get_column_letter(TECH_COLS[0][0])} a {get_column_letter(TECH_COLS[-1][0])})",
           f"UE que sí utilizaron tecnología digital ({_col('digital_si')})",
           "Respuesta múltiple: los porcentajes no suman 100."),
    "07": ("Fuentes de financiamiento",
           f"UE que obtuvieron cada fuente ({get_column_letter(SOURCE_COLS[0][0])} a {get_column_letter(SOURCE_COLS[-1][0])})",
           f"UE que sí obtuvieron financiamiento ({_col('fin_si')})",
           "Respuesta múltiple: los porcentajes no suman 100."),
    "08": ("Ingresos de las unidades que venden por internet",
           f"Ingresos TOTALES de las UE que sí venden por internet ({_col('ing_si')})",
           f"Total de los ingresos ({_col('ing_total')})",
           "Mide qué parte de los ingresos totales corresponde a las unidades que venden por internet; "
           "NO es el porcentaje de las ventas hechas por internet."),
    "09": ("Personal ocupado según sexo",
           f"Hombres ({_col('hombres')}) y mujeres ({_col('mujeres')}), renglón 'Total de la actividad' de cada bloque",
           f"Personal ocupado total ({_col('personal')})",
           "La columna Nivel marca con 'Agregado' el renglón de la industria (bloque 1)."),
    "10": ("Personal ocupado por estrato según sexo",
           f"Mujeres ({_col('mujeres')}) y hombres ({_col('hombres')}) del estrato",
           f"Personal ocupado total del estrato ({_col('personal')})", ""),
    "11": ("Unidades económicas que contrataron personal con discapacidad",
           f"UE que sí contrataron personal con discapacidad ({_col('disc_si_ue')})",
           f"UE de la sección de discapacidad ({_col('disc_total_ue')} = O + P)",
           f"En esta base {_col('disc_total_ue')} = {_col('ue')} (total de UE)."),
    "12": ("Personal ocupado informal según sexo (hasta 5 personas)",
           f"Mujeres ({_col('inf_muj')}) y hombres ({_col('inf_hom')}) informales; tasas: {_col('inf_muj')}/{_col('mujeres')}, "
           f"{_col('inf_hom')}/{_col('hombres')} y {_col('inf_pers')}/{_col('personal')}",
           f"Personal ocupado informal ({_col('inf_pers')}); en las tasas, el personal de cada sexo o el total",
           "Solo existe personal informal en los estratos Hasta 2 y 3 a 5 (hasta 5 personas)."),
}

# Indicadores cuyos renglones salen de filas_tema (sección 1-bis): pueden traer "0 a 10".
INDICADORES_0A10 = ("02", "03", "04", "06", "07", "08", "11")


def agregar_hoja_fuente(filename, hoja_base, con_0a10=False, con_inf_total=False,
                        notas_estrato_vacio=()):
    """Agrega al final del Excel la hoja 'Fuente': fuente, ficha del indicador y cómo
    leerlo. Con `con_0a10` (algún bloque trae el renglón "0 a 10"), los indicadores de
    INDICADORES_0A10 llevan además la nota de ese estrato. `notas_estrato_vacio`: una nota por
    renglón al que se aplicó el rasgo «estrato vacío sin unidades» (sección 3-bis); va en los
    12 Excel, porque el 0 entra a todos. Es una hoja nueva: no cambia ninguna hoja final ni de cálculo, que son las
    que leen el Word, las gráficas y verificar_ce."""
    indicador, numerador, denominador, nota = FICHAS[Path(filename).name[:2]]
    wb = load_workbook(filename)
    ws = wb.create_sheet("Fuente")
    filas = [(FUENTE_CE, True), ("", False),
             (f"Indicador: {indicador}", True),
             (f"Numerador: {numerador}", False),
             (f"Denominador: {denominador}", False),
             (f"Hoja de la base: {hoja_base}", False)]
    if nota:
        filas.append((f"Nota: {nota}", False))
    if con_inf_total and Path(filename).name[:2] in ("05", "12"):
        filas.append(("Informalidad solo en el total: si el INEGI no publica la informalidad por "
                      "estrato, los informales de «Hasta 5» son los del Total de la actividad, porque "
                      "toda unidad informal tiene hasta 5 personas (definición censal). Es una cifra "
                      "derivada; el denominador es Hasta 2 + 3 a 5.", False))
    if con_0a10 and Path(filename).name[:2] in INDICADORES_0A10:
        filas.append(("Micros en «0 a 10»: si el INEGI publica este tema solo para las micro juntas "
                      "(de 0 a 10 personas), la tabla trae el estrato «0 a 10» en lugar de Hasta 2, "
                      "3 a 5 y De 6 a 10; con él, «0 a 10» + De 11 a 50 + De 51 a 250 + De 251 y más "
                      "= Total de la actividad.", False))
    for nota in notas_estrato_vacio:
        filas.append((f"Estrato vacío sin unidades: {nota}", False))
    filas += [("Porcentajes con un decimal. Celda vacía en una hoja final = sin universo "
               "(denominador 0): no aplica, no es 0 %.", False),
              ("Las hojas de cálculo conservan las fórmulas ROUND(numerador/denominador*100,1).", False)]
    for r, (texto, negrita) in enumerate(filas, 1):
        style_cell(ws.cell(r, 1, texto), bold=negrita, border=False)
    ws.column_dimensions["A"].width = 120
    wb.save(filename)


def procesar_industria(blocks, industry, short):
    """Genera los 12 Excel + VALIDACION_FORMULAS.docx de UNA industria en la carpeta actual.
    El Excel 01 lleva además las hojas Oraciones e Importancia_clases (sección 5b).
    Devuelve (output_files, None, verif): verif es el resultado de verificar_ce, para que
    ejecutar.py lo muestre en el RESUMEN y no arme el PAQUETE si hay errores. Desde el 20
    oct 2026 (petición de la tutora) este motor NO arma su propio ZIP: el único paquete por
    industria es el PAQUETE_<Industria>_*.zip de ejecutar.py; antes el ZIP interno
    (ZIP_FINAL_<short>_Todos_los_Indicadores.zip) viajaba dentro del PAQUETE con los
    mismos 12 Excel repetidos. El segundo valor se conserva como None para no cambiar la
    firma. Un ZIP interno de una corrida anterior se borra para que no entre al PAQUETE."""
    for viejo in Path(".").glob("ZIP_FINAL_*_Todos_los_Indicadores.zip"):
        viejo.unlink()
        print(f"[CE ZIP] {short}: se borró {viejo.name} (ya no se genera; el paquete es el PAQUETE_*.zip)")
    output_files = []
    output_files.append(make_estratos(blocks, industry, short))
    output_files.append(make_uso_tics(blocks, short))
    output_files.append(make_ventas_internet(blocks, short))
    output_files.append(make_financiamiento(blocks, short))
    output_files.append(make_ue_informales(blocks, short))
    output_files.append(make_cuales_tics(blocks, short))
    output_files.append(make_fuentes_financiamiento(blocks, short))
    output_files.append(make_ingresos_internet(blocks, short))
    output_files.append(make_por_sexo(blocks, short))
    output_files.append(make_po_sexo_estratos(blocks, short))
    output_files.append(make_discapacidad(blocks, short))
    output_files.append(make_informales_sexo(blocks, short))
    hoja_base = ", ".join(sorted({b.get("hoja") for b in blocks if b.get("hoja")})) or "(no registrada)"
    con_0a10 = any(b.get("cero_a_diez") for b in blocks)
    con_inf_total = any(informalidad_solo_en_total(b) for b in blocks)
    notas_vacio = [n for b in blocks for n in nota_estratos_vacios_cero(b)]
    for f in output_files:
        agregar_hoja_fuente(f, hoja_base, con_0a10, con_inf_total, notas_vacio)
    report = validate_workbooks(output_files)
    verif = verificar_ce(blocks, output_files)
    print(f"[CE VERIF] {short}: {len(verif['errores'])} errores, {len(verif['datos'])} avisos de datos, "
          f"{len(verif['metodologicos'])} avisos metodológicos "
          f"({verif['parejas']} porcentajes finales comparados con su fórmula)")
    for m in verif["errores"]:
        print(f"    ERROR: {m}")
    for m in verif["datos"]:
        print(f"    AVISO DATOS: {m}")
    # Gráficas PNG para el Word (motores/graficas_ce.py, prompt 05 y PLAN 9.25 b): solo
    # con 0 errores. Con errores se borran las de una corrida anterior, para que el Word
    # no inserte una gráfica vieja como si fuera de estas cifras.
    if verif["errores"]:
        for viejo in Path("graficas").glob("ce*.png"):
            viejo.unlink()
        print(f"[CE PNG] {short}: no se generan las gráficas (la verificación tiene errores)")
    else:
        import graficas_ce
        png_ok, png_avisos, _ = graficas_ce.generar_graficas_ce(output_files)
        # ce13 (importancia de las clases, C-A2) solo existe con dos o más bloques, la misma
        # condición con la que hoja_importancia_clases escribe su hoja en el Excel 01. Con
        # dos o más bloques hay además, por unidad (bloques 2 a n), un ce01_tamano_<código>.png
        # uno por cada gráfica de columnas de graficas_ce.POR_UNIDAD y uno por cada tabla de
        # graficas_ce.TABLAS_POR_UNIDAD.
        por_unidad = 1 + len(graficas_ce.POR_UNIDAD) + len(graficas_ce.TABLAS_POR_UNIDAD)
        esperadas = len(graficas_ce.NOMBRES) - (0 if len(blocks) > 1 else 1) \
            + ((len(blocks) - 1) * por_unidad if len(blocks) > 1 else 0)
        print(f"[CE PNG] {short}: {len(png_ok)} de {esperadas} gráficas en graficas/")
        for m in png_avisos:
            print(f"    AVISO PNG: {m}")
        verif["png"] = png_avisos                       # ejecutar.py los lleva al RESUMEN (⚠)
    create_validation_docx(report, verif=verif)
    return output_files, None, verif




def sumar_bloques(bloques_partes, titulo):
    """Construye un bloque agregado sumando, estrato por estrato, todos los campos
    numéricos (y las listas de TICs y fuentes elemento a elemento) de los bloques
    parte. Se usa para industrias integradas que vienen sin renglón de suma
    (p. ej. Tequila + Mezcal)."""
    ORDEN = ["Total de la actividad"] + STRATA
    NUM_KEYS = ["ue", "personal", "prod", "inf_ue", "inf_pers", "inf_muj", "inf_hom",
                "mujeres", "hombres", "disc_total_ue", "disc_si_ue", "digital_si",
                "digital_no", "internet_si_ue", "ing_total", "ing_no", "ing_si", "fin_si"]
    rows = []
    for e in ORDEN:
        partes = []
        for b in bloques_partes:
            for rec in b["rows"]:
                if norm(rec["estrato"]) == e:
                    partes.append(rec)
                    break
        if not partes:
            continue
        rec = {"estrato": e, "grupo": group_for(e)}
        # Si a una parte le falta la cifra, la suma también falta (no se completa con 0).
        for k in NUM_KEYS:
            rec[k] = suma_o_faltante(p[k] for p in partes)
        rec["tech"] = [suma_o_faltante(p["tech"][i] for p in partes) for i in range(len(partes[0]["tech"]))]
        rec["sources"] = [suma_o_faltante(p["sources"][i] for p in partes) for i in range(len(partes[0]["sources"]))]
        rows.append(rec)
    bloque = {"denom_source": titulo, "title": titulo, "rows": rows}
    # Renglón "0 a 10" (sección 1-bis): se suma solo si TODAS las partes lo traen; si a una
    # le falta, el agregado no lo lleva y sus temas se presentan con las micro de siempre.
    c10 = [b.get("cero_a_diez") for b in bloques_partes]
    if c10 and all(c10):
        rec = {"estrato": ESTRATO_0A10, "grupo": group_for(ESTRATO_0A10)}
        for k in NUM_KEYS:
            rec[k] = suma_o_faltante(p[k] for p in c10)
        rec["tech"] = [suma_o_faltante(p["tech"][i] for p in c10) for i in range(len(c10[0]["tech"]))]
        rec["sources"] = [suma_o_faltante(p["sources"][i] for p in c10) for i in range(len(c10[0]["sources"]))]
        bloque["cero_a_diez"] = rec
    return bloque
