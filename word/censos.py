#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
word/censos.py — Módulo del Word (EQUIPO WORD, PLAN_EQUIPO.md sección 3):
capítulo de Censos Económicos (prompt 05), función capitulo_censos y sus
lectores de los 12 Excel CE y de la hoja Oraciones.

Se separó de reporte_mip.py el 22 oct 2026 (tarea W-A, sección 6.3 del plan).
Solo lectura y presentación: no calcula nada (contrato del 28 sep 2026).
"""

import re

from openpyxl import load_workbook

from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT

# Lectores, estilo e imágenes del mismo paquete del Word.
from word.lectores import *  # noqa: F401,F403
from word.formato import *   # noqa: F401,F403
from word.formato import _borde_celda, _margenes_celda, _sombrear_celda

# ----------------------------------------------------------------------
# Capítulo de Censos Económicos (prompts/05_Reporte_Word_Censos.md,
# "Estructura según la maqueta"; tarea W4 de PLAN_EQUIPO.md, 6.1)
# ----------------------------------------------------------------------
# Maqueta: documentos/Maqueta Cemento26.docx, capítulos "Características de
# las unidades económicas" y la parte de "Personal ocupado" hecha con Censos.
# Por ahora solo el agregado de la industria (el orden 1 de la hoja
# Rama_y_clases_detectadas del indicador 01); la repetición por clase espera
# la advertencia guardada 2 del prompt 05 (P-7).
#
# ORIGEN DE LOS DATOS. Cadena: datos/VariablesCE Requeridas_02NOV25.xlsx
# (INEGI, Censos Económicos 2024, una hoja por industria) → ejecutar.py y
# motores/generar_indicadores_SELECTOR.py (EQUIPO EXCEL) → los 12 Excel de
# resultados/<Industria>/Indicadores_CE/ → este programa, que solo lee.
# Numerador, denominador y columna de la base de cada indicador: prompt 05,
# "Origen de cada indicador". Este programa lee DOS cifras, nada más:
#   - Sección 5: indicador 08, hoja Tablas, bloque del agregado, fila "Total",
#     columna "%". Es el ingreso total de las unidades que venden por internet
#     (columna AJ de la base) entre el ingreso total de la industria (AH). No
#     es lo que se vendió por internet (advertencia guardada 1 del prompt 05).
#   - Sección 9: indicador 09, hoja Tablas, renglón del agregado, columnas
#     "Mujeres" y "Hombres": personal ocupado de cada sexo (I, J) entre el
#     personal ocupado total (E).
# Todo lo demás son gráficas y tablas que deja el EQUIPO EXCEL como PNG en
# Indicadores_CE/graficas/ (PLAN_EQUIPO.md 5.3 y 9.25) y textos fijos
# copiados de la maqueta. Las oraciones de la maqueta que comparan estratos
# o eligen el mayor NO se deciden aquí: el Word no compara (contrato del 28
# sep 2026, PLAN_EQUIPO.md 5.4). Desde el 19 oct 2026 (E11, decisión C-9) la
# etapa 1 escribe un valor por oración en la hoja Oraciones del Excel 01 y
# este programa solo lo pone en la plantilla (funciones oraciones_ce,
# estratos_prosa y oracion_tendencia); si falta, va un marcador [PENDIENTE].
# Secciones de la maqueta que NO entran por decisión del dueño del repo
# (29 sep 2026, "Pendiente, NO ahora" del prompt 05): número de unidades
# económicas 2003-2025, puestos de trabajo e índice de personal ocupado,
# mujeres frente a otros sectores y su evolución, y remuneraciones.
FUENTE_CE = "Fuente: INEGI. Censos Económicos (CE), 2024."
ANCHO_GRAFICA_CE = 6.0     # pulgadas: gráficas de barras de los indicadores CE
ANCHO_TABLA_CE = 7.5       # pulgadas: tablas 06 y 07, al ancho de texto (19.05 cm)
# Gráficas por unidad (maqueta VF pp. 48 a 88): más chicas que la de la industria, para que
# quepan hasta tres por página con su título y su fuente. Las tablas por unidad (06 y 07)
# van al ancho de la de la industria, una por página, como en la maqueta.
ANCHO_GRAFICA_UNIDAD_CE = 4.2

# Nombre fijo del PNG que deja el EQUIPO EXCEL en Indicadores_CE/graficas/
# (prompt 05, "Lo que el Word necesita del Excel de Censos", punto 1).
IMAGENES_CE = {
    "tamano": "ce01_tamano.png",
    "tecnologia": "ce02_tecnologia.png",
    "ventas": "ce03_ventas_internet.png",
    "financiamiento": "ce04_financiamiento.png",
    "informales": "ce05_informales.png",
    "tipos_tecnologia": "ce06_tipos_tecnologia.png",
    "fuentes_financiamiento": "ce07_fuentes_financiamiento.png",
    "ingresos_internet": "ce08_ingresos_internet.png",
    "sexo": "ce09_sexo.png",
    "sexo_estrato": "ce10_sexo_estrato.png",
    "discapacidad": "ce11_discapacidad.png",
    "informales_sexo": "ce12_informales_sexo.png",
}

# Tabla de rangos de tamaño de la maqueta (sección 1). Texto fijo: es el
# acuerdo de estratificación de la Secretaría de Economía (DOF, 30 jun 2009)
# para la industria. Para comercio y servicios ese acuerdo usa otros cortes, pero la tutora
# decidió (pregunta 4, 16 dic 2026; C-10 del prompt 05) que el estrato de 51 a 250 se llame
# «Medianas» también en servicios: la misma tabla para todas las industrias.
RANGOS_TAMANO = (("Micro", "Hasta 10 personas"),
                 ("Pequeñas", "De 11 a 50 personas"),
                 ("Medianas", "De 51 a 250 personas"),
                 ("Grandes", "De 251 y más personas"))
NOTA_RANGOS = ("Nota: Acuerdo por el que se establece la estratificación de las micro, "
               "pequeñas y medianas empresas. Publicado por la Secretaría de Economía en "
               "el Diario Oficial de la Federación.")
FUENTE_RANGOS = ("Fuente: Secretaría de Economía. Diario Oficial de la Federación el 30 "
                 "de junio de 2009.")
NOTA_MULTIPLE = "Nota: Los porcentajes no suman cien debido a respuestas múltiples."

# Informalidad (secciones 8 y 12): definición censal copiada de la maqueta.
# Única corrección: "son aquellas que" (la maqueta dice "aquellos", sin
# concordar con "unidades económicas").
INTRO_INFORMAL_UE = ("De acuerdo con la definición de los Censos Económicos, las unidades "
                     "económicas que operan bajo un esquema de informalidad son aquellas "
                     "que tienen hasta 5 personas ocupadas y que cumplen las condiciones "
                     "de informalidad que están mencionadas abajo.")
INTRO_INFORMAL_PO = ("De acuerdo con la definición de los Censos Económicos, este tipo de "
                     "relación laboral se da en las unidades económicas con hasta 5 "
                     "personas ocupadas que cumplen las condiciones de informalidad que "
                     "están mencionadas abajo.")
DEFINICION_INFORMAL = ("Para efectos censales se define como informales a las unidades "
                       "económicas que tienen todas y cada una de las siguientes "
                       "características:")
CONDICIONES_INFORMAL = (
    "Tienen cinco personas ocupadas o menos.",
    "No pagan “Contribuciones patronales a regímenes de seguridad social” ni “Otras "
    "prestaciones sociales”.",
    "No forman parte de una empresa con varios establecimientos.",
    "No cuentan con personal proporcionado por otra razón social, y no tienen pagos a "
    "otra razón social que contrata al personal y se los proporciona.",
    "No tienen gastos por servicios contables, legales y de administración.",
    "No tienen gastos por asesoría comercial, mercadotecnia y servicios conexos.",
    "No utilizan un sistema contable, ni pagan los servicios de un contador externo para "
    "llevar sus cuentas.",
)

# Títulos de las doce gráficas del capítulo de Censos, por número de indicador:
# (título, línea de unidades). Los usa capitulo_censos (abajo) y también
# exportar_csv.py para que el CSV de maqueta/ de cada indicador lleve el mismo
# título que la gráfica del Word (prompt 06). {IND} es el nombre editorial.
TITULOS_GRAFICA_CE = {
    "01": ("Unidades económicas de {IND}, por estrato de personal", "(Porcentaje)"),
    "02": ("Establecimientos que utilizaron algún tipo de tecnología digital en {IND}, "
           "por estrato de personal", "(Porcentajes respecto al total de cada estrato)"),
    "03": ("Establecimientos que realizaron ventas por internet de {IND}, por estrato "
           "de personal", "(Porcentajes respecto al total de cada estrato)"),
    "04": ("Establecimientos que obtuvieron financiamiento en {IND}, por estrato de "
           "personal", "(Porcentaje)"),
    "05": ("Establecimientos que operan bajo un esquema informal en {IND} (hasta 5 "
           "personas)", "(Porcentaje)"),
    "06": ("Tipo de tecnología digital utilizada en {IND}, por estrato de personal",
           "(Porcentajes respecto a las unidades económicas que utilizaron tecnología "
           "digital en cada estrato)"),
    "07": ("Fuentes de financiamiento de {IND}, por estrato de personal",
           "(Porcentajes respecto a las unidades económicas que obtuvieron "
           "financiamiento en cada estrato)"),
    "08": ("Ingresos de las unidades económicas que realizaron ventas por internet "
           "respecto al total de los ingresos de {IND}, por estrato de personal",
           "(Porcentajes respecto al total de cada estrato)"),
    "09": ("Personal ocupado en {IND} según sexo", "(Porcentaje)"),
    "10": ("Personal ocupado de {IND} según sexo por estrato de personal",
           "(Porcentajes respecto al total de cada estrato)"),
    "11": ("Establecimientos de {IND} que contrataron personal ocupado con "
           "discapacidad, por estrato de personal",
           "(Porcentajes respecto al total de cada estrato)"),
    "12": ("Personal ocupado que opera bajo un esquema informal en {IND} por sexo "
           "(hasta 5 personas)", "(Porcentaje)"),
}


def titulo_grafica_ce(num, IND):
    """(título, unidades) de la gráfica del indicador `num` con el nombre editorial."""
    titulo, unidades = TITULOS_GRAFICA_CE[num]
    return titulo.replace("{IND}", IND), unidades


def titulo_grafica_unidad_ce(num, unidad):
    """(título, unidades) de la gráfica por unidad del indicador `num`: el de la industria con
    la unidad en su lugar, como en la maqueta VF ("en la clase 316211 …"); "del subsector …"
    cuando la unidad empieza con "el"."""
    titulo, unidades = TITULOS_GRAFICA_CE[num]
    if unidad.startswith("el "):
        titulo = titulo.replace("de {IND}", "del " + unidad[3:])
    return titulo.replace("{IND}", unidad), unidades


def png_unidad_ce(clave, codigo):
    """Nombre del PNG por unidad que deja el EQUIPO EXCEL junto al de la industria: el mismo
    con "_<código>" (motores/graficas_ce.py, PR #89 a #91 del 2 nov 2026):
    ce02_tecnologia_316211.png, ce07_fuentes_financiamiento_316211.png, etc."""
    return IMAGENES_CE[clave].replace(".png", f"_{codigo}.png")


# Rasgo «clase que una fuente no publica» (aprobado por la tutora el 3 nov 2026; CLAUDE.md,
# reglas por rasgo): algunos temas de Censos solo se publican para el agregado de la industria
# (en la industria gráfica, tecnología, ventas por internet, financiamiento y discapacidad solo
# existen para la rama 3231). Su gráfica por clase no se dibuja (graficas_ce.py la bloquea) y el
# Word, en lugar de un [PENDIENTE], explica con una nota que la fuente no publica el tema por
# clase. Se detecta en la hoja final del indicador: el bloque de la unidad no trae ninguna cifra
# publicada (ni número ni "—") y el del agregado sí. Solo se mira si hay cifra; no se calcula.
# El rasgo es «el tema solo se publica por rama», no «la industria tiene rector» (15 dic 2026):
# en una industria sin rector y con clases de varias ramas (Química, 15 clases de seis ramas)
# ninguna clase ni el bloque «Suma de …» traen cifras del tema, porque el INEGI solo publica los
# tabulados 80, 25, 18 y 22 hasta rama (motores/libro_ce.py, «Solo a nivel rama»). El Word no
# escribe una página por clase: va una nota por cada rama que contiene clases de la industria
# (los cuatro primeros dígitos del código SCIAN de la clase), con las clases que agrupa.
HOJA_FINAL_CE = {"02": "Hoja1", "03": "Hoja1", "04": "Hoja1", "06": "Tablas", "07": "Tablas",
                 "08": "Tablas", "10": "Final", "11": "Final"}
_RE_BLOQUE_UNIDAD = re.compile(r"^(Rama|Clase|Subrama|Subsector|Sector)\s+(\d{2,6})\b")
RAYA_NO_APLICA = "—"


def unidades_sin_cifra_ce(carpeta, num):
    """(código del primer bloque, {código: número de celdas con cifra publicada}) de la hoja
    final del indicador `num` (HOJA_FINAL_CE), o None si no se puede leer. Cifra publicada =
    número o "—" (estrato sin unidades). Los bloques van uno debajo de otro (02, 03, 04, 08,
    10, 11) o lado a lado (06 y 07, títulos en el mismo renglón); cada uno se reconoce por su
    título ("Rama 3231 …", "Clase 323111 …") y abarca hasta el título siguiente."""
    x = excel_ce(carpeta, num)
    if x is None or num not in HOJA_FINAL_CE:
        return None
    wb = load_workbook(x, data_only=True)
    if HOJA_FINAL_CE[num] not in wb.sheetnames:
        return None
    ws = wb[HOJA_FINAL_CE[num]]
    titulos = []
    for fila in ws.iter_rows():
        for c in fila:
            m = _RE_BLOQUE_UNIDAD.match(str(c.value).strip()) if isinstance(c.value, str) else None
            if m:
                titulos.append((c.row, c.column, m.group(2)))
    if not titulos:
        return None
    lado_a_lado = len({r for r, _, _ in titulos}) < len(titulos)
    eje = (lambda r, c: c) if lado_a_lado else (lambda r, c: r)
    inicios = sorted((eje(r, c), cod) for r, c, cod in titulos)
    cuenta = {cod: 0 for _, cod in inicios}
    for fila in ws.iter_rows():
        for c in fila:
            v = c.value
            publicada = (isinstance(v, (int, float)) and not isinstance(v, bool)) or \
                (isinstance(v, str) and v.strip() == RAYA_NO_APLICA)
            if not publicada:
                continue
            pos = eje(c.row, c.column)
            dueno = [cod for ini, cod in inicios if ini <= pos]
            if dueno:
                cuenta[dueno[-1]] += 1
    return inicios[0][1], cuenta


def unidades_sin_tema(leido, unidades):
    """(unidades sin el tema, True si el tema va por rama) a partir de lo que devuelve
    unidades_sin_cifra_ce. Rasgo «el tema solo se publica por rama»:
    (a) el primer bloque (el agregado, «Rama 3254 …») trae cifras: faltan las unidades sin
        cifras; la rama es la industria y basta una nota (Gráfica, Farmacéutica);
    (b) el primer bloque es una de las unidades (no hay bloque de agregado con título SCIAN:
        «Suma de las N clases» no lo tiene), todas son clases o subramas (código de 5 o 6
        dígitos) y ninguna trae cifras: el tema existe solo por rama y la etapa 1 no lo trae
        por rama (Química); va una nota por rama.
    Cualquier otro caso (o una hoja que no se pudo leer): ninguna unidad falta."""
    if leido is None or not unidades:
        return set(), False
    primero, cuenta = leido
    vacias = {cod for cod in unidades if cuenta.get(cod, 0) == 0}
    if cuenta.get(primero, 0) > 0:
        return vacias - {primero}, False
    if primero in unidades and vacias == set(unidades) and all(len(c) >= 5 for c in unidades):
        return vacias, True
    return set(), False


def ramas_de_unidades(unidades):
    """{rama: [códigos de sus unidades]} en el orden de `unidades`. La rama de una clase o
    subrama es la de los cuatro primeros dígitos de su código SCIAN (estructura del
    clasificador, no un cálculo con cifras)."""
    ramas = {}
    for cod in unidades:
        ramas.setdefault(cod[:4], []).append(cod)
    return ramas


def carpeta_censos(xls, industria):
    """Carpeta Indicadores_CE/ de la misma industria que el Excel MIP, o None.

    Opción 3 de ejecutar.py: resultados/<Industria>/MIP/MIP_*_Resultados.xlsx y
    resultados/<Industria>/Indicadores_CE/, hermanas. Para un Excel de la
    opción 2 (resultados/MIP_por_industria/<industria>/) se busca
    resultados/<Industria>/Indicadores_CE/ con el mismo nombre de industria,
    sin el número de orden y sin distinguir mayúsculas. Solo localiza: no
    mezcla datos de otra industria."""
    hermana = xls.parent.parent / "Indicadores_CE"
    if hermana.is_dir():
        return hermana
    resultados = next((p for p in xls.resolve().parents if p.name == "resultados"), None)
    if resultados is None:
        return None
    buscado = industria.strip().lower()
    for d in sorted(resultados.glob("*/Indicadores_CE")):
        nombre = re.sub(r"^\d+[\s._-]*", "", d.parent.name).strip().lower()
        if d.is_dir() and nombre == buscado:
            return d
    return None


def excel_ce(carpeta, num):
    """El Excel del indicador `num` ("01" a "12"), localizado por su número de
    orden y no por el nombre completo, que cambia de una industria a otra
    (prompt 05, "Entrada y salida"). None si no está."""
    cands = sorted(carpeta.glob(f"{num}_*.xlsx"))
    return cands[0] if cands else None


def agregado_ce(carpeta):
    """Denominación del agregado de la industria: indicador 01, hoja
    Rama_y_clases_detectadas, renglón con Orden 1, columna "Denominación
    detectada" ("Rama 3273 …", "Suma de las tres ramas"…). Es el texto con el
    que se localiza el renglón del agregado en los demás Excel. Devuelve
    (denominación o None, motivo si falta)."""
    x = excel_ce(carpeta, "01")
    if x is None:
        return None, "falta el Excel 01_… (estratos) en Indicadores_CE/"
    wb = load_workbook(x, data_only=True)
    if "Rama_y_clases_detectadas" not in wb.sheetnames:
        return None, f"{x.name} no trae la hoja Rama_y_clases_detectadas"
    filas = hoja_a_filas(wb["Rama_y_clases_detectadas"])
    for i, r in enumerate(filas):
        textos = [str(v).strip() if v is not None else "" for v in r]
        if "Orden" in textos:
            j_orden = textos.index("Orden")
            j_den = next((j for j, t in enumerate(textos) if t.startswith("Denominación")), None)
            if j_den is None:
                break
            for r2 in filas[i + 1:]:
                if len(r2) > max(j_orden, j_den) and es_num(r2[j_orden]) and r2[j_orden] == 1 \
                        and isinstance(r2[j_den], str) and r2[j_den].strip():
                    return r2[j_den].strip(), None
            break
    return None, f"{x.name}, hoja Rama_y_clases_detectadas: no hay renglón con Orden 1"


def ingresos_internet_ce(carpeta, agregado):
    """Indicador 08, hoja Tablas: bloque cuyo título es el agregado; dentro de
    él, el renglón "Total" en la columna cuyo encabezado es "%". Solo lee.
    Devuelve (valor o None, motivo si falta)."""
    x = excel_ce(carpeta, "08")
    if x is None:
        return None, "falta el Excel 08_… (ingresos por internet) en Indicadores_CE/"
    wb = load_workbook(x, data_only=True)
    if "Tablas" not in wb.sheetnames:
        return None, f"{x.name} no trae la hoja Tablas"
    filas = hoja_a_filas(wb["Tablas"])
    for i, r in enumerate(filas):
        if not any(isinstance(v, str) and v.strip() == agregado for v in r):
            continue
        j_pct = None
        for r2 in filas[i + 1:]:
            textos = [str(v).strip() if v is not None else "" for v in r2]
            if j_pct is None:
                if "%" in textos:
                    j_pct = textos.index("%")
                continue
            if "Total" in textos:
                v = r2[j_pct] if len(r2) > j_pct else None
                if es_num(v):
                    return v, None
                return None, f"{x.name}, hoja Tablas: el Total del agregado no es un número ({v!r})"
            if any(isinstance(v, str) and v.strip() and v.strip() != agregado
                   and v.strip().startswith(("Rama", "Clase", "Suma", "Subsector", "Subrama"))
                   for v in r2):
                break
        break
    return None, f"{x.name}, hoja Tablas: no se encontró el Total del bloque «{agregado}»"


# Prefijos con los que la etapa 1 titula cada bloque o renglón de unidad en los
# Excel CE ("Rama 3162 …", "Clase 316211 …", "Suma de las tres ramas").
_PREFIJOS_UNIDAD = ("Rama", "Clase", "Suma", "Subsector", "Subrama", "Sector")


def _es_titulo_unidad_ce(texto):
    return isinstance(texto, str) and texto.strip().startswith(_PREFIJOS_UNIDAD)


def _en_prosa(denominacion):
    """"Clase 316211 Fabricación de …" → "la clase 316211 Fabricación de …";
    "Suma de las tres ramas" → "la suma de las tres ramas"; "Subsector 313 …" → "el subsector
    313 …" (antes del 4 nov 2026 salía "la subsector")."""
    d = denominacion.strip()
    if not d:
        return d
    articulo = "el" if d.split()[0].lower() in ("subsector", "sector") else "la"
    return f"{articulo} {d[0].lower()}{d[1:]}"


def ingresos_internet_bloques_ce(carpeta):
    """[(denominación, valor)] de TODOS los bloques del indicador 08, hoja Tablas:
    el título del bloque (una sola celda con texto, "Rama …" o "Clase …") y,
    dentro de él, el renglón "Total" en la columna "%". Es la misma lectura
    que ingresos_internet_ce, para cada unidad (maqueta VF p. 62: una oración
    por clase). Devuelve (lista, motivo)."""
    x = excel_ce(carpeta, "08")
    if x is None:
        return [], "falta el Excel 08_… (ingresos por internet) en Indicadores_CE/"
    wb = load_workbook(x, data_only=True)
    if "Tablas" not in wb.sheetnames:
        return [], f"{x.name} no trae la hoja Tablas"
    filas = hoja_a_filas(wb["Tablas"])
    out, titulo, j_pct = [], None, None
    for r in filas:
        textos = [str(v).strip() if v is not None else "" for v in r]
        llenos = [t for t in textos if t]
        if len(llenos) == 1 and _es_titulo_unidad_ce(llenos[0]):
            titulo, j_pct = llenos[0], None
            continue
        if titulo is None:
            continue
        if j_pct is None and "%" in textos:
            j_pct = textos.index("%")
            continue
        if j_pct is not None and "Total" in textos:
            v = r[j_pct] if len(r) > j_pct else None
            if es_num(v):
                out.append((titulo, float(v)))
            titulo, j_pct = None, None
    return out, (None if out else f"{x.name}, hoja Tablas: sin bloques con renglón Total")


def informales_ce(carpeta):
    """[(denominación, %)] del indicador 05, hoja Tabla: renglones bajo los
    encabezados "Denominación" y "%", en el orden de la hoja (el agregado va
    primero). LECTURA (maqueta VF p. 74: una oración con la rama y cada clase)."""
    x = excel_ce(carpeta, "05")
    if x is None:
        return [], "falta el Excel 05_… (informales) en Indicadores_CE/"
    wb = load_workbook(x, data_only=True)
    if "Tabla" not in wb.sheetnames:
        return [], f"{x.name} no trae la hoja Tabla"
    filas = hoja_a_filas(wb["Tabla"])
    out, j_den, j_pct = [], None, None
    for r in filas:
        textos = [str(v).strip() if v is not None else "" for v in r]
        if j_pct is None:
            if "%" in textos and any(t.startswith("Denominaci") for t in textos):
                j_pct = textos.index("%")
                j_den = next(j for j, t in enumerate(textos) if t.startswith("Denominaci"))
            continue
        den = textos[j_den] if len(textos) > j_den else ""
        v = r[j_pct] if len(r) > j_pct else None
        if _es_titulo_unidad_ce(den) and es_num(v):
            out.append((den, float(v)))
    return out, (None if out else f"{x.name}, hoja Tabla: sin renglones de unidad con %")


def informales_sexo_ce(carpeta):
    """[(denominación, % de mujeres)] del indicador 12, hoja Final: por cada
    bloque, el renglón cuyo Estrato es "Total de la actividad" y la columna
    cuyo encabezado empieza con "% Mujeres" (del personal informal). LECTURA
    (maqueta VF p. 89)."""
    x = excel_ce(carpeta, "12")
    if x is None:
        return [], "falta el Excel 12_… (informales por sexo) en Indicadores_CE/"
    wb = load_workbook(x, data_only=True)
    if "Final" not in wb.sheetnames:
        return [], f"{x.name} no trae la hoja Final"
    filas = hoja_a_filas(wb["Final"])
    out, j_est, j_muj = [], None, None
    for r in filas:
        textos = [str(v).strip() if v is not None else "" for v in r]
        if any(t.startswith("Denominaci") for t in textos):
            j_est = next((j for j, t in enumerate(textos) if t.startswith("Estrato")), None)
            j_muj = next((j for j, t in enumerate(textos) if t.startswith("% Mujeres")), None)
            continue
        if j_est is None or j_muj is None:
            continue
        den = textos[0] if textos else ""
        est = textos[j_est] if len(textos) > j_est else ""
        v = r[j_muj] if len(r) > j_muj else None
        if _es_titulo_unidad_ce(den) and est.lower().startswith("total de la actividad") and es_num(v):
            out.append((den, float(v)))
    return out, (None if out else f"{x.name}, hoja Final: sin renglones 'Total de la actividad'")


def personal_por_sexo_ce(carpeta, agregado):
    """Indicador 09, hoja Tablas: renglón del agregado, columnas "Mujeres" y
    "Hombres". Desde el 17 nov 2026 el agregado va en el primer renglón y las
    unidades siguen en el orden de la base (ya no se ordena por participación),
    pero el renglón se busca por su nombre y no por su posición: si el EQUIPO
    EXCEL agrega la columna "Nivel" (pendiente 9.25, c) se usa el renglón
    marcado "Agregado"; si no, el renglón cuya primera columna es exactamente
    la denominación del agregado. Devuelve ((mujeres, hombres) o None, motivo)."""
    x = excel_ce(carpeta, "09")
    if x is None:
        return None, "falta el Excel 09_… (personal por sexo) en Indicadores_CE/"
    wb = load_workbook(x, data_only=True)
    if "Tablas" not in wb.sheetnames:
        return None, f"{x.name} no trae la hoja Tablas"
    filas = hoja_a_filas(wb["Tablas"])
    for i, r in enumerate(filas):
        textos = [str(v).strip() if v is not None else "" for v in r]
        if "Mujeres" in textos and "Hombres" in textos:
            j_m, j_h = textos.index("Mujeres"), textos.index("Hombres")
            j_nivel = textos.index("Nivel") if "Nivel" in textos else None
            for r2 in filas[i + 1:]:
                if not r2:
                    continue
                if j_nivel is not None:
                    es_agr = len(r2) > j_nivel and str(r2[j_nivel]).strip() == "Agregado"
                else:
                    es_agr = isinstance(r2[0], str) and r2[0].strip() == agregado
                if es_agr:
                    m = r2[j_m] if len(r2) > j_m else None
                    h = r2[j_h] if len(r2) > j_h else None
                    if es_num(m) and es_num(h):
                        return (m, h), None
                    return None, (f"{x.name}, hoja Tablas: el renglón del agregado no trae "
                                  f"números en Mujeres y Hombres ({m!r}, {h!r})")
            return None, f"{x.name}, hoja Tablas: no se encontró el renglón «{agregado}»"
    return None, f"{x.name}, hoja Tablas: no tiene encabezados Mujeres y Hombres"


# Hoja Oraciones del Excel 01 (E11, PLAN_EQUIPO.md 5.6): rótulos EXACTOS que
# escribe motores/generar_indicadores_SELECTOR.py. Aquí no se compara nada: la
# etapa 1 ya decidió y este programa solo pone el valor en la plantilla.
# Criterios acordados el 19 oct 2026; falta que los revise la tutora (9.43).
R_CONCENTRACION = "Estratos que concentran producción y personal"
R_TEND_TIC = "Tendencia uso de tecnología por tamaño"
R_TIC_MAS = "Tecnología más utilizada"
R_TIC_MAS_PCT = "Tecnología más utilizada, porcentaje"
R_VENTAS = "Estratos con más ventas por internet"
R_TEND_FIN = "Tendencia financiamiento por tamaño"
R_FUENTES = "Fuentes principales de financiamiento"
R_SEXO = "Estratos con menor participación de mujeres que de hombres"
R_TEND_DISC = "Tendencia discapacidad por tamaño"

# Cómo se nombra cada estrato en la prosa: el tamaño de la tabla de rangos, como la maqueta VF
# ("medianas y grandes", pp. 47, 59 y 65; repaso "la VF manda" del 4 nov 2026, que quitó el
# rango entre paréntesis). Las micro llevan su rango porque son tres estratos con el mismo
# nombre. El orden de las llaves es el de la tabla de rangos, de menor a mayor tamaño.
ESTRATO_PROSA = {
    "Hasta 2": "micro de hasta 2 personas",
    "3 a 5": "micro de 3 a 5 personas",
    "De 6 a 10": "micro de 6 a 10 personas",
    # Rasgo «micro solo en 0 a 10» (etapa 1, PLAN_EQUIPO 9.52 i): el tema solo se publica
    # con las micro juntas y la etapa 1 las nombra con este estrato; lleva su rango para no
    # confundirse con las tres micro separadas.
    "0 a 10": "micro (de hasta 10 personas)",
    "De 11 a 50": "pequeñas",
    "De 51 a 250": "medianas",
    "De 251 y más": "grandes",
}
ORDEN_ESTRATOS = list(ESTRATO_PROSA)


def oraciones_ce(carpeta):
    """Indicador 01, hoja Oraciones (E11): {rótulo: valor} del agregado de la
    industria. Localiza la fila de encabezados por los textos "Rótulo" y
    "Valor"; una celda de Valor vacía queda como None (la etapa 1 no pudo
    decidir). Devuelve (dict o None, motivo si falta la hoja)."""
    x = excel_ce(carpeta, "01")
    if x is None:
        return None, "falta el Excel 01_… (estratos) en Indicadores_CE/"
    wb = load_workbook(x, data_only=True)
    if "Oraciones" not in wb.sheetnames:
        return None, f"{x.name} no trae la hoja Oraciones (tarea E11 del EQUIPO EXCEL)"
    filas = hoja_a_filas(wb["Oraciones"])
    for i, r in enumerate(filas):
        textos = [str(v).strip() if v is not None else "" for v in r]
        if "Rótulo" in textos and "Valor" in textos:
            j_r, j_v = textos.index("Rótulo"), textos.index("Valor")
            campos = {}
            for r2 in filas[i + 1:]:
                if len(r2) > j_r and isinstance(r2[j_r], str) and r2[j_r].strip():
                    v = r2[j_v] if len(r2) > j_v else None
                    campos[r2[j_r].strip()] = None if v is None or str(v).strip() == "" else v
            return campos, None
    return None, f"{x.name}, hoja Oraciones: no tiene encabezados Rótulo y Valor"


# Propuesta por unidad de la hoja Oraciones del Excel 01 (maqueta VF p. 47; PR #89 del EQUIPO
# EXCEL, 2 nov 2026; PLAN_EQUIPO.md 5.6). Va debajo de la nota de la hoja, cuatro rótulos por
# unidad con su código entre paréntesis para no pisar los de la industria: "Unidad (<código>)"
# (nivel, código y nombre con artículo), "Tamaños que concentran (<código>)" ("medianas;
# grandes"), "Concentra también el personal ocupado (<código>)" ("sí" o "no") y "Tamaños sin
# unidades económicas (<código>)" ("grandes" o "ninguno"). La regla que elige los tamaños es
# de la etapa 1 (hipótesis por confirmar con la tutora, 9.43); aquí solo se redacta.
R_U_UNIDAD = "Unidad"
R_U_TAMANOS = "Tamaños que concentran"
R_U_CON_PERSONAL = "Concentra también el personal ocupado"
R_U_SIN_UE = "Tamaños sin unidades económicas"
PATRON_R_UNIDAD = re.compile(r"^Unidad \((\d{2,6})\)$")
# "Esta clase de actividad no tiene unidades económicas grandes" (maqueta VF p. 47), según el
# artículo y el nivel con que empieza el valor de "Unidad (<código>)".
ESTA_UNIDAD = {"la clase": "Esta clase de actividad", "la rama": "Esta rama de actividad",
               "la subrama": "Esta subrama de actividad", "el subsector": "Este subsector de actividad",
               "el sector": "Este sector de actividad"}


def unidades_oraciones_ce(oraciones):
    """[código] de las unidades que traen el rótulo «Unidad (<código>)» en la hoja Oraciones,
    en el orden de la hoja (el de los bloques del Excel 01)."""
    return [m.group(1) for m in (PATRON_R_UNIDAD.match(r) for r in (oraciones or {})) if m]


def tamanos_prosa(valor, conjuncion="y"):
    """'medianas; grandes' → 'medianas y grandes' (o 'medianas ni grandes' con "ni"). Solo
    une los tamaños en el orden en que vienen."""
    partes = [t.strip() for t in str(valor).split(";") if t.strip()]
    if len(partes) < 2:
        return "".join(partes)
    return ", ".join(partes[:-1]) + f" {conjuncion} " + partes[-1]


# Oración de la maqueta para la tecnología más utilizada, por el valor que escribe la etapa 1 en
# «Tecnología más utilizada» (en minúsculas). Solo lo que las maquetas revisadas traen escrito.
TECNOLOGIA_COMO_LA_MAQUETA = {"buscadores": "fueron los buscadores"}


def en_unidad(unidad, texto):
    """La oración de la industria con la unidad como sujeto (maqueta VF pp. 50 a 86): "La
    tecnología más utilizada fue…" → "En la clase 316211 …, la tecnología más utilizada
    fue…". None si la plantilla no reconoció el valor (va [PENDIENTE])."""
    if not texto:
        return None
    return f"En {unidad}, {texto[0].lower()}{texto[1:]}"


def oracion_tamano_unidad(unidad, tamanos, con_personal, sin_ue):
    """Oración por unidad de la maqueta VF p. 47 con los cuatro valores de la etapa 1; None si
    "Concentra también el personal ocupado" no es "sí" ni "no" (va [PENDIENTE])."""
    sujeto = {"sí": "la producción bruta y el personal ocupado se concentran",
              "no": "la producción bruta se concentra"}.get(str(con_personal).strip().lower())
    if sujeto is None or not str(tamanos).strip():
        return None
    texto = f"En {unidad}, {sujeto} principalmente en las unidades económicas {tamanos_prosa(tamanos)}."
    if str(sin_ue).strip().lower() != "ninguno":
        esta = next((v for k, v in ESTA_UNIDAD.items() if str(unidad).startswith(k + " ")),
                    "Esta unidad de actividad")
        texto += f" {esta} no tiene unidades económicas {tamanos_prosa(sin_ue, 'ni')}."
    return texto


def estratos_prosa(valor):
    """'De 251 y más; De 51 a 250' → 'medianas y grandes'. Los estratos que eligió la etapa 1
    se nombran en el orden de la tabla de rangos, de menor a mayor tamaño, como la maqueta VF
    ("medianas y grandes", p. 47); el orden no depende de ninguna cifra. Un estrato que no
    está en la tabla queda al final, como venga."""
    partes = [e.strip() for e in str(valor).split(";") if e.strip()]
    partes.sort(key=lambda e: ORDEN_ESTRATOS.index(e) if e in ORDEN_ESTRATOS else len(ORDEN_ESTRATOS))
    return lista_y([ESTRATO_PROSA.get(e, e.lower()) for e in partes])


def oracion_tendencia(valor, sujeto, sujeto_primero=False):
    """Plantilla de las secciones 2, 6 y 11 según el valor de la etapa 1:
    'creciente', 'decreciente', 'creciente con excepción de <estrato>' o 'sin
    tendencia'. None si el valor no es uno de esos (va [PENDIENTE]).
    `sujeto_primero`: "la proporción … se incrementa conforme aumenta el tamaño…", como la
    maqueta VF en financiamiento (p. 65); sin él, "conforme aumenta el tamaño… se incrementa
    …", como en tecnología y discapacidad (pp. 50 y 86). La excepción va en una segunda
    oración, como la VF ("Sin embargo, las grandes presentaron menor porcentaje que las
    medianas", p. 65); se dice "las del estrato anterior" porque el estrato con el que se
    comparó lo eligió la etapa 1 entre los que tienen unidades y el Word no lo sabe."""
    v = str(valor).strip()

    def cambia(verbo):
        if sujeto_primero:
            return (f"{sujeto[0].upper()}{sujeto[1:]} {verbo} conforme aumenta el tamaño de las "
                    "unidades económicas.")
        return f"Conforme aumenta el tamaño de las unidades económicas {verbo} {sujeto}."

    if v == "creciente":
        return cambia("se incrementa")
    if v == "decreciente":
        return cambia("disminuye")
    if v.startswith("creciente con excepción de "):
        e = v[len("creciente con excepción de "):].strip()
        return (cambia("se incrementa") + f" Sin embargo, las {ESTRATO_PROSA.get(e, e.lower())} "
                "presentaron menor porcentaje que las del estrato anterior.")
    if v == "sin tendencia":
        return (f"{sujeto[0].upper()}{sujeto[1:]} no muestra una tendencia definida según el "
                "tamaño de las unidades económicas.")
    return None


def imagen_ce(clave, carpeta):
    """Ruta del PNG del EQUIPO EXCEL para el capítulo de Censos, o None. `clave` es la de
    IMAGENES_CE o, para los PNG por unidad, el nombre del archivo."""
    png = carpeta / "graficas" / IMAGENES_CE.get(clave, clave)
    if png.exists() and png.stat().st_size > 1000:
        return png
    return None


def titulo_capitulo(doc, texto):
    """Título de capítulo de la maqueta de cemento: 14 pt en negrita."""
    p = parrafo(doc, texto, 14, bold=True, align=WD_ALIGN_PARAGRAPH.LEFT, space_after=10)
    p.paragraph_format.keep_with_next = True
    return p


def encabezado_ce(doc, texto):
    """Encabezado de sección del capítulo de Censos: en la maqueta de cemento
    va en negrita al tamaño del texto (12 pt), debajo del título de capítulo."""
    p = parrafo(doc, texto, 12, bold=True, align=WD_ALIGN_PARAGRAPH.LEFT, space_after=8)
    p.paragraph_format.keep_with_next = True
    return p


def nota_centrada(doc, texto):
    """Nota y fuente del capítulo de Censos: 10 pt, centradas bajo la gráfica,
    como en la maqueta."""
    parrafo(doc, texto, 10, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=4)


def vineta(doc, texto):
    """Renglón con viñeta (condiciones de informalidad de la maqueta)."""
    p = doc.add_paragraph(style="List Bullet")
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.space_after = Pt(2)
    r = p.add_run(texto)
    r.font.name = "Arial"
    r.font.size = Pt(12)
    return p


def tabla_rangos(doc):
    """Tabla fija de rangos de personal ocupado (sección 1). La maqueta la
    trae como imagen de una página web; aquí va como tabla del Word, con sus
    mismos textos y colores (encabezado gris azulado, renglones alternos)."""
    t = doc.add_table(rows=len(RANGOS_TAMANO) + 1, cols=2)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    anchos = (Inches(1.6), Inches(2.9))
    for j, ancho in enumerate(anchos):
        t.columns[j].width = ancho
    for k, (izq, der) in enumerate((("Tamaño", "Personal ocupado"),) + RANGOS_TAMANO):
        for j, texto in enumerate((izq, der)):
            celda = t.rows[k].cells[j]
            celda.width = anchos[j]
            _borde_celda(celda, "CCD6DE")
            _margenes_celda(celda, arriba=60, lados=120)
            if k == 0:
                _sombrear_celda(celda, "DCE3EA")
            elif k % 2 == 0:
                _sombrear_celda(celda, "F5F7F8")
            p = celda.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if k == 0 else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.keep_with_next = True   # la tabla no se parte de su nota
            r = p.add_run(texto)
            r.font.name = "Arial"
            r.font.size = Pt(11)
            r.bold = (k == 0 or j == 0)
    sep = doc.add_paragraph()
    sep.paragraph_format.space_after = Pt(0)
    sep.paragraph_format.line_spacing = Pt(6)
    sep.paragraph_format.keep_with_next = True
    return t


def capitulo_censos(doc, xls, industria, IND, estados=None, personal=None):
    """Escribe el capítulo de Censos Económicos al final del Word (decisión C-3
    del prompt 05: un solo Word por industria). Sigue la tabla "Estructura
    según la maqueta" del prompt 05, sección por sección, una por página.
    Devuelve un resumen para la consola: carpeta y Excel leídos, secciones
    incluidas, PNG que faltan, oraciones leídas de la hoja Oraciones (E11),
    oraciones que quedaron en [PENDIENTE] y otros pendientes."""
    info = {"carpeta": None, "leidos": [], "incluidas": [], "faltan_png": [], "clases": 0,
            "oraciones": 0, "comparativas": 0, "pendientes": [], "sin_tema": []}

    def marcador(motivo):
        info["pendientes"].append(motivo)
        pendiente(doc, motivo)

    def oracion(rotulos, redactar, que, extra=""):
        """Oración comparativa de la maqueta. La comparación la hizo la etapa 1
        (hoja Oraciones del Excel 01, E11); aquí `redactar(*valores)` solo pone
        los valores en la plantilla. Si falta la hoja, un valor o la plantilla
        no reconoce el valor, va [PENDIENTE] con el motivo (PLAN_EQUIPO.md 5.4:
        nunca se compara aquí). `extra` es texto fijo de la maqueta que va en
        el mismo párrafo."""
        rotulos = (rotulos,) if isinstance(rotulos, str) else tuple(rotulos)
        valores = [(oraciones or {}).get(r) for r in rotulos]
        texto = None
        if oraciones is None:
            motivo = motivo_or
        elif any(v is None for v in valores):
            faltan = [r for r, v in zip(rotulos, valores) if v is None]
            motivo = ("la hoja Oraciones del Excel 01 no trae valor en «"
                      + "», «".join(faltan) + "»")
        else:
            texto = redactar(*valores)
            motivo = ("valor no reconocido en la hoja Oraciones: "
                      + ", ".join(f"«{r}» = {v!r}" for r, v in zip(rotulos, valores)))
        if texto is None:
            info["comparativas"] += 1
            parrafo(doc, f"[PENDIENTE: {que}; {motivo}]" + (" " + extra if extra else ""))
            return
        info["oraciones"] += 1
        parrafo(doc, texto + (" " + extra if extra else ""))

    def grafica_ce(clave, ancho, nota=None):
        ruta = imagen_ce(clave, carpeta)
        if ruta is None:
            nombre = IMAGENES_CE.get(clave, clave)
            info["faltan_png"].append(nombre)
            marcador(f"falta graficas/{nombre} junto a los Excel CE")
            return
        foto(doc.add_paragraph(), ruta, ancho)
        if nota:
            nota_centrada(doc, nota)
        nota_centrada(doc, FUENTE_CE)

    titulo_capitulo(doc, "Características de las unidades económicas")
    carpeta = carpeta_censos(xls, industria)
    if carpeta is None:
        marcador("no hay indicadores de Censos Económicos para esta industria: falta "
                 "la carpeta Indicadores_CE/ (la genera 'python3 ejecutar.py', opción 1 o 3)")
        return info
    info["carpeta"] = carpeta
    agregado, motivo_agr = agregado_ce(carpeta)
    if agregado:
        info["leidos"].append("01 (Rama_y_clases_detectadas)")
    oraciones, motivo_or = oraciones_ce(carpeta)
    if oraciones is not None:
        info["leidos"].append("01 (Oraciones)")
    # Unidades de la propuesta por unidad (hoja Oraciones del Excel 01): con ellas se arman las
    # oraciones y las galerías por unidad de la maqueta VF (pp. 47 a 88). Una industria de una
    # sola unidad (Cerveza) no la trae y no lleva nada por unidad.
    unidades = unidades_oraciones_ce(oraciones)
    nombre_unidad = {cod: str(oraciones.get(f"{R_U_UNIDAD} ({cod})") or f"la unidad {cod}")
                     for cod in unidades}
    nivel = nombre_unidad[unidades[0]].split(" ")[1] if unidades else ""
    sin_tema_cache = {}
    solo_por_rama = set()   # temas que el INEGI publica por rama y la etapa 1 no trae por rama

    def sin_tema(num):
        """Unidades cuyo tema `num` no publica la fuente (rasgo «el tema solo se publica por
        rama»). Dos formas, leídas en la hoja final: (a) el bloque del agregado trae cifras y
        el de la unidad no (Gráfica, Farmacéutica: la rama es la industria); (b) no hay bloque
        de agregado con cifras y ninguna clase o subrama trae cifras del tema (Química: cada
        rama que contiene clases va en `solo_por_rama`). Solo se mira si hay cifra."""
        if num not in sin_tema_cache:
            leido = unidades_sin_cifra_ce(carpeta, num) if unidades else None
            faltan, por_rama = unidades_sin_tema(leido, unidades)
            if por_rama:
                solo_por_rama.add(num)
            sin_tema_cache[num] = faltan
        return sin_tema_cache[num]

    agregado_prosa = _en_prosa(agregado) if agregado else "el total de la industria"

    def nota_sin_tema(cod=None):
        """Nota del rasgo: para una unidad, o para todas si ninguna trae el tema."""
        if cod is None:
            texto = (f"Los Censos Económicos no publican este tema por {nivel}: el INEGI lo "
                     f"publica solo para {agregado_prosa}.")
        else:
            texto = (f"Los Censos Económicos no publican este tema para {nombre_unidad[cod]}: "
                     f"el INEGI lo publica solo para {agregado_prosa}.")
        info["sin_tema"].append(texto)
        parrafo(doc, texto)

    def notas_por_rama():
        """Una nota por rama (los cuatro primeros dígitos del código de la clase, en el orden de
        la hoja Oraciones), con la misma oración que la nota por unidad: las clases que agrupa y
        la rama en la que el INEGI publica el tema."""
        ramas = ramas_de_unidades(unidades)
        for rama, codigos in ramas.items():
            nombres = [nombre_unidad[cod] for cod in codigos]
            texto = (f"Los Censos Económicos no publican este tema para {lista_y(nombres)}: "
                     f"el INEGI lo publica solo para la rama {rama}.")
            info["sin_tema"].append(texto)
            parrafo(doc, texto)
        return len(ramas)

    def galeria_unidades(num, clave, ancho, que, nota=None, una_por_pagina=False, antes_de_cada=None):
        """Una gráfica (o tabla) por unidad, en página nueva después de la de la industria:
        el PNG por unidad del EQUIPO EXCEL con el título de la industria armado con la
        unidad. Las tablas van una por página (maqueta VF pp. 54 a 58 y 69 a 73), con la
        oración de la unidad antes (`antes_de_cada(código)`)."""
        if not unidades:
            return
        faltan = sin_tema(num)
        if faltan and faltan == set(unidades):
            # Ninguna unidad trae el tema: sin páginas por unidad. Si la rama es la industria,
            # una sola nota; si las clases son de varias ramas, una nota por rama.
            if num in solo_por_rama:
                n = notas_por_rama()
                info["incluidas"].append(f"{que}: no se publica por {nivel}; nota por rama ({n})")
            else:
                nota_sin_tema()
                info["incluidas"].append(f"{que}: no se publica por {nivel}")
            return
        salto_pagina(doc)
        for cod in unidades:
            if cod in faltan:
                titulo_grafica(doc, *titulo_grafica_unidad_ce(num, nombre_unidad[cod]))
                nota_sin_tema(cod)
                if una_por_pagina:
                    salto_pagina(doc)
                continue
            if antes_de_cada:
                antes_de_cada(cod)
            titulo_grafica(doc, *titulo_grafica_unidad_ce(num, nombre_unidad[cod]))
            grafica_ce(png_unidad_ce(clave, cod), ancho, nota)
            if una_por_pagina:
                salto_pagina(doc)
        info["incluidas"].append(f"{que} por {nivel} ({len(unidades) - len(faltan)})")

    def pendiente_oraciones_unidad(que):
        """Un solo [PENDIENTE] por sección para sus oraciones comparativas por unidad cuando el
        Excel 01 no las trae (anterior al 3 nov 2026, E20): la comparación no se hace aquí."""
        if unidades:
            marcador(f"oraciones por {nivel} sobre {que}: la hoja Oraciones del Excel 01 no las "
                     "trae (Excel anterior al 3 nov 2026); corre de nuevo el paso 1")

    def hay_oraciones_unidad(rotulo):
        """True si la hoja Oraciones trae el rótulo de la industria con el código de la primera
        unidad (E20); si no, la sección lleva un solo [PENDIENTE]."""
        return bool(unidades) and f"{rotulo} ({unidades[0]})" in (oraciones or {})

    def oracion_unidad(cod, rotulos, redactar, que, extra=""):
        """Oración comparativa de UNA unidad (E20): los rótulos de la industria con el código
        de la unidad; `redactar(unidad, *valores)` es la plantilla de la industria con la
        unidad como sujeto ("En la clase …, …"). Los valores los decidió la etapa 1."""
        rotulos = (rotulos,) if isinstance(rotulos, str) else tuple(rotulos)
        antes = info["oraciones"]
        oracion(tuple(f"{r} ({cod})" for r in rotulos),
                lambda *v, u=nombre_unidad[cod]: en_unidad(u, redactar(u, *v)),
                f"{que}, {nivel} {cod}", extra)
        info["clases"] += info["oraciones"] - antes

    def oraciones_unidad(rotulos, redactar, que, num=None):
        """Una oración por unidad, en el orden de la hoja, después de la de la industria
        (maqueta VF pp. 50, 59, 65, 82 y 86). Con `num`, se saltan las unidades cuyo tema no
        publica la fuente (sin_tema): su nota va con la gráfica por unidad."""
        rotulo = rotulos if isinstance(rotulos, str) else rotulos[0]
        faltan = sin_tema(num) if num else set()
        if all(cod in faltan for cod in unidades):
            return
        if not hay_oraciones_unidad(rotulo):
            pendiente_oraciones_unidad(que)
            return
        for cod in unidades:
            if cod not in faltan:
                oracion_unidad(cod, rotulos, redactar, que)

    # 0. Número de unidades económicas 2003 a 2023 (maqueta VF pp. 44 a 46; word/estados.py, 9.67).
    if estados is not None:
        estados.pagina_numero_ue(doc)

    # 1. Tamaño según el personal ocupado. Tabla de rangos: texto fijo (C-10).
    # Oración: hoja Oraciones, "Estratos que concentran producción y personal"
    # (E11). Gráfica: indicador 01, hoja TablasCon100.
    encabezado_ce(doc, "Tamaño según el personal ocupado")
    titulo_grafica(doc, "Rangos de personal ocupado para determinar el tamaño de los "
                        "establecimientos", None)
    tabla_rangos(doc)
    nota_centrada(doc, NOTA_RANGOS)
    nota_centrada(doc, FUENTE_RANGOS)
    # Como la maqueta VF (p. 47) y como la oración de cada unidad: "En la industria…, la
    # producción bruta y el personal ocupado se concentran principalmente en…".
    oracion(R_CONCENTRACION,
            lambda v: (f"En {IND}, la producción bruta y el personal ocupado se concentran "
                       f"principalmente en las unidades económicas {estratos_prosa(v)}."),
            "oración sobre en qué tamaños se concentran la producción bruta y el "
            "personal ocupado")
    # Una oración por unidad (maqueta VF p. 47): la propuesta por unidad de la hoja Oraciones.
    for cod in unidades:
        antes = info["oraciones"]
        oracion((f"{R_U_UNIDAD} ({cod})", f"{R_U_TAMANOS} ({cod})", f"{R_U_CON_PERSONAL} ({cod})",
                 f"{R_U_SIN_UE} ({cod})"),
                oracion_tamano_unidad,
                f"oración sobre en qué tamaños se concentra la producción bruta de la unidad {cod}")
        info["clases"] += info["oraciones"] - antes
    titulo_grafica(doc, *titulo_grafica_ce("01", IND))
    grafica_ce("tamano", ANCHO_GRAFICA_CE)
    info["incluidas"].append("Tamaño según el personal ocupado")
    if not unidades and list((carpeta / "graficas").glob(png_unidad_ce("tamano", "*"))):
        # Hay PNG por unidad pero la hoja Oraciones no trae la propuesta: Excel 01 anterior
        # al 2 nov 2026. Sin el nombre de cada unidad no se arman los títulos; se avisa.
        marcador("la hoja Oraciones del Excel 01 no trae la propuesta por unidad (Excel anterior "
                 "al 2 nov 2026): faltan las oraciones y las gráficas por clase; corre de nuevo "
                 "el paso 1")
    # Una gráfica por unidad (maqueta VF pp. 48 y 49): ce01_tamano_<código>.png.
    galeria_unidades("01", "tamano", ANCHO_GRAFICA_UNIDAD_CE, "Tamaño")
    salto_pagina(doc)

    # 2. Tecnología digital (indicador 02, hoja Hoja1). Oración: tendencia de
    # la hoja Oraciones (E11). Por unidad (maqueta VF pp. 50 a 52): gráficas.
    encabezado_ce(doc, "¿Quiénes utilizaron algún tipo de tecnología digital?")
    # La oración de la industria empieza con "En <industria>," como en la maqueta VF (pp. 47 a
    # 86) y como las de cada unidad (en_unidad).
    oracion(R_TEND_TIC, lambda v: en_unidad(IND, oracion_tendencia(v, "el uso de tecnologías digitales")),
            "oración sobre cómo cambia el uso de tecnología digital según el "
            "tamaño de las unidades económicas")
    oraciones_unidad(R_TEND_TIC, lambda u, v: oracion_tendencia(v, "el uso de tecnologías digitales"),
                     "el uso de tecnología digital", num="02")
    titulo_grafica(doc, *titulo_grafica_ce("02", IND))
    grafica_ce("tecnologia", ANCHO_GRAFICA_CE)
    info["incluidas"].append("Uso de tecnología digital")
    galeria_unidades("02", "tecnologia", ANCHO_GRAFICA_UNIDAD_CE, "Uso de tecnología digital")
    salto_pagina(doc)

    # 3. Tipo de tecnología (indicador 06, hoja Tablas). La base son las
    # unidades que SÍ usaron tecnología, no el total del estrato: las
    # unidades de la tabla lo dicen (advertencia guardada 4 del prompt 05).
    encabezado_ce(doc, "Tipo de tecnología digital utilizada")
    def oracion_tic_mas(nombre, pct):
        # Maquetas revisadas del 9 dic 2026 (Calzado, Cemento y Farmacéutica): «la tecnología más
        # utilizada fueron los buscadores con el 85.7 por ciento». Es el único caso que traen; para
        # otra tecnología no hay oración de la maqueta y va el nombre tal como lo escribe la etapa 1
        # (pendiente con la tutora: cómo se dice con «Tiendas en línea», «Repositorios», etcétera).
        if not es_num(pct):
            return None
        como_maqueta = TECNOLOGIA_COMO_LA_MAQUETA.get(str(nombre).strip().lower())
        if como_maqueta:
            return f"La tecnología más utilizada {como_maqueta} con el {f1(pct)} por ciento."
        return f"La tecnología más utilizada fue «{nombre}» con el {f1(pct)} por ciento."

    tabla_tic = ("En la tabla siguiente se observa el grado de utilización tecnológica "
                 "según el tamaño del establecimiento.")
    oracion((R_TIC_MAS, R_TIC_MAS_PCT), lambda n, p: en_unidad(IND, oracion_tic_mas(n, p)),
            "oración con la tecnología más utilizada", tabla_tic)
    tic_unidad = hay_oraciones_unidad(R_TIC_MAS)
    if not tic_unidad and not (unidades and sin_tema("06") == set(unidades)):
        pendiente_oraciones_unidad("la tecnología más utilizada")
    titulo_grafica(doc, *titulo_grafica_ce("06", IND))
    grafica_ce("tipos_tecnologia", ANCHO_TABLA_CE, NOTA_MULTIPLE)
    info["incluidas"].append("Tipo de tecnología digital")
    # Por unidad (maqueta VF pp. 54 a 58): una tabla por página, con su oración antes.
    galeria_unidades("06", "tipos_tecnologia", ANCHO_TABLA_CE, "Tipo de tecnología digital",
                     NOTA_MULTIPLE, una_por_pagina=True,
                     antes_de_cada=(lambda cod: oracion_unidad(
                         cod, (R_TIC_MAS, R_TIC_MAS_PCT), lambda u, n, p: oracion_tic_mas(n, p),
                         "la tecnología más utilizada", tabla_tic)) if tic_unidad else None)
    salto_pagina(doc)

    # 4. Ventas por internet (indicador 03, hoja Hoja1). Oración: estratos que
    # destacan según la hoja Oraciones (E11); "ninguno" si no hay.
    encabezado_ce(doc, "¿Quiénes realizaron ventas por internet?")
    def oracion_ventas(v):
        if str(v).strip() == "ninguno":
            return "Ningún tamaño de unidad económica destacó sobre los demás en ventas por internet."
        return (f"Las unidades económicas {estratos_prosa(v)} fueron las que "
                "realizaron más ventas por internet.")

    oracion(R_VENTAS, lambda v: en_unidad(IND, oracion_ventas(v)),
            "oración sobre qué tamaños de unidades económicas realizaron más "
            "ventas por internet")
    oraciones_unidad(R_VENTAS, lambda u, v: oracion_ventas(v), "las ventas por internet", num="03")
    titulo_grafica(doc, *titulo_grafica_ce("03", IND))
    grafica_ce("ventas", ANCHO_GRAFICA_CE)
    info["incluidas"].append("Ventas por internet")
    # Por unidad (maqueta VF pp. 60 y 61): gráficas.
    galeria_unidades("03", "ventas", ANCHO_GRAFICA_UNIDAD_CE, "Ventas por internet")
    salto_pagina(doc)

    # 5. Ingresos de las unidades que venden por internet (indicador 08, hoja
    # Tablas, fila Total del agregado, columna %). LECTURA. Encabezado, oración
    # y título dicen lo que mide el indicador, no lo que dice la maqueta
    # (advertencia guardada 1 del prompt 05).
    encabezado_ce(doc, "Ingresos de las unidades económicas que venden por internet")
    if agregado:
        v, motivo = ingresos_internet_ce(carpeta, agregado)
    else:
        v, motivo = None, motivo_agr
    if v is not None:
        info["leidos"].append("08 (Tablas)")
        parrafo(doc, f"En {IND}, las unidades económicas que realizaron ventas por "
                f"internet concentraron el {f1(v)}% de los ingresos totales.")
        # Una oración por clase (maqueta VF p. 62; W-D Censos, 23 oct 2026): los
        # demás bloques de la misma hoja, misma lectura, en su orden.
        bloques, _m = ingresos_internet_bloques_ce(carpeta)
        for den, vb in bloques:
            if den == agregado:
                continue
            parrafo(doc, f"En {_en_prosa(den)}, las unidades económicas que realizaron "
                    f"ventas por internet concentraron el {f1(vb)}% de los ingresos totales.")
            info["clases"] += 1
    else:
        marcador(f"oración de ingresos por internet: {motivo}")
    titulo_grafica(doc, *titulo_grafica_ce("08", IND))
    grafica_ce("ingresos_internet", ANCHO_GRAFICA_CE)
    info["incluidas"].append("Ingresos de las unidades que venden por internet")
    # Por unidad (maqueta VF pp. 62 a 64): gráficas; sus oraciones ya salen arriba (lectura).
    galeria_unidades("08", "ingresos_internet", ANCHO_GRAFICA_UNIDAD_CE, "Ingresos por internet")
    salto_pagina(doc)

    # 6. Financiamiento (indicador 04, hoja Hoja1). Oración: tendencia (E11).
    encabezado_ce(doc, "¿Quiénes obtuvieron financiamiento?")
    oracion(R_TEND_FIN,
            lambda v: en_unidad(IND, oracion_tendencia(v, "la proporción de establecimientos que "
                                                          "obtuvieron financiamiento",
                                                       sujeto_primero=True)),
            "oración sobre cómo cambia la obtención de financiamiento según el "
            "tamaño de las unidades económicas")
    oraciones_unidad(R_TEND_FIN,
                     lambda u, v: oracion_tendencia(v, "la proporción de establecimientos que "
                                                       "obtuvieron financiamiento",
                                                    sujeto_primero=True),
                     "la obtención de financiamiento", num="04")
    titulo_grafica(doc, *titulo_grafica_ce("04", IND))
    grafica_ce("financiamiento", ANCHO_GRAFICA_CE)
    info["incluidas"].append("Financiamiento")
    # Por unidad (maqueta VF pp. 65 a 67): gráficas.
    galeria_unidades("04", "financiamiento", ANCHO_GRAFICA_UNIDAD_CE, "Financiamiento")
    salto_pagina(doc)

    # 7. Fuentes de financiamiento (indicador 07, hoja Tablas). Base: las que
    # SÍ obtuvieron financiamiento (advertencia guardada 4). Oración: las
    # principales las eligió la etapa 1 (hoja Oraciones, E11).
    encabezado_ce(doc, "Fuentes de financiamiento")

    def oracion_fuentes(v):
        partes = [x.strip() for x in str(v).split(";") if x.strip()]
        if partes == ["ninguna"]:
            return "Ninguna fuente de financiamiento registró unidades económicas."
        if len(partes) == 1:
            return f"La fuente principal de financiamiento fue {partes[0]}."
        # Palabra por palabra de las maquetas revisadas del 9 dic 2026 (15 veces en Calzado, Cemento
        # y Farmacéutica): «la fuente principal de financiamiento fueron Bancos y Cajas de ahorro
        # popular». Antes: «Las fuentes principales de financiamiento fueron…».
        return f"La fuente principal de financiamiento fueron {lista_y(partes)}."

    oracion(R_FUENTES, lambda v: en_unidad(IND, oracion_fuentes(v)),
            "oración con las principales fuentes de financiamiento")
    fuentes_unidad = hay_oraciones_unidad(R_FUENTES)
    if not fuentes_unidad and not (unidades and sin_tema("07") == set(unidades)):
        pendiente_oraciones_unidad("la fuente principal de financiamiento")
    titulo_grafica(doc, *titulo_grafica_ce("07", IND))
    grafica_ce("fuentes_financiamiento", ANCHO_TABLA_CE, NOTA_MULTIPLE)
    info["incluidas"].append("Fuentes de financiamiento")
    # Por unidad (maqueta VF pp. 69 a 73): una tabla por página, con su oración antes.
    galeria_unidades("07", "fuentes_financiamiento", ANCHO_TABLA_CE, "Fuentes de financiamiento",
                     NOTA_MULTIPLE, una_por_pagina=True,
                     antes_de_cada=(lambda cod: oracion_unidad(
                         cod, R_FUENTES, lambda u, v: oracion_fuentes(v),
                         "la fuente principal de financiamiento")) if fuentes_unidad else None)
    salto_pagina(doc)

    # 8. Informalidad de las unidades (indicador 05, hoja Tabla). Sin cifra en
    # el texto: definición censal fija (C-8: solo unidades de hasta 5 personas).
    encabezado_ce(doc, "Establecimientos que operan bajo un esquema informal")
    # Oración de lectura con la rama y cada clase (maqueta VF p. 74; W-D Censos,
    # 23 oct 2026): indicador 05, hoja Tabla, columna %, en el orden de la hoja.
    inf, motivo_inf = informales_ce(carpeta)
    if inf:
        info["leidos"].append("05 (Tabla)")
        agr = next(((d, v) for d, v in inf if d == agregado), inf[0])
        resto = [(d, v) for d, v in inf if d != agr[0]]
        # La última cifra de la oración va con "por ciento", como en la maqueta VF (p. 74).
        txt = (f"En {IND}, las unidades económicas que operaron bajo un esquema informal "
               f"fueron el {f1(agr[1])}" + ("%" if resto else " por ciento"))
        if resto:
            partes = [f"en {_en_prosa(d)} {f1(v)}" + ("%" if i < len(resto) - 1 else " por ciento")
                      for i, (d, v) in enumerate(resto)]
            txt += ", " + lista_y(partes)
            info["clases"] += len(resto)
        parrafo(doc, txt + ".")
    else:
        marcador(f"oración de establecimientos informales: {motivo_inf}")
    parrafo(doc, INTRO_INFORMAL_UE)
    titulo_grafica(doc, *titulo_grafica_ce("05", IND))
    grafica_ce("informales", ANCHO_GRAFICA_CE)
    parrafo(doc, DEFINICION_INFORMAL, space_after=4)
    for c in CONDICIONES_INFORMAL:
        vineta(doc, c)
    info["incluidas"].append("Establecimientos informales")
    salto_pagina(doc)

    # 9. Personal ocupado según sexo (indicador 09, hoja Tablas, renglón del
    # agregado, columnas Mujeres y Hombres). LECTURA.
    titulo_capitulo(doc, "Personal ocupado")
    # Pp. 75 y 76 (puestos de trabajo SCNM y personal ocupado EMIM, word/series.py) van aquí, entre
    # el título «Personal ocupado» y «Personal ocupado según sexo», como la maqueta (15 dic 2026).
    if personal is not None:
        personal(doc)
    encabezado_ce(doc, "Personal ocupado según sexo")
    if agregado:
        mh, motivo = personal_por_sexo_ce(carpeta, agregado)
    else:
        mh, motivo = None, motivo_agr
    if mh is not None:
        info["leidos"].append("09 (Tablas)")
        parrafo(doc, f"La participación de las mujeres en el personal ocupado de {IND} "
                f"fue de {f1(mh[0])}% y de los hombres {f1(mh[1])} por ciento.")
    else:
        marcador(f"oración de personal ocupado según sexo: {motivo}")
    titulo_grafica(doc, *titulo_grafica_ce("09", IND))
    grafica_ce("sexo", ANCHO_GRAFICA_CE)
    info["incluidas"].append("Personal ocupado según sexo")
    salto_pagina(doc)

    # 9b. Economía total y otros sectores según sexo, y evolución 2003 a 2023 (maqueta VF pp. 78 a
    # 81; word/estados.py, 9.67).
    if estados is not None:
        estados.paginas_mujeres(doc)

    # 10. Personal por estrato según sexo (indicador 10, hoja Final). Oración:
    # estratos con menor participación de mujeres, de la hoja Oraciones (E11).
    encabezado_ce(doc, "Personal ocupado por estratos, según sexo")

    def oracion_sexo(v):
        v = str(v).strip()
        if v == "todos":
            return ("La proporción de mujeres en el personal ocupado fue menor a la de los "
                    "hombres en todos los estratos.")
        if v == "ninguno":
            return ("La proporción de mujeres en el personal ocupado no fue menor a la de "
                    "los hombres en ningún estrato.")
        estratos = "el estrato" if len([e for e in v.split(";") if e.strip()]) == 1 else "los estratos"
        return (f"La proporción de mujeres en el personal ocupado fue menor a la de los "
                f"hombres en {estratos} de unidades {estratos_prosa(v)}.")

    oracion(R_SEXO, lambda v: en_unidad(IND, oracion_sexo(v)),
            "oración que compara la participación de mujeres y hombres en los estratos")
    oraciones_unidad(R_SEXO, lambda u, v: oracion_sexo(v),
                     "la participación de mujeres y hombres en los estratos", num="10")
    titulo_grafica(doc, *titulo_grafica_ce("10", IND))
    grafica_ce("sexo_estrato", ANCHO_GRAFICA_CE)
    info["incluidas"].append("Personal ocupado por estratos, según sexo")
    # Por unidad (maqueta VF pp. 83 a 85): gráficas.
    galeria_unidades("10", "sexo_estrato", ANCHO_GRAFICA_UNIDAD_CE, "Personal por sexo y estrato")
    salto_pagina(doc)

    # 11. Discapacidad (indicador 11, hoja Final). Oración: tendencia (E11).
    encabezado_ce(doc, "Establecimientos que contrataron personal ocupado con "
                       "discapacidad")
    oracion(R_TEND_DISC,
            lambda v: en_unidad(IND, oracion_tendencia(v, "la proporción de establecimientos que "
                                                          "contrataron personal con discapacidad")),
            "oración sobre cómo cambia la contratación de personal con "
            "discapacidad según el tamaño de las unidades económicas")
    oraciones_unidad(R_TEND_DISC,
                     lambda u, v: oracion_tendencia(v, "la proporción de establecimientos que "
                                                       "contrataron personal con discapacidad"),
                     "la contratación de personal con discapacidad", num="11")
    titulo_grafica(doc, *titulo_grafica_ce("11", IND))
    grafica_ce("discapacidad", ANCHO_GRAFICA_CE)
    info["incluidas"].append("Contratación de personal con discapacidad")
    # Por unidad (maqueta VF pp. 86 a 88): gráficas.
    galeria_unidades("11", "discapacidad", ANCHO_GRAFICA_UNIDAD_CE, "Discapacidad")
    salto_pagina(doc)

    # 12. Personal informal según sexo (indicador 12, hoja Final, renglón
    # "Total de la actividad" de cada bloque, columnas "% Mujeres (del
    # personal informal)" y "% Hombres …"). Sin cifra en el texto.
    encabezado_ce(doc, "Personal ocupado que labora bajo un esquema informal, según sexo")
    # Oración de lectura con la rama y cada clase (maqueta VF p. 89; W-D Censos,
    # 23 oct 2026): indicador 12, hoja Final, renglón "Total de la actividad" de
    # cada bloque, columna "% Mujeres (del personal informal)".
    isx, motivo_isx = informales_sexo_ce(carpeta)
    if isx:
        info["leidos"].append("12 (Final)")
        agr = next(((d, v) for d, v in isx if d == agregado), isx[0])
        resto = [(d, v) for d, v in isx if d != agr[0]]
        # Como la maqueta VF (p. 89): "… una proporción de 31.4 por ciento. En la clase …
        # esta proporción fue de 22.2%, en la clase … fue de 35.9% … y en la clase … fue de
        # 42.9 por ciento." La última cifra de cada oración va con "por ciento".
        txt = (f"En {IND}, las mujeres que laboraron bajo un esquema informal presentaron "
               f"una proporción de {f1(agr[1])} por ciento.")
        if resto:
            partes = [f"en {_en_prosa(d)} " + ("esta proporción " if i == 0 else "")
                      + f"fue de {f1(v)}" + ("%" if i < len(resto) - 1 else " por ciento")
                      for i, (d, v) in enumerate(resto)]
            frase = lista_y(partes)
            txt += " " + frase[0].upper() + frase[1:] + "."
            info["clases"] += len(resto)
        parrafo(doc, txt)
    else:
        marcador(f"oración de personal informal según sexo: {motivo_isx}")
    parrafo(doc, INTRO_INFORMAL_PO)
    titulo_grafica(doc, *titulo_grafica_ce("12", IND))
    grafica_ce("informales_sexo", ANCHO_GRAFICA_CE)
    parrafo(doc, DEFINICION_INFORMAL, space_after=4)
    for c in CONDICIONES_INFORMAL:
        vineta(doc, c)
    info["incluidas"].append("Personal informal según sexo")
    # Cierra la última página del capítulo como las demás: sin esto, la página que
    # sigue (series, p. 76, o Clasificadores, p. 97) quedaba pegada (2 nov 2026).
    salto_pagina(doc)
    if motivo_agr:
        info["pendientes"].append(f"agregado de la industria: {motivo_agr}")
    return info
