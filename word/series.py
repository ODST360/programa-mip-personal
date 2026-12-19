# -*- coding: utf-8 -*-
"""
word/series.py — Páginas del Word que leen el Excel de series del INEGI
=======================================================================
Módulo del EQUIPO WORD (tareas W-C y W-E, 1 nov 2026; PIB trimestral el 2 nov 2026). Lo
importa `reporte_mip.py`. Escribe las páginas de la maqueta VF de Calzado que se alimentan
del paso 1b (prompt 07; `motores/series_pib.py` y `motores/series_mensuales.py`):

    4   Producción: PIB trimestral a precios de 2018 (hoja S1_PIB_trimestral)
    5   Producción: volumen físico EMIM (hoja S4_EMIM_volumen)
    6   Participación del PIB en las manufacturas, a precios corrientes (S2_PIB_manufacturas)
    7   Importancia en las manufacturas: lugar entre las ramas (S3_Ranking_ramas)
    75  Puestos de trabajo, SCNM (S7_Puestos)
    76  Personal ocupado EMIM (S5_EMIM_personal)
    90  Remuneración media mensual por año, SCNM, a pesos de 2018 (S8_Remuneraciones_anuales)
    91  Remuneraciones medias EMIM (S6_EMIM_remuneraciones; motores/series_s6.py, método de Cemento)
    92  INPC: variación del genérico y del general (S9_INPC)
    93  INPC: índices (S9_INPC)
    94  INPP: variación general, industria y clases (S10_INPP)
    95  INPP: índices (S10_INPP)

Las páginas 7, 75 y 90 (S3, S7 y S8, familia SCNM del EQUIPO EXCEL, `motores/series_scnm.py`)
están programadas desde el 3 nov 2026 con los rótulos del prompt 03; mientras el Excel de
series no traiga sus hojas, cada una lleva [PENDIENTE] con el motivo.

REGLA (CLAUDE.md, PLAN 5.4): el Word NO calcula. Cada cifra de las oraciones se lee de la
hoja `Oraciones` del Excel de series por su rótulo exacto (prompt 03 v2.11, capítulo de
producción, personal, remuneraciones y precios; PLAN 5.7). El nombre del periodo ("agosto de
2026") y el nombre del genérico también vienen escritos ahí. Los nombres de las clases se
leen de los encabezados de la hoja de la serie (`<código> - <nombre>`). Las clases que la
etapa 1 marca con el valor "No se publica" (la fuente no publica su serie) no se nombran ni
se grafican; van en una nota al pie de la gráfica. Si una hoja no trae datos o un rótulo no
trae valor, la página lleva [PENDIENTE] con el motivo que la etapa 1 escribió en la columna
Origen; nunca se inventa ni se rellena, y un valor vacío nunca se lee como "no se publica"
(B1, revisión de Alejandro del 1 nov 2026: una clase publicada sin dato en el último mes
habría recibido esa nota).

Las gráficas son los PNG de `Series/graficas/` con los nombres fijos del prompt 07
(`motores/graficas_series.py`, EQUIPO EXCEL); mientras no existan, la página lleva
[PENDIENTE] por el PNG y la fuente no va.

Origen de cada cifra: hoja Oraciones del Excel de series (columna Origen: serie, periodos y
archivo del INEGI) y hoja Validacion de ese Excel; cadena completa en PLAN_EQUIPO.md 11.
"""
import re
from pathlib import Path

from openpyxl import load_workbook

from word.lectores import f1, es_num, hoja_a_filas
from word.clases import nivel_unidad, articulo_nivel, plural_nivel
from word.formato import (parrafo, encabezado, titulo_grafica, foto, pendiente, salto_pagina, nota_pie,
                          WD_ALIGN_PARAGRAPH)

# Hojas y PNG (prompt 07, "Especificación del Excel de series" y "Gráficas").
HOJA_S1, HOJA_S2, HOJA_S3 = "S1_PIB_trimestral", "S2_PIB_manufacturas", "S3_Ranking_ramas"
HOJA_S4, HOJA_S5, HOJA_S6, HOJA_S9, HOJA_S10 = ("S4_EMIM_volumen", "S5_EMIM_personal",
                                                "S6_EMIM_remuneraciones", "S9_INPC", "S10_INPP")
HOJA_S7, HOJA_S8 = "S7_Puestos", "S8_Remuneraciones_anuales"
IMAGENES_SERIES = {
    "s01": "s01_pib_trimestral.png",
    "s02": "s02_participacion.png",
    "s03": "s03_ranking.png",
    "s04": "s04_emim_volumen.png",
    "s05": "s05_emim_personal.png",
    "s06": "s06_emim_remuneraciones.png",
    "s07": "s07_puestos.png",
    "s08": "s08_remuneraciones_anuales.png",
    "s09v": "s09_inpc_variacion.png",
    "s09i": "s09_inpc_indice.png",
    "s10v": "s10_inpp_variacion.png",
    "s10i": "s10_inpp_indice.png",
}
ANCHO_GRAFICA_SERIES = 6.5    # pulgadas: líneas de la maqueta, al ancho de texto menos margen

FUENTE_SCNM = "Fuente: INEGI. Sistema de Cuentas Nacionales de México (SCNM), base 2018."
FUENTE_EMIM = "Fuente: INEGI. Encuesta Mensual de la Industria Manufacturera (EMIM). Base 2018 = 100."
FUENTE_INPC = ("Fuente: INEGI. Índice Nacional de Precios al Consumidor. Base segunda quincena de "
               "julio de 2018.")
FUENTE_INPP = "Fuente: INEGI. Índice Nacional de Precios Productor (INPP). {base}."
FUENTE_S6 = ("Fuente: INEGI. Encuesta Mensual de la Industria Manufacturera (EMIM), serie 2018. "
             "Índice Nacional de Precios al Consumidor. Base segunda quincena de julio de 2018.")
FUENTE_S8 = ("Fuente: INEGI. Sistema de Cuentas Nacionales de México (SCNM), base 2018. Índice Nacional de "
             "Precios al Consumidor. Base segunda quincena de julio de 2018.")
# Nota fija de la maqueta VF (p. 7) bajo el ranking: el denominador es el valor agregado a
# precios básicos, no el PIB a precios de mercado (regla de la tutora del 3 nov 2026).
NOTA_RANKING = ("Nota: El PIB total que se utiliza para compararlo con el PIB de las actividades está "
                "medido a precios básicos, ya que no incluye impuestos ni subsidios. También se le conoce "
                "como Valor Agregado a precios básicos.")

# Notas de alcance de la etapa 1b (motores/series_pib.py y motores/series_scnm.py, 15 dic 2026):
# cuando el SCNM no publica la industria tal cual, la etapa 1 usa la suma de sus unidades, la rama o
# el subsector completo que la contiene, o el último año con dato completo, y escribe en Oraciones
# una nota «Nota: …» con estos rótulos. El Word la copia tal cual bajo la gráfica, como las notas de
# las clases que no se publican; si el rótulo no está, no hay nota.
ROTULOS_NOTA = {"s01": ("Nota de alcance PIB",),
                "s02": ("Nota de alcance participación", "Nota de total participación"),
                "s03": ("Nota de alcance ranking",),
                "s07": ("Nota de alcance puestos", "Nota de año puestos"),
                "s08": ("Nota de alcance remuneraciones", "Nota de año remuneraciones")}
# Rótulo que escribe la etapa 1b cuando la participación de la p. 6 se mide contra la economía total
# (rasgo del catálogo "participacion_en", maqueta de Construcción); si está, la p. 6 lleva los textos
# de esa maqueta en lugar de los de las manufacturas.
R_PARTICIPACION_ECONOMIA = "Participación en la economía total, último trimestre"
# Rótulo que escribe la etapa 1b cuando el ranking de la p. 7 no es entre las ramas sino entre los
# subsectores (industria sin rector hecha de subsectores; maqueta de Textil): la p. 7 lleva los
# textos de esa maqueta.
R_NIVEL_RANKING = "Unidades del ranking"
NIVEL_SUBSECTORES = "subsectores"

PATRON_ENCABEZADO = re.compile(r"^\s*(\d{2}-\d{2}|\d{2,6})\s*-\s*(.+?)\s*$")
PATRON_CLASE_ROTULO = re.compile(r", clase (\d{2,6})$")
# Valor que la etapa 1 escribe en Oraciones cuando la fuente no publica la serie de un código
# (motores/series_mensuales.py, NO_SE_PUBLICA; PLAN 5.7).
NO_SE_PUBLICA = "No se publica"


def es_no_publicada(valor):
    return isinstance(valor, str) and valor.strip().lower() == NO_SE_PUBLICA.lower()


# ----------------------------------------------------------------------- lectura
def carpeta_series(xls, industria):
    """Carpeta Series/ de la industria (prompt 07, "Salida"). None si no existe.
    Con resultados/<Industria>/MIP/ es hermana de MIP/: resultados/<Industria>/Series/.
    Con resultados/MIP_por_industria/<industria>/ está junto al Excel MIP; ahí no se sube
    un nivel, que daría MIP_por_industria/Series, una carpeta común a todas."""
    candidatas = [xls.parent / "Series"]
    if xls.parent.name.upper() == "MIP":
        candidatas.insert(0, xls.parent.parent / "Series")
    for candidata in candidatas:
        if candidata.is_dir():
            return candidata
    return None


def excel_series(carpeta):
    """El Excel Series_*_Resultados.xlsx de la carpeta (el más reciente si hay varios)."""
    if carpeta is None:
        return None
    archivos = sorted(Path(carpeta).glob("Series_*_Resultados*.xlsx"), key=lambda p: p.stat().st_mtime)
    return archivos[-1] if archivos else None


def leer_oraciones_series(wb):
    """{rótulo: (valor, origen)} de la hoja Oraciones del Excel de series. Localiza los
    encabezados por texto ("Rótulo", "Valor", "Origen"); una celda Valor vacía queda None.
    Devuelve (dict o None, motivo)."""
    if "Oraciones" not in wb.sheetnames:
        return None, "el Excel de series no trae la hoja Oraciones"
    filas = hoja_a_filas(wb["Oraciones"])
    for i, r in enumerate(filas):
        textos = [str(v).strip() if v is not None else "" for v in r]
        if "Rótulo" in textos and "Valor" in textos:
            j_r, j_v = textos.index("Rótulo"), textos.index("Valor")
            j_o = textos.index("Origen") if "Origen" in textos else None
            campos = {}
            for r2 in filas[i + 1:]:
                if len(r2) > j_r and isinstance(r2[j_r], str) and r2[j_r].strip():
                    v = r2[j_v] if len(r2) > j_v else None
                    v = None if v is None or str(v).strip() == "" else v
                    o = r2[j_o] if j_o is not None and len(r2) > j_o and r2[j_o] is not None else ""
                    campos[r2[j_r].strip()] = (v, str(o))
            return campos, ""
    return None, "la hoja Oraciones no tiene encabezados Rótulo y Valor"


def nombres_clases(wb, hoja):
    """{código: nombre} de los encabezados `<código> - <nombre>` de una hoja de serie; {}
    si la hoja no existe o está sin datos."""
    if hoja not in wb.sheetnames:
        return {}
    filas = hoja_a_filas(wb[hoja])
    if not filas:
        return {}
    nombres = {}
    for celda in filas[0]:
        m = PATRON_ENCABEZADO.match(str(celda)) if celda is not None else None
        if m:
            nombres[m.group(1)] = m.group(2)
    return nombres


def hoja_sin_datos(wb, hoja):
    """Motivo si la hoja no existe o la etapa 1 la dejó sin datos ("Sin datos: …" en A1);
    cadena vacía si trae datos."""
    if hoja not in wb.sheetnames:
        return f"el Excel de series no trae la hoja {hoja}"
    filas = hoja_a_filas(wb[hoja])
    primera = str(filas[0][0]).strip() if filas and filas[0] and filas[0][0] is not None else ""
    if not filas or primera.lower().startswith("sin datos"):
        return primera[len("Sin datos:"):].strip() if primera else f"la hoja {hoja} está vacía"
    return ""


def imagen_series(carpeta, clave):
    """Ruta del PNG de Series/graficas/ (EQUIPO EXCEL, graficas_series.py), o None."""
    png = Path(carpeta) / "graficas" / IMAGENES_SERIES[clave]
    if png.exists() and png.stat().st_size > 1000:
        return png
    return None


# ----------------------------------------------------------------------- redacción
def subtitulo(doc, texto):
    """Subtítulo de página de la maqueta (p. 76): negrita al tamaño del texto."""
    q = parrafo(doc, texto, 12, bold=True, align=WD_ALIGN_PARAGRAPH.LEFT, space_after=8)
    q.paragraph_format.keep_with_next = True
    return q


def miles(v):
    """101521 → "101,521" (puestos y pesos de las pp. 75 y 90, como la maqueta). Solo da
    formato: un valor con decimales los conserva como vienen de la etapa 1, a uno."""
    if isinstance(v, (int, float)) and float(v).is_integer():
        return f"{int(v):,}"
    return f"{v:,.1f}" if isinstance(v, (int, float)) else str(v)


def mayuscula(texto):
    """"la industria del calzado" → "La industria del calzado" (inicio de oración)."""
    return texto[:1].upper() + texto[1:]


def pct(v):
    return f"{f1(v)}%"


def sin_numero(nombre):
    """"38 Calzado" → "calzado"; "74 Restaurantes, bares y similares" → "restaurantes, bares y
    similares". Solo quita el número del INEGI y baja la inicial; no cambia el nombre."""
    texto = re.sub(r"^\d+\s+", "", str(nombre)).strip()
    return texto[:1].lower() + texto[1:] if texto else str(nombre)


# EL NIVEL SALE DEL CÓDIGO (18 dic 2026). Las oraciones de la maqueta de Calzado dicen «la clase
# 316211»; en una industria por ramas (Automotriz) o por subsectores (Textil) el Word decía «la
# clase 3361» y «la clase 313». Solo cambia la palabra del nivel y su artículo; la oración es la misma.
def unidad_nivel(codigo):
    """«la clase 316211», «la rama 3361», «el subsector 313»."""
    nivel = nivel_unidad(codigo)
    return f"{articulo_nivel(nivel)} {nivel} {codigo}"


def las_unidades(codigos):
    """«las clases», «las ramas» o «los subsectores», según el nivel del primer código; «las clases»
    si no hay códigos (la redacción de la maqueta)."""
    codigos = [c for c in codigos if c]
    if not codigos:
        return "las clases"
    nivel = nivel_unidad(codigos[0])
    return f"{'los' if articulo_nivel(nivel) == 'el' else 'las'} {plural_nivel(nivel)}"


def nivel_de_actividad(codigo):
    """«clase de actividad», «rama de actividad», «subsector» (como las nombran las maquetas)."""
    nivel = nivel_unidad(codigo)
    return f"{nivel} de actividad" if nivel in ("clase", "rama", "subrama") else nivel


def tramo_clases(items, plantilla, cierre="por ciento"):
    """Une "la clase 316211 Fabricación de … de 1.6%" para varias clases: las intermedias
    con %, la última con "por ciento". `plantilla(codigo, nombre, texto_valor)` arma cada
    tramo. Devuelve "" si no hay clases."""
    if not items:
        return ""
    partes = []
    for k, (codigo, nombre, valor) in enumerate(items):
        ultimo = k == len(items) - 1
        texto_valor = f"{f1(valor)} {cierre}" if ultimo else pct(valor)
        partes.append(plantilla(codigo, nombre, texto_valor))
    if len(partes) == 1:
        return partes[0]
    return ", ".join(partes[:-1]) + " y " + partes[-1]


def clases_con_valor(oraciones, rotulo_base, nombres):
    """Los rótulos "<rotulo_base>, clase <código>" de la hoja Oraciones, en su orden, en tres
    listas: [(código, nombre, valor)] con valor; [códigos] que la etapa 1 marcó "No se
    publica"; y [(código, motivo)] sin valor por otra causa, con el motivo de Origen."""
    con_valor, no_publicadas, sin_dato = [], [], []
    for rotulo, (valor, origen) in oraciones.items():
        if not rotulo.startswith(rotulo_base + ", clase "):
            continue
        m = PATRON_CLASE_ROTULO.search(rotulo)
        if not m:
            continue
        codigo = m.group(1)
        if es_num(valor):
            con_valor.append((codigo, nombres.get(codigo, ""), valor))
        elif es_no_publicada(valor):
            no_publicadas.append(codigo)
        else:
            sin_dato.append((codigo, origen or f"la hoja Oraciones no trae valor en «{rotulo}»"))
    return con_valor, no_publicadas, sin_dato


# ----------------------------------------------------------------------- capítulos
def _info_vacia():
    return {"carpeta": None, "excel": None, "incluidas": [], "faltan_png": [], "pendientes": [],
            "no_aplica": [], "oraciones": 0, "sin_valor": 0}


# Rasgo «no aplica a la industria» (reparto con Alejandro, 14 dic 2026): una página que, por la
# naturaleza de la industria, no puede tener dato (la EMIM solo cubre manufacturas; el ranking de
# la p. 7 es entre ramas manufactureras) no lleva [PENDIENTE], que pide que alguien llene algo,
# sino una nota con el motivo que escribió la etapa 1, como las notas de las clases que la EMIM
# no publica. Se reconoce por el texto exacto de esos motivos en la etapa 1:
#   motores/series_mensuales.py y motores/series_s6.py (MOTIVO_NO_MANUFACTURA) para la EMIM, y
#   motores/series_scnm.py (motivo del ranking cuando la industria no es manufacturera).
# Lo que es una decisión pendiente (contra qué total medir la participación, 9.49; usar la rama
# que contiene a una clase) sigue con [PENDIENTE]. Prueba: pruebas/test_word_series.py.
NO_APLICA = ("la EMIM cubre solo la industria manufacturera",
             "no aplica: el ranking es entre las ramas de las industrias manufactureras")


# NOTAS PARA QUIEN LEE (revisión de Alejandro, 18 dic 2026). El motivo que escribe la etapa 1b en
# Oraciones sirve al equipo: nombra la hoja («S9_INPC:»), el pendiente del plan, la página de la
# maqueta o el catálogo. En la nota del Word eso no se imprime. Aquí SOLO se quita texto; no se
# agrega ni se cambia ninguna palabra. Si aun así el motivo nombra piezas internas, la nota no se
# pone (el [PENDIENTE] de la tarjeta y el resumen de la consola ya lo dicen).
_RE_NOTA_HOJA = re.compile(r"^S\d+\w*:\s*")
_RE_NOTA_PLAN = re.compile(r"\s*\((?:pendiente|tarea)[^)]*\)")
_RE_NOTA_PAGINA = re.compile(r";\s*la página \d+ va solo con el INPC general")
_NOTA_INTERNOS = ("catálogo", "IQY", "campo `", "EQUIPO", "hoja ", ".py")


def nota_lector(motivo):
    """El motivo de la etapa 1b sin lo que solo le sirve al equipo; "" si no queda nota que poner."""
    t = _RE_NOTA_HOJA.sub("", str(motivo or "").strip())
    t = _RE_NOTA_PLAN.sub("", t)
    t = _RE_NOTA_PAGINA.sub("", t)
    t = t.replace(" en el catálogo", "").strip().rstrip(".").strip()
    return "" if any(x in t for x in _NOTA_INTERNOS) else t


def poner_nota(doc, motivo):
    nota = nota_lector(motivo)
    if nota:
        nota_pie(doc, f"Nota: {nota}.")


def no_aplica(motivo):
    """True si el motivo de la etapa 1 dice que la página no aplica a la industria (ver NO_APLICA)."""
    return any(m in str(motivo or "") for m in NO_APLICA)


def _abrir(xls, industria, carpeta_forzada=None):
    """(carpeta, ruta del Excel, libro, oraciones, info). Si no hay Excel de series, el libro
    es None y la info dice por qué (el paso 1b no corrió para esta industria)."""
    info = _info_vacia()
    carpeta = Path(carpeta_forzada) if carpeta_forzada else carpeta_series(xls, industria)
    ruta = excel_series(carpeta)
    info["carpeta"], info["excel"] = carpeta, ruta
    if ruta is None:
        return carpeta, None, None, None, info
    wb = load_workbook(ruta, data_only=True)
    oraciones, motivo = leer_oraciones_series(wb)
    if oraciones is None:
        info["pendientes"].append(motivo)
        oraciones = {}
    return carpeta, ruta, wb, oraciones, info


def _sin_excel(doc, info, titulo, paginas):
    """Capítulo sin Excel de series (pendiente 9.62, 26 nov 2026): el primer encabezado de la
    maqueta en ese tramo ("Producción", p. 4, o "Personal ocupado", p. 75), un [PENDIENTE]
    con el motivo y salto de página, para que el faltante se vea en el Word y el resumen de
    la consola lo marque ⚠ (antes se omitía en silencio y salía ✔). No se escribe ninguna
    cifra ni ninguna oración de la maqueta."""
    motivo = (f"{titulo} (maqueta {paginas}): no hay Excel de series en "
              "resultados/<Industria>/Series/; falta correr python3 ejecutar_series.py (paso 1b)")
    info["pendientes"].append(motivo)
    encabezado(doc, titulo)
    pendiente(doc, motivo)
    salto_pagina(doc)
    return info


class _Paginas:
    """Ayudantes comunes a las páginas: marcador, valor de un rótulo, gráfica con fuente."""

    def __init__(self, doc, wb, oraciones, carpeta, info, IND):
        self.doc, self.wb, self.oraciones, self.carpeta, self.info, self.IND = doc, wb, oraciones, carpeta, info, IND

    def marcar(self, motivo):
        self.info["pendientes"].append(motivo)
        pendiente(self.doc, motivo)

    def pagina_pendiente(self, motivo):
        """Página sin su hoja: el [PENDIENTE] con el motivo y se cierra la página, para que la
        siguiente empiece en página nueva como en la maqueta (5 nov 2026; antes lo que seguía
        quedaba pegado, p. ej. el capítulo de cadenas de valor bajo el [PENDIENTE] de la p. 7).
        Devuelve False, como las páginas que no se escriben."""
        self.marcar(motivo)
        salto_pagina(self.doc)
        return False

    def valor(self, rotulo):
        """(valor, origen) del rótulo; (None, motivo) si no está o está vacío."""
        if rotulo not in self.oraciones:
            return None, f"la hoja Oraciones no trae el rótulo «{rotulo}»"
        v, origen = self.oraciones[rotulo]
        if v is None or es_no_publicada(v):
            self.info["sin_valor"] += 1
            return None, origen or f"la hoja Oraciones no trae valor en «{rotulo}»"
        self.info["oraciones"] += 1
        return v, origen

    def no_se_publica(self, rotulo):
        """True solo si la etapa 1 escribió "No se publica" en el rótulo (B1)."""
        return rotulo in self.oraciones and es_no_publicada(self.oraciones[rotulo][0])

    def nota_no_aplica(self, nombre_pagina, motivo):
        """Página que no aplica a la industria (ver NO_APLICA): nota con el motivo de la etapa 1, sin
        [PENDIENTE] ni salto de página, y aviso en la consola. Devuelve False, como las páginas que
        no se escriben."""
        self.info["no_aplica"].append(f"{nombre_pagina}: {motivo}")
        nota_pie(self.doc, f"Nota: {nombre_pagina}, no aplica: {motivo}.")
        return False

    def marcar_sin_dato(self, nombre_pagina, sin_dato):
        """[PENDIENTE] por cada clase sin valor que no sea "No se publica", con su motivo."""
        for codigo, motivo in sin_dato:
            self.marcar(f"{nombre_pagina}: {unidad_nivel(codigo)} no tiene valor ({motivo})")

    def grafica(self, clave, fuente_texto, nota=""):
        """PNG de la página con su nota o notas (texto o lista) y la fuente debajo."""
        notas = [n for n in ([nota] if isinstance(nota, str) else list(nota)) if n]
        ruta = imagen_series(self.carpeta, clave)
        if ruta is None:
            self.info["faltan_png"].append(IMAGENES_SERIES[clave])
            self.marcar(f"falta Series/graficas/{IMAGENES_SERIES[clave]} (la dibuja la etapa 1b, "
                        "motores/graficas_series.py del EQUIPO EXCEL)")
            for n in notas:
                nota_pie(self.doc, n)
            return False
        foto(self.doc.add_paragraph(), ruta, ANCHO_GRAFICA_SERIES)
        for n in notas:
            nota_pie(self.doc, n)
        parrafo(self.doc, fuente_texto, 10, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=8)
        return True

    def notas_alcance(self, *rotulos):
        """Las notas de alcance que escribió la etapa 1b en Oraciones (ROTULOS_NOTA), tal cual, en
        el orden pedido; las que no están o vienen vacías no se ponen. No son cifras: no cuentan."""
        notas = []
        for rotulo in rotulos:
            v = self.oraciones.get(rotulo, (None, ""))[0]
            if isinstance(v, str) and v.strip():
                notas.append(v.strip())
        return notas

    def nota_no_publicadas(self, codigos, fuente):
        if not codigos:
            return ""
        # el nivel sale del código (18 dic 2026): «la clase 316211», «los subsectores 236, 237 y 238»
        nivel = nivel_unidad(codigos[0])
        el = articulo_nivel(nivel)
        return (f"Nota: {el} {nivel} {codigos[0]} no se publica en {fuente}." if len(codigos) == 1
                else f"Nota: {'los' if el == 'el' else 'las'} {plural_nivel(nivel)} "
                     f"{', '.join(codigos[:-1])} y {codigos[-1]} no se publican en {fuente}.")


def _pagina_emim(p, hoja, rotulo_base, titulo, unidades, clave_png, redactar, nombre_pagina):
    """Páginas 5 y 76: oración con industria, clases publicadas y manufacturas; gráfica."""
    doc, IND = p.doc, p.IND
    motivo = hoja_sin_datos(p.wb, hoja)
    if motivo and no_aplica(motivo):
        return p.nota_no_aplica(nombre_pagina, motivo)
    if motivo:
        return p.pagina_pendiente(f"{nombre_pagina}: sin datos de la EMIM ({motivo})")
    periodo, _ = p.valor("Periodo EMIM")
    ind, motivo_ind = p.valor(f"{rotulo_base}, industria")
    man, _ = p.valor(f"{rotulo_base}, manufacturas")
    nombres = nombres_clases(p.wb, hoja)
    clases, no_publicadas, sin_dato = clases_con_valor(p.oraciones, rotulo_base, nombres)
    if periodo is None or (ind is None and not clases):
        p.marcar(f"{nombre_pagina}: {motivo_ind if ind is None else 'sin periodo en la hoja Oraciones'}")
    else:
        parrafo(doc, redactar(periodo, ind, clases, man))
        if ind is None:
            poner_nota(doc, motivo_ind)
    p.marcar_sin_dato(nombre_pagina, sin_dato)
    titulo_grafica(doc, titulo, unidades)
    p.grafica(clave_png, FUENTE_EMIM, p.nota_no_publicadas(no_publicadas, "la EMIM"))
    p.info["incluidas"].append(nombre_pagina)
    salto_pagina(doc)
    return True


def _pagina_pib(p):
    """Página 4: variación anual del PIB de la industria en el último trimestre (hoja S1,
    precios de 2018). La unidad de la gráfica es la de la serie, leída de Oraciones."""
    doc, IND = p.doc, p.IND
    motivo = hoja_sin_datos(p.wb, HOJA_S1)
    if motivo:
        return p.pagina_pendiente(f"PIB trimestral: {motivo}")
    subtitulo(doc, "Producto Interno Bruto")
    periodo, _ = p.valor("Periodo PIB")
    var, motivo_var = p.valor("Variación anual PIB, último trimestre")
    unidad, _ = p.valor("Unidad PIB")
    if periodo is None or var is None:
        p.marcar(f"PIB trimestral: {motivo_var if var is None else 'sin periodo en la hoja Oraciones'}")
    else:
        parrafo(doc, f"El PIB de {IND} registró una variación de {pct(var)} en el {periodo} respecto al mismo "
                     "trimestre del año anterior.")
    titulo_grafica(doc, f"Evolución del PIB de {IND}", unidad or "")
    p.grafica("s01", FUENTE_SCNM, p.notas_alcance(*ROTULOS_NOTA["s01"]))
    p.info["incluidas"].append("PIB trimestral")
    salto_pagina(doc)
    return True


def _pagina_participacion(p):
    """Página 6: participación del PIB de la industria en el de las manufacturas en el
    último trimestre (hoja S2, precios corrientes; la calcula la etapa 1b)."""
    doc, IND = p.doc, p.IND
    motivo = hoja_sin_datos(p.wb, HOJA_S2)
    if motivo:
        return p.pagina_pendiente(f"Participación en manufacturas: {motivo}")
    if R_PARTICIPACION_ECONOMIA in p.oraciones:
        return _pagina_participacion_economia(p)
    subtitulo(doc, f"Participación de {IND} en las manufacturas")
    periodo, _ = p.valor("Periodo participación")
    part, motivo_part = p.valor("Participación en manufacturas, último trimestre")
    if periodo is None or part is None:
        p.marcar(f"Participación en manufacturas: {motivo_part if part is None else 'sin periodo en la hoja Oraciones'}")
    else:
        parrafo(doc, f"En el {periodo}, el PIB de {IND} representó {pct(part)} del PIB de las Industrias "
                     "manufactureras.")
    titulo_grafica(doc, f"Participación del PIB de {IND} en el PIB de las manufacturas", "Porcentaje")
    p.grafica("s02", FUENTE_SCNM, p.notas_alcance(*ROTULOS_NOTA["s02"]))
    p.info["incluidas"].append("Participación en manufacturas")
    salto_pagina(doc)
    return True


def _pagina_participacion_economia(p):
    """Página 6 cuando la etapa 1b mide la participación contra la economía total (hoja S2,
    valor agregado contra valor agregado a precios corrientes; rasgo del catálogo). Los textos son
    los de la maqueta de Construcción (MaquetaConstrucción25.docx, p. 6), palabra por palabra."""
    doc, IND = p.doc, p.IND
    subtitulo(doc, f"Participación de {IND} en la economía total")
    periodo, _ = p.valor("Periodo participación")
    part, motivo_part = p.valor(R_PARTICIPACION_ECONOMIA)
    if periodo is None or part is None:
        p.marcar(f"Participación en la economía total: {motivo_part if part is None else 'sin periodo en la hoja Oraciones'}")
    else:
        parrafo(doc, f"En el {periodo}, {IND} representó {pct(part)} del PIB de la economía total.")
    titulo_grafica(doc, f"Participación del PIB de {IND} en el PIB de la economía total", "Porcentaje")
    p.grafica("s02", FUENTE_SCNM, p.notas_alcance(*ROTULOS_NOTA["s02"]))
    p.info["incluidas"].append("Participación en la economía total")
    salto_pagina(doc)
    return True


def _pagina_ranking(p):
    """Página 7: lugar de la industria entre las ramas manufactureras por su participación
    en el valor agregado del año (hoja S3; el ranking y la participación los calcula la
    etapa 1b con valor agregado a precios corrientes, prompt 07). Tabla PNG de la maqueta."""
    doc, IND = p.doc, p.IND
    motivo = hoja_sin_datos(p.wb, HOJA_S3)
    if motivo and no_aplica(motivo):
        return p.nota_no_aplica("Ranking de las ramas manufactureras", motivo.replace("no aplica: ", "", 1))
    if motivo:
        return p.pagina_pendiente(f"Ranking de las ramas manufactureras: {motivo}")
    subtitulo(doc, f"Importancia de {IND} en las Industrias manufactureras")
    anio, _ = p.valor("Año del ranking")
    part, motivo_part = p.valor("Participación en manufacturas, año del ranking")
    lugar, _ = p.valor("Lugar en el ranking")
    ramas, _ = p.valor("Número de ramas")
    # Ranking entre los subsectores (rótulo R_NIVEL_RANKING): textos de la maqueta de Textil (p. 7),
    # palabra por palabra; si no, los de la VF.
    por_subsectores = p.oraciones.get(R_NIVEL_RANKING, (None, ""))[0] == NIVEL_SUBSECTORES
    if None in (anio, part, lugar, ramas):
        p.marcar(f"Ranking de las ramas manufactureras: {motivo_part if part is None else 'la hoja Oraciones no trae el año, el lugar o el número de ramas'}")
    elif por_subsectores:
        parrafo(doc, f"{mayuscula(IND)} contribuyó con {pct(part)} del PIB de las manufacturas en {anio}, "
                     f"posicionándose en el lugar {miles(lugar)} entre los subsectores que conforman las "
                     "industrias manufactureras, según el SCIAN.")
    else:
        parrafo(doc, f"{mayuscula(IND)} contribuyó con {pct(part)} del PIB de las manufacturas en {anio}, "
                     f"posicionándose en el lugar {miles(lugar)} entre las {miles(ramas)} ramas que conforman "
                     "las industrias manufactureras, según el SCIAN.")
    titulo_grafica(doc, (f"Importancia de {IND} en las Industrias manufactureras" if por_subsectores
                         else f"Importancia del PIB de {IND} en las Industrias manufactureras")
                        + (f", {anio}" if anio is not None else ""),
                   "Participación porcentual con respecto al PIB de las manufacturas")
    p.grafica("s03", FUENTE_SCNM, p.notas_alcance(*ROTULOS_NOTA["s03"]) + [NOTA_RANKING])
    p.info["incluidas"].append("Ranking de las ramas")
    salto_pagina(doc)
    return True


def _pagina_puestos(p):
    """Página 75: puestos de trabajo de la industria en el último año y su variación anual
    (hoja S7, SCNM; puestos remunerados dependientes y no dependientes, prompt 07)."""
    doc, IND = p.doc, p.IND
    motivo = hoja_sin_datos(p.wb, HOJA_S7)
    if motivo:
        return p.pagina_pendiente(f"Puestos de trabajo: {motivo}")
    anio, _ = p.valor("Año puestos")
    puestos, motivo_p = p.valor("Puestos de trabajo, último año")
    var, motivo_v = p.valor("Variación anual puestos")
    if anio is None or puestos is None or var is None:
        p.marcar(f"Puestos de trabajo: {motivo_p if puestos is None else motivo_v if var is None else 'sin año en la hoja Oraciones'}")
    else:
        parrafo(doc, f"En {anio}, se registraron {miles(puestos)} puestos de trabajo en {IND}, lo que representó "
                     f"la variación de {pct(var)} respecto al año inmediato anterior.")
    titulo_grafica(doc, f"Puestos de trabajo de {IND}", "Número de puestos")
    p.grafica("s07", FUENTE_SCNM, p.notas_alcance(*ROTULOS_NOTA["s07"]))
    p.info["incluidas"].append("Puestos de trabajo")
    salto_pagina(doc)
    return True


def _pagina_remuneraciones_anuales(p):
    """Página 90: remuneración media mensual por puesto en el último año, a pesos de 2018, y
    su variación anual (hoja S8, SCNM deflactado con el INPC anual; lo calcula la etapa 1b)."""
    doc, IND = p.doc, p.IND
    motivo = hoja_sin_datos(p.wb, HOJA_S8)
    if motivo:
        return p.pagina_pendiente(f"Remuneraciones anuales: {motivo}")
    anio, _ = p.valor("Año remuneraciones")
    rem, motivo_r = p.valor("Remuneración media mensual, último año")
    var, motivo_v = p.valor("Variación anual remuneración media")
    if anio is None or rem is None or var is None:
        p.marcar(f"Remuneraciones anuales: {motivo_r if rem is None else motivo_v if var is None else 'sin año en la hoja Oraciones'}")
    else:
        parrafo(doc, "Las remuneraciones en promedio (por cada persona ocupada) y medidas a pesos constantes "
                     f"(eliminando el componente de la inflación) en {IND} en {anio} fueron {miles(rem)} pesos "
                     f"mensuales, este valor representó una variación de {pct(var)} respecto al año inmediato "
                     "anterior.")
    titulo_grafica(doc, f"Promedio de las remuneraciones mensuales por año, de {IND}", "Pesos a precios de 2018")
    p.grafica("s08", FUENTE_S8, p.notas_alcance(*ROTULOS_NOTA["s08"]))
    p.info["incluidas"].append("Remuneraciones anuales")
    salto_pagina(doc)
    return True


def capitulo_series_produccion(doc, xls, industria, IND, carpeta_forzada=None):
    """Páginas 4, 5, 6 y 7 de la maqueta (PIB trimestral, volumen físico EMIM, participación
    en las manufacturas y ranking de las ramas). Van después de "Importancia de las clases" y
    antes de cadenas de valor."""
    carpeta, ruta, wb, oraciones, info = _abrir(xls, industria, carpeta_forzada)
    if wb is None:
        return _sin_excel(doc, info, "Producción", "pp. 4 a 7")
    p = _Paginas(doc, wb, oraciones, carpeta, info, IND)
    # Encabezado del capítulo como la maqueta (p. 4, "Producción"), seguido del subtítulo y
    # la página del PIB trimestral.
    encabezado(doc, "Producción")
    _pagina_pib(p)

    def redactar(periodo, ind, clases, man):
        tramo = tramo_clases(clases, lambda c, n, t: f"{unidad_nivel(c)} {n} de {t}")
        partes = [f"En {periodo} respecto al mismo mes del año anterior, "]
        if ind is not None:
            partes.append(f"{IND} presentó una variación de {pct(ind) if tramo else f1(ind) + ' por ciento'}")
            if tramo:
                partes.append(f", {tramo}")
        else:
            partes.append(f"{las_unidades([c[0] for c in clases])} de {IND} presentaron las siguientes variaciones: {tramo}")
        partes.append(".")
        if man is not None:
            partes.append(f" Por su parte, en las Industrias manufactureras fue de {f1(man)} por ciento.")
        return "".join(partes)

    _pagina_emim(p, HOJA_S4, "Variación anual volumen EMIM", f"Producción de {IND}",
                 "Índice de volumen físico de producción, base 2018 = 100", "s04", redactar,
                 "Producción (volumen físico EMIM)")
    _pagina_participacion(p)
    _pagina_ranking(p)
    return info


def _paginas_75_76(p):
    """Páginas 75 (puestos de trabajo, hoja S7) y 76 (personal ocupado EMIM, hoja S5). El
    encabezado «Personal ocupado» lo pone quien las llama."""
    IND = p.IND

    def redactar_personal(periodo, ind, clases, man):
        tramo = tramo_clases(clases, lambda c, n, t: f"{unidad_nivel(c)} {n} {t}")
        texto = (f"En {periodo} respecto al mismo mes del año anterior, el personal ocupado de {IND} "
                 "presentó las siguientes variaciones porcentuales: ")
        if ind is not None:
            texto += f"{IND} {pct(ind) if tramo else f1(ind) + ' por ciento'}" + (f", {tramo}" if tramo else "")
        else:
            texto += tramo
        texto += "."
        if man is not None:
            texto += f" Las industrias manufactureras mostraron una variación de {f1(man)} por ciento."
        return texto

    _pagina_puestos(p)
    subtitulo(p.doc, "Evolución del número de personas ocupadas")
    _pagina_emim(p, HOJA_S5, "Variación anual personal EMIM", f"Personal ocupado en {IND}",
                 "Índice Base 2018 = 100", "s05", redactar_personal, "Personal ocupado (EMIM)")


def paginas_personal(doc, xls, industria, IND, carpeta_forzada=None):
    """Páginas 75 y 76 DENTRO del capítulo de Censos, bajo su título «Personal ocupado» y antes
    de «Personal ocupado según sexo» (p. 77), en el orden de la maqueta: Personal ocupado →
    puestos de trabajo (SCNM) → personal ocupado (EMIM) → según sexo (pedido de Alejandro al #166,
    15 dic 2026; antes salían después de todo el capítulo de Censos, en la p. 88). Sin Excel de
    series, un [PENDIENTE] con el motivo en su lugar."""
    carpeta, ruta, wb, oraciones, info = _abrir(xls, industria, carpeta_forzada)
    if wb is None:
        motivo = ("Personal ocupado (maqueta pp. 75 y 76): no hay Excel de series en "
                  "resultados/<Industria>/Series/; falta correr python3 ejecutar_series.py (paso 1b)")
        info["pendientes"].append(motivo)
        pendiente(doc, motivo)
        salto_pagina(doc)
        return info
    _paginas_75_76(_Paginas(doc, wb, oraciones, carpeta, info, IND))
    return info


def capitulo_series_personal_precios(doc, xls, industria, IND, carpeta_forzada=None, con_personal=True):
    """Páginas 75, 76 y 90 a 95 de la maqueta: puestos de trabajo (SCNM), personal ocupado
    EMIM, remuneraciones anuales (SCNM) y medias (EMIM), INPC e INPP. Van después del
    capítulo de Censos y antes de "Clasificadores". Con con_personal=False las pp. 75 y 76 ya
    salieron dentro del capítulo de Censos (paginas_personal) y aquí empieza en la p. 90."""
    carpeta, ruta, wb, oraciones, info = _abrir(xls, industria, carpeta_forzada)
    if wb is None:
        if con_personal:
            return _sin_excel(doc, info, "Personal ocupado", "pp. 75, 76 y 90 a 95: personal ocupado, "
                              "remuneraciones y precios")
        return _sin_excel(doc, info, "Remuneraciones", "pp. 90 a 95: remuneraciones y precios")
    p = _Paginas(doc, wb, oraciones, carpeta, info, IND)

    if con_personal:
        # Sin capítulo de Censos: encabezado como la maqueta (p. 75, "Personal ocupado") y las
        # pp. 75 y 76 aquí, como antes.
        encabezado(doc, "Personal ocupado")
        _paginas_75_76(p)

    # 91. Remuneraciones medias EMIM (hoja S6, motores/series_s6.py). El periodo es el del
    # tabulado de remuneraciones ("Periodo remuneraciones EMIM"), que puede ir un mes por
    # delante o por detrás del de los índices de S4 y S5 ("Periodo EMIM"): con este último el
    # texto diría un mes y las cifras serían de otro (pedido de Alejandro, 9 dic 2026).
    motivo = hoja_sin_datos(wb, HOJA_S6)
    # Encabezado como la maqueta (p. 90, "Remuneraciones"), la página 90 (hoja S8) y, en
    # página nueva, la 91.
    encabezado(doc, "Remuneraciones")
    _pagina_remuneraciones_anuales(p)
    titulo = ("Remuneraciones medias mensuales", "Pesos a precios de 2018")
    if motivo and no_aplica(motivo):
        p.nota_no_aplica("Remuneraciones medias EMIM", motivo)
    elif motivo:
        titulo_grafica(doc, *titulo)
        p.marcar(f"Remuneraciones medias EMIM: {motivo}")
    else:
        nombres = nombres_clases(wb, HOJA_S6)
        periodo, _ = p.valor("Periodo remuneraciones EMIM")
        ind, motivo_ind = p.valor("Variación anual remuneraciones EMIM, industria")
        clases, no_pub, sin_dato = clases_con_valor(oraciones, "Variación anual remuneraciones EMIM", nombres)
        p.marcar_sin_dato("Remuneraciones medias EMIM", sin_dato)
        if periodo is None or (ind is None and not clases):
            titulo_grafica(doc, *titulo)
            p.marcar(f"Remuneraciones medias EMIM: {motivo_ind}")
        else:
            tramo = tramo_clases(clases, lambda c, n, t: f"{unidad_nivel(c)} {n} {t}")
            texto = (f"Las remuneraciones medias de las personas ocupadas en {IND} presentaron una variación "
                     f"en {periodo} respecto al mismo mes del año anterior de ")
            texto += (f"{pct(ind) if tramo else f1(ind) + ' por ciento'}" if ind is not None else "") + \
                     (f", {tramo}" if ind is not None and tramo else tramo) + "."
            # como la maqueta (Calzado, Cemento, Farmacéutica y Hule, 9 dic 2026): primero el
            # párrafo y después el título de la gráfica
            parrafo(doc, texto)
            titulo_grafica(doc, *titulo)
            p.grafica("s06", FUENTE_S6, p.nota_no_publicadas(no_pub, "la EMIM"))
    p.info["incluidas"].append("Remuneraciones medias (EMIM)")
    salto_pagina(doc)

    # 92 y 93. INPC.
    motivo = hoja_sin_datos(wb, HOJA_S9)
    encabezado(doc, "Inflación - Consumidor")     # encabezado de la maqueta, p. 92
    if motivo:
        p.marcar(f"Precios al consumidor: sin datos del INPC ({motivo})")
        salto_pagina(doc)
    else:
        periodo, _ = p.valor("Periodo INPC")
        generico, motivo_gen = p.valor("Nombre del genérico")
        var_gen, _ = p.valor("Variación anual INPC genérico")
        var_gral, _ = p.valor("Variación anual INPC general")
        ind_gen, _ = p.valor("Índice INPC genérico, último mes")
        ind_gral, _ = p.valor("Índice INPC general, último mes")
        nombre = sin_numero(generico) if generico else None
        if periodo is None or var_gral is None:
            p.marcar("Precios al consumidor: la hoja Oraciones no trae el periodo o la variación del INPC general")
        elif nombre and es_num(var_gen):
            parrafo(doc, f"En {periodo} con respecto al mismo mes del año anterior, los precios del {nombre} "
                         f"tuvieron una variación del {pct(var_gen)}. Por su parte la tasa de inflación general "
                         f"fue del {f1(var_gral)} por ciento.")
        else:
            parrafo(doc, f"En {periodo} con respecto al mismo mes del año anterior, la tasa de inflación general "
                         f"fue del {f1(var_gral)} por ciento.")
            poner_nota(doc, motivo_gen)
        titulo_grafica(doc, f"Inflación y variación del precio del {nombre}" if nombre else "Inflación general",
                       "Variación porcentual respecto al año anterior")
        p.grafica("s09v", FUENTE_INPC)
        p.info["incluidas"].append("INPC, variación")
        salto_pagina(doc)

        if periodo is not None and ind_gral is not None:
            if nombre and es_num(ind_gen):
                parrafo(doc, f"En {periodo}, el índice de precios del {nombre} se ubicó en {f1(ind_gen)} frente al "
                             f"{f1(ind_gral)} del INPC.")
            else:
                parrafo(doc, f"En {periodo}, el Índice Nacional de Precios al Consumidor se ubicó en {f1(ind_gral)}.")
        else:
            p.marcar("Precios al consumidor: la hoja Oraciones no trae el índice general del último mes")
        titulo_grafica(doc, f"Índice Nacional de Precios al Consumidor y el índice del {nombre}" if nombre
                       else "Índice Nacional de Precios al Consumidor", "Índice")
        p.grafica("s09i", FUENTE_INPC)
        p.info["incluidas"].append("INPC, índice")
        salto_pagina(doc)

    # 94 y 95. INPP.
    motivo = hoja_sin_datos(wb, HOJA_S10)
    if motivo:
        p.marcar(f"Precios productor: sin datos del INPP ({motivo})")
        salto_pagina(doc)
        return info
    nombres = nombres_clases(wb, HOJA_S10)
    periodo, _ = p.valor("Periodo INPP")
    base, _ = p.valor("Base INPP")
    fuente_inpp = FUENTE_INPP.format(base=base or "base según el INEGI")
    var_gral, _ = p.valor("Variación anual INPP, general")
    var_ind, motivo_ind = p.valor("Variación anual INPP, industria")
    clases, no_pub, sin_dato = clases_con_valor(oraciones, "Variación anual INPP", nombres)
    if periodo is None or var_gral is None:
        p.marcar("Precios productor: la hoja Oraciones no trae el periodo o la variación del INPP general")
    else:
        tramo = tramo_clases(clases, lambda c, n, t: f"para {unidad_nivel(c)} {n} fue {t}")
        texto = f"En {periodo} con respecto al mismo mes del año anterior, "
        cierre = f". Por su parte la variación del INPP fue de {f1(var_gral)} por ciento."
        if var_ind is not None:
            texto += f"la variación de los precios para {IND} fue de {pct(var_ind) if tramo else f1(var_ind) + ' por ciento'}"
            texto += f", {tramo}" if tramo else ""
        elif tramo:
            texto += f"la variación de los precios {tramo}"
        elif p.no_se_publica("Variación anual INPP, industria"):
            texto += "la variación de los precios de la industria no se publica"
        else:
            # Sin valor por otra causa (sin rector, sin dato en el periodo): no se dice "no se
            # publica" (B1); la oración solo da el INPP general y la nota lleva el motivo.
            texto += f"la variación del INPP fue de {f1(var_gral)} por ciento"
            cierre = "."
        parrafo(doc, texto + cierre)
        if var_ind is None:
            poner_nota(doc, motivo_ind)
    p.marcar_sin_dato("Precios productor", sin_dato)
    unidades_inpp = las_unidades([c[0] for c in clases] + list(no_pub) + list(nombres))
    titulo_grafica(doc, f"Variaciones porcentuales del INPP y de {unidades_inpp} de {IND}",
                   "Variación porcentual respecto al año anterior")
    p.grafica("s10v", fuente_inpp, p.nota_no_publicadas(no_pub, "el INPP"))
    p.info["incluidas"].append("INPP, variación")
    salto_pagina(doc)

    ind_gral, _ = p.valor("Índice INPP general, último mes")
    ind_ind, _ = p.valor("Índice INPP industria")
    indices = []
    for codigo, nombre_clase, _v in clases:
        v, _o = p.valor(f"Índice INPP clase {codigo}")
        if es_num(v):
            indices.append((codigo, nombre_clase, v))
    if periodo is None or ind_gral is None:
        p.marcar("Precios productor: la hoja Oraciones no trae el índice general del último mes")
    else:
        texto = f"En {periodo}, el Índice Nacional de Precios al Productor (INPP) se ubicó en {f1(ind_gral)}."
        if ind_ind is not None:
            texto += f" Para {IND}, el índice fue de {f1(ind_ind)}."
        if indices:
            # Plantilla de la maqueta (p. 95): "la <clase> (<código>) registró un valor de X,
            # mientras que la <clase> (<código>) se ubicó en Y".
            partes = [f"la {n} ({c}) registró un valor de {f1(v)}" for c, n, v in indices[:-1]]
            c, n, v = indices[-1]
            ultima = f"la {n} ({c}) se ubicó en {f1(v)}" if partes else f"la {n} ({c}) registró un valor de {f1(v)}"
            texto += f" A nivel de {nivel_de_actividad(indices[0][0])}, " + (", ".join(partes) + ", mientras que " if partes else "") + ultima + "."
        parrafo(doc, texto)
    titulo_grafica(doc, f"INPP e índices de precios de {unidades_inpp} de {IND}", "Índice")
    p.grafica("s10i", fuente_inpp, p.nota_no_publicadas(no_pub, "el INPP"))
    p.info["incluidas"].append("INPP, índice")
    salto_pagina(doc)
    return info
