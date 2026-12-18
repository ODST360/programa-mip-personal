#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
word/inicio.py — Módulo del Word (EQUIPO WORD, PLAN_EQUIPO.md sección 3):
páginas de apertura y cierre del documento según la maqueta final de Calzado
(prompts/referencias/MaquetaCalzado26_VF.pdf): "Delimitación" (página 2),
"Importancia de las clases" (página 3) y "Clasificadores" (página 97).
Tarea W-F de la sección 6.3 del plan (22 oct 2026). Desde el 15 dic 2026 también la
página 1 (título «Conociendo …», Introducción y tarjetas), según las maquetas revisadas del
9 dic 2026 (prompts/referencias/maquetas_2026-12-09/revisados/).

Regla de los textos (tutora, 24 nov 2026): cada oración se copia de una maqueta; solo cambian
el nombre de la industria, las cifras y los nombres de las clases. Cuál oración va depende de
un RASGO que se lee de los datos (una sola unidad, con o sin rector, si produce mercancías),
nunca del nombre de la industria. Lo propio de cada industria (primer párrafo, organismo) vive
solo en word/textos_industria.py; si falta, sale lo automático (el párrafo 1 con la lista de sus
clases) o, donde no hay nada automático (el organismo), un [PENDIENTE] con el motivo.

Qué lee (nunca calcula):
  - Validacion del Excel MIP: filas "Código rector", "Nombre rector" y "Nivel
    rector" (rector_desde_validacion) y el nombre editorial.
  - InsTot del Excel MIP: títulos de los bloques por unidad ("316211 - Fabricación
    de calzado con corte de piel y cuero"), que son las unidades que integran la
    industria (unidades_instot).
  - Hoja `Importancia_clases` del Excel 01 de Censos (tarea E13, PLAN 5.6):
    participación de cada unidad en unidades económicas, producción bruta y
    personal ocupado del total de la industria.
  - Hoja `Oraciones` del Excel 01: rótulos "Clase que destaca" y su criterio (los escribe
    la etapa 1, C-A1; si faltan, la oración lleva [PENDIENTE]).
  - Hoja `Oraciones` del Excel de series (paso 1b) para las tarjetas 1 a 3 de la página 1:
    PIB (S1), participación en las manufacturas (S2) y precios del genérico del INPC (S9).

El organismo con el que se acordó la delimitación (en Calzado, la CANAICAL) viene de
word/textos_industria.py, copiado de la maqueta de cada industria (P-16, 10 dic 2026). Si la
industria no lo trae, la oración se omite y la consola avisa en qué página va: la tutora lo
agrega a mano, porque elegir el organismo es una decisión política (respuesta del 16 dic 2026,
pregunta 12; propuesta de Alejandro del 17 dic). Nunca se escribe una oración sin organismo:
no viene de ninguna maqueta (15 dic 2026).

Qué NO tiene y por eso se omite con aviso (pendientes P-17 y P-18 del prompt 03): la
descripción SCIAN de cada clase y la gráfica de barras de importancia de las
clases (PNG de la etapa 1). Todo texto fijo se copia de la maqueta.
"""

import re
import sys
from pathlib import Path

from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX
from docx.shared import Cm, Inches, Pt

from word.lectores import *                      # noqa: F401,F403
from word.lectores import _celda_txt
from word.formato import *                       # noqa: F401,F403
from word.formato import _borde_celda, _margenes_celda, _sombrear_celda
from word.censos import *                        # noqa: F401,F403
from word.clases import tabla_word, nivel_unidad, plural_nivel, ENCABEZADO_INSUMOS
from word.series import carpeta_series, excel_series, leer_oraciones_series, es_no_publicada, sin_numero
from word.textos_industria import texto_propio

# Textos fijos de la maqueta (página 2 y 3). Se copian idénticos para todas las
# industrias; solo cambia el nombre editorial y la lista de unidades.
NIVELES_SCIAN_TEXTO = ("El SCIAN cuenta con distintos niveles de agregación, desde el nivel "
                       "sector (dos dígitos) hasta la clase de actividad (seis dígitos):")
NIVELES_SCIAN_LISTA = ("Sector, dos dígitos.", "Subsector, tres dígitos.", "Rama, cuatro dígitos.",
                       "Subrama, cinco dígitos.", "Clase de actividad, seis dígitos.")
NOTA_UNIDAD_ECONOMICA = ("* Unidad económica se refiere al establecimiento asentado en un lugar "
                         "de manera permanente y delimitado por construcciones e instalaciones "
                         "fijas, donde se realiza la producción, comercialización y prestación "
                         "de servicios.")
FUENTE_SCIAN = "Fuente: INEGI. Sistema de Clasificación Industrial de América del Norte (SCIAN)."
PNG_IMPORTANCIA = "ce13_importancia_clases.png"      # lo producirá la etapa 1 (pedido E20)
# Número de unidades en letra (la industria más grande del catálogo tiene cinco).
NUMERO_UNIDADES = {1: "una", 2: "dos", 3: "tres", 4: "cuatro", 5: "cinco", 6: "seis",
                   7: "siete", 8: "ocho", 9: "nueve", 10: "diez"}
# Rótulos de la hoja Oraciones que escribe la etapa 1 para la página 3 (C-A1, 23 oct
# 2026, motores/generar_indicadores_SELECTOR.py): la unidad con artículo, nivel, código y
# nombre; el criterio ("los tres porcentajes" o "producción bruta"); y sus tres %.
R_CLASE_DESTACA = "Clase que destaca"
R_CLASE_DESTACA_CRITERIO = "Clase que destaca, criterio"
R_CLASE_DESTACA_UE = "Clase que destaca, unidades económicas"
R_CLASE_DESTACA_PB = "Clase que destaca, producción bruta"
R_CLASE_DESTACA_PO = "Clase que destaca, personal ocupado"


def _unidades(wb):
    """[(código, nombre)] de los bloques por unidad de InsTot, en su orden."""
    if "InsTot" not in wb.sheetnames:
        return []
    out = []
    for t in unidades_instot(wb["InsTot"]):
        m = re.match(r"^\s*(\d{2,6})\s*[-–—]\s*(.+?)\s*$", t)
        if m:
            out.append((m.group(1), m.group(2)))
    return out


def _num_o_none(v):
    """Número de una celda de Oraciones (puede venir como texto), o None."""
    if es_num(v):
        return float(v)
    try:
        return float(str(v).replace(",", "").strip())
    except (TypeError, ValueError):
        return None


def _minuscula(texto):
    return texto[0].lower() + texto[1:] if texto else texto


def _termino(nombre):
    """El nombre editorial como término, sin el artículo inicial y con mayúscula: "la industria
    del calzado" → "Industria del calzado", como la maqueta VF (p. 2: «los términos Industria del
    calzado y Rama 3162»). Solo cambia el texto; el nombre lo da el catálogo."""
    for articulo in ("la ", "el ", "los ", "las "):
        if nombre.lower().startswith(articulo):
            nombre = nombre[len(articulo):]
            break
    return nombre[0].upper() + nombre[1:] if nombre else nombre


def _fuente_ce(doc):
    parrafo(doc, FUENTE_CE, 10, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=8)


# ----------------------------------------------------------------------
# Gramática automática: solo acomoda el nombre que da el catálogo y los nombres del SCIAN
# a las oraciones de la maqueta (artículo, número y género). No agrega palabras.
# ----------------------------------------------------------------------
ARTICULOS = ("la", "el", "los", "las")


def _articulo(nombre):
    """Artículo con que empieza el nombre editorial ("la industria del calzado" → "la"), o ""."""
    primera = nombre.split()[0].lower() if nombre and nombre.split() else ""
    return primera if primera in ARTICULOS else ""


def _nombre_industria(IND, inicio_oracion=False):
    """El nombre editorial con su artículo y "Industria" con mayúscula, como lo escriben las
    maquetas en el título, la Delimitación y las tarjetas: "la industria del calzado" → "la
    Industria del calzado"; al inicio de oración, "La Industria del calzado"."""
    art = _articulo(IND)
    texto = f"{art} {_termino(IND)}" if art else _termino(IND)
    return texto[:1].upper() + texto[1:] if inicio_oracion else texto


def _concuerda(IND, participio):
    """"está integrada" con el género y número del nombre editorial: la → "está integrada",
    el → "está integrado", los → "están integrados", las → "están integradas"."""
    raiz = participio[:-1]
    return {"el": f"está {raiz}o", "los": f"están {raiz}os",
            "las": f"están {raiz}as"}.get(_articulo(IND), f"está {raiz}a")


def _articulo_actividad(nombre):
    """Artículo para el nombre de una clase del SCIAN según su primera palabra: "Fabricación" →
    "la", "Servicios" → "los", "Lavanderías" → "las", "Autotransporte" → "el". Regla de
    terminaciones del español; si un nombre no la sigue, la tutora da el párrafo propio."""
    palabra = nombre.split()[0].lower() if nombre and nombre.split() else ""
    if palabra.endswith("as"):
        return "las"
    if palabra.endswith("s"):
        return "los"
    if palabra.endswith(("ión", "dad", "tud", "a")):
        return "la"
    return "el"


def _nivel_de_actividad(nivel, n=1):
    """Cómo nombran las maquetas cada nivel: "clase de actividad" (Cerveza, Chocolate), "ramas de
    actividad" (Automotriz), "subsectores" (Textil)."""
    nivel = (nivel or "").strip().lower()
    texto = nivel if n == 1 else plural_nivel(nivel)
    return f"{texto} de actividad" if nivel in ("clase", "rama", "subrama") else texto


def _las_nivel(nivel):
    """«los» para sector y subsector; «las» para los demás niveles."""
    return "los" if _articulo_nivel(nivel) == "el" else "las"


def _articulo_nivel(nivel):
    return "el" if (nivel or "").strip().lower() in ("sector", "subsector") else "la"


# ----------------------------------------------------------------------
# Rasgos que se leen de los códigos SCIAN de la industria (reglas por rasgo, 3 nov 2026)
# ----------------------------------------------------------------------
# Comercio exterior: la fuente de las tarjetas 4 a 6 es la Balanza Comercial de Mercancías de
# México (BCMM), que registra bienes que cruzan la aduana. Solo los producen la agricultura y la
# pesca (sector 11), la minería (21) y las manufacturas (31 a 33); la construcción y los
# servicios no exportan ni importan mercancías. Así lo trae la maqueta de Construcción, que no
# dice «exportaciones e importaciones» ni lleva tarjetas de comercio exterior.
SECTORES_CON_MERCANCIAS = ("11", "21", "31", "32", "33")
SECTORES_MANUFACTURA = ("31", "32", "33")


def _codigos_industria(wb):
    """Códigos SCIAN de la industria: el rector de Validacion y las unidades de InsTot."""
    rec = rector_desde_validacion(wb) or {}
    codigos = [c for c, _ in _unidades(wb)]
    if rec.get("codigo") and rec["codigo"] not in codigos:
        codigos.insert(0, rec["codigo"])
    return codigos


def produce_mercancias(codigos):
    """True si algún código de la industria es de un sector que exporta e importa mercancías."""
    return any(str(c)[:2] in SECTORES_CON_MERCANCIAS for c in codigos)


def es_manufacturera(codigos):
    """True si todos los códigos de la industria son de las manufacturas (31 a 33)."""
    return bool(codigos) and all(str(c)[:2] in SECTORES_MANUFACTURA for c in codigos)


def _sin_generico_inpc(wb):
    """True si el catálogo de industrias declara que el consumidor no compra lo que la industria
    produce (campo "inpc" = None; decisión del 30 oct 2026): entonces no hay tarjeta de precios.
    Si el campo falta (lo decide la tutora, P-21) o no se encuentra la industria, False."""
    motores = str(Path(__file__).resolve().parent.parent / "motores")
    if motores not in sys.path:
        sys.path.insert(0, motores)
    try:
        import catalogo_industrias as catalogo
    except ImportError:
        return False
    entrada = catalogo.obtener(nombre_desde_validacion(wb) or "")
    return bool(entrada) and "inpc" in entrada and entrada["inpc"] is None


# ----------------------------------------------------------------------
# Página 1: título, Introducción y tarjetas (maquetas revisadas del 9 dic 2026)
# ----------------------------------------------------------------------
# Párrafos 2 y 3 de la Introducción, copiados de las maquetas «26» (MaquetaCalzado26_B,
# Maqueta_Cemento26, MaquetaFarmaceutica26 y MaquetaTextil_y_Confecc26 los traen idénticos).
# Sin comercio exterior se quita «, exportaciones e importaciones», como en la maqueta de
# Construcción (rasgo produce_mercancias).
INTRO_P2 = ("Con el propósito de promover el conocimiento y uso de la información estadística para "
            "apoyar la toma de decisiones, se ofrecen indicadores relevantes tales como: producción, "
            "cadenas de valor, personal ocupado, remuneraciones, precios{comercio}, entre otros. Estos "
            "indicadores provienen de diferentes programas estadísticos (Censos económicos, encuestas en "
            "establecimientos, registros administrativos y Sistema de Cuentas Nacionales), los que "
            "ofrecen un panorama de esta Industria que permite dimensionar su importancia en la economía.")
INTRO_COMERCIO = ", exportaciones e importaciones"
INTRO_P3 = ("La información se presenta de manera clara y accesible, apoyada en recursos visuales como "
            "gráficos y tablas comparativas que enriquecen su comprensión y facilitan su análisis.")
# Tarjetas de MaquetaCalzado26_B.docx (título, cifra, unidad, periodo, fuente), tal cual; las
# unidades van en minúsculas porque así vienen en la página del INEGI (nota de esa maqueta). Las
# tarjetas 1 a 3 toman cifra y periodo de la hoja Oraciones del Excel de series; las 4 a 6 se
# copian como vienen, sin datos, igual que la página de Comercio exterior (p. 96), porque la
# fuente de comercio exterior todavía no está en el programa.
TARJETA_PIB = ("PIB de {nombre}", "variación porcentual respecto al mismo periodo del año anterior",
               "INEGI. SCNM, base 2018.")
TARJETA_MANUFACTURAS = ("Importancia de {nombre} en el PIB de las manufacturas", "participación porcentual",
                        "INEGI. SCNM, base 2018")
TARJETA_PRECIOS = ("Precios de {generico}", "variación porcentual respecto al mismo periodo del año anterior",
                   "INEGI. INPC, base julio de 2018.")
TARJETAS_COMERCIO = (
    ("exportaciones", "Xxx", "millones de dólares", "X mes de 202X", "INEGI. BCMM, 20XX."),
    ("importaciones", "Xxx", "millones de dólares", "X mes de 202X", "INEGI. BCMM, 20XX."),
    ("saldo de la Balanza Comercial", "Xxx", "millones de dólares", "X mes de 202X", "INEGI. BCMM, 20XX."),
)
ANCHO_TARJETA = 2.5          # pulgadas: tres tarjetas por renglón en el ancho de texto (7.5")
PT_TARJETA = (10, 20, 9, 9, 8)   # título, cifra, unidad, periodo y fuente
MOTIVO_INTRODUCCION = ("primer párrafo de la Introducción: InsTot no trae las unidades de la industria "
                       "para listarlas y word/textos_industria.py no trae su «introduccion»")
AVISO_ORGANISMO = ("Delimitación (p. 2): sin organismo en word/textos_industria.py («acordada_entre»); "
                   "se omite la oración «La delimitación de … se acordó entre …». La tutora lo agrega a mano "
                   "(respuesta del 16 dic, pregunta 12)")


def _celda_tarjeta(celda, lineas):
    """Una tarjeta: cinco líneas centradas en un recuadro lavanda (colores de recuadro()). Un
    tramo entre corchetes ([PENDIENTE]) va resaltado en amarillo."""
    _sombrear_celda(celda, LAVANDA.lstrip("#"))
    _borde_celda(celda, LAVANDA_BORDE.lstrip("#"))
    _margenes_celda(celda)
    for k, (texto, pt) in enumerate(zip(lineas, PT_TARJETA)):
        texto = contraer(texto)          # «PIB de el autotransporte» → «PIB del autotransporte»
        p = celda.paragraphs[0] if k == 0 else celda.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(4)
        r = p.add_run(texto)
        r.font.name, r.font.size, r.bold = "Arial", Pt(pt), k == 1
        if texto.startswith("[") and texto.endswith("]"):
            r.font.highlight_color = WD_COLOR_INDEX.YELLOW


def _renglon_tarjetas(doc, tarjetas):
    """Un renglón de tarjetas (tabla de una fila), centrado, con aire debajo."""
    if not tarjetas:
        return
    t = doc.add_table(rows=1, cols=len(tarjetas))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    for j, lineas in enumerate(tarjetas):
        celda = t.rows[0].cells[j]
        celda.width = Inches(ANCHO_TARJETA)
        t.columns[j].width = Inches(ANCHO_TARJETA)
        _celda_tarjeta(celda, lineas)
    sep = doc.add_paragraph()
    sep.paragraph_format.space_after = Pt(0)
    sep.paragraph_format.line_spacing = Pt(8)


def _oraciones_series(xls, carpeta_forzada):
    """(rótulos de la hoja Oraciones del Excel de series, motivo). Sin Excel, (None, motivo)."""
    carpeta = Path(carpeta_forzada) if carpeta_forzada else carpeta_series(Path(xls), None)
    ruta = excel_series(carpeta)
    if ruta is None:
        return None, ("no hay Excel de series en resultados/<Industria>/Series/; falta correr "
                      "python3 ejecutar_series.py (paso 1b)")
    wb_s = load_workbook(ruta, data_only=True, read_only=True)
    try:
        return leer_oraciones_series(wb_s)
    finally:
        wb_s.close()


def _cifra(oraciones, rotulo):
    """(valor, motivo) de un rótulo de Oraciones; el valor es None si falta o no es número."""
    valor, origen = oraciones.get(rotulo, (None, ""))
    if es_num(valor):
        return valor, ""
    if es_no_publicada(valor):
        return None, f"«{rotulo}»: no se publica ({origen})" if origen else f"«{rotulo}»: no se publica"
    return None, origen or f"la hoja Oraciones del Excel de series no trae valor en «{rotulo}»"


def _tarjetas_series(wb, xls, IND, carpeta_forzada, codigos, avisos, pend):
    """Tarjetas 1 a 3 (PIB, participación en las manufacturas y precios del genérico del INPC),
    con cifra y periodo leídos de la hoja Oraciones del Excel de series. La 2 no va si la industria
    no es manufacturera y la 3 no va si el catálogo dice que no tiene genérico del INPC (rasgos);
    una cifra que falta por otra causa va como [PENDIENTE] con su motivo."""
    oraciones, motivo = _oraciones_series(xls, carpeta_forzada)
    if oraciones is None:
        pend.append(f"tarjetas 1 a 3: {motivo}")
        return []
    nombre = _nombre_industria(IND)
    tarjetas = []

    def agregar(n, plantilla, rotulo_valor, rotulo_periodo, **campos):
        titulo, unidad, fuente_t = plantilla
        valor, motivo_v = _cifra(oraciones, rotulo_valor)
        periodo = oraciones.get(rotulo_periodo, (None, ""))[0]
        if valor is None or periodo is None:
            pend.append(f"tarjeta {n} ({titulo.format(**campos)}): "
                        + (motivo_v if valor is None else f"falta «{rotulo_periodo}» en la hoja Oraciones"))
            tarjetas.append((titulo.format(**campos), "[PENDIENTE]", unidad, str(periodo or ""), fuente_t))
        else:
            tarjetas.append((titulo.format(**campos), f"{f1(valor)}%", unidad, str(periodo), fuente_t))

    agregar(1, TARJETA_PIB, "Variación anual PIB, último trimestre", "Periodo PIB", nombre=nombre)
    if es_num(oraciones.get("Participación en manufacturas, último trimestre", (None, ""))[0]) \
            or es_manufacturera(codigos):
        agregar(2, TARJETA_MANUFACTURAS, "Participación en manufacturas, último trimestre",
                "Periodo participación", nombre=nombre)
    else:
        avisos.append("Tarjeta 2 (participación en el PIB de las manufacturas): la industria no es "
                      "manufacturera; no va")
    generico = oraciones.get("Nombre del genérico", (None, ""))[0]
    if es_num(oraciones.get("Variación anual INPC genérico", (None, ""))[0]) and generico:
        agregar(3, TARJETA_PRECIOS, "Variación anual INPC genérico", "Periodo INPC",
                generico=sin_numero(generico))
    elif _sin_generico_inpc(wb):
        avisos.append("Tarjeta 3 (precios): la industria no tiene genérico del INPC (catálogo de "
                      "industrias, campo inpc); no va")
    else:
        agregar(3, TARJETA_PRECIOS, "Variación anual INPC genérico", "Periodo INPC",
                generico=sin_numero(generico) if generico else "XXX")
    return tarjetas


def pagina_apertura(doc, wb, xls, IND, carpeta_series_forzada=None):
    """Página 1 de las maquetas revisadas: título «Conociendo …», Introducción (párrafo propio de
    la industria y los dos párrafos fijos) y tarjetas. Devuelve (avisos, pendientes)."""
    avisos, pend = [], []
    codigos = _codigos_industria(wb)
    comercio = produce_mercancias(codigos)
    titulo = parrafo(doc, f"Conociendo {_nombre_industria(IND)}", 18, bold=True,
                     align=WD_ALIGN_PARAGRAPH.LEFT, space_after=12)
    titulo.paragraph_format.keep_with_next = True
    encabezado(doc, "Introducción")
    # Párrafo 1: el de la maqueta de la industria (word/textos_industria.py). Sin él, la lista de
    # sus clases como en las maquetas de Textil, Chocolate, Construcción, Calzado y Hule («La
    # Industria … incluye la …, la … y los …»): es texto completo, sin [PENDIENTE]. Una industria
    # de una sola unidad no lleva párrafo 1 (rasgo de la maqueta de la cerveza: su lista sería
    # solo su propio nombre).
    propio = texto_propio(IND, "introduccion")
    rec = rector_desde_validacion(wb) or {}
    unidades = [(c, n) for c, n in _unidades(wb) if c != rec.get("codigo")]
    if propio:
        parrafo(doc, propio)
    elif len(codigos) > 1 and unidades:
        verbo = "incluyen" if _articulo(IND) in ("los", "las") else "incluye"
        parrafo(doc, f"{_nombre_industria(IND, True)} {verbo} "
                     + lista_y([f"{_articulo_actividad(n)} {_minuscula(n)}" for _, n in unidades]) + ".")
    elif len(codigos) > 1:
        pend.append(MOTIVO_INTRODUCCION)
        pendiente(doc, MOTIVO_INTRODUCCION)
    parrafo(doc, INTRO_P2.format(comercio=INTRO_COMERCIO if comercio else ""))
    parrafo(doc, INTRO_P3)
    # Tarjetas 1 a 3 (Excel de series) y 4 a 6 (comercio exterior, copiadas de la maqueta).
    pend_tarjetas = []
    _renglon_tarjetas(doc, _tarjetas_series(wb, xls, IND, carpeta_series_forzada, codigos, avisos,
                                            pend_tarjetas))
    for motivo in pend_tarjetas:          # el motivo, bajo el renglón de las tarjetas 1 a 3
        pendiente(doc, motivo)
    pend += pend_tarjetas
    if comercio:
        _renglon_tarjetas(doc, TARJETAS_COMERCIO)
        avisos.append("Tarjetas 4 a 6 (comercio exterior): copiadas de la maqueta tal como vienen, sin "
                      "datos (la fuente BCMM todavía no está en el programa, como la p. 96)")
    else:
        avisos.append("Tarjetas 4 a 6 y «exportaciones e importaciones»: no van, la industria no "
                      "produce mercancías (construcción o servicios)")
    salto_pagina(doc)
    return avisos, pend


# ----------------------------------------------------------------------
# Página 2: Delimitación
# ----------------------------------------------------------------------
def pagina_delimitacion(doc, wb, IND, IND_C):
    """Encabezado, párrafo de delimitación con el organismo de la maqueta (P-16), niveles del
    SCIAN y la oración de la industria según su rasgo:
      - una sola unidad: la de Cerveza («… está conformada por la clase de actividad … Para hacer
        referencia a esta Industria se utilizarán los términos … como sinónimos.»);
      - con rector: la de Cemento («Para efectos de este documento, los términos … se emplearán
        de manera indistinta como sinónimos. Dicha industria se encuentra integrada por:»);
      - sin rector: la de Textil y Chocolate («La Industria … está integrada por n …:»).
    Devuelve (escrita, avisos, pendientes)."""
    avisos, pend = [], []
    unidades = _unidades(wb)
    rec = rector_desde_validacion(wb) or {}
    if not unidades and not rec:
        return False, ["Delimitación: sin unidades en InsTot ni rector en Validacion; página omitida"], pend
    encabezado(doc, "Delimitación")
    nombre, nombre_may = _nombre_industria(IND), _nombre_industria(IND, True)
    codigos = _codigos_industria(wb)
    # Una sola unidad (Cerveza, Lavanderías): la oración va en el párrafo de la delimitación,
    # antes de los niveles del SCIAN, como en la maqueta de la cerveza.
    una_sola = ""
    if len(codigos) == 1:
        cod = codigos[0]
        es_rector = rec.get("codigo") == cod
        nom = rec["nombre"] if es_rector else dict(unidades)[cod]
        nivel = ((rec.get("nivel") if es_rector else "") or nivel_unidad(cod)).lower()
        una_sola = (f"{nombre_may} {_concuerda(IND, 'conformada')} por {_articulo_nivel(nivel)} "
                    f"{_nivel_de_actividad(nivel)} {cod} {_minuscula(nom)}. Para hacer referencia a esta "
                    f"Industria se utilizarán los términos {nom} y {nombre} como sinónimos.")
    # Con quién se acordó la delimitación: texto de la maqueta de cada industria
    # (word/textos_industria.py, campo «acordada_entre»; P-16). Sin él, la oración se omite con aviso
    # en consola (la tutora lo agrega a mano, pregunta 12): nunca se escribe un organismo que la
    # maqueta no traiga ni una oración que no venga de ella.
    entre = texto_propio(IND, "acordada_entre")
    if entre:
        parrafo(doc, f"La delimitación de {nombre} se acordó entre {entre} con base en el Sistema "
                "de Clasificación Industrial de América del Norte (SCIAN)." + (f" {una_sola}" if una_sola else ""))
    else:
        avisos.append(AVISO_ORGANISMO)
        if una_sola:
            parrafo(doc, una_sola)
    parrafo(doc, NIVELES_SCIAN_TEXTO)
    for linea in NIVELES_SCIAN_LISTA:
        vineta(doc, linea)
    if una_sola:
        salto_pagina(doc)
        return True, avisos, pend
    if rec.get("codigo") and rec.get("nombre"):
        nivel = (rec.get("nivel") or nivel_unidad(rec["codigo"])).capitalize()
        parrafo(doc, f"Para efectos de este documento, los términos {_termino(IND)} y {nivel} "
                f"{rec['codigo']}: {rec['nombre']} se emplearán de manera indistinta como sinónimos. "
                "Dicha industria se encuentra integrada por:")
        vineta(doc, f"{nivel} {rec['codigo']} {_minuscula(rec['nombre'])}")
    else:
        n = len(unidades)
        parrafo(doc, f"{nombre_may} {_concuerda(IND, 'integrada')} por "
                f"{NUMERO_UNIDADES.get(n, str(n))} {_nivel_de_actividad(nivel_unidad(unidades[0][0]), n)}:")
    for cod, nom in unidades:
        if rec.get("codigo") and cod == rec["codigo"]:
            continue
        vineta(doc, f"{nivel_unidad(cod)} {cod} {_minuscula(nom)}")
    salto_pagina(doc)
    return True, avisos, pend


# ----------------------------------------------------------------------
# Página 3: Importancia de las clases
# ----------------------------------------------------------------------
def leer_importancia_clases(carpeta_ce):
    """(título del bloque, encabezados, filas, nota) de la hoja Importancia_clases
    del Excel 01, o None. La fila de encabezados se localiza por el texto
    "Denominación"; las filas de datos siguen hasta la primera vacía; la nota es
    la fila que empieza con "Nota". Los valores se copian tal cual."""
    if carpeta_ce is None:
        return None
    x = excel_ce(carpeta_ce, "01")
    if x is None:
        return None
    wb = load_workbook(x, data_only=True, read_only=True)
    if "Importancia_clases" not in wb.sheetnames:
        return None
    filas = hoja_a_filas(wb["Importancia_clases"])
    i_h = next((i for i, r in enumerate(filas)
                if any(_celda_txt(r, j).lower().startswith("denominaci") for j in range(len(r)))), None)
    if i_h is None:
        return None
    titulo = next((_celda_txt(r, 0) for r in filas[1:i_h] if _celda_txt(r, 0)), "")
    encab = [_celda_txt(filas[i_h], j) for j in range(len(filas[i_h])) if _celda_txt(filas[i_h], j)]
    datos, nota = [], ""
    for r in filas[i_h + 1:]:
        a = _celda_txt(r, 0)
        if not a:
            continue
        if a.lower().startswith("nota"):
            nota = a
            break
        datos.append([_celda_txt(r, j) if not es_num(r[j]) else f1(r[j]) for j in range(len(encab))])
    return titulo, encab, datos, nota


def pagina_importancia_clases(doc, carpeta_ce, IND, IND_C):
    """Página 3 de la maqueta, sin encabezado (las maquetas no lo traen). La oración depende del
    criterio que escribe la etapa 1 en la hoja Oraciones del Excel 01:
      - "los tres porcentajes" (la misma clase encabeza las tres medidas): las dos oraciones de
        Calzado («La siguiente tabla presenta…» y «La actividad que destaca, por los porcentajes
        más altos, es…»);
      - "producción bruta" (la clase que encabeza cambia según la medida): la de Cemento («De las
        cinco clases de actividad que integran la Industria del cemento destaca … que con X% de las
        unidades económicas* de toda la industria generó el Y% de la producción.»).
    Después, tabla del Word con la hoja Importancia_clases; PNG de barras si la etapa 1 lo dejó en
    graficas/; fuente y nota de unidad económica. Devuelve (escrita, avisos, pendientes)."""
    avisos, pend = [], []
    lectura = leer_importancia_clases(carpeta_ce)
    if lectura is None:
        return False, ["Importancia de las clases: el Excel 01 no trae la hoja "
                       "Importancia_clases (industria de una sola unidad, o E13 pendiente); "
                       "página omitida"], pend
    titulo, encab, datos, nota = lectura
    if len(datos) < 2:
        return False, ["Importancia de las clases: la hoja trae una sola unidad; página omitida"], pend
    # Concordancia con el nivel (18 dic 2026): «las tres clases de actividad», «los tres subsectores»
    nivel = nivel_unidad(datos[0][0]) if datos[0][0] else ""
    nivel_pl = plural_nivel(nivel) if nivel else "unidades"
    nivel_pl_act = _nivel_de_actividad(nivel, 2) if nivel else "unidades de actividad"
    las = _las_nivel(nivel)
    n_letra = NUMERO_UNIDADES.get(len(datos), str(len(datos)))
    nombre = _nombre_industria(IND)
    tabla_presenta = (f"La siguiente tabla presenta las participaciones porcentuales de {las} {n_letra} "
                      f"{nivel_pl_act} que conforman {nombre}.")
    campos, _motivo = oraciones_ce(carpeta_ce) if carpeta_ce else (None, "sin carpeta")
    campos = campos or {}
    destaca = campos.get(R_CLASE_DESTACA)
    pcts = [campos.get(k) for k in (R_CLASE_DESTACA_UE, R_CLASE_DESTACA_PB, R_CLASE_DESTACA_PO)]
    criterio = str(campos.get(R_CLASE_DESTACA_CRITERIO) or "").strip().lower()
    if destaca and all(_num_o_none(v) is not None for v in pcts) and criterio.startswith("los tres"):
        ue, pb, po = (f1(_num_o_none(v)) for v in pcts)
        parrafo(doc, tabla_presenta)
        parrafo(doc, f"La actividad que destaca, por los porcentajes más altos, es {destaca} con {ue}% "
                f"de las unidades económicas*, {pb}% de la producción bruta y {po}% del personal "
                f"ocupado de la industria.")
    elif destaca and all(_num_o_none(v) is not None for v in pcts[:2]) and criterio:
        ue, pb = (f1(_num_o_none(v)) for v in pcts[:2])
        parrafo(doc, f"De {las} {n_letra} {nivel_pl_act} que integran {nombre} destaca {destaca} "
                f"que con {ue}% de las unidades económicas* de toda la industria generó el {pb}% de la "
                "producción.")
    else:
        parrafo(doc, tabla_presenta)
        motivo = (f"falta en la hoja Oraciones del Excel 01 la fila \"{R_CLASE_DESTACA}\" con "
                  "su criterio y sus porcentajes (la escribe la etapa 1, C-A1)")
        pend.append(motivo)
        pendiente(doc, motivo)
    titulo_grafica(doc, f"Importancia de {las} {nivel_pl} que componen {nombre}")
    # Columnas de la hoja: Clase, Denominación, Unidades económicas, Producción
    # bruta, Personal ocupado. Se presentan en el orden de la maqueta (unidades,
    # personal, producción) uniendo código y denominación en una sola columna.
    idx = {h.lower(): j for j, h in enumerate(encab)}
    j_cod = next((j for h, j in idx.items() if h.startswith("clase") or h.startswith("código") or h.startswith("codigo")), 0)
    j_den = next((j for h, j in idx.items() if h.startswith("denominaci")), 1)
    j_ue = next((j for h, j in idx.items() if h.startswith("unidades")), None)
    j_po = next((j for h, j in idx.items() if h.startswith("personal")), None)
    j_pb = next((j for h, j in idx.items() if h.startswith("producci")), None)
    if None in (j_ue, j_po, j_pb):
        avisos.append("Importancia de las clases: la hoja no trae las tres columnas esperadas; "
                      "página omitida")
        return False, avisos, pend
    cuerpo = [(f"{nivel_unidad(f[j_cod]).capitalize()} {f[j_cod]} {f[j_den]}", f[j_ue], f[j_po], f[j_pb])
              for f in datos]
    tabla_word(doc, ("Actividad económica", "Unidades económicas*", "Personal ocupado",
                     "Producción bruta"), cuerpo, (4.0, 1.1, 1.1, 1.1), "lrrr", ENCABEZADO_INSUMOS)
    _fuente_ce(doc)
    png = Path(carpeta_ce) / "graficas" / PNG_IMPORTANCIA
    if png.is_file():
        titulo_grafica(doc, f"Importancia de {las} {nivel_pl} que componen {nombre}")
        foto(doc.add_paragraph(), png, ANCHO_GRAFICA_CE)
        _fuente_ce(doc)
    else:
        avisos.append(f"Importancia de las clases: sin {PNG_IMPORTANCIA} en graficas/ (la gráfica "
                      "de barras la produce la etapa 1, pedido E20); la página lleva solo la tabla")
    nota_pie(doc, NOTA_UNIDAD_ECONOMICA)
    salto_pagina(doc)
    return True, avisos, pend


# ----------------------------------------------------------------------
# Página 97: Clasificadores
# ----------------------------------------------------------------------
# Páginas que la maqueta VF deja sin resolver (decisión del EQUIPO WORD, 5 nov 2026): la p. 20
# solo trae el título y "DENUE" resaltado (la fuente prevista) y la p. 96 solo la lista de lo
# que llevaría. Se copian tal como vienen, en su lugar, para que el documento siga el orden de
# la maqueta; no llevan ninguna cifra y quedan para después, cuando se defina su contenido.
TITULO_P20 = "Unidades económicas en los estados"
NOTA_P20 = "DENUE"
TITULO_P96 = "Comercio exterior"
LINEAS_P96 = ("Gráfica exportaciones.", "Gráficas importaciones.",
              "Gráficas saldo de la balanza comercial.", "Países a los que se exporta.",
              "Países de los que se importa.")


def pagina_sin_resolver_vf(doc, titulo, lineas=(), resaltado=None, pagina=""):
    """Página de la maqueta VF que no tiene datos ni gráfica (pp. 20 y 96): el título, el texto
    resaltado en amarillo como en la maqueta (`resaltado`) y las líneas con sangría, tal cual.
    Cierra la página. Devuelve el aviso para la consola."""
    encabezado(doc, titulo)
    if resaltado:
        r = parrafo(doc, "", align=WD_ALIGN_PARAGRAPH.LEFT).add_run(resaltado)
        r.font.name, r.font.size = "Arial", Pt(12)
        r.font.highlight_color = WD_COLOR_INDEX.YELLOW
    for linea in lineas:
        p = parrafo(doc, linea, align=WD_ALIGN_PARAGRAPH.LEFT, space_after=0)
        p.paragraph_format.left_indent = Cm(1.25)
    salto_pagina(doc)
    return (f"«{titulo}» ({pagina}): copiada de la maqueta tal como viene, sin datos (la maqueta "
            "no la tiene resuelta; queda para después)")


def pagina_clasificadores(doc, wb, IND, IND_C):
    """Párrafo con la lista de unidades y tabla Nivel / Código / Nombre según el
    SCIAN. La columna "Descripción" de la maqueta no está en ninguna base del
    programa y se omite (P-17). Devuelve (escrita, avisos)."""
    avisos = []
    unidades = _unidades(wb)
    rec = rector_desde_validacion(wb) or {}
    if not unidades:
        return False, ["Clasificadores: sin unidades en InsTot; página omitida"]
    encabezado(doc, "Clasificadores")
    resto = [(c, n) for c, n in unidades if not (rec.get("codigo") and c == rec["codigo"])]
    partes = [f"{nivel_unidad(c).capitalize()} {c} {n}" for c, n in resto]
    if len(partes) > 1:
        nivel_pl = plural_nivel(nivel_unidad(unidades[0][0]))
        parrafo(doc, f"{IND_C} se divide en {NUMERO_UNIDADES.get(len(partes), str(len(partes)))} "
                f"{nivel_pl} de actividad económica: {lista_y(partes)}.")
    elif partes:
        parrafo(doc, f"{IND_C} corresponde a {_articulo_nivel(nivel_unidad(resto[0][0]))} {_minuscula(partes[0])}.")
    elif rec.get("codigo") and rec.get("nombre"):
        # una sola unidad, que es a la vez el rector (Cerveza)
        parrafo(doc, f"{IND_C} corresponde a {_articulo_nivel(nivel_unidad(rec['codigo']))} "
                f"{nivel_unidad(rec['codigo'])} {rec['codigo']} "
                f"{rec['nombre']}.")
    titulo_grafica(doc, f"Estructura de {IND} según el SCIAN", None)
    cuerpo = []
    if rec.get("codigo") and rec.get("nombre"):
        cuerpo.append(((rec.get("nivel") or nivel_unidad(rec["codigo"])).capitalize(),
                       rec["codigo"], rec["nombre"]))
    for c, n in unidades:
        if rec.get("codigo") and c == rec["codigo"]:
            continue
        cuerpo.append((nivel_unidad(c).capitalize(), c, n))
    tabla_word(doc, ("Nivel", "Código", "Nombre"), cuerpo, (1.2, 1.0, 5.0), "lcl",
               ENCABEZADO_INSUMOS, negritas=[0] if rec.get("codigo") else ())
    avisos.append("Clasificadores: la maqueta trae una columna \"Descripción\" por clase que no "
                  "está en ninguna base del programa; la tabla va sin ella (prompt 03, P-17)")
    parrafo(doc, FUENTE_SCIAN, 10, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=8)
    return True, avisos
