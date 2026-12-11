#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
word/inicio.py — Módulo del Word (EQUIPO WORD, PLAN_EQUIPO.md sección 3):
páginas de apertura y cierre del documento según la maqueta final de Calzado
(prompts/referencias/MaquetaCalzado26_VF.pdf): "Delimitación" (página 2),
"Importancia de las clases" (página 3) y "Clasificadores" (página 97).
Tarea W-F de la sección 6.3 del plan (22 oct 2026).

Qué lee (nunca calcula):
  - Validacion del Excel MIP: filas "Código rector", "Nombre rector" y "Nivel
    rector" (rector_desde_validacion) y el nombre editorial.
  - InsTot del Excel MIP: títulos de los bloques por unidad ("316211 - Fabricación
    de calzado con corte de piel y cuero"), que son las unidades que integran la
    industria (unidades_instot).
  - Hoja `Importancia_clases` del Excel 01 de Censos (tarea E13, PLAN 5.6):
    participación de cada unidad en unidades económicas, producción bruta y
    personal ocupado del total de la industria.
  - Hoja `Oraciones` del Excel 01: rótulo "Clase que destaca" (todavía no lo
    escribe la etapa 1; mientras, la oración lleva [PENDIENTE]).

El organismo con el que se acordó la delimitación (en Calzado, la CANAICAL) viene de
word/textos_industria.py, copiado de la maqueta de cada industria (P-16, 10 dic 2026); si
la industria no lo trae, la oración va sin él y se avisa.

Qué NO tiene y por eso se omite con aviso (pendientes P-17 y P-18 del prompt 03): la
descripción SCIAN de cada clase y la gráfica de barras de importancia de las
clases (PNG de la etapa 1). Todo texto fijo se copia de la maqueta.
"""

import re
from pathlib import Path

from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX
from docx.shared import Cm, Pt

from word.lectores import *                      # noqa: F401,F403
from word.lectores import _celda_txt
from word.formato import *                       # noqa: F401,F403
from word.censos import *                        # noqa: F401,F403
from word.clases import tabla_word, nivel_unidad, ENCABEZADO_INSUMOS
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
# Página 2: Delimitación
# ----------------------------------------------------------------------
def pagina_delimitacion(doc, wb, IND, IND_C):
    """Encabezado, párrafo de delimitación (con el organismo de la maqueta si lo hay: P-16), niveles
    del SCIAN, oración de sinónimos con el rector y lista de unidades.
    Devuelve (escrita, avisos)."""
    avisos = []
    unidades = _unidades(wb)
    rec = rector_desde_validacion(wb) or {}
    if not unidades and not rec:
        return False, ["Delimitación: sin unidades en InsTot ni rector en Validacion; página omitida"]
    encabezado(doc, "Delimitación")
    # Con quién se acordó la delimitación: texto de la maqueta de cada industria
    # (word/textos_industria.py, campo «acordada_entre»; P-16). Sin él, la oración va sin
    # el organismo y se avisa; nunca se escribe uno que la maqueta no traiga.
    entre = texto_propio(IND, "acordada_entre")
    if entre:
        parrafo(doc, f"La delimitación de {IND} se acordó entre {entre} con base en el Sistema "
                "de Clasificación Industrial de América del Norte (SCIAN).")
    else:
        parrafo(doc, f"La delimitación de {IND} se hizo con base en el Sistema de Clasificación "
                "Industrial de América del Norte (SCIAN).")
        avisos.append("Delimitación: la maqueta nombra el organismo con el que se acordó la "
                      "delimitación (en Calzado, la CANAICAL); word/textos_industria.py no lo "
                      "trae para esta industria y la oración va sin él (prompt 03, P-16)")
    parrafo(doc, NIVELES_SCIAN_TEXTO)
    for linea in NIVELES_SCIAN_LISTA:
        vineta(doc, linea)
    if rec.get("codigo") and rec.get("nombre"):
        nivel = (rec.get("nivel") or nivel_unidad(rec["codigo"])).capitalize()
        parrafo(doc, f"Para referirse a esta actividad se utilizarán indistintamente los "
                f"términos {_termino(IND)} y {nivel} {rec['codigo']}: {rec['nombre']}, los cuales se "
                "consideran sinónimos. Esta industria está integrada por:")
        vineta(doc, f"{nivel} {rec['codigo']} {_minuscula(rec['nombre'])}")
    else:
        parrafo(doc, f"Para referirse a esta actividad se utilizará el término {_termino(IND)}. "
                "Esta industria está integrada por:")
        avisos.append("Delimitación: Validacion no trae código rector (industria con varias "
                      "unidades sin rector en el catálogo, 9.42); la oración de sinónimos va "
                      "sin él")
    for cod, nombre in unidades:
        if rec.get("codigo") and cod == rec["codigo"]:
            continue
        vineta(doc, f"{nivel_unidad(cod)} {cod} {_minuscula(nombre)}")
    salto_pagina(doc)
    return True, avisos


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
    """Página 3 de la maqueta. Oración "La actividad que destaca…" solo si la
    hoja Oraciones trae el rótulo "Clase que destaca" (pedido a la etapa 1);
    tabla del Word con la hoja Importancia_clases; PNG de barras si la etapa 1
    lo dejó en graficas/; fuente y nota de unidad económica.
    Devuelve (escrita, avisos, pendientes)."""
    avisos, pend = [], []
    lectura = leer_importancia_clases(carpeta_ce)
    if lectura is None:
        return False, ["Importancia de las clases: el Excel 01 no trae la hoja "
                       "Importancia_clases (industria de una sola unidad, o E13 pendiente); "
                       "página omitida"], pend
    titulo, encab, datos, nota = lectura
    if len(datos) < 2:
        return False, ["Importancia de las clases: la hoja trae una sola unidad; página omitida"], pend
    nivel_pl = nivel_unidad(datos[0][0]) + "s" if datos[0][0] else "unidades"
    encabezado(doc, "Importancia de las clases")
    parrafo(doc, f"La siguiente tabla presenta las participaciones porcentuales de las "
            f"{NUMERO_UNIDADES.get(len(datos), str(len(datos)))} {nivel_pl} de actividad que "
            f"conforman {IND}.")
    campos, _motivo = oraciones_ce(carpeta_ce) if carpeta_ce else (None, "sin carpeta")
    campos = campos or {}
    destaca = campos.get(R_CLASE_DESTACA)
    pcts = [campos.get(k) for k in (R_CLASE_DESTACA_UE, R_CLASE_DESTACA_PB, R_CLASE_DESTACA_PO)]
    if destaca and all(_num_o_none(v) is not None for v in pcts):
        ue, pb, po = (f1(_num_o_none(v)) for v in pcts)
        criterio = str(campos.get(R_CLASE_DESTACA_CRITERIO) or "").strip().lower()
        por = ("por los porcentajes más altos" if criterio.startswith("los tres")
               else "por su producción bruta")
        parrafo(doc, f"La actividad que destaca, {por}, es {destaca} con {ue}% de las "
                f"unidades económicas*, {pb}% de la producción bruta y {po}% del personal "
                f"ocupado de la industria.")
    else:
        motivo = (f"falta en la hoja Oraciones del Excel 01 la fila \"{R_CLASE_DESTACA}\" con "
                  "sus tres porcentajes (la escribe la etapa 1, C-A1)")
        pend.append(motivo)
        pendiente(doc, motivo)
    titulo_grafica(doc, f"Importancia de las {nivel_pl} que componen {IND}")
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
        titulo_grafica(doc, f"Importancia de las {nivel_pl} que componen {IND}")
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
    partes = [f"{nivel_unidad(c).capitalize()} {c} {n}" for c, n in unidades
              if not (rec.get("codigo") and c == rec["codigo"])]
    if len(partes) > 1:
        nivel_pl = nivel_unidad(unidades[0][0]) + "s"
        parrafo(doc, f"{IND_C} se divide en {NUMERO_UNIDADES.get(len(partes), str(len(partes)))} "
                f"{nivel_pl} de actividad económica: {lista_y(partes)}.")
    elif partes:
        parrafo(doc, f"{IND_C} corresponde a la {_minuscula(partes[0])}.")
    elif rec.get("codigo") and rec.get("nombre"):
        # una sola unidad, que es a la vez el rector (Cerveza)
        parrafo(doc, f"{IND_C} corresponde a la {nivel_unidad(rec['codigo'])} {rec['codigo']} "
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
