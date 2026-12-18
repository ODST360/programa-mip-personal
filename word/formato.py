#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
word/formato.py — Módulo del Word (EQUIPO WORD, PLAN_EQUIPO.md sección 3):
estilo del documento, párrafos, recuadros, imágenes y el mapa de
encadenamientos que dibuja el Word.

Se separó de reporte_mip.py el 22 oct 2026 (tarea W-A, sección 6.3 del plan).
Solo presentación: no calcula nada (contrato del 28 sep 2026).

Contenido, en el mismo orden que tenía en reporte_mip.py:
  - elección de la tipografía de matplotlib (Arial o Liberation Sans);
  - mapa de encadenamientos (chart_mapa y sus constantes);
  - estilo del Word (estilo_base, parrafo, encabezado, recuadro,
    titulo_grafica, fuente, nota_pie, pendiente, salto_pagina);
  - PNG de graficas/: nombres fijos (IMAGENES_EXCEL), redibujo temporal con
    motores/ si faltan, huella y borrado al terminar, foto().
"""

import re
import shutil
import sys
from pathlib import Path

# Mensajes de consola (consola.py, archivo COMPARTIDO en la raíz, un nivel arriba de word/).
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import consola as con  # noqa: E402

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib import font_manager
from matplotlib.patches import FancyBboxPatch, FancyArrowPatch

from openpyxl import load_workbook

from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# Constantes, utilidades y lectores del Excel MIP (mismo paquete del Word).
from word.lectores import *  # noqa: F401,F403,E402

def elegir_fuente():
    nombres = {f.name for f in font_manager.fontManager.ttflist}
    if "Arial" in nombres:
        return "Arial", False
    return "Liberation Sans", True


FUENTE_MPL, FUENTE_SUSTITUTA = elegir_fuente()
plt.rcParams["font.family"] = FUENTE_MPL

# ----------------------------------------------------------------------
# Mapa de encadenamientos (sección 1 del Word). Esquema de tres columnas
# como el de la maqueta: proveedores (InsTot) → actividad principal →
# clientes (Clientes) más Consumo privado y Exportaciones (Demandas, D).
# Todo sale de las mismas filas y porcentajes que las demás páginas del
# Word; no se calcula ni se estima nada. Lo dibuja siempre este programa,
# no viene de graficas/ (petición de la tutora, 15 sep 2026; PLAN_EQUIPO.md
# sección 8 y prompt 03, P-10).
# ----------------------------------------------------------------------
LAVANDA = "#F3EEF8"        # fondo del resumen de cifras de la actividad
LAVANDA_BORDE = "#C9B8DB"  # borde de los recuadros
TINTA = "#222222"          # texto de los recuadros
# El mapa se exporta al ancho de texto del documento (carta 8.5" con márgenes de
# 0.5" = 7.5" = 19.05 cm) y a 300 ppp, sin margen blanco alrededor: el contenido
# llega a los bordes de la imagen. Como la figura se dibuja en pulgadas reales y
# se inserta a ese mismo ancho, cada tamaño en puntos es el que se imprime.
MAPA_ANCHO = 7.5           # pulgadas: ancho de texto del Word (19.05 cm)
MAPA_DPI = 300             # puntos por pulgada de la imagen del mapa
PT_HDR_MAPA = 12           # encabezados de columna
PT_FILA_MAPA = 10          # nombres de actividades y cifras
PT_SUB_MAPA = 9            # subtítulos de bloque ("De cada 100 pesos…")
PT_NOTA_MAPA = 8           # nota al pie
MAPA_ALTO_MAX = 5.2        # pulgadas: tope para que la sección 1 quepa en su página


def _texto_en_caja(ax, fig, texto, ancho_in, alto_in, pt_max=7.5, pt_min=6.0):
    """Renglones y tamaño de letra con los que un texto cabe en una caja de
    ancho_in × alto_in pulgadas. Prueba de pt_max a pt_min, de medio punto
    en medio punto, midiendo el texto ya dibujado (no a ojo). Si ni con la
    letra mínima cabe, recorta el último renglón con puntos suspensivos: el
    nombre completo está en las tablas de proveedores y clientes. Un salto
    de línea en el texto se respeta como renglón aparte."""
    renderer = fig.canvas.get_renderer()

    def medir(lineas, pt):
        t = ax.text(0, 0, "\n".join(lineas), fontsize=pt, linespacing=1.15)
        bb = t.get_window_extent(renderer)
        t.remove()
        return bb.width / fig.dpi, bb.height / fig.dpi

    pt = pt_max
    chars = 8
    while pt >= pt_min - 1e-9:
        chars = max(8, int(ancho_in * 72 / (pt * 0.55)))
        for _ in range(5):
            lineas = [ren for parte in str(texto).split("\n")
                      for ren in wrap(parte, chars)]
            w, h = medir(lineas, pt)
            if w > ancho_in:
                chars = max(8, int(chars * 0.92))
                continue
            if h <= alto_in:
                return lineas, pt
            break
        pt -= 0.5
    pt = pt_min
    n_max = max(1, int(alto_in * 72 // (pt * 1.15)))
    lineas = [ren for parte in str(texto).split("\n")
              for ren in wrap(parte, chars)][:n_max]
    lineas[-1] = lineas[-1][:max(chars - 4, 1)].rstrip() + "..."
    return lineas, pt


def _alto_texto(fig, t):
    """Alto en pulgadas de un texto ya dibujado."""
    return t.get_window_extent(fig.canvas.get_renderer()).height / fig.dpi


def chart_mapa(path, proveedores, actividad, clientes, demanda_final, resumen,
               destino=None, cierres=None):
    """Mapa de encadenamientos de la industria (sección 1).
    proveedores: [(codigo, denominacion, pct)] de InsTot, Top 10 sin Resto.
    actividad: (titulo, [unidades SCIAN "codigo - nombre"], nivel).
    clientes: [(codigo, denominacion, pct)] de Clientes, Top 10 sin Resto.
    demanda_final: [(etiqueta, pct)] del bloque D de Demandas, o [] si falta.
    resumen: [(etiqueta, texto)] con las cifras del Excel; puede venir vacío.
    destino: (demanda_intermedia, demanda_final) del bloque B de Demandas, en
    porcentaje de la producción, o None si no está en el Excel.
    cierres: {"prov": (resto, total), "cli": (resto, total), "df": total} con
    las filas "Mapa: resto desde el séptimo" y "Mapa: total" de InsTot y de
    Clientes y la columna "Total" del bloque D de Demandas, que escribe la etapa
    1 (PLAN_EQUIPO.md 5.4, tarea E1). Lo que venga en None no se dibuja: ni la
    fila Resto ni la línea Total se sustituyen con una suma propia.

    CADA BLOQUE CIERRA EN 100 (dueño del repo, 25 sep 2026). Antes el mapa
    listaba el Top 10 y se callaba el resto: el lector veía diez cifras que
    sumaban entre 62 y 88 según la industria y no sabía qué faltaba. Ahora cada
    bloque muestra su fila "Resto de las actividades" y se cierra con una línea
    "Total".

    Los tres bloques tienen bases distintas y cada uno la dice con sus propias
    palabras, debajo de su encabezado ("de cada 100 pesos de insumos"…): los
    porcentajes de un bloque no se comparan con los de otro, y así lo advierte
    la nota al pie. Las columnas laterales reparten el alto disponible entre sus
    filas y la letra se ajusta para que cada nombre quepa sin encimarse (regla
    de calidad visual del prompt 03)."""
    # El mapa muestra hasta MAX_FILAS por bloque. Con la letra de 10 pt que pide el
    # documento impreso y la media página que le toca a la sección 1, más filas
    # obligarían a recortar los nombres del SCIAN, que son larguísimos: se prefiere
    # menos filas y nombres enteros. Lo que no se muestra va en la fila "Resto de
    # las actividades" con la cifra "Mapa: resto desde el séptimo" que escribe la
    # etapa 1 (100 menos los seis primeros), así que el bloque sigue cerrando en
    # 100; las tablas de las secciones 2 y 8 siguen trayendo la lista de diez.
    # Debe coincidir con los seis primeros que usa la etapa 1 para esa cifra.
    MAX_FILAS = 6
    cierres = cierres or {}
    resto_prov, total_prov = cierres.get("prov", (None, None))
    resto_cli, total_cli = cierres.get("cli", (None, None))
    total_df = cierres.get("df")

    def con_resto(filas, resto):
        visibles = list(filas[:MAX_FILAS])
        if resto is None:
            return visibles
        return visibles + [("", "Resto de las actividades", resto)]

    proveedores = con_resto(proveedores, resto_prov)
    clientes = con_resto(clientes, resto_cli)
    titulo_act, unidades, nivel = actividad
    n_p, n_c = len(proveedores), len(clientes)
    W = MAPA_ANCHO
    # Columnas laterales anchas, central angosta y flechas pegadas a las columnas.
    W_LADO, GAP = 2.76, 0.13
    W_CEN = W - 2 * W_LADO - 2 * GAP
    X_IZQ, X_CEN, X_DER = 0.0, W_LADO + GAP, W_LADO + GAP + W_CEN + GAP
    H_HDR, H_CAP, H_DF, SEP, MARGEN, RH = 0.46, 0.22, 0.30, 0.10, 0.0, 0.42
    H_HDR_DF = 0.30                     # encabezado del bloque de demanda final
    H_TOT, H_NOTA = 0.24, 0.24          # línea "Total 100%" y nota al pie
    extra_der = ((SEP + H_HDR_DF + H_CAP + len(demanda_final) * H_DF + H_TOT)
                 if demanda_final else 0.0)
    fijo = 2 * MARGEN + H_HDR + H_CAP + H_TOT + H_NOTA
    cuerpo = min(max(n_p * RH + H_TOT, n_c * RH + extra_der), MAPA_ALTO_MAX - fijo)
    H = fijo + cuerpo
    rh_izq = (cuerpo - H_TOT) / n_p
    rh_der = (cuerpo - extra_der) / n_c
    y_top = H - MARGEN                  # borde superior de los encabezados
    y_cuerpo = y_top - H_HDR - H_CAP    # borde superior de las filas
    y_piso = y_cuerpo - cuerpo          # borde inferior de las columnas

    # El eje ocupa toda la figura y sus unidades son pulgadas: así cada
    # tamaño de letra en puntos es el que se verá en el Word (ancho 7.0").
    fig = plt.figure(figsize=(W, H), dpi=MAPA_DPI)
    ax = fig.add_axes([0, 0, 1, 1])
    ax.set_xlim(0, W)
    ax.set_ylim(0, H)
    ax.axis("off")

    def caja(x, y, w, h, relleno, borde, r=0.05, z=1):
        ax.add_patch(FancyBboxPatch(
            (x, y), w, h, boxstyle=f"round,pad=0,rounding_size={r}",
            facecolor=relleno, edgecolor=borde, lw=0.6, zorder=z))

    def cabe(texto, ancho, pt):
        """El mayor tamaño (hasta pt) con el que el texto cabe en ese ancho."""
        t = ax.text(0, 0, texto, fontsize=pt)
        w_txt = t.get_window_extent(fig.canvas.get_renderer()).width / fig.dpi
        t.remove()
        return pt if w_txt <= ancho else max(6.0, pt * ancho / w_txt)

    def encabezado_col(x, w, y_sup, alto, texto, base, subtitulo, relleno, color_txt):
        """Encabezado de un bloque: el nombre en negrita y, si se da `base`,
        debajo y dentro del mismo recuadro, qué parte de la producción es ese
        bloque; fuera del recuadro, el subtítulo dice de qué son los
        porcentajes de sus filas."""
        caja(x, y_sup - alto, w, alto, relleno, relleno)
        if base:
            ax.text(x + w / 2, y_sup - alto * 0.36, texto, ha="center", va="center",
                    fontsize=cabe(texto, w - 0.12, PT_HDR_MAPA), fontweight="bold",
                    color=color_txt, zorder=3)
            ax.text(x + w / 2, y_sup - alto * 0.76, base, ha="center", va="center",
                    fontsize=cabe(base, w - 0.12, PT_SUB_MAPA - 0.5), color=color_txt, zorder=3)
        else:
            ax.text(x + w / 2, y_sup - alto / 2, texto, ha="center", va="center",
                    fontsize=cabe(texto, w - 0.12, PT_HDR_MAPA), fontweight="bold",
                    color=color_txt, zorder=3)
        if subtitulo:
            ax.text(x + w / 2, y_sup - alto - H_CAP / 2, subtitulo, ha="center",
                    va="center", fontsize=cabe(subtitulo, w - 0.06, PT_SUB_MAPA),
                    color="#444444", zorder=3)

    def total(x, w, y_sup, valor, color=MORADO):
        """Línea de cierre de un bloque con el total que escribe la etapa 1 (la
        suma de lo que se muestra, PLAN_EQUIPO.md 5.4): si por lo que fuera no
        diera 100.0, se vería aquí en vez de quedar oculto. Sin valor no se
        dibuja: el Word no la suma."""
        if valor is None:
            return
        ax.plot([x + 0.06, x + w - 0.06], [y_sup - 0.02, y_sup - 0.02],
                color=color, lw=0.7, zorder=3)
        ax.text(x + 0.10, y_sup - H_TOT / 2 - 0.02, "Total", ha="left", va="center",
                fontsize=PT_FILA_MAPA, fontweight="bold", color=color, zorder=3)
        ax.text(x + w - 0.10, y_sup - H_TOT / 2 - 0.02, f"{f1(valor)}%", ha="right",
                va="center", fontsize=PT_FILA_MAPA, fontweight="bold", color=color, zorder=3)

    def fila(x, w, y_sup, alto, cod, den, pct, relleno=MORADO, color_txt="white"):
        """Una fila lateral: recuadro, nombre con su código y el porcentaje en
        una burbuja del color del bloque (morado clientes y proveedores, rosa
        demanda final)."""
        pad = 0.025
        caja(x + pad, y_sup - alto + pad, w - 2 * pad, alto - 2 * pad,
             "white", LAVANDA_BORDE)
        b_w, b_h = 0.56, min(0.24, alto - 0.10)
        bx = x + w - pad - 0.05 - b_w
        caja(bx, y_sup - alto / 2 - b_h / 2, b_w, b_h, relleno, relleno,
             r=0.06, z=2)
        ax.text(bx + b_w / 2, y_sup - alto / 2, f"{f1(pct)}%", ha="center",
                va="center", fontsize=PT_FILA_MAPA, fontweight="bold", color=color_txt,
                zorder=3)
        x_txt = x + pad + 0.07
        lineas, pt = _texto_en_caja(ax, fig, f"{cod}  {den}" if cod else den,
                                    bx - 0.06 - x_txt, alto - 2 * pad - 0.01,
                                    pt_max=PT_FILA_MAPA, pt_min=PT_FILA_MAPA - 2)
        ax.text(x_txt, y_sup - alto / 2, "\n".join(lineas), ha="left",
                va="center", fontsize=pt, linespacing=1.15, color=TINTA,
                zorder=3)

    # ---- Columna izquierda: proveedores (InsTot)
    encabezado_col(X_IZQ, W_LADO, y_top, H_HDR, "PROVEEDORES", None,
                   "De cada 100 pesos de insumos", MORADO, "white")
    for i, (cod, den, pct) in enumerate(proveedores):
        es_resto = not cod and str(den).startswith("Resto")
        fila(X_IZQ, W_LADO, y_cuerpo - i * rh_izq, rh_izq, cod, den, pct,
             GRIS_BARRA if es_resto else MORADO, TINTA if es_resto else "white")
    total(X_IZQ, W_LADO, y_cuerpo - n_p * rh_izq, total_prov)

    # ---- Columna derecha, bloque 1: clientes (Clientes; % de la demanda intermedia)
    di, df = destino if destino else (None, None)
    encabezado_col(X_DER, W_LADO, y_top, H_HDR, "CLIENTES",
                   (f"Demanda intermedia: {f1(di)}% de la producción"
                    if di is not None else None),
                   "De cada 100 pesos de ventas intermedias", MORADO, "white")
    for i, (cod, den, pct) in enumerate(clientes):
        es_resto = not cod and str(den).startswith("Resto")
        fila(X_DER, W_LADO, y_cuerpo - i * rh_der, rh_der, cod, den, pct,
             GRIS_BARRA if es_resto else MORADO, TINTA if es_resto else "white")
    total(X_DER, W_LADO, y_cuerpo - n_c * rh_der, total_cli)

    # ---- Columna derecha, bloque 2: demanda final (Demandas D; % de la demanda final)
    if demanda_final:
        y = y_cuerpo - n_c * rh_der - H_TOT - SEP
        encabezado_col(X_DER, W_LADO, y, H_HDR_DF, "DEMANDA FINAL",
                       f"{f1(df)}% de la producción" if df is not None else None,
                       "De cada 100 pesos de demanda final", ROSA, TINTA)
        y -= H_HDR_DF + H_CAP
        for j, (etq, pct) in enumerate(demanda_final):
            fila(X_DER, W_LADO, y - j * H_DF, H_DF, "", etq, pct, ROSA, TINTA)
        total(X_DER, W_LADO, y - len(demanda_final) * H_DF, total_df)

    # ---- Columna central: la actividad, sus unidades SCIAN y su resumen
    if len(unidades) > 1:
        sub_cen = f"Unidades SCIAN ({nivel.split()[0]})"
    elif unidades:
        sub_cen = f"Unidad SCIAN ({nivel.split()[0]})"
    else:
        sub_cen = ""
    encabezado_col(X_CEN, W_CEN, y_top, H_HDR, "ACTIVIDAD PRINCIPAL", None,
                   sub_cen, GRIS_HDR, TINTA)
    caja(X_CEN + 0.025, y_piso + 0.025, W_CEN - 0.05, cuerpo - 0.05,
         "white", LAVANDA_BORDE)
    x_c, ancho_c = X_CEN + 0.09, W_CEN - 0.18
    # El contenido del centro (nombre, unidades SCIAN y resumen) se mide primero
    # y se centra verticalmente en el recuadro, sin repartir el hueco sobrante.
    lineas, pt = _texto_en_caja(ax, fig, titulo_act, ancho_c, 0.9,
                                pt_max=PT_FILA_MAPA + 1, pt_min=PT_FILA_MAPA - 1.5)
    alto_titulo = len(lineas) * pt * 1.15 / 72
    pt_u = PT_FILA_MAPA - 1
    lineas_u = [_texto_en_caja(ax, fig, u, ancho_c, 0.6, pt_max=pt_u, pt_min=pt_u - 1.5)
                for u in unidades]
    SEP_U = 0.05                        # aire entre una rama SCIAN y la siguiente
    alto_unidades = sum(len(l) * p_ * 1.15 / 72 + SEP_U for l, p_ in lineas_u)
    alto_contenido = alto_titulo + (0.16 + alto_unidades if unidades else 0)
    y = y_cuerpo - max(0.10, (cuerpo - alto_contenido) / 2)
    t = ax.text(X_CEN + W_CEN / 2, y, "\n".join(lineas), ha="center", va="top",
                fontsize=pt, fontweight="bold", linespacing=1.15, color=MORADO,
                zorder=3)
    y -= _alto_texto(fig, t) + 0.16

    # resumen de cifras, anclado al fondo del recuadro central
    y_res_top = y_piso + 0.06
    if resumen:
        partes = []
        for etq, val in resumen:
            lin, pt_v = _texto_en_caja(ax, fig, val, ancho_c - 0.10, 0.7,
                                       pt_max=PT_FILA_MAPA - 1, pt_min=PT_FILA_MAPA - 2.5)
            partes.append((etq, lin, pt_v))
        h_res = 0.12 + sum(0.17 + len(lin) * pt_v * 1.15 / 72 + 0.06
                           for _e, lin, pt_v in partes)
        y_res_top = y_piso + 0.06 + h_res
        caja(X_CEN + 0.06, y_piso + 0.06, W_CEN - 0.12, h_res, LAVANDA,
             LAVANDA, r=0.04, z=2)
        yy = y_res_top - 0.06
        for etq, lin, pt_v in partes:
            ax.text(x_c + 0.02, yy, etq, ha="left", va="top", fontsize=PT_FILA_MAPA - 1,
                    fontweight="bold", color=MORADO, zorder=3)
            yy -= 0.17
            ax.text(x_c + 0.02, yy, "\n".join(lin), ha="left", va="top",
                    fontsize=pt_v, linespacing=1.15, color=TINTA, zorder=3)
            yy -= len(lin) * pt_v * 1.15 / 72 + 0.06

    # unidades SCIAN, una debajo de otra y juntas: el hueco sobrante no se reparte
    for lin, pt_lin in lineas_u:
        t = ax.text(x_c, y, "\n".join(lin), ha="left", va="top", fontsize=pt_lin,
                    linespacing=1.15, color=TINTA, zorder=3)
        y -= _alto_texto(fig, t) + SEP_U

    # ---- Flechas: proveedores → actividad → clientes y demanda final
    y_mid = y_cuerpo - cuerpo / 2
    for x0, x1 in [(X_IZQ + W_LADO + 0.02, X_CEN - 0.02),
                   (X_CEN + W_CEN + 0.02, X_DER - 0.02)]:
        ax.add_patch(FancyArrowPatch(
            (x0, y_mid), (x1, y_mid), color=MORADO, lw=0, zorder=2,
            arrowstyle="simple,tail_width=0.45,head_width=1.1,head_length=0.6",
            mutation_scale=18))

    # ---- Nota al pie: cada bloque cierra en 100 sobre SU base
    ax.text(W / 2, MARGEN + H_NOTA / 2,
            "Cada bloque suma 100% sobre su propia base: los porcentajes de un "
            "bloque no se comparan con los de otro.",
            ha="center", va="center", fontsize=PT_NOTA_MAPA, color="#595959", zorder=3)

    fig.savefig(path, dpi=MAPA_DPI, facecolor="white")
    plt.close(fig)

# ----------------------------------------------------------------------
# Word — estructura de la maqueta (PLAN_EQUIPO.md, 6)
# ----------------------------------------------------------------------
def estilo_base(doc, titulo):
    """Formato base de todo el documento (encuadre profesional, 24 sep 2026):
    Arial 12, interlineado sencillo como la maqueta (la plantilla de
    python-docx trae 1.15 y 10 pt entre párrafos, con lo que la primera
    página se pasaba en algunas industrias), 8 pt entre párrafos, español de
    México (si no, Word subraya todo como si fuera inglés) y control de líneas
    viudas y huérfanas. Las propiedades del archivo (título, autor) también se
    fijan aquí: si no, el autor queda como "python-docx"."""
    st = doc.styles["Normal"]
    st.font.name = "Arial"
    st.font.size = Pt(12)
    rpr = st.element.get_or_add_rPr()
    rpr.rFonts.set(qn("w:eastAsia"), "Arial")
    lang = rpr.find(qn("w:lang"))
    if lang is None:
        lang = OxmlElement("w:lang")
        rpr.append(lang)
    lang.set(qn("w:val"), "es-MX")
    pf = st.paragraph_format
    pf.line_spacing = 1.0
    pf.space_before = Pt(0)
    pf.space_after = Pt(8)
    pf.widow_control = True
    cp = doc.core_properties
    cp.title = titulo
    cp.subject = ("Encadenamientos productivos y generación de valor (MIP 2018) y "
                  "características de las unidades económicas (Censos Económicos 2024)")
    cp.author = "Programa MIP"
    cp.last_modified_by = "Programa MIP"
    cp.language = "es-MX"
    cp.comments = "Generado por reporte_mip.py a partir del Excel MIP de la industria."


def contraer(texto):
    """Contracciones del español: «de el» → «del» y «a el» → «al». Hacen falta cuando el nombre
    editorial o el nivel SCIAN es masculino («el autotransporte de carga», «el subsector 313»)
    y la oración de la maqueta lo antecede con «de» o «a». No cambia cifras ni palabras; el
    artículo con mayúscula de un nombre propio («de El Salvador») no se toca."""
    texto = re.sub(r"\b([Dd])e el\b", r"\1el", texto)
    return re.sub(r"\b([Aa]) el\b", r"\1l", texto)


def parrafo(doc, texto, pt=12, bold=False, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
            space_after=8, color=None):
    """Párrafo Arial. Cualquier tramo entre corchetes ([PENDIENTE: ...]) se
    resalta en amarillo: son huecos que alguien tiene que llenar, y así no
    pasan desapercibidos."""
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_after = Pt(space_after)
    if getattr(doc, "_salto_pendiente", False):
        # el salto de página es propiedad del primer párrafo de la sección
        # (ver salto_pagina), no un carácter suelto al final de la anterior
        p.paragraph_format.page_break_before = True
        doc._salto_pendiente = False
    for trozo in re.split(r"(\[[^\]]+\])", contraer(texto)):
        if not trozo:
            continue
        r = p.add_run(trozo)
        r.font.name = "Arial"
        r.font.size = Pt(pt)
        r.bold = bold
        if color:
            r.font.color.rgb = RGBColor.from_string(color)
        if trozo.startswith("[") and trozo.endswith("]"):
            r.font.highlight_color = WD_COLOR_INDEX.YELLOW
    return p


def encabezado(doc, texto):
    p = parrafo(doc, texto, 14, bold=True, align=WD_ALIGN_PARAGRAPH.LEFT,
                space_after=10)
    p.paragraph_format.keep_with_next = True   # nunca queda solo al pie de página
    return p


def _borde_celda(celda, color, sz="8"):
    """Borde fino del mismo color en los cuatro lados de la celda."""
    tcPr = celda._tc.get_or_add_tcPr()
    borders = OxmlElement("w:tcBorders")
    for lado in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{lado}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), sz)             # octavos de punto: 8 = 1 pt
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), color)
        borders.append(el)
    tcPr.append(borders)


def _sombrear_celda(celda, relleno):
    tcPr = celda._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), relleno)
    tcPr.append(shd)


def _margenes_celda(celda, arriba=100, lados=180):
    """Aire entre el borde y el texto, en veinteavos de punto (100 = 5 pt)."""
    tcPr = celda._tc.get_or_add_tcPr()
    mar = OxmlElement("w:tcMar")
    for lado, valor in (("top", arriba), ("bottom", arriba), ("left", lados), ("right", lados)):
        el = OxmlElement(f"w:{lado}")
        el.set(qn("w:w"), str(valor))
        el.set(qn("w:type"), "dxa")
        mar.append(el)
    tcPr.append(mar)


def recuadro(doc, lineas, relleno=None, borde=None, ancho=7.5):
    """Callout: las líneas van centradas y en negrita dentro de un recuadro
    sombreado con borde fino, con los mismos colores lavanda del mapa. Se hace
    con una tabla de una sola celda porque todos los visores (Word, LibreOffice,
    vista previa del sistema) la dibujan igual; los bordes de párrafo no. Ocupa
    todo el ancho de texto del documento (7.5"), de margen a margen.
    Devuelve la tabla."""
    relleno = (relleno or LAVANDA).lstrip("#")
    borde = (borde or LAVANDA_BORDE).lstrip("#")
    t = doc.add_table(rows=1, cols=1)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    celda = t.rows[0].cells[0]
    celda.width = Inches(ancho)
    t.columns[0].width = Inches(ancho)
    _sombrear_celda(celda, relleno)
    _borde_celda(celda, borde)
    _margenes_celda(celda)
    for k, texto in enumerate(lineas):
        p = celda.paragraphs[0] if k == 0 else celda.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(6 if k < len(lineas) - 1 else 0)   # aire entre fórmulas
        p.paragraph_format.space_before = Pt(0)
        r = p.add_run(texto)
        r.font.name = "Arial"
        r.font.size = Pt(12)
        r.bold = True
    # aire debajo del recuadro antes del siguiente párrafo (una tabla no lleva
    # espacio posterior propio)
    sep = doc.add_paragraph()
    sep.paragraph_format.space_after = Pt(0)
    sep.paragraph_format.space_before = Pt(0)
    sep.paragraph_format.line_spacing = Pt(8)
    return t


def titulo_grafica(doc, titulo, unidades="Porcentaje"):
    """Título y línea de unidades de una gráfica, pegados a ella: si no
    cupieran al pie de la página se irían con la imagen a la siguiente."""
    # sin línea de unidades el título quedaría pegado a la imagen: se le da aire
    p = parrafo(doc, titulo, 12, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER,
                space_after=0 if unidades else 8)
    p.paragraph_format.keep_with_next = True
    if unidades:
        # entre paréntesis, como la maqueta VF de 2026 y las revisadas del 9 dic 2026
        # («(Porcentaje)», «(Pesos a precios de 2018)»); ModeloMaqueta_2 (sep 2026) no los usaba
        if not (unidades.startswith("(") and unidades.endswith(")")):
            unidades = f"({unidades})"
        p = parrafo(doc, unidades, 12, align=WD_ALIGN_PARAGRAPH.CENTER,
                    space_after=4)
        p.paragraph_format.keep_with_next = True


def fuente(doc):
    parrafo(doc, FUENTE_PIE, 10, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=8)


def nota_pie(doc, texto):
    parrafo(doc, texto, 10, space_after=4)


def pendiente(doc, motivo):
    parrafo(doc, f"[PENDIENTE: {motivo}]", 12, align=WD_ALIGN_PARAGRAPH.CENTER,
            space_after=8)


def salto_pagina(doc):
    """Cierra la sección: el siguiente párrafo que se escriba empezará en una
    página nueva (propiedad "salto de página anterior" de ese párrafo). Antes
    se metía un carácter de salto al final de la sección y, si esa página ya
    iba llena, Word dejaba una hoja casi en blanco entre sección y sección."""
    doc._salto_pendiente = True


# PLAN_EQUIPO.md 5.3: nombre fijo del PNG que deja el EQUIPO EXCEL en la
# carpeta graficas/ junto al Excel MIP. Si existe, el Word lo inserta tal
# cual; si no, la página lleva un marcador [PENDIENTE] (sin dibujo propio).
IMAGENES_EXCEL = {
    "instot": "proveedores.png",
    "origen": "origen.png",
    "origen_comp": "origen_comparativo.png",
    "vbp_ins": "vbp_insumos.png",
    "vbp_vab": "vbp_vab.png",
    "dem_a": "demanda_intermedia_final.png",
    "dem_b": "demanda_final_componentes.png",
    "clientes": "clientes.png",
}


# ----------------------------------------------------------------------
# PNG temporales: redibujar si faltan y borrar al terminar (20 oct 2026)
# ----------------------------------------------------------------------
def _motores_png():
    """Los módulos de dibujo de motores/ (EQUIPO EXCEL): graficas_png,
    comparativos y graficas_ce. Se importan solo cuando hacen falta y desde
    la carpeta del programa. Devuelve (módulos o None, motivo)."""
    carpeta = Path(__file__).resolve().parent.parent / "motores"   # raíz del programa
    if not carpeta.is_dir():
        return None, "no está la carpeta motores/ junto a reporte_mip.py"
    if str(carpeta) not in sys.path:
        sys.path.insert(0, str(carpeta))
    try:
        import graficas_png, comparativos, graficas_ce     # noqa: E401
    except Exception as e:
        return None, f"no se pudieron cargar los módulos de gráficas de motores/ ({e})"
    return (graficas_png, comparativos, graficas_ce), None


def huella_png(carpeta):
    """(n, huella) de una carpeta de PNG: SHA-256 de los nombres y el contenido
    de todos los PNG, en orden de nombre. Es la firma con la que se puede
    comprobar que dos corridas dibujaron exactamente lo mismo."""
    import hashlib
    h = hashlib.sha256()
    archivos = sorted(Path(carpeta).glob("*.png")) if Path(carpeta).is_dir() else []
    for f in archivos:
        h.update(f.name.encode("utf-8"))
        h.update(f.read_bytes())
    return len(archivos), h.hexdigest()[:16]


def png_temporales_mip(xls, wb):
    """Si junto al Excel MIP no hay carpeta graficas/, la vuelve a dibujar con las
    funciones del paso 1: los siete PNG de graficas_png.exportar_graficas y el
    comparativo de comparativos.png_origen_comparativo con el bloque A leído de
    la hoja Comparativos (parse_comparativos). Devuelve una lista de avisos; vacía
    si no hizo falta o si todo se dibujó."""
    carpeta = xls.parent / "graficas"
    if carpeta.is_dir() or graficas_compartidas(xls):
        return []
    mods, motivo = _motores_png()
    if mods is None:
        return [f"graficas/ del MIP no existe y no se pudo redibujar: {motivo}"]
    png, comp, _ce = mods
    avisos = []
    try:
        _desc, av = png.exportar_graficas(wb, xls.parent)
        avisos += [f"redibujo MIP: {a}" for a in av]
        if "Comparativos" in wb.sheetnames:
            bloque_a = parse_comparativos(wb["Comparativos"]).get("A") or []
            _ruta, av_a = comp.png_origen_comparativo([(c, n, i) for c, n, i, _ in bloque_a],
                                                      xls.parent)
            if av_a:
                avisos.append(f"redibujo MIP: {av_a}")
    except Exception as e:
        avisos.append(f"graficas/ del MIP no se pudo redibujar: {type(e).__name__}: {e}")
    n, h = huella_png(carpeta)
    con.nota(f"graficas/ del MIP no existía: se redibujó desde el Excel con motores/ "
             f"({n} PNG, huella {h}).")
    return avisos


def png_temporales_ce(carpeta_ce):
    """Si en Indicadores_CE/ no hay carpeta graficas/, la vuelve a dibujar con
    graficas_ce.generar_graficas_ce a partir de los 12 Excel de Censos (la misma
    función del paso 1). Devuelve una lista de avisos."""
    if carpeta_ce is None or (carpeta_ce / "graficas").is_dir():
        return []
    mods, motivo = _motores_png()
    if mods is None:
        return [f"graficas/ de Censos no existe y no se pudo redibujar: {motivo}"]
    _png, _comp, gce = mods
    archivos = sorted(str(x) for x in carpeta_ce.glob("[01][0-9]_*.xlsx"))
    if not archivos:
        return ["graficas/ de Censos no existe y no hay Excel 01_… a 12_… para redibujarla"]
    try:
        _ok, av, _datos = gce.generar_graficas_ce(archivos, carpeta_ce / "graficas")
        avisos = [f"redibujo Censos: {a}" for a in av]
    except Exception as e:
        avisos = [f"graficas/ de Censos no se pudo redibujar: {type(e).__name__}: {e}"]
    n, h = huella_png(carpeta_ce / "graficas")
    con.nota(f"graficas/ de Censos no existía: se redibujó desde los Excel con motores/ "
             f"({n} PNG, huella {h}).")
    return avisos


def borrar_png_temporales(xls, carpeta_ce):
    """Borra las carpetas graficas/ del MIP y de Censos una vez que el Word quedó
    guardado con todas sus gráficas. Antes anota la huella de cada carpeta, para
    cotejar con la de una corrida posterior. Nunca borra una carpeta compartida
    por varios Excel (formato antiguo de la opción 2)."""
    for nombre, carpeta in (("MIP", xls.parent / "graficas"),
                            ("Censos", (carpeta_ce / "graficas") if carpeta_ce else None)):
        if carpeta is None or not carpeta.is_dir():
            continue
        if nombre == "MIP" and graficas_compartidas(xls):
            con.aviso("graficas/ del MIP la comparten varios Excel: no se borra.")
            continue
        n, h = huella_png(carpeta)
        shutil.rmtree(carpeta, ignore_errors=True)
        con.nota(f"graficas/ de {nombre} borrada tras insertar sus {n} PNG (huella {h}); "
                 "si hace falta, el paso 2 la redibuja desde el Excel.")


def graficas_compartidas(xls):
    """True cuando la carpeta graficas/ de ese Excel la comparten VARIAS
    industrias, es decir, cuando junto a él hay más de un MIP_*_Resultados.xlsx.

    Los PNG llevan nombre fijo (proveedores.png, origen.png...), así que en una
    carpeta compartida cada industria sobrescribe los de la anterior y solo
    sobreviven los de la última que se generó. Insertarlos sería poner en este
    reporte las gráficas de otra industria, que es justo lo que prohíbe el
    prompt 03: ninguna imagen puede decir algo distinto del Excel de su
    industria. Pasa con los resultados de la opción 2 anteriores al 24 de
    septiembre de 2026; desde esa fecha el paso 1 da una carpeta por industria."""
    try:
        hermanos = sorted(xls.parent.glob("MIP_*_Resultados.xlsx"))
    except OSError:
        return False
    return len(hermanos) > 1 and (xls.parent / "graficas").is_dir()


def imagen_para(clave, xls, compartidas=False):
    """Ruta del PNG del Excel si existe y es de ESTA industria; si no, None.
    Desde el 27 sep 2026 el Word ya no dibuja respaldos: las gráficas vienen
    solo de graficas/ (02_Graficas_Excel.md) y, si falta una, la página lleva
    un marcador [PENDIENTE] en su lugar. Nunca se inventa una imagen."""
    png = xls.parent / "graficas" / IMAGENES_EXCEL[clave]
    if not compartidas and png.exists() and png.stat().st_size > 1000:
        return png
    return None


def foto(parrafo_destino, ruta, ancho):
    parrafo_destino.alignment = WD_ALIGN_PARAGRAPH.CENTER
    parrafo_destino.paragraph_format.space_after = Pt(6)
    parrafo_destino.paragraph_format.keep_with_next = True   # la fuente va con su gráfica
    parrafo_destino.add_run().add_picture(str(ruta), width=Inches(ancho))
