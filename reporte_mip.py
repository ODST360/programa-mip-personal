#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
reporte_mip.py — Réplica ejecutable en Python del
"PROMPT PARA GENERAR REPORTE WORD CON GRÁFICAS MIP ESTILO AUTOMOTRIZ".

Insumo : Excel de resultados MIP generado por ejecutar.py
         (MIP_<industria>_Resultados.xlsx, con hojas InsTot, Origen,
         Demandas, Clientes, VAB y las Chartsheets Gproveedores /
         Gorigen / Gclientes). También acepta el formato compacto de
         los Excel de referencia de la responsable del proyecto.
Salida : [Industria]_MIP2018_Reporte_graficas_estilo_Automotriz.docx

Este programa es SOLO recolección y formateo (decisión de la responsable del proyecto,
ago 2026): no calcula nada. Toma de cada hoja exactamente el mismo
bloque que grafican las Chartsheets del Excel —el ÚLTIMO de la hoja,
que es el agregado de industria cuando hay 2+ unidades SCIAN— y lo
reproduce como imagen para el Word con el mismo contenido y colores
(morado 7030A0; Gorigen divergente Nacional/Importada con rosa D0ACBB).
La FORMA de algunas gráficas sí difiere de la del Excel, por pedido de
la responsable del proyecto (ago 2026): las dos de Demandas van en pastel.

Uso (desde la raíz del proyecto, después de correr ejecutar.py):
    python3 reporte_mip.py
        Sin argumentos (p. ej. botón de play del editor): muestra un menú
        con los Excel MIP de resultados/ y genera el Word de la industria
        elegida (Enter = TODAS) en resultados/Reportes_Word/.
    python3 reporte_mip.py resultados/MIP_por_industria/cerveza/MIP_cerveza_Resultados.xlsx
        Con ruta: genera solo ese reporte
        (opcionales: --industria Cerveza --outdir .)

ESTRUCTURA DEL WORD (sep 2026: réplica de la maqueta de la responsable,
prompts/referencias/ModeloMaqueta_2.docx; reparto de trabajo en PLAN_EQUIPO.md):
  Ocho secciones, una por página, con encabezado, párrafos de análisis
  llenados con los datos del Excel, título de gráfica centrado, línea de
  unidades ("Porcentaje..."), gráfica, fuente y notas al pie:
    1 Encadenamientos productivos + mapa de encadenamientos (se dibuja aquí)
    2 Proveedores estratégicos          3 Integración nacional e importada
    4 Comparativo de origen (Comparativos A)
    5 Generación de valor agregado (Comparativos B, dos columnas)
    6 Demanda final e intermedia        7 Componentes de la demanda final
    8 Clientes estratégicos
  Las gráficas se toman de graficas/<nombre>.png junto al Excel (las deja el
  EQUIPO EXCEL, PLAN_EQUIPO.md 5.3); si faltan, se dibujan aquí de forma
  PROVISIONAL y se anota. El mapa de encadenamientos de la sección 1 es
  la excepción: no viene de graficas/, lo dibuja siempre este programa con
  las mismas filas de InsTot y Clientes y los mismos porcentajes de
  Demandas, Origen y VAB que usan las demás páginas (petición de la
  tutora, 15 sep 2026). Su columna derecha separa en dos bloques, cada
  uno con su base rotulada, a los clientes (porcentaje de la demanda
  intermedia) y a los componentes de la demanda final (porcentaje de la
  demanda final), para que no se lean como una sola lista que suma 100
  (responsable, 24 sep 2026). Todo el texto es ADAPTATIVO: se arma con los
  datos del Excel (proveedores, origen, clientes, demandas); no hay
  archivos de texto por industria. Nunca se inventan cifras.
  Carta vertical, márgenes 0.5", Arial 12; fuente EXACTA bajo cada gráfica:
  "Fuente: INEGI. Elaborado con base en la Matriz de Insumo-Producto, 2018."
ESPECIFICACIÓN ORIGINAL de las gráficas propias (siguen vigentes como respaldo):
  §5  InsTot: mismo contenido que la Chartsheet Gproveedores (Top 10 +
      "Resto de las actividades" del último bloque); tabla-gráfica
      [Nivel SCIAN | Denominación | Porcentaje], barras moradas,
      etiqueta dentro si cabe, fuera en negro si no.
  §6  Origen: mismo contenido que Gorigen (Total ajustado + Top 15 del
      último bloque): gráfica DIVERGENTE, Nacional hacia la izquierda
      en morado e Importada hacia la derecha en rosa, etiquetas sin
      signo, leyenda. Filas sin desglose (sin valores) se marcan
      "n.d." con nota, nunca "0.0 sin barra" (D1; §11 lo prohíbe).
  §7  Demandas: fila del agregado de industria, en PASTEL de dos
      rebanadas. A) bloque "Con FBKF y VarExist — sobre la utilización
      de la producción" → DI vs DF; B) bloque "Composición simplificada"
      → Consumo privado vs Exportaciones.
  §8  Clientes: excluir "DI - Demanda intermedia ajustada" y Total;
      top 10 + Resto; tabla-gráfica [Nivel SCIAN | Denominación |
      Porcentaje], separando el código del texto de la denominación.
  §9  VAB: "Componentes del valor de la producción" — Insumos (morado) y
      VAB (gris) con su importe en millones de pesos al lado, y bajo una
      línea de suma el total (el valor de la producción), sin barra: el
      prompt pide excluir PB como barra si vale 100.0 y usarlo como
      referencia conceptual. Los pesos salen del bloque A de la hoja.
  §10 Calidad: un decimal, SCIAN sin ".0", fuente en cada página.
      AMPLIACIÓN (D4): validación aritmética como advertencias en
      consola (DI+DF≈100; Insumos+VAB≈100 y abs vs PB; composición de
      Origen). Los datos NUNCA se alteran (motor-only).
  §11 Antiesqueleto: prohibido inventar datos, placeholders, valores
      sin barras. Hoja faltante → se omite solo esa página y se explica
      en el Word (D5).
  §12 El programa imprime: confirmación, actividad, gráficas incluidas,
      nombre de archivo.
Tipografía de gráficas: Arial si está instalada; si no, Liberation Sans
(métricamente idéntica) y se informa en consola.
"""

import argparse
import math
import re
import shutil
import sys
import textwrap
from pathlib import Path

# El programa usa f-strings y pathlib: con Python viejo fallaría con un error
# incomprensible, así que se avisa aquí, antes de tocar nada.
if sys.version_info < (3, 8):
    print("ERROR: este programa necesita Python 3.8 o superior "
          f"(el que estás usando es {sys.version.split()[0]}).")
    print("       Descárgalo de https://www.python.org/downloads/ y vuelve a correr.")
    sys.exit(1)


# Quien corra esto sin haber instalado las librerías veria un error de Python
# sin instrucciones (ya paso: no todo el mundo lee el LEEME). Se prueban aqui,
# antes de los imports de verdad, para poder decirle que instalar y CON CUAL
# Python: en una maquina con varios, un "pip install" a secas las instala en el
# equivocado. El comando se imprime; instalar es decision de quien lo corre.
try:
    import matplotlib, openpyxl, docx        # noqa: F401  (solo para avisar)
except ImportError as e:
    falta = str(e).split("'")[1] if "'" in str(e) else "una libreria"
    print(f"ERROR: falta la libreria '{'python-docx' if falta == 'docx' else falta}'.")
    print("       Instala los requisitos en ESTE Python:")
    print(f'       "{sys.executable}" -m pip install --user -r requirements.txt')
    sys.exit(1)

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib import font_manager
from matplotlib.patches import Rectangle, FancyBboxPatch, FancyArrowPatch

from openpyxl import load_workbook

from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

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

DPI = 200


def elegir_fuente():
    nombres = {f.name for f in font_manager.fontManager.ttflist}
    if "Arial" in nombres:
        return "Arial", False
    return "Liberation Sans", True


FUENTE_MPL, FUENTE_SUSTITUTA = elegir_fuente()
plt.rcParams["font.family"] = FUENTE_MPL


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


DENOM_PT = 11          # letra normal de la columna de denominación
DENOM_PT_CHICA = 9.5   # para los nombres que no caben en tres renglones


def lineas_denominacion(den, ancho, renglones=3):
    """Nombre partido para la columna de denominación, con su tamaño de letra.

    Los nombres SCIAN llegan a 145 caracteres y antes se cortaban de golpe a
    tres renglones: en Textil se leía "...y de gas natural por", que parece
    una frase mal escrita y no un texto recortado. Ahora, si no cabe, ese
    renglón usa letra un poco más chica —entra más texto por línea y sigue
    sin encimarse con la fila de al lado, que es lo que prohíbe la regla de
    calidad visual— y si aun así sobrara, se corta con puntos suspensivos."""
    lineas = wrap(den, ancho)
    if len(lineas) <= renglones:
        return lineas, DENOM_PT
    ancho_chico = int(ancho * DENOM_PT / DENOM_PT_CHICA)
    lineas = wrap(den, ancho_chico)
    if len(lineas) > renglones + 1:
        lineas = lineas[:renglones + 1]
        lineas[-1] = lineas[-1][:ancho_chico - 1].rstrip() + "..."
    return lineas, DENOM_PT_CHICA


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
    exactamente las filas de la Chartsheet Gproveedores (Top 10 + Resto)."""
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
    (Total ajustado + Top 15). nac/imp pueden ser None (sin desglose)."""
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


def parse_demandas(ws):
    filas = hoja_a_filas(ws)
    # §7A — "Con FBKF y VarExist — sobre la utilización de la producción"
    iA = _buscar_bloque(filas, r"con\s+FBKF.*utilizaci[oó]n")
    A = None
    if iA is not None:
        A = _fila_datos_bloque(filas, iA, ["Demanda intermedia", "Demanda final"])
    # §7B: composición simplificada (bloque D del programa) o el comparable.
    # El encabezado del consumo varía por formato: se aceptan los dos.
    B, bloque_usado = None, None
    for patron, nombre in [
        (r"composici[oó]n\s+simplificada", "D"),
        (r"composici[oó]n\s+interna", "C"),
    ]:
        i = _buscar_bloque(filas, patron)
        if i is not None:
            fila = _fila_datos_bloque(
                filas, i,
                ["Consumo Privado", "Consumo privado + gobierno", "Exportaciones"])
            consumo = (fila.get("Consumo Privado")
                       if fila.get("Consumo Privado") is not None
                       else fila.get("Consumo privado + gobierno"))
            if consumo is not None and fila.get("Exportaciones") is not None:
                B = {"Consumo privado": consumo,
                     "Exportaciones": fila["Exportaciones"]}
                bloque_usado = nombre
                break
    return A, B, bloque_usado


def parse_clientes(ws):
    """(titulo_bloque, [(denominacion, pct)], resto) del último bloque:
    exactamente las filas de la Chartsheet Gclientes (Top 10 + Resto)."""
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
    columna con número de cada fila: el agregado de industria."""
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
X_COD, X_DEN, X_BAR = 0.015, 0.155, 0.615  # zonas de la tabla-gráfica
X_FIN = 0.985


def chart_tabla(path, filas, con_codigo, etiqueta_nivel, encabezado_pct="Porcentaje"):
    """Tabla-gráfica de barras moradas (§5 y §8).
    filas: [(codigo, denominacion, pct)] — codigo puede ser ''. """
    n = len(filas)
    alto = 0.55 + 0.62 * n
    fig, ax = plt.subplots(figsize=(11, alto), dpi=DPI)
    ax.set_xlim(0, 1); ax.set_ylim(0, 1)
    ax.axis("off")
    h_hdr = 0.55 / alto
    h_fila = (1 - h_hdr) / n
    maxv = max(p for *_, p in filas) or 1.0
    escala = (X_FIN - X_BAR - 0.005) / (maxv * 1.05)

    # encabezado gris
    ax.add_patch(Rectangle((0, 1 - h_hdr), 1, h_hdr, color=GRIS_HDR, zorder=1))
    y_hdr = 1 - h_hdr / 2
    if con_codigo:
        ax.text(X_COD, y_hdr, etiqueta_nivel, ha="left",
                va="center", fontsize=13, fontweight="bold")
        ax.text((X_DEN + X_BAR) / 2, y_hdr, "Denominación", ha="center",
                va="center", fontsize=13, fontweight="bold")
    else:
        ax.text((0 + X_BAR) / 2, y_hdr, "Denominación", ha="center",
                va="center", fontsize=13, fontweight="bold")
    ax.text((X_BAR + 1) / 2, y_hdr, encabezado_pct, ha="center",
            va="center", fontsize=13, fontweight="bold")

    # separadores verticales muy claros (§4)
    for x in ([X_DEN, X_BAR] if con_codigo else [X_BAR]):
        ax.plot([x, x], [0, 1 - h_hdr], color="#CCCCCC", lw=0.8, zorder=0)

    for i, (cod, den, pct) in enumerate(filas):
        yc = 1 - h_hdr - (i + 0.5) * h_fila
        if con_codigo:
            ax.text(X_COD, yc, cod, ha="left", va="center", fontsize=12)
        x_texto = X_DEN + 0.008 if con_codigo else X_COD
        lineas, pt = lineas_denominacion(den, 46 if con_codigo else 58)
        ax.text(x_texto, yc, "\n".join(lineas), ha="left", va="center",
                fontsize=pt, linespacing=1.05)
        largo = pct * escala
        bh = min(0.42 * h_fila, 0.030)
        ax.add_patch(Rectangle((X_BAR + 0.003, yc - bh), largo, 2 * bh,
                               color=MORADO, zorder=2))
        etq = f1(pct)
        # etiqueta dentro si hay espacio; fuera en negro si no (§5)
        if largo > 0.055:
            ax.text(X_BAR + 0.003 + largo - 0.006, yc, etq, ha="right",
                    va="center", fontsize=11.5, fontweight="bold",
                    color="white", zorder=3)
        else:
            ax.text(X_BAR + 0.003 + largo + 0.008, yc, etq, ha="left",
                    va="center", fontsize=11.5, color="black", zorder=3)
    fig.savefig(path, bbox_inches="tight", facecolor="white")
    plt.close(fig)


def chart_divergente(path, filas, etiqueta_nivel):
    """Gráfica divergente Nacional/Importada (§6) — mismo contenido y colores
    que la Chartsheet Gorigen del Excel: Nacional hacia la izquierda en
    morado, Importada hacia la derecha en rosa, etiquetas sin signo.
    filas: [(cod, den, tot, nac, imp)], la primera es "Total ajustado".
    Devuelve lista de conceptos sin desglose (n.d.)."""
    nd = [den for (_c, den, _t, nac, imp) in filas
          if not es_num(nac) and not es_num(imp)]
    n = len(filas)
    alto = 0.55 + 0.62 * n + 0.35  # + leyenda
    fig, ax = plt.subplots(figsize=(11, alto), dpi=DPI)
    ax.set_xlim(0, 1); ax.set_ylim(0, 1); ax.axis("off")
    h_leg = 0.35 / alto
    h_hdr = 0.55 / alto
    h_fila = (1 - h_hdr - h_leg) / n
    x_c = (X_BAR + X_FIN) / 2                 # eje cero, al centro de la zona
    escala = ((X_FIN - X_BAR) / 2 - 0.008) / 100.0

    ax.add_patch(Rectangle((0, 1 - h_hdr), 1, h_hdr, color=GRIS_HDR, zorder=1))
    y_hdr = 1 - h_hdr / 2
    ax.text((0 + X_DEN) / 2, y_hdr, etiqueta_nivel, ha="center", va="center",
            fontsize=13, fontweight="bold")
    ax.text((X_DEN + X_BAR) / 2, y_hdr, "Denominación", ha="center",
            va="center", fontsize=13, fontweight="bold")
    ax.text((X_BAR + 1) / 2, y_hdr, "Nacional / Importada",
            ha="center", va="center", fontsize=13, fontweight="bold")
    for x in [X_DEN, X_BAR]:
        ax.plot([x, x], [h_leg, 1 - h_hdr], color="#CCCCCC", lw=0.8, zorder=0)
    ax.plot([x_c, x_c], [h_leg, 1 - h_hdr], color="#999999", lw=0.8, zorder=1)

    for i, (cod, den, _tot, nac, imp) in enumerate(filas):
        yc = 1 - h_hdr - (i + 0.5) * h_fila
        ax.text(X_COD, yc, cod or "", ha="left", va="center", fontsize=12)
        lineas, pt = lineas_denominacion(den, 44)
        ax.text(X_DEN + 0.008, yc, "\n".join(lineas),
                ha="left", va="center", fontsize=pt, linespacing=1.05)
        if not es_num(nac) and not es_num(imp):
            ax.text(x_c - 0.004, yc, "n.d.", ha="right", va="center",
                    fontsize=11.5, color="#7F7F7F", style="italic")
            continue
        bh = min(0.42 * h_fila, 0.030)
        wn = (nac or 0.0) * escala
        wi = (imp or 0.0) * escala
        ax.add_patch(Rectangle((x_c - wn, yc - bh), wn, 2 * bh,
                               color=MORADO, zorder=2))
        ax.add_patch(Rectangle((x_c, yc - bh), wi, 2 * bh,
                               color=ROSA, zorder=2))
        if es_num(nac):                       # etiquetas SIN signo (regla Gorigen)
            if wn > 0.045:
                ax.text(x_c - wn + 0.005, yc, f1(nac), ha="left", va="center",
                        fontsize=11, fontweight="bold", color="white", zorder=3)
            else:
                ax.text(x_c - wn - 0.005, yc, f1(nac), ha="right", va="center",
                        fontsize=11, color="black", zorder=3)
        if es_num(imp):
            if wi > 0.045:
                ax.text(x_c + wi - 0.005, yc, f1(imp), ha="right", va="center",
                        fontsize=11, fontweight="bold", color="black", zorder=3)
            else:
                ax.text(x_c + wi + 0.005, yc, f1(imp), ha="left", va="center",
                        fontsize=11, color="black", zorder=3)

    # leyenda (§6)
    yl = h_leg * 0.45
    ax.add_patch(Rectangle((X_BAR, yl - 0.008), 0.016, 0.016, color=MORADO))
    ax.text(X_BAR + 0.022, yl, "Nacional", ha="left", va="center",
            fontsize=11.5, color=MORADO)
    ax.add_patch(Rectangle((X_BAR + 0.13, yl - 0.008), 0.016, 0.016,
                           color=ROSA))
    ax.text(X_BAR + 0.152, yl, "Importada", ha="left", va="center",
            fontsize=11.5, color="#595959")
    fig.savefig(path, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return nd


def chart_pastel(path, items):
    """Pastel de dos rebanadas (§7, pedido de la responsable del proyecto ago 2026: el reparto
    de la demanda se lee mejor como partes de un todo que como dos barras).
    items=[(label, val, color)]; los valores ya vienen en porcentaje.
    El porcentaje va dentro de su rebanada y el nombre afuera, a la altura de
    la rebanada y unido a ella por una línea guía; una rebanada muy delgada
    manda también su porcentaje afuera, debajo del nombre. Los nombres van a
    los costados (no en las esquinas) para que la imagen quede baja y ancha:
    en el Word entra a 7.2" de ancho, como las demás gráficas.

    Un componente que vale 0.0 (Lavanderías y Restaurantes no exportan) no
    dibuja rebanada, pero SÍ se rotula sobre la costura: callarlo dejaría la
    gráfica diciendo algo distinto del texto de la página, que sí lo nombra."""
    vals = [max(v, 0.0) for _l, v, _c in items]
    fig, ax = plt.subplots(figsize=(10.4, 5.2), dpi=DPI)
    rebanadas, _ = ax.pie(
        vals, colors=[c for _l, _v, c in items], startangle=90,
        counterclock=False,
        # con un componente en 0 la única división es una costura suelta
        # sobre el círculo lleno: en ese caso el borde blanco estorba
        wedgeprops={"edgecolor": "white",
                    "linewidth": 2 if all(v > 0 for v in vals) else 0})
    ax.set_aspect("equal")
    ax.axis("off")

    X_ETQ = 1.45                       # costado donde terminan las líneas guía
    for (lab, val, col), reb in zip(items, rebanadas):
        ang = math.radians((reb.theta1 + reb.theta2) / 2)
        cx, cy = math.cos(ang), math.sin(ang)
        lado = 1 if cx >= 0 else -1
        delgada = val < 8.0            # no cabe el número dentro de la rebanada
        # línea guía: sale del borde de la rebanada y dobla hacia el costado
        ax.plot([cx * 1.02, cx * 1.16, lado * (X_ETQ - 0.04)],
                [cy * 1.02, cy * 1.16, cy * 1.16],
                color="#8C8C8C", lw=1.0, solid_capstyle="round", zorder=1)
        ha = "left" if lado > 0 else "right"
        ax.text(lado * X_ETQ, cy * 1.16 + (0.09 if delgada else 0), lab,
                ha=ha, va="center", fontsize=13)
        if delgada:
            ax.text(lado * X_ETQ, cy * 1.16 - 0.11, f1(val), ha=ha,
                    va="center", fontsize=13, fontweight="bold", color="black")
        else:
            # una rebanada que se lleva todo el círculo lleva su número al
            # centro, no a media altura como las que sí comparten el pastel
            radio = 0.0 if (reb.theta2 - reb.theta1) >= 359.9 else 0.62
            ax.text(cx * radio, cy * radio, f1(val), ha="center", va="center",
                    fontsize=15, fontweight="bold",
                    color="white" if col == MORADO else "black")
    fig.savefig(path, bbox_inches="tight", facecolor="white")
    plt.close(fig)


def chart_vab(path, componentes, total, con_pesos):
    """Componentes del valor de la producción (§9) — barras CON LOS CÁLCULOS
    a la vista (pedido de la responsable del proyecto, ago 2026): junto a cada barra va su
    importe en millones de pesos, y debajo de una línea de suma el total, que
    es el valor de la producción. El total no lleva barra: el prompt pide
    excluir PB como barra cuando vale 100.0 y usarlo como referencia.
    componentes: [(nombre, mdp, pct, color)]; total: (nombre, mdp, pct)."""
    filas = list(componentes) + [total]
    alto = 0.62 + 0.62 * len(filas)
    fig, ax = plt.subplots(figsize=(10.4, alto), dpi=DPI)
    ax.set_xlim(0, 1); ax.set_ylim(0, 1); ax.axis("off")
    h_hdr = 0.62 / alto
    h_fila = (1 - h_hdr) / len(filas)
    x_pesos = 0.50                      # borde derecho de la columna de pesos
    x_bar = 0.56 if con_pesos else 0.34  # sin pesos, la barra empieza antes
    escala = (X_FIN - x_bar - 0.005) / 100.0

    ax.add_patch(Rectangle((0, 1 - h_hdr), 1, h_hdr, color=GRIS_HDR, zorder=1))
    y_hdr = 1 - h_hdr / 2
    ax.text(0.015, y_hdr, "Componente", ha="left", va="center",
            fontsize=13, fontweight="bold")
    if con_pesos:
        ax.text(x_pesos, y_hdr, "Millones de pesos", ha="right", va="center",
                fontsize=13, fontweight="bold")
    ax.text((x_bar + 1) / 2, y_hdr, "Porcentaje", ha="center", va="center",
            fontsize=13, fontweight="bold")
    ax.plot([x_bar - 0.02, x_bar - 0.02], [0, 1 - h_hdr],
            color="#CCCCCC", lw=0.8, zorder=0)

    for i, fila in enumerate(filas):
        es_total = fila is total
        nombre, mdp, pct = fila[0], fila[1], fila[2]
        yc = 1 - h_hdr - (i + 0.5) * h_fila
        ax.text(0.015, yc, nombre, ha="left", va="center", fontsize=13,
                fontweight="bold" if es_total else "normal")
        if con_pesos and mdp is not None:
            ax.text(x_pesos, yc, f"{mdp:,.1f}", ha="right", va="center",
                    fontsize=13, fontweight="bold" if es_total else "normal")
        if es_total:
            # línea de suma sobre el renglón del total: cierra el cálculo
            ax.plot([0.015 if not con_pesos else 0.34, X_FIN],
                    [yc + h_fila / 2, yc + h_fila / 2],
                    color="#7F7F7F", lw=1.0, zorder=2)
            ax.text(x_bar, yc, f1(pct), ha="left", va="center",
                    fontsize=13, fontweight="bold")
            continue
        largo = max(pct, 0) * escala
        bh = min(0.42 * h_fila, 0.055)
        ax.add_patch(Rectangle((x_bar, yc - bh), largo, 2 * bh,
                               color=fila[3], zorder=2))
        if largo > 0.07:
            ax.text(x_bar + largo - 0.008, yc, f1(pct), ha="right",
                    va="center", fontsize=13, fontweight="bold",
                    color="white" if fila[3] == MORADO else "black", zorder=3)
        else:
            ax.text(x_bar + largo + 0.01, yc, f1(pct), ha="left", va="center",
                    fontsize=13, color="black", zorder=3)
    fig.savefig(path, bbox_inches="tight", facecolor="white")
    plt.close(fig)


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
    """{"A": [(concepto, nac, imp)], "B": [(concepto, insumos, vab)]}.
    Cada bloque: título en col A ("A. ... origen" / "B. ... valor de la
    producción"), fila de encabezados y una fila por concepto hasta la
    primera vacía. Celda vacía → None (el agregado no se pudo calcular)."""
    filas = hoja_a_filas(ws)
    out = {}
    for clave, patron in (("A", r"^A\..*origen"),
                          ("B", r"^B\..*valor\s+de\s+la\s+producci")):
        i = _buscar_bloque(filas, patron)
        if i is None:
            continue
        datos = []
        for r in filas[i + 2:]:
            con = _celda_txt(r, 0)
            if not con:
                break
            v1 = r[1] if len(r) > 1 else None
            v2 = r[2] if len(r) > 2 else None
            datos.append((con, float(v1) if es_num(v1) else None,
                          float(v2) if es_num(v2) else None))
        if datos:
            out[clave] = datos
    return out


def comparar_con_agregados(filas, idx):
    """(mayores, menores): agregados a los que la industria supera / no
    alcanza en la columna idx (1 o 2). La fila de la industria es la que no
    es ninguno de los cuatro agregados. None si no se puede comparar."""
    agg, ind = {}, None
    for con, *vals in filas:
        v = vals[idx - 1]
        nombre = AGREGADOS.get(con.strip().lower())
        if nombre:
            agg[nombre] = v
        else:
            ind = v
    if ind is None:
        return None
    mayores = [n for n, v in agg.items() if v is not None and ind > v]
    menores = [n for n, v in agg.items() if v is not None and ind < v]
    return mayores, menores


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


# Colores de la maqueta para los respaldos provisionales de los comparativos
AZUL_CLARO = "#BDE3F5"
DURAZNO = "#F8CBAD"


def chart_apiladas_h(path, filas):
    """Respaldo PROVISIONAL del comparativo de origen (PLAN_EQUIPO.md 5.3):
    barras apiladas horizontales nacional + importado, la mayor arriba."""
    filas = sorted([f for f in filas if f[1] is not None and f[2] is not None],
                   key=lambda f: f[1])
    fig, ax = plt.subplots(figsize=(9, 0.9 + 0.95 * len(filas)), dpi=DPI)
    y = list(range(len(filas)))
    nac = [f[1] for f in filas]
    imp = [f[2] for f in filas]
    ax.barh(y, nac, color=AZUL_CLARO, height=0.72)
    ax.barh(y, imp, left=nac, color=DURAZNO, height=0.72)
    for i, (n, m) in enumerate(zip(nac, imp)):
        if n > 6:
            ax.text(n / 2, i, f1(n), ha="center", va="center", fontsize=14)
        if m > 6:
            ax.text(n + m / 2, i, f1(m), ha="center", va="center", fontsize=14)
    ax.set_yticks(y)
    ax.set_yticklabels([f[0] for f in filas], fontsize=14)
    ax.set_xlim(0, 100)
    ax.set_xticks([])
    ax.tick_params(axis="y", length=0)
    for s in ("top", "right", "bottom"):
        ax.spines[s].set_visible(False)
    ax.spines["left"].set_color("#BFBFBF")
    ax.legend(["Insumos nacionales", "Insumos importados"], loc="upper center",
              bbox_to_anchor=(0.5, -0.02), ncol=2, frameon=False, fontsize=13)
    fig.savefig(path, bbox_inches="tight", facecolor="white")
    plt.close(fig)


def chart_columnas(path, filas, idx, color):
    """Respaldo PROVISIONAL de los componentes del VBP: columnas de un
    componente (idx 1 = insumos totales, 2 = VAB) para los cinco conceptos."""
    filas = [f for f in filas if f[idx] is not None]
    fig, ax = plt.subplots(figsize=(7.4, 4.8), dpi=DPI)
    x = list(range(len(filas)))
    vals = [f[idx] for f in filas]
    ax.bar(x, vals, color=color, width=0.68)
    for i, v in enumerate(vals):
        ax.text(i, v + 1.5, f1(v), ha="center", va="bottom", fontsize=15)
    ax.set_xticks(x)
    ax.set_xticklabels(["\n".join(textwrap.wrap(f[0], 13, break_long_words=False))
                        for f in filas], fontsize=11)
    ax.set_ylim(0, (max(vals) if vals else 100) * 1.18)
    ax.set_yticks([])
    ax.tick_params(axis="x", length=0)
    for s in ("top", "right", "left"):
        ax.spines[s].set_visible(False)
    ax.spines["bottom"].set_color("#BFBFBF")
    fig.savefig(path, bbox_inches="tight", facecolor="white")
    plt.close(fig)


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
               destino=None, resto_prov=None, resto_cli=None):
    """Mapa de encadenamientos de la industria (sección 1).
    proveedores: [(codigo, denominacion, pct)] de InsTot, Top 10 sin Resto.
    actividad: (titulo, [unidades SCIAN "codigo - nombre"], nivel).
    clientes: [(codigo, denominacion, pct)] de Clientes, Top 10 sin Resto.
    demanda_final: [(etiqueta, pct)] del bloque D de Demandas, o [] si falta.
    resumen: [(etiqueta, texto)] con las cifras del Excel; puede venir vacío.
    destino: (demanda_intermedia, demanda_final) del bloque B de Demandas, en
    porcentaje de la producción, o None si no está en el Excel.
    resto_prov, resto_cli: porcentaje de la fila "Resto de las actividades" de
    InsTot y de Clientes, que la etapa 1 ya calcula.

    CADA BLOQUE CIERRA EN 100 (dueño del repo, 25 sep 2026). Antes el mapa
    listaba el Top 10 y se callaba el resto: el lector veía diez cifras que
    sumaban entre 62 y 88 según la industria y no sabía qué faltaba. Ahora cada
    bloque muestra su fila "Resto de las actividades" y se cierra con una línea
    "Total 100%".

    Los tres bloques tienen bases distintas y cada uno la dice con sus propias
    palabras, debajo de su encabezado ("de cada 100 pesos de insumos"…): los
    porcentajes de un bloque no se comparan con los de otro, y así lo advierte
    la nota al pie. Las columnas laterales reparten el alto disponible entre sus
    filas y la letra se ajusta para que cada nombre quepa sin encimarse (regla
    de calidad visual del prompt 03)."""
    # El mapa muestra hasta MAX_FILAS por bloque. Con la letra de 10 pt que pide el
    # documento impreso y la media página que le toca a la sección 1, más filas
    # obligarían a recortar los nombres del SCIAN, que son larguísimos: se prefiere
    # menos filas y nombres enteros. Las que no se muestran se suman a "Resto de las
    # actividades" (suma de porcentajes ya calculados por la etapa 1, no un cálculo
    # nuevo), así que el bloque sigue cerrando en 100; las tablas de las secciones 2
    # y 8 siguen trayendo la lista completa de diez.
    MAX_FILAS = 6

    def con_resto(filas, resto):
        if resto is None:
            return list(filas)
        visibles = list(filas[:MAX_FILAS])
        sobra = sum(p for *_x, p in filas[MAX_FILAS:])
        return visibles + [("", "Resto de las actividades", round(resto + sobra, 1))]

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

    def total(x, w, y_sup, valores, color=MORADO):
        """Línea de cierre de un bloque con la SUMA de lo que se muestra: si por
        lo que fuera no diera 100.0, se vería aquí en vez de quedar oculto."""
        suma = sum(v for v in valores if v is not None)
        ax.plot([x + 0.06, x + w - 0.06], [y_sup - 0.02, y_sup - 0.02],
                color=color, lw=0.7, zorder=3)
        ax.text(x + 0.10, y_sup - H_TOT / 2 - 0.02, "Total", ha="left", va="center",
                fontsize=PT_FILA_MAPA, fontweight="bold", color=color, zorder=3)
        ax.text(x + w - 0.10, y_sup - H_TOT / 2 - 0.02, f"{f1(suma)}%", ha="right",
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
    total(X_IZQ, W_LADO, y_cuerpo - n_p * rh_izq, [p for _c, _d, p in proveedores])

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
    total(X_DER, W_LADO, y_cuerpo - n_c * rh_der, [p for _c, _d, p in clientes])

    # ---- Columna derecha, bloque 2: demanda final (Demandas D; % de la demanda final)
    if demanda_final:
        y = y_cuerpo - n_c * rh_der - H_TOT - SEP
        encabezado_col(X_DER, W_LADO, y, H_HDR_DF, "DEMANDA FINAL",
                       f"{f1(df)}% de la producción" if df is not None else None,
                       "De cada 100 pesos de demanda final", ROSA, TINTA)
        y -= H_HDR_DF + H_CAP
        for j, (etq, pct) in enumerate(demanda_final):
            fila(X_DER, W_LADO, y - j * H_DF, H_DF, "", etq, pct, ROSA, TINTA)
        total(X_DER, W_LADO, y - len(demanda_final) * H_DF,
              [p for _e, p in demanda_final])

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


def sin_codigo(denominacion):
    """'721111 - Hoteles con otros servicios integrados' → 'hoteles con...'."""
    d = re.sub(r"^\d{2,6}\s*[-–—]\s*", "", denominacion).strip()
    return d[0].lower() + d[1:] if d else d


# Sección 3: qué proveedores se destacan por su contenido nacional. La
# responsable pidió (24 sep 2026) que esa oración hable de los insumos y la
# maquinaria y no del suministro de personal. Por eso la oración se arma con
# los BIENES de los diez proveedores principales de la tabla de Origen
# (agricultura 11, minería 21, energía y agua 22 y manufacturas 31-33, donde
# está la maquinaria), de mayor a menor contenido nacional; los servicios solo
# completan la terna si hay menos de tres bienes, y los servicios de empleo
# (SCIAN 5613: agencias de empleo, suministro de personal temporal y
# permanente) nunca se mencionan. La tabla y la gráfica no se tocan.
RE_SERVICIOS_EMPLEO = re.compile(r"^5613")
SECTORES_BIENES = ("11", "21", "22", "31", "32", "33")


def es_suministro_personal(cod, concepto):
    c = concepto.strip().lower()
    return (bool(RE_SERVICIOS_EMPLEO.match(str(cod))) or "suministro de personal" in c
            or c.startswith("servicios de empleo") or c.startswith("agencias de empleo"))


def es_bien(cod):
    return str(cod)[:2] in SECTORES_BIENES


def proveedores_destacados(filas_origen, cuantos=3):
    """Hasta `cuantos` proveedores de las filas de Origen que se le pasan (los
    diez principales, sin la fila Total): primero los bienes, de mayor a menor
    contenido nacional, y después los servicios, también por contenido
    nacional; a igual porcentaje se respeta el orden de la tabla (por valor).
    Fuera: los servicios de empleo y las filas sin desglose (n.d.).
    Devuelve [(codigo, concepto, nacional_pct)]. No calcula nada: solo elige
    filas que ya están en el Excel."""
    cand = [(c, con, n) for c, con, _t, n, _i in filas_origen
            if es_num(n) and not es_suministro_personal(c, con)]
    bienes = sorted([f for f in cand if es_bien(f[0])], key=lambda f: -f[2])
    servicios = sorted([f for f in cand if not es_bien(f[0])], key=lambda f: -f[2])
    return (bienes + servicios)[:cuantos]


# Notas al pie fijas de la maqueta (iguales para todas las industrias)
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
    cp.subject = "Encadenamientos productivos y generación de valor (MIP 2018)"
    cp.author = "Programa MIP"
    cp.last_modified_by = "Programa MIP"
    cp.language = "es-MX"
    cp.comments = "Generado por reporte_mip.py a partir del Excel MIP de la industria."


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
    for trozo in re.split(r"(\[[^\]]+\])", texto):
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
# cual; si no, usa el dibujo propio y lo marca como provisional.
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


def imagen_para(clave, xls, imgs, compartidas=False):
    """(ruta, provisional): el PNG del Excel si existe y es de ESTA industria;
    si no, el respaldo que dibuja este programa."""
    png = xls.parent / "graficas" / IMAGENES_EXCEL[clave]
    if not compartidas and png.exists() and png.stat().st_size > 1000:
        return png, False
    return imgs.get(clave), True


def foto(parrafo_destino, ruta, ancho):
    parrafo_destino.alignment = WD_ALIGN_PARAGRAPH.CENTER
    parrafo_destino.paragraph_format.space_after = Pt(6)
    parrafo_destino.paragraph_format.keep_with_next = True   # la fuente va con su gráfica
    parrafo_destino.add_run().add_picture(str(ruta), width=Inches(ancho))


def nota_provisional(doc, claves, compartidas=False):
    nombres = ", ".join(IMAGENES_EXCEL[c] for c in claves)
    if compartidas:
        texto = ("Nota provisional: gráfica dibujada por reporte_mip.py con los datos "
                 f"de esta industria. No se usó graficas/{nombres} porque esa carpeta "
                 "la comparten varios Excel MIP y sus imágenes son de la última "
                 "industria generada; vuelve a correr el paso 1 para tener una carpeta "
                 "por industria.")
    else:
        texto = ("Nota provisional: gráfica dibujada por reporte_mip.py; se "
                 f"sustituirá por graficas/{nombres} del Excel MIP (PLAN_EQUIPO.md, 5.3).")
    parrafo(doc, texto, 8.5, align=WD_ALIGN_PARAGRAPH.LEFT, space_after=2, color="7F7F7F")


# ----------------------------------------------------------------------
# Validaciones (§10 ampliado, D4) — advertencias, nunca alteran datos
# ----------------------------------------------------------------------
def validar(res):
    w = []
    A = res.get("demandas_A")
    if A and A.get("Demanda intermedia") is not None and A.get("Demanda final") is not None:
        s = A["Demanda intermedia"] + A["Demanda final"]
        if abs(s - 100) > 0.2:
            w.append(f"Demandas bloque A: DI + DF = {s:.1f} % (≠ 100).")
    B = res.get("demandas_B")
    if B and None not in B.values():
        s = sum(B.values())
        if abs(s - 100) > 0.2:
            w.append(f"Demandas bloque {res.get('bloque_B')}: componentes suman {s:.1f} % (≠ 100).")
    pct = res.get("vab_pct", {})
    if {"Insumos", "VAB"} <= pct.keys():
        s = pct["Insumos"] + pct["VAB"]
        if abs(s - 100) > 0.15:
            w.append(f"VAB %: Insumos + VAB = {s:.1f} (≠ 100).")
    ab = res.get("vab_abs", {})
    if {"Insumos", "VAB", "VBP"} <= ab.keys():
        d = ab["VBP"] - (ab["Insumos"] + ab["VAB"])
        if abs(d) > 0.05:
            w.append(f"VAB absolutos: VBP − (Insumos + VAB) = {d:,.1f} mdp.")
    for cod, con, _tot, nac, imp in res.get("origen_filas", []):
        if es_num(nac) and es_num(imp) and abs(nac + imp - 100) > 0.2:
            w.append(f"Origen «{con}»: Nacional + Importada = {nac + imp:.1f} % (≠ 100).")
    it, resto = res.get("instot_filas", []), res.get("instot_resto")
    if it:
        s = sum(p for *_, p in it) + (resto[1] if resto else 0)
        if abs(s - 100) > 0.3:
            w.append(f"InsTot: top 10 + Resto = {s:.1f} % (≠ 100).")
    cl, cresto = res.get("clientes_filas", []), res.get("clientes_resto")
    if cl:
        s = sum(p for _, p in cl) + (cresto[1] if cresto else 0)
        if abs(s - 100) > 0.3:
            w.append(f"Clientes: top 10 + Resto = {s:.1f} % (≠ 100).")
    for c in res.get("origen_nd", []):
        w.append(f"Origen: sin desglose nacional/importado para «{c}» (se marcó n.d.).")
    # Hoja Comparativos (PLAN_EQUIPO.md 5.2): cinco conceptos, filas que
    # cierren en 100 y ningún agregado desconocido
    comp = res.get("comparativos") or {}
    for clave, nombre in (("A", "origen"), ("B", "VBP")):
        filas = comp.get(clave)
        if not filas:
            continue
        conocidos = [f[0] for f in filas if f[0].strip().lower() in AGREGADOS]
        otros = [f[0] for f in filas if f[0].strip().lower() not in AGREGADOS]
        if len(conocidos) != 4 or len(otros) != 1:
            w.append(f"Comparativos {clave} ({nombre}): se esperaban los 4 agregados "
                     f"+ la industria; hay agregados={conocidos} y otros={otros}.")
        for con, v1, v2 in filas:
            if v1 is None or v2 is None:
                w.append(f"Comparativos {clave} ({nombre}) «{con}»: celda vacía, no se compara.")
            elif abs(v1 + v2 - 100) > 0.2:
                w.append(f"Comparativos {clave} ({nombre}) «{con}»: suma {v1 + v2:.1f} % (≠ 100).")
    return w


# ----------------------------------------------------------------------
# Programa principal
# ----------------------------------------------------------------------
def elegir_excels(raiz):
    """Sin argumento: busca los Excel MIP generados por ejecutar.py y
    pregunta cuál convertir (menú estilo ejecutar.py). Si la misma
    industria está en dos carpetas, se queda la más reciente."""
    # Opción 2 del paso 1: una carpeta por industria (desde el 24 sep 2026) y,
    # para corridas anteriores, los Excel sueltos en MIP_por_industria/.
    cands = sorted(raiz.glob("resultados/MIP_por_industria/*/MIP_*_Resultados.xlsx"))
    cands += sorted(raiz.glob("resultados/MIP_por_industria/MIP_*_Resultados.xlsx"))
    cands += sorted(raiz.glob("resultados/*/MIP/MIP_*_Resultados.xlsx"))
    por_nombre = {}
    for c in cands:
        prev = por_nombre.get(c.name)
        if prev is None or c.stat().st_mtime > prev.stat().st_mtime:
            por_nombre[c.name] = c
    lista = sorted(por_nombre.values(), key=lambda p: p.name.lower())
    if not lista:
        sys.exit("No hay ningún MIP_*_Resultados.xlsx en resultados/. "
                 "Primero corre 'python3 ejecutar.py' (opción 2 o 3) para generarlos.")
    print("\n¿De qué industria quieres el reporte Word?")
    print("  0) TODAS")
    for i, c in enumerate(lista, 1):
        print(f"  {i}) {c.relative_to(raiz)}")
    try:
        resp = input("Escribe el número (Enter = TODAS): ").strip()
    except (EOFError, OSError):
        resp = ""
    if resp.isdigit() and 1 <= int(resp) <= len(lista):
        return [lista[int(resp) - 1]]
    if resp not in ("", "0"):
        print(f"[AVISO] Opción '{resp}' no reconocida; se generarán TODAS.")
    return lista


def main():
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[1])
    ap.add_argument("excel", nargs="?",
                    help="Excel de resultados MIP (si se omite, muestra un menú)")
    ap.add_argument("--industria", help="Nombre para el archivo de salida")
    ap.add_argument("--outdir", default=None, help="Directorio de salida")
    args = ap.parse_args()

    if FUENTE_SUSTITUTA:
        print("Aviso tipográfico: Arial no está instalada; las gráficas usan "
              "Liberation Sans (métricamente idéntica). El Word declara Arial.")

    raiz = Path(__file__).resolve().parent
    if args.excel:
        excels = [Path(args.excel)]
        if not excels[0].exists():
            sys.exit(f"No existe el archivo: {excels[0]}")
        outdir = Path(args.outdir or ".")
    else:
        excels = elegir_excels(raiz)
        # sin argumento (p. ej. botón de play del editor) los Word van a
        # resultados/Reportes_Word, no al directorio desde donde se corrió
        outdir = Path(args.outdir) if args.outdir else raiz / "resultados" / "Reportes_Word"
        print(f"\nLos Word se guardarán en: {outdir}")
    outdir.mkdir(parents=True, exist_ok=True)

    generados = []
    for xls in excels:
        if len(excels) > 1:
            print(f"\n>>> {xls.name}")
        generados.append(generar_reporte(xls, outdir,
                                         args.industria if len(excels) == 1 else None))
    # las imágenes ya quedaron incrustadas en los Word: el temporal sobra
    shutil.rmtree(outdir / "_charts_tmp", ignore_errors=True)
    if len(generados) > 1:
        print("\n" + "=" * 64)
        print(f"Reportes generados: {len(generados)}, en {outdir}")
    return 0


def generar_reporte(xls, outdir, industria_arg=None):
    """Genera el Word de UN Excel MIP y devuelve la ruta del .docx."""
    tmp = outdir / "_charts_tmp"; tmp.mkdir(exist_ok=True)

    wb = load_workbook(xls, data_only=True)
    hojas = set(wb.sheetnames)
    res, imgs, incluidas = {}, {}, []

    # Nombre de la industria: del archivo del programa
    # (MIP_<industria>_Resultados.xlsx) o del nombre simple (Cerveza_MIP2018).
    m = re.match(r"MIP[_ ](.+?)[_ ]Resultados", xls.stem, re.I)
    industria = industria_arg or (m.group(1) if m else re.split(r"[_\-]", xls.stem)[0])
    # Sin el número de orden de la hoja CE ("1juguete" → "juguete"): la
    # responsable no quiere números pegados al nombre en nada que se entregue.
    industria = re.sub(r"^\d+[\s._-]*", "", industria) or industria
    industria_legible = nombre_limpio(industria)

    # ---- InsTot (§5)
    actividad, es_agregado, nombre_act = None, False, None
    if "InsTot" in hojas:
        titulo, filas, resto = parse_instot(wb["InsTot"])
        if filas:
            actividad = titulo
            res["instot_filas"], res["instot_resto"] = filas, resto
            # el último bloque es el agregado cuando la industria tiene 2+ unidades
            es_agregado = bool(titulo) and titulo.lower().startswith("agregado")
            m = re.match(r"\s*(\d{2,6})\s*-\s*(.+)", titulo or "")
            if m:
                nombre_act = m.group(2).strip()
            elif es_agregado:
                nombre_act = f"la industria de {industria_legible}"
            else:
                nombre_act = titulo or industria_legible
            nivel = NIVEL_SCIAN.get(
                max((len(c) for c, *_ in filas if c), default=6), "Código SCIAN")
            tabla = filas + ([("", resto[0], resto[1])] if resto else [])
            imgs["instot"] = tmp / "01_instot.png"
            chart_tabla(imgs["instot"], tabla, True, nivel)
    if nombre_act is None:
        nombre_act = industria_arg or industria_legible

    # ---- Origen (§6) — divergente Nacional/Importada, mismas filas que Gorigen
    if "Origen" in hojas:
        filas_o = parse_origen(wb["Origen"])
        if filas_o:
            res["origen_filas"] = filas_o
            nivel_o = NIVEL_SCIAN.get(
                max((len(c) for c, *_ in filas_o[1:] if c), default=6),
                "Código SCIAN")
            imgs["origen"] = tmp / "02_origen.png"
            res["origen_nd"] = chart_divergente(
                imgs["origen"], filas_o, nivel_o)

    # ---- Demandas (§7) — fila del agregado de industria
    if "Demandas" in hojas:
        A, B, bloque = parse_demandas(wb["Demandas"])
        res["demandas_A"], res["demandas_B"], res["bloque_B"] = A, B, bloque
        if A and None not in A.values():
            imgs["dem_a"] = tmp / "03_demandas.png"
            chart_pastel(imgs["dem_a"], [
                ("Demanda intermedia", A["Demanda intermedia"], MORADO),
                ("Demanda final", A["Demanda final"], GRIS_BARRA)])
        if B and None not in B.values():
            imgs["dem_b"] = tmp / "04_componentes.png"
            chart_pastel(imgs["dem_b"], [
                ("Consumo privado", B["Consumo privado"], MORADO),
                ("Exportaciones", B["Exportaciones"], GRIS_BARRA)])

    # ---- Clientes (§8)
    if "Clientes" in hojas:
        _titulo_cl, cl, cresto = parse_clientes(wb["Clientes"])
        if cl:
            res["clientes_filas"], res["clientes_resto"] = cl, cresto
            # las denominaciones vienen como "316213 - Fabricación de...":
            # se separan en columnas de código y texto, como en Proveedores
            tabla = []
            for d, p in cl:
                m = re.match(r"^(\d{2,6})\s*[-–—]\s*(.+)$", d)
                cod, den = (m.group(1), m.group(2)) if m else ("", d)
                tabla.append((cod, den, p))
            res["clientes_cod"] = list(tabla)     # Top 10 sin Resto, para el mapa
            if cresto:
                tabla.append(("", cresto[0], cresto[1]))
            nivel_c = NIVEL_SCIAN.get(
                max((len(c) for c, *_ in tabla if c), default=6),
                "Código SCIAN")
            imgs["clientes"] = tmp / "05_clientes.png"
            chart_tabla(imgs["clientes"], tabla, True, nivel_c)

    # ---- VAB (§9) — componentes del valor de la producción, con los pesos
    if "VAB" in hojas:
        pct, absol = parse_vab(wb["VAB"])
        res["vab_pct"], res["vab_abs"] = pct, absol
        if {"Insumos", "VAB"} <= pct.keys():
            imgs["vab"] = tmp / "06_vab.png"
            # los absolutos vienen del bloque A; si esa hoja no los trae (Excel
            # de referencia en formato compacto), la gráfica va solo con %
            con_pesos = {"Insumos", "VAB"} <= absol.keys()
            vbp_mdp = absol.get("VBP") or (absol.get("Insumos", 0)
                                           + absol.get("VAB", 0))
            res["vab_vbp_mdp"] = vbp_mdp if con_pesos else None
            chart_vab(imgs["vab"],
                      [("Insumos", absol.get("Insumos"), pct["Insumos"], MORADO),
                       ("Valor agregado bruto", absol.get("VAB"), pct["VAB"],
                        GRIS_BARRA)],
                      ("Valor de la producción", vbp_mdp,
                       pct.get("VBP", 100.0)),
                      con_pesos)

    # ---- Comparativos (PLAN_EQUIPO.md 5.2) — hoja del EQUIPO EXCEL. Si no
    # existe, las dos páginas que la usan quedan marcadas como pendientes.
    comp = parse_comparativos(wb["Comparativos"]) if "Comparativos" in hojas else {}
    res["comparativos"] = comp
    if comp.get("A"):
        imgs["origen_comp"] = tmp / "07_origen_comparativo.png"
        chart_apiladas_h(imgs["origen_comp"], comp["A"])
    if comp.get("B"):
        imgs["vbp_ins"] = tmp / "08_vbp_insumos.png"
        imgs["vbp_vab"] = tmp / "09_vbp_vab.png"
        chart_columnas(imgs["vbp_ins"], comp["B"], 1, AZUL_CLARO)
        chart_columnas(imgs["vbp_vab"], comp["B"], 2, DURAZNO)

    # ---- Nombre para la prosa (PLAN_EQUIPO.md 7: texto adaptativo)
    IND = nombre_industria(nombre_act, es_agregado,
                           nombre_desde_validacion(wb) or industria_legible)
    IND_C = IND[0].upper() + IND[1:]
    # clientes sin código, para las oraciones de las secciones 6 y 8
    cl_nombres = [sin_codigo(d) for d, _p in res.get("clientes_filas", [])]
    cl_con_pct = [f"{sin_codigo(d)} ({f1(p)}%)" for d, p in res.get("clientes_filas", [])]

    # ---- Mapa de encadenamientos (sección 1): mismas filas que las tablas de
    # proveedores y clientes, mismos porcentajes que las páginas de origen,
    # valor agregado y demandas. Sin InsTot o sin Clientes no hay mapa.
    mapa_sin = []
    if res.get("instot_filas") and res.get("clientes_cod"):
        unidades = unidades_instot(wb["InsTot"]) if "InsTot" in hojas else []
        nivel_u = NIVEL_SCIAN.get(
            max((len(u.split("-")[0].strip()) for u in unidades), default=0),
            "Código SCIAN")
        B = res.get("demandas_B")
        demanda_final = ([("Consumo privado", B["Consumo privado"]),
                          ("Exportaciones", B["Exportaciones"])]
                         if B and None not in B.values() else [])
        if not demanda_final:
            mapa_sin.append("Consumo privado y Exportaciones (Demandas, bloque D)")
        resumen = []
        pct = res.get("vab_pct", {})
        if {"Insumos", "VAB"} <= pct.keys():
            resumen.append(("Valor de la producción",
                            f"Insumos {f1(pct['Insumos'])}%\n"
                            f"Valor agregado {f1(pct['VAB'])}%"))
        else:
            mapa_sin.append("insumos y valor agregado (VAB)")
        # El resumen central se queda SOLO con el par que explica la producción
        # (insumos y valor agregado, los dos sobre el valor de la producción).
        # El origen nacional/importado y el destino de la producción tienen su
        # propia página en el documento y aquí solo añadían bases distintas
        # (dueño del repo, 25 sep 2026).
        A = res.get("demandas_A")
        destino = ((A["Demanda intermedia"], A["Demanda final"])
                   if A and None not in A.values() else None)
        imgs["mapa"] = tmp / "00_mapa_encadenamientos.png"
        resto_prov = res.get("instot_resto")
        resto_cli = res.get("clientes_resto")
        chart_mapa(imgs["mapa"], res["instot_filas"], (IND_C, unidades, nivel_u),
                   res["clientes_cod"], demanda_final, resumen, destino,
                   resto_prov=resto_prov[1] if resto_prov else None,
                   resto_cli=resto_cli[1] if resto_cli else None)
        for etiqueta, valor in (("proveedores", resto_prov), ("clientes", resto_cli)):
            if not valor:
                mapa_sin.append(f"la fila Resto de {etiqueta}: el bloque no cierra en 100")

    # ---- Word: estructura de la maqueta (PLAN_EQUIPO.md 6, tarea 1)
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Inches(8.5), Inches(11)
    for m_ in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
        setattr(sec, m_, Inches(0.5))
    estilo_base(doc, f"Encadenamientos productivos y generación de valor: {IND}")
    provisionales, pendientes = [], []

    # Si la carpeta graficas/ es de varias industrias, sus PNG son de otra: se
    # usan los dibujos propios, que sí traen los datos de ESTA industria.
    png_compartidos = graficas_compartidas(xls)

    def grafica(clave, ancho):
        """Inserta el PNG del Excel o el respaldo propio. True si fue respaldo."""
        ruta, prov = imagen_para(clave, xls, imgs, png_compartidos)
        if not ruta:
            return None
        foto(doc.add_paragraph(), ruta, ancho)
        if prov:
            provisionales.append(clave)
        return prov

    def cierre(prov, claves):
        fuente(doc)
        if prov:
            nota_provisional(doc, claves, png_compartidos)

    def marcar_pendiente(motivo):
        pendientes.append(motivo)
        pendiente(doc, motivo)

    SIN_COMP = ("requiere la hoja «Comparativos» del Excel MIP, que produce el "
                "EQUIPO EXCEL; ver PLAN_EQUIPO.md, 5.2")

    # 1. Encadenamientos productivos + mapa de encadenamientos
    encabezado(doc, "Encadenamientos productivos y generación de valor")
    parrafo(doc, f"Las cadenas de valor* se refieren a las interacciones productivas "
            f"que tiene {IND} con otras actividades económicas, es decir, muestran "
            "cómo la producción de una industria es utilizada como insumo en otras "
            "industrias, lo cual permite analizar la estructura productiva, la "
            "composición de insumos nacionales e importados y el destino de la "
            "producción.")
    parrafo(doc, "A continuación, se presenta un diagrama del proceso de producción "
            f"de {IND}, donde la columna izquierda muestra los principales proveedores "
            "de insumos y la columna derecha, sus principales clientes. Es importante "
            f"señalar que, dentro de las actividades que conforman {IND} se compran y "
            "se venden insumos entre ellas para sus procesos de producción.")
    titulo_grafica(doc, "Mapa de encadenamientos de la industria", None)
    if "mapa" in imgs:
        foto(doc.add_paragraph(), imgs["mapa"], MAPA_ANCHO)
        fuente(doc)
        incluidas.append("Mapa de encadenamientos")
    else:
        marcar_pendiente("falta la hoja InsTot o la hoja Clientes en el Excel MIP; "
                         "sin ellas no se puede armar el mapa de encadenamientos")
    nota_pie(doc, NOTA_MIP)
    salto_pagina(doc)

    # 2. Proveedores estratégicos
    encabezado(doc, "Proveedores estratégicos")
    parrafo(doc, f"El proceso productivo de {IND} requiere diversos insumos clave. A "
            "continuación, se identifican las principales actividades económicas que "
            "abastecen a la industria y la concentración de proveedores estratégicos "
            "vinculados a su cadena de valor.")
    if res.get("instot_filas"):
        top = res["instot_filas"][:4]
        # La oración dice cuántas actividades son ("de las siguientes cuatro
        # actividades"), para que se entienda sola (responsable, 24 sep 2026).
        cuantas = ("de la siguiente actividad" if len(top) == 1
                   else f"de las siguientes {NUMERO_EN_LETRA[len(top)]} actividades")
        parrafo(doc, f"El {f1(sum(p for *_, p in top))}% del total de insumos "
                f"requeridos para su producción proviene {cuantas}: "
                f"{lista_y(d for _, d, _ in top)}.")
        titulo_grafica(doc, f"Proveedores estratégicos de {IND}")
        cierre(grafica("instot", 7.0), ["instot"])
        incluidas.append("Proveedores estratégicos")
    else:
        marcar_pendiente("falta la hoja InsTot en el Excel MIP")
    salto_pagina(doc)

    # 3. Integración nacional e importada
    encabezado(doc, "Integración nacional e importada de insumos")
    fo = res.get("origen_filas")
    di = df = None
    if fo:
        tot = fo[0]
        txt = ""
        if es_num(tot[3]) and es_num(tot[4]):
            txt = (f"De los insumos totales requeridos por {IND}, el {f1(tot[3])}% "
                   f"fueron de origen nacional y el {f1(tot[4])}% importados.")

        def con_nivel(cod, con, extra=""):
            nivel = NIVEL_SCIAN.get(len(cod), "Código SCIAN")
            return f"{con[0].lower() + con[1:]} ({nivel} {cod}{extra})"
        # Tres proveedores de los diez principales de la tabla: bienes por
        # delante, sin servicios de empleo (ver proveedores_destacados). Si
        # los tres son 100% nacionales se dice así, como en la maqueta; si no,
        # cada uno lleva su porcentaje y la oración dice de qué conjunto salen.
        destacados = proveedores_destacados(fo[1:11])
        if destacados and all(n >= 99.95 for _c, _con, n in destacados):
            txt += (" Destacan por ser 100% insumos nacionales: "
                    + lista_y(con_nivel(c, con) for c, con, _n in destacados) + ".")
        elif destacados:
            sujeto = ("Entre los bienes utilizados como insumos, los de mayor "
                      "contenido nacional fueron: "
                      if all(es_bien(c) for c, _con, _n in destacados)
                      else "Entre sus insumos, los de mayor contenido nacional fueron: ")
            txt += (" " + sujeto
                    + lista_y(con_nivel(c, con, f", {f1(n)}%")
                              for c, con, n in destacados) + ".")
        parrafo(doc, txt.strip())
        titulo_grafica(doc, f"Integración nacional e importada de insumos de {IND}")
        cierre(grafica("origen", 7.0), ["origen"])
        if res.get("origen_nd"):
            nota_pie(doc, "n.d.: la fuente no reporta desglose nacional/importado "
                     "para esa actividad.")
        incluidas.append("Insumos nacionales e importados")
    else:
        marcar_pendiente("falta la hoja Origen en el Excel MIP")
    salto_pagina(doc)

    # 4. Comparativo de origen contra los agregados (hoja Comparativos, A)
    cmpA = comparar_con_agregados(comp["A"], 1) if comp.get("A") else None
    if cmpA and "origen_comp" in imgs:
        mayores, menores = cmpA
        if mayores and menores:
            rel = (f"mayor a la que generaron {lista_y(mayores)} y menor a la de "
                   f"{lista_y(menores)}")
        elif mayores:
            rel = f"mayor a la que generaron {lista_y(mayores)}"
        elif menores:
            rel = f"menor a la que generaron {lista_y(menores)}"
        else:
            rel = "similar a la de los agregados de referencia"
        parrafo(doc, f"La participación de los insumos nacionales que requirió {IND} "
                f"fue {rel} en sus procesos de producción.")
        titulo_grafica(doc, "Comparativo de insumos: nacionales e importados")
        cierre(grafica("origen_comp", 5.5), ["origen_comp"])
        incluidas.append("Comparativo de origen")
    else:
        titulo_grafica(doc, "Comparativo de insumos: nacionales e importados")
        marcar_pendiente(f"comparativo de origen; {SIN_COMP}")
    salto_pagina(doc)

    # 5. Generación de valor agregado (hoja Comparativos, B)
    encabezado(doc, "Generación de valor agregado")
    parrafo(doc, f"Otra forma de analizar el impacto económico de {IND}, a partir de "
            "la información contenida en la Matriz Insumo-Producto (MIP), consiste en "
            "calcular el valor total de la producción. Este se obtiene al sumar el "
            "valor de los insumos utilizados —tanto nacionales como importados— al "
            "valor agregado bruto generado por la actividad productiva de esta "
            "industria.")
    parrafo(doc, "El valor agregado bruto representa la riqueza que se genera durante "
            "el proceso de producción, y se distribuye en tres componentes "
            "principales: remuneraciones al trabajo, excedente bruto de operación "
            "(ganancias empresariales) e impuestos a la producción, netos de "
            "subsidios.")
    # Las dos fórmulas van juntas dentro de un recuadro (callout), en el orden
    # en que el texto las explica: primero la producción, luego el valor agregado.
    recuadro(doc, ["Valor de la producción = Demanda intermedia (insumos nacionales e "
                   "importados) + Valor agregado",
                   "Valor agregado = Remuneraciones + Ganancias (excedente bruto de "
                   "operación) + Impuestos netos de subsidios"])
    pct = res.get("vab_pct", {})
    txt = ""
    if {"Insumos", "VAB"} <= pct.keys():
        txt = (f"En {IND}, los insumos representaron el {f1(pct['Insumos'])}% del "
               f"valor de la producción y el valor agregado bruto* el {f1(pct['VAB'])}%.")
    cmpB = comparar_con_agregados(comp["B"], 2) if comp.get("B") else None
    if cmpB:
        mayores, menores = cmpB
        if mayores and menores:
            rel = f"mayor al que generaron {lista_y(mayores)} y menor al de {lista_y(menores)}"
        elif mayores:
            rel = f"mayor al que generaron {lista_y(mayores)}"
        elif menores:
            rel = f"menor al que generaron {lista_y(menores)}"
        else:
            rel = "similar al de los agregados de referencia"
        txt += f" El valor agregado que produjo {IND} fue {rel} en sus procesos de producción."
    if txt:
        parrafo(doc, txt.strip())
    titulo_grafica(doc, "Componentes del Valor de la producción",
                   "Porcentaje respecto al total del valor de la producción")
    if comp.get("B") and {"vbp_ins", "vbp_vab"} <= imgs.keys():
        t = doc.add_table(rows=1, cols=2)
        t.style = "Table Grid"          # con cuadrícula, como la tabla de la maqueta
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        t.autofit = False
        for col in t.columns:
            col.width = Inches(3.75)
        for celda in t.rows[0].cells:
            celda.width = Inches(3.75)
        prov_t = []
        for celda, (enc, clave) in zip(t.rows[0].cells,
                                       [("Insumos totales", "vbp_ins"),
                                        ("Valor agregado", "vbp_vab")]):
            p = celda.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r = p.add_run(enc)
            r.bold, r.font.name, r.font.size = True, "Arial", Pt(11)
            ruta, prov = imagen_para(clave, xls, imgs, png_compartidos)
            foto(celda.add_paragraph(), ruta, 3.4)
            if prov:
                prov_t.append(clave)
        provisionales.extend(prov_t)
        cierre(bool(prov_t), prov_t or ["vbp_ins"])
        incluidas.append("Componentes del valor de la producción")
    else:
        marcar_pendiente(f"componentes del valor de la producción; {SIN_COMP}")
    nota_pie(doc, NOTA_VAB)
    salto_pagina(doc)

    # 6. Encadenamientos hacia adelante: demanda final e intermedia
    encabezado(doc, "Encadenamientos hacia adelante: destino de la producción")
    A = res.get("demandas_A")
    if A and None not in A.values():
        di, df = A["Demanda intermedia"], A["Demanda final"]
        parrafo(doc, f"{IND_C} distribuye sus productos a distintos tipos de clientes. "
                f"Por una parte, el {f1(df)}% de su producción se destina al consumo "
                f"final, es decir, directamente al consumidor. Por otra, el {f1(di)}% "
                "se comercializa como insumo para otras actividades económicas, lo que "
                "se conoce como demanda intermedia**."
                + (f" En este último caso, su producción se utiliza en actividades "
                   f"como {lista_y(cl_nombres[:2])}, como se detallará más adelante."
                   if cl_nombres else ""))
        titulo_grafica(doc, f"Demanda final e intermedia de {IND}",
                       "Porcentaje respecto a la producción total")
        cierre(grafica("dem_a", 5.0), ["dem_a"])
        incluidas.append("Demanda final e intermedia")
    else:
        marcar_pendiente("falta la hoja Demandas o su bloque B en el Excel MIP")
    nota_pie(doc, NOTA_DI)
    salto_pagina(doc)

    # 7. Componentes de la demanda final
    encabezado(doc, "Componentes de la demanda final")
    B = res.get("demandas_B")
    if B and None not in B.values() and df is not None:
        exp, cp = B["Exportaciones"], B["Consumo privado"]
        if exp < 0.05:
            reparto = "correspondió en su totalidad al consumo privado de los hogares"
        elif cp < 0.05:
            reparto = "correspondió en su totalidad a las exportaciones"
        else:
            reparto = (f"esta se distribuyó en {f1(exp)}% a las exportaciones y "
                       f"{f1(cp)}% al consumo privado de los hogares")
        parrafo(doc, "Como se mostró en la gráfica anterior, la demanda final* fue de "
                f"{f1(df)}% y {reparto}.")
        parrafo(doc, "El consumo privado se refiere al consumo que realizan las familias "
                "de manera directa en los hogares, mientras que las exportaciones son "
                "las ventas de la producción nacional al resto del mundo.")
        titulo_grafica(doc, f"Componentes de la demanda final de {IND}",
                       "Porcentaje respecto al total de la demanda final")
        cierre(grafica("dem_b", 5.0), ["dem_b"])
        incluidas.append("Componentes de la demanda final")
    else:
        marcar_pendiente("falta la hoja Demandas o su bloque de composición simplificada")
    nota_pie(doc, NOTA_DF)
    salto_pagina(doc)

    # 8. Clientes estratégicos
    encabezado(doc, "Clientes estratégicos de la demanda intermedia")
    if res.get("clientes_filas"):
        parte = (f"destinando el {f1(di)}% de su producción a la demanda intermedia"
                 if di is not None else "destinando parte de su producción a la demanda intermedia")
        parrafo(doc, f"Como se mencionó anteriormente, {IND} también participa como "
                f"proveedora de insumos para otras actividades económicas, {parte}. "
                f"Este porcentaje corresponde principalmente a {lista_y(cl_con_pct[:3])}. "
                "La distribución de esta demanda se presenta en la siguiente tabla.")
        titulo_grafica(doc, f"Clientes estratégicos de {IND}",
                       "Porcentaje respecto al total de la demanda intermedia")
        cierre(grafica("clientes", 7.0), ["clientes"])
        incluidas.append("Clientes estratégicos")
    else:
        marcar_pendiente("falta la hoja Clientes en el Excel MIP")

    salida = outdir / f"{industria}_MIP2018_Reporte_graficas_estilo_Automotriz.docx"
    doc.save(salida)

    # §11 — antiesqueleto: el docx debe existir y tener imágenes reales
    assert salida.exists() and salida.stat().st_size > 10000, "Word vacío"
    for k, p in imgs.items():
        assert p.exists() and p.stat().st_size > 1000, f"Gráfica vacía: {k}"

    # ---- §12 + validación
    print("=" * 64)
    print("1. Word generado correctamente.")
    print(f"2. Actividad procesada: {actividad or nombre_act}")
    print("3. Gráficas incluidas: " + "; ".join(incluidas) + ".")
    print(f"4. Archivo: {salida.name}")
    print(f"5. Ruta: {salida.resolve()}")
    print(f"6. Nombre usado en la prosa: {IND}")
    if png_compartidos:
        print("7. ATENCIÓN: la carpeta graficas/ de este Excel la comparten varios "
              "MIP_*_Resultados.xlsx, así que sus PNG son de la última industria "
              "generada, no de ésta.")
        print(f"   Carpeta: {(xls.parent / 'graficas').resolve()}")
        print("   Este Word usa sus propios dibujos, con los datos correctos, y lo "
              "anota. Para tener las gráficas del Excel, vuelve a correr "
              "'python3 ejecutar.py' (opción 2): deja una carpeta por industria.")
    elif provisionales:
        print("7. Gráficas PROVISIONALES (no hay PNG del Excel en graficas/): "
              + ", ".join(IMAGENES_EXCEL[c] for c in dict.fromkeys(provisionales)))
    if pendientes:
        print("8. Páginas PENDIENTES: " + " | ".join(pendientes))
    if mapa_sin:
        print("9. Mapa de encadenamientos SIN estas cifras (no están en el Excel): "
              + "; ".join(mapa_sin))
    avisos = validar(res)
    if avisos:
        print("-" * 64)
        print("ADVERTENCIAS DE VALIDACIÓN (datos NO modificados, motor-only):")
        for a in avisos:
            print("  • " + a)
    print("=" * 64)
    return salida


if __name__ == "__main__":
    sys.exit(main())
