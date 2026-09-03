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
    python3 reporte_mip.py resultados/MIP_por_industria/MIP_cerveza_Resultados.xlsx
        Con ruta: genera solo ese reporte
        (opcionales: --industria Cerveza --outdir .)

ESPECIFICACIÓN OPERATIVA (auto-prompt), sobre el prompt original:
  §2  Estructura: portada + 6 páginas, una gráfica por página, con
      texto interpretativo,
      título en negritas, "(Porcentaje)", gráfica y fuente al pie EXACTA:
      "Fuente: Elaborado con base en la MIP, base 2018."
  §3  Carta vertical, márgenes 0.65", Arial; morado #7A2E8E, grises
      #D9D9D9 / #BFBFBF, azul portada #17365D.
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
from matplotlib.patches import Rectangle

from openpyxl import load_workbook

from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.section import WD_SECTION
from docx.oxml.ns import qn

# ----------------------------------------------------------------------
# §3 — Constantes de diseño del prompt
# ----------------------------------------------------------------------
# Morado y rosa idénticos a las Chartsheets del Excel (prompt
# "PROMPT_graficas_excel"); el reporte debe verse igual que las del Excel.
MORADO = "#7030A0"
ROSA = "#D0ACBB"
GRIS_HDR = "#D9D9D9"
GRIS_BARRA = "#BFBFBF"
AZUL_PORTADA = "17365D"
GRIS_SUB = "444444"
FUENTE_PIE = "Fuente: Elaborado con base en la MIP, base 2018."
NIVEL_SCIAN = {2: "Sector", 3: "Subsector", 4: "Rama", 5: "Subrama", 6: "Clase"}

DPI = 200
ANCHO_IMG_IN = 7.2  # 8.5 - 2*0.65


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
# Word (§§2–3)
# ----------------------------------------------------------------------
def set_arial(doc):
    st = doc.styles["Normal"]
    st.font.name = "Arial"
    st.font.size = Pt(11)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), "Arial")


def p_texto(doc, texto, pt, bold=False, color=None, italic=False,
            align=WD_ALIGN_PARAGRAPH.LEFT, space_after=6):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_after = Pt(space_after)
    r = p.add_run(texto)
    r.font.name = "Arial"
    r.font.size = Pt(pt)
    r.bold = bold
    r.italic = italic
    if color:
        r.font.color.rgb = RGBColor.from_string(color)
    return p


def salto_pagina(doc):
    doc.paragraphs[-1].add_run().add_break(WD_BREAK.PAGE)


def pagina_grafica(doc, interpretativo, titulo, img, notas=(),
                   unidades="(Porcentaje)"):
    p_texto(doc, interpretativo, 11, space_after=10)
    p_texto(doc, titulo, 15, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER,
            space_after=2)
    p_texto(doc, unidades, 10, align=WD_ALIGN_PARAGRAPH.CENTER,
            space_after=8)
    if img and Path(img).exists():
        doc.add_picture(str(img), width=Inches(ANCHO_IMG_IN))
        doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    for nota in notas:
        p_texto(doc, nota, 8.5, color="595959", space_after=2)
    p_texto(doc, FUENTE_PIE, 9, space_after=0)


def pagina_omitida(doc, titulo, motivo):
    """§11: hoja faltante → se omite la gráfica y se explica."""
    p_texto(doc, titulo, 15, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER,
            space_after=8)
    p_texto(doc, f"No se incluyó esta gráfica: {motivo}", 11, italic=True)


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
    return w


# ----------------------------------------------------------------------
# Programa principal
# ----------------------------------------------------------------------
def elegir_excels(raiz):
    """Sin argumento: busca los Excel MIP generados por ejecutar.py y
    pregunta cuál convertir (menú estilo ejecutar.py). Si la misma
    industria está en dos carpetas, se queda la más reciente."""
    cands = sorted(raiz.glob("resultados/MIP_por_industria/MIP_*_Resultados.xlsx"))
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
    industria_legible = industria.replace("_", " ").strip()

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
    # "art" va después de "de la ...": sin artículo inicial y con minúscula
    art = re.sub(r"^la\s+", "", nombre_act, flags=re.I)
    art = art[0].lower() + art[1:] if art else industria_legible
    nota_agregado = ("Nota: los datos corresponden al agregado de la industria "
                     "(suma de sus unidades SCIAN).") if es_agregado else None
    notas_base = [nota_agregado] if nota_agregado else []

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

    # ---- Word (§2)
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Inches(8.5), Inches(11)
    for m_ in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
        setattr(sec, m_, Inches(0.65))
    set_arial(doc)

    # Portada
    p_texto(doc, "", 11, space_after=120)
    p_texto(doc, nombre_act, 20, bold=True, color=AZUL_PORTADA,
            align=WD_ALIGN_PARAGRAPH.CENTER, space_after=10)
    p_texto(doc, "Gráficas de cadenas de valor con base en la MIP 2018", 13,
            color=GRIS_SUB, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=28)
    p_texto(doc,
            f"Este documento replica, con datos de {xls.name}, el estilo de "
            "las gráficas de cadenas de valor del documento de referencia de "
            "la industria automotriz. Se presentan proveedores de insumos, "
            "composición por origen, destino de la producción, clientes y "
            "estructura productiva.", 11)

    def nueva_pagina():
        salto_pagina(doc)

    # P2 — Proveedores (§5)
    nueva_pagina()
    if "instot" in imgs:
        f_ = res["instot_filas"]
        interp = (f"La gráfica presenta las actividades proveedoras de insumos "
                  f"para {nombre_act}. Destaca {f_[0][1]} con {f1(f_[0][2])} %, "
                  f"seguida por {f_[1][1]} y {f_[2][1]}, con {f1(f_[1][2])} y "
                  f"{f1(f_[2][2])} %, respectivamente.")
        pagina_grafica(doc, interp,
                       f"Principales proveedores de insumos de la {art}",
                       imgs["instot"], notas_base)
        incluidas.append("Proveedores de insumos")
    else:
        pagina_omitida(doc, f"Principales proveedores de insumos de la {art}",
                       "falta la hoja InsTot en el Excel.")

    # P3 — Origen (§6)
    nueva_pagina()
    if "origen" in imgs:
        tot_o = res["origen_filas"][0]
        if es_num(tot_o[3]) and es_num(tot_o[4]):
            interp = (f"Del total de insumos de {nombre_act}, el {f1(tot_o[3])} % "
                      f"es de origen nacional y el {f1(tot_o[4])} % es importado. "
                      "La gráfica muestra esa composición para los principales "
                      "insumos.")
        else:
            interp = ("La composición por origen de los insumos permite "
                      "distinguir la participación nacional e importada dentro "
                      f"de los principales proveedores de {nombre_act}.")
        notas = list(notas_base)
        if res.get("origen_nd"):
            notas.append("n.d.: la fuente no reporta desglose nacional/"
                         "importado para esa actividad.")
        pagina_grafica(doc, interp,
                       f"Principales insumos nacionales e importados de la {art}",
                       imgs["origen"], notas)
        incluidas.append("Insumos nacionales e importados")
    else:
        pagina_omitida(doc,
                       f"Principales insumos nacionales e importados de la {art}",
                       "falta la hoja Origen en el Excel.")

    # P4 — Demanda intermedia y final (§7A)
    nueva_pagina()
    A = res.get("demandas_A")
    if A and "dem_a" in imgs:
        di, df = A["Demanda intermedia"], A["Demanda final"]
        destino = "la demanda final" if df >= di else "la demanda intermedia"
        interp = (f"La producción de {nombre_act} se orienta principalmente a "
                  f"{destino}: la demanda final representa {f1(df)} % y la "
                  f"demanda intermedia {f1(di)} %.")
        pagina_grafica(doc, interp,
                       f"Demanda intermedia y final de la {art}", imgs["dem_a"],
                       notas_base)
        incluidas.append("Demanda intermedia y final")
    else:
        pagina_omitida(doc, f"Demanda intermedia y final de la {art}",
                       "falta la hoja Demandas o su bloque A.")

    # P5 — Componentes de la demanda final (§7B)
    nueva_pagina()
    B = res.get("demandas_B")
    if B and "dem_b" in imgs:
        interp = ("En la composición simplificada de la demanda final, el "
                  f"consumo privado representa {f1(B['Consumo privado'])} % y "
                  f"las exportaciones {f1(B['Exportaciones'])} %.")
        pagina_grafica(doc, interp,
                       f"Componentes de la demanda final de la {art}",
                       imgs["dem_b"], notas_base)
        incluidas.append("Componentes de la demanda final")
    else:
        pagina_omitida(doc, f"Componentes de la demanda final de la {art}",
                       "falta la hoja Demandas o un bloque comparable.")

    # P6 — Clientes (§8)
    nueva_pagina()
    if "clientes" in imgs:
        c_ = res["clientes_filas"]
        interp = ("Entre los principales clientes de la demanda intermedia "
                  f"destacan {c_[0][0]} ({f1(c_[0][1])} %), seguido de "
                  f"{c_[1][0]} ({f1(c_[1][1])} %).")
        pagina_grafica(doc, interp,
                       f"Principales clientes de la {art} (demanda intermedia)",
                       imgs["clientes"], notas_base)
        incluidas.append("Principales clientes")
    else:
        pagina_omitida(doc,
                       f"Principales clientes de la {art} (demanda intermedia)",
                       "falta la hoja Clientes en el Excel.")

    # P7 — Componentes del valor de la producción (§9)
    nueva_pagina()
    pct = res.get("vab_pct", {})
    titulo_vab = f"Componentes del valor de la producción de la {art}"
    if "vab" in imgs:
        interp = ("La estructura productiva muestra que los insumos "
                  f"representan {f1(pct['Insumos'])} % del valor de la "
                  f"producción y el valor agregado bruto representa "
                  f"{f1(pct['VAB'])} %.")
        vbp = res.get("vab_vbp_mdp")
        if vbp:
            interp += (f" En conjunto, el valor de la producción de la {art} "
                       f"sumó {vbp:,.1f} millones de pesos.")
        pagina_grafica(doc, interp, titulo_vab, imgs["vab"], notas_base,
                       unidades=("(Millones de pesos y porcentaje)" if vbp
                                 else "(Porcentaje)"))
        incluidas.append("Componentes del valor de la producción")
    else:
        pagina_omitida(doc, titulo_vab,
                       "falta la hoja VAB o su bloque de porcentajes.")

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
