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
  Después, el capítulo de Censos Económicos (29 sep 2026, prompt 05 y maqueta
  documentos/Maqueta Cemento26.docx; función capitulo_censos): doce secciones
  de los 12 indicadores de resultados/<Industria>/Indicadores_CE/, una por
  página. Lee dos cifras (indicadores 08 y 09) y, desde el 19 oct 2026, los
  campos de la hoja Oraciones del Excel 01 (E11, decisión C-9): la etapa 1
  decide la comparación y escribe un valor por oración; aquí solo se pone
  ese valor en la plantilla de la maqueta. El resto son PNG de
  Indicadores_CE/graficas/ y textos fijos. Si falta la hoja o un valor, la
  oración lleva [PENDIENTE]. Detalle junto a la función.
  Las gráficas se toman de graficas/<nombre>.png junto al Excel (las deja el
  EQUIPO EXCEL, PLAN_EQUIPO.md 5.3). Si falta una, la página lleva un marcador
  [PENDIENTE] en su lugar: desde el 27 sep 2026 este programa ya NO dibuja
  respaldos provisionales.
  PNG TEMPORALES (acuerdo Lázaro–Alejandro, 20 oct 2026, petición de la
  tutora de no entregar carpetas de gráficas): las carpetas graficas/ del MIP
  y de Indicadores_CE/ son de trabajo. Si no existen cuando corre este paso,
  se vuelven a dibujar llamando a las MISMAS funciones de motores/ que usa el
  paso 1 (graficas_png.exportar_graficas, comparativos.png_origen_comparativo
  y graficas_ce.generar_graficas_ce), que leen las hojas del Excel y no
  calculan nada: el PNG resultante es idéntico byte por byte (comprobado con
  SHA-256 el 20 oct 2026 en las 20 gráficas de Calzado). Cuando el Word quedó
  guardado con todas sus gráficas, las dos carpetas se borran y la consola
  deja la huella SHA-256 de cada carpeta para que una corrida posterior se
  pueda cotejar. Funciones: png_temporales_mip, png_temporales_ce,
  huella_png y borrar_png_temporales. El mapa de encadenamientos de la sección 1 es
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
ORIGEN DE LOS DATOS (acuerdo con la tutora, 28 sep 2026: toda cifra debe
poder rastrearse hasta la base del INEGI y cada decisión justificarse con
su sentido económico). Cadena completa: MIP18Completa.xlsx (INEGI, Matriz
de Insumo-Producto 2018, producto por producto, millones de pesos a precios
básicos) → etapa 1 (ejecutar.py y motores/, EQUIPO EXCEL) → Excel MIP de la
industria → este programa, que solo lee. Detalle por sección y la tabla
completa en prompts/03_Reporte_Word.md, "Origen de cada cifra del Word", y
en PLAN_EQUIPO.md, sección 11. Lo que este programa lee del Excel MIP:
  §5  InsTot, último bloque. Col A código SCIAN, col B concepto, col C %.
      Etapa 1: columna de la industria en la matriz Total; base = insumos
      totales (fila UETONI) menos el comercio (43/46), porque en la MIP el
      comercio es un margen de distribución y no un insumo que se
      transforme. Lectura económica: de quién compra la industria.
  §6  Origen, último bloque, desde la fila "Total ajustado (sin comercio)":
      col C total (millones de pesos), col D Nacional %, col E Importada %.
      Etapa 1: matrices Doméstica (UON) e Importada (UOIET) sobre el total
      de la matriz Total, sin comercio. Lectura: cuánto de lo que compra se
      produce en México. Filas sin desglose → "n.d." con nota, nunca 0.0.
  §7  Demandas, fila del agregado (última de cada bloque). Etapa 1: fila de
      la industria en la matriz Doméstica, sin ajuste de comercio.
      Bloque B de la hoja ("Con FBKF y VarExist — sobre la utilización de
      la producción", base UPPB) → DI y DF, que el código llama "A".
      Bloque D ("Composición simplificada", base CP + CG + P.6) → Consumo
      privado y Exportaciones, que el código llama "B"; si falta, el C.
      La columna de consumo del bloque D es CP + CG; el Word la nombra
      "consumo privado y de gobierno" (decisión del 3 oct 2026). Lectura: a dónde va la producción.
  §8  Clientes, último bloque, desde "DI - Demanda intermedia ajustada":
      col A "código - denominación", col B %. Etapa 1: fila de la industria
      en la matriz Doméstica, columnas de demanda intermedia, sin comercio.
      Lectura: qué actividades compran su producción como insumo.
  §9  VAB, bloque "B. Porcentajes": filas Insumos, VAB y VBP, última
      columna (agregado). Etapa 1: Insumos = UETONI y VAB = B.1bV de la
      matriz Total; VBP = Insumos + VAB (no P.1, que incluye impuestos netos
      sobre productos). El bloque "A. Valores absolutos" solo se usa para
      validar en consola. Lectura: cuánto de cada peso producido es valor
      nuevo (remuneraciones, excedente e impuestos a la producción) y
      cuánto se paga a proveedores.
  §9b Comparativos (etapa 1, motores/comparativos.py): bloque A, col B
      Insumos nacionales %; bloque B, col C Valor agregado bruto %; en los
      dos, col D "Comparación con la industria" (mayor/menor/igual) para las
      oraciones de las secciones 4 y 5. Los cuatro agregados salen de las
      hojas de nivel Sector de la MIP.
  §9c Validacion: fila "Nombre editorial", col B (nombre para la prosa,
      escrito por la etapa 1 desde motores/catalogo_industrias.py; tarea
      W6, PLAN_EQUIPO.md 5.5). Si la celda falta o está vacía, respaldo:
      fila "Industria", col B, con el nombre adaptativo, y aviso en consola.
  EL WORD NO CALCULA NADA (contrato del 28 sep 2026, PLAN_EQUIPO.md 5.4;
  tarea W2, 1 oct 2026). Lo que antes derivaba aquí lo escribe la etapa 1:
    - sección 2, "El X%": fila "Principales proveedores" de InsTot;
    - mapa: filas "Mapa: resto desde el séptimo" y "Mapa: total" de InsTot
      y de Clientes, y columna "Total" del bloque D de Demandas;
    - sección 3, terna de proveedores: columna "Destacado" de Origen;
    - secciones 4 y 5, mayor/menor/igual: columna D de Comparativos.
  Solo quedan dos reglas de redacción, que no producen cifras: "100%"
  cuando los tres destacados traen Nacional = 100.0 y "en su totalidad"
  cuando un componente del bloque D vale 0.0, tal como vienen del Excel.
  Si un campo falta, la cifra o la comparación se omite, la página lleva
  [PENDIENTE] y la consola lo dice; nunca se sustituye con un cálculo.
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

# Mensajes de consola legibles (consola.py, archivo COMPARTIDO en la raíz; no
# necesita instalar nada). Si alguien copió solo este archivo, se le dice qué falta.
try:
    sys.path.insert(0, str(Path(__file__).resolve().parent))
    import consola as con
except ImportError:
    print("ERROR: falta el archivo consola.py junto a reporte_mip.py.")
    print("       Copia la carpeta completa del programa (o vuelve a descargar el ZIP).")
    sys.exit(1)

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
    ajuste de comercio. OJO con las letras: "A" de este código = bloque B de la
    hoja (base UPPB, la producción) con Demanda intermedia y Demanda final; "B"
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
    # §7A — "Con FBKF y VarExist — sobre la utilización de la producción"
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
    carpeta = Path(__file__).resolve().parent / "motores"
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
# para la industria. Para comercio y servicios ese acuerdo usa otros cortes:
# pendiente C-10 del prompt 05.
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

# Secciones de la maqueta que no entran ahora (se avisan en consola).
SECCIONES_CE_FUERA = ("número de unidades económicas 2003-2025",
                      "puestos de trabajo e índice de personal ocupado",
                      "mujeres en la economía total y otros sectores",
                      "evolución del personal ocupado por sexo 2003-2023")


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


def personal_por_sexo_ce(carpeta, agregado):
    """Indicador 09, hoja Tablas: renglón del agregado, columnas "Mujeres" y
    "Hombres". La hoja viene ordenada por la participación de las mujeres, así
    que el agregado puede caer en cualquier renglón: si el EQUIPO EXCEL agrega
    la columna "Nivel" (pendiente 9.25, c) se usa el renglón marcado
    "Agregado"; si no, el renglón cuya primera columna es exactamente la
    denominación del agregado. Devuelve ((mujeres, hombres) o None, motivo)."""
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

# Cómo se nombra cada estrato en la prosa (tamaño de la tabla de rangos más el
# rango de personal, como habla la maqueta: "pequeñas, medianas y grandes").
ESTRATO_PROSA = {
    "Hasta 2": "micro de hasta 2 personas",
    "3 a 5": "micro de 3 a 5 personas",
    "De 6 a 10": "micro de 6 a 10 personas",
    "De 11 a 50": "pequeñas (de 11 a 50 personas)",
    "De 51 a 250": "medianas (de 51 a 250 personas)",
    "De 251 y más": "grandes (de 251 y más personas)",
}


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


def estratos_prosa(valor):
    """'De 251 y más; De 51 a 250' → 'grandes (de 251 y más personas) y medianas
    (de 51 a 250 personas)'. Solo une textos en el orden en que vienen."""
    partes = [e.strip() for e in str(valor).split(";") if e.strip()]
    return lista_y([ESTRATO_PROSA.get(e, e.lower()) for e in partes])


def oracion_tendencia(valor, sujeto):
    """Plantilla de las secciones 2, 6 y 11 según el valor de la etapa 1:
    'creciente', 'decreciente', 'creciente con excepción de <estrato>' o 'sin
    tendencia'. None si el valor no es uno de esos (va [PENDIENTE])."""
    v = str(valor).strip()
    if v == "creciente":
        return f"Conforme aumenta el tamaño de las unidades económicas se incrementa {sujeto}."
    if v == "decreciente":
        return f"Conforme aumenta el tamaño de las unidades económicas disminuye {sujeto}."
    if v.startswith("creciente con excepción de "):
        e = v[len("creciente con excepción de "):].strip()
        return (f"Conforme aumenta el tamaño de las unidades económicas se incrementa {sujeto}, "
                f"con excepción de las unidades {ESTRATO_PROSA.get(e, e.lower())}, cuyo "
                "porcentaje es menor al del estrato anterior.")
    if v == "sin tendencia":
        return (f"{sujeto[0].upper()}{sujeto[1:]} no muestra una tendencia definida según el "
                "tamaño de las unidades económicas.")
    return None


def imagen_ce(clave, carpeta):
    """Ruta del PNG del EQUIPO EXCEL para el capítulo de Censos, o None."""
    png = carpeta / "graficas" / IMAGENES_CE[clave]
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


def capitulo_censos(doc, xls, industria, IND):
    """Escribe el capítulo de Censos Económicos al final del Word (decisión C-3
    del prompt 05: un solo Word por industria). Sigue la tabla "Estructura
    según la maqueta" del prompt 05, sección por sección, una por página.
    Devuelve un resumen para la consola: carpeta y Excel leídos, secciones
    incluidas, PNG que faltan, oraciones leídas de la hoja Oraciones (E11),
    oraciones que quedaron en [PENDIENTE] y otros pendientes."""
    info = {"carpeta": None, "leidos": [], "incluidas": [], "faltan_png": [],
            "oraciones": 0, "comparativas": 0, "pendientes": []}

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
            info["faltan_png"].append(IMAGENES_CE[clave])
            marcador(f"falta graficas/{IMAGENES_CE[clave]} junto a los Excel CE")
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

    # 1. Tamaño según el personal ocupado. Tabla de rangos: texto fijo (C-10).
    # Oración: hoja Oraciones, "Estratos que concentran producción y personal"
    # (E11). Gráfica: indicador 01, hoja TablasCon100.
    encabezado_ce(doc, "Tamaño según el personal ocupado")
    titulo_grafica(doc, "Rangos de personal ocupado para determinar el tamaño de los "
                        "establecimientos", None)
    tabla_rangos(doc)
    nota_centrada(doc, NOTA_RANGOS)
    nota_centrada(doc, FUENTE_RANGOS)
    oracion(R_CONCENTRACION,
            lambda v: (f"La producción bruta y el personal ocupado de {IND} se concentran "
                       f"en las unidades económicas {estratos_prosa(v)}."),
            "oración sobre en qué tamaños se concentran la producción bruta y el "
            "personal ocupado")
    titulo_grafica(doc, *titulo_grafica_ce("01", IND))
    grafica_ce("tamano", ANCHO_GRAFICA_CE)
    info["incluidas"].append("Tamaño según el personal ocupado")
    salto_pagina(doc)

    # 2. Tecnología digital (indicador 02, hoja Hoja1). Oración: tendencia de
    # la hoja Oraciones (E11).
    encabezado_ce(doc, "¿Quiénes utilizaron algún tipo de tecnología digital?")
    oracion(R_TEND_TIC, lambda v: oracion_tendencia(v, "el uso de tecnologías digitales"),
            "oración sobre cómo cambia el uso de tecnología digital según el "
            "tamaño de las unidades económicas")
    titulo_grafica(doc, *titulo_grafica_ce("02", IND))
    grafica_ce("tecnologia", ANCHO_GRAFICA_CE)
    info["incluidas"].append("Uso de tecnología digital")
    salto_pagina(doc)

    # 3. Tipo de tecnología (indicador 06, hoja Tablas). La base son las
    # unidades que SÍ usaron tecnología, no el total del estrato: las
    # unidades de la tabla lo dicen (advertencia guardada 4 del prompt 05).
    encabezado_ce(doc, "Tipo de tecnología digital utilizada")
    oracion((R_TIC_MAS, R_TIC_MAS_PCT),
            lambda nombre, pct: (f"La tecnología más utilizada fue «{nombre}», con el "
                                 f"{f1(pct)} por ciento.") if es_num(pct) else None,
            "oración con la tecnología más utilizada",
            "En la tabla siguiente se observa el grado de utilización tecnológica "
            "según el tamaño del establecimiento.")
    titulo_grafica(doc, *titulo_grafica_ce("06", IND))
    grafica_ce("tipos_tecnologia", ANCHO_TABLA_CE, NOTA_MULTIPLE)
    info["incluidas"].append("Tipo de tecnología digital")
    salto_pagina(doc)

    # 4. Ventas por internet (indicador 03, hoja Hoja1). Oración: estratos que
    # destacan según la hoja Oraciones (E11); "ninguno" si no hay.
    encabezado_ce(doc, "¿Quiénes realizaron ventas por internet?")
    oracion(R_VENTAS,
            lambda v: (f"Ningún tamaño de unidad económica destacó en ventas por internet "
                       f"respecto al conjunto de {IND}.") if str(v).strip() == "ninguno" else
                      (f"Las unidades económicas {estratos_prosa(v)} fueron las que "
                       "realizaron más ventas por internet."),
            "oración sobre qué tamaños de unidades económicas realizaron más "
            "ventas por internet")
    titulo_grafica(doc, *titulo_grafica_ce("03", IND))
    grafica_ce("ventas", ANCHO_GRAFICA_CE)
    info["incluidas"].append("Ventas por internet")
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
    else:
        marcador(f"oración de ingresos por internet: {motivo}")
    titulo_grafica(doc, *titulo_grafica_ce("08", IND))
    grafica_ce("ingresos_internet", ANCHO_GRAFICA_CE)
    info["incluidas"].append("Ingresos de las unidades que venden por internet")
    salto_pagina(doc)

    # 6. Financiamiento (indicador 04, hoja Hoja1). Oración: tendencia (E11).
    encabezado_ce(doc, "¿Quiénes obtuvieron financiamiento?")
    oracion(R_TEND_FIN,
            lambda v: oracion_tendencia(v, "la proporción de establecimientos que "
                                           "obtuvieron financiamiento"),
            "oración sobre cómo cambia la obtención de financiamiento según el "
            "tamaño de las unidades económicas")
    titulo_grafica(doc, *titulo_grafica_ce("04", IND))
    grafica_ce("financiamiento", ANCHO_GRAFICA_CE)
    info["incluidas"].append("Financiamiento")
    salto_pagina(doc)

    # 7. Fuentes de financiamiento (indicador 07, hoja Tablas). Base: las que
    # SÍ obtuvieron financiamiento (advertencia guardada 4). Oración: las
    # principales las eligió la etapa 1 (hoja Oraciones, E11).
    encabezado_ce(doc, "Fuentes de financiamiento")

    def oracion_fuentes(v):
        partes = [x.strip() for x in str(v).split(";") if x.strip()]
        if partes == ["ninguna"]:
            return (f"Ninguna fuente de financiamiento registró unidades económicas "
                    f"en {IND}.")
        if len(partes) == 1:
            return f"La fuente principal de financiamiento fue {partes[0]}."
        return f"Las fuentes principales de financiamiento fueron {lista_y(partes)}."

    oracion(R_FUENTES, oracion_fuentes,
            "oración con las principales fuentes de financiamiento")
    titulo_grafica(doc, *titulo_grafica_ce("07", IND))
    grafica_ce("fuentes_financiamiento", ANCHO_TABLA_CE, NOTA_MULTIPLE)
    info["incluidas"].append("Fuentes de financiamiento")
    salto_pagina(doc)

    # 8. Informalidad de las unidades (indicador 05, hoja Tabla). Sin cifra en
    # el texto: definición censal fija (C-8: solo unidades de hasta 5 personas).
    encabezado_ce(doc, "Establecimientos que operan bajo un esquema informal")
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

    # 10. Personal por estrato según sexo (indicador 10, hoja Final). Oración:
    # estratos con menor participación de mujeres, de la hoja Oraciones (E11).
    encabezado_ce(doc, "Personal ocupado por estratos, según sexo")

    def oracion_sexo(v):
        v = str(v).strip()
        if v == "todos":
            return ("La proporción de mujeres en el personal ocupado fue menor a la de los "
                    "hombres en todos los estratos de establecimientos.")
        if v == "ninguno":
            return ("La proporción de mujeres en el personal ocupado no fue menor a la de "
                    "los hombres en ningún estrato de establecimientos.")
        return (f"La proporción de mujeres en el personal ocupado fue menor a la de los "
                f"hombres en los estratos de unidades {estratos_prosa(v)}.")

    oracion(R_SEXO, oracion_sexo,
            "oración que compara la participación de mujeres y hombres en los estratos")
    titulo_grafica(doc, *titulo_grafica_ce("10", IND))
    grafica_ce("sexo_estrato", ANCHO_GRAFICA_CE)
    info["incluidas"].append("Personal ocupado por estratos, según sexo")
    salto_pagina(doc)

    # 11. Discapacidad (indicador 11, hoja Final). Oración: tendencia (E11).
    encabezado_ce(doc, "Establecimientos que contrataron personal ocupado con "
                       "discapacidad")
    oracion(R_TEND_DISC,
            lambda v: oracion_tendencia(v, "la proporción de establecimientos que "
                                           "contrataron personal con discapacidad"),
            "oración sobre cómo cambia la contratación de personal con "
            "discapacidad según el tamaño de las unidades económicas")
    titulo_grafica(doc, *titulo_grafica_ce("11", IND))
    grafica_ce("discapacidad", ANCHO_GRAFICA_CE)
    info["incluidas"].append("Contratación de personal con discapacidad")
    salto_pagina(doc)

    # 12. Personal informal según sexo (indicador 12, hoja Final, renglón
    # "Total de la actividad" de cada bloque, columnas "% Mujeres (del
    # personal informal)" y "% Hombres …"). Sin cifra en el texto.
    encabezado_ce(doc, "Personal ocupado que labora bajo un esquema informal, según sexo")
    parrafo(doc, INTRO_INFORMAL_PO)
    titulo_grafica(doc, *titulo_grafica_ce("12", IND))
    grafica_ce("informales_sexo", ANCHO_GRAFICA_CE)
    parrafo(doc, DEFINICION_INFORMAL, space_after=4)
    for c in CONDICIONES_INFORMAL:
        vineta(doc, c)
    info["incluidas"].append("Personal informal según sexo")
    if motivo_agr:
        info["pendientes"].append(f"agregado de la industria: {motivo_agr}")
    return info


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
        for con, v1, v2, cmp_txt in filas:
            if v1 is None or v2 is None:
                w.append(f"Comparativos {clave} ({nombre}) «{con}»: celda vacía, no se compara.")
            elif abs(v1 + v2 - 100) > 0.2:
                w.append(f"Comparativos {clave} ({nombre}) «{con}»: suma {v1 + v2:.1f} % (≠ 100).")
            if cmp_txt is not None and cmp_txt not in ("mayor", "menor", "igual"):
                w.append(f"Comparativos {clave} ({nombre}) «{con}»: la comparación "
                         f"«{cmp_txt}» no es mayor, menor ni igual; no se usa.")
    return w


# ----------------------------------------------------------------------
# Programa principal
# ----------------------------------------------------------------------
def buscar_excels_mip(raiz):
    """Excel MIP que dejó el paso 1 (ejecutar.py), ordenados por nombre. Si la
    misma industria está en dos carpetas, se queda la más reciente."""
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
    return sorted(por_nombre.values(), key=lambda p: p.name.lower())


def sin_excels_mip(raiz):
    """El paso 2 se corrió sin que el paso 1 haya dejado Excel MIP (le pasó a
    la tutora, 12 oct 2026). Explica la situación en un recuadro y ofrece
    correr el paso 1 completo aquí mismo (opción 3, todas las industrias).
    Devuelve la lista de Excel encontrados después, o termina el programa."""
    ejecutar = raiz / "ejecutar.py"
    solo_ce = sorted(d.parent.name for d in raiz.glob("resultados/*/Indicadores_CE")
                     if d.is_dir())
    # Cada elemento es un párrafo; consola.py lo parte al ancho del recuadro.
    if solo_ce:
        causa = ("En resultados/ hay carpetas de industria con sus indicadores de "
                 "Censos (" + ", ".join(solo_ce) + ") pero sin el Excel MIP: el "
                 "PASO 1 corrió con la opción 1 (solo Censos). El Word necesita "
                 "la opción 2 o 3.")
    elif (raiz / "resultados").is_dir():
        causa = ("La carpeta resultados/ existe pero no tiene ningún Excel MIP "
                 "(MIP_<industria>_Resultados.xlsx). El PASO 1 todavía no corrió "
                 "en esta copia del programa, o se borraron sus resultados.")
    else:
        causa = ("No existe la carpeta resultados/: el PASO 1 todavía no corrió "
                 "en esta copia del programa.")
    lineas = ["El reporte Word se arma con los Excel que fabrica el PASO 1 "
              "(python3 ejecutar.py), y aquí no hay ninguno.", "", causa, ""]
    if ejecutar.exists():
        lineas += ["Opciones:",
                   "  S) Correr ahora el PASO 1 completo (opción 3: Censos + MIP de "
                   "todas las industrias de datos/; tarda unos minutos) y seguir "
                   "con el Word.",
                   "  N) Salir. Lo corres tú con:  python3 ejecutar.py"]
    else:
        lineas += ["No encuentro ejecutar.py junto a este programa, así que no "
                   "puedo correr el PASO 1 desde aquí. Copia la carpeta completa "
                   "del programa y corre primero:  python3 ejecutar.py"]
    con.caja_alerta("No encontré ningún Excel MIP en resultados/", lineas)
    if not ejecutar.exists():
        sys.exit(1)
    resp = con.pregunta("¿Corro el PASO 1 ahora? [S/n] (Enter = S): ", "S")
    if resp.strip().lower() not in ("s", "si", "sí", "y"):
        con.nota("Sin Excel no hay Word. Corre 'python3 ejecutar.py' y luego "
                 "'python3 reporte_mip.py'.", sangria=3)
        sys.exit(1)
    con.paso("Corriendo el PASO 1 (python3 ejecutar.py, opción 3, todas las industrias)...")
    print()
    import subprocess
    # Se le contestan sus dos menús (3 = paquete completo; Enter = todas) por
    # la entrada estándar; su salida se ve tal cual en esta misma consola.
    proc = subprocess.run([sys.executable, str(ejecutar)], input="3\n\n",
                          text=True, cwd=str(raiz))
    print()
    lista = buscar_excels_mip(raiz)
    if proc.returncode != 0 or not lista:
        con.caja_alerta("El PASO 1 terminó sin dejar Excel MIP",
                        ["Revisa arriba el mensaje de ejecutar.py: ahí dice qué",
                         "faltó (datos, permisos o un error de cálculo). Cuando lo",
                         "resuelvas, vuelve a correr 'python3 reporte_mip.py'."],
                        color=con.ROJO)
        sys.exit(1)
    con.ok(f"PASO 1 terminado: {len(lista)} Excel MIP en resultados/. Sigo con el Word.")
    return lista


def avisar_excels_viejos(raiz, lista):
    """Si algún archivo de datos/ es más nuevo que los Excel MIP, el Word
    saldría de una corrida anterior a esos datos: se avisa, no se detiene."""
    datos = [f for f in (raiz / "datos").glob("*.xlsx") if f.is_file()]
    if not datos or not lista:
        return
    t_datos = max(f.stat().st_mtime for f in datos)
    viejos = [x for x in lista if x.stat().st_mtime < t_datos]
    if viejos:
        con.aviso(f"{len(viejos)} de {len(lista)} Excel MIP son anteriores a la última "
                  "modificación de datos/. Si cambiaste las bases, vuelve a correr "
                  "'python3 ejecutar.py' antes del Word.")


def elegir_excels(raiz):
    """Sin argumento: busca los Excel MIP generados por ejecutar.py y
    pregunta cuál convertir (menú estilo ejecutar.py)."""
    lista = buscar_excels_mip(raiz) or sin_excels_mip(raiz)
    avisar_excels_viejos(raiz, lista)
    con.seccion("¿De qué industria quieres el reporte Word?")
    print("  0) TODAS")
    for i, c in enumerate(lista, 1):
        print(f"  {i}) {c.relative_to(raiz)}")
    resp = con.pregunta("Escribe el número (Enter = TODAS): ", "")
    if resp.isdigit() and 1 <= int(resp) <= len(lista):
        return [lista[int(resp) - 1]]
    if resp not in ("", "0"):
        con.aviso(f"Opción '{resp}' no reconocida; se generarán TODAS.")
    return lista


def main():
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[1])
    ap.add_argument("excel", nargs="?",
                    help="Excel de resultados MIP (si se omite, muestra un menú)")
    ap.add_argument("--industria", help="Nombre para el archivo de salida")
    ap.add_argument("--outdir", default=None, help="Directorio de salida")
    args = ap.parse_args()

    con.portada("REPORTE WORD POR INDUSTRIA — Encadenamientos productivos y Censos",
                2, 2, "python3 reporte_mip.py (después de python3 ejecutar.py)")
    if FUENTE_SUSTITUTA:
        con.aviso("Tipografía: Arial no está instalada; las gráficas usan "
                  "Liberation Sans (métricamente idéntica). El Word declara Arial.")

    raiz = Path(__file__).resolve().parent
    if args.excel:
        excels = [Path(args.excel)]
        if not excels[0].exists():
            con.error(f"No existe el archivo: {excels[0]}")
            sys.exit(1)
        outdir = Path(args.outdir or ".")
    else:
        excels = elegir_excels(raiz)
        # sin argumento (p. ej. botón de play del editor) los Word van a
        # resultados/Reportes_Word, no al directorio desde donde se corrió
        outdir = Path(args.outdir) if args.outdir else raiz / "resultados" / "Reportes_Word"
        print()
        con.nota(f"Los Word se guardarán en: {outdir}", sangria=3)
    outdir.mkdir(parents=True, exist_ok=True)

    generados, marcador = [], []
    for i, xls in enumerate(excels, 1):
        # nombre de la industria tal como va en el archivo (MIP_<industria>_Resultados)
        m = re.match(r"MIP[_ ](.+?)[_ ]Resultados", xls.stem, re.I)
        etiqueta = nombre_limpio(m.group(1)) if m else xls.stem
        t0 = con.nivel(i, len(excels), f"{etiqueta}  ({xls.name})")
        generados.append(generar_reporte(xls, outdir,
                                         args.industria if len(excels) == 1 else None,
                                         marcador=marcador))
        con.fin_nivel(t0)
    # las imágenes ya quedaron incrustadas en los Word: el temporal sobra
    shutil.rmtree(outdir / "_charts_tmp", ignore_errors=True)
    con.completo(len(excels), f"{len(generados)} Word generado(s) en {outdir}")
    con.resumen(marcador, "RESUMEN DE LOS WORD")
    return 0


def generar_reporte(xls, outdir, industria_arg=None, marcador=None):
    """Genera el Word de UN Excel MIP y devuelve la ruta del .docx. Si se pasa
    `marcador` (lista), le agrega (industria, estado, detalle) para el resumen
    final de la consola: 'ok', 'aviso' si quedó algún [PENDIENTE] o
    advertencia, 'error' nunca aquí (un error de verdad detiene el programa)."""
    tmp = outdir / "_charts_tmp"; tmp.mkdir(exist_ok=True)

    wb = load_workbook(xls, data_only=True)
    hojas = set(wb.sheetnames)
    res, imgs, incluidas = {}, {}, []
    # PNG temporales (20 oct 2026): si el paso 2 ya corrió y borró graficas/,
    # se vuelven a dibujar con las funciones de motores/ antes de insertar.
    avisos_redibujo = png_temporales_mip(xls, wb)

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
            res["instot_principales"] = principales_instot(wb["InsTot"])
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
    if nombre_act is None:
        nombre_act = industria_arg or industria_legible

    # ---- Origen (§6) — divergente Nacional/Importada, mismas filas que Gorigen
    if "Origen" in hojas:
        filas_o = parse_origen(wb["Origen"])
        if filas_o:
            res["origen_filas"] = filas_o
            # proveedores sin desglose nacional/importado (n.d.), para la prosa
            res["origen_nd"] = [den for (_c, den, _t, nac, imp) in filas_o
                                if not es_num(nac) and not es_num(imp)]
            # terna de la sección 3: filas con "Sí" en la columna Destacado
            res["origen_destacados"] = destacados_origen(wb["Origen"])

    # ---- Demandas (§7) — fila del agregado de industria
    if "Demandas" in hojas:
        A, B, bloque, total_D = parse_demandas(wb["Demandas"])
        res["demandas_A"], res["demandas_B"], res["bloque_B"] = A, B, bloque
        res["demandas_D_total"] = total_D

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

    # ---- VAB (§9) — componentes del valor de la producción, con los pesos
    if "VAB" in hojas:
        pct, absol = parse_vab(wb["VAB"])
        res["vab_pct"], res["vab_abs"] = pct, absol
        if {"Insumos", "VAB"} <= pct.keys():
            # los absolutos vienen del bloque A; si esa hoja no los trae (Excel
            # de referencia en formato compacto), la prosa va solo con %
            con_pesos = {"Insumos", "VAB"} <= absol.keys()
            vbp_mdp = absol.get("VBP") or (absol.get("Insumos", 0)
                                           + absol.get("VAB", 0))
            res["vab_vbp_mdp"] = vbp_mdp if con_pesos else None

    # ---- Comparativos (PLAN_EQUIPO.md 5.2) — hoja del EQUIPO EXCEL. Si no
    # existe, las dos páginas que la usan quedan marcadas como pendientes.
    comp = parse_comparativos(wb["Comparativos"]) if "Comparativos" in hojas else {}
    res["comparativos"] = comp

    # ---- Nombre para la prosa (tarea W6, 5 oct 2026): el nombre editorial que
    # la etapa 1 escribe en Validacion desde el catálogo de industrias (E8,
    # PLAN_EQUIPO.md 5.5). Respaldo, solo si falta: el nombre adaptativo
    # anterior (PLAN_EQUIPO.md 7), avisado en consola; nunca se inventa.
    IND = nombre_editorial_desde_validacion(wb)
    res["nombre_editorial"] = IND
    if not IND:
        IND = nombre_industria(nombre_act, es_agregado,
                               nombre_desde_validacion(wb) or industria_legible)
        res["aviso_nombre"] = ("Validacion no trae la fila \"Nombre editorial\" o está "
                               f"vacía; se usa el nombre adaptativo \"{IND}\". Pedir al "
                               "EQUIPO EXCEL que la industria esté en "
                               "motores/catalogo_industrias.py (PLAN_EQUIPO.md 5.5).")
    IND_C = IND[0].upper() + IND[1:]
    # Clave SCIAN de la industria (16 oct 2026): filas "Código rector",
    # "Nombre rector" y "Nivel rector" de Validacion. Va en una línea bajo el
    # encabezado del capítulo, como identifican sus tablas los CSV de la
    # tutora. No está en la maqueta: es un dato de identificación, no una
    # cifra; si falta, el Word va sin ella y se avisa solo en consola.
    res["rector"] = rector_desde_validacion(wb)
    # clientes sin código, para las oraciones de las secciones 6 y 8
    cl_nombres = [sin_codigo(d) for d, _p in res.get("clientes_filas", [])]
    cl_con_pct = [f"{sin_codigo(d)} ({f1(p)}%)" for d, p in res.get("clientes_filas", [])]

    # ---- Mapa de encadenamientos (sección 1): mismas filas que las tablas de
    # proveedores y clientes, mismos porcentajes que las páginas de origen,
    # valor agregado y demandas. Sin InsTot o sin Clientes no hay mapa.
    # Origen por bloque: proveedores = InsTot (col B y C); clientes = Clientes
    # (col A y B) con "Demanda intermedia: X%" de Demandas bloque B; demanda
    # final = Demandas bloque D con "Y%" del bloque B; centro = unidades SCIAN
    # de InsTot (col A) e insumos/VAB de la hoja VAB, bloque B. Resto y Total
    # de cada bloque: filas "Mapa: resto desde el séptimo" y "Mapa: total" de
    # InsTot (col B y C) y de Clientes (col A y B), y columna "Total" del
    # bloque D de Demandas (PLAN_EQUIPO.md 5.4). El Word no suma nada: lo que
    # falte no se dibuja, se marca [PENDIENTE] y se avisa en consola.
    mapa_sin = []
    if res.get("instot_filas") and res.get("clientes_cod"):
        unidades = unidades_instot(wb["InsTot"]) if "InsTot" in hojas else []
        nivel_u = NIVEL_SCIAN.get(
            max((len(u.split("-")[0].strip()) for u in unidades), default=0),
            "Código SCIAN")
        B = res.get("demandas_B")
        demanda_final = ([(CONSUMO, B[CONSUMO]),
                          ("Exportaciones", B["Exportaciones"])]
                         if B and None not in B.values() else [])
        if not demanda_final:
            mapa_sin.append("Consumo privado y de gobierno y Exportaciones (Demandas, bloque D)")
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
        cierres = {"prov": mapa_resto_total(wb["InsTot"], 1, 2),
                   "cli": mapa_resto_total(wb["Clientes"], 0, 1),
                   "df": res.get("demandas_D_total") if demanda_final else None}
        chart_mapa(imgs["mapa"], res["instot_filas"], (IND_C, unidades, nivel_u),
                   res["clientes_cod"], demanda_final, resumen, destino, cierres)
        for hoja, (resto_m, total_m) in (("InsTot", cierres["prov"]),
                                         ("Clientes", cierres["cli"])):
            if resto_m is None:
                mapa_sin.append(f"la fila \"Mapa: resto desde el séptimo\" de {hoja}")
            if total_m is None:
                mapa_sin.append(f"la fila \"Mapa: total\" de {hoja}")
        if demanda_final and cierres["df"] is None:
            mapa_sin.append("la columna \"Total\" del bloque D de Demandas")

    # ---- Word: estructura de la maqueta (PLAN_EQUIPO.md 6, tarea 1)
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Inches(8.5), Inches(11)
    for m_ in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
        setattr(sec, m_, Inches(0.5))
    estilo_base(doc, f"Encadenamientos productivos y generación de valor: {IND}")
    pendientes, faltantes = [], []

    # Si la carpeta graficas/ es de varias industrias, sus PNG son de otra
    # industria y no se insertan: esas páginas quedan pendientes.
    png_compartidos = graficas_compartidas(xls)

    def marcar_pendiente(motivo):
        pendientes.append(motivo)
        pendiente(doc, motivo)

    def grafica(clave, ancho):
        """Inserta el PNG del Excel; si falta, deja el marcador y la fuente no va."""
        ruta = imagen_para(clave, xls, png_compartidos)
        if ruta is None:
            faltantes.append(IMAGENES_EXCEL[clave])
            marcar_pendiente(f"falta graficas/{IMAGENES_EXCEL[clave]} junto al Excel MIP"
                             + ("; la carpeta graficas/ la comparten varios Excel"
                                if png_compartidos else ""))
            return False
        foto(doc.add_paragraph(), ruta, ancho)
        return True

    def cierre(insertada, claves=None):
        if insertada:
            fuente(doc)

    SIN_COMP = ("requiere la hoja «Comparativos» del Excel MIP, que produce el "
                "EQUIPO EXCEL; ver PLAN_EQUIPO.md, 5.2")

    # 1. Encadenamientos productivos + mapa de encadenamientos
    encabezado(doc, "Encadenamientos productivos y generación de valor")
    if res.get("rector"):
        rec = res["rector"]
        nivel = f" ({rec['nivel'].lower()})" if rec.get("nivel") else ""
        parrafo(doc, f"Clave SCIAN 2018 de la industria: {rec['codigo']} - "
                f"{rec['nombre']}{nivel}", 10, align=WD_ALIGN_PARAGRAPH.LEFT)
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
        if mapa_sin:
            # PLAN_EQUIPO.md 5.4: lo que falta no se calcula aquí, se marca
            marcar_pendiente("al mapa le faltan cifras que escribe la etapa 1: "
                             + "; ".join(mapa_sin))
    else:
        marcar_pendiente("falta la hoja InsTot o la hoja Clientes en el Excel MIP; "
                         "sin ellas no se puede armar el mapa de encadenamientos")
    nota_pie(doc, NOTA_MIP)
    salto_pagina(doc)

    # 2. Proveedores estratégicos
    # Origen: InsTot, último bloque (parse_instot): col B concepto de los
    # cuatro primeros proveedores. "El X%" = fila "Principales proveedores"
    # que la etapa 1 escribe bajo "Resto de las actividades", col C
    # (principales_instot). El Word no la calcula (decisión del equipo, 28 sep
    # 2026, PLAN_EQUIPO.md 9.15 b); si la fila no está, la oración va sin cifra,
    # la página lleva [PENDIENTE] y la consola lo avisa.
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
        principales = res.get("instot_principales")
        if principales is not None:
            parrafo(doc, f"El {f1(principales)}% del total de insumos "
                    f"requeridos para su producción proviene {cuantas}: "
                    f"{lista_y(d for _, d, _ in top)}.")
        else:
            parrafo(doc, f"Los insumos requeridos para su producción provienen "
                    f"principalmente {cuantas}: {lista_y(d for _, d, _ in top)}.")
            marcar_pendiente("falta en InsTot la fila \"Principales proveedores\" "
                             "con el porcentaje que concentran (la escribe la etapa 1)")
        titulo_grafica(doc, f"Proveedores estratégicos de {IND}")
        cierre(grafica("instot", 7.0), ["instot"])
        incluidas.append("Proveedores estratégicos")
    else:
        marcar_pendiente("falta la hoja InsTot en el Excel MIP")
    salto_pagina(doc)

    # 3. Integración nacional e importada
    # Origen: hoja Origen (parse_origen). "X% nacional / Y% importados" = fila
    # "Total ajustado (sin comercio)", col D y col E. La terna de destacados =
    # filas con "Sí" en la columna "Destacado" (destacados_origen), col A, B y
    # D, en el orden de la tabla. La elige la etapa 1 con un criterio
    # económico: bienes (sectores 11, 21, 22 y 31-33) antes que servicios,
    # porque la integración nacional que interesa es la de insumos físicos, y
    # nunca suministro de personal (5613). Regla de redacción que se queda en
    # el Word (PLAN_EQUIPO.md 5.4): "100%" cuando los tres traen Nacional =
    # 100.0 tal como vienen del Excel.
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
        # Los proveedores marcados por la etapa 1 (columna Destacado). Si los
        # tres son 100% nacionales se dice así, como en la maqueta; si no, cada
        # uno lleva su porcentaje y la oración dice de qué conjunto salen.
        destacados = res.get("origen_destacados")
        if destacados and all(n == 100.0 for _c, _con, n in destacados):
            txt += (" Destacan por ser 100% insumos nacionales: "
                    + lista_y(con_nivel(c, con) for c, con, _n in destacados) + ".")
        elif destacados:
            sujeto = ("Entre los bienes utilizados como insumos, los de mayor "
                      "contenido nacional fueron: "
                      if all(es_bien(c) for c, _con, _n in destacados)
                      else "Entre sus insumos, los de mayor contenido nacional fueron: ")
            txt += (" " + sujeto
                    + lista_y(con_nivel(c, con, f", {f1(n)}%" if n is not None else "")
                              for c, con, n in destacados) + ".")
        parrafo(doc, txt.strip())
        if destacados is None:
            marcar_pendiente("falta en Origen la columna \"Destacado\" con los "
                             "proveedores que cita esta página (la escribe la etapa 1)")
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
    # Origen: Comparativos bloque A, columna "Comparación con la industria"
    # (col D) de cada agregado: "mayor", "menor" o "igual" según la industria
    # frente a ese agregado en Insumos nacionales (col B), tal como lo escribe
    # la etapa 1 (PLAN_EQUIPO.md 5.4). El Word no compara: solo redacta.
    cmpA = comparacion_leida(comp["A"]) if comp.get("A") else None
    # La oración depende de Comparativos A; la imagen la resuelve grafica(): si
    # falta el PNG, deja su propio marcador y esta página conserva el texto.
    if comp.get("A"):
        if cmpA:
            parrafo(doc, f"La participación de los insumos nacionales que requirió {IND} "
                    f"fue {oracion_comparativa(*cmpA, 'a la')} en sus procesos de "
                    "producción.")
        else:
            marcar_pendiente("falta en Comparativos, bloque A, la columna "
                             "\"Comparación con la industria\" (la escribe la etapa 1)")
        titulo_grafica(doc, "Comparativo de insumos: nacionales e importados")
        cierre(grafica("origen_comp", 5.5), ["origen_comp"])
        incluidas.append("Comparativo de origen")
    else:
        titulo_grafica(doc, "Comparativo de insumos: nacionales e importados")
        marcar_pendiente(f"comparativo de origen; {SIN_COMP}")
    salto_pagina(doc)

    # 5. Generación de valor agregado (hoja Comparativos, B)
    # Origen: "insumos X% / valor agregado Y%" salen de la hoja VAB, bloque
    # "B. Porcentajes", última columna (parse_vab), NO de Comparativos. La
    # comparación con los agregados se lee de Comparativos bloque B, columna
    # "Comparación con la industria" (col D, sobre el Valor agregado bruto de
    # la col C). Párrafos fijos y fórmulas: copiados de la maqueta.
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
    cmpB = comparacion_leida(comp["B"]) if comp.get("B") else None
    if cmpB:
        txt += (f" El valor agregado que produjo {IND} fue "
                f"{oracion_comparativa(*cmpB, 'al')} en sus procesos de producción.")
    if txt:
        parrafo(doc, txt.strip())
    if comp.get("B") and not cmpB:
        marcar_pendiente("falta en Comparativos, bloque B, la columna "
                         "\"Comparación con la industria\" (la escribe la etapa 1)")
    titulo_grafica(doc, "Componentes del Valor de la producción",
                   "Porcentaje respecto al total del valor de la producción")
    png_ins = imagen_para("vbp_ins", xls, png_compartidos) if comp.get("B") else None
    png_vab = imagen_para("vbp_vab", xls, png_compartidos) if comp.get("B") else None
    if comp.get("B") and png_ins and png_vab:
        t = doc.add_table(rows=1, cols=2)
        t.style = "Table Grid"          # con cuadrícula, como la tabla de la maqueta
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        t.autofit = False
        for col in t.columns:
            col.width = Inches(3.75)
        for celda in t.rows[0].cells:
            celda.width = Inches(3.75)
        for celda, (enc, ruta) in zip(t.rows[0].cells,
                                      [("Insumos totales", png_ins),
                                       ("Valor agregado", png_vab)]):
            p = celda.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r = p.add_run(enc)
            r.bold, r.font.name, r.font.size = True, "Arial", Pt(11)
            foto(celda.add_paragraph(), ruta, 3.4)
        cierre(True)
        incluidas.append("Componentes del valor de la producción")
    elif not comp.get("B"):
        marcar_pendiente(f"componentes del valor de la producción; {SIN_COMP}")
    else:
        sin = [IMAGENES_EXCEL[k] for k, r_ in (("vbp_ins", png_ins), ("vbp_vab", png_vab)) if not r_]
        faltantes.extend(sin)
        marcar_pendiente("componentes del valor de la producción; falta graficas/"
                         + " y graficas/".join(sin) + " junto al Excel MIP")
    nota_pie(doc, NOTA_VAB)
    salto_pagina(doc)

    # 6. Encadenamientos hacia adelante: demanda final e intermedia
    # Origen: Demandas, bloque B de la hoja (base UPPB, la producción), fila
    # del agregado, cols "Demanda final" y "Demanda intermedia" (en el código,
    # demandas_A). Las dos actividades nombradas son las dos primeras de
    # Clientes. Texto de la maqueta; su "consumo final, es decir, directamente
    # al consumidor" no es exacto: la demanda final también incluye
    # exportaciones, inversión (FBKF) y variación de existencias (9.23).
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
    # Origen: "demanda final X%" = la misma cifra de la sección 6 (bloque B,
    # porcentaje de la producción); exportaciones y consumo = bloque D
    # de la hoja (porcentaje de la demanda final sin FBKF ni VarExist, en el
    # código demandas_B): "esta se distribuyó" se refiere a la demanda final.
    # El consumo es CP + CG y el Word lo llama "consumo privado y de gobierno"
    # (decisión del 3 oct 2026; sustituye a la del 28 sep). Regla de
    # redacción que se queda en el Word (PLAN_EQUIPO.md 5.4): "en su totalidad"
    # cuando el otro componente vale 0.0 tal como viene del Excel.
    encabezado(doc, "Componentes de la demanda final")
    B = res.get("demandas_B")
    if B and None not in B.values() and df is not None:
        exp, cp = B["Exportaciones"], B[CONSUMO]
        if exp == 0.0:
            reparto = "correspondió en su totalidad al consumo privado y de gobierno"
        elif cp == 0.0:
            reparto = "correspondió en su totalidad a las exportaciones"
        else:
            reparto = (f"esta se distribuyó en {f1(exp)}% a las exportaciones y "
                       f"{f1(cp)}% al consumo privado y de gobierno")
        parrafo(doc, "Como se mostró en la gráfica anterior, la demanda final* fue de "
                f"{f1(df)}% y {reparto}.")
        parrafo(doc, "El consumo privado y de gobierno comprende el gasto en bienes y "
                "servicios de consumo final que realizan las familias y el gobierno, "
                "mientras que las exportaciones son las ventas de la producción "
                "nacional al resto del mundo.")
        titulo_grafica(doc, f"Componentes de la demanda final de {IND}",
                       "Porcentaje respecto al total de la demanda final")
        cierre(grafica("dem_b", 5.0), ["dem_b"])
        incluidas.append("Componentes de la demanda final")
    else:
        marcar_pendiente("falta la hoja Demandas o su bloque de composición simplificada")
    nota_pie(doc, NOTA_DF)
    salto_pagina(doc)

    # 8. Clientes estratégicos
    # Origen: "el X%" = Demandas bloque B, col "Demanda intermedia" (la misma
    # di de la sección 6); los tres clientes con su % = Clientes, último
    # bloque, col A sin código y col B.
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
    salto_pagina(doc)

    # Capítulo de Censos Económicos (prompt 05; C-3: va en este mismo Word).
    # Antes, si faltan sus PNG temporales, se redibujan con graficas_ce.
    avisos_redibujo += png_temporales_ce(carpeta_censos(xls, industria))
    ce = capitulo_censos(doc, xls, industria, IND)

    salida = outdir / f"{industria}_MIP2018_Reporte_graficas_estilo_Automotriz.docx"
    doc.save(salida)

    # §11 — antiesqueleto: el docx debe existir y tener imágenes reales
    assert salida.exists() and salida.stat().st_size > 10000, "Word vacío"
    for k, p in imgs.items():
        assert p.exists() and p.stat().st_size > 1000, f"Gráfica vacía: {k}"
    # Las carpetas graficas/ eran de trabajo: con el Word guardado y todas sus
    # gráficas dentro, se borran. Si faltó alguna, se conservan para revisar.
    if not faltantes and not ce["faltan_png"] and ce["carpeta"] is not None:
        borrar_png_temporales(xls, ce["carpeta"])

    # ---- §12 + validación: mismo contenido que antes (qué se generó, de dónde
    # salió cada cifra, qué quedó pendiente), presentado con consola.py.
    problemas = []          # lo que deja al Word con avisos en el resumen final
    con.ok(f"Word generado: {salida.name}")
    con.nota(f"Ruta: {salida.resolve()}")
    con.nota(f"Actividad procesada: {actividad or nombre_act}")
    if res.get("nombre_editorial"):
        con.nota(f"Nombre en la prosa: {IND} (nombre editorial de Validacion)")
    else:
        con.aviso(f"Nombre en la prosa: {IND} (RESPALDO adaptativo)")
        con.nota(res.get("aviso_nombre", ""))
        problemas.append("nombre adaptativo")
    if res.get("rector"):
        rec = res["rector"]
        con.nota(f"Clave SCIAN bajo el encabezado: {rec['codigo']} - {rec['nombre']}"
                 + (f" ({rec['nivel']})" if rec.get("nivel") else "")
                 + " (filas Código/Nombre/Nivel rector de Validacion)")
    else:
        con.aviso("Validacion no trae las filas \"Código rector\", \"Nombre rector\" y "
                  "\"Nivel rector\" con dato (Excel anterior al 16 oct 2026, o industria con "
                  "varias unidades y sin rector en el catálogo): el Word va sin clave SCIAN.")
    con.nota(f"Gráficas incluidas ({len(incluidas)}): " + "; ".join(incluidas) + ".")
    # Trazabilidad (tutora, 28 sep 2026): de qué archivo y qué hojas salió cada
    # cifra de este Word, y qué bloque de Demandas dio el consumo y las
    # exportaciones (D, o C si el D no existe).
    con.nota(f"Datos leídos de: {xls.resolve()}")
    con.nota("Hojas usadas: " + ", ".join(
        h for h in ("InsTot", "Origen", "Demandas", "Clientes", "VAB",
                    "Comparativos", "Validacion") if h in hojas)
          + (f"; consumo y exportaciones del bloque {res['bloque_B']} de Demandas"
             if res.get("bloque_B") else ""))
    if avisos_redibujo:
        con.aviso("Al redibujar las gráficas temporales: " + " | ".join(avisos_redibujo))
        problemas.append("redibujo de PNG con avisos")
    if png_compartidos:
        con.aviso("ATENCIÓN: la carpeta graficas/ de este Excel la comparten varios "
                  "MIP_*_Resultados.xlsx, así que sus PNG son de la última industria "
                  "generada, no de ésta.")
        con.nota(f"Carpeta: {(xls.parent / 'graficas').resolve()}")
        con.nota("Esas páginas llevan [PENDIENTE]. Vuelve a correr 'python3 ejecutar.py' "
                 "(opción 2): deja una carpeta por industria.")
        problemas.append("graficas/ compartida")
    elif faltantes:
        con.aviso("Gráficas NO insertadas (falta el PNG en graficas/ junto al Excel): "
                  + ", ".join(dict.fromkeys(faltantes)))
        problemas.append(f"{len(dict.fromkeys(faltantes))} PNG MIP")
    if pendientes:
        con.aviso("Páginas PENDIENTES: " + " | ".join(pendientes))
        problemas.append(f"{len(pendientes)} página(s) [PENDIENTE]")
    if mapa_sin:
        con.aviso("Mapa de encadenamientos SIN estas cifras (no están en el Excel): "
                  + "; ".join(mapa_sin))
        problemas.append("mapa incompleto")
    # Capítulo de Censos: de dónde salió cada cifra y qué quedó pendiente
    con.paso("Capítulo de Censos Económicos:")
    if ce["carpeta"] is None:
        con.aviso("SIN DATOS: no hay carpeta Indicadores_CE/ para esta industria "
                  "(el capítulo lleva [PENDIENTE]).")
        problemas.append("sin Censos")
    else:
        con.nota(f"Datos leídos de: {ce['carpeta'].resolve()}")
        con.nota("Excel y hojas usados: " + (", ".join(ce["leidos"]) or "ninguno"))
        con.nota("Secciones: " + "; ".join(ce["incluidas"]) + ".")
        if ce["faltan_png"]:
            con.aviso(f"Gráficas NO insertadas ({len(ce['faltan_png'])}; faltan en "
                      "Indicadores_CE/graficas/, PLAN_EQUIPO.md 9.25): "
                      + ", ".join(ce["faltan_png"]))
            problemas.append(f"{len(ce['faltan_png'])} PNG de Censos")
        if ce["oraciones"]:
            con.nota(f"Oraciones comparativas leídas de la hoja Oraciones del Excel 01 "
                     f"(E11): {ce['oraciones']} de 8.")
        if ce["comparativas"]:
            con.aviso(f"Oraciones comparativas con [PENDIENTE]: {ce['comparativas']} "
                      "(falta la hoja Oraciones del Excel 01 o un valor; tarea E11).")
            problemas.append(f"{ce['comparativas']} oraciones sin valor (E11)")
        con.nota("Fuera por ahora (decisión del 29 sep 2026): "
                 + "; ".join(SECCIONES_CE_FUERA) + ".")
    otros_ce = [p for p in ce["pendientes"] if not p.startswith("falta graficas/")]
    if otros_ce:
        con.aviso("PENDIENTES de Censos: " + " | ".join(otros_ce))
        problemas.append(f"{len(otros_ce)} pendiente(s) de Censos")
    avisos = validar(res)
    if avisos:
        con.aviso("ADVERTENCIAS DE VALIDACIÓN (datos NO modificados, motor-only):")
        con.lista(avisos)
        problemas.append(f"{len(avisos)} advertencia(s) de validación")
    if marcador is not None:
        marcador.append((industria, "aviso" if problemas else "ok",
                         salida.name + (" | " + "; ".join(problemas) if problemas else "")))
    return salida


if __name__ == "__main__":
    sys.exit(main())
