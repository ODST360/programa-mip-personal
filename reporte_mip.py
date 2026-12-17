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
    python3 reporte_mip.py resultados/Calzado/MIP/MIP_calzado_Resultados.xlsx
        Con ruta: genera solo ese reporte, también en resultados/Reportes_Word/
        (opcionales: --industria Calzado --outdir otra/carpeta)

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
    - sección 3, «Destacan por ser 100% insumos nacionales»: columna "Destacado" de Origen;
    - secciones 4 y 5, mayor/menor/igual: columna D de Comparativos.
  Solo queda una regla de redacción, que no produce cifras: "en su totalidad"
  cuando un componente del bloque D vale 0.0, tal como viene del Excel.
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
# Los módulos del Word (EQUIPO WORD; separados el 22 oct 2026, tarea W-A):
#   word/lectores.py  lectores del Excel MIP, nombres y textos fijos
#   word/formato.py   estilo del Word, imágenes y mapa de encadenamientos
#   word/censos.py    capítulo de Censos Económicos (prompt 05)
#   word/clases.py    páginas y oraciones por clase de cadenas de valor (W-D)
#   word/inicio.py    introducción y tarjetas, delimitación, importancia de las clases y clasificadores (W-F)
#   word/series.py    páginas de series del INEGI: PIB, EMIM, INPC e INPP (W-C y W-E, 1-2 nov 2026)
#   word/textos_industria.py  frases propias de cada industria que escribe la tutora (24 nov 2026)
# Se importan con * para que todo siga disponible como reporte_mip.<nombre>
# (exportar_csv.py usa estos lectores a través de este archivo).
try:
    from word.lectores import *   # noqa: F401,F403
    from word.lectores import _celda_txt  # lo usa exportar_csv.py
    from word.formato import *    # noqa: F401,F403
    from word.censos import *     # noqa: F401,F403
    from word.clases import *     # noqa: F401,F403  (páginas por clase, W-D)
    from word.inicio import *     # noqa: F401,F403  (delimitación, importancia, clasificadores, W-F)
    from word.series import *     # noqa: F401,F403  (páginas de series del INEGI, W-C y W-E)
    from word.estados import Estados  # estados e históricos de los Censos (9.67, 9 dic 2026)
    from word.textos_industria import texto_propio  # frases propias de la tutora (24 nov 2026)
except ImportError as e:
    print(f"ERROR: falta un módulo del Word en la carpeta word/ junto a reporte_mip.py ({e}).")
    print("       Copia la carpeta completa del programa (o vuelve a descargar el ZIP).")
    sys.exit(1)

from openpyxl import load_workbook

from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT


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
    ap.add_argument("--series", default=None,
                    help="Carpeta con el Excel Series_<Industria>_Resultados.xlsx (si se omite, "
                         "se busca resultados/<Industria>/Series/); sirve para probar un Excel provisional")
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
    else:
        excels = elegir_excels(raiz)
        print()
    # con ruta o sin ella, los Word van a resultados/Reportes_Word (nunca al
    # directorio desde donde se corrió), salvo que se pida otra con --outdir
    outdir = Path(args.outdir) if args.outdir else raiz / "resultados" / "Reportes_Word"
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
                                         marcador=marcador, carpeta_series_arg=args.series))
        con.fin_nivel(t0)
    # las imágenes ya quedaron incrustadas en los Word: el temporal sobra
    shutil.rmtree(outdir / "_charts_tmp", ignore_errors=True)
    con.completo(len(excels), f"{len(generados)} Word generado(s) en {outdir}")
    con.resumen(marcador, "RESUMEN DE LOS WORD")
    return 0


def generar_reporte(xls, outdir, industria_arg=None, marcador=None, carpeta_series_arg=None):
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
        res["origen_destacados"] = destacados_origen(wb["Origen"])

    # ---- Demandas (§7) — fila del agregado de industria
    if "Demandas" in hojas:
        A, B, bloque, total_D = parse_demandas(wb["Demandas"])
        res["demandas_A"], res["demandas_B"], res["bloque_B"] = A, B, bloque
        res["demandas_D_total"] = total_D
        # bloque C (composición interna): inversión y existencias que el bloque D
        # deja fuera; solo para la nota de la sección 7 (23 oct 2026)
        res["demandas_C"] = composicion_interna_agregado(wb["Demandas"])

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

    # ---- Bloques por clase (tarea W-D, 22 oct 2026; decisión 3 del 3 oct):
    # solo si la industria tiene dos o más unidades SCIAN. Los lee word/clases.py
    # de los mismos bloques por unidad que la etapa 1 ya escribe en InsTot,
    # Origen, Demandas y Clientes (prompt 01); el Word no calcula nada con ellos.
    uc = unidades_clases(wb)
    res["clases"] = {k: len(v) for k, v in uc.items()} if uc else {}
    nivel_clases = nivel_unidad(uc["instot"][0]["codigo"]) if uc.get("instot") else "clase"
    pag_clases, ora_clases, avisos_clases = 0, 0, []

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

    # ---- Mapa de encadenamientos (sección 1): mismas filas que las tablas de
    # proveedores y clientes, mismos porcentajes que las páginas de origen,
    # valor agregado y demandas. Sin InsTot o sin Clientes no hay mapa.
    # Origen por bloque: proveedores = InsTot (col B y C); clientes = Clientes
    # (col A y B) con "Demanda intermedia: X%" de Demandas bloque A; demanda
    # final = Demandas bloque D con "Y%" del bloque A; centro = unidades SCIAN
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

    # Frases propias de la industria (word/textos_industria.py; las escribe la tutora). Si una
    # industria no trae la frase, la oración se omite o va en su forma general, como antes, y
    # ahora se lista en el resumen de la consola para pedírsela a la tutora (pregunta D-1;
    # revisión de Alejandro al #137, 27 nov 2026: antes se omitía sin avisar).
    frases_faltan = []

    def frase_propia(campo):
        texto = texto_propio(res.get("nombre_editorial"), campo)
        if texto is None and campo not in frases_faltan:
            frases_faltan.append(campo)
        return texto

    SIN_COMP = ("requiere la hoja «Comparativos» del Excel MIP, que produce el "
                "EQUIPO EXCEL; ver PLAN_EQUIPO.md, 5.2")

    # 0. Apertura según la maqueta final de Calzado (tarea W-F, 22 oct 2026): página 1
    # (Introducción y tarjetas), "Delimitación" (p. 2) e "Importancia de las clases" (p. 3), antes del
    # capítulo de cadenas de valor. Leen Validacion e InsTot del Excel MIP y la
    # hoja Importancia_clases del Excel 01 de Censos; lo que falta se omite y
    # se avisa (word/inicio.py). "Clasificadores" (p. 97) va al final.
    carpeta_ce_inicio = carpeta_censos(xls, industria)
    # La página 3 inserta ce13 de graficas/ de Censos: si una corrida anterior del
    # paso 2 la borró, se redibuja aquí, antes de armarla (2 nov 2026, hallazgo de
    # Alejandro: redibujada hasta el capítulo de Censos, la página salía sin gráfica).
    avisos_redibujo += png_temporales_ce(carpeta_ce_inicio)
    avisos_inicio = []
    omitidas = []        # oraciones de la maqueta que no aplican a la industria (se omiten y se avisan)
    # Página 1 (15 dic 2026, maquetas revisadas del 9 dic): título «Conociendo …», Introducción y
    # tarjetas. El primer párrafo y el organismo son propios de cada industria y vienen de
    # word/textos_industria.py; si faltan, lo automático y un [PENDIENTE] (word/inicio.py).
    av, pend_a = pagina_apertura(doc, wb, xls, IND, carpeta_series_arg)
    avisos_inicio += av
    pendientes += pend_a
    incluidas.append("Introducción y tarjetas")
    ok_d, av, pend_d = pagina_delimitacion(doc, wb, IND, IND_C)
    avisos_inicio += av
    pendientes += pend_d
    if ok_d:
        incluidas.append("Delimitación")
    ok_i, av, pend_i = pagina_importancia_clases(doc, carpeta_ce_inicio, IND, IND_C)
    avisos_inicio += av
    pendientes += pend_i
    if ok_i:
        incluidas.append("Importancia de las clases")

    # 0b. Series del INEGI, bloque de producción (maqueta pp. 4 a 6; W-C, 1-2 nov 2026): lee
    # resultados/<Industria>/Series/Series_*_Resultados.xlsx (paso 1b). Si no existe, el
    # capítulo lleva su encabezado y un [PENDIENTE], y la consola lo avisa (9.62, 26 nov 2026).
    se = capitulo_series_produccion(doc, xls, industria, IND, carpeta_series_arg)
    if se["excel"] is not None:
        incluidas += [f"Series: {s_}" for s_ in se["incluidas"]]

    # 0c. Maqueta pp. 8 a 20, la industria en los estados (9.67, 9 dic 2026): lee
    # resultados/<Industria>/CE_Estados/ (motores/estados_ce.py, Datos Abiertos de los Censos).
    # Sin ese libro, el tramo lleva su encabezado y un [PENDIENTE] (como las series, 9.62).
    # Las pp. 44 a 46 y 78 a 81 van dentro del capítulo de Censos (capitulo_censos, estados=).
    est = Estados(xls, IND)
    est.paginas_estados(doc)
    incluidas += [f"Estados: {s_}" for s_ in est.info["incluidas"]]

    # 1. Encadenamientos productivos + mapa de encadenamientos
    # TEXTOS DEL CAPÍTULO DE CADENAS DE VALOR (secciones 1 a 8): copiados palabra por palabra
    # de la maqueta de la sección de la matriz que envió la tutora el 24 nov 2026 (industria
    # de la cerveza). «No dejen que la IA invente los textos»: aquí solo cambian el nombre de
    # la industria, las cifras y las actividades que se leen del Excel MIP. Las frases que en
    # la maqueta solo valen para la cerveza vienen de word/textos_industria.py (las escribe la
    # tutora) y se omiten en las industrias que no las traen. Prueba de fidelidad:
    # pruebas/prueba_word_maqueta_mip.py. La línea «Clave SCIAN 2018 de la industria» se quitó
    # porque la maqueta no la trae (la clave sigue en Validacion y en la Delimitación).
    # Título de capítulo «Cadenas de valor», como la maqueta VF (p. 21; pedido de Alejandro, 15 dic
    # 2026). Ahí sigue el texto directo, sin subtítulo: «Encadenamientos productivos y generación de
    # valor» era el título del documento de la maqueta de la matriz (24 nov) y ya no va (16 dic).
    encabezado(doc, "Cadenas de valor")
    parrafo(doc, f"Las cadenas de valor* se refieren a las interacciones productivas "
            f"que tiene {IND} con otras actividades económicas, es decir, muestran "
            "cómo la producción de una industria es utilizada como insumo en otras "
            "industrias, lo cual permite analizar la estructura productiva, la "
            "composición de insumos nacionales e importados y el destino de la "
            "producción.")
    parrafo(doc, "A continuación, se presenta un diagrama del proceso de producción "
            f"de {IND}, donde la columna izquierda muestra los principales proveedores "
            "de insumos y la columna derecha, sus principales clientes.")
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
        cuantas = ("de la siguiente actividad" if len(top) == 1
                   else "de las siguientes actividades")
        # «para la producción de cerveza» (maqueta): el producto es una frase propia de cada
        # industria (word/textos_industria.py). Sin ella, «para su producción», y se pregunta
        # a la tutora (documentos/Preguntas_tutora_2026-11-24.md, D-1).
        producto = frase_propia("producto")
        para = f"para la producción de {producto}" if producto else "para su producción"
        principales = res.get("instot_principales")
        if principales is not None:
            parrafo(doc, f"El {f1(principales)}% del total de insumos "
                    f"requeridos {para} proviene {cuantas}: "
                    f"{lista_y(d for _, d, _ in top)}.")
        else:
            parrafo(doc, f"Los insumos requeridos {para} provienen "
                    f"principalmente {cuantas}: {lista_y(d for _, d, _ in top)}.")
            marcar_pendiente("falta en InsTot la fila \"Principales proveedores\" "
                             "con el porcentaje que concentran (la escribe la etapa 1)")
        titulo_grafica(doc, f"Proveedores estratégicos de {IND}")
        cierre(grafica("instot", 7.0), ["instot"])
        incluidas.append("Proveedores estratégicos")
    else:
        marcar_pendiente("falta la hoja InsTot en el Excel MIP")
    salto_pagina(doc)

    # 2b. Una página por clase (maqueta de Calzado, páginas 23 a 27; patrón A
    # del prompt 03, "Páginas y oraciones por clase"): oración con el primer
    # proveedor del bloque de la unidad, tabla del Word con Total, Top 10 y
    # Resto tal como vienen en InsTot, fuente. Nada con una sola unidad.
    n, av = paginas_proveedores_clases(doc, uc.get("instot", []))
    if n:
        incluidas.append(f"Proveedores por {nivel_clases} ({n})")
    pag_clases += n
    avisos_clases += av

    # 3. Integración nacional e importada
    # Origen: hoja Origen (parse_origen). "X% nacional / Y% importados" = fila
    # "Total ajustado (sin comercio)", col D y col E. «Destacan por ser 100% insumos
    # nacionales» (maqueta de la matriz, 24 nov 2026): las filas que la etapa 1 marca con
    # "Sí" en la columna "Destacado" de Origen (destacados_origen), en el orden del cuadro.
    # La regla es de la etapa 1 desde el #135 (9.61 c, 25 nov 2026; prompt 01, Origen):
    # actividades del cuadro cuya Nacional % vale 100.0. En la cerveza son exactamente las
    # tres que cita la maqueta (111193, 561330 y 484111). El Word no elige ni compara: solo
    # lee la marca. Si el Excel no trae la columna (paso 1 anterior al #135), la oración va
    # sin las actividades y la página lleva [PENDIENTE]. Si ninguna fila está marcada, la frase
    # «Destacan por ser 100% insumos nacionales» no aplica: se omite y se avisa en la consola, como
    # las notas «no aplica» del #173 (propuesta de Alejandro, 15 dic 2026; antes [PENDIENTE] con
    # la pregunta D-2).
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
        nacionales = res.get("origen_destacados")
        if nacionales:
            txt += (" Destacan por ser 100% insumos nacionales: "
                    + lista_y(con_nivel(c, con) for c, con, _nac in nacionales) + ".")
        parrafo(doc, txt.strip())
        if nacionales is None:
            marcar_pendiente("la hoja Origen no trae la columna «Destacado»; vuelve a correr "
                             "python3 ejecutar.py (paso 1)")
        elif not nacionales:
            omitidas.append("«Destacan por ser 100% insumos nacionales» (sección 3): ninguna "
                            "actividad del cuadro de Origen es 100% nacional")
        titulo_grafica(doc, f"Integración nacional e importada de insumos de {IND}")
        cierre(grafica("origen", 7.0), ["origen"])
        if res.get("origen_nd"):
            nota_pie(doc, "n.d.: la fuente no reporta desglose nacional/importado "
                     "para esa actividad.")
        incluidas.append("Insumos nacionales e importados")
    else:
        marcar_pendiente("falta la hoja Origen en el Excel MIP")
    salto_pagina(doc)

    # 3b. Una página por clase (maqueta, páginas 29 a 33): oración con el Total
    # ajustado del bloque de la unidad y tabla Nacional % / Importada %.
    n, av = paginas_origen_clases(doc, uc.get("origen", []))
    if n:
        incluidas.append(f"Origen por {nivel_clases} ({n})")
    pag_clases += n
    avisos_clases += av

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
            # Maqueta: «fue mayor al que generaron la economía nacional y las industrias
            # manufactureras en sus procesos de producción y menor a los servicios y los
            # comercios», en ese orden.
            frase = comparacion_maqueta(cmpA, ["la economía nacional", "las industrias manufactureras",
                                               "los servicios", "los comercios"])
            # Sin ninguno de los cuatro agregados de la maqueta en la columna, la oración no
            # se escribe (antes decía «fue None»; revisión de Alejandro al #137, 27 nov 2026).
            if frase:
                parrafo(doc, f"La participación de los insumos nacionales que requirió {IND} "
                        f"fue {frase}.")
            else:
                marcar_pendiente("Comparativos, bloque A, no trae la comparación con ninguno de "
                                 "los cuatro agregados de la maqueta (economía nacional, "
                                 "manufacturas, servicios y comercio)")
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
    # Maqueta: una sola oración, «El valor agregado que produjo la Industria cervecera fue
    # mayor al que generaron las Industrias manufactureras y la economía nacional en sus
    # procesos de producción»: compara solo con esos dos agregados y en ese orden.
    cmpB = comparacion_leida(comp["B"]) if comp.get("B") else None
    frase = comparacion_maqueta(cmpB, ["las industrias manufactureras", "la economía nacional"]) if cmpB else None
    if frase:
        parrafo(doc, f"El valor agregado que produjo {IND} fue {frase}.")
    if comp.get("B") and not cmpB:
        marcar_pendiente("falta en Comparativos, bloque B, la columna "
                         "\"Comparación con la industria\" (la escribe la etapa 1)")
    elif cmpB and not frase:
        marcar_pendiente("Comparativos, bloque B, no trae la comparación con las manufacturas "
                         "ni con la economía nacional, los dos agregados de la maqueta")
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
    # Origen: Demandas, bloque A de la hoja ("Sin FBKF ni VarExist", universo DI +
    # consumo + exportaciones; hasta el 22 oct 2026 el bloque B, que queda de
    # respaldo para un Excel viejo), fila del agregado, cols "Demanda final" y
    # "Demanda intermedia" (en el código, demandas_A). Las dos actividades
    # nombradas son las dos primeras de Clientes. Texto de la maqueta; su
    # "consumo final, es decir, directamente al consumidor" no es exacto: la
    # demanda final también incluye exportaciones (9.23).
    encabezado(doc, "Encadenamientos hacia adelante: destino de la producción")
    A = res.get("demandas_A")
    if A and None not in A.values():
        di, df = A["Demanda intermedia"], A["Demanda final"]
        propia_destino = frase_propia("destino_intermedia")
        parrafo(doc, f"{IND_C} distribuye sus productos a distintos tipos de clientes. "
                f"Por una parte, el {f1(df)}% de su producción se destina al consumo "
                f"final, es decir, directamente al consumidor. Por otra, el {f1(di)}% "
                "se comercializa como insumo para otras actividades económicas, lo que "
                "se conoce como demanda intermedia."
                # Cierre propio de la industria («En este último caso, la cerveza se utiliza
                # en actividades como el de bares y restaurantes…»): solo si la tutora lo dio.
                + (" " + propia_destino if propia_destino else ""))
        # Una oración por clase (maqueta, página 36; patrón B): DI y DF de la
        # fila de la unidad en el mismo bloque A. La gráfica sigue siendo la
        # de la industria.
        n, av = oraciones_demandas_clases(doc, uc.get("demandas", []))
        ora_clases += n
        avisos_clases += av
        # Línea de unidades "Porcentaje", como la maqueta VF (p. 36): con el
        # bloque A la base ya no es la producción total (9.47).
        titulo_grafica(doc, f"Demanda final e intermedia de {IND}")
        cierre(grafica("dem_a", 5.0), ["dem_a"])
        incluidas.append("Demanda final e intermedia")
    else:
        marcar_pendiente("falta la hoja Demandas o su bloque A (o el B de un Excel viejo) "
                         "en el Excel MIP")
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
        parrafo(doc, "Como se mostró en la gráfica anterior, la demanda final fue de "
                f"{f1(df)}% y {reparto}.")
        # Una oración por clase (maqueta, página 37; patrón B): consumo y
        # exportaciones de la fila de la unidad en el mismo bloque D.
        n, av = oraciones_demanda_final_clases(doc, uc.get("demandas", []))
        ora_clases += n
        avisos_clases += av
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
    # Nota cuando la inversión no es 0.0 tal como viene del bloque C (propuesta de
    # Alejandro, 23 oct 2026; Automotriz: FBKF 12.8 % de la demanda final): la
    # composición del bloque D deja fuera la formación bruta de capital fijo y la
    # variación de existencias. Regla de redacción contra 0.0, como en 5.4; las
    # dos cifras se leen del bloque C, no se calculan.
    C = res.get("demandas_C") or {}
    if es_num(C.get("FBKF")) and C["FBKF"] != 0.0:
        varex = C.get("VarExist")
        nota_pie(doc, "** La composición mostrada no incluye la formación bruta de capital "
                 f"fijo ni la variación de existencias, que en {IND} representan "
                 f"{f1(C['FBKF'])}% y {f1(varex) if es_num(varex) else 'n.d.'}% de la "
                 "demanda final (hoja Demandas, bloque C).")
        incluidas.append("Nota de inversión en la demanda final")
    salto_pagina(doc)

    # 8. Clientes estratégicos
    # Origen: "el X%" = Demandas bloque B, col "Demanda intermedia" (la misma
    # di de la sección 6); los tres clientes con su % = Clientes, último
    # bloque, col A sin código y col B.
    encabezado(doc, "Clientes estratégicos de la demanda intermedia")
    if res.get("clientes_filas"):
        parte = (f"destinando el {f1(di)}% de su producción a la demanda intermedia"
                 if di is not None else "destinando parte de su producción a la demanda intermedia")
        # Oración del medio propia de la industria («Este porcentaje corresponde
        # principalmente al consumo de cerveza en servicios como bares y restaurantes…»):
        # solo si la tutora la dio; si no, se omite (word/textos_industria.py).
        propia = frase_propia("clientes_intermedia")
        parrafo(doc, f"Como se mencionó anteriormente, {IND} también participa como "
                f"proveedora de insumos para otras actividades económicas, {parte}. "
                + (f"{propia} " if propia else "")
                + "La distribución de esta demanda se presenta en la siguiente tabla.")
        titulo_grafica(doc, f"Clientes estratégicos de {IND}",
                       "Porcentaje respecto al total de la demanda intermedia")
        cierre(grafica("clientes", 7.0), ["clientes"])
        incluidas.append("Clientes estratégicos")
    else:
        marcar_pendiente("falta la hoja Clientes en el Excel MIP")
    salto_pagina(doc)

    # 8b. Una página por clase (maqueta, páginas 39 a 43): oración con el
    # primer cliente del bloque de la unidad y tabla con el Top y el Resto.
    n, av = paginas_clientes_clases(doc, uc.get("clientes", []))
    if n:
        incluidas.append(f"Clientes por {nivel_clases} ({n})")
    pag_clases += n
    avisos_clases += av

    # Capítulo de Censos Económicos (prompt 05; C-3: va en este mismo Word). Sus
    # PNG temporales ya se redibujaron, si faltaban, antes de la página 3.
    # Pp. 75 y 76 (puestos y personal ocupado EMIM): dentro del capítulo de Censos, después de su
    # título «Personal ocupado», como la maqueta. Si el capítulo no llega ahí (sin Censos), salen
    # con las series de remuneraciones y precios, como antes.
    personal = {"info": None}

    def paginas_75_76(doc_):
        personal["info"] = paginas_personal(doc_, xls, industria, IND, carpeta_series_arg)

    ce = capitulo_censos(doc, xls, industria, IND, estados=est, personal=paginas_75_76)
    # Solo las secciones de estados que se agregaron dentro del capítulo de Censos: las de las
    # pp. 8 a 20 ya se anotaron arriba (antes se comparaba sin el prefijo y salían repetidas).
    incluidas += [f"Estados: {s_}" for s_ in est.info["incluidas"] if f"Estados: {s_}" not in incluidas]

    # Series del INEGI, personal y precios (maqueta pp. 76, 91 a 95; W-E, 1 nov 2026).
    se2 = capitulo_series_personal_precios(doc, xls, industria, IND, carpeta_series_arg,
                                           con_personal=personal["info"] is None)
    if personal["info"] is not None:            # lo de las pp. 75 y 76 cuenta con las series
        for k in ("incluidas", "pendientes", "faltan_png", "no_aplica"):
            if isinstance(se2.get(k), list) and isinstance(personal["info"].get(k), list):
                se2[k] = personal["info"][k] + [x for x in se2[k] if x not in personal["info"][k]]
        for k in ("oraciones", "sin_valor"):
            se2[k] = se2.get(k, 0) + personal["info"].get(k, 0)
    if se2["excel"] is not None:
        incluidas += [f"Series: {s_}" for s_ in se2["incluidas"]]

    # Maqueta p. 96, "Comercio exterior": la maqueta solo trae la lista de gráficas que llevaría;
    # se copia tal cual (5 nov 2026, word/inicio.py). Sin fuente definida todavía.
    avisos_inicio.append(pagina_sin_resolver_vf(doc, TITULO_P96, LINEAS_P96, pagina="p. 96"))
    incluidas.append("Comercio exterior (sin datos, como la maqueta)")

    # Cierre: "Clasificadores" (maqueta, p. 97), tabla Nivel / Código / Nombre
    # con el rector y las unidades de InsTot (word/inicio.py).
    ok_c, av = pagina_clasificadores(doc, wb, IND, IND_C)
    avisos_inicio += av
    if ok_c:
        incluidas.append("Clasificadores")

    salida = outdir / f"{industria}_MIP2018_Reporte_graficas_estilo_Automotriz.docx"
    doc.save(salida)

    # §11 — antiesqueleto: el docx debe existir y tener imágenes reales
    assert salida.exists() and salida.stat().st_size > 10000, "Word vacío"
    for k, p in imgs.items():
        assert p.exists() and p.stat().st_size > 1000, f"Gráfica vacía: {k}"
    # Las carpetas graficas/ eran de trabajo: con el Word guardado y todas sus
    # gráficas dentro, se borran. Si faltó alguna, se conservan para revisar.
    # Sin carpeta Indicadores_CE (opción 2) también se borra la de MIP (23 oct 2026,
    # revisión de Alejandro): borrar_png_temporales ya tolera carpeta_ce = None.
    if not faltantes and (ce["carpeta"] is None or not ce["faltan_png"]):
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
    if frases_faltan:
        con.aviso("Frases propias de la industria que la tutora aún no da (word/textos_industria.py, "
                  "pregunta D-1); su oración se omite o va en su forma general: "
                  + ", ".join(frases_faltan))
        problemas.append(f"{len(frases_faltan)} frase(s) propia(s) sin dar")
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
        if ce.get("clases"):
            con.nota(f"Oraciones por clase de lectura directa (W-D Censos): {ce['clases']} "
                     "en ingresos por internet, informales e informales por sexo.")
        if ce["comparativas"]:
            con.aviso(f"Oraciones comparativas con [PENDIENTE]: {ce['comparativas']} "
                      "(falta la hoja Oraciones del Excel 01 o un valor; tarea E11).")
            problemas.append(f"{ce['comparativas']} oraciones sin valor (E11)")
    # Páginas de series del INEGI: de dónde salió cada cifra y qué quedó pendiente
    con.paso("Páginas de series del INEGI (PIB, EMIM, INPC, INPP):")
    if se["excel"] is None:
        # Pendiente 9.62 (26 nov 2026): antes era una nota y el resumen salía ✔ aunque el Word
        # no trajera las páginas de series; ahora es aviso y el Word lleva [PENDIENTE].
        con.aviso("SIN EXCEL DE SERIES: no hay resultados/<Industria>/Series/Series_*_Resultados.xlsx "
                  "(falta correr python3 ejecutar_series.py, paso 1b); las páginas 4 a 7, 75, 76 y "
                  "90 a 95 llevan [PENDIENTE] en el Word.")
        problemas.append("sin Excel de series")
    else:
        con.nota(f"Datos leídos de: {se['excel'].resolve()}")
        con.nota("Páginas: " + "; ".join(se["incluidas"] + se2["incluidas"]) + ".")
        con.nota(f"Cifras leídas de la hoja Oraciones: {se['oraciones'] + se2['oraciones']}; "
                 f"rótulos sin valor (van con [PENDIENTE] o nota): {se['sin_valor'] + se2['sin_valor']}.")
        faltan_s = se["faltan_png"] + se2["faltan_png"]
        if faltan_s:
            con.aviso(f"Gráficas NO insertadas ({len(faltan_s)}; faltan en Series/graficas/, las dibuja "
                      "graficas_series.py del EQUIPO EXCEL): " + ", ".join(faltan_s))
            problemas.append(f"{len(faltan_s)} PNG de series")
        no_aplican = se.get("no_aplica", []) + se2.get("no_aplica", [])
        if no_aplican:
            con.nota("No aplican a esta industria (van como nota en el Word, sin [PENDIENTE]): "
                     + " | ".join(no_aplican))
        otros_s = [p_ for p_ in se["pendientes"] + se2["pendientes"] if not p_.startswith("falta Series/graficas/")]
        if otros_s:
            con.aviso("PENDIENTES de series: " + " | ".join(otros_s))
            problemas.append(f"{len(otros_s)} pendiente(s) de series")
    if est.info["faltan_png"]:
        con.aviso(f"Gráficas de estados NO insertadas ({len(est.info['faltan_png'])}; las dibuja "
                  "motores/graficas_estados.py): " + ", ".join(est.info["faltan_png"]))
        problemas.append(f"{len(est.info['faltan_png'])} PNG de estados")
    otros_est = [p_ for p_ in est.info["pendientes"] if not p_.startswith("falta CE_Estados/graficas/")]
    if otros_est:
        con.aviso("PENDIENTES de estados e históricos: " + " | ".join(otros_est))
        problemas.append(f"{len(otros_est)} pendiente(s) de estados e históricos")
    otros_ce = [p for p in ce["pendientes"] if not p.startswith("falta graficas/")]
    if otros_ce:
        con.aviso("PENDIENTES de Censos: " + " | ".join(otros_ce))
        problemas.append(f"{len(otros_ce)} pendiente(s) de Censos")
    if avisos_inicio:
        con.nota("Apertura y cierre (W-F): " + " | ".join(avisos_inicio))
    if omitidas:
        con.nota("Oraciones que no aplican a esta industria (se omiten): " + " | ".join(omitidas))
    if uc:
        con.nota(f"Por {nivel_clases} (W-D): {pag_clases} páginas (proveedores, origen y "
                 f"clientes) y {ora_clases} oraciones en demandas y demanda final, "
                 f"leídas de los bloques por unidad del Excel.")
    if avisos_clases:
        con.aviso(f"Por {nivel_clases}, omitido por falta de datos: " + " | ".join(avisos_clases))
        problemas.append(f"{len(avisos_clases)} página(s) u oración(es) por {nivel_clases} omitida(s)")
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
