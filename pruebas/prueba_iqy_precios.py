#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
prueba_iqy_precios.py — Prueba local (28 oct 2026, EQUIPO WORD): comprueba que un IQY de la
herramienta de ÍNDICES DE PRECIOS del INEGI (INPC por genérico, INPP por rama y clase) se
puede leer desde Python sin token, igual que los del Banco de Indicadores, y deja la tabla
como CSV. Exploración de fuentes (PLAN_EQUIPO.md 6.3, acuerdo del 27 oct); no forma parte
del programa: no la corren ejecutar.py ni reporte_mip.py. Solo librería estándar.

Uso, desde la raíz del repositorio:
    python3 pruebas/prueba_iqy_precios.py datos/series/calzado/S10_inpp_3162_base2025.iqy

Formato del IQY de índices de precios (fijado el 28 oct 2026 con dos IQY reales):
  línea 1  https://www.inegi.org.mx/app/indicesdepreciosv2/Exportacion.aspx
  línea 2  _series=e|235873,236084,…,&_formato=IQY&_orient=vertical
           &_anioI=["añoInicial","Año inicial"]&_anioF=["añoFinal","Año final"]&_meta=1
           &_tipo=Tipo de información&_info=Tipo de información&st=&idEstructura=1120
  El archivo viene en Windows-1252 (latin-1), no en UTF-8.
  Los valores entre corchetes son PREGUNTAS que Excel hace al usuario al refrescar (sintaxis
  ["nombre","texto de la pregunta"]); _tipo e _info son otra pregunta. Mandados tal cual, el
  servidor responde error 500. Para pedir desde Python: _anioI y _anioF se sustituyen por
  años (1900 y 9999 traen todo lo disponible), _tipo e _info se quitan, y _formato puede ser
  HTML, CSV, XLS, IQY o XML; aquí se usa HTML, como con el Banco.

Tabla que devuelve (distinta de la del Banco): una tabla con 8 filas de metadatos cuyo
rótulo va en la primera celda, Título (la ruta completa de la serie; el último tramo tras
la última coma es la serie: "38 Calzado", "3162 Fabricación de calzado"), Periodo
disponible ("Ene 1969-Sep 2026"), Periodicidad, Tipo cifra, Unidad ("Base Julio
2025=100"), Fuente, Aviso y Fecha (que en realidad trae la CLAVE de la serie); después una
fila por periodo con el mes abreviado y el año ("Ene 1969") y los valores con doce
decimales. No hay columna Área geográfica ni marca p1/r1 por periodo. Las filas se
reconocen por su rótulo, nunca por su posición.
"""
import csv
import re
import sys
import urllib.request
from datetime import date
from html.parser import HTMLParser
from pathlib import Path

DIRECCION_ESPERADA = "inegi.org.mx/app/indicesdepreciosv2/Exportacion.aspx"
MESES = {"ene": "01", "feb": "02", "mar": "03", "abr": "04", "may": "05", "jun": "06",
         "jul": "07", "ago": "08", "sep": "09", "oct": "10", "nov": "11", "dic": "12"}
PATRON_PERIODO = re.compile(r"^([A-Za-z]{3})\s+(\d{4})$")
ROTULOS_META = ("título", "periodo disponible", "periodicidad", "tipo cifra", "unidad",
                "fuente", "aviso", "fecha")


def leer_iqy(ruta):
    """(dirección, parámetros listos para pedir por Python). Quita las preguntas de Excel."""
    texto = Path(ruta).read_bytes().decode("latin-1")
    lineas = [l.strip() for l in texto.splitlines() if l.strip()]
    if not lineas or not lineas[0].lower().startswith("http"):
        raise SystemExit(f"{ruta} no empieza con una dirección http: no es un IQY.")
    if DIRECCION_ESPERADA not in lineas[0]:
        print(f"AVISO: la dirección no es la conocida ({DIRECCION_ESPERADA}).")
    p = lineas[1] if len(lineas) > 1 else ""
    p = re.sub(r"_anioI=\[[^\]]*\]", "_anioI=1900", p)
    p = re.sub(r"_anioF=\[[^\]]*\]", "_anioF=9999", p)
    p = re.sub(r"&_tipo=[^&]*|&_info=[^&]*", "", p)
    p = re.sub(r"_formato=\w+", "_formato=HTML", p)
    return lineas[0], p


class _Tablas(HTMLParser):
    def __init__(self):
        super().__init__()
        self.tablas, self.fila, self.celda = [], None, None

    def handle_starttag(self, tag, attrs):
        if tag == "table":
            self.tablas.append([])
        elif tag == "tr":
            self.fila = []
        elif tag in ("td", "th"):
            self.celda = ""

    def handle_endtag(self, tag):
        if tag in ("td", "th") and self.fila is not None and self.celda is not None:
            self.fila.append(re.sub(r"\s+", " ", self.celda).strip())
            self.celda = None
        elif tag == "tr" and self.tablas and self.fila is not None:
            self.tablas[-1].append(self.fila)
            self.fila = None

    def handle_data(self, data):
        if self.celda is not None:
            self.celda += data


def pedir(direccion, parametros):
    req = urllib.request.Request(direccion, data=parametros.encode("utf-8"),
                                 headers={"User-Agent": "Mozilla/5.0 (programa MIP)"})
    with urllib.request.urlopen(req, timeout=90) as r:
        return r.read().decode(r.headers.get_content_charset() or "utf-8", errors="replace")


def tabla_de_datos(html):
    """(metadatos, filas): la tabla cuya primera fila empieza con "Título". metadatos =
    {rótulo: [valor por serie]}; filas = [periodo "AAAA/MM", valores…]."""
    p = _Tablas()
    p.feed(html)
    datos = next((t for t in p.tablas if t and t[0] and t[0][0].strip().lower() == "título"), None)
    if datos is None:
        raise SystemExit("La respuesta no trae la tabla con la fila \"Título\". No se escribe nada.")
    meta, filas, descartadas = {}, [], []
    for f in datos:
        rot = f[0].strip().lower()
        m = PATRON_PERIODO.match(f[0].strip())
        if rot in ROTULOS_META:
            meta[rot] = f[1:]
        elif m and m.group(1).lower() in MESES:
            filas.append([f"{m.group(2)}/{MESES[m.group(1).lower()]}"] + f[1:])
        else:
            descartadas.append(f[0] or "(fila vacía)")
    if descartadas:
        print(f"  AVISO: {len(descartadas)} fila(s) no son periodos ni metadatos: {descartadas[:5]}")
    if "título" not in meta or not filas:
        raise SystemExit("Faltan los títulos o los periodos. No se escribe nada.")
    return meta, filas


def nombre_serie(titulo):
    """Último tramo del Título que empieza con un código SCIAN o de objeto del gasto."""
    partes = re.split(r",\s+(?=(?:\d{2}-\d{2}|\d+(?:\.\d+)*\.?)\s)", titulo)
    return partes[-1].strip() if len(partes) > 1 else titulo.rsplit(",", 1)[-1].strip()


def main():
    if len(sys.argv) < 2:
        raise SystemExit(__doc__)
    ruta = Path(sys.argv[1])
    direccion, parametros = leer_iqy(ruta)
    print(f"IQY: {ruta}\n  dirección: {direccion}\n  parámetros enviados: {parametros}")
    meta, filas = tabla_de_datos(pedir(direccion, parametros))
    # La serie es el último tramo del Título que empieza con un código ("38 Calzado", "3162
    # Fabricación de calzado", "2.2.1. Calzado"); no basta la última coma porque hay nombres
    # con comas ("316 Curtido y acabado de cuero y piel, y fabricación de productos de cuero,
    # piel y materiales sucedáneos"). Sin código ("Índice general") se toma el último tramo.
    nombres = [nombre_serie(t) for t in meta["título"]]
    claves = meta.get("fecha", [])
    print(f"  series recibidas: {len(nombres)}")
    for i, n in enumerate(nombres):
        print(f"    - {claves[i] if i < len(claves) else '?'}: {n} | {meta.get('unidad', [''] * len(nombres))[i]} "
              f"| {meta.get('periodo disponible', [''] * len(nombres))[i]}")
    print(f"  observaciones: {len(filas)}; primer periodo {filas[0][0]}, último {filas[-1][0]}")
    print(f"  últimos valores: {filas[-1][1:]}")
    salida = ruta.with_name(f"{ruta.stem}_{date.today().isoformat()}.csv")
    with open(salida, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["Periodos"] + [f"{n} ({u})" for n, u in zip(nombres, meta.get("unidad", [""] * len(nombres)))])
        w.writerow(["Clave"] + claves)
        for rot in ("título", "periodo disponible", "fuente", "aviso"):
            if rot in meta:
                w.writerow([rot.capitalize()] + meta[rot])
        w.writerows(filas)
    print(f"  copia guardada: {salida}")


if __name__ == "__main__":
    main()
