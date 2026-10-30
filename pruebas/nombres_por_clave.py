#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
nombres_por_clave.py — Diagnóstico (25 oct 2026, EQUIPO EXCEL, tarea S-A del PLAN 6.3):
pregunta al Banco de Indicadores el nombre de cada clave de serie (cveser) de uno o varios
IQY, UNA CLAVE POR CONSULTA, para documentar el catálogo datos/series/claves_series.xlsx
sin suponer el orden de las columnas.

Por qué: en una consulta con varias claves la tabla no siempre trae una columna por clave
en el orden de cveser. S4_S5_S6 lleva 20 claves (18 distintas) y su respuesta trae 17
columnas después de quitar las repetidas (hallazgo del 22 oct, ver prueba_iqy.py). Si se
pide cada clave sola, el encabezado que devuelve el Banco es el de esa clave, sin
ambigüedad.

No forma parte del programa ni lo corre ejecutar.py. Solo librería estándar.

Uso, desde la raíz del repositorio:
    python pruebas/nombres_por_clave.py datos/series/calzado/*.iqy

Escribe nombres_por_clave_AAAA-MM-DD.csv en la carpeta actual (UTF-8 con BOM, para que
Excel lea bien los acentos), con una fila por clave y encabezado devuelto. Si una clave
regresa dos encabezados (la serie cuelga de dos ramas del árbol), escribe las dos filas.
No inventa nada: si una consulta falla, lo anota en la columna "Error" y sigue.
"""
import csv
import glob
import re
import sys
import time
import urllib.request
from datetime import date
from html.parser import HTMLParser
from pathlib import Path

PAUSA_SEGUNDOS = 0.5  # entre consultas, para no saturar el Banco


class _Tablas(HTMLParser):
    """Todas las tablas del HTML como listas de filas de texto (igual que prueba_iqy.py)."""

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


def leer_iqy(ruta):
    """(dirección, parámetros) de un IQY del Banco: línea 1 y línea 2."""
    lineas = [l.strip() for l in Path(ruta).read_text(encoding="utf-8", errors="replace").splitlines()
              if l.strip()]
    if len(lineas) < 2 or not lineas[0].lower().startswith("http"):
        raise SystemExit(f"{ruta}: no parece un IQY del Banco (dirección y parámetros).")
    return lineas[0], lineas[1]


def separar_parametros(parametros):
    """(claves de cveser, ramas o None, demás parámetros sin tocar)."""
    claves, ramas, resto = [], None, []
    for p in parametros.split("&"):
        if p.startswith("cveser="):
            claves = [c for c in p[len("cveser="):].split(",") if c]
        elif p.startswith("ramas="):
            ramas = [r for r in p[len("ramas="):].split(",") if r]
        else:
            resto.append(p)
    return claves, ramas, resto


def pedir(direccion, parametros):
    """POST con los parámetros, igual que Excel (y que prueba_iqy.py)."""
    req = urllib.request.Request(direccion, data=parametros.encode("utf-8"),
                                 headers={"User-Agent": "Mozilla/5.0 (programa MIP)"})
    with urllib.request.urlopen(req, timeout=90) as r:
        cuerpo = r.read()
        tipo = r.headers.get("Content-Type", "")
    m = re.search(r"charset=([\w-]+)", tipo)
    return cuerpo.decode(m.group(1) if m else "utf-8", errors="replace")


def encabezados_de_series(html):
    """Encabezados de las series (sin "Periodos" ni "Área geográfica"), o None."""
    p = _Tablas()
    p.feed(html)
    for t in p.tablas:
        if t and t[0] and t[0][0].strip().lower() == "periodos":
            return [h for h in t[0][2:] if h]
    return None


def main():
    rutas = []
    for patron in sys.argv[1:]:
        rutas += sorted(glob.glob(patron)) or [patron]  # cmd no expande el asterisco
    if not rutas:
        raise SystemExit(__doc__)
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except (AttributeError, ValueError):
        pass

    salida = Path(f"nombres_por_clave_{date.today().isoformat()}.csv")
    filas = []
    for ruta in rutas:
        direccion, parametros = leer_iqy(ruta)
        claves, ramas, resto = separar_parametros(parametros)
        distintas = list(dict.fromkeys(claves))
        print(f"{Path(ruta).name}: {len(claves)} claves en cveser, {len(distintas)} distintas")
        for i, clave in enumerate(distintas, 1):
            veces = claves.count(clave)
            consulta = [f"cveser={clave}"]
            # Si el IQY trae "ramas" (una por clave), se manda la que corresponde a esta clave.
            if ramas and len(ramas) == len(claves):
                consulta.append(f"ramas={ramas[claves.index(clave)]}")
            try:
                encs = encabezados_de_series(pedir(direccion, "&".join(consulta + resto)))
                error = "" if encs else "la respuesta no trae la tabla 'Periodos'"
            except Exception as e:  # se anota y se sigue con la siguiente clave
                encs, error = None, f"{type(e).__name__}: {e}"
            for enc in (encs or [""]):
                filas.append([Path(ruta).name, clave, veces, len(encs or []), enc, error])
            print(f"  {i}/{len(distintas)} clave {clave}: {len(encs or [])} encabezado(s) {error}")
            time.sleep(PAUSA_SEGUNDOS)

    with open(salida, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["IQY", "Clave", "Veces en cveser", "Encabezados devueltos", "Encabezado", "Error"])
        w.writerows(filas)
    errores = sum(1 for f in filas if f[5])
    print(f"Listo: {salida} ({len(filas)} filas, {errores} con error)")


if __name__ == "__main__":
    main()
