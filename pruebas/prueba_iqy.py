#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
prueba_iqy.py — Prueba local (22 oct 2026, EQUIPO WORD): comprueba que un IQY del
Banco de Indicadores se puede leer desde Python SIN token y deja la tabla como CSV.

Es la evidencia del pendiente 9.44 y la semilla del núcleo `motores/series_inegi.py`
(tarea S-B del EQUIPO EXCEL, PLAN_EQUIPO.md 6.3). No forma parte del programa: no la
corren ejecutar.py ni reporte_mip.py. Solo librería estándar.

Uso, desde la raíz del repositorio:
    python3 pruebas/prueba_iqy.py datos/series/calzado/S1_S2_pib_trimestral_constantes.iqy

Qué hace:
  1. Lee el IQY: línea 1 = dirección (https://www.inegi.org.mx/app/indicadores/exportacion.aspx),
     línea 2 = parámetros (cveser=claves de serie, aamin/aamax = años, FileFormat=iqy…).
  2. Pide la dirección con esos parámetros (POST, igual que Excel) y recibe HTML.
  3. Saca la tabla de datos por sus encabezados ("Periodos", "Área geográfica", una
     columna por serie con el nombre completo y la unidad entre paréntesis), nunca por
     posición; y las notas y la fuente del pie.
  4. Guarda la tabla como CSV UTF-8 con la fecha en el nombre, junto al IQY, e imprime
     primer y último periodo, número de observaciones y los últimos valores.
Si la dirección no responde o la tabla no trae los encabezados esperados, lo dice y
no escribe nada: no se inventa ni se rellena.
"""
import csv
import re
import sys
import urllib.request
from datetime import date
from html.parser import HTMLParser
from pathlib import Path

DIRECCION_ESPERADA = "inegi.org.mx/app/indicadores/exportacion.aspx"
ENCABEZADO_PERIODO = "periodos"
ENCABEZADO_GEO = "área geográfica"


def leer_iqy(ruta):
    """(dirección, parámetros) de un IQY del Banco de Indicadores."""
    lineas = [l.strip() for l in Path(ruta).read_text(encoding="utf-8", errors="replace").splitlines()
              if l.strip()]
    if not lineas or not lineas[0].lower().startswith("http"):
        raise SystemExit(f"El archivo {ruta} no empieza con una dirección http: no es un IQY del Banco.")
    if DIRECCION_ESPERADA not in lineas[0]:
        print(f"AVISO: la dirección no es la conocida ({DIRECCION_ESPERADA}); "
              "si el INEGI la cambió, hay que revisar el lector.")
    return lineas[0], (lineas[1] if len(lineas) > 1 else "")


class _Tablas(HTMLParser):
    """Todas las tablas del HTML como listas de filas de texto."""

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
        cuerpo = r.read()
        tipo = r.headers.get("Content-Type", "")
    m = re.search(r"charset=([\w-]+)", tipo)
    return cuerpo.decode(m.group(1) if m else "utf-8", errors="replace")


def tabla_de_datos(html):
    """(encabezados, filas, notas): la tabla cuyo primer encabezado es "Periodos"."""
    p = _Tablas()
    p.feed(html)
    datos, notas = None, []
    for t in p.tablas:
        if t and t[0] and t[0][0].strip().lower() == ENCABEZADO_PERIODO:
            datos = t
        else:
            for f in t:
                for c in f:
                    if re.match(r"(?i)^(fuente|notas? y llamadas|/[fpr]\d)", c):
                        notas.append(c)
    if datos is None:
        raise SystemExit("La respuesta no trae una tabla con el encabezado \"Periodos\": "
                         "el INEGI cambió el formato o la consulta falló. No se escribe nada.")
    encab = datos[0]
    if len(encab) < 3 or encab[1].strip().lower() != ENCABEZADO_GEO:
        raise SystemExit(f"Encabezados inesperados: {encab[:3]}. No se escribe nada.")
    filas = [f for f in datos[1:] if f and re.match(r"^\d{4}(/\d{2})?$", f[0])]
    # Hallazgo del 22 oct 2026: cuando una serie cuelga de dos ramas del árbol del Banco
    # ("Indicadores económicos de coyuntura > …" y "Manufacturas > …"), la respuesta la trae
    # dos veces, con encabezados distintos pero valores idénticos en todos los periodos. Se
    # conserva la primera columna de cada juego de valores; se avisa cuántas sobraban.
    vistos, conservar = set(), []
    for j, h in enumerate(encab):
        valores = tuple(f[j] if j < len(f) else "" for f in filas)
        if j < 2 or (h and valores not in vistos):
            conservar.append(j)
            vistos.add(valores)
    if len(conservar) < len([h for h in encab if h]):
        print(f"  AVISO: {len(encab) - len(conservar)} columna(s) repetida(s) en la respuesta; "
              "se conserva una por serie.")
        encab = [encab[j] for j in conservar]
        filas = [[f[j] if j < len(f) else "" for j in conservar] for f in filas]
    return encab, filas, notas


def main():
    if len(sys.argv) < 2:
        raise SystemExit(__doc__)
    ruta = Path(sys.argv[1])
    direccion, parametros = leer_iqy(ruta)
    print(f"IQY: {ruta}")
    print(f"  dirección: {direccion}")
    claves = re.search(r"cveser=([\d,]+)", parametros)
    anios = re.search(r"aamin=(\d+).*?aamax=(\d+)", parametros)
    print(f"  claves de serie: {claves.group(1) if claves else '?'}; "
          f"años: {anios.group(1) if anios else '?'} a {anios.group(2) if anios else '?'} "
          "(9999 = sin tope, siempre trae lo último)")
    html = pedir(direccion, parametros)
    encab, filas, notas = tabla_de_datos(html)
    series = encab[2:]
    series = [s for s in series if s]
    print(f"  series recibidas: {len(series)}")
    for s in series:
        # el encabezado es la ruta completa del Banco; se imprime desde el indicador
        print(f"    - {s if len(s) <= 160 else '…' + s[-160:]}")
    print(f"  observaciones: {len(filas)}; primer periodo {filas[0][0]}, último {filas[-1][0]}")
    print(f"  últimos valores: {filas[-1][2:2 + len(series)]}")
    print(f"  notas y fuente: {notas}")
    salida = ruta.with_name(f"{ruta.stem}_{date.today().isoformat()}.csv")
    with open(salida, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(encab[:2 + len(series)])
        for fila in filas:
            w.writerow(fila[:2 + len(series)])
        for n in notas:
            w.writerow([n])
    print(f"  copia guardada: {salida}")


if __name__ == "__main__":
    main()
