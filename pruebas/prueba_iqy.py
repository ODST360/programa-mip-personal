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

Periodos con marca (23 oct 2026): el Banco escribe la marca de preliminar o revisado
DENTRO de la celda del periodo ("2026/02 r1", "2026/08 p1"). Decisión de la tutora del
23 oct: el reporte siempre usa el último periodo disponible, aunque traiga marca. El
lector separa el periodo ("2026/02") de su marca ("r1") y guarda la marca en la columna
"Marca" del CSV (vacía si no tiene). Hasta esta fecha el filtro solo aceptaba "AAAA/MM" y
descartaba sin avisar los periodos con marca, que son justo los más recientes. Ahora
ninguna fila se descarta sin aviso: lo que no es un periodo se lista en consola.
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
ENCABEZADO_MARCA = "Marca"
# Periodo "AAAA" o "AAAA/MM" (mes o trimestre), con una marca opcional separada por espacio:
# "r1" revisado, "p1" preliminar (notas del Banco: "/p1 Preliminar /r1 Revisada").
PATRON_PERIODO = re.compile(r"^(\d{4}(?:/\d{2})?)(?:\s+/?([A-Za-z]\d+))?$")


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
    """(encabezados, filas, notas): la tabla cuyo primer encabezado es "Periodos". Los
    encabezados quedan como Periodos, Marca, Área geográfica y una columna por serie; cada
    fila, con el periodo sin marca en la primera columna y la marca ("r1", "p1" o vacía) en
    la segunda."""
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
    # Cada fila: periodo sin marca, marca (o vacía) y las demás celdas. Lo que no es un
    # periodo (filas vacías, textos sueltos) no se guarda, pero se avisa: nunca se
    # descarta una fila en silencio (decisión del 23 oct 2026, ver arriba).
    filas, descartadas = [], []
    for f in datos[1:]:
        primera = f[0].strip() if f else ""
        m = PATRON_PERIODO.match(primera)
        if m:
            filas.append([m.group(1), m.group(2) or ""] + f[1:])
        else:
            descartadas.append(primera or "(fila vacía)")
    if descartadas:
        print(f"  AVISO: {len(descartadas)} fila(s) de la tabla no son periodos y no se "
              f"guardan: {descartadas}")
    if not filas:
        raise SystemExit("La tabla no trae ningún periodo reconocible. No se escribe nada.")
    encab = [encab[0], ENCABEZADO_MARCA] + encab[1:]
    # Hallazgo del 22 oct 2026: cuando una serie cuelga de dos ramas del árbol del Banco
    # ("Indicadores económicos de coyuntura > …" y "Manufacturas > …"), la respuesta la trae
    # dos veces, con encabezados distintos pero valores idénticos en todos los periodos. Se
    # conserva la primera columna de cada juego de valores; se avisa cuántas sobraban.
    vistos, conservar = set(), []
    for j, h in enumerate(encab):
        valores = tuple(f[j] if j < len(f) else "" for f in filas)
        if j < 3 or (h and valores not in vistos):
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
    series = encab[3:]
    series = [s for s in series if s]
    print(f"  series recibidas: {len(series)}")
    for s in series:
        # el encabezado es la ruta completa del Banco; se imprime desde el indicador
        print(f"    - {s if len(s) <= 160 else '…' + s[-160:]}")
    def con_marca(f):
        return f"{f[0]} {f[1]}".strip()
    marcados = [f for f in filas if f[1]]
    print(f"  observaciones: {len(filas)}; primer periodo {con_marca(filas[0])}, "
          f"último {con_marca(filas[-1])}")
    if marcados:
        print(f"  periodos con marca: {len(marcados)} (de {con_marca(marcados[0])} a "
              f"{con_marca(marcados[-1])}); se conservan con su marca en la columna "
              f"{ENCABEZADO_MARCA}")
    print(f"  últimos valores: {filas[-1][3:3 + len(series)]}")
    print(f"  notas y fuente: {notas}")
    salida = ruta.with_name(f"{ruta.stem}_{date.today().isoformat()}.csv")
    with open(salida, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(encab[:3 + len(series)])
        for fila in filas:
            w.writerow(fila[:3 + len(series)])
        for n in notas:
            w.writerow([n])
    print(f"  copia guardada: {salida}")


if __name__ == "__main__":
    main()
