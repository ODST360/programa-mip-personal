#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
recorte_por_catalogo.py — Prueba (29 oct 2026, EQUIPO WORD) de la regla de escala decidida
ese día (PLAN 6.3): los archivos de series se descargan UNA vez por fuente con todas las
ramas y clases manufactureras (`datos/series/comunes/`) y el programa recorta por industria
con `motores/catalogo_industrias.py`. No forma parte del programa; solo lee y escribe en
consola. Sirve para comprobar, antes de que el EQUIPO EXCEL lo programe en `series_inegi.py`,
que con los archivos comunes de hoy cada industria del catálogo encuentra sus series.

Uso, desde la raíz:
    python3 pruebas/recorte_por_catalogo.py                 # todas las industrias del catálogo
    python3 pruebas/recorte_por_catalogo.py calzado cemento # solo esas

Fuentes que recorta (las que hay hoy en datos/series/comunes/):
  - PIB trimestral del Banco: última copia CSV de `S1_S2_pib_trimestral_31-33_y_86_ramas*.csv`
    (87 series: total 31-33 y 86 ramas; una industria de varias ramas suma sus ramas, una
    industria de clases usa su rama rectora; la etapa 1 decidirá la regla final).
  - EMIM índices: el XLSX `EMIM_indices_*.xlsx` más reciente (314 códigos, 4 índices).
  - EMIM absolutos: el XLSX `EMIM_absolutos_*.xlsx` más reciente.
  - INPC: última copia CSV de `S9_inpc_*.csv` (el genérico por industria aún no está en el
    catálogo; se reporta el general y, si hay, el de calzado).
Nada se estima: si una fuente no publica un código, se dice "no publicado".
"""
import csv
import re
import sys
from pathlib import Path

import openpyxl

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ / "motores"))
import catalogo_industrias as catalogo  # noqa: E402

COMUNES = RAIZ / "datos" / "series" / "comunes"
MESES = {"Enero": "01", "Febrero": "02", "Marzo": "03", "Abril": "04", "Mayo": "05", "Junio": "06",
         "Julio": "07", "Agosto": "08", "Septiembre": "09", "Octubre": "10", "Noviembre": "11",
         "Diciembre": "12"}


def ultimo(patron):
    archivos = sorted(COMUNES.glob(patron))
    return archivos[-1] if archivos else None


def codigo_de(encabezado):
    """Código SCIAN al inicio del último tramo del encabezado del Banco o de precios."""
    tramo = encabezado.split(" > ")[-1]
    m = re.match(r"^(?:Total sector\s+)?(\d{2}-\d{2}|\d{3,6})\b", tramo)
    return m.group(1) if m else None


def leer_csv_banco(ruta):
    """{código: (nombre, [(periodo, valor)])} de una copia CSV del Banco o de precios."""
    filas = list(csv.reader(open(ruta, encoding="utf-8-sig")))
    enc = filas[0]
    series = {}
    for j, h in enumerate(enc[3:], 3):
        cod = codigo_de(h) or h.split(" > ")[-1].split(" (")[0]
        datos = [(f[0], f[j]) for f in filas[1:] if f and f[0][:4].isdigit() and j < len(f) and f[j].strip()]
        series[cod] = (h.split(" > ")[-1].split(" (")[0], datos)
    return series


def leer_xlsx_emim(ruta):
    """{(variable, código): (descripción, [(periodo, valor)])} del tabulado, encabezados por texto."""
    ws = openpyxl.load_workbook(ruta, read_only=True, data_only=True)["Tabulado"]
    filas = list(ws.iter_rows(values_only=True))
    i = next(k for k, f in enumerate(filas) if f and any(isinstance(c, str) and "scian" in c.lower() for c in f))
    anios, meses = filas[i], filas[i + 1]
    cols = [(j, f"{int(anios[j])}/{MESES[meses[j]]}") for j in range(3, len(anios)) if anios[j] and meses[j] in MESES]
    out = {}
    for f in filas[i + 2:]:
        if not f or f[2] is None or str(f[1]).strip().lower() != "dato":
            continue
        cod, _, desc = str(f[2]).partition(" ")
        var = str(f[0]).lstrip("-").split(" (")[0]
        datos = [(p, f[j]) for j, p in cols if isinstance(f[j], (int, float))]
        out[(var, cod)] = (desc, datos)
    return out


def main():
    pedidas = sys.argv[1:] or sorted(catalogo.CATALOGO)
    pib = leer_csv_banco(ultimo("S1_S2_pib_trimestral*.csv")) if ultimo("S1_S2_pib_trimestral*.csv") else {}
    inpc = leer_csv_banco(ultimo("S9_inpc_*.csv")) if ultimo("S9_inpc_*.csv") else {}
    emim_i = leer_xlsx_emim(ultimo("EMIM_indices_*.xlsx")) if ultimo("EMIM_indices_*.xlsx") else {}
    emim_a = leer_xlsx_emim(ultimo("EMIM_absolutos_*.xlsx")) if ultimo("EMIM_absolutos_*.xlsx") else {}
    print(f"Archivos comunes: PIB {len(pib)} series; EMIM índices {len(emim_i)} series; "
          f"EMIM absolutos {len(emim_a)} series; INPC {len(inpc)} series\n")
    for clave in pedidas:
        ind = catalogo.obtener(clave)
        if not ind:
            print(f"== {clave}: no está en el catálogo"); continue
        codigos = [c["codigo"] for c in ind["codigos"]]
        print(f"== {clave} ({ind['nombre_editorial']}): códigos {codigos}")
        ramas = [c for c in codigos if len(c) == 4] or sorted({c[:4] for c in codigos})
        for r in ramas:
            if r in pib:
                p, v = pib[r][1][-1]
                print(f"   PIB trimestral rama {r}: {len(pib[r][1])} trimestres, último {p} = {float(v):,.1f} mdp 2018")
            else:
                print(f"   PIB trimestral rama {r}: no publicado en el Banco (nivel rama)")
        for var in ("Índice de volumen físico de la producción", "Índice de personal ocupado total"):
            hay = [c for c in codigos if (var, c) in emim_i]
            no = [c for c in codigos if (var, c) not in emim_i]
            if hay:
                c0 = hay[0]; p, v = emim_i[(var, c0)][1][-1]
                print(f"   EMIM {var[:32]}…: publicados {hay}; último {c0} {p} = {v}" + (f"; no publicados {no}" if no else ""))
            else:
                print(f"   EMIM {var[:32]}…: ningún código publicado {codigos}")
        hay = [c for c in codigos if ("Personal ocupado total", c) in emim_a]
        if hay:
            c0 = hay[0]; p, v = emim_a[("Personal ocupado total", c0)][1][-1]
            print(f"   EMIM personas: publicados {hay}; último {c0} {p} = {v:,.0f} personas")
        gen = inpc.get("Índice general")
        if gen:
            p, v = gen[1][-1]; print(f"   INPC general: último {p} = {float(v):.1f} (genérico de la industria: pendiente en el catálogo)")
        print()


if __name__ == "__main__":
    main()
