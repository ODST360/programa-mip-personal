#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
escribir_excel_series_provisional.py — Excel de series PROVISIONAL para probar el lado Word
(EQUIPO WORD, 1 nov 2026). NO forma parte del programa: el Excel definitivo
`Series_<Industria>_Resultados.xlsx` lo escribe `series_inegi.py` del EQUIPO EXCEL cuando
reescriba su rama. Este script solo vuelca lo que devuelve `motores/series_mensuales.py`
y `motores/series_pib.py` (S1 y S2, PIB trimestral; reparto del 2 nov 2026) con la forma
propuesta en PLAN_EQUIPO.md 5.7, para que `reporte_mip.py --series` pueda armar las páginas
4, 5, 6, 76 y 91 a 95 antes de que exista el definitivo. S3, S7 y S8 no van: son del EQUIPO
EXCEL.

Escribe en resultados/<Industria>/Series/Series_<Industria>_Resultados.xlsx, junto a la carpeta
MIP/ de cada industria que ya tenga resultados (la misma ruta que usará el Excel definitivo,
prompt 07, "Salida"), para que `python3 reporte_mip.py` lo encuentre solo. resultados/ no se
versiona. La primera fila de Validacion dice que el archivo es provisional; cuando corra el
paso 1b definitivo, lo sustituye.

Uso, desde la raíz:
    python3 pruebas/escribir_excel_series_provisional.py                 # todas las industrias con resultados/
    python3 pruebas/escribir_excel_series_provisional.py Calzado         # una (nombre de su carpeta en resultados/)
    python3 pruebas/escribir_excel_series_provisional.py Calzado --solo-copias   # sin consultar al INEGI
"""
import sys
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ / "motores"))
sys.path.insert(0, str(RAIZ))
import catalogo_industrias as catalogo  # noqa: E402
import consola as con  # noqa: E402
import series_mensuales as sm  # noqa: E402
import series_pib as sp  # noqa: E402

RESULTADOS = RAIZ / "resultados"
ORDEN_HOJAS = (sp.HOJA_S1, sp.HOJA_S2, sm.HOJA_S4, sm.HOJA_S5, sm.HOJA_S6, sm.HOJA_S9, sm.HOJA_S10)
AVISO_PROVISIONAL = ("ARCHIVO PROVISIONAL DE PRUEBA del EQUIPO WORD "
                     "(pruebas/escribir_excel_series_provisional.py): el Excel de series "
                     "definitivo lo escribe series_inegi.py del EQUIPO EXCEL. Solo hojas S1 y S2 "
                     "(PIB trimestral) y de la familia mensual.")


def encabezado_columna(serie):
    """`<código> - <nombre>` cuando el nombre empieza con código SCIAN; si no, el nombre tal
    como lo publica el INEGI ("Índice general", "38 Calzado")."""
    codigo = sm.codigo_de(serie["nombre"])
    if codigo:
        resto = serie["nombre"][len(codigo):].strip()
        return f"{codigo} - {resto}" if resto else codigo
    return serie["nombre"]


def numero(texto):
    d = sm.a_decimal(texto)
    return float(d) if d is not None else None


def industrias_con_resultados():
    """[(carpeta de resultados, clave del catálogo)] de las industrias que ya tienen MIP/ en
    resultados/; la clave se resuelve con el catálogo (nombre de la carpeta en minúsculas o
    uno de sus aliases). Las que el catálogo no reconoce se avisan y se omiten."""
    pares, sin_clave = [], []
    for carpeta in sorted(p for p in RESULTADOS.iterdir() if p.is_dir() and (p / "MIP").is_dir()):
        clave = carpeta.name.lower()
        if catalogo.obtener(clave) is not None:
            pares.append((carpeta, catalogo.ALIASES.get(clave, clave)))
        else:
            sin_clave.append(carpeta.name)
    return pares, sin_clave


def escribir(carpeta_industria, clave, solo_copias):
    r = sm.series_mensuales(clave, solo_copias=solo_copias)
    pib = sp.series_pib(clave, solo_copias=solo_copias)
    r["hojas"].update(pib["hojas"])
    r["oraciones"] = pib["oraciones"] + r["oraciones"]
    r["validacion"] = pib["validacion"] + r["validacion"]
    r["avisos"] = pib["avisos"] + r["avisos"]
    carpeta = carpeta_industria / "Series"
    carpeta.mkdir(parents=True, exist_ok=True)
    ruta = carpeta / f"Series_{carpeta_industria.name.lower()}_Resultados.xlsx"

    wb = Workbook()
    wb.remove(wb.active)
    for hoja in ORDEN_HOJAS:
        ws = wb.create_sheet(hoja)
        d = r["hojas"][hoja]
        tabla = d["tabla"]
        if tabla is None:
            ws.append([f"Sin datos: {d['motivo']}"])
            continue
        ws.append(["Periodo", "Marca"] + [encabezado_columna(s) for s in tabla["series"]] + ["Unidad"])
        unidad = tabla["series"][0]["unidad"]
        for f in tabla["filas"]:
            ws.append([f[0], f[1]] + [numero(f[s["columna"]]) for s in tabla["series"]] + [unidad])

    ws = wb.create_sheet("Oraciones")
    ws.append(["Sección del Word", "Rótulo", "Valor", "Regla", "Origen"])
    for o in r["oraciones"]:
        ws.append([o["seccion"], o["rotulo"], o["valor"], o["regla"], o["origen"]])

    ws = wb.create_sheet("Validacion")
    ws.append([AVISO_PROVISIONAL])
    ws.append([f"Generado el {datetime.now():%Y-%m-%d %H:%M} con motores/series_pib.py y series_mensuales.py; industria "
               f"{clave} ({r['nombre_editorial']}); código industria {r['codigo_industria']}; clases {r['clases']}"])
    ws.append([])
    campos = ["hoja", "archivo", "direccion", "estado", "descarga", "copia", "fecha_datos", "observaciones",
              "primer_periodo", "ultimo_periodo", "unidad", "base", "codigos_pedidos", "codigos_recibidos",
              "codigos_no_publicados", "notas"]
    ws.append(campos)
    for v in r["validacion"]:
        ws.append([", ".join(map(str, v[c])) if isinstance(v[c], list) else v[c] for c in campos])
    ws.append([])
    ws.append(["Avisos"])
    for a in r["avisos"]:
        ws.append([a])
    wb.save(ruta)
    return ruta, r


def main():
    args = sys.argv[1:]
    solo_copias = "--solo-copias" in args
    pedidas = [a.lower() for a in args if not a.startswith("--")]
    con.portada("EXCEL DE SERIES PROVISIONAL (prueba del EQUIPO WORD)", None, None,
                "pruebas/escribir_excel_series_provisional.py")
    if not RESULTADOS.is_dir():
        con.error("No existe resultados/: corre antes 'python3 ejecutar.py' (opción 3).")
        return 1
    pares, sin_clave = industrias_con_resultados()
    if pedidas:
        pares = [(c, k) for c, k in pares if c.name.lower() in pedidas]
    if sin_clave:
        con.aviso("Carpetas de resultados/ que el catálogo no reconoce (se omiten): " + ", ".join(sin_clave))
    for carpeta, clave in pares:
        ruta, r = escribir(carpeta, clave, solo_copias)
        con_valor = sum(1 for o in r["oraciones"] if o["valor"] not in (None, sm.NO_SE_PUBLICA))
        no_pub = sum(1 for o in r["oraciones"] if o["valor"] == sm.NO_SE_PUBLICA)
        con.ok(f"{carpeta.name}: {ruta.relative_to(RAIZ)} ({con_valor} de {len(r['oraciones'])} rótulos con valor"
               + (f"; {no_pub} «{sm.NO_SE_PUBLICA}»" if no_pub else "") + ")")
    con.nota("Excel PROVISIONALES (lo dice su hoja Validacion): el definitivo lo escribe series_inegi.py "
             "del EQUIPO EXCEL en la misma ruta. Ahora 'python3 reporte_mip.py' incluye las páginas de series.",
             sangria=3)
    return 0


if __name__ == "__main__":
    sys.exit(main())
