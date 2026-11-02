#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
escribir_excel_series_provisional.py — Excel de series PROVISIONAL para probar el lado Word
(EQUIPO WORD, 1 nov 2026). NO forma parte del programa: el Excel definitivo
`Series_<Industria>_Resultados.xlsx` lo escribe `series_inegi.py` del EQUIPO EXCEL cuando
reescriba su rama. Este script solo vuelca lo que devuelve `motores/series_mensuales.py`
con la forma propuesta en PLAN_EQUIPO.md 5.7, para que `reporte_mip.py --series` pueda
armar las páginas 5, 76 y 91 a 95 antes de que exista el definitivo. Las hojas de la
familia SCNM (S1, S2, S3, S7, S8) no van: no son de este equipo.

Escribe en pruebas/salida/<Industria>/Series/ (carpeta ignorada por git), nunca en
resultados/. La primera fila de Validacion dice que el archivo es provisional.

Uso, desde la raíz:
    python3 pruebas/escribir_excel_series_provisional.py                 # todas las industrias
    python3 pruebas/escribir_excel_series_provisional.py calzado         # una
    python3 pruebas/escribir_excel_series_provisional.py calzado --solo-copias   # sin INEGI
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

SALIDA = RAIZ / "pruebas" / "salida"
ORDEN_HOJAS = (sm.HOJA_S4, sm.HOJA_S5, sm.HOJA_S6, sm.HOJA_S9, sm.HOJA_S10)
AVISO_PROVISIONAL = ("ARCHIVO PROVISIONAL DE PRUEBA del EQUIPO WORD "
                     "(pruebas/escribir_excel_series_provisional.py): el Excel de series "
                     "definitivo lo escribe series_inegi.py del EQUIPO EXCEL. Solo hojas de la "
                     "familia mensual.")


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


def escribir(clave, solo_copias):
    r = sm.series_mensuales(clave, solo_copias=solo_copias)
    nombre_carpeta = clave.replace("_", " ").title().replace(" ", "")
    carpeta = SALIDA / nombre_carpeta / "Series"
    carpeta.mkdir(parents=True, exist_ok=True)
    ruta = carpeta / f"Series_{nombre_carpeta}_Resultados.xlsx"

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
    ws.append([f"Generado el {datetime.now():%Y-%m-%d %H:%M} con motores/series_mensuales.py; industria "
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
    pedidas = [a for a in args if not a.startswith("--")] or sorted(catalogo.CATALOGO)
    con.portada("EXCEL DE SERIES PROVISIONAL (prueba del EQUIPO WORD)", None, None,
                "pruebas/escribir_excel_series_provisional.py")
    for clave in pedidas:
        ruta, r = escribir(clave, solo_copias)
        con_valor = sum(1 for o in r["oraciones"] if o["valor"] is not None)
        con.ok(f"{clave}: {ruta.relative_to(RAIZ)} ({con_valor} de {len(r['oraciones'])} rótulos con valor)")
    con.nota("Estos Excel son de prueba y no viajan en la entrega (pruebas/salida/ está en .gitignore).", sangria=3)


if __name__ == "__main__":
    main()
