#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
prueba_iqy_precios.py — Prueba local (28 oct 2026, EQUIPO WORD): lee uno o varios IQY de la
herramienta de ÍNDICES DE PRECIOS del INEGI (INPC por genérico, INPP por rama y clase) con
`motores/lector_precios_iqy.py`, sin token, e imprime lo que irá a la hoja Validacion con la
misma forma que `pruebas/prueba_series_inegi.py` del EQUIPO EXCEL. Exploración de fuentes
(PLAN 6.3, acuerdo del 27 oct); no forma parte del programa. Solo librería estándar.

Uso, desde la raíz del repositorio:
    python3 pruebas/prueba_iqy_precios.py datos/series/calzado/S10_inpp_3162_base2025.iqy
    python3 pruebas/prueba_iqy_precios.py datos/series/calzado --copias <carpeta temporal>

Con --copias la copia CSV del día se guarda ahí (y se busca ahí la última copia) para no
escribir en datos/. Sin internet usa la última copia y lo dice.

Formato del IQY y de la respuesta: docstring de `lector_precios_iqy.py` y la sección 6 de
`documentos/Exploracion_fuentes_series_2026-10-28.md`. En resumen: dirección
`indicesdepreciosv2/Exportacion.aspx`, archivo en Windows-1252, los corchetes del IQY son
preguntas que Excel hace al usuario (se sustituyen por años), la respuesta trae ocho filas
de metadatos con rótulo (Título, Periodo disponible, Periodicidad, Tipo cifra, Unidad,
Fuente, Aviso y Fecha, que trae la clave) y después un mes por fila ("Ene 1969").
"""
import argparse
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "motores"))
import lector_precios_iqy as lector  # noqa: E402


def iqys(rutas):
    salida = []
    for r in rutas:
        p = Path(r)
        if p.is_dir():
            salida.extend(sorted(q for q in p.iterdir() if q.suffix.lower() == ".iqy"))
        elif p.suffix.lower() == ".iqy" and p.is_file():
            salida.append(p)
        else:
            print(f"AVISO: {r} no es un IQY ni una carpeta; se omite.")
    return salida


def mostrar(r):
    print(f"\n=== {r['iqy']}")
    print(f"  dirección consultada: {r['direccion']}")
    print(f"  estado: {r['estado']} | datos del {r['fecha_datos']} | descarga: {r['descarga']}")
    print(f"  copia: {r['copia']}")
    print(f"  observaciones: {r['observaciones']}; primer periodo {r['primer_periodo']}, "
          f"último {r['ultimo_periodo']}")
    print(f"  series: {len(r['series'])} (claves distintas en el IQY: {r['claves_esperadas']})")
    for s in r["series"]:
        extra = f" | {s['vacias']} vacías" if s["vacias"] else ""
        print(f"    - {s.get('clave', '')}: {s['nombre'][:80]} | {s['unidad']} | {s['frecuencia']}{extra}")
    if r["tabla"] is not None:
        print(f"  últimos valores: {r['tabla']['filas'][-1][3:]}")
    print(f"  notas y fuente: {r['notas']}")
    for a in r["avisos"]:
        print(f"  AVISO: {a}")


def main():
    ap = argparse.ArgumentParser(description="Prueba del lector de IQY de índices de precios.")
    ap.add_argument("rutas", nargs="+", help="IQY o carpetas con IQY")
    ap.add_argument("--copias", metavar="CARPETA", help="dónde guardar las copias CSV")
    args = ap.parse_args()
    lista = iqys(args.rutas)
    if not lista:
        raise SystemExit("No se encontró ningún IQY.")
    for ruta in lista:
        try:
            mostrar(lector.obtener_serie(ruta, args.copias))
        except ValueError as e:
            print(f"\n=== {ruta.name}\n  ERROR: {e}")


if __name__ == "__main__":
    main()
