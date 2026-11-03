#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
prueba_series_inegi.py — Prueba del núcleo de series del INEGI (25 oct 2026, EQUIPO EXCEL,
tarea S-B, PLAN_EQUIPO.md 6.3; contrato en prompts/07_Series_INEGI.md, "Cómo lee un IQY").

No forma parte del programa: no la corren ejecutar.py ni reporte_mip.py, y no escribe el
Excel de series (eso será series_inegi.py, en la raíz, cuando exista el contrato 5.7).
Usa motores/series_inegi.py tal cual y solo imprime lo que el núcleo devuelve: lo que irá
a la hoja Validacion de cada serie y sus avisos. Solo librería estándar.

Uso, desde la raíz del repositorio (cmd de Windows):
    python pruebas\\prueba_series_inegi.py datos\\series\\calzado
    python pruebas\\prueba_series_inegi.py datos\\series\\calzado\\S1_S2_pib_trimestral_constantes.iqy
    python pruebas\\prueba_series_inegi.py datos\\series\\calzado --copias C:\\Temp\\copias_series

Acepta uno o varios IQY o carpetas (de una carpeta toma todos sus .iqy). Con --copias, la
copia CSV del día se guarda en esa carpeta en lugar de junto al IQY, y la última copia se
busca también ahí: sirve para probar sin escribir nada en datos/. Necesita internet para
traer datos nuevos; sin internet usa la última copia y lo dice.

Si falta un archivo (un IQY que no existe, o la copia CSV cuando el INEGI no responde y no
hay ninguna), muestra la tarjeta de instrucciones de datos/series/comunes/INSTRUCCIONES.md
para cada nombre de `archivos_faltantes` (consola.tarjeta_insumo, tarea 9.48 e).
"""
import argparse
import sys
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ / "motores"))
sys.path.insert(0, str(RAIZ))
import series_inegi  # noqa: E402  (núcleo del EQUIPO EXCEL)
import consola as con  # noqa: E402  (compartido: solo presenta mensajes)

INSTRUCCIONES = RAIZ / "datos" / "series" / "comunes" / "INSTRUCCIONES.md"


def iqys(rutas):
    """Los IQY de la lista: archivos .iqy tal cual y, de cada carpeta, sus .iqy en orden.
    Un .iqy que no existe también pasa, para que el núcleo lo dé como faltante y se vea su
    tarjeta de instrucciones."""
    salida = []
    for r in rutas:
        p = Path(r)
        if p.is_dir():
            salida.extend(sorted(p.glob("*.iqy")))
        elif p.suffix.lower() == ".iqy":
            salida.append(p)
        else:
            print(f"AVISO: {r} no es un IQY ni una carpeta; se omite.")
    return salida


def mostrar(r):
    """Imprime lo que el núcleo devolvió para un IQY (los campos de Validacion)."""
    print(f"\n=== {r['iqy']}")
    print(f"  dirección consultada: {r['direccion']}")
    print(f"  estado: {r['estado']} | datos del {r['fecha_datos']} | descarga: {r['descarga']}")
    print(f"  copia: {r['copia']}")
    print(f"  observaciones: {r['observaciones']}; primer periodo {r['primer_periodo']}, "
          f"último {r['ultimo_periodo']}")
    print(f"  series: {len(r['series'])} (claves distintas en el IQY: {r['claves_esperadas']})")
    for s in r["series"]:
        extra = []
        if s["vacias"]:
            extra.append(f"{s['vacias']} vacías")
        if s["no_disponibles"]:
            extra.append(f"{s['no_disponibles']} ND")
        print(f"    - {s['nombre'][:70]} | {s['unidad']} | {s['frecuencia']} "
              f"{' '.join(s['llamadas'])}" + (f" | {', '.join(extra)}" if extra else ""))
    if r["columnas_quitadas"]:
        print(f"  columnas quitadas: {len(r['columnas_quitadas'])}")
        for c in r["columnas_quitadas"]:
            print(f"    - …{c['encabezado'][-110:]}")
    print(f"  notas y fuente: {r['notas']}")
    for a in r["avisos"]:
        print(f"  AVISO: {a}")


def main():
    ap = argparse.ArgumentParser(description="Prueba del núcleo de series del INEGI "
                                             "(motores/series_inegi.py).")
    ap.add_argument("rutas", nargs="+", help="IQY o carpetas con IQY")
    ap.add_argument("--copias", metavar="CARPETA",
                    help="carpeta donde guardar las copias CSV (por omisión, junto a cada IQY)")
    args = ap.parse_args()
    lista = iqys(args.rutas)
    if not lista:
        raise SystemExit("No se encontró ningún IQY.")
    for ruta in lista:
        try:
            resultado = series_inegi.obtener_serie(ruta, args.copias)
        except ValueError as e:                      # el archivo no es un IQY del Banco
            print(f"\n=== {ruta.name}\n  ERROR: {e}")
            continue
        mostrar(resultado)
        for nombre in resultado["archivos_faltantes"]:
            con.tarjeta_insumo(nombre, INSTRUCCIONES, ruta.parent)


if __name__ == "__main__":
    main()
