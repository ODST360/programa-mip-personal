#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
prueba_series_mensuales.py — Corre motores/series_mensuales.py (W-B) para una o varias
industrias del catálogo e imprime lo que irá al Excel de series: hojas, filas de Oraciones
con su origen, filas de Validacion y avisos. No escribe archivos ni forma parte del programa.

Uso, desde la raíz:
    python3 pruebas/prueba_series_mensuales.py                    # todas las industrias
    python3 pruebas/prueba_series_mensuales.py calzado cerveza    # solo esas
    python3 pruebas/prueba_series_mensuales.py calzado --solo-copias   # sin consultar al INEGI
    python3 pruebas/prueba_series_mensuales.py calzado --copias /tmp/copias  # copias fuera de datos/

Sin --solo-copias los IQY del INPC y del INPP se reconsultan al INEGI y la copia CSV del
día se escribe junto al IQY (en datos/series/comunes/) o en la carpeta de --copias.
"""
import sys
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ / "motores"))
sys.path.insert(0, str(RAIZ))
import catalogo_industrias as catalogo  # noqa: E402
import consola as con  # noqa: E402
import series_mensuales as sm  # noqa: E402


def main():
    args = sys.argv[1:]
    solo_copias = "--solo-copias" in args
    copias = None
    if "--copias" in args:
        i = args.index("--copias")
        copias = args[i + 1]
        del args[i:i + 2]
    pedidas = [a for a in args if not a.startswith("--")] or sorted(catalogo.CATALOGO)
    for clave in pedidas:
        con.seccion(f"{clave}  (series mensuales)")
        try:
            r = sm.series_mensuales(clave, carpeta_copias=copias, solo_copias=solo_copias)
        except ValueError as e:
            con.error(str(e))
            continue
        con.nota(f"industria {r['codigo_industria']}; clases {r['clases']}", sangria=3)
        for hoja, d in r["hojas"].items():
            t = d["tabla"]
            if t is None:
                con.aviso(f"{hoja}: sin tabla ({d['motivo']})")
            else:
                con.ok(f"{hoja}: {len(t['filas'])} periodos, {t['filas'][0][0]} a {t['filas'][-1][0]}; "
                       f"series: {', '.join(s['nombre'] for s in t['series'])}")
        print("   Oraciones:")
        for o in r["oraciones"]:
            valor = "(vacío)" if o["valor"] is None else o["valor"]
            print(f"     {o['rotulo']:48} {valor!s:22} {o['origen'][:110]}")
        print("   Validacion:")
        for v in r["validacion"]:
            print(f"     {v['hoja']:22} {v['estado']:20} datos del {v['fecha_datos']}  {v['primer_periodo']} a "
                  f"{v['ultimo_periodo']}  base: {v['base']}  no publicados: {v['codigos_no_publicados']}")
        if r["archivos_faltantes"]:
            for patron in r["archivos_faltantes"]:
                con.tarjeta_insumo(patron, sm.INSTRUCCIONES, "datos/series/comunes/")
        print("   Avisos:")
        for a in r["avisos"]:
            print(f"     - {a}")
        print()


if __name__ == "__main__":
    main()
