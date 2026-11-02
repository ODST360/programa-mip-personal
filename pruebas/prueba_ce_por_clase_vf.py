#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
prueba_ce_por_clase_vf.py — Las gráficas de Censos por unidad (graficas_ce.POR_UNIDAD)
contra la maqueta VF de Calzado, p. 50 a 88 (2 nov 2026, EQUIPO EXCEL).

Un CSV por indicador, pruebas/vf_calzado_ce<NN>_<nombre>.csv, con las etiquetas de las
gráficas del PDF de la VF (prompts/referencias/MaquetaCalzado26_VF.pdf) transcritas a
mano, no del Excel: así la prueba no se compara contra sí misma. Columnas: pagina_vf,
unidad, estrato ("Total" o un estrato), una columna por serie ("valor" si hay una sola)
y en_programa: "no" marca una barra que la VF dibuja y el programa omite a propósito
(estrato sin unidades económicas, regla del piloto; p. ej. 316214 y 316219 sin grandes
en la p. 61). Los ceros y enteros de la VF ("0", "4") se comparan como números.

Dibuja con la MISMA función del paso 1 (motores/graficas_ce.generar_graficas_ce) en una
carpeta temporal del sistema: no escribe en resultados/ ni en datos/. Necesita los 12
Excel CE de Calzado ya generados por ejecutar.py.

Uso, desde la raíz del repositorio (cmd de Windows):
    python pruebas\\prueba_ce_por_clase_vf.py
    python pruebas\\prueba_ce_por_clase_vf.py resultados\\Calzado\\Indicadores_CE
Termina con código 1 si alguna cifra o alguna barra no coincide con la VF.
"""
import csv
from pathlib import Path
import sys
import tempfile

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ / "motores"))
import graficas_ce  # noqa: E402  (EQUIPO EXCEL)

FIJAS = ("pagina_vf", "unidad", "estrato", "en_programa")


def leer(csv_path):
    """(series, {unidad: {"pagina", "etiquetas", serie: [valores]}}) con solo las barras
    que el programa debe dibujar (en_programa = sí); las demás se cuentan aparte."""
    out, omitidas = {}, 0
    with open(csv_path, encoding="utf-8", newline="") as f:
        lector = csv.DictReader(f)
        columnas = [c for c in lector.fieldnames if c not in FIJAS]
        series = {c: ("" if c == "valor" else c.capitalize()) for c in columnas}
        for fila in lector:
            if fila["en_programa"].strip().lower() != "sí":
                omitidas += 1
                continue
            u = out.setdefault(fila["unidad"], {"pagina": fila["pagina_vf"], "etiquetas": [],
                                                **{s: [] for s in series.values()}})
            u["etiquetas"].append(fila["estrato"])
            for col, serie in series.items():
                u[serie].append(float(fila[col]))
    return list(series.values()), out, omitidas


def main():
    carpeta = Path(sys.argv[1]) if len(sys.argv) > 1 else RAIZ / "resultados" / "Calzado" / "Indicadores_CE"
    archivos = sorted(str(x) for x in carpeta.glob("[01][0-9]_*.xlsx"))
    if not archivos:
        print(f"ERROR: no hay Excel 01_… a 12_… en {carpeta}. Corre primero ejecutar.py (Calzado).")
        return 1
    with tempfile.TemporaryDirectory() as tmp:
        generados, avisos, datos = graficas_ce.generar_graficas_ce(archivos, Path(tmp) / "graficas")
    for a in avisos:
        print(f"AVISO PNG: {a}")
    total = fallas = 0
    for csv_path in sorted(Path(__file__).resolve().parent.glob("vf_calzado_ce*.csv")):
        num = csv_path.stem.split("_")[2][2:]               # vf_calzado_ce03_… -> "03"
        series, esperados, omitidas = leer(csv_path)
        print(f"\n{csv_path.name} (indicador {num}; {omitidas} barra(s) de la VF omitidas a propósito)")
        for unidad, e in esperados.items():
            png = graficas_ce.NOMBRES[num].replace(".png", f"_{unidad}.png")
            d = datos.get(f"{num}_{unidad}")
            if d is None or png not in generados:
                print(f"  p. {e['pagina']:3} {unidad:8} {png:40} NO SE DIBUJÓ")
                fallas += 1
                continue
            problemas = []
            if d["etiquetas"] != e["etiquetas"]:
                problemas.append(f"barras: VF {e['etiquetas']} / PNG {d['etiquetas']}")
            else:
                for serie in series:
                    for etq, vf, prog in zip(e["etiquetas"], e[serie], d[serie]):
                        total += 1
                        if prog is None or abs(vf - prog) > 0.05:
                            problemas.append(f"{serie or 'valor'}, {etq}: VF {vf} / PNG {prog}")
            fallas += len(problemas)
            print(f"  p. {e['pagina']:3} {unidad:8} {png:40} {len(e['etiquetas'])} barras  "
                  f"{'coincide' if not problemas else 'NO COINCIDE'}")
            for p in problemas:
                print(f"         {p}")
    print(f"\n{total} cifras comparadas contra la VF; {fallas} diferencias.")
    return 1 if fallas else 0


if __name__ == "__main__":
    sys.exit(main())
