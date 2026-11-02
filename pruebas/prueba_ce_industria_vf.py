#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
prueba_ce_industria_vf.py — La gráfica de la industria de ventas por internet
(ce03_ventas_internet.png) contra la maqueta VF de Calzado, p. 59 (2 nov 2026, EQUIPO EXCEL).

pruebas/vf_calzado_industria_ce03.csv trae las etiquetas de la gráfica de la p. 59 del PDF de
la VF (prompts/referencias/MaquetaCalzado26_VF.pdf), transcritas a mano de la imagen y
comprobadas a la vista, no del Excel: así la prueba no se compara contra sí misma. Columnas:
pagina_vf, estrato ("Total" o un estrato) y valor. La VF dibuja la barra Total (3.9); la
prueba exige las mismas barras, en el mismo orden, con las mismas cifras.

Dibuja con la MISMA función del paso 1 (motores/graficas_ce.generar_graficas_ce) en una
carpeta temporal del sistema: no escribe en resultados/ ni en datos/. Necesita los 12 Excel
CE de Calzado ya generados por ejecutar.py.

Uso, desde la raíz del repositorio (cmd de Windows):
    python pruebas\\prueba_ce_industria_vf.py
    python pruebas\\prueba_ce_industria_vf.py resultados\\Calzado\\Indicadores_CE
Termina con código 1 si alguna barra o cifra no coincide con la VF.
"""
import csv
from pathlib import Path
import sys
import tempfile

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ / "motores"))
import graficas_ce  # noqa: E402  (EQUIPO EXCEL)

CSV_VF = Path(__file__).resolve().parent / "vf_calzado_industria_ce03.csv"


def main():
    carpeta = Path(sys.argv[1]) if len(sys.argv) > 1 else RAIZ / "resultados" / "Calzado" / "Indicadores_CE"
    archivos = sorted(str(x) for x in carpeta.glob("[01][0-9]_*.xlsx"))
    if not archivos:
        print(f"ERROR: no hay Excel 01_… a 12_… en {carpeta}. Corre primero ejecutar.py (Calzado).")
        return 1
    with open(CSV_VF, encoding="utf-8", newline="") as f:
        vf = [(fila["estrato"], float(fila["valor"]), fila["pagina_vf"]) for fila in csv.DictReader(f)]
    with tempfile.TemporaryDirectory() as tmp:
        generados, avisos, datos = graficas_ce.generar_graficas_ce(archivos, Path(tmp) / "graficas")
    for a in avisos:
        print(f"AVISO PNG: {a}")
    png = graficas_ce.NOMBRES["03"]
    if png not in generados:
        print(f"{png}: NO SE DIBUJÓ")
        return 1
    dibujado = datos["03"]                                  # {barra: valor}, en orden
    problemas = []
    if list(dibujado) != [e for e, _, _ in vf]:
        problemas.append(f"barras: VF {[e for e, _, _ in vf]} / PNG {list(dibujado)}")
    else:
        for estrato, valor, _p in vf:
            prog = dibujado[estrato]
            if prog is None or abs(valor - prog) > 0.05:
                problemas.append(f"{estrato}: VF {valor} / PNG {prog}")
    print(f"p. {vf[0][2]} {png}: {len(vf)} barras  {'coincide' if not problemas else 'NO COINCIDE'}")
    for p in problemas:
        print(f"    {p}")
    print(f"\n{len(vf)} cifras comparadas contra la VF; {len(problemas)} diferencias.")
    return 1 if problemas else 0


if __name__ == "__main__":
    sys.exit(main())
