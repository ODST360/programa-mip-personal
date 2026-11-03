#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
prueba_ce_oraciones_unidad_vf.py — Las oraciones comparativas por unidad (E20) de la hoja
Oraciones del Excel 01 contra la maqueta VF de Calzado, pp. 50 a 86 (3 nov 2026, EQUIPO WORD,
acuerdo del 3 nov: escrito en un archivo del EQUIPO EXCEL con su revisión).

pruebas/vf_calzado_oraciones_unidad.csv trae, por clase y por rótulo, el valor que dice la
oración de la VF (transcrita del texto del PDF, prompts/referencias/MaquetaCalzado26_VF.pdf),
no del Excel: así la prueba no se compara contra sí misma. Cuando la VF usa una forma que las
reglas de la industria no producen ("sobresale el estrato…", tendencia en lugar de estratos),
el valor es "(variante)": se lista aparte y queda como hipótesis para la tutora (fase 2).

Las diferencias conocidas se listan con su motivo: si aparece una nueva, o una conocida deja de
serlo, la prueba falla. Necesita los 12 Excel CE de Calzado ya generados por ejecutar.py.

Uso, desde la raíz del repositorio (en Windows se escribe python y \\):
    python3 pruebas/prueba_ce_oraciones_unidad_vf.py
    python3 pruebas/prueba_ce_oraciones_unidad_vf.py resultados/Calzado/Indicadores_CE
Termina con código 1 si hay una diferencia nueva.
"""
import csv
from pathlib import Path
import sys

from openpyxl import load_workbook

RAIZ = Path(__file__).resolve().parent.parent
ESPERADOS = Path(__file__).resolve().parent / "vf_calzado_oraciones_unidad.csv"
VARIANTE = "(variante)"
# (unidad, rótulo): motivo. La VF y la regla de la industria dan valores distintos.
DIFERENCIAS_CONOCIDAS = {
    ("316212", "Tendencia financiamiento por tamaño"):
        "la regla ve más de una baja y da 'sin tendencia'; la VF solo menciona la de las grandes",
    ("316212", "Tendencia discapacidad por tamaño"):
        "la regla ve la baja de 3 a 5 y da 'creciente con excepción de 3 a 5'; la VF no la menciona",
}


def oraciones_excel(carpeta):
    """{rótulo: valor} de la hoja Oraciones del Excel 01 (la misma lectura que el Word)."""
    x = next(iter(sorted(Path(carpeta).glob("01_*.xlsx"))), None)
    if x is None:
        return None
    filas = list(load_workbook(x, data_only=True)["Oraciones"].iter_rows(values_only=True))
    i = next(k for k, f in enumerate(filas) if f and "Rótulo" in f and "Valor" in f)
    j_r, j_v = filas[i].index("Rótulo"), filas[i].index("Valor")
    return {str(f[j_r]).strip(): f[j_v] for f in filas[i + 1:]
            if f and len(f) > j_v and isinstance(f[j_r], str) and f[j_r].strip()}


def igual(vf, programa):
    if programa is None:
        return False
    try:
        return abs(float(vf) - float(programa)) < 0.05
    except ValueError:
        return str(vf).strip() == str(programa).strip()


def main():
    carpeta = Path(sys.argv[1]) if len(sys.argv) > 1 else RAIZ / "resultados" / "Calzado" / "Indicadores_CE"
    oraciones = oraciones_excel(carpeta)
    if oraciones is None:
        print(f"ERROR: no hay Excel 01_… en {carpeta}. Corre primero ejecutar.py (Calzado).")
        return 1
    with open(ESPERADOS, encoding="utf-8", newline="") as f:
        esperados = list(csv.DictReader(f))
    coinciden, variantes, diferencias = 0, [], {}
    for e in esperados:
        clave = (e["unidad"], e["rotulo"])
        programa = oraciones.get(f"{e['rotulo']} ({e['unidad']})")
        if e["valor_vf"] == VARIANTE:
            variantes.append((e, programa))
        elif igual(e["valor_vf"], programa):
            coinciden += 1
        else:
            diferencias[clave] = (e["valor_vf"], programa)
    comparadas = len(esperados) - len(variantes)
    print(f"Comparadas {comparadas} de {len(esperados)} oraciones de la VF: {coinciden} iguales.")
    for (unidad, rotulo), (vf, prog) in diferencias.items():
        marca = "conocida" if (unidad, rotulo) in DIFERENCIAS_CONOCIDAS else "NUEVA"
        print(f"  {marca:8} {unidad} {rotulo}: VF «{vf}» / programa «{prog}»")
    print(f"Variantes de la VF que la regla de la industria no produce ({len(variantes)}; hipótesis "
          "para la tutora):")
    for e, prog in variantes:
        print(f"  p. {e['pagina_vf']} {e['unidad']} {e['rotulo']}: VF «{e['oracion_vf']}» / programa «{prog}»")
    nuevas = set(diferencias) - set(DIFERENCIAS_CONOCIDAS)
    resueltas = set(DIFERENCIAS_CONOCIDAS) - set(diferencias)
    for clave in resueltas:
        print(f"  RESUELTA (quitarla de DIFERENCIAS_CONOCIDAS): {clave}")
    return 1 if nuevas or resueltas else 0


if __name__ == "__main__":
    sys.exit(main())
