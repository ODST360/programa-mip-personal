#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
prueba_ce_tamano_vf.py — Las gráficas de tamaño por estrato (ce01_tamano.png y
ce01_tamano_<código>.png) contra la maqueta VF de Calzado, p. 47 a 49 (2 nov 2026,
EQUIPO EXCEL, piloto por clase).

Los valores esperados están en pruebas/vf_calzado_tamano_estratos.csv y se
transcribieron de las etiquetas de las gráficas del PDF de la VF
(prompts/referencias/MaquetaCalzado26_VF.pdf), no del Excel: así la prueba no se
compara contra sí misma. La VF omite el estrato "De 251 y más" en 316214 y 316219
(sin unidades grandes); la prueba exige que el PNG lo omita también.

Dibuja con la MISMA función del paso 1 (motores/graficas_ce.generar_graficas_ce) en
una carpeta temporal del sistema: no escribe en resultados/ ni en datos/. Necesita
los 12 Excel CE de Calzado ya generados por ejecutar.py.

Uso, desde la raíz del repositorio (cmd de Windows):
    python pruebas\\prueba_ce_tamano_vf.py
    python pruebas\\prueba_ce_tamano_vf.py resultados\\Calzado\\Indicadores_CE
Termina con código 1 si alguna cifra o algún estrato no coincide con la VF.
"""
import csv
from pathlib import Path
import sys
import tempfile

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ / "motores"))
import graficas_ce  # noqa: E402  (EQUIPO EXCEL)

ESPERADOS = Path(__file__).resolve().parent / "vf_calzado_tamano_estratos.csv"
SERIES = [("unidades_economicas", "Unidades económicas"),
          ("personal_ocupado", "Personal ocupado"),
          ("produccion_bruta", "Producción bruta")]
UNIDAD_AGREGADO = "3162"            # la rama: su gráfica es ce01_tamano.png (bloque 1)


def leer_esperados():
    """{unidad: {"pagina": p, "estratos": [...], serie: [...]}} en el orden del CSV."""
    out = {}
    with open(ESPERADOS, encoding="utf-8", newline="") as f:
        for fila in csv.DictReader(f):
            u = out.setdefault(fila["unidad"], {"pagina": fila["pagina_vf"], "estratos": [],
                                                **{s: [] for _, s in SERIES}})
            u["estratos"].append(fila["estrato"])
            for col, serie in SERIES:
                u[serie].append(float(fila[col]))
    return out


def dibujado(datos, unidad):
    """(estratos, {serie: valores}) de lo que dibujó generar_graficas_ce para la unidad."""
    if unidad == UNIDAD_AGREGADO:
        d = datos.get("01")
        return (list(graficas_ce.STRATA), d) if d else (None, None)
    d = datos.get(f"01_{unidad}")
    return (d["estratos"], d) if d else (None, None)


def main():
    carpeta = Path(sys.argv[1]) if len(sys.argv) > 1 else RAIZ / "resultados" / "Calzado" / "Indicadores_CE"
    archivos = sorted(str(x) for x in carpeta.glob("[01][0-9]_*.xlsx"))
    if not archivos:
        print(f"ERROR: no hay Excel 01_… a 12_… en {carpeta}. Corre primero ejecutar.py (Calzado).")
        return 1
    esperados = leer_esperados()
    with tempfile.TemporaryDirectory() as tmp:
        generados, avisos, datos = graficas_ce.generar_graficas_ce(archivos, Path(tmp) / "graficas")
    for a in avisos:
        print(f"AVISO PNG: {a}")
    total = fallas = 0
    print(f"{'Pág. VF':8} {'Unidad':8} {'PNG':28} {'Estratos':9} {'Cifras':7} Resultado")
    for unidad, e in esperados.items():
        png = "ce01_tamano.png" if unidad == UNIDAD_AGREGADO else \
            graficas_ce.NOMBRE_01_UNIDAD.format(codigo=unidad)
        estratos, d = dibujado(datos, unidad)
        if d is None or png not in generados:
            print(f"{e['pagina']:8} {unidad:8} {png:28} {'-':9} {'-':7} NO SE DIBUJÓ")
            fallas += 1
            continue
        problemas = []
        if estratos != e["estratos"]:
            problemas.append(f"estratos: VF {e['estratos']} / PNG {estratos}")
        else:
            for _, serie in SERIES:
                for est, vf, prog in zip(estratos, e[serie], d[serie]):
                    total += 1
                    if prog is None or abs(vf - prog) > 0.05:
                        problemas.append(f"{serie}, {est}: VF {vf} / PNG {prog}")
        fallas += len(problemas)
        print(f"{e['pagina']:8} {unidad:8} {png:28} {len(estratos):<9} "
              f"{len(estratos) * len(SERIES):<7} {'coincide' if not problemas else 'NO COINCIDE'}")
        for p in problemas:
            print(f"         {p}")
    print(f"\n{total} cifras comparadas contra la VF; {fallas} diferencias.")
    return 1 if fallas else 0


if __name__ == "__main__":
    sys.exit(main())
