# -*- coding: utf-8 -*-
"""
PRUEBA TEMPORAL — SOLO LECTURA (no se integra ni se sube a Git)
================================================================
Valida comparativos.calcular_bloque_a() con la MIP real, para cerveza.

  1) Las cinco filas deben reproducir la maqueta y cerrar en 100.0.
  2) Regla de celda vacía: si a un agregado le falta un código, su fila
     debe quedar en None (se simula agregando un código inexistente).

La referencia se usa SOLO para comparar. No escribe ningún archivo.
Uso: desde la raíz del proyecto ->  python3 pruebas/prueba_bloque_a.py
"""
import sys
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent   # el script vive en pruebas/
sys.path.insert(0, str(RAIZ / "motores"))
import mip_por_industria as motor  # noqa: E402
import comparativos as comp        # noqa: E402

motor.ARCHIVO_MIP_COMPLETO = str(RAIZ / "datos" / "MIP18Completa.xlsx")

# Orden fijo del Bloque A; valores de la maqueta, solo para comparar
REFERENCIA = [(51.3, 48.7), (61.8, 38.2), (67.2, 32.8), (77.4, 22.6), (74.2, 25.8)]

u = motor.calcular_unidad("312120", "Elaboración de cerveza", "Clase")

# ---- 1) las cinco filas ----
filas, avisos = comp.calcular_bloque_a([u], u["nombre"])
print("\n=== Bloque A — cerveza ===")
aciertos = 0
for (nombre, nac, imp), ref in zip(filas, REFERENCIA):
    suma = round(nac + imp, 1) if nac is not None and imp is not None else None
    ok = (nac, imp) == ref
    aciertos += ok
    print(f"{nombre:<28}{str(nac):>7}{str(imp):>7}   suma {suma}   "
          f"ref {ref[0]} / {ref[1]}   {'OK' if ok else 'NO COINCIDE'}")
print(f"Filas: {len(filas)}   Coincidencias: {aciertos} de 5")
print("Avisos:", avisos or "ninguno")

# ---- 2) regla de celda vacía ----
original = comp.SECTORES_COMERCIOS
comp.SECTORES_COMERCIOS = original + ["99"]      # código que no existe
try:
    filas_mal, avisos_mal = comp.calcular_bloque_a([u], u["nombre"])
finally:
    comp.SECTORES_COMERCIOS = original             # se restaura siempre
fila = filas_mal[4]
print("\n=== Prueba de celda vacía (Comercios + código 99) ===")
print(fila, "->", "OK" if fila[1] is None and fila[2] is None else "FALLA")
print("Avisos:", avisos_mal)
