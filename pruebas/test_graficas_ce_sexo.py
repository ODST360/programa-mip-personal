# -*- coding: utf-8 -*-
"""Pruebas (unittest) de ce09_sexo.png (motores/graficas_ce.py, g09), maqueta VF de Calzado, p. 77.

SINTÉTICA: un Excel 09 con la hoja Tablas en una carpeta temporal (renglones y cifras inventados).
Comprueba que los renglones van de mayor a menor % de mujeres (sin cifra de mujeres, al final; en
un empate, el orden de la hoja), que las mujeres van en naranja y los hombres en azul, y que las
demás gráficas de sexo (12, por estrato e informales) conservan sus colores.

REAL (opcional): con los 12 Excel CE de Calzado ya generados (carpeta de la variable
CE_RESULTADOS, o resultados/ del proyecto; si no están, OMITIDA), el orden de la p. 77 de la
maqueta: 316219, 316214, 316213, 316212, Rama 3162 y 316211. Dibuja en una carpeta temporal; no
escribe en resultados/ ni en datos/.

Desde la raíz del proyecto:  python -m unittest pruebas.test_graficas_ce_sexo
"""
import os
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

from openpyxl import Workbook

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ / "motores"))
import graficas_ce as gc  # noqa: E402


def capturar(archivos, destino):
    """Corre generar_graficas_ce con _barras_pares sustituida: {png: (nombres, mujeres, colores)}."""
    vistos = {}

    def falso(ruta, nombres, mujeres, hombres, colores=(gc.AZUL, gc.NARANJA)):
        vistos[Path(ruta).name] = (list(nombres), list(mujeres), colores)

    with mock.patch.object(gc, "_barras_pares", falso):
        gc.generar_graficas_ce(archivos, destino)
    return vistos


class Sintetica(unittest.TestCase):
    def test_orden_y_colores(self):
        with tempfile.TemporaryDirectory() as tmp:
            wb = Workbook()
            ws = wb.active
            ws.title = "Tablas"
            ws.append(("Unidad", "Mujeres", "Hombres"))
            for fila in (("Rama 9999 sintética", 39.5, 60.5), ("Clase 999911 uno", 38.8, 61.2),
                         ("Clase 999912 dos", 42.5, 57.5), ("Clase 999913 tres", None, 100.0),
                         ("Clase 999914 cuatro", 39.5, 60.5)):
                ws.append(fila)
            ruta = Path(tmp) / "09_sexo.xlsx"
            wb.save(ruta)
            vistos = capturar([str(ruta)], Path(tmp) / "graficas")
        nombres, mujeres, colores = vistos[gc.NOMBRES["09"]]
        self.assertEqual(nombres, ["Clase 999912 dos", "Rama 9999 sintética", "Clase 999914 cuatro",
                                   "Clase 999911 uno", "Clase 999913 tres"])
        self.assertEqual(mujeres, [42.5, 39.5, 39.5, 38.8, None])
        self.assertEqual(colores, (gc.NARANJA, gc.AZUL))           # mujeres naranja, hombres azul

    def test_las_demas_conservan_sus_colores(self):
        # el valor por omisión (lo que usa el 12) sigue siendo mujeres azul y hombres naranja
        import inspect
        self.assertEqual(inspect.signature(gc._barras_pares).parameters["colores"].default,
                         (gc.AZUL, gc.NARANJA))


CARPETA_CALZADO = Path(os.environ.get("CE_RESULTADOS", RAIZ / "resultados")) / "Calzado" / "Indicadores_CE"


@unittest.skipUnless(any(CARPETA_CALZADO.glob("09_*.xlsx")),
                     "sin los Excel CE de Calzado (variable CE_RESULTADOS)")
class CalzadoContraLaMaqueta(unittest.TestCase):
    def test_orden_de_la_pagina_77(self):
        archivos = sorted(str(x) for x in CARPETA_CALZADO.glob("[01][0-9]_*.xlsx"))
        with tempfile.TemporaryDirectory() as tmp:
            vistos = capturar(archivos, Path(tmp) / "graficas")
        nombres = vistos[gc.NOMBRES["09"]][0]
        codigos = [n.split()[1] for n in nombres]
        self.assertEqual(codigos, ["316219", "316214", "316213", "316212", "3162", "316211"])


if __name__ == "__main__":
    unittest.main()
