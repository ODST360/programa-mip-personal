# -*- coding: utf-8 -*-
"""Pruebas técnicas (unittest) del lector de la columna "Destacado" de Origen que usa el Word
(word/lectores.py, destacados_origen; 26 nov 2026, después del #135, 9.61 c).

El Word no elige qué actividades citar en «Destacan por ser 100% insumos nacionales»: solo lee
la marca "Sí" que escribe la etapa 1. Las pruebas arman una hoja Origen SINTÉTICA (cifras
inventadas, no del INEGI) y comprueban que el lector toma las filas marcadas en su orden,
devuelve [] si ninguna está marcada y None si la hoja no trae la columna.

    python3 -m unittest pruebas.test_word_destacado
"""
import sys
import unittest
from pathlib import Path

from openpyxl import Workbook

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ))
from word.lectores import destacados_origen  # noqa: E402


def hoja_origen(marcas, con_columna=True):
    """Hoja Origen SINTÉTICA con un bloque anterior (que el lector debe ignorar) y el último
    bloque: encabezado, Total ajustado y tres actividades con la marca dada."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Origen"
    encab = ["Código", "Concepto", "Total", "Nacional %", "Importada %"] + (["Destacado"] if con_columna else [])
    ws.append(encab)
    ws.append([None, "Total ajustado (sin comercio), bloque anterior", 10.0, 50.0, 50.0])
    ws.append(["999999", "Actividad del bloque anterior", 1.0, 100.0, 0.0] + (["Sí"] if con_columna else []))
    ws.append([])
    ws.append(encab)
    ws.append([None, "Total ajustado (sin comercio)", 100.0, 80.0, 20.0])
    for (cod, nac), marca in zip((("111193", 100.0), ("325", 60.0), ("561330", 100.0)), marcas):
        ws.append([cod, f"Actividad sintética {cod}", 5.0, nac, 100.0 - nac] + ([marca] if con_columna else []))
    return ws


class DestacadosOrigen(unittest.TestCase):
    def test_lee_las_marcadas_en_su_orden(self):
        out = destacados_origen(hoja_origen(["Sí", None, "Sí"]))
        self.assertEqual([c for c, _con, _nac in out], ["111193", "561330"])
        self.assertEqual([nac for _c, _con, nac in out], [100.0, 100.0])

    def test_ninguna_marcada(self):
        self.assertEqual(destacados_origen(hoja_origen([None, None, None])), [])

    def test_sin_columna(self):
        self.assertIsNone(destacados_origen(hoja_origen([], con_columna=False)))


if __name__ == "__main__":
    unittest.main()
