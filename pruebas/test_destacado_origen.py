# -*- coding: utf-8 -*-
"""Pruebas de la columna "Destacado" de la hoja Origen (motores/mip_por_industria.py).

Regla (PLAN_EQUIPO.md 5.4 y 9.61 c, 25 nov 2026; maqueta de la matriz de la tutora del
24 nov 2026): "Sí" en cada actividad del cuadro con código cuya Nacional % vale 100.0 tal
como está escrita, en el orden de la tabla y sin máximo; nunca el Total ajustado ni el
Resto; ninguna si ninguna vale 100.0; nunca el suministro de personal (5613, 56133 y 561330;
decisión de la tutora del 3 dic 2026, D-7).

Datos SINTÉTICOS en memoria (códigos y cifras inventados); no escribe archivos ni toca
datos/.

Desde la raíz del proyecto:
    python -m unittest pruebas.test_destacado_origen
"""
import sys
import unittest
from pathlib import Path

from openpyxl import Workbook

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ / "motores"))
import mip_por_industria as mpi  # noqa: E402


def fila(cod, nombre, nacional):
    """(código, concepto, total, Nacional %, Importada %), como las filas de origen["top"]."""
    importada = None if nacional is None else round(100 - nacional, 1)
    return (cod, nombre, 10.0, nacional, importada)


class PruebaDestacadoOrigen(unittest.TestCase):
    def test_solo_100_en_el_orden_de_la_tabla(self):
        top = [fila("111", "uno", 99.9), fila("222", "dos", 100.0), fila("333", "tres", None),
               fila("444", "cuatro", 100.0), fila("555", "cinco", 87.2)]
        self.assertEqual(mpi.destacados_origen(top), [1, 3])

    def test_sin_maximo(self):
        top = [fila(str(100 + k), f"actividad {k}", 100.0) for k in range(6)]
        self.assertEqual(mpi.destacados_origen(top), list(range(6)))

    def test_ninguna_si_ninguna_vale_100(self):
        top = [fila("111", "uno", 99.9), fila("222", "dos", None), fila("333", "tres", 50.0)]
        self.assertEqual(mpi.destacados_origen(top), [])

    def test_nunca_el_suministro_de_personal(self):
        # Decisión de la tutora del 3 dic 2026 (D-7): rama 5613, subrama 56133 y clase 561330.
        top = [fila("111193", "cebada", 100.0), fila("561330", "suministro", 100.0),
               fila("5613", "servicios de empleo", 100.0), fila("56133", "suministro", 100.0),
               fila("484111", "autotransporte", 100.0), fila("561320", "empleo temporal", 99.9)]
        self.assertEqual(mpi.destacados_origen(top), [0, 4])

    def test_solo_suministro_queda_sin_marcas(self):
        self.assertEqual(mpi.destacados_origen([fila("5613", "servicios de empleo", 100.0)]), [])

    def test_fila_sin_codigo_no_se_marca(self):
        self.assertEqual(mpi.destacados_origen([fila("", "sin código", 100.0)]), [])

    def test_hoja_origen_no_marca_total_ni_resto(self):
        top = [fila("111", "uno", 99.9), fila("222", "dos", 100.0),
               fila("333", "tres", None), fila("444", "cuatro", 100.0)]
        unidad = {"cod": "9999", "nombre": "Industria sintética",
                  "origen": {"gen": 100.0, "nac_pct": 100.0, "imp_pct": 0.0, "top": top,
                             "resto": (60.0, 100.0, 0.0)}}
        ws = Workbook().active
        mpi.hoja_origen(ws, [unidad])
        filas = [[c.value for c in r] for r in ws.iter_rows(max_col=6)]
        marcadas = [r[1] for r in filas if r[5] == "Sí"]
        self.assertEqual(marcadas, ["dos", "cuatro"])
        total = next(r for r in filas if str(r[1] or "").startswith("Total ajustado"))
        resto = next(r for r in filas if str(r[1] or "").startswith("Resto"))
        self.assertEqual((total[3], resto[3]), (100.0, 100.0))   # valen 100.0 ...
        self.assertIsNone(total[5])                              # ... y no se marcan
        self.assertIsNone(resto[5])


if __name__ == "__main__":
    unittest.main()
