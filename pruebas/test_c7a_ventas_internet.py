# -*- coding: utf-8 -*-
"""Pruebas de la regla C7a de ventas por internet en la hoja Oraciones.

Usa filas sintéticas en memoria; no escribe libros ni modifica datos/.

Desde la raíz del proyecto:
    python -m unittest pruebas.test_c7a_ventas_internet
"""
import sys
import unittest
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ / "motores"))
import generar_indicadores_SELECTOR as motor  # noqa: E402


def fila(estrato, ue, ventas):
    return {"estrato": estrato, "ue": ue, "internet_si_ue": ventas}


class PruebaVentasInternetC7a(unittest.TestCase):
    def test_solo_selecciona_porcentajes_estrictamente_mayores_al_promedio(self):
        rows = [
            fila("Hasta 2", 100, 10),
            fila("3 a 5", 100, 20),
            fila("De 6 a 10", 100, 30),
        ]

        self.assertEqual(motor._destacan_ventas(rows), "De 6 a 10")

    def test_porcentajes_iguales_devuelven_ninguno(self):
        rows = [fila("Hasta 2", 100, 20), fila("3 a 5", 100, 20)]

        self.assertEqual(motor._destacan_ventas(rows), "ninguno")

    def test_estrato_sin_universo_no_reduce_el_promedio(self):
        rows = [
            fila("Hasta 2", 100, 20),
            fila("3 a 5", 100, 20),
            fila("De 6 a 10", 0, 0),
        ]

        self.assertEqual(motor._destacan_ventas(rows), "ninguno")

    def test_sin_porcentajes_con_universo_devuelve_none(self):
        rows = [fila("Hasta 2", 0, 0), fila("3 a 5", 0, 0)]

        self.assertIsNone(motor._destacan_ventas(rows))

    def test_dato_faltante_en_fila_existente_bloquea_la_oracion(self):
        casos = [
            fila("Hasta 2", 100, None),
            fila("Hasta 2", None, 10),
        ]
        for incompleta in casos:
            with self.subTest(incompleta=incompleta):
                rows = [incompleta, fila("3 a 5", 100, 10)]
                self.assertIsNone(motor._destacan_ventas(rows))

    def test_total_de_la_actividad_no_entra_al_promedio(self):
        rows = [
            fila("Total de la actividad", 100, 90),
            fila("Hasta 2", 100, 10),
            fila("3 a 5", 100, 20),
            fila("De 6 a 10", 100, 30),
        ]

        self.assertEqual(motor._destacan_ventas(rows), "De 6 a 10")


if __name__ == "__main__":
    unittest.main()
