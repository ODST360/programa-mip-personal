# -*- coding: utf-8 -*-
"""Pruebas del bloque que representa una pestaña de Censos integrada.

Desde la raíz del proyecto:
    python -m unittest pruebas.test_agregado_pestana
"""
import sys
import unittest
from pathlib import Path
from unittest import mock

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ))
import ejecutar as ej  # noqa: E402


def bloque(ue, personal):
    return {"rows": [{"estrato": "Total de la actividad", "ue": ue, "personal": personal}]}


class PruebaAgregadoDePestana(unittest.TestCase):
    def test_un_bloque_se_devuelve_sin_comparacion(self):
        primero = bloque(None, None)
        self.assertIs(ej.agregado_de_pestana([primero]), primero)

    def test_faltantes_en_universo_impiden_identificar_el_total(self):
        casos = (
            ("ue", "primero"),
            ("ue", "resto"),
            ("personal", "primero"),
            ("personal", "resto"),
        )
        for campo, lado in casos:
            with self.subTest(campo=campo, lado=lado):
                valores = {
                    "ue": {"primero": 10, "resto": 10},
                    "personal": {"primero": 20, "resto": 20},
                }
                valores[campo][lado] = None
                primero = bloque(valores["ue"]["primero"], valores["personal"]["primero"])
                resto = bloque(valores["ue"]["resto"], valores["personal"]["resto"])
                with mock.patch.object(ej.ce, "sumar_bloques", return_value=resto):
                    self.assertIsNone(ej.agregado_de_pestana([primero, bloque(1, 1)]))

    def test_con_universo_completo_conserva_la_comparacion(self):
        primero = bloque(10, 20)
        resto = bloque(10, 20)
        with mock.patch.object(ej.ce, "sumar_bloques", return_value=resto):
            self.assertIs(ej.agregado_de_pestana([primero, bloque(1, 1)]), primero)

    def test_con_universo_distinto_no_identifica_el_total(self):
        primero = bloque(10, 20)
        resto = bloque(9, 20)
        with mock.patch.object(ej.ce, "sumar_bloques", return_value=resto):
            self.assertIsNone(ej.agregado_de_pestana([primero, bloque(1, 1)]))


if __name__ == "__main__":
    unittest.main()
