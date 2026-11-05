# -*- coding: utf-8 -*-
"""Pruebas técnicas (unittest) de la lectura de Oraciones en word/series.py (EQUIPO WORD,
2 nov 2026, hallazgo B1 de Alejandro).

No necesitan archivos: las oraciones se arman a mano (cifras inventadas, identificadas como
sintéticas). Comprueban que el Word solo escribe la nota "no se publica" cuando la etapa 1 puso
el valor "No se publica", y que un valor vacío queda aparte con su motivo para el [PENDIENTE].

    python3 -m unittest pruebas.test_word_series
"""
import sys
import unittest
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ))
from word import series as ws  # noqa: E402


class ClasesConValor(unittest.TestCase):
    def setUp(self):
        self.oraciones = {
            "Variación anual INPP, industria": (5.0, "S10_INPP, serie «3162 …»"),
            "Variación anual INPP, clase 316211": (None, "S10_INPP, serie «316211 …»; sin dato publicado en 2026/08"),
            "Variación anual INPP, clase 316212": ("No se publica", "S10_INPP: el INPP no publica la clase 316212"),
            "Variación anual INPP, clase 316213": (2.4, "S10_INPP, serie «316213 …»"),
        }
        self.nombres = {"316213": "Fabricación de calzado de plástico"}

    def test_tres_listas(self):
        con_valor, no_publicadas, sin_dato = ws.clases_con_valor(self.oraciones, "Variación anual INPP",
                                                                 self.nombres)
        self.assertEqual(con_valor, [("316213", "Fabricación de calzado de plástico", 2.4)])
        self.assertEqual(no_publicadas, ["316212"])
        self.assertEqual([c for c, _m in sin_dato], ["316211"])
        self.assertIn("sin dato publicado", sin_dato[0][1])

    def test_vacio_nunca_es_no_publicada(self):
        self.assertFalse(ws.es_no_publicada(None))
        self.assertFalse(ws.es_no_publicada(""))
        self.assertTrue(ws.es_no_publicada("No se publica"))
        self.assertTrue(ws.es_no_publicada(" no se publica "))


if __name__ == "__main__":
    unittest.main()
