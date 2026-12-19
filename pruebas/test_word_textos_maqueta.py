# -*- coding: utf-8 -*-
"""Pruebas técnicas (unittest) de las oraciones copiadas de las maquetas revisadas del 9 dic 2026
(EQUIPO WORD, 18 dic 2026; `documentos/Validacion_maquetas_vs_Word_2026-12-18.md`).

Comprueban que las oraciones por unidad de la sección de la matriz salen palabra por palabra como
en las maquetas de Calzado, Cemento, Farmacéutica y Textil y confección, y que la tecnología más
utilizada solo toma la forma de la maqueta en el caso que la maqueta trae (los buscadores).

No necesitan archivos: las unidades se arman a mano con cifras sintéticas.

    python3 -m unittest pruebas.test_word_textos_maqueta
"""
import sys
import unittest
from pathlib import Path

from docx import Document

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ))
from word import censos, clases  # noqa: E402


def textos(funcion, unidades):
    doc = Document()
    n, avisos = funcion(doc, unidades)
    return n, avisos, [p.text for p in doc.paragraphs if p.text.strip()]


class DestinoPorUnidad(unittest.TestCase):
    def test_oracion_de_la_maqueta(self):
        n, avisos, t = textos(clases.oraciones_demandas_clases,
                              [{"codigo": "316212", "nombre": "Fabricación de calzado con corte de tela",
                                "di": 17.5, "df": 82.5}])
        self.assertEqual((n, avisos), (1, []))
        self.assertEqual(t, ["En la clase 316212 Fabricación de calzado con corte de tela, el 82.5% de la "
                             "producción se destinó a la demanda final y el resto se destinó como insumo a "
                             "otras actividades, es decir, se envió a la demanda intermedia."])

    def test_sin_demanda_final_como_la_maqueta_de_cemento(self):
        _n, _a, t = textos(clases.oraciones_demandas_clases,
                           [{"codigo": "327320", "nombre": "Fabricación de concreto", "di": 100.0, "df": 0.0}])
        self.assertEqual(t, ["En la clase 327320 Fabricación de concreto la producción se destinó a la demanda "
                             "intermedia por lo que no envió producción a la demanda final."])

    def test_subsector_concuerda(self):
        _n, _a, t = textos(clases.oraciones_demandas_clases,
                           [{"codigo": "313", "nombre": "Fabricación de insumos textiles", "di": 60.5, "df": 39.5}])
        self.assertTrue(t[0].startswith("En el subsector 313 Fabricación de insumos textiles, el 39.5% de la"))

    def test_sin_cifras_avisa_y_no_escribe(self):
        n, avisos, t = textos(clases.oraciones_demandas_clases,
                              [{"codigo": "316212", "nombre": "X", "di": None, "df": 82.5}])
        self.assertEqual((n, t), (0, []))
        self.assertEqual(len(avisos), 1)


class DemandaFinalPorUnidad(unittest.TestCase):
    def unidad(self, consumo, exportaciones):
        return [{"codigo": "316211", "nombre": "Fabricación de calzado con corte de piel y cuero",
                 "consumo": consumo, "exportaciones": exportaciones}]

    def test_oracion_de_la_maqueta(self):
        _n, _a, t = textos(clases.oraciones_demanda_final_clases, self.unidad(82.4, 17.6))
        self.assertEqual(t, ["En la clase 316211 Fabricación de calzado con corte de piel y cuero, la demanda "
                             "final se distribuyó en el consumo privado y de gobierno en 82.4% y las "
                             "exportaciones 17.6 por ciento."])

    def test_en_su_totalidad(self):
        _n, _a, t = textos(clases.oraciones_demanda_final_clases, self.unidad(0.0, 100.0))
        self.assertTrue(t[0].endswith("la demanda final correspondió en su totalidad a las exportaciones."))
        _n, _a, t = textos(clases.oraciones_demanda_final_clases, self.unidad(100.0, 0.0))
        self.assertTrue(t[0].endswith("correspondió en su totalidad al consumo privado y de gobierno."))


class TecnologiaMasUtilizada(unittest.TestCase):
    def test_solo_el_caso_que_trae_la_maqueta(self):
        self.assertEqual(censos.TECNOLOGIA_COMO_LA_MAQUETA, {"buscadores": "fueron los buscadores"})


if __name__ == "__main__":
    unittest.main()
