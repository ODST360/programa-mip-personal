# -*- coding: utf-8 -*-
"""Pruebas (unittest) del párrafo de la Delimitación (p. 2, word/inicio.py) con el organismo de
la maqueta (word/textos_industria.py, campo «acordada_entre»; P-16 del prompt 03, 10 dic 2026).

Arma un libro MIP SINTÉTICO en memoria (hoja Validacion con el rector; las unidades de InsTot se
simulan) y escribe la página en un documento de Word en memoria. Comprueba: la oración de la
maqueta con el organismo para una industria que lo trae, el [PENDIENTE] en lugar de la oración
para una que no (15 dic 2026: la oración sin organismo no venía de ninguna maqueta), y que el
texto del organismo es el de la maqueta, sin cambios.

Desde la raíz del proyecto:  python -m unittest pruebas.test_word_delimitacion
"""
import sys
import unittest
from pathlib import Path
from unittest import mock

from docx import Document
from openpyxl import Workbook

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ))
from word import inicio  # noqa: E402
from word.textos_industria import texto_propio  # noqa: E402

UNIDADES = [("316211", "Fabricación de calzado con corte de piel y cuero")]


def libro():
    wb = Workbook()
    ws = wb.active
    ws.title = "Validacion"
    ws.append(["Código rector", "3162"])
    ws.append(["Nombre rector", "Fabricación de calzado"])
    ws.append(["Nivel rector", "Rama"])
    return wb


def delimitacion(IND, con_avisos=False):
    doc = Document()
    with mock.patch.object(inicio, "_unidades", return_value=UNIDADES):
        escrita, avisos, pend = inicio.pagina_delimitacion(doc, libro(), IND, IND[0].upper() + IND[1:])
    textos = [p.text for p in doc.paragraphs]
    parrafo = next((t for t in textos if t.startswith("La delimitación de")), None)
    if con_avisos:
        return escrita, pend, parrafo, textos, avisos
    return escrita, pend, parrafo, textos


class Delimitacion(unittest.TestCase):
    def test_con_organismo_de_la_maqueta(self):
        escrita, pend, parrafo, _ = delimitacion("la industria del calzado")
        self.assertTrue(escrita)
        # MaquetaCalzado26_B.docx (9 dic 2026), p. 2; «(SCIAN)» con el paréntesis de cierre que
        # traen las maquetas de Farmacéutica, Textil y Automotriz
        self.assertEqual(parrafo, "La delimitación de la Industria del calzado se acordó entre el INEGI "
                                  "y la Cámara Nacional de la Industria del calzado (CANAICAL) con base "
                                  "en el Sistema de Clasificación Industrial de América del Norte (SCIAN).")
        self.assertFalse([m for m in pend if "organismo" in m])

    def test_dos_organismos_como_la_maqueta(self):
        # MaquetaTextil_y_Confecc26.docx: «entre el INEGI, la … y la …»
        self.assertEqual(texto_propio("la industria textil y de la confección", "acordada_entre"),
                         "el INEGI, la Cámara Nacional de la Industria textil (CANAINTEX) y la Cámara "
                         "Nacional de la Industria del Vestido (CANAIVE)")

    def test_sin_organismo_se_omite_con_aviso(self):
        # pregunta 12 (16 dic 2026): el organismo lo agrega la tutora a mano; sin él no va la oración
        # ni [PENDIENTE], y la consola dice en qué página va
        escrita, pend, parrafo, textos, avisos = delimitacion("la industria sintética", con_avisos=True)
        self.assertTrue(escrita)
        self.assertIsNone(parrafo)
        self.assertFalse([t for t in textos if "PENDIENTE" in t])
        self.assertEqual(pend, [])
        self.assertTrue([a for a in avisos if "p. 2" in a and "a mano" in a])
        self.assertFalse([t for t in textos if "se hizo con base" in t])

    def test_frases_de_cerveza_intactas(self):
        # agregar el organismo no borra las frases propias que ya tenía la cerveza
        self.assertEqual(texto_propio("la industria de la cerveza", "producto"), "cerveza")
        self.assertIn("Cerveceros de México", texto_propio("la industria de la cerveza", "acordada_entre"))


if __name__ == "__main__":
    unittest.main()
