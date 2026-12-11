# -*- coding: utf-8 -*-
"""Pruebas (unittest) del párrafo de la Delimitación (p. 2, word/inicio.py) con el organismo de
la maqueta (word/textos_industria.py, campo «acordada_entre»; P-16 del prompt 03, 10 dic 2026).

Arma un libro MIP SINTÉTICO en memoria (hoja Validacion con el rector; las unidades de InsTot se
simulan) y escribe la página en un documento de Word en memoria. Comprueba: la oración de la
maqueta con el organismo para una industria que lo trae, la oración sin organismo y su aviso para
una que no, y que el texto del organismo es el de la maqueta, sin cambios.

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


def delimitacion(IND):
    doc = Document()
    with mock.patch.object(inicio, "_unidades", return_value=UNIDADES):
        escrita, avisos = inicio.pagina_delimitacion(doc, libro(), IND, IND[0].upper() + IND[1:])
    parrafo = next(p.text for p in doc.paragraphs if p.text.startswith("La delimitación de"))
    return escrita, avisos, parrafo


class Delimitacion(unittest.TestCase):
    def test_con_organismo_de_la_maqueta(self):
        escrita, avisos, parrafo = delimitacion("la industria del calzado")
        self.assertTrue(escrita)
        # MaquetaCalzado26_B.docx (9 dic 2026), p. 2
        self.assertEqual(parrafo, "La delimitación de la industria del calzado se acordó entre el INEGI "
                                  "y la Cámara Nacional de la Industria del calzado (CANAICAL) con base "
                                  "en el Sistema de Clasificación Industrial de América del Norte (SCIAN).")
        self.assertFalse([a for a in avisos if "organismo" in a])

    def test_dos_organismos_como_la_maqueta(self):
        # MaquetaTextil_y_Confecc26.docx: «entre el INEGI, la … y la …»
        self.assertEqual(texto_propio("la industria textil y de la confección", "acordada_entre"),
                         "el INEGI, la Cámara Nacional de la Industria textil (CANAINTEX) y la Cámara "
                         "Nacional de la Industria del Vestido (CANAIVE)")

    def test_sin_organismo_va_sin_el_y_avisa(self):
        escrita, avisos, parrafo = delimitacion("la industria sintética")
        self.assertTrue(escrita)
        self.assertEqual(parrafo, "La delimitación de la industria sintética se hizo con base en el Sistema "
                                  "de Clasificación Industrial de América del Norte (SCIAN).")
        self.assertTrue([a for a in avisos if "organismo" in a and "P-16" in a])

    def test_frases_de_cerveza_intactas(self):
        # agregar el organismo no borra las frases propias que ya tenía la cerveza
        self.assertEqual(texto_propio("la industria de la cerveza", "producto"), "cerveza")
        self.assertIn("Cerveceros de México", texto_propio("la industria de la cerveza", "acordada_entre"))


if __name__ == "__main__":
    unittest.main()
