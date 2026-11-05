# -*- coding: utf-8 -*-
"""Pruebas técnicas (unittest) de word/series.py (EQUIPO WORD): la lectura de Oraciones (2 nov
2026, hallazgo B1 de Alejandro) y las páginas 7, 75 y 90 (3 nov 2026, con un libro sintético).

No necesitan archivos: las oraciones se arman a mano (cifras inventadas, identificadas como
sintéticas). Comprueban que el Word solo escribe la nota "no se publica" cuando la etapa 1 puso
el valor "No se publica", y que un valor vacío queda aparte con su motivo para el [PENDIENTE].

    python3 -m unittest pruebas.test_word_series
"""
import sys
import tempfile
import unittest
from pathlib import Path

from docx import Document
from openpyxl import Workbook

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


def libro_sintetico(carpeta, con_scnm=True):
    """Excel de series SINTÉTICO (cifras inventadas para la prueba, no del INEGI) con las hojas
    S3, S7 y S8 y sus rótulos de Oraciones (prompt 03, pp. 7, 75 y 90); sin las demás hojas."""
    wb = Workbook()
    wb.remove(wb.active)
    if con_scnm:
        for hoja in (ws.HOJA_S3, ws.HOJA_S7, ws.HOJA_S8):
            h = wb.create_sheet(hoja)
            h.append(["Periodo", "Marca", "9999 - Industria sintética", "Unidad"])
            h.append(["2024", None, 1.0, "sintética"])
    o = wb.create_sheet("Oraciones")
    o.append(["Sección del Word", "Rótulo", "Valor", "Regla", "Origen"])
    if con_scnm:
        for rotulo, valor in (("Año del ranking", "2024"), ("Participación en manufacturas, año del ranking", 0.3),
                              ("Lugar en el ranking", 59), ("Número de ramas", 86), ("Año puestos", "2024"),
                              ("Puestos de trabajo, último año", 101521), ("Variación anual puestos", -14.7),
                              ("Año remuneraciones", "2024"), ("Remuneración media mensual, último año", 7650),
                              ("Variación anual remuneración media", 0.4)):
            o.append(["sintética", rotulo, valor, "sintética", "prueba sintética"])
    ruta = Path(carpeta) / "Series_sintetica_Resultados.xlsx"
    wb.save(ruta)
    return ruta


def textos(doc):
    return [p.text for p in doc.paragraphs if p.text.strip()]


class PaginasSCNM(unittest.TestCase):
    """Páginas 7, 75 y 90 (3 nov 2026): redacción con los rótulos del prompt 03 y [PENDIENTE]
    con el motivo cuando el Excel de series no trae sus hojas."""
    IND = "la industria sintética"

    def generar(self, con_scnm):
        with tempfile.TemporaryDirectory() as tmp:
            libro_sintetico(tmp, con_scnm)
            doc = Document()
            ws.capitulo_series_produccion(doc, None, "sintetica", self.IND, carpeta_forzada=tmp)
            ws.capitulo_series_personal_precios(doc, None, "sintetica", self.IND, carpeta_forzada=tmp)
            return textos(doc)

    def test_redaccion_como_la_maqueta(self):
        t = self.generar(con_scnm=True)
        self.assertIn("La industria sintética contribuyó con 0.3% del PIB de las manufacturas en 2024, "
                      "posicionándose en el lugar 59 entre las 86 ramas que conforman las industrias "
                      "manufactureras, según el SCIAN.", t)
        self.assertIn("En 2024, se registraron 101,521 puestos de trabajo en la industria sintética, lo que "
                      "representó la variación de -14.7% respecto al año inmediato anterior.", t)
        self.assertTrue([x for x in t if x.startswith("Las remuneraciones en promedio") and "7,650 pesos mensuales"
                         in x and "variación de 0.4% respecto al año inmediato anterior" in x])
        self.assertIn(ws.NOTA_RANKING, t)

    def test_sin_hojas_va_pendiente(self):
        t = self.generar(con_scnm=False)
        for pagina, hoja in (("Ranking de las ramas", ws.HOJA_S3), ("Puestos de trabajo", ws.HOJA_S7),
                             ("Remuneraciones anuales", ws.HOJA_S8)):
            self.assertTrue([x for x in t if "PENDIENTE" in x and pagina in x and hoja in x], pagina)


if __name__ == "__main__":
    unittest.main()
