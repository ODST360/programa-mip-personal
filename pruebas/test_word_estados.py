# -*- coding: utf-8 -*-
"""Pruebas (unittest) de word/estados.py (páginas de estados e históricos de los Censos; 9.67).

Arma un libro CE_Estados SINTÉTICO con motores/estados_ce.py a partir de los ZIP sintéticos de
pruebas/test_estados_ce.py (código 999991, cifras inventadas) en una carpeta temporal con el
acomodo de resultados/<Industria>/ y escribe las páginas en un documento de Word en memoria.
Comprueba: la oración de la maqueta con las cifras del libro, el [PENDIENTE] solo con el motivo
cuando la regla de certeza no se cumple, la tabla con «Total nacional» y «n.d.», la leyenda de
«n.d.», el formato de los porcentajes chicos y el aviso cuando no hay libro.

Desde la raíz del proyecto:  python -m unittest pruebas.test_word_estados
"""
import shutil
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

from docx import Document

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ))
sys.path.insert(0, str(RAIZ / "motores"))
import estados_ce as ec  # noqa: E402
from pruebas.test_estados_ce import caso_base  # noqa: E402
from word import estados as we  # noqa: E402

IND = "la industria sintética"


def textos(doc):
    return [p.text for p in doc.paragraphs if p.text.strip()]


class ConLibro(unittest.TestCase):
    def setUp(self):
        self.datos = caso_base()
        self.tmp = Path(tempfile.mkdtemp())
        self.res = self.tmp / "Calzado"                        # resultados/<Industria>/
        (self.res / "MIP").mkdir(parents=True)
        self.xls = self.res / "MIP" / "MIP_calzado_Resultados.xlsx"
        with mock.patch.object(ec, "unidades", return_value=[("999991", IND, ["999991"], "única")]):
            ec.generar("calzado", self.datos.fuente,
                       self.res / "CE_Estados" / "CE_Estados_calzado_Resultados.xlsx")

    def tearDown(self):
        self.datos.borrar()
        shutil.rmtree(self.tmp)

    def test_libro_de_otra_industria_no_se_usa(self):
        # solo está el libro de otra industria (y es el más reciente): no se usa, y se dice por qué
        carpeta = self.res / "CE_Estados"
        (carpeta / "CE_Estados_calzado_Resultados.xlsx").rename(carpeta / "CE_Estados_hule_Resultados.xlsx")
        doc = Document()
        est = we.Estados(self.xls, IND)
        self.assertFalse(est.ok)
        self.assertIn("CE_Estados_hule_Resultados.xlsx", est.motivo)
        self.assertIn("no es de esta industria", est.motivo)

    def test_oracion_tabla_y_leyenda(self):
        doc = Document()
        est = we.Estados(self.xls, IND)
        est.paginas_estados(doc)
        t = textos(doc)
        oracion = next(x for x in t if x.startswith("En 2023, la Producción bruta de la industria sintética"))
        self.assertIn("seis entidades federativas, las cuales representaron el 85.7% de la producción nacional", oracion)
        self.assertIn(we.LEYENDA_ND, t)
        tabla = doc.tables[0]
        self.assertEqual([c.text for c in tabla.rows[0].cells], ["Entidad federativa", "%"])
        self.assertEqual([c.text for c in tabla.rows[1].cells], ["Total nacional", "100.0"])
        self.assertEqual(tabla.rows[-1].cells[1].text, "n.d.")

    def test_pendiente_solo_con_el_motivo(self):
        doc = Document()
        est = we.Estados(self.xls, IND)
        est.paginas_estados(doc)
        pend = [x for x in textos(doc) if x.startswith("[PENDIENTE: oración de las seis entidades, unidades")]
        self.assertEqual(len(pend), 1)
        self.assertIn("empate en el sexto lugar", pend[0])
        self.assertNotIn("conjunto_de_datos", pend[0])           # el origen técnico se queda en el Excel

    def test_paginas_de_censos(self):
        doc = Document()
        est = we.Estados(self.xls, IND)
        est.pagina_numero_ue(doc)
        est.paginas_mujeres(doc)
        t = textos(doc)
        # sin el dato de 2025 del DENUE (T-8) la oración de la maqueta llega a 2023 (15 dic 2026)
        self.assertTrue(any(x.startswith("El número de unidades económicas de la industria sintética ")
                            and x.endswith(" en 2023.") for x in t), t)
        self.assertFalse(any("PENDIENTE" in x and "unidades económicas" in x for x in t))
        self.assertTrue(any(x.startswith("De 2003 a 2023, la participación de las mujeres en el personal "
                                         "ocupado de la industria sintética") for x in t))


class SinLibro(unittest.TestCase):
    def test_encabezado_y_pendiente(self):
        res = Path(tempfile.mkdtemp())
        try:
            doc = Document()
            est = we.Estados(res / "MIP" / "MIP_x.xlsx", IND)
            est.paginas_estados(doc)
            t = textos(doc)
            self.assertEqual(t[0], "La industria sintética en los estados")
            self.assertIn("motores/estados_ce.py", t[1])
        finally:
            shutil.rmtree(res)


class Formato(unittest.TestCase):
    def test_porcentajes_de_la_tabla(self):
        self.assertEqual(we.pct_tabla(83.1546), "83.2")
        self.assertEqual(we.pct_tabla(0.06), "0.06")
        self.assertEqual(we.pct_tabla(0.0003), "0.0003")
        self.assertEqual(we.pct_tabla(0.0957), "0.1")         # Sinaloa en Calzado: no «0.10»
        self.assertEqual(we.pct_tabla(0.00996), "0.01")       # Durango en Calzado: no «0.010»
        self.assertEqual(we.pct_tabla(None), "")        # % vacío (decisión 5): en blanco, no «n.d.»
        self.assertEqual(we.pct_tabla("n.d."), "n.d.")


if __name__ == "__main__":
    unittest.main()
