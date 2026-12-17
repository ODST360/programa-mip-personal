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
import os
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

    def test_oracion_tabla_y_resto(self):
        # preguntas 7 y 10 (16 dic 2026): entidades de 1 % o más y «Resto de las entidades federativas»
        doc = Document()
        est = we.Estados(self.xls, IND)
        est.paginas_estados(doc)
        t = textos(doc)
        oracion = next(x for x in t if x.startswith("En 2023, la Producción bruta de la Industria sintética"))
        self.assertIn("ocho entidades federativas, las cuales representaron el 99.0% de la producción nacional", oracion)
        self.assertNotIn(we.LEYENDA_ND, t)                       # las confidenciales van en el resto
        tabla = doc.tables[0]
        self.assertEqual([c.text for c in tabla.rows[0].cells], ["Entidad federativa", "%"])
        self.assertEqual([c.text for c in tabla.rows[1].cells], ["Total nacional", "100.0"])
        self.assertEqual(tabla.rows[-1].cells[0].text, "Resto de las entidades federativas")
        self.assertEqual(len(tabla.rows), 1 + 1 + 8 + 1)          # encabezado, total, 8 y el resto

    def test_una_sola_entidad_va_pendiente_con_el_motivo(self):
        est = we.Estados(self.xls, IND)
        est.oraciones = {"Porcentaje de las entidades principales, producción bruta (999991)": (99.0, ""),
                         "Entidades principales, producción bruta (999991)": ("Aguascalientes", "")}
        x, ent, n, motivo = est.entidades("producción bruta", "999991")
        self.assertIsNone(x)
        self.assertIn("1 entidad(es) llegan a 1 %", motivo)

    def test_paginas_de_censos(self):
        doc = Document()
        est = we.Estados(self.xls, IND)
        est.pagina_numero_ue(doc)
        est.paginas_mujeres(doc)
        t = textos(doc)
        # sin el dato de 2025 del DENUE (T-8) la oración de la maqueta llega a 2023 (15 dic 2026)
        self.assertTrue(any(x.startswith("El número de unidades económicas de la Industria sintética ")
                            and x.endswith(" en 2023.") for x in t), t)
        self.assertFalse(any("PENDIENTE" in x and "unidades económicas" in x for x in t))
        self.assertTrue(any(x.startswith("De 2003 a 2023, la participación de las mujeres en el personal "
                                         "ocupado de la Industria sintética") for x in t))


    def test_p78_sin_grupos_va_pendiente(self):
        # los ZIP sintéticos no traen los renglones de los grupos: [PENDIENTE] con el motivo
        doc = Document()
        we.Estados(self.xls, IND).paginas_mujeres(doc)
        pend = [x for x in textos(doc) if x.startswith("[PENDIENTE: oración de la comparación")]
        self.assertEqual(len(pend), 1)
        self.assertIn("sin % de mujeres de", pend[0])
        self.assertFalse(any("T-3" in x for x in textos(doc)))


class PlantillaP78(unittest.TestCase):
    """La oración de la p. 78 con lo que la etapa 1 deja en la hoja Oraciones."""

    def oracion(self, x, menores, mayores, ind="la industria del calzado"):
        est = we.Estados.__new__(we.Estados)
        est.IND, est.unidades, est.info = ind, [("3162", "x")], {"pendientes": []}
        est.oraciones = {"Mujeres % de la industria, economía total y otros sectores (3162)": (x, "o"),
                         "Grupos con menor % de mujeres que la industria (3162)": (menores, "o"),
                         "Grupos con mayor % de mujeres que la industria (3162)": (mayores, "o")}
        return est.oracion_p78()

    def test_dos_partes_y_una_parte(self):
        self.assertEqual(self.oracion(39.5, "las Industrias manufactureras", "los comercios; los servicios"),
                         "El porcentaje de mujeres empleadas en la Industria del calzado (39.5%) fue mayor a "
                         "la de las Industrias manufactureras y menor a los comercios, los servicios.")
        self.assertEqual(self.oracion(60.0, "los comercios; los servicios", we.NINGUNO),
                         "El porcentaje de mujeres empleadas en la Industria del calzado (60.0%) fue mayor a "
                         "la de los comercios y los servicios.")


CARPETA_REAL = Path(os.environ.get("CE_DATOS_ABIERTOS", ec.CARPETA_POR_OMISION))


@unittest.skipUnless((CARPETA_REAL / "2024" / ec.nombre_zip("nac", "2024")).is_file(),
                     "sin la carpeta de los Datos Abiertos (variable CE_DATOS_ABIERTOS)")
class P78ContraLasMaquetas(unittest.TestCase):
    """Oraciones de la p. 78 copiadas de prompts/referencias/maquetas_2026-12-09/revisados/
    (MaquetaCalzado26_B.docx y Maqueta_Cemento26.docx), con los ZIP reales de los Censos 2024.
    Solo el nombre de la industria es variable (CLAUDE.md): se pasa el de la maqueta. Desde el #170
    (15 dic 2026) el catálogo nombra a Cemento «la industria del cemento», como su maqueta."""

    MAQUETA = {
        ("calzado", "la industria del calzado"):
            "El porcentaje de mujeres empleadas en la Industria del calzado (39.5%) fue mayor a la de las "
            "Industrias manufactureras y menor a los comercios, los servicios, la economía total.",
        ("cemento", "la industria del cemento"):
            "El porcentaje de mujeres empleadas en la Industria del cemento (12.3%) fue menor a la de los "
            "comercios, los servicios, la economía total y las Industrias manufactureras.",
    }
    ORDEN_BARRAS = {"calzado": ["Comercios", "Servicios", "Economía total", "Industria del calzado",
                                "Industrias manufactureras"],
                    "cemento": ["Comercios", "Servicios", "Economía total", "Industrias manufactureras",
                                "Industria del cemento"]}

    @classmethod
    def setUpClass(cls):
        cls.fuente = ec.Fuente(CARPETA_REAL)
        cls.tmp = Path(tempfile.mkdtemp())

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.tmp)

    def test_oraciones_y_orden_de_las_barras(self):
        import graficas_estados as ge
        for (clave, ind), esperada in self.MAQUETA.items():
            with self.subTest(clave):
                res = self.tmp / clave.capitalize()
                (res / "MIP").mkdir(parents=True)
                libro = res / "CE_Estados" / f"CE_Estados_{clave}_Resultados.xlsx"
                ec.generar(clave, self.fuente, libro)
                doc = Document()
                we.Estados(res / "MIP" / "MIP_x.xlsx", ind).paginas_mujeres(doc)
                self.assertIn(esperada, textos(doc))
                self.assertFalse(any(x.startswith("[PENDIENTE: oración de la comparación") for x in textos(doc)))
                dibujado = []
                with mock.patch.object(ge, "dibujar_sectores", lambda ruta, g: dibujado.extend(g)), \
                        mock.patch.object(ge, "dibujar_sexo_anios", lambda *x: None), \
                        mock.patch.object(ge, "dibujar_ue", lambda *x: None):
                    ge.generar_graficas_estados(libro)
                self.assertEqual([g for g, _m, _h in dibujado], self.ORDEN_BARRAS[clave])


class SinLibro(unittest.TestCase):
    def test_encabezado_y_pendiente(self):
        res = Path(tempfile.mkdtemp())
        try:
            doc = Document()
            est = we.Estados(res / "MIP" / "MIP_x.xlsx", IND)
            est.paginas_estados(doc)
            t = textos(doc)
            self.assertEqual(t[0], "La Industria sintética en los estados")
            self.assertIn("motores/estados_ce.py", t[1])
        finally:
            shutil.rmtree(res)


class Formato(unittest.TestCase):
    def test_porcentajes_de_la_tabla(self):
        self.assertEqual(we.pct_tabla(83.1546), "83.2")
        self.assertEqual(we.pct_tabla(0.06), "0.06")
        self.assertEqual(we.pct_tabla(0.0003), "0.0003")
        self.assertEqual(we.Estados(Path("/no/existe/MIP_x.xlsx"), IND).IND, "la Industria sintética")   # como la maqueta
        self.assertEqual(we.pct_tabla(0.0957), "0.1")         # Sinaloa en Calzado: no «0.10»
        self.assertEqual(we.pct_tabla(0.00996), "0.01")       # Durango en Calzado: no «0.010»
        self.assertEqual(we.pct_tabla(None), "")        # % vacío (decisión 5): en blanco, no «n.d.»
        self.assertEqual(we.pct_tabla("n.d."), "n.d.")


if __name__ == "__main__":
    unittest.main()
