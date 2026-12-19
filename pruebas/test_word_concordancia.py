# -*- coding: utf-8 -*-
"""Pruebas técnicas (unittest) de la concordancia y de las notas para quien lee (EQUIPO WORD,
18 dic 2026; revisión de Alejandro a los Word de Construcción y Textil).

Comprueban tres cosas que NO cambian cifras ni redactan texto nuevo:
  1. el artículo y el plural salen del nivel SCIAN («el subsector», «los subsectores»), también
     en las páginas de la EMIM y del INPP («la rama 3361», «el subsector 313»);
  2. `contraer` hace «de el» → «del» y «a el» → «al» sin tocar nombres propios;
  3. `nota_lector` quita del motivo de la etapa 1b lo que solo le sirve al equipo (nombre de la
     hoja, pendiente del plan, página de la maqueta, catálogo) y no deja nota si aun así nombra
     piezas internas.

No necesitan archivos.

    python3 -m unittest pruebas.test_word_concordancia
"""
import sys
import unittest
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ))
from word import clases, formato, series  # noqa: E402


class NivelScian(unittest.TestCase):
    def test_articulo(self):
        self.assertEqual(clases.articulo_nivel("subsector"), "el")
        self.assertEqual(clases.articulo_nivel("Sector"), "el")
        for nivel in ("rama", "subrama", "clase"):
            self.assertEqual(clases.articulo_nivel(nivel), "la")

    def test_plural(self):
        self.assertEqual(clases.plural_nivel("subsector"), "subsectores")
        self.assertEqual(clases.plural_nivel("sector"), "sectores")
        self.assertEqual(clases.plural_nivel("clase"), "clases")
        self.assertEqual(clases.plural_nivel("rama"), "ramas")

    def test_etiqueta_de_la_unidad(self):
        self.assertEqual(clases._etiqueta("clase", "316211", "Fabricación de calzado"),
                         "la clase 316211 Fabricación de calzado")
        self.assertEqual(clases._etiqueta("subsector", "313", "Fabricación de insumos textiles"),
                         "el subsector 313 Fabricación de insumos textiles")
        self.assertEqual(clases._propia("clase"), "la propia clase")
        self.assertEqual(clases._propia("subsector"), "el propio subsector")

    def test_nota_no_publicadas_segun_el_nivel(self):
        nota = series._Paginas.nota_no_publicadas
        self.assertEqual(nota(None, ["316211"], "la EMIM"), "Nota: la clase 316211 no se publica en la EMIM.")
        self.assertEqual(nota(None, ["316211", "316212"], "la EMIM"),
                         "Nota: las clases 316211 y 316212 no se publican en la EMIM.")
        self.assertEqual(nota(None, ["236", "237", "238"], "el INPP"),
                         "Nota: los subsectores 236, 237 y 238 no se publican en el INPP.")
        self.assertEqual(nota(None, [], "el INPP"), "")


class UnidadesDeLasSeries(unittest.TestCase):
    """Páginas de la EMIM y del INPP: la palabra del nivel sale del código de cada unidad."""

    def test_unidad_con_su_nivel(self):
        self.assertEqual(series.unidad_nivel("316211"), "la clase 316211")
        self.assertEqual(series.unidad_nivel("3361"), "la rama 3361")
        self.assertEqual(series.unidad_nivel("313"), "el subsector 313")

    def test_plural_del_titulo(self):
        self.assertEqual(series.las_unidades(["316211", "316212"]), "las clases")
        self.assertEqual(series.las_unidades(["3361", "3362"]), "las ramas")
        self.assertEqual(series.las_unidades(["236", "237"]), "los subsectores")
        self.assertEqual(series.las_unidades([]), "las clases")       # sin códigos: la maqueta

    def test_a_nivel_de(self):
        self.assertEqual(series.nivel_de_actividad("316211"), "clase de actividad")
        self.assertEqual(series.nivel_de_actividad("3361"), "rama de actividad")
        self.assertEqual(series.nivel_de_actividad("313"), "subsector")


class Contracciones(unittest.TestCase):
    def test_del_y_al(self):
        self.assertEqual(formato.contraer("el personal ocupado de el autotransporte de carga"),
                         "el personal ocupado del autotransporte de carga")
        self.assertEqual(formato.contraer("provee insumos a el subsector 313"), "provee insumos al subsector 313")
        self.assertEqual(formato.contraer("De el subsector 236"), "Del subsector 236")

    def test_no_toca_lo_demas(self):
        for texto in ("de El Salvador a El Paso", "para el caso", "de la clase 316211", "a la rama 3162",
                      "la variación fue de 3.4% en el segundo trimestre"):
            self.assertEqual(formato.contraer(texto), texto)


class NotaParaQuienLee(unittest.TestCase):
    def test_quita_hoja_pagina_y_pendiente(self):
        self.assertEqual(
            series.nota_lector("S9_INPC: la industria no tiene genérico del INPC (el consumidor no compra lo "
                               "que produce); la página 92 va solo con el INPC general"),
            "la industria no tiene genérico del INPC (el consumidor no compra lo que produce)")
        self.assertEqual(
            series.nota_lector("S4_EMIM_volumen: la industria tiene varias unidades SCIAN y ningún código rector "
                               "en el catálogo (pendiente 9.42); se reportan sus códigos uno por uno"),
            "la industria tiene varias unidades SCIAN y ningún código rector; se reportan sus códigos uno por uno")
        self.assertEqual(series.nota_lector("S10_INPP: el INPP no publica el código 23; no se estima"),
                         "el INPP no publica el código 23; no se estima")

    def test_sin_nota_si_solo_habla_del_programa(self):
        self.assertEqual(
            series.nota_lector("S9_INPC: el catálogo todavía no trae el campo `inpc` de esta industria (tarea "
                               "9.48 j del EQUIPO EXCEL); la página 92 va solo con el INPC general"), "")
        self.assertEqual(series.nota_lector("S9_INPC: el IQY común del INPC no trae el genérico pedido ['131']"), "")
        self.assertEqual(series.nota_lector(None), "")

    def test_un_motivo_sin_nombres_internos_queda_igual(self):
        self.assertEqual(series.nota_lector("la EMIM no publica el código 316219; no se estima"),
                         "la EMIM no publica el código 316219; no se estima")


if __name__ == "__main__":
    unittest.main()
