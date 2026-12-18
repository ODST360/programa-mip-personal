# -*- coding: utf-8 -*-
"""Pruebas técnicas (unittest) del rasgo «el tema solo se publica por rama» del capítulo de
Censos del Word (word/censos.py: unidades_sin_cifra_ce, unidades_sin_tema, ramas_de_unidades;
15 dic 2026, sobre el rasgo «clase que una fuente no publica» del #128).

El INEGI publica tecnología digital (80), ventas por internet (25), financiamiento (18) y
discapacidad (22) solo hasta rama. Con rector (Gráfica, Farmacéutica) la rama es la industria y
el Word pone una nota en lugar de las páginas por clase. Sin rector y con clases de varias ramas
(Química) ninguna clase ni el bloque «Suma de …» traen cifras del tema: el Word tampoco escribe
páginas por clase y pone una nota por rama. La regla depende del rasgo leído en la hoja final del
indicador, no de si la industria tiene rector.

Las hojas son SINTÉTICAS (cifras inventadas, no del INEGI). Si están los Excel reales de la
cadena (variable CE_RESULTADOS = carpeta resultados/ con Quimica/ y Farmaceutica/), se comprueban
también con ellos; si no, esa prueba se omite.

    python3 -m unittest pruebas.test_word_tema_por_rama
"""
import os
import sys
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ))
from word.censos import ramas_de_unidades, unidades_sin_cifra_ce, unidades_sin_tema  # noqa: E402

QUIMICA = ["325110", "325120", "325211", "325411", "325920", "325999"]


def libro_tema(carpeta, bloques):
    """02_Uso_de_TICs_<x>.xlsx SINTÉTICO, hoja Hoja1, con bloques uno debajo de otro:
    (título, cifra o None). Cada bloque lleva su título, un renglón de encabezado y dos estratos."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Hoja1"
    for titulo, cifra in bloques:
        ws.append([titulo])
        ws.append(["Estrato", "Total", "Usaron", "%"])
        for estrato in ("0 a 10", "11 a 50"):
            ws.append([estrato, cifra, cifra, cifra])
    wb.save(carpeta / "02_Uso_de_TICs_Sintetica.xlsx")


class UnidadesSinTema(unittest.TestCase):
    def test_con_rector_una_nota(self):
        # Farmacéutica: la rama 3254 trae cifras y sus clases no.
        faltan, por_rama = unidades_sin_tema(("3254", {"3254": 5, "325411": 0, "325412": 0}),
                                             ["325411", "325412"])
        self.assertEqual(faltan, {"325411", "325412"})
        self.assertFalse(por_rama)

    def test_con_rector_una_clase_con_cifras(self):
        faltan, por_rama = unidades_sin_tema(("3231", {"3231": 5, "323111": 4, "323119": 0}),
                                             ["323111", "323119"])
        self.assertEqual(faltan, {"323119"})
        self.assertFalse(por_rama)

    def test_sin_rector_por_rama(self):
        # Química: el primer bloque con título SCIAN es una clase y ninguna trae cifras.
        cuenta = {c: 0 for c in QUIMICA}
        faltan, por_rama = unidades_sin_tema((QUIMICA[0], cuenta), QUIMICA)
        self.assertEqual(faltan, set(QUIMICA))
        self.assertTrue(por_rama)

    def test_sin_rector_con_cifras_no_es_el_rasgo(self):
        # Química en el indicador 10 (sexo por estrato): las clases traen cifras. Si una no
        # trae, sigue la forma (a) del #128 (el primer bloque con cifras): no es «por rama».
        cuenta = {c: 3 for c in QUIMICA}
        self.assertEqual(unidades_sin_tema((QUIMICA[0], cuenta), QUIMICA), (set(), False))
        cuenta["325411"] = 0
        self.assertEqual(unidades_sin_tema((QUIMICA[0], cuenta), QUIMICA), ({"325411"}, False))

    def test_rama_vacia_no_es_el_rasgo(self):
        # Con rector, si el bloque de la rama tampoco trae cifras no se afirma que la rama lo publica.
        leido = ("3254", {"3254": 0, "325411": 0, "325412": 0})
        self.assertEqual(unidades_sin_tema(leido, ["325411", "325412"]), (set(), False))

    def test_subsectores_no_son_el_rasgo(self):
        # Unidades de 3 dígitos (Mensajería 492, por ejemplo): no hay rama que las contenga.
        self.assertEqual(unidades_sin_tema(("4921", {"4921": 0, "4922": 0}), ["4921", "4922"]),
                         (set(), False))

    def test_sin_lectura(self):
        self.assertEqual(unidades_sin_tema(None, QUIMICA), (set(), False))
        self.assertEqual(unidades_sin_tema(("3254", {"3254": 5}), []), (set(), False))


class RamasDeUnidades(unittest.TestCase):
    def test_agrupa_en_orden(self):
        self.assertEqual(ramas_de_unidades(QUIMICA),
                         {"3251": ["325110", "325120"], "3252": ["325211"], "3254": ["325411"],
                          "3259": ["325920", "325999"]})


class HojaFinalSintetica(unittest.TestCase):
    def test_suma_sin_titulo_scian(self):
        """«Suma de las N clases» no es un bloque SCIAN: el primero es la primera clase."""
        with tempfile.TemporaryDirectory() as d:
            carpeta = Path(d)
            libro_tema(carpeta, [("Suma de las 3 clases", None),
                                 ("Clase 325110 Sintética uno", None),
                                 ("Clase 325211 Sintética dos", None),
                                 ("Clase 325920 Sintética tres", None)])
            leido = unidades_sin_cifra_ce(carpeta, "02")
            self.assertEqual(leido, ("325110", {"325110": 0, "325211": 0, "325920": 0}))
            unidades = ["325110", "325211", "325920"]
            self.assertEqual(unidades_sin_tema(leido, unidades), (set(unidades), True))

    def test_con_rama(self):
        with tempfile.TemporaryDirectory() as d:
            carpeta = Path(d)
            libro_tema(carpeta, [("Rama 3254 Sintética", 7.0),
                                 ("Clase 325411 Sintética uno", None),
                                 ("Clase 325412 Sintética dos", None)])
            leido = unidades_sin_cifra_ce(carpeta, "02")
            self.assertEqual(unidades_sin_tema(leido, ["325411", "325412"]),
                             ({"325411", "325412"}, False))


@unittest.skipUnless(os.environ.get("CE_RESULTADOS"), "sin CE_RESULTADOS (Excel reales de la cadena)")
class ExcelReales(unittest.TestCase):
    """Con los Indicadores_CE reales: Química va por rama en los siete temas sin cifras por clase
    y no en el 10; Farmacéutica sigue con una sola nota (la rama 3254 es la industria)."""

    def test_quimica_y_farmaceutica(self):
        base = Path(os.environ["CE_RESULTADOS"])
        for num in ("02", "03", "04", "06", "07", "08", "11"):
            leido = unidades_sin_cifra_ce(base / "Quimica" / "Indicadores_CE", num)
            unidades = sorted(leido[1])
            self.assertEqual(len(unidades), 15)
            self.assertEqual(unidades_sin_tema(leido, unidades), (set(unidades), True), num)
            leido = unidades_sin_cifra_ce(base / "Farmaceutica" / "Indicadores_CE", num)
            self.assertEqual(unidades_sin_tema(leido, ["325411", "325412"]),
                             ({"325411", "325412"}, False), num)
        leido = unidades_sin_cifra_ce(base / "Quimica" / "Indicadores_CE", "10")
        self.assertFalse(unidades_sin_tema(leido, sorted(leido[1]))[1])
        self.assertEqual(sorted(ramas_de_unidades(sorted(leido[1]))),
                         ["3251", "3252", "3253", "3254", "3255", "3259"])


if __name__ == "__main__":
    unittest.main()
