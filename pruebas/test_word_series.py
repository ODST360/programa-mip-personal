# -*- coding: utf-8 -*-
"""Pruebas técnicas (unittest) de word/series.py (EQUIPO WORD): la lectura de Oraciones (2 nov
2026, hallazgo B1 de Alejandro), las páginas 7, 75 y 90 (3 nov 2026, con un libro sintético) y
el [PENDIENTE] cuando no hay Excel de series (9.62, 26 nov 2026).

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


    def test_pp_75_76_dentro_de_censos_y_sin_repetir(self):
        # 15 dic 2026: las pp. 75 y 76 van dentro del capítulo de Censos (paginas_personal); el tramo
        # de remuneraciones y precios ya no repite el encabezado «Personal ocupado» ni los puestos.
        with tempfile.TemporaryDirectory() as tmp:
            libro_sintetico(tmp, True)
            doc = Document()
            ws.paginas_personal(doc, None, "sintetica", self.IND, carpeta_forzada=tmp)
            ws.capitulo_series_personal_precios(doc, None, "sintetica", self.IND, carpeta_forzada=tmp,
                                                con_personal=False)
            t = textos(doc)
        self.assertNotIn("Personal ocupado", t)                 # el título lo pone el capítulo de Censos
        self.assertEqual(sum(x.startswith("En 2024, se registraron 101,521 puestos de trabajo") for x in t), 1)
        self.assertLess(t.index("Evolución del número de personas ocupadas"), t.index("Remuneraciones"))


class NoAplica(unittest.TestCase):
    """Rasgo «no aplica a la industria» (15 dic 2026): nota con el motivo, sin [PENDIENTE]. Los textos
    que reconoce el Word son los que escribe la etapa 1; si allá cambian, esta prueba lo avisa."""

    def test_motivos_de_la_etapa_1(self):
        sys.path.insert(0, str(RAIZ / "motores"))
        import inspect
        import series_s6
        import series_scnm
        self.assertTrue(ws.no_aplica(series_s6.MOTIVO_NO_MANUFACTURA))
        self.assertIn(ws.NO_APLICA[1], inspect.getsource(series_scnm))
        # una decisión pendiente no es «no aplica»
        self.assertFalse(ws.no_aplica("la industria (722) no es manufacturera: la participación en el PIB de las "
                                      "manufacturas no aplica; contra qué total se mide es una decisión pendiente (9.49)"))
        self.assertFalse(ws.no_aplica("no aplica: el ranking es por rama y la industria es la clase 312144; la "
                                      "rama que la contiene es 3121 y usarla en su lugar es una decisión pendiente (9.49)"))

    def test_nota_sin_pendiente(self):
        doc = Document()
        p = ws._Paginas(doc, None, {}, None, ws._info_vacia(), "la industria sintética")
        p.nota_no_aplica("Personal ocupado (EMIM)", "la EMIM cubre solo la industria manufacturera (31-33)")
        t = textos(doc)
        self.assertEqual(t, ["Nota: Personal ocupado (EMIM), no aplica: la EMIM cubre solo la industria "
                             "manufacturera (31-33)."])
        self.assertEqual(p.info["pendientes"], [])
        self.assertEqual(len(p.info["no_aplica"]), 1)


class SinExcelDeSeries(unittest.TestCase):
    """Pendiente 9.62 (26 nov 2026): si la carpeta Series/ no trae el Excel, cada tramo lleva su
    encabezado de la maqueta y un [PENDIENTE] con el motivo, y la info trae el pendiente para
    que el resumen de la consola marque ⚠ (antes el capítulo se omitía y salía ✔)."""

    def test_pendiente_en_los_dos_tramos(self):
        with tempfile.TemporaryDirectory() as tmp:          # carpeta vacía: sin Excel de series
            doc = Document()
            info1 = ws.capitulo_series_produccion(doc, None, "sintetica", "la industria sintética",
                                                  carpeta_forzada=tmp)
            info2 = ws.capitulo_series_personal_precios(doc, None, "sintetica", "la industria sintética",
                                                        carpeta_forzada=tmp)
        t = textos(doc)
        self.assertIsNone(info1["excel"])
        self.assertIsNone(info2["excel"])
        for info, titulo in ((info1, "Producción"), (info2, "Personal ocupado")):
            self.assertEqual(len(info["pendientes"]), 1, titulo)
            self.assertIn("ejecutar_series.py", info["pendientes"][0])
            self.assertIn(titulo, t)
            self.assertTrue([x for x in t if "PENDIENTE" in x and x.find(titulo) >= 0
                             and "no hay Excel de series" in x], titulo)

    def test_sin_excel_con_las_pp_75_76_en_censos(self):
        with tempfile.TemporaryDirectory() as tmp:
            doc = Document()
            info1 = ws.paginas_personal(doc, None, "sintetica", "la industria sintética", carpeta_forzada=tmp)
            info2 = ws.capitulo_series_personal_precios(doc, None, "sintetica", "la industria sintética",
                                                        carpeta_forzada=tmp, con_personal=False)
        t = textos(doc)
        self.assertIn("pp. 75 y 76", info1["pendientes"][0])
        self.assertIn("Remuneraciones", t)
        self.assertNotIn("Personal ocupado", t)
        self.assertIn("pp. 90 a 95", info2["pendientes"][0])


def agregar(ruta, hojas=(), oraciones=()):
    """Agrega al libro SINTÉTICO hojas con datos y filas de Oraciones (cifras inventadas)."""
    from openpyxl import load_workbook
    wb = load_workbook(ruta)
    for hoja in hojas:
        h = wb.create_sheet(hoja)
        h.append(["Periodo", "Marca", "9999 - Industria sintética", "Unidad"])
        h.append(["2026/03", None, 1.0, "sintética"])
    for rotulo, valor in oraciones:
        wb["Oraciones"].append(["sintética", rotulo, valor, "sintética", "prueba sintética"])
    wb.save(ruta)


class NotasDeAlcance(unittest.TestCase):
    """Notas de alcance de la etapa 1b (15 dic 2026): el Word copia tal cual, bajo la gráfica, la
    nota que escribió la etapa 1 en Oraciones; y la p. 6 con los textos de la maqueta de Construcción
    cuando la participación es contra la economía total."""
    IND = "la industria sintética"
    NOTA_RAMA = ("Nota: el SCNM no publica la clase 999999 en los puestos de trabajo; la cifra es de la rama "
                 "completa 9999 Rama sintética, que incluye otras actividades.")
    NOTA_ANIO = "Nota: 2025 sin dato publicado (ND) de los no dependientes; se presenta 2021, el último año con dato completo."

    def generar(self, hojas=(), oraciones=()):
        with tempfile.TemporaryDirectory() as tmp:
            agregar(libro_sintetico(tmp, True), hojas, oraciones)
            doc = Document()
            info = ws.capitulo_series_produccion(doc, None, "sintetica", self.IND, carpeta_forzada=tmp)
            ws.capitulo_series_personal_precios(doc, None, "sintetica", self.IND, carpeta_forzada=tmp)
            return textos(doc), info

    def test_notas_bajo_la_grafica_en_su_orden(self):
        t, _i = self.generar(oraciones=(("Nota de año puestos", self.NOTA_ANIO),
                                        ("Nota de alcance puestos", self.NOTA_RAMA),
                                        ("Nota de alcance ranking", "Nota: sintética del ranking.")))
        self.assertLess(t.index(self.NOTA_RAMA), t.index(self.NOTA_ANIO))       # alcance, luego año
        self.assertLess(t.index("Nota: sintética del ranking."), t.index(ws.NOTA_RANKING))

    def test_sin_notas_no_se_agrega_nada(self):
        t, _i = self.generar()
        self.assertFalse([x for x in t if x.startswith("Nota:") and x != ws.NOTA_RANKING])

    def test_participacion_contra_la_economia_total(self):
        t, info = self.generar(hojas=(ws.HOJA_S2,), oraciones=(("Periodo participación", "tercer trimestre de 2026"),
                                                                (ws.R_PARTICIPACION_ECONOMIA, 7.1)))
        self.assertIn("Participación de la industria sintética en la economía total", t)
        self.assertIn("En el tercer trimestre de 2026, la industria sintética representó 7.1% del PIB de la "
                      "economía total.", t)
        self.assertIn("Participación del PIB de la industria sintética en el PIB de la economía total", t)
        self.assertFalse([x for x in t if "PIB de las Industrias manufactureras" in x])
        self.assertIn("Participación en la economía total", info["incluidas"])

    def test_no_manufacturera_lleva_la_nota_del_total(self):
        nota = ("Nota: la industria no forma parte de las industrias manufactureras; su participación se mide "
                "contra el valor agregado bruto total de la economía, a precios corrientes.")
        t, _i = self.generar(hojas=(ws.HOJA_S2,), oraciones=(("Periodo participación", "tercer trimestre de 2026"),
                                                             (ws.R_PARTICIPACION_ECONOMIA, 1.3),
                                                             ("Nota de total participación", nota)))
        self.assertIn(nota, t)
        self.assertLess(t.index("Participación del PIB de la industria sintética en el PIB de la economía total"),
                        t.index(nota))

    def test_ranking_por_subsectores_con_el_texto_de_textil(self):
        # MaquetaTextil_y_Confecc26, p. 7, palabra por palabra.
        t, _i = self.generar(oraciones=((ws.R_NIVEL_RANKING, ws.NIVEL_SUBSECTORES),))
        self.assertIn("La industria sintética contribuyó con 0.3% del PIB de las manufacturas en 2024, "
                      "posicionándose en el lugar 59 entre los subsectores que conforman las industrias "
                      "manufactureras, según el SCIAN.", t)
        self.assertIn("Importancia de la industria sintética en las Industrias manufactureras, 2024", t)
        self.assertFalse([x for x in t if "entre las 86 ramas" in x])


if __name__ == "__main__":
    unittest.main()
