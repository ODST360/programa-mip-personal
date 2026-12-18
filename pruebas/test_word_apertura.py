# -*- coding: utf-8 -*-
"""Pruebas (unittest) de la apertura del Word (word/inicio.py, 15 dic 2026): página 1 (título
«Conociendo …», Introducción y tarjetas), oración de sinónimos de la Delimitación según el rasgo
de la industria e Importancia de las clases.

Dos clases de pruebas:
  - Fidelidad: cada texto fijo y cada párrafo propio de word/textos_industria.py se busca, tal
    cual, en la maqueta revisada de la que se copió (prompts/referencias/maquetas_2026-12-09/
    revisados/). Si la carpeta no está (copia sin referencias), esas pruebas se omiten.
  - Rasgos: libros MIP y Excel de series SINTÉTICOS (datos inventados solo para la prueba, nunca
    resultados) que cubren una industria con párrafo propio, una sin él, una que no produce
    mercancías (como la construcción), una sin genérico del INPC, una sola unidad, con y sin
    rector. Ningún caso debe dar error: lo que falta sale como [PENDIENTE] con su motivo.

Desde la raíz del proyecto:  python -m unittest pruebas.test_word_apertura
"""
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

from docx import Document
from docx.oxml.ns import qn
from openpyxl import Workbook

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ))
from word import inicio  # noqa: E402
from word.textos_industria import INTRODUCCION, texto_propio  # noqa: E402

MAQUETAS = RAIZ / "prompts" / "referencias" / "maquetas_2026-12-09" / "revisados"
# De qué maqueta se copió el primer párrafo de cada industria (comentarios de textos_industria.py)
ARCHIVO_MAQUETA = {
    "la industria automotriz": "MaquetaAutomotriz25.docx",
    "la industria del calzado": "MaquetaCalzado26_B.docx",
    "la industria del cemento": "Maqueta_Cemento26.docx",
    "la industria del chocolate y la confitería": "MaquetaChocolate25.docx",
    "la industria de la construcción": "MaquetaConstrucción25.docx",
    "la industria farmacéutica": "MaquetaFarmaceutica26.docx",
    "la industria textil y de la confección": "MaquetaTextil_y_Confecc26.docx",
}
MAQUETAS_26 = ("MaquetaCalzado26_B.docx", "Maqueta_Cemento26.docx", "MaquetaFarmaceutica26.docx",
               "MaquetaTextil_y_Confecc26.docx")


def parrafos_maqueta(archivo):
    return [p.text for p in Document(str(MAQUETAS / archivo)).paragraphs]


def textos_doc(doc):
    """Párrafos y celdas del documento, en orden."""
    out = []
    for el in doc.element.body.iterchildren():
        if el.tag == qn("w:p"):
            out.append("".join(t.text or "" for t in el.iter(qn("w:t"))))
        elif el.tag == qn("w:tbl"):
            for tc in el.iter(qn("w:tc")):
                out.append(" / ".join("".join(t.text or "" for t in p.iter(qn("w:t")))
                                      for p in tc.iter(qn("w:p"))))
    return out


def libro_mip(industria, rector=None):
    """Libro MIP sintético: solo Validacion (las unidades de InsTot se simulan con _unidades)."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Validacion"
    ws.append(["Industria", industria])
    codigo, nombre, nivel = rector or ("", "", "")
    ws.append(["Código rector", codigo])
    ws.append(["Nombre rector", nombre])
    ws.append(["Nivel rector", nivel])
    return wb


def carpeta_series(tmp, oraciones):
    """Excel de series sintético con la hoja Oraciones (Rótulo, Valor, Origen)."""
    carpeta = Path(tmp) / "Series"
    carpeta.mkdir()
    wb = Workbook()
    ws = wb.active
    ws.title = "Oraciones"
    ws.append(["Sección del Word", "Rótulo", "Valor", "Regla", "Origen"])
    for rotulo, valor, origen in oraciones:
        ws.append(["prueba", rotulo, valor, "", origen])
    wb.save(carpeta / "Series_prueba_Resultados.xlsx")
    return carpeta


ORACIONES_COMPLETAS = [
    ("Periodo PIB", "segundo trimestre de 2026", ""),
    ("Variación anual PIB, último trimestre", -1.8, ""),
    ("Periodo participación", "segundo trimestre de 2026", ""),
    ("Participación en manufacturas, último trimestre", 0.3, ""),
    ("Periodo INPC", "septiembre de 2026", ""),
    ("Variación anual INPC genérico", 1.9, ""),
    ("Nombre del genérico", "38 Calzado", ""),
]


def apertura(IND, industria, unidades, rector=None, oraciones=ORACIONES_COMPLETAS, sin_series=False):
    doc = Document()
    with tempfile.TemporaryDirectory() as tmp:
        xls = Path(tmp) / "MIP" / "MIP_prueba_Resultados.xlsx"
        series = None if sin_series else carpeta_series(tmp, oraciones)
        with mock.patch.object(inicio, "_unidades", return_value=unidades):
            avisos, pend = inicio.pagina_apertura(doc, libro_mip(industria, rector), xls, IND,
                                                  series if series else Path(tmp) / "no_existe")
    return textos_doc(doc), avisos, pend


CALZADO = [("316211", "Fabricación de calzado con corte de piel y cuero"),
           ("316212", "Fabricación de calzado con corte de tela")]


@unittest.skipUnless(MAQUETAS.is_dir(), "sin la carpeta de maquetas revisadas")
class FidelidadConLasMaquetas(unittest.TestCase):
    def test_primer_parrafo_copiado_tal_cual(self):
        for nombre, texto in INTRODUCCION.items():
            with self.subTest(industria=nombre):
                self.assertIn(texto, parrafos_maqueta(ARCHIVO_MAQUETA[nombre]))

    def test_parrafos_fijos_de_las_maquetas_26(self):
        p2 = inicio.INTRO_P2.format(comercio=inicio.INTRO_COMERCIO)
        for archivo in MAQUETAS_26:
            with self.subTest(maqueta=archivo):
                textos = parrafos_maqueta(archivo)
                self.assertIn(p2, textos)
                self.assertIn(inicio.INTRO_P3, textos)

    def test_sin_comercio_exterior_como_construccion(self):
        # Construcción (formato 25) dice «esta industria» con minúscula; lo demás es igual
        textos = [t.lower() for t in parrafos_maqueta("MaquetaConstrucción25.docx")]
        self.assertIn(inicio.INTRO_P2.format(comercio="").lower(), textos)

    def test_tarjetas_de_comercio_exterior_tal_cual(self):
        doc = Document(str(MAQUETAS / "MaquetaCalzado26_B.docx"))
        celdas = [[p.text for p in c.paragraphs if p.text] for c in doc.tables[0].rows[1].cells]
        for tarjeta, celda in zip(inicio.TARJETAS_COMERCIO, celdas):
            self.assertEqual(list(tarjeta), celda[1:])     # celda[0] es la etiqueta «TarjetaN»

    def test_unidad_y_fuente_de_las_tarjetas_1_a_3_tal_cual(self):
        # la fuente de la tarjeta 2 va sin punto final en las tres maquetas que traen tarjetas
        plantillas = (inicio.TARJETA_PIB, inicio.TARJETA_MANUFACTURAS, inicio.TARJETA_PRECIOS)
        for archivo in ("MaquetaCalzado26_B.docx", "Maqueta_Cemento26.docx", "MaquetaFarmaceutica26.docx"):
            doc = Document(str(MAQUETAS / archivo))
            celdas = [[p.text for p in c.paragraphs if p.text] for c in doc.tables[0].rows[0].cells[:3]]
            for (_titulo, unidad, fuente_t), celda in zip(plantillas, celdas):
                with self.subTest(maqueta=archivo, fuente=fuente_t):
                    self.assertEqual(celda[3], unidad)
                    self.assertEqual(celda[5], fuente_t)

    def test_oraciones_de_cemento_y_cerveza(self):
        cemento = parrafos_maqueta("Maqueta_Cemento26.docx")
        self.assertTrue(any(t.startswith("Para efectos de este documento, los términos Industria del "
                                         "cemento y Rama 3273") and t.endswith(
            "se emplearán de manera indistinta como sinónimos. Dicha industria se encuentra integrada por:")
            for t in cemento))
        self.assertTrue(any(t.startswith("De las cinco clases de actividad que integran la Industria del "
                                         "cemento destaca la clase 327310") for t in cemento))


class NombresDeCemento(unittest.TestCase):
    def test_catalogo(self):
        sys.path.insert(0, str(RAIZ / "motores"))
        import catalogo_industrias as catalogo
        cemento = catalogo.obtener("Cemento")
        # el nombre editorial es el de su maqueta; el del rector 3273 sigue siendo el oficial del
        # SCIAN que publica la MIP (el catálogo no lo cambia)
        self.assertEqual(cemento["nombre_editorial"], "la industria del cemento")
        rector = next(c for c in cemento["codigos"] if c.get("rol") == "rector")
        self.assertEqual(rector, {"codigo": "3273", "rol": "rector"})
        # sus textos propios siguen encontrándose con el nombre editorial nuevo
        self.assertIn("CANACEM", texto_propio("la industria del cemento", "acordada_entre"))
        self.assertTrue(texto_propio("la industria del cemento", "introduccion"))


class PaginaUno(unittest.TestCase):
    def test_industria_con_maqueta_copia_su_parrafo_y_llena_las_tarjetas(self):
        textos, avisos, pend = apertura("la industria del calzado", "Calzado", CALZADO,
                                        ("3162", "Fabricación de calzado", "Rama"))
        self.assertEqual(textos[0], "Conociendo la Industria del calzado")
        self.assertIn(texto_propio("la industria del calzado", "introduccion"), textos)
        self.assertIn("PIB de la Industria del calzado / -1.8% / variación porcentual respecto al mismo "
                      "periodo del año anterior / segundo trimestre de 2026 / INEGI. SCNM, base 2018.", textos)
        self.assertIn("Importancia de la Industria del calzado en el PIB de las manufacturas / 0.3% / "
                      "participación porcentual / segundo trimestre de 2026 / INEGI. SCNM, base 2018", textos)
        self.assertIn("Precios de calzado / 1.9% / variación porcentual respecto al mismo periodo del año "
                      "anterior / septiembre de 2026 / INEGI. INPC, base julio de 2018.", textos)
        self.assertIn("exportaciones / Xxx / millones de dólares / X mes de 202X / INEGI. BCMM, 20XX.", textos)
        self.assertTrue(any(", exportaciones e importaciones, entre otros" in t for t in textos))
        self.assertEqual(pend, [])

    def test_sin_parrafo_propio_lista_las_clases_sin_pendiente(self):
        # la lista de las clases es texto completo, como las maquetas de Calzado y Hule
        textos, _avisos, pend = apertura("la industria sintética", "Sintetica", CALZADO)
        self.assertIn("La Industria sintética incluye la fabricación de calzado con corte de piel y cuero "
                      "y la fabricación de calzado con corte de tela.", textos)
        self.assertFalse([m for m in pend if m.startswith("primer párrafo")])
        self.assertFalse([t for t in textos if t.startswith("[PENDIENTE")])

    def test_una_sola_unidad_sin_parrafo_uno(self):
        # como la maqueta de la cerveza: después de «Introducción» van directo los párrafos fijos
        textos, _avisos, pend = apertura("la industria de la cerveza", "Cerveza",
                                         [("312120", "Elaboración de cerveza")],
                                         ("312120", "Elaboración de cerveza", "Clase"))
        i = textos.index("Introducción")
        self.assertTrue(textos[i + 1].startswith("Con el propósito de promover"))
        self.assertFalse([t for t in textos if "incluye" in t])
        self.assertFalse([m for m in pend if m.startswith("primer párrafo")])

    def test_sin_mercancias_sin_comercio_exterior(self):
        # rasgo de la construcción (sector 23): ni «exportaciones e importaciones» ni tarjetas 4 a 6
        unidades = [("236", "Edificación"), ("237", "Construcción de obras de ingeniería civil"),
                    ("238", "Trabajos especializados para la construcción")]
        solo_pib = [o for o in ORACIONES_COMPLETAS if "PIB" in o[0]]
        textos, _avisos, _pend = apertura("la industria de la construcción", "construccion", unidades,
                                          ("23", "Construcción", "Sector"), solo_pib)
        self.assertFalse([t for t in textos if "exportaciones" in t or "BCMM" in t])
        self.assertTrue(any("remuneraciones, precios, entre otros" in t for t in textos))
        # tampoco la tarjeta 2: no es manufacturera y el Excel de series no trae la participación
        self.assertFalse([t for t in textos if "PIB de las manufacturas" in t])

    def test_sin_generico_del_inpc_sin_tarjeta_de_precios(self):
        # el catálogo declara inpc = None para el cemento (el consumidor no compra lo que produce)
        oraciones = [o for o in ORACIONES_COMPLETAS if "genérico" not in o[0]]
        textos, avisos, pend = apertura("la industria del cemento", "Cemento",
                                        [("327310", "Fabricación de cemento")],
                                        ("3273", "Fabricación de cemento y productos de concreto", "Rama"),
                                        oraciones)
        self.assertFalse([t for t in textos if t.startswith("Precios de")])
        self.assertTrue([a for a in avisos if a.startswith("Tarjeta 3")])
        self.assertFalse([m for m in pend if m.startswith("tarjeta 3")])

    def test_cifra_que_falta_va_pendiente_con_su_motivo(self):
        oraciones = [o for o in ORACIONES_COMPLETAS if o[0] != "Variación anual PIB, último trimestre"]
        oraciones.append(("Variación anual PIB, último trimestre", None, "S1: el INEGI no publica el código"))
        textos, _avisos, pend = apertura("la industria del calzado", "Calzado", CALZADO,
                                         ("3162", "Fabricación de calzado", "Rama"), oraciones)
        self.assertTrue(any(t.startswith("PIB de la Industria del calzado / [PENDIENTE]") for t in textos))
        self.assertIn("tarjeta 1 (PIB de la Industria del calzado): S1: el INEGI no publica el código", pend)

    def test_sin_excel_de_series_no_falla(self):
        textos, _avisos, pend = apertura("la industria del calzado", "Calzado", CALZADO,
                                         ("3162", "Fabricación de calzado", "Rama"), sin_series=True)
        self.assertTrue(any(m.startswith("tarjetas 1 a 3: no hay Excel de series") for m in pend))
        self.assertEqual(textos[0], "Conociendo la Industria del calzado")


class SinonimosPorRasgo(unittest.TestCase):
    def delimitacion(self, IND, unidades, rector=None):
        doc = Document()
        with mock.patch.object(inicio, "_unidades", return_value=unidades):
            escrita, _avisos, pend = inicio.pagina_delimitacion(doc, libro_mip("x", rector), IND, IND)
        self.assertTrue(escrita)
        return [p.text for p in doc.paragraphs], pend

    def test_con_rector_la_de_cemento(self):
        textos, _ = self.delimitacion("la industria del calzado", CALZADO, ("3162", "Fabricación de calzado", "Rama"))
        self.assertIn("Para efectos de este documento, los términos Industria del calzado y Rama 3162: "
                      "Fabricación de calzado se emplearán de manera indistinta como sinónimos. Dicha industria "
                      "se encuentra integrada por:", textos)
        self.assertFalse([t for t in textos if t.startswith("Para referirse")])

    def test_sin_rector_el_numero_de_clases(self):
        unidades = [("311340", "Elaboración de dulces"), ("311350", "Elaboración de chocolate")]
        textos, _ = self.delimitacion("la industria del chocolate y la confitería", unidades)
        self.assertIn("La Industria del chocolate y la confitería está integrada por dos clases de actividad:", textos)
        self.assertFalse([t for t in textos if t.startswith("Para referirse") or "sinónimos" in t])

    def test_una_sola_unidad_la_de_cerveza(self):
        textos, _ = self.delimitacion("la industria de la cerveza", [("312120", "Elaboración de cerveza")],
                                      ("312120", "Elaboración de cerveza", "Clase"))
        self.assertTrue(any(t.endswith("La Industria de la cerveza está conformada por la clase de actividad "
                                       "312120 elaboración de cerveza. Para hacer referencia a esta Industria se "
                                       "utilizarán los términos Elaboración de cerveza y la Industria de la "
                                       "cerveza como sinónimos.") for t in textos))
        self.assertFalse([t for t in textos if "integrada por" in t])

    def test_una_sola_unidad_en_plural(self):
        # nombre editorial en plural (los servicios…): concuerda el participio
        textos, pend = self.delimitacion("los servicios de lavandería y tintorería",
                                         [("8122", "Lavanderías y tintorerías")],
                                         ("8122", "Lavanderías y tintorerías", "Rama"))
        self.assertIn("Los Servicios de lavandería y tintorería están conformados por la rama de actividad 8122 "
                      "lavanderías y tintorerías. Para hacer referencia a esta Industria se utilizarán los "
                      "términos Lavanderías y tintorerías y los Servicios de lavandería y tintorería como "
                      "sinónimos.", textos)
        self.assertEqual(pend, [])          # sin organismo: se omite con aviso (pregunta 12, 16 dic)


class ImportanciaDeLasClases(unittest.TestCase):
    DATOS = [["327310", "Fabricación de cemento", "1.3", "59.6", "14.9"],
             ["327330", "Fabricación de tubos", "69.7", "7.9", "36.8"]]
    ENCAB = ["Clase", "Denominación", "Unidades económicas", "Producción bruta", "Personal ocupado"]

    def pagina(self, criterio):
        campos = {inicio.R_CLASE_DESTACA: "la clase 327310 Fabricación de cemento",
                  inicio.R_CLASE_DESTACA_CRITERIO: criterio,
                  inicio.R_CLASE_DESTACA_UE: "1.3", inicio.R_CLASE_DESTACA_PB: "59.6",
                  inicio.R_CLASE_DESTACA_PO: "14.9"}
        doc = Document()
        with mock.patch.object(inicio, "leer_importancia_clases", return_value=("t", self.ENCAB, self.DATOS, "")), \
                mock.patch.object(inicio, "oraciones_ce", return_value=(campos, "")):
            escrita, _avisos, pend = inicio.pagina_importancia_clases(doc, Path("no_existe"),
                                                                      "la industria del cemento", "")
        self.assertTrue(escrita)
        return [p.text for p in doc.paragraphs], pend

    def test_clase_distinta_segun_la_medida_oracion_de_cemento(self):
        textos, pend = self.pagina("producción bruta")
        self.assertIn("De las dos clases de actividad que integran la Industria del cemento destaca la clase "
                      "327310 Fabricación de cemento que con 1.3% de las unidades económicas* de toda la "
                      "industria generó el 59.6% de la producción.", textos)
        self.assertFalse([t for t in textos if "por su producción bruta" in t or t.startswith("La siguiente tabla")])
        self.assertNotIn("Importancia de las clases", textos)
        self.assertEqual(pend, [])

    def test_misma_clase_en_las_tres_medidas_oracion_de_calzado(self):
        textos, _ = self.pagina("los tres porcentajes")
        self.assertIn("La siguiente tabla presenta las participaciones porcentuales de las dos clases de "
                      "actividad que conforman la Industria del cemento.", textos)
        self.assertTrue(any(t.startswith("La actividad que destaca, por los porcentajes más altos, es la clase "
                                         "327310") for t in textos))
        self.assertNotIn("Importancia de las clases", textos)


if __name__ == "__main__":
    unittest.main()
