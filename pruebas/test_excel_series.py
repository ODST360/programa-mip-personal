# -*- coding: utf-8 -*-
"""Pruebas del contrato del Excel de series desde el lado del Word (paso 1 del plan del
2 nov 2026, EQUIPO EXCEL).

Escribe con motores/excel_series.py el libro de cada una de las seis industrias con
resultados (Automotriz, Calzado, Cemento, Cerveza, Chocolate y TextilConfecc) en una carpeta
temporal del sistema, a partir de motores/series_mensuales.py SIN internet (las copias CSV y
el tabulado de la EMIM de datos/series/comunes/; no escribe en datos/ ni en resultados/), y
lo lee SOLO con los lectores de word/series.py, sin cambiarlos: si el Word no encuentra el
libro, una hoja, un rótulo, su valor o su Origen, la prueba falla. Se comprueba también que
el Word encuentra el libro en resultados/<Industria>/Series/ desde la ruta del Excel MIP.

    python -m unittest pruebas.test_excel_series
"""
import shutil
import sys
import tempfile
import unittest
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ / "motores"))
sys.path.insert(0, str(RAIZ))
import catalogo_industrias as catalogo  # noqa: E402
import excel_series as es  # noqa: E402
import series_mensuales as sm  # noqa: E402
import series_s6 as s6  # noqa: E402
import ejecutar_series as ej  # noqa: E402
from openpyxl import load_workbook  # noqa: E402
from word.series import (PATRON_ENCABEZADO, carpeta_series, excel_series,  # noqa: E402
                         hoja_sin_datos, leer_oraciones_series, nombres_clases)

# Carpetas de resultados/ de las seis industrias de la base CE (las del paso 1).
INDUSTRIAS = ("Automotriz", "Calzado", "Cemento", "Cerveza", "Chocolate", "TextilConfecc")
SIN_RECTOR = ("Automotriz", "Chocolate", "TextilConfecc")      # pendiente 9.42
ROTULOS_INDUSTRIA = ("Variación anual volumen EMIM, industria",
                     "Variación anual personal EMIM, industria",
                     "Variación anual INPP, industria", "Índice INPP industria")


def esperado_por_rotulo(oraciones):
    """{rótulo: (valor, origen)} como lo arma el Word: si un rótulo se repite, gana la última
    fila ("Periodo EMIM" sale en S4 y en S5 con el mismo valor)."""
    return {o["rotulo"]: (o["valor"], o["origen"]) for o in oraciones}


class LibrosDeLasSeisIndustrias(unittest.TestCase):

    @classmethod
    def setUpClass(cls):
        cls.tmp = Path(tempfile.mkdtemp(prefix="excel_series_"))
        cls.libros = {}
        for carpeta in INDUSTRIAS:
            clave = catalogo.ALIASES.get(carpeta.lower(), carpeta.lower())
            # Desde el 9 dic 2026 la hoja S6 la escribe motores/series_s6.py, no la familia mensual:
            # se juntan las dos como en ejecutar_series.py.
            resultado = ej.juntar([sm.series_mensuales(clave, solo_copias=True), s6.series_s6(clave, solo_copias=True)],
                                  ["motores/series_mensuales.py", "motores/series_s6.py"])
            ruta = es.escribir(resultado, cls.tmp / carpeta / "Series" / es.nombre_archivo(carpeta.lower()))
            cls.libros[carpeta] = (resultado, ruta)

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.tmp, ignore_errors=True)

    def abrir(self, carpeta):
        resultado, ruta = self.libros[carpeta]
        return resultado, ruta, load_workbook(ruta, data_only=True)

    def test_el_word_encuentra_el_libro_desde_la_ruta_del_excel_mip(self):
        for carpeta in INDUSTRIAS:
            with self.subTest(industria=carpeta):
                _r, ruta, _wb = self.abrir(carpeta)
                xls_mip = self.tmp / carpeta / "MIP" / f"MIP_{carpeta.lower()}_Resultados.xlsx"
                self.assertEqual(excel_series(carpeta_series(xls_mip, carpeta.lower())), ruta)

    def test_hojas_en_orden(self):
        for carpeta in INDUSTRIAS:
            with self.subTest(industria=carpeta):
                _r, _ruta, wb = self.abrir(carpeta)
                self.assertEqual(wb.sheetnames, list(es.HOJAS_MENSUALES) + ["Oraciones", "Validacion"])

    def test_oraciones_llegan_al_word_con_valor_y_origen(self):
        for carpeta in INDUSTRIAS:
            with self.subTest(industria=carpeta):
                resultado, _ruta, wb = self.abrir(carpeta)
                leidas, motivo = leer_oraciones_series(wb)
                self.assertIsNotNone(leidas, motivo)
                esperadas = esperado_por_rotulo(resultado["oraciones"])
                self.assertEqual(set(leidas), set(esperadas))
                for rotulo, (valor, origen) in esperadas.items():
                    self.assertEqual(leidas[rotulo], (valor, origen), rotulo)
                    self.assertTrue(leidas[rotulo][1], f"{rotulo}: el Word no lee su Origen")

    def test_encabezado_origen_exacto(self):
        """Decisión del 2 nov 2026: "Origen" exacto; con otro texto el Word pierde el motivo."""
        _r, _ruta, wb = self.abrir("Calzado")
        encabezados = [c.value for c in wb["Oraciones"][1]]
        self.assertEqual(encabezados, ["Sección del Word", "Rótulo", "Valor", "Regla", "Origen"])

    def test_hojas_sin_datos_con_su_motivo(self):
        for carpeta in INDUSTRIAS:
            with self.subTest(industria=carpeta):
                resultado, _ruta, wb = self.abrir(carpeta)
                for hoja in es.HOJAS_MENSUALES:
                    datos = resultado["hojas"][hoja]
                    leido = hoja_sin_datos(wb, hoja)
                    if datos["tabla"] is None:
                        self.assertEqual(leido, datos["motivo"], hoja)
                        self.assertTrue(wb[hoja]["A1"].value.startswith("Sin datos: "), hoja)
                    else:
                        self.assertEqual(leido, "", hoja)
        _r, _ruta, wb = self.abrir("Calzado")
        self.assertEqual(hoja_sin_datos(wb, sm.HOJA_S6), "")          # S6 con datos desde el 9 dic 2026

    def test_cifras_de_las_hojas_de_serie(self):
        """Cada celda numérica es el número que publica el INEGI; lo no numérico queda vacío."""
        for carpeta in INDUSTRIAS:
            resultado, _ruta, wb = self.abrir(carpeta)
            for hoja in es.HOJAS_MENSUALES:
                tabla = resultado["hojas"][hoja]["tabla"]
                if tabla is None:
                    continue
                with self.subTest(industria=carpeta, hoja=hoja):
                    filas = list(wb[hoja].iter_rows(values_only=True))
                    self.assertEqual(filas[0][:2], ("Periodo", "Marca"))
                    self.assertEqual(filas[0][2 + len(tabla["series"])], "Unidad")
                    self.assertEqual(len(filas) - 1, len(tabla["filas"]))
                    for leida, original in zip(filas[1:], tabla["filas"]):
                        self.assertEqual(leida[0], original[0])
                        for k, s in enumerate(tabla["series"], 2):
                            d = sm.a_decimal(original[s["columna"]])
                            self.assertEqual(leida[k], float(d) if d is not None else None)

    def test_nombres_de_clase_que_lee_el_word(self):
        _r, _ruta, wb = self.abrir("Calzado")
        s4 = nombres_clases(wb, sm.HOJA_S4)
        self.assertIn("3162", s4)
        self.assertIn("31-33", s4)
        self.assertIn("316211", s4)
        self.assertEqual(s4["3162"], "Fabricación de calzado")
        s10 = nombres_clases(wb, sm.HOJA_S10)
        self.assertIn("316211", s10)
        self.assertIn("316219", s10)

    def test_columnas_derivadas_de_variacion(self):
        """S9 y S10 llevan, después de Unidad, una "Variación anual (%): <serie>" por serie,
        calculada con series_mensuales.variacion_anual: el Word no las toma por clases y su
        último mes es la misma cifra de Oraciones. S4 y S5 no llevan."""
        _r, _ruta, wb = self.abrir("Calzado")
        for hoja in (sm.HOJA_S4, sm.HOJA_S5):
            self.assertFalse([c.value for c in wb[hoja][1] if str(c.value).startswith("Variación anual")])
        leidas, _ = leer_oraciones_series(wb)
        for hoja, general, rotulo in ((sm.HOJA_S9, "Índice general", "Variación anual INPC general"),
                                      (sm.HOJA_S10, sm.NOMBRE_INPP_GENERAL, "Variación anual INPP, general")):
            with self.subTest(hoja=hoja):
                filas = list(wb[hoja].iter_rows(values_only=True))
                encabezados = list(filas[0])
                j_unidad = encabezados.index("Unidad")
                series = encabezados[2:j_unidad]
                derivadas = encabezados[j_unidad + 1:]
                self.assertEqual(derivadas, ["Variación anual (%): " + s for s in series])
                clases = nombres_clases(wb, hoja)
                self.assertFalse([n for n in clases.values() if n.startswith("Variación")], clases)
                self.assertEqual(len(clases), len([s for s in series if PATRON_ENCABEZADO.match(s)]))
                j = encabezados.index("Variación anual (%): " + next(s for s in series
                                                                     if sm.sin_acentos(s) == sm.sin_acentos(general)))
                self.assertEqual(filas[-1][j], leidas[rotulo][0])
                self.assertIsNone(filas[1][j])        # primer mes: no hay año anterior
        textos = [str(c) for f in wb["Validacion"].iter_rows(values_only=True) for c in f if c]
        self.assertIn("Columnas derivadas", textos)
        self.assertTrue([t for t in textos if "series_mensuales.variacion_anual" in t])

    def test_s9_conserva_el_nombre_del_inegi(self):
        """"38 Calzado" es el número del genérico en el INPC, no un código SCIAN: no se parte."""
        _r, _ruta, wb = self.abrir("Calzado")
        encabezados = [c.value for c in wb[sm.HOJA_S9][1]]
        self.assertIn("Índice general", encabezados)
        self.assertTrue(any(e == "38 Calzado" for e in encabezados), encabezados)
        self.assertFalse(any(str(e).startswith("38 - ") for e in encabezados), encabezados)

    def test_cerveza_una_sola_clase(self):
        resultado, _ruta, wb = self.abrir("Cerveza")
        self.assertEqual(resultado["clases"], [])
        leidas, _ = leer_oraciones_series(wb)
        self.assertFalse([r for r in leidas if ", clase " in r or " clase " in r])
        self.assertIn(resultado["codigo_industria"], nombres_clases(wb, sm.HOJA_S4))

    def test_industrias_sin_codigo_rector(self):
        """Filas de industria vacías y su Origen con el motivo (pendiente 9.42)."""
        for carpeta in SIN_RECTOR:
            with self.subTest(industria=carpeta):
                resultado, _ruta, wb = self.abrir(carpeta)
                self.assertIsNone(resultado["codigo_industria"])
                leidas, _ = leer_oraciones_series(wb)
                for rotulo in ROTULOS_INDUSTRIA:
                    valor, origen = leidas[rotulo]
                    self.assertIsNone(valor, rotulo)
                    self.assertIn("9.42", origen, rotulo)

    def test_validacion_describe_cada_hoja(self):
        for carpeta in INDUSTRIAS:
            with self.subTest(industria=carpeta):
                resultado, _ruta, wb = self.abrir(carpeta)
                textos = [str(c) for fila in wb["Validacion"].iter_rows(values_only=True) for c in fila if c]
                for v in resultado["validacion"]:
                    self.assertIn(v["hoja"], textos)
                self.assertIn(sm.HOJA_S6, textos)          # su fila de Validacion (motores/series_s6.py)
                self.assertNotIn(sm.MOTIVO_S6, textos)     # el marcador de la fórmula pendiente ya no va


if __name__ == "__main__":
    unittest.main()
