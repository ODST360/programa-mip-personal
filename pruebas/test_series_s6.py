# -*- coding: utf-8 -*-
"""Pruebas de S6, remuneraciones medias mensuales de la EMIM a pesos de 2018
(motores/series_s6.py; página 91; método de Cemento decidido por la tutora el 9 dic 2026).

1. El MÉTODO con los insumos del libro de la tutora `REmuneracionesEMIM_3.xlsx` (consulta del
   17 jun 2026; hoja Calc, filas 89 = 2025/02 y 101 = 2026/02, transcritos por Alejandro el 9 dic):
   3273, 327310, 327320 y 327330 dan 3.5918 / −0.3043 / 7.0220 / 4.5282, iguales a Tablas!K101 a
   cuatro decimales; redondeados, 3.6 / −0.3 / 7.0 / 4.5, la maqueta de Cemento. El INPC es el de
   la copia de S9 (no cambió).
2. Con el tabulado VIGENTE (`EMIM_dependiente_2018_2026-12-09.xlsx`), 2026/02 da 0.6 / 0.1 / −1.1 /
   5.9: es REVISIÓN DEL INEGI, no otro método. La prueba fija la tabla de insumos que cambiaron
   (Calc contra el tabulado del 9 dic) y los cuatro resultados.
3. 3273 en enero de 2018: 41,395 personas y 351,772 miles de pesos → 8,497.93 nominal y 8,601.58
   real.
4. La variación anual que publica el INEGI es igual a la calculada sobre los Dato en todos los
   códigos y meses (29,202 comparaciones por variable).
5. Con tablas SINTÉTICAS (cifras inventadas): «-», «ND» o vacío no dan media (nunca 0) y la
   variación de ese mes queda vacía con su motivo; personal en cero no se divide.
6. 327391 y 327399 «No se publica»; industria sin rector (9.42); industria no manufacturera; el
   libro lo leen los lectores de word/series.py; se genera s06_emim_remuneraciones.png; y el
   parámetro nuevo del lector de la EMIM no cambia su aviso por omisión.

No consulta al INEGI ni escribe en datos/ (el libro va a una carpeta temporal).

    python -m unittest pruebas.test_series_s6
"""
import shutil
import sys
import tempfile
import unittest
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ))
sys.path.insert(0, str(RAIZ / "motores"))
import ejecutar_series as ej  # noqa: E402
import excel_series as es  # noqa: E402
import graficas_series as gs  # noqa: E402
import lector_emim_xlsx as emim  # noqa: E402
import series_mensuales as sm  # noqa: E402
import series_s6 as s6  # noqa: E402
from openpyxl import load_workbook  # noqa: E402
from word.series import hoja_sin_datos, imagen_series, leer_oraciones_series, nombres_clases  # noqa: E402

CEMENTO = ("3273", "327310", "327320", "327330")
# REmuneracionesEMIM_3.xlsx, hoja Calc (consulta del 17/06/2026): personal y remuneraciones (miles).
CALC = {"2025/02": {"personal": (51971, 8095, 20353, 23523), "rem": (1220831, 483789, 500123, 236919)},
        "2026/02": {"personal": (51662, 8070, 20127, 23465), "rem": (1307738, 500171, 550592, 256975)}}
TABLAS_K101 = (Decimal("3.5918"), Decimal("-0.3043"), Decimal("7.0220"), Decimal("4.5282"))
MAQUETA_CEMENTO = (3.6, -0.3, 7.0, 4.5)
# Tabulado vigente del 9 dic 2026 en los mismos meses (revisión del INEGI; Propuesta_S6, sección 3).
VIGENTE = {"2025/02": {"personal": (51401, 8095, 20011, 23295), "rem": (1244090, 478892, 531898, 233300)},
           "2026/02": {"personal": (51745, 8138, 20130, 23477), "rem": (1311128, 501269, 550730, 259129)}}
VIGENTE_2026_02 = (0.6, 0.1, -1.1, 5.9)


def r4(x):
    return x.quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)


class Datos(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        ruta = sm.ultimo_archivo(s6.PATRON_EMIM_DEPENDIENTE, s6.COMUNES)
        cls.archivo = ruta.name
        cls.tabulado = emim.leer_tabulado(ruta, indices_esperados=s6.VARIABLES)
        cls.inpc, cls.archivo_inpc = s6._inpc_general(s6.COMUNES, None)

    def medias(self, insumos, k):
        personal = {p: str(v["personal"][k]) for p, v in insumos.items()}
        rem = {p: str(v["rem"][k]) for p, v in insumos.items()}
        medias, sin_media = s6.medias_reales(personal, rem, self.inpc)
        self.assertEqual(sin_media, {})
        return medias

    def test_metodo_con_los_insumos_de_la_tutora(self):
        for k, (codigo, k101, maqueta) in enumerate(zip(CEMENTO, TABLAS_K101, MAQUETA_CEMENTO)):
            m = self.medias(CALC, k)
            variacion = (m["2026/02"][1] / m["2025/02"][1] - 1) * 100
            self.assertEqual(r4(variacion), k101, codigo)
            self.assertEqual(sm.redondear(variacion), maqueta, codigo)

    def test_datos_vigentes_revision_del_inegi(self):
        for k, codigo in enumerate(CEMENTO):
            for periodo in VIGENTE:
                personal = s6._serie(self.tabulado, s6.VARIABLE_PERSONAL, codigo)["valores"][periodo]
                rem = s6._serie(self.tabulado, s6.VARIABLE_REMUNERACIONES, codigo)["valores"][periodo]
                self.assertEqual(Decimal(personal), VIGENTE[periodo]["personal"][k], (codigo, periodo))
                self.assertEqual(Decimal(rem), VIGENTE[periodo]["rem"][k], (codigo, periodo))
        cambiaron = sum(1 for p in CALC for clave in ("personal", "rem") for a, b in
                        zip(CALC[p][clave], VIGENTE[p][clave]) if a != b)
        self.assertEqual(cambiaron, 15)          # 16 insumos; solo el personal de 327310 en 2025/02 no cambió
        for k, (codigo, esperado) in enumerate(zip(CEMENTO, VIGENTE_2026_02)):
            m = self.medias(VIGENTE, k)
            self.assertEqual(sm.redondear((m["2026/02"][1] / m["2025/02"][1] - 1) * 100), esperado, codigo)
        r = s6.hoja_s6(self.tabulado, self.archivo, {p: v for p, v in self.inpc.items() if p <= "2026/02"},
                       self.archivo_inpc, "3273", list(CEMENTO[1:]), "")
        self.assertIsNotNone(r[0])

    def test_3273_enero_de_2018(self):
        personal = s6._serie(self.tabulado, s6.VARIABLE_PERSONAL, "3273")["valores"]
        rem = s6._serie(self.tabulado, s6.VARIABLE_REMUNERACIONES, "3273")["valores"]
        self.assertEqual((Decimal(personal["2018/01"]), Decimal(rem["2018/01"])), (41395, 351772))
        medias, _ = s6.medias_reales(personal, rem, self.inpc)
        nominal, real = medias["2018/01"]
        self.assertEqual(nominal.quantize(Decimal("0.01")), Decimal("8497.93"))
        self.assertEqual(real.quantize(Decimal("0.01")), Decimal("8601.58"))

    def test_variacion_publicada_igual_a_la_calculada(self):
        total, distintas = 0, []
        codigos = sorted({c for (_v, c) in self.tabulado["series"]})
        for codigo in codigos:
            comparadas, mal = s6.comparar_variacion_publicada(self.tabulado, codigo)
            total += comparadas
            distintas += mal
        self.assertEqual(distintas, [])
        self.assertEqual(total, 2 * 29202)

    def test_cemento_no_se_publica_y_periodo(self):
        r = s6.series_s6("cemento", solo_copias=True)
        o = {x["rotulo"]: x["valor"] for x in r["oraciones"]}
        self.assertEqual(o[s6.rotulo_clase("327391")], sm.NO_SE_PUBLICA)
        self.assertEqual(o[s6.rotulo_clase("327399")], sm.NO_SE_PUBLICA)
        self.assertEqual(o[s6.R_PERIODO], sm.periodo_en_texto(self.tabulado["periodos"][-1], "Mensual"))
        tabla = r["hojas"][s6.HOJA_S6]["tabla"]
        self.assertEqual([sm.codigo_de(s["nombre"]) for s in tabla["series"]], list(CEMENTO))
        self.assertEqual(tabla["filas"][0][0], "2018/01")
        self.assertFalse([a for a in r["avisos"] if "no trae estos índices" in a])

    def test_industria_sin_rector_y_no_manufacturera(self):
        r = s6.series_s6("automotriz", solo_copias=True)
        o = {x["rotulo"]: (x["valor"], x["origen"]) for x in r["oraciones"]}
        self.assertIsNone(o[s6.R_INDUSTRIA][0])
        self.assertIn("9.42", o[s6.R_INDUSTRIA][1])
        self.assertTrue(all(isinstance(o[s6.rotulo_clase(c)][0], float) for c in ("3361", "3362", "3363")))
        r = s6.series_s6("construccion", solo_copias=True)
        self.assertIsNone(r["hojas"][s6.HOJA_S6]["tabla"])
        self.assertEqual(r["hojas"][s6.HOJA_S6]["motivo"], s6.MOTIVO_NO_MANUFACTURA)

    def test_el_word_lee_la_hoja_y_se_genera_el_png(self):
        tmp = Path(tempfile.mkdtemp(prefix="series_s6_"))
        try:
            r = ej.juntar([dict(s6.series_s6("cemento", solo_copias=True), clases=list(CEMENTO[1:]))],
                          ["motores/series_s6.py"])
            ruta = es.escribir(r, tmp / "Cemento" / "Series" / es.nombre_archivo("cemento"))
            generados, avisos, _d = gs.generar_graficas_series(ruta)
            self.assertIn("s06_emim_remuneraciones.png", generados)
            self.assertIsNotNone(imagen_series(ruta.parent, "s06"))
            wb = load_workbook(ruta, read_only=True, data_only=True)
            try:
                self.assertEqual(hoja_sin_datos(wb, s6.HOJA_S6), "")
                self.assertEqual(set(nombres_clases(wb, s6.HOJA_S6)), set(CEMENTO))
                leidas, motivo = leer_oraciones_series(wb)
            finally:
                wb.close()
            self.assertEqual(motivo, "")
            self.assertIn(s6.R_PERIODO, leidas)
            self.assertIsInstance(leidas[s6.R_INDUSTRIA][0], float)
        finally:
            shutil.rmtree(tmp, ignore_errors=True)


class Sinteticas(unittest.TestCase):
    """Tabulado SINTÉTICO con la forma de lector_emim_xlsx (cifras inventadas)."""

    def tabulado(self, personal, rem):
        periodos = ["2024/01", "2024/02", "2025/01", "2025/02"]
        serie = lambda v, u: {"fila": 1, "descripcion": "Rama sintética", "unidad": u, "valores": list(v)}
        return {"hoja": "Tabulado", "descarga": "2026-12-09 00:00:00", "notas": [], "titulos": ["Sintético"],
                "periodos": periodos, "indices": list(s6.VARIABLES),
                "series": {(s6.VARIABLE_PERSONAL, "9999"): serie(personal, "Número de personas"),
                           (s6.VARIABLE_REMUNERACIONES, "9999"): serie(rem, "Miles de pesos corrientes")},
                "variaciones": {}}

    INPC = {"2024/01": "100", "2024/02": "100", "2025/01": "110", "2025/02": "110"}

    def test_sin_dato_nunca_cero(self):
        # «-» llega del lector como celda vacía; «ND» se conserva como «ND».
        t = self.tabulado(["10", "", "10", "ND"], ["20", "20", "22", "22"])
        tabla, ors, fila, avisos, motivo = s6.hoja_s6(t, "sintetico.xlsx", self.INPC, "S9.iqy", "9999", [], "")
        self.assertEqual(motivo, "")
        self.assertEqual([f[3] for f in tabla["filas"]][1::2], ["", ""])         # 2024/02 y 2025/02 vacías
        self.assertIsNone(es.a_celda(tabla["filas"][1][3]))
        o = {x["rotulo"]: x for x in ors}
        self.assertIsNone(o[s6.R_INDUSTRIA]["valor"])
        self.assertIn("sin dato publicado", o[s6.R_INDUSTRIA]["origen"])
        self.assertTrue(any("sin media" in n for n in fila["notas"]))

    def test_media_y_variacion(self):
        t = self.tabulado(["10", "10", "10", "10"], ["20", "20", "22", "23"])
        tabla, ors, _f, _a, _m = s6.hoja_s6(t, "sintetico.xlsx", self.INPC, "S9.iqy", "9999", [], "")
        self.assertEqual(Decimal(tabla["filas"][0][3]), Decimal(2000))      # 20 / 10 × 1000 / 1.00
        o = {x["rotulo"]: x["valor"] for x in ors}
        esperado = (Decimal(23) / 10 * 1000 / Decimal("1.1")) / Decimal(2000) - 1
        self.assertEqual(o[s6.R_INDUSTRIA], sm.redondear(esperado * 100))
        self.assertEqual(o[s6.R_PERIODO], "febrero de 2025")

    def test_personal_cero_no_se_divide(self):
        medias, sin_media = s6.medias_reales({"2024/01": "0"}, {"2024/01": "5"}, {"2024/01": "100"})
        self.assertEqual(medias, {})
        self.assertIn("cero", sin_media["2024/01"])

    def test_aviso_del_lector_por_omision_no_cambia(self):
        t = emim.leer_tabulado(sm.ultimo_archivo(s6.PATRON_EMIM_DEPENDIENTE, s6.COMUNES))
        self.assertTrue([a for a in t["avisos"] if "no trae estos índices" in a])


if __name__ == "__main__":
    unittest.main()
