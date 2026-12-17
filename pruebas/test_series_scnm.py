# -*- coding: utf-8 -*-
"""Pruebas de S3, el ranking de las ramas manufactureras (motores/series_scnm.py; página 7 de
la maqueta VF de Calzado; prompt 07, «Ranking de ramas»).

1. Con tablas SINTÉTICAS en memoria (montos inventados, con la forma de la tabla del núcleo
   series_inegi.py): orden, lugar y participación; empate por código; y que NO calcula
   cuando algo no cuadra (subsector distinto de la suma de sus ramas, total distinto de la
   suma de todas, rama sin su subsector o fuera de su ruta, rama sin dato, unidades
   distintas, dos totales). También los rasgos por los que el ranking no aplica (sin rector,
   no manufacturera, clase, subsector) y «Resto de las ramas».
2. Con la copia CSV REAL del 26 oct 2026 (datos/series/comunes/S3_vab_anual_ramas_corrientes_
   2026-10-26.csv, sin consultar al INEGI): Calzado da 0.3 % y el lugar 59 de 86 en 2024,
   como la maqueta VF (p. 7); las 86 ramas cuadran con sus subsectores y con el total; el
   libro que escribe motores/excel_series.py trae la hoja S3_Ranking_ramas con sus columnas y
   las cuatro cifras de Oraciones que lee el Word (word/series.py, sin cambiarlo); y cada
   industria del catálogo sale con ranking o con su motivo.

No consulta al INEGI ni escribe en datos/ (el libro va a una carpeta temporal).

Desde la raíz del proyecto:
    python -m unittest pruebas.test_series_scnm
"""
import sys
import tempfile
import unittest
from decimal import Decimal
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ))
sys.path.insert(0, str(RAIZ / "motores"))
import catalogo_industrias as catalogo  # noqa: E402
import excel_series as es  # noqa: E402
import series_inegi as nucleo  # noqa: E402
import series_scnm as ss  # noqa: E402
from openpyxl import load_workbook  # noqa: E402
from word.series import hoja_sin_datos, leer_oraciones_series  # noqa: E402

UNIDAD = "Millones de pesos a precios corrientes"
SEP = nucleo.SEPARADOR_RUTA
RAIZ_RUTA = f"Cuentas nacionales{SEP}31-33 Industrias manufactureras"


def serie(nombre, padre, columna, unidad=UNIDAD):
    return {"nombre": nombre, "unidad": unidad, "frecuencia": "Anual", "columna": columna,
            "encabezado": f"{RAIZ_RUTA}{SEP}{padre}{SEP}{nombre} ({unidad}) Anual" if padre
            else f"{RAIZ_RUTA}{SEP}{nombre} ({unidad}) Anual"}


def fuente_sintetica(montos, extra=None):
    """Fuente con la forma del núcleo: total 31-33, subsectores 311 y 316, y las ramas de
    `montos` ({código: texto}). Los totales se calculan de las ramas salvo que `extra` los
    cambie ({nombre de serie: texto}). SINTÉTICA: montos inventados."""
    subs = {"311": "311 Industria alimentaria", "316": "316 Curtido y acabado de cuero"}
    series, valores = [], []
    total = sum(Decimal(v) for v in montos.values())
    series.append(serie("Total sector 31-33", "", 3))
    valores.append(str(total))
    for c, padre in subs.items():
        series.append(serie(f"Total subsector {c}", padre, len(series) + 3))
        valores.append(str(sum(Decimal(v) for k, v in montos.items() if k.startswith(c))))
    for c, v in montos.items():
        series.append(serie(f"{c} Rama sintética {c}", subs[c[:3]], len(series) + 3))
        valores.append(v)
    for nombre, v in (extra or {}).items():
        k = next(i for i, s in enumerate(series) if s["nombre"] == nombre)
        valores[k] = v
    return {"iqy": "S3_prueba.iqy", "avisos": [], "notas": [], "estado": "sintético",
            "tabla": {"series": series, "filas": [["2024", "", "00 Nacional"] + valores],
                      "encabezados": [], "notas": [], "avisos": []}}


MONTOS = {"3111": "50.000", "3112": "30.000", "3161": "15.000", "3162": "5.000"}


class RankingSintetico(unittest.TestCase):
    def test_orden_lugar_y_participacion(self):
        r = ss.ranking_ramas(fuente_sintetica(MONTOS))
        self.assertEqual(r["problemas"], [])
        self.assertEqual([x["codigo"] for x in r["ranking"]], ["3111", "3112", "3161", "3162"])
        self.assertEqual([x["participacion_1d"] for x in r["ranking"]], [50.0, 30.0, 15.0, 5.0])
        self.assertEqual(r["periodo"], "2024")

    def test_empate_por_codigo_con_aviso(self):
        r = ss.ranking_ramas(fuente_sintetica({"3111": "40.000", "3112": "40.000", "3162": "20.000"}))
        self.assertEqual([x["codigo"] for x in r["ranking"]], ["3111", "3112", "3162"])
        self.assertTrue(any("mismo monto" in a for a in r["avisos"]))

    def _no_calcula(self, fuente, texto):
        r = ss.ranking_ramas(fuente)
        self.assertEqual(r["ranking"], [])
        self.assertTrue(any(texto in p for p in r["problemas"]), r["problemas"])

    def test_subsector_distinto_de_sus_ramas(self):
        self._no_calcula(fuente_sintetica(MONTOS, {"Total subsector 316": "21.000"}), "no cuadran")

    def test_total_distinto_de_todas_las_ramas(self):
        self._no_calcula(fuente_sintetica(MONTOS, {"Total sector 31-33": "99.000"}), "no cuadran")

    def test_rama_sin_dato(self):
        self._no_calcula(fuente_sintetica(MONTOS, {"3162 Rama sintética 3162": "ND"}), "no tienen dato")

    def test_rama_sin_su_subsector(self):
        f = fuente_sintetica(MONTOS)
        f["tabla"]["series"] = [s for s in f["tabla"]["series"] if s["nombre"] != "Total subsector 316"]
        self._no_calcula(f, "sin el total de su subsector")

    def test_rama_fuera_de_su_ruta(self):
        f = fuente_sintetica(MONTOS)
        s = next(x for x in f["tabla"]["series"] if x["nombre"].startswith("3162"))
        s["encabezado"] = s["encabezado"].replace("316 Curtido", "311 Industria")
        self._no_calcula(f, "no cuelgan de su subsector")

    def test_unidades_distintas(self):
        f = fuente_sintetica(MONTOS)
        f["tabla"]["series"][-1]["unidad"] = "Millones de pesos a precios de 2018"
        self._no_calcula(f, "misma unidad")

    def test_dos_totales(self):
        f = fuente_sintetica(MONTOS)
        f["tabla"]["series"][1] = dict(f["tabla"]["series"][1], nombre="Total sector 31-33")
        self._no_calcula(f, "se esperaba una serie")

    def test_resto_de_las_ramas(self):
        r = ss.ranking_ramas(fuente_sintetica(MONTOS))
        resto = ss.resto_de_las_ramas(r["ranking"], 2, r["total"]["monto"])
        self.assertEqual((resto["participacion_1d"], resto["numero_ramas"]), (20.0, 2))
        self.assertIsNone(ss.resto_de_las_ramas(r["ranking"], 4, r["total"]["monto"]))

    def test_pie_con_total_y_resto(self):
        # 8 dic 2026: el total (nombre de la ruta del Banco, 100.0) y «Resto de las ramas».
        tabla, *_ = ss.hoja_ranking(fuente_sintetica(MONTOS), "3112", "", "x.iqy")
        self.assertEqual(len(tabla["filas"]), 4, "las ramas siguen completas")
        self.assertEqual(tabla["pie"], [["", "31-33", "Industrias manufactureras", 100.0, 100.0, ""],
                                        ["", "", ss.RESTO, 20.0, 20.0, ""]])
        self.assertIn("de los lugares 3 a 4", tabla["nota"])

    def test_sin_resto_si_la_industria_es_la_ultima(self):
        tabla, *_ = ss.hoja_ranking(fuente_sintetica(MONTOS), "3162", "", "x.iqy")
        self.assertEqual([f[2] for f in tabla["pie"]], ["Industrias manufactureras"])
        self.assertIn("la industria es la última rama", tabla["nota"])

    def test_nombre_de_rama_con_guion(self):
        # El Banco nombra «3327 - Maquinado de piezas y fabricación de tornillos».
        _t, _s, ramas, _o = ss.clasificar_columnas([serie("3327 - Maquinado sintético", "332 X", 3)])
        self.assertEqual((ramas[0]["codigo"], ramas[0]["concepto"]), ("3327", "Maquinado sintético"))


class RasgosNoAplica(unittest.TestCase):
    def test_rasgos(self):
        self.assertEqual(ss.motivo_no_aplica("3162", ""), "")
        self.assertEqual(ss.motivo_no_aplica(None, "motivo 9.42"), "motivo 9.42")
        self.assertIn("no es una de ellas", ss.motivo_no_aplica("722", ""))
        self.assertIn("no es una de ellas", ss.motivo_no_aplica("23", ""))
        self.assertIn("clase 312120", ss.motivo_no_aplica("312120", ""))
        self.assertIn("9.49", ss.motivo_no_aplica("312120", ""))
        self.assertIn("subsector 315", ss.motivo_no_aplica("315", ""))

    def test_rama_que_no_esta_en_la_consulta(self):
        tabla, oraciones, _fila, _av, motivo = ss.hoja_ranking(fuente_sintetica(MONTOS), "3399", "", "x.iqy")
        self.assertIsNone(tabla)
        self.assertIn("3399 no está entre las 4 ramas", motivo)
        self.assertTrue(all(o["valor"] is None for o in oraciones))


class CopiaReal(unittest.TestCase):
    """Copia CSV del 26 oct 2026 en datos/series/comunes/ (sin consultar al INEGI)."""

    @classmethod
    def setUpClass(cls):
        cls.calzado = ss.series_scnm("calzado", solo_copias=True)

    def test_calzado_como_la_maqueta(self):
        valores = {o["rotulo"]: o["valor"] for o in self.calzado["oraciones"]}
        self.assertEqual(valores, {ss.R_ANIO: "2024", ss.R_PARTICIPACION: 0.3, ss.R_LUGAR: 59,
                                   ss.R_RAMAS: 86})
        tabla = self.calzado["hojas"][ss.HOJA_S3]["tabla"]
        self.assertEqual(tabla["encabezados"], ["Lugar", "Código", "Rama", f"PIB 2024 ({UNIDAD})",
                                                "Participación %", "Industria"])
        self.assertEqual([f for f in tabla["filas"] if f[5] == "Sí"][0][:2], [59, "3162"])
        self.assertEqual(len(tabla["filas"]), 86)
        # Pie (8 dic 2026), como la tabla de la VF: el total y «Resto de las ramas» 4.3.
        self.assertEqual([f[1:3] + [f[4]] for f in tabla["pie"]],
                         [["31-33", "Industrias manufactureras", 100.0], ["", ss.RESTO, 4.3]])
        self.assertIn("las 27 ramas de los lugares 60 a 86", tabla["nota"])
        self.assertEqual(next(f[2] for f in tabla["filas"] if f[1] == "3327"),
                         "Maquinado de piezas y fabricación de tornillos")

    def test_comprobaciones_cuadran(self):
        notas = self.calzado["validacion"][0]["notas"]
        comprobaciones = [n for n in notas if n.startswith("Comprobación:")]
        self.assertEqual(len(comprobaciones), 1 + 21 + 1)       # total, 21 subsectores, redondeo

    def test_el_word_lee_el_libro(self):
        r = dict(self.calzado, clases=[], familias=["motores/series_scnm.py"])
        with tempfile.TemporaryDirectory() as tmp:
            ruta = es.escribir(r, Path(tmp) / "Series_calzado_Resultados.xlsx")
            wb = load_workbook(ruta, data_only=True)
            self.assertEqual(hoja_sin_datos(wb, ss.HOJA_S3), "")
            ws = wb[ss.HOJA_S3]
            self.assertEqual([c.value for c in ws[1]][:3], ["Lugar", "Código", "Rama"])
            # 86 ramas (filas 2 a 87), un renglón vacío, el pie (89 y 90) y la nota en la 92.
            self.assertTrue(all(c.value in (None, "") for c in ws[88]))
            self.assertEqual([ws.cell(89, 3).value, ws.cell(90, 3).value], ["Industrias manufactureras", ss.RESTO])
            self.assertTrue(str(ws.cell(92, 1).value).startswith("Valor agregado bruto"))
            campos, motivo = leer_oraciones_series(wb)
            self.assertEqual(motivo, "")
            self.assertEqual({k: campos[k][0] for k in (ss.R_ANIO, ss.R_PARTICIPACION, ss.R_LUGAR, ss.R_RAMAS)},
                             {ss.R_ANIO: "2024", ss.R_PARTICIPACION: 0.3, ss.R_LUGAR: 59, ss.R_RAMAS: 86})
            wb.close()

    def test_cada_industria_con_ranking_o_motivo(self):
        for clave in catalogo.CATALOGO:
            r = ss.series_scnm(clave, solo_copias=True)
            hoja = r["hojas"][ss.HOJA_S3]
            with self.subTest(industria=clave):
                if hoja["tabla"] is None:
                    self.assertTrue(hoja["motivo"])
                    self.assertTrue(all(o["valor"] is None for o in r["oraciones"]))
                else:
                    self.assertTrue(all(o["valor"] is not None for o in r["oraciones"]))
                    notas = [o["valor"] for o in r["oraciones"] if o["rotulo"] == ss.ROTULO_NOTA_S3]
                    if len(r["codigo_industria"] or "") == 4:
                        self.assertEqual(notas, [])       # una rama: se publica tal cual, sin nota
                    elif r["codigo_industria"]:
                        # notas de alcance (15 dic 2026): la rama completa que contiene a la industria
                        self.assertEqual(len(notas), 1)
                        self.assertIn("de la rama completa", notas[0])
                    else:
                        # sin rector, por subsectores (maqueta de Textil): la suma, con su nota
                        self.assertEqual(len(notas), 1)
                        self.assertIn("la suma de los subsectores", notas[0])

    def test_notas_de_alcance_del_ranking(self):
        """Regla C (una rama contiene a la clase o a las clases): lugar de la rama, con nota. Sin
        rector: por subsectores si la industria es una suma de subsectores manufactureros (maqueta de
        Textil, p. 7); si la maqueta arma la página de otra forma que no se reproduce, el motivo del
        catálogo (ranking_pendiente); varias ramas sin maqueta: sin datos."""
        cerveza = ss.series_scnm("cerveza", solo_copias=True)
        nota = [o["valor"] for o in cerveza["oraciones"] if o["rotulo"] == ss.ROTULO_NOTA_S3]
        self.assertEqual(nota, ["Nota: el SCNM no publica la clase 312120 en el valor agregado por rama; la cifra "
                                "y el lugar son de la rama completa 3121 Industria de las bebidas, que incluye "
                                "otras actividades."])
        for clave, texto in (("automotriz", "MaquetaAutomotriz25"), ("chocolate_y_confiteria", "MaquetaChocolate25"),
                             ("juguetes", "su suma no tiene un lugar")):
            with self.subTest(industria=clave):
                r = ss.series_scnm(clave, solo_copias=True)
                self.assertIsNone(r["hojas"][ss.HOJA_S3]["tabla"])
                self.assertIn(texto, r["hojas"][ss.HOJA_S3]["motivo"])

    def test_textil_por_subsectores_como_su_maqueta(self):
        """MaquetaTextil_y_Confecc26, p. 7: 1.8% del PIB de las manufacturas en 2024, lugar 15 entre los
        subsectores; la tabla trae los 21 subsectores y el renglón de la industria (22 renglones)."""
        r = ss.series_scnm("textil_y_confeccion", solo_copias=True)
        valores = {o["rotulo"]: o["valor"] for o in r["oraciones"]}
        self.assertEqual((valores[ss.R_ANIO], valores[ss.R_PARTICIPACION], valores[ss.R_LUGAR]), ("2024", 1.8, 15))
        self.assertEqual(valores[ss.R_NIVEL], ss.NIVEL_SUBSECTORES)
        self.assertEqual(valores[ss.ROTULO_NOTA_S3],
                         "Nota: la cifra es la suma de los subsectores 313 Fabricación de insumos textiles y acabado "
                         "de textiles, 314 Fabricación de productos textiles, excepto prendas de vestir y 315 "
                         "Fabricación de prendas de vestir.")
        tabla = r["hojas"][ss.HOJA_S3]["tabla"]
        self.assertEqual(tabla["encabezados"][2], "Subsector")
        self.assertEqual(len(tabla["filas"]), 22)
        industria = [f for f in tabla["filas"] if f[5] == "Sí"]
        self.assertEqual(len(industria), 1)
        self.assertEqual((industria[0][0], industria[0][1]), (15, ""))
        self.assertEqual({f[1] for f in tabla["filas"]} >= {"313", "314", "315"}, True)
        self.assertEqual([f[2] for f in tabla["pie"]], ["Industrias manufactureras"])   # sin «Resto»

    def test_sin_el_iqy_la_hoja_dice_que_falta(self):
        with tempfile.TemporaryDirectory() as tmp:
            r = ss.series_scnm("calzado", carpeta_comunes=tmp, solo_copias=True)
        self.assertIn(ss.PATRON_S3, r["archivos_faltantes"])
        self.assertIn("falta", r["hojas"][ss.HOJA_S3]["motivo"])


if __name__ == "__main__":
    unittest.main()
