# -*- coding: utf-8 -*-
"""Pruebas de S7 (puestos de trabajo) y S8 (remuneración media mensual a pesos de 2018) de
motores/series_scnm.py (páginas 75 y 90 de la maqueta VF de Calzado; prompt 07, S7 y S8).

1. Con tablas SINTÉTICAS en memoria (cifras inventadas, con la forma de la tabla del núcleo
   series_inegi.py): total = dependientes + no dependientes, participación de los no
   dependientes y variación anual; un «ND» queda vacío y nunca 0, y deja vacío el total de ese
   año; si el año de corte no trae dato, las cifras de Oraciones van vacías con su motivo y no
   se corre el año; año de corte fijado; la deflactación de S8 con el INPC promedio de 12 meses
   y el año con INPC incompleto; los rasgos por los que no hay S7 ni S8 (clase, clases sin
   rector, varias unidades sin rector, unidad que no trae la consulta, con su desglose).
2. Con las copias CSV REALES del 9 dic 2026 de datos/series/comunes/ (sin consultar al INEGI):
   - Calzado contra la maqueta VF (pp. 75 y 90; pruebas/vf_calzado_s7_s8.csv): 2003 a 2023
     iguales; en los dos años con diferencia registrada el 25 oct (S7 2021, S8 2011) se
     acepta la lectura de la VF o la registrada;
   - 2024 revisado por el INEGI: S8 de Calzado con el dato original de la VF (124,286 → 7,650.18)
     y con el vigente (124,546 → 7,666.19); Cemento 2024 = 19,949.96; Hule S7 2022 = 70,270 y
     2025 = 66,854; INPC promedio de 2024 / 100 = 1.3538458333;
   - cada cifra publicada de Calzado, Cemento y Hule es igual a la de su .xls de control del
     Banco (pruebas/control_s7_s8_bie_2026-12-09.csv, con el nombre y el SHA-256 del .xls);
   - el libro que escribe motores/excel_series.py trae las dos hojas y los seis rótulos que
     lee el Word (word/series.py, sin cambiarlo);
   - cada industria del catálogo sale con datos o con su motivo; Lavanderías (una sola unidad,
     8122): S8 completo y S7 con 2022 a 2025 vacíos por los no dependientes en ND.

No consulta al INEGI ni escribe en datos/ (el libro va a una carpeta temporal).

Desde la raíz del proyecto:
    python -m unittest pruebas.test_series_puestos
"""
import csv
import sys
import tempfile
import unittest
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ))
sys.path.insert(0, str(RAIZ / "motores"))
import catalogo_industrias as catalogo  # noqa: E402
import excel_series as es  # noqa: E402
import series_inegi as nucleo  # noqa: E402
import series_mensuales as sm  # noqa: E402
import series_scnm as ss  # noqa: E402
from openpyxl import load_workbook  # noqa: E402
from word.series import hoja_sin_datos, leer_oraciones_series  # noqa: E402

SEP = nucleo.SEPARADOR_RUTA
UNIDADES = "Número de unidades"
PESOS = "Pesos por puesto"
ROTULOS_S7 = (ss.R_ANIO_PUESTOS, ss.R_PUESTOS, ss.R_VARIACION_PUESTOS)
ROTULOS_S8 = (ss.R_ANIO_REMUNERACION, ss.R_REMUNERACION, ss.R_VARIACION_REMUNERACION)
CALZADO = {"codigos": [{"codigo": "3162", "rol": "rector"}]}


# ------------------------------------------------------------------- tablas sintéticas
def serie(concepto, nombre, columna, unidad=UNIDADES):
    return {"nombre": nombre, "unidad": unidad, "frecuencia": "Anual", "llamadas": [], "columna": columna,
            "encabezado": (f"Cuentas nacionales{SEP}Insumos de mano de obra{SEP}{concepto}{SEP}31-33 Industrias "
                           f"manufactureras{SEP}316 Curtido{SEP}{nombre} ({unidad}) Anual /a /f1 /p1")}


def fuente(series, filas):
    """Fuente con la forma del núcleo; filas = [[año, marca, valor de cada serie…]]. SINTÉTICA."""
    return {"iqy": "S7_prueba.iqy", "avisos": [], "notas": [], "estado": "sintético",
            "tabla": {"encabezados": ["Periodos", "Marca", "Área geográfica"] + [s["encabezado"] for s in series],
                      "series": series, "filas": [[a, m, "00 Nacional"] + list(v) for a, m, *v in filas],
                      "notas": [], "avisos": []}}


def fuente_puestos(filas):
    """3162 dependientes y no dependientes, cifras inventadas."""
    return fuente([serie(ss.CONCEPTO_DEPENDIENTES, "3162 Rama sintética", 3),
                   serie(ss.CONCEPTO_NO_DEPENDIENTES, "3162 Rama sintética", 4)], filas)


def fuente_inpc(meses):
    """INPC general sintético: {año: valor de los 12 meses} (o una lista con menos meses)."""
    filas = []
    for anio, valor in meses.items():
        valores = valor if isinstance(valor, list) else [valor] * 12
        filas += [[f"{anio}/{m:02d}", "", "Nacional", v] for m, v in enumerate(valores, 1)]
    general = {"nombre": sm.NOMBRE_INPC_GENERAL, "unidad": "Índice base segunda quincena de julio 2018 = 100",
               "frecuencia": "Mensual", "llamadas": [], "columna": 3, "encabezado": "INPC > Índice general"}
    return {"iqy": "S9_prueba.iqy", "copia": "S9_prueba_2026-12-09.csv", "fecha_datos": "2026-12-09",
            "tabla": {"series": [general], "filas": filas, "notas": [], "avisos": []}}


def oraciones(lista):
    return {o["rotulo"]: o for o in lista}


def puestos(fuente_, anio_corte=None, entrada=CALZADO, industria="3162", desglose=()):
    return ss.hoja_puestos(fuente_, entrada, industria, list(desglose), "", "S7_prueba.iqy", anio_corte)


class PuestosSintetico(unittest.TestCase):
    def test_total_participacion_y_variacion(self):
        tabla, ors, fila, _avisos, motivo = puestos(fuente_puestos([["2023", "", "900", "100"],
                                                                     ["2024", "p1", "990", "110"]]))
        self.assertEqual(motivo, "")
        ultima = tabla["filas"][-1]
        self.assertEqual(Decimal(ultima[5]), Decimal(1100))
        self.assertEqual(ultima[6], "10.0")                  # 110 / 1100 × 100
        self.assertEqual(ultima[7], "10.0")                  # 1100 / 1000 − 1
        o = oraciones(ors)
        self.assertEqual(o[ss.R_ANIO_PUESTOS]["valor"], "2024")
        self.assertEqual(o[ss.R_PUESTOS]["valor"], 1100.0)
        self.assertEqual(o[ss.R_VARIACION_PUESTOS]["valor"], 10.0)
        self.assertIn("p1", o[ss.R_ANIO_PUESTOS]["origen"])
        self.assertIn("S-11", o[ss.R_ANIO_PUESTOS]["origen"])
        self.assertTrue(tabla["series"][2]["nombre"].startswith(ss.ENCABEZADO_TOTAL_PUESTOS))

    def test_nd_queda_vacio_nunca_cero(self):
        tabla, ors, fila, avisos, _m = puestos(fuente_puestos([["2022", "", "900", "100"],
                                                                ["2023", "", "950", "ND"],
                                                                ["2024", "", "990", "110"]]))
        nd = tabla["filas"][1]
        self.assertEqual(nd[4], "ND")                       # el texto del INEGI se conserva
        self.assertEqual((nd[5], nd[6]), ("", ""))          # sin total ni participación
        self.assertEqual(es.a_celda(nd[4]), None)           # en el Excel, celda vacía, no 0
        self.assertEqual(tabla["filas"][2][7], "")          # 2024 contra un 2023 vacío: sin variación
        self.assertTrue(any("no dependientes en 2023" in n for n in fila["notas"]))
        self.assertTrue(any("2023" in a for a in avisos))

    def test_anio_de_corte_sin_dato_no_se_corre(self):
        _t, ors, _f, _a, motivo = puestos(fuente_puestos([["2023", "", "900", "100"],
                                                           ["2024", "p1", "990", "ND"]]))
        self.assertEqual(motivo, "")
        o = oraciones(ors)
        self.assertEqual(o[ss.R_ANIO_PUESTOS]["valor"], "2024")
        self.assertIsNone(o[ss.R_PUESTOS]["valor"])
        self.assertIsNone(o[ss.R_VARIACION_PUESTOS]["valor"])
        self.assertIn("no dependientes en ND", o[ss.R_PUESTOS]["origen"])

    def test_anio_de_corte_fijado(self):
        filas = [["2023", "", "900", "100"], ["2024", "", "990", "110"], ["2025", "p1", "1000", "100"]]
        tabla, ors, _f, _a, _m = puestos(fuente_puestos(filas), anio_corte="2024")
        self.assertEqual(tabla["filas"][-1][0], "2024")
        self.assertEqual(oraciones(ors)[ss.R_PUESTOS]["valor"], 1100.0)
        tabla, ors, _f, _a, motivo = puestos(fuente_puestos(filas), anio_corte="2030")
        self.assertIsNone(tabla)
        self.assertIn("ANIO_CORTE_SCNM", motivo)

    def test_sin_una_de_las_dos_series_no_se_arma_el_total(self):
        f = fuente([serie(ss.CONCEPTO_DEPENDIENTES, "3162 Rama sintética", 3)], [["2024", "", "990"]])
        tabla, ors, _f, _a, motivo = puestos(f)
        self.assertIsNone(tabla)
        self.assertIn("no dependientes", motivo)
        self.assertTrue(all(o["valor"] is None for o in ors))

    def test_no_confunde_rama_con_su_subsector(self):
        # 3152 y «Total subsector 315» con el mismo valor (como los no dependientes de 2025, 2,168):
        # el código es exacto y cada uno es su propia serie.
        f = fuente([serie(ss.CONCEPTO_DEPENDIENTES, "Total subsector 315", 3),
                    serie(ss.CONCEPTO_NO_DEPENDIENTES, "Total subsector 315", 4),
                    serie(ss.CONCEPTO_DEPENDIENTES, "3152 Confección", 5),
                    serie(ss.CONCEPTO_NO_DEPENDIENTES, "3152 Confección", 6)],
                   [["2025", "p1", "249815", "2168", "221314", "2168"]])
        for s in f["tabla"]["series"][:2]:
            s["encabezado"] = s["encabezado"].replace("316 Curtido", "315 Prendas")
        self.assertEqual(len(ss.series_de(f["tabla"], "3152", ss.CONCEPTO_NO_DEPENDIENTES)), 1)
        self.assertEqual(len(ss.series_de(f["tabla"], "315", ss.CONCEPTO_NO_DEPENDIENTES)), 1)
        tabla, _o, _f, _a, _m = puestos(f, industria="3152")
        self.assertEqual(Decimal(tabla["filas"][-1][5]), Decimal(221314 + 2168))


class RemuneracionesSintetico(unittest.TestCase):
    def fuente_rem(self, filas):
        return fuente([serie(ss.CONCEPTO_REMUNERACION, "3162 Rama sintética", 3, PESOS)], filas)

    def test_deflactacion_con_el_promedio_de_12_meses(self):
        inpc = fuente_inpc({"2023": "120", "2024": [str(130 + k) for k in range(12)]})   # promedio 135.5
        tabla, ors, fila, _a, motivo = ss.hoja_remuneraciones(
            self.fuente_rem([["2023", "", "144000"], ["2024", "p1", "162600"]]), inpc, "S9_prueba.iqy", CALZADO,
            "3162", [], "", "S8_prueba.iqy", None)
        self.assertEqual(motivo, "")
        esperado = (Decimal(162600) / 12 / (Decimal("135.5") / 100)).quantize(Decimal("0.01"), ROUND_HALF_UP)
        self.assertEqual(tabla["filas"][-1][5], f"{esperado}")
        self.assertEqual(tabla["filas"][-1][4], "135.500000")          # columna de control
        o = oraciones(ors)
        self.assertEqual(o[ss.R_REMUNERACION]["valor"], float(esperado.quantize(Decimal(1), ROUND_HALF_UP)))
        anterior = Decimal("10000.00")                                    # 144000 / 12 / 1.20
        self.assertEqual(o[ss.R_VARIACION_REMUNERACION]["valor"],
                         float(((esperado / anterior - 1) * 100).quantize(Decimal("0.1"), ROUND_HALF_UP)))
        self.assertTrue(any("S9_INPC" in n for n in fila["notas"]))

    def test_inpc_incompleto_deja_el_anio_vacio(self):
        inpc = fuente_inpc({"2023": "120", "2024": ["130"] * 9})
        tabla, ors, _f, avisos, _m = ss.hoja_remuneraciones(
            self.fuente_rem([["2023", "", "144000"], ["2024", "p1", "162600"]]), inpc, "S9_prueba.iqy", CALZADO,
            "3162", [], "", "S8_prueba.iqy", None)
        self.assertEqual(tabla["filas"][-1][5], "")
        self.assertIsNone(oraciones(ors)[ss.R_REMUNERACION]["valor"])
        self.assertIn("12 meses", oraciones(ors)[ss.R_REMUNERACION]["origen"])
        self.assertTrue(any("9 meses" in a for a in avisos))

    def test_sin_inpc_no_se_deflacta(self):
        tabla, ors, _f, _a, motivo = ss.hoja_remuneraciones(
            self.fuente_rem([["2024", "", "162600"]]), None, "S9_inpc_*.iqy", CALZADO, "3162", [], "",
            "S8_prueba.iqy", None)
        self.assertIsNone(tabla)
        self.assertIn("INPC", motivo)


class Rasgos(unittest.TestCase):
    def test_motivos_por_rasgo(self):
        clase = {"codigos": [{"codigo": "312120", "rol": None}]}
        self.assertIn("la clase 312120", ss.motivo_por_rasgo_s7_s8(clase, "312120", ""))
        clases = {"codigos": [{"codigo": "311350"}, {"codigo": "311340"}]}
        self.assertIn("son clases", ss.motivo_por_rasgo_s7_s8(clases, None, "9.42"))
        ramas = {"codigos": [{"codigo": "3361"}, {"codigo": "3362"}]}
        self.assertEqual(ss.motivo_por_rasgo_s7_s8(ramas, None, "motivo 9.42"), "motivo 9.42")
        self.assertEqual(ss.motivo_por_rasgo_s7_s8(CALZADO, "3162", ""), "")
        self.assertEqual(ss.motivo_por_rasgo_s7_s8({"codigos": [{"codigo": "23"}]}, "23", ""), "")

    def test_unidad_ausente_dice_que_pasa_con_su_desglose(self):
        f = fuente([serie(ss.CONCEPTO_DEPENDIENTES, "4841 General", 3), serie(ss.CONCEPTO_NO_DEPENDIENTES, "4841 General", 4),
                    serie(ss.CONCEPTO_DEPENDIENTES, "4842 Especializado", 5),
                    serie(ss.CONCEPTO_NO_DEPENDIENTES, "4842 Especializado", 6)],
                   [["2025", "p1", "100", "10", "ND", "ND"]])
        tabla, ors, _f, _a, motivo = puestos(f, industria="484", desglose=["4841", "4842"],
                                             entrada={"codigos": [{"codigo": "484", "rol": "rector"}]})
        self.assertIsNone(tabla)
        self.assertIn("no trae la unidad 484", motivo)
        self.assertIn("(ND) en 2025: 4842", motivo)
        self.assertIn("tampoco se puede armar", motivo)


# ------------------------------------------------------------------- copias reales
def leer_csv(nombre):
    with open(RAIZ / "pruebas" / nombre, newline="", encoding="utf-8-sig") as f:
        return list(csv.DictReader(f))


class CopiasReales(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.r = {k: ss.series_puestos_remuneraciones(k, solo_copias=True) for k in catalogo.CATALOGO}

    def columna(self, clave, hoja, k):
        return {f[0]: f[k] for f in self.r[clave]["hojas"][hoja]["tabla"]["filas"]}

    def test_calzado_como_la_maqueta_vf(self):
        totales = self.columna("calzado", ss.HOJA_S7, 5)
        reales = self.columna("calzado", ss.HOJA_S8, 5)
        for fila in leer_csv("vf_calzado_s7_s8.csv"):
            anio = fila["Año"]
            if not "2003" <= anio <= "2023":
                continue
            programa = (int(Decimal(totales[anio])) if fila["Página"] == "75"
                        else int(Decimal(reales[anio]).quantize(Decimal(1), ROUND_HALF_UP)))
            vf = int(fila["Valor en la VF"])
            if fila["Diferencia registrada antes"]:
                # S7 2021 y S8 2011: se acepta la lectura de la VF o la registrada el 25 oct.
                registrada = int(fila["Diferencia registrada antes"].split("diría ")[1].replace(",", ""))
                self.assertIn(programa, (vf, registrada), f"p. {fila['Página']}, {anio}")
            else:
                self.assertEqual(programa, vf, f"p. {fila['Página']}, {anio}")

    def test_2024_revisado_y_controles(self):
        reales = self.columna("calzado", ss.HOJA_S8, 5)
        self.assertEqual(reales["2024"], "7666.19")                           # dato vigente, 124,546
        inpc = sm.valores_por_periodo(*self._inpc())
        promedio = ss.inpc_promedio_anual(inpc, "2024")
        self.assertEqual((promedio / 100).quantize(Decimal("0.0000000001")), Decimal("1.3538458333"))
        original, _a = sm.deflactar({"2024": f"{Decimal(124286) / 12:f}"}, inpc, anual=True)   # dato de la VF
        self.assertEqual(original["2024"], 7650.18)
        self.assertEqual(self.columna("cemento", ss.HOJA_S8, 5)["2024"], "19949.96")
        hule = self.columna("hule", ss.HOJA_S7, 5)
        self.assertEqual((int(Decimal(hule["2022"])), int(Decimal(hule["2025"]))), (70270, 66854))
        o = oraciones(self.r["hule"]["oraciones"])
        self.assertEqual((o[ss.R_ANIO_PUESTOS]["valor"], o[ss.R_PUESTOS]["valor"]), ("2025", 66854.0))

    def _inpc(self):
        ruta = sm.ultimo_archivo(sm.PATRON_INPC, sm.COMUNES)
        tabla = sm._fuente_precios(ruta, None, True)["tabla"]
        general = sm.buscar_serie(tabla, nombre=sm.NOMBRE_INPC_GENERAL)
        return tabla, general["columna"]

    def test_igual_a_los_xls_de_control(self):
        claves = {"3162": "calzado", "3262": "hule", "3273": "cemento"}
        columnas = {("S7", "dependientes"): (ss.HOJA_S7, 3), ("S7", "no dependientes"): (ss.HOJA_S7, 4),
                    ("S8", "remuneración media"): (ss.HOJA_S8, 3)}
        filas = leer_csv("control_s7_s8_bie_2026-12-09.csv")
        self.assertEqual(len(filas), 207)
        for c in filas:
            hoja, k = columnas[(c["Hoja"], c["Concepto"])]
            tabla = self.r[claves[c["Código"]]]["hojas"][hoja]["tabla"]
            fila = next(f for f in tabla["filas"] if f[0] == c["Año"])
            self.assertEqual(Decimal(fila[k]), Decimal(c["Valor publicado"]), f"{c['Código']} {c['Concepto']} {c['Año']}")
            self.assertEqual(fila[1], c["Marca"])

    def test_el_word_lee_el_libro(self):
        r = dict(self.r["calzado"], clases=[])
        with tempfile.TemporaryDirectory() as tmp:
            ruta = es.escribir(r, Path(tmp) / "Series_prueba.xlsx")
            wb = load_workbook(ruta, read_only=True, data_only=True)
            try:
                self.assertEqual(hoja_sin_datos(wb, ss.HOJA_S7), "")
                self.assertEqual(hoja_sin_datos(wb, ss.HOJA_S8), "")
                encabezados = [c for c in next(wb[ss.HOJA_S7].iter_rows(values_only=True))]
                self.assertTrue(any(str(e).startswith(ss.ENCABEZADO_TOTAL_PUESTOS) for e in encabezados))
                leidas, motivo = leer_oraciones_series(wb)
            finally:
                wb.close()
        self.assertEqual(motivo, "")
        valores = {r: leidas[r][0] for r in ROTULOS_S7 + ROTULOS_S8}
        self.assertEqual(valores[ss.R_ANIO_PUESTOS], "2025")
        self.assertEqual(valores[ss.R_PUESTOS], 96995)
        self.assertEqual(valores[ss.R_VARIACION_PUESTOS], -5.3)
        self.assertEqual(valores[ss.R_REMUNERACION], 7811)
        self.assertEqual(valores[ss.R_VARIACION_REMUNERACION], 1.9)

    def test_cada_industria_con_datos_o_motivo(self):
        con_datos = {k for k, r in self.r.items() if r["hojas"][ss.HOJA_S8]["tabla"] is not None}
        self.assertEqual(con_datos, {"calzado", "cemento", "hule", "farmaceutica", "grafica", "construccion",
                                     "lavanderias"})
        for k, r in self.r.items():
            for hoja in (ss.HOJA_S7, ss.HOJA_S8):
                d = r["hojas"][hoja]
                self.assertTrue(d["tabla"] is not None or d["motivo"], f"{k} {hoja} sin datos ni motivo")

    def test_lavanderias_s8_completo_y_s7_con_nd(self):
        s7 = self.columna("lavanderias", ss.HOJA_S7, 5)
        self.assertTrue(all(s7[a] == "" for a in ("2022", "2023", "2024", "2025")))
        self.assertTrue(all(s7[a] for a in s7 if a < "2022"))
        o = oraciones(self.r["lavanderias"]["oraciones"])
        self.assertIsNone(o[ss.R_PUESTOS]["valor"])
        self.assertIn("no dependientes en ND", o[ss.R_PUESTOS]["origen"])
        s8 = self.columna("lavanderias", ss.HOJA_S8, 5)
        self.assertTrue(all(s8.values()))
        self.assertIsNotNone(o[ss.R_REMUNERACION]["valor"])


if __name__ == "__main__":
    unittest.main()
