# -*- coding: utf-8 -*-
"""Pruebas técnicas (unittest) de motores/series_pib.py (S1 y S2, 2 nov 2026, EQUIPO WORD).

No necesitan internet ni archivos de datos/: las tablas y los IQY se arman a mano con la
forma del núcleo (cifras inventadas, identificadas como sintéticas) en una carpeta temporal.
Comprueban las reglas escritas en el módulo y en el prompt 07: nombre SCIAN de los totales
del Banco, búsqueda exacta del código (sin sustituir por el nivel superior), recorte de los
trimestres iniciales sin dato, variación anual del último trimestre, participación a
precios corrientes con cuatro decimales en la hoja y un decimal en la oración (sin doble
redondeo), industrias no manufactureras o sin rector y archivos que faltan.

    python3 -m unittest pruebas.test_series_pib
"""
import sys
import tempfile
import unittest
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ / "motores"))
import series_inegi as nucleo  # noqa: E402
import series_pib as sp  # noqa: E402

RUTA_31 = "Prueba > Actividades secundarias > 31-33 Industrias manufactureras > Total sector 31-33"
RUTA_3162 = ("Prueba > Actividades secundarias > 31-33 Industrias manufactureras > 316 Curtido > "
             "3162 Fabricación de calzado")
RUTA_3121 = "Prueba > Actividades secundarias > 31-33 Industrias manufactureras > 312 Bebidas > 3121 Industria de las bebidas"
RUTA_23 = "Prueba > Actividades secundarias > 23 Construcción > Total sector 23"


def tabla_sintetica(rutas, filas, unidad="Millones de pesos a precios corrientes"):
    """Tabla con la forma de leer_tabla del núcleo. `rutas` = ruta de cada serie sin unidad;
    `filas` = [(periodo, marca, [valores...])]. Cifras inventadas para la prueba."""
    encabezados = ["Periodos", "Marca", "Área geográfica"] + [f"{r} ({unidad}) Trimestral /f1" for r in rutas]
    series = []
    for k, e in enumerate(encabezados[3:]):
        info = nucleo.describir_encabezado(e)
        info.update(columna=3 + k, vacias=0, no_disponibles=0)
        series.append(info)
    return {"encabezados": encabezados, "series": series,
            "filas": [[p, m, "00 Estados Unidos Mexicanos"] + list(v) for p, m, v in filas],
            "notas": ["Fuente: /f1 Producto Interno Bruto Trimestral (PIBT)"], "avisos": []}


def fuente_de(tabla, archivo="prueba.iqy"):
    return {"iqy": archivo, "direccion": "prueba", "estado": nucleo.ESTADO_COPIA_ANTERIOR, "descarga": None,
            "copia": None, "fecha_datos": "2026-11-02", "notas": [], "tabla": tabla, "avisos": []}


def oraciones(lista):
    return {o["rotulo"]: o for o in lista}


class NombresYCodigos(unittest.TestCase):
    def setUp(self):
        self.tabla = tabla_sintetica([RUTA_31, RUTA_3162, RUTA_3121, RUTA_23],
                                     [("2025/02", "", ["100", "1", "5", "50"])])

    def test_total_toma_el_nombre_scian_del_tramo_anterior(self):
        s = sp.buscar_codigo(self.tabla, "31-33")
        self.assertEqual(s["nombre"], "31-33 Industrias manufactureras")
        self.assertIn("Total sector 31-33", s["encabezado"])

    def test_total_de_sector_de_dos_digitos(self):
        self.assertEqual(sp.buscar_codigo(self.tabla, "23")["nombre"], "23 Construcción")

    def test_rama_exacta(self):
        self.assertEqual(sp.buscar_codigo(self.tabla, "3162")["nombre"], "3162 Fabricación de calzado")

    def test_clase_no_publicada_no_se_sustituye(self):
        self.assertIsNone(sp.buscar_codigo(self.tabla, "312120"))
        self.assertEqual(sp.nivel_que_contiene(self.tabla, "312120"), "3121 Industria de las bebidas")


class Recorte(unittest.TestCase):
    def test_quita_solo_los_trimestres_iniciales_sin_dato(self):
        t = tabla_sintetica([RUTA_3162], [("1980/01", "", [""]), ("1993/01", "", ["10"]),
                                          ("1993/02", "", [""]), ("1993/03", "", ["12"])])
        t = sp.desde_el_primer_dato(t)
        self.assertEqual([f[0] for f in t["filas"]], ["1993/01", "1993/02", "1993/03"])
        self.assertEqual(t["series"][0]["vacias"], 1)


class Participacion(unittest.TestCase):
    def test_cero_o_nd_no_se_divide(self):
        self.assertIsNone(sp.participacion("5", "0"))
        self.assertIsNone(sp.participacion("ND", "100"))
        self.assertIsNone(sp.participacion("5", ""))


class HojaPib(unittest.TestCase):
    def test_variacion_del_ultimo_trimestre(self):
        t = tabla_sintetica([RUTA_31, RUTA_3162], [("2025/02", "", ["900", "200"]), ("2026/01", "r1", ["950", "180"]),
                                                   ("2026/02", "r1", ["990", "190"])],
                            unidad="Millones de pesos a precios de 2018")
        tabla, ors, fila, _av, motivo = sp.hoja_pib(fuente_de(t), "3162", "", "prueba.iqy")
        o = oraciones(ors)
        self.assertEqual(motivo, "")
        self.assertEqual(o["Variación anual PIB, último trimestre"]["valor"], -5.0)
        self.assertEqual(o["Periodo PIB"]["valor"], "segundo trimestre de 2026")
        self.assertEqual(o["Unidad PIB"]["valor"], "Millones de pesos a precios de 2018")
        self.assertEqual(len(tabla["series"]), 1)
        self.assertEqual(fila["ultimo_periodo"], "2026/02 r1")

    def test_codigo_no_publicado_queda_vacio_con_el_nivel_que_lo_contiene(self):
        t = tabla_sintetica([RUTA_3121], [("2026/02", "", ["5"])])
        tabla, ors, _f, avisos, motivo = sp.hoja_pib(fuente_de(t), "312120", "", "prueba.iqy")
        self.assertIsNone(tabla)
        self.assertIn("3121 Industria de las bebidas", motivo)
        self.assertIn("9.49", motivo)
        self.assertTrue(all(o["valor"] is None for o in ors))
        self.assertTrue(avisos)

    def test_sin_rector_usa_el_motivo_del_catalogo(self):
        t = tabla_sintetica([RUTA_3162], [("2026/02", "", ["5"])])
        _t, ors, _f, _a, motivo = sp.hoja_pib(fuente_de(t), None, "sin rector (9.42)", "prueba.iqy")
        self.assertEqual(motivo, "sin rector (9.42)")
        self.assertIn("9.42", oraciones(ors)["Periodo PIB"]["origen"])


class HojaParticipacion(unittest.TestCase):
    def test_columna_con_cuatro_decimales_y_oracion_sin_doble_redondeo(self):
        # 0.2499996 %: con cuatro decimales es 0.2500 y, si se redondeara otra vez, daría 0.3;
        # la oración se calcula desde los valores publicados y da 0.2.
        t = tabla_sintetica([RUTA_31, RUTA_3162], [("1980/01", "", ["", ""]), ("2026/02", "r1", ["100", "0.2499996"])])
        tabla, ors, fila, _a, motivo = sp.hoja_participacion(fuente_de(t), "3162", "", "prueba.iqy")
        self.assertEqual(motivo, "")
        self.assertEqual([f[0] for f in tabla["filas"]], ["2026/02"])
        self.assertEqual(tabla["filas"][-1][5], "0.2500")
        self.assertEqual(tabla["series"][-1]["nombre"], "Participación de 3162 en 31-33 (%)")
        self.assertEqual(oraciones(ors)["Participación en manufacturas, último trimestre"]["valor"], 0.2)
        self.assertEqual(fila["codigos_recibidos"], ["31-33", "3162"])

    def test_no_manufacturera_no_aplica(self):
        t = tabla_sintetica([RUTA_31, RUTA_23], [("2026/02", "", ["100", "50"])])
        tabla, ors, _f, _a, motivo = sp.hoja_participacion(fuente_de(t), "23", "", "prueba.iqy")
        self.assertIsNone(tabla)
        self.assertIn("no es manufacturera", motivo)
        self.assertIsNone(oraciones(ors)["Participación en manufacturas, último trimestre"]["valor"])

    def test_sin_dato_en_el_ultimo_trimestre_no_se_corre(self):
        t = tabla_sintetica([RUTA_31, RUTA_3162], [("2026/01", "", ["100", "1"]), ("2026/02", "", ["100", ""])])
        _t, ors, _f, _a, _m = sp.hoja_participacion(fuente_de(t), "3162", "", "prueba.iqy")
        o = oraciones(ors)["Participación en manufacturas, último trimestre"]
        self.assertIsNone(o["valor"])
        self.assertIn("2026/02", o["origen"])


class SeriesPib(unittest.TestCase):
    def test_sin_iqy_las_hojas_quedan_vacias_y_se_piden_los_archivos(self):
        with tempfile.TemporaryDirectory() as tmp:
            r = sp.series_pib("calzado", carpeta_comunes=tmp, solo_copias=True)
        self.assertEqual(r["archivos_faltantes"], [sp.PATRON_PIB_CONSTANTES, sp.PATRON_PIB_CORRIENTES])
        self.assertTrue(all(h["tabla"] is None for h in r["hojas"].values()))
        self.assertTrue(all(o["valor"] is None for o in r["oraciones"]))
        self.assertEqual(len(r["validacion"]), 2)

    def test_lee_las_copias_de_los_iqy_comunes(self):
        filas = [("2025/02", "", ["900", "200"]), ("2026/02", "r1", ["990", "190"])]
        with tempfile.TemporaryDirectory() as tmp:
            for nombre, unidad in (("S1_S2_pib_trimestral_nacional_prueba", "Millones de pesos a precios de 2018"),
                                   ("S2_pib_trimestral_corrientes_prueba", "Millones de pesos a precios corrientes")):
                iqy = Path(tmp) / f"{nombre}.iqy"
                iqy.write_text("https://www.inegi.org.mx/app/indicadores/exportacion.aspx\ncveser=1,2&aamin=1993",
                               encoding="utf-8")
                nucleo.guardar_copia(tabla_sintetica([RUTA_31, RUTA_3162], filas, unidad), iqy, "2026-11-02")
            r = sp.series_pib("calzado", carpeta_comunes=tmp, solo_copias=True)
        o = oraciones(r["oraciones"])
        self.assertEqual(r["archivos_faltantes"], [])
        self.assertEqual(o["Variación anual PIB, último trimestre"]["valor"], -5.0)
        self.assertEqual(o["Participación en manufacturas, último trimestre"]["valor"], 19.2)
        self.assertEqual(o["Unidad PIB"]["valor"], "Millones de pesos a precios de 2018")
        self.assertEqual(r["hojas"][sp.HOJA_S2]["tabla"]["filas"][-1][5], "19.1919")


if __name__ == "__main__":
    unittest.main()
