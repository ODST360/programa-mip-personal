# -*- coding: utf-8 -*-
"""Pruebas técnicas (unittest) de motores/series_mensuales.py (W-B, 30 oct 2026, EQUIPO WORD).

No necesitan internet ni archivos de datos/: las tablas se arman a mano con la forma del
núcleo (cifras inventadas, identificadas como sintéticas). Comprueban las reglas escritas en
el prompt 07: variación anual del último periodo (mitad hacia arriba, sin correr el periodo
cuando falta el dato), deflactación mensual y anual con el INPC en su base original, el
nombre del periodo en la oración, qué código es "la industria" según el catálogo, cómo se
lee el campo `inpc` del catálogo (ausente, None, uno o varios) y el recorte de una tabla.
Desde el 2 nov 2026, los tres hallazgos de Alejandro: B1 (solo una serie que la fuente no
publica lleva "No se publica"; sin dato en el periodo queda vacío), B2 (sin tabla, todos los
rótulos llevan el motivo real) y B3 (el archivo más reciente por fecha, con aviso si hay varios).

    python3 -m unittest pruebas.test_series_mensuales
"""
import os
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ / "motores"))
import series_mensuales as sm  # noqa: E402


def tabla_sintetica(nombres, filas):
    """Tabla con la forma del núcleo: Periodos, Marca, Área geográfica y una columna por
    serie. `filas` = [(periodo, marca, [valores...])]. Cifras inventadas para la prueba."""
    series = [{"nombre": n, "unidad": "Índice base 2018 = 100", "frecuencia": "Mensual",
               "llamadas": [], "encabezado": f"Prueba > {n} (Índice base 2018 = 100) Mensual",
               "columna": 3 + k, "vacias": 0, "no_disponibles": 0} for k, n in enumerate(nombres)]
    return {"encabezados": ["Periodos", "Marca", "Área geográfica"] + [s["encabezado"] for s in series],
            "series": series,
            "filas": [[p, m, ""] + list(v) for p, m, v in filas],
            "notas": [], "avisos": []}


class VariacionAnual(unittest.TestCase):
    def test_variacion_un_decimal_mitad_hacia_arriba(self):
        valores = {"2025/08": "100", "2026/08": "104.05"}
        self.assertEqual(sm.variacion_anual(valores, "2026/08"), (4.1, ""))

    def test_variacion_negativa(self):
        valores = {"2025/08": "200", "2026/08": "190"}
        self.assertEqual(sm.variacion_anual(valores, "2026/08"), (-5.0, ""))

    def test_sin_dato_en_el_ultimo_periodo_no_se_corre(self):
        valores = {"2025/08": "100", "2026/08": ""}
        valor, motivo = sm.variacion_anual(valores, "2026/08")
        self.assertIsNone(valor)
        self.assertIn("sin dato publicado en 2026/08", motivo)

    def test_sin_dato_del_anio_anterior(self):
        valor, motivo = sm.variacion_anual({"2026/08": "100"}, "2026/08")
        self.assertIsNone(valor)
        self.assertIn("2025/08", motivo)

    def test_denominador_cero(self):
        valor, motivo = sm.variacion_anual({"2025/08": "0", "2026/08": "5"}, "2026/08")
        self.assertIsNone(valor)
        self.assertIn("cero", motivo)

    def test_nd_no_es_cero(self):
        valor, motivo = sm.variacion_anual({"2025/08": "ND", "2026/08": "5"}, "2026/08")
        self.assertIsNone(valor)

    def test_anual_y_trimestral(self):
        self.assertEqual(sm.variacion_anual({"2024": "50", "2025": "55"}, "2025"), (10.0, ""))
        self.assertEqual(sm.variacion_anual({"2025/02": "80", "2026/02": "88"}, "2026/02"), (10.0, ""))


class Deflactacion(unittest.TestCase):
    def test_mensual_inpc_del_mes(self):
        salida, avisos = sm.deflactar({"2026/01": "1200"}, {"2026/01": "150"})
        self.assertEqual(salida, {"2026/01": 800.0})
        self.assertEqual(avisos, [])

    def test_anual_promedio_de_doce_meses(self):
        inpc = {f"2025/{m:02d}": str(100 + m) for m in range(1, 13)}   # promedio 106.5
        salida, avisos = sm.deflactar({"2025": "1065"}, inpc, anual=True)
        self.assertEqual(salida, {"2025": 1000.0})
        self.assertEqual(avisos, [])

    def test_anual_con_menos_de_doce_meses_queda_fuera(self):
        inpc = {f"2026/{m:02d}": "120" for m in range(1, 10)}
        salida, avisos = sm.deflactar({"2026": "1200"}, inpc, anual=True)
        self.assertEqual(salida, {})
        self.assertTrue(any("9 meses" in a for a in avisos))

    def test_sin_inpc_del_periodo(self):
        salida, avisos = sm.deflactar({"2026/02": "1200"}, {"2026/01": "150"})
        self.assertEqual(salida, {})
        self.assertTrue(any("sin INPC" in a for a in avisos))


class Periodos(unittest.TestCase):
    def test_texto_del_periodo(self):
        self.assertEqual(sm.periodo_en_texto("2026/08", "Mensual"), "agosto de 2026")
        self.assertEqual(sm.periodo_en_texto("2026/02", "Trimestral"), "segundo trimestre de 2026")
        self.assertEqual(sm.periodo_en_texto("2025", "Anual"), "2025")
        self.assertEqual(sm.periodo_en_texto("raro", "Mensual"), "raro")

    def test_periodo_anterior(self):
        self.assertEqual(sm.periodo_anterior("2026/08"), "2025/08")
        self.assertEqual(sm.periodo_anterior("2025"), "2024")
        self.assertIsNone(sm.periodo_anterior("x"))


class Catalogo(unittest.TestCase):
    def test_rector(self):
        entrada = {"codigos": [{"codigo": "3162", "rol": "rector"}, {"codigo": "316211", "rol": "desglose"}]}
        self.assertEqual(sm.codigos_industria(entrada), ("3162", ["316211"], ""))

    def test_un_solo_codigo_sin_rector(self):
        entrada = {"codigos": [{"codigo": "312120"}]}
        self.assertEqual(sm.codigos_industria(entrada), ("312120", [], ""))

    def test_varios_sin_rector(self):
        entrada = {"codigos": [{"codigo": "3361"}, {"codigo": "3362"}]}
        industria, clases, motivo = sm.codigos_industria(entrada)
        self.assertIsNone(industria)
        self.assertEqual(clases, ["3361", "3362"])
        self.assertIn("9.42", motivo)

    def test_campo_inpc(self):
        lista, motivo = sm.genericos_inpc({"codigos": []})
        self.assertEqual(lista, [])
        self.assertIn("9.48", motivo)
        lista, motivo = sm.genericos_inpc({"inpc": None})
        self.assertEqual(lista, [])
        self.assertIn("no tiene genérico", motivo)
        lista, motivo = sm.genericos_inpc({"inpc": {"nombre": "38 Calzado", "tipo": "agrupación"}})
        self.assertEqual(lista, [{"nombre": "38 Calzado", "tipo": "agrupación"}])
        lista, motivo = sm.genericos_inpc({"inpc": [{"nombre": "29 Ropa"}, {"nombre": "30 Otra"}]})
        self.assertEqual([g["nombre"] for g in lista], ["29 Ropa", "30 Otra"])


class Tablas(unittest.TestCase):
    def setUp(self):
        self.tabla = tabla_sintetica(
            ["31-33 Industrias manufactureras", "3162 Fabricación de calzado", "Índice general"],
            [("2025/08", "", ["100", "80", "140"]), ("2026/08", "p1", ["104", "81.6", "144.9"])])

    def test_buscar_por_codigo_y_nombre(self):
        self.assertEqual(sm.buscar_serie(self.tabla, codigo="3162")["nombre"], "3162 Fabricación de calzado")
        self.assertEqual(sm.buscar_serie(self.tabla, nombre="indice general")["nombre"], "Índice general")
        self.assertIsNone(sm.buscar_serie(self.tabla, codigo="316219"))

    def test_recortar_renumera_columnas(self):
        s = sm.buscar_serie(self.tabla, codigo="3162")
        nueva = sm.recortar(self.tabla, [s])
        self.assertEqual(nueva["encabezados"][:3], ["Periodos", "Marca", "Área geográfica"])
        self.assertEqual(nueva["series"][0]["columna"], 3)
        self.assertEqual(nueva["filas"][-1], ["2026/08", "p1", "", "81.6"])
        self.assertEqual(len(self.tabla["series"]), 3)   # la original no se toca

    def test_ultimo_periodo_con_marca(self):
        self.assertEqual(sm.ultimo_periodo(self.tabla), ("2026/08", "p1"))
        v = sm.valores_por_periodo(self.tabla, 4)
        self.assertEqual(sm.variacion_anual(v, "2026/08"), (2.0, ""))


class UltimoArchivo(unittest.TestCase):
    """B3: el más reciente por fecha (nombre o modificación), no por orden alfabético."""

    def test_fecha_del_nombre_gana_al_orden_alfabetico(self):
        with tempfile.TemporaryDirectory() as d:
            for nombre in ("EMIM_indices_2007_2026-10-29.xlsx", "EMIM_indices_2018_2026-09-30.xlsx"):
                (Path(d) / nombre).write_text("sintético")
            avisos = []
            elegido = sm.ultimo_archivo("EMIM_indices_*.xlsx", d, avisos)
            self.assertEqual(elegido.name, "EMIM_indices_2007_2026-10-29.xlsx")
            self.assertEqual(len(avisos), 1)
            self.assertIn("EMIM_indices_2018_2026-09-30.xlsx", avisos[0])

    def test_sin_fecha_en_el_nombre_usa_la_modificacion(self):
        with tempfile.TemporaryDirectory() as d:
            viejo, nuevo = Path(d) / "S9_inpc_z.iqy", Path(d) / "S9_inpc_a.iqy"
            viejo.write_text("sintético")
            nuevo.write_text("sintético")
            os.utime(viejo, (1_700_000_000, 1_700_000_000))      # noviembre de 2023
            os.utime(nuevo, (1_760_000_000, 1_760_000_000))      # octubre de 2025
            self.assertEqual(sm.ultimo_archivo("S9_inpc_*.iqy", d, []).name, "S9_inpc_a.iqy")

    def test_un_solo_archivo_no_avisa(self):
        with tempfile.TemporaryDirectory() as d:
            (Path(d) / "S10_inpp_x.iqy").write_text("sintético")
            avisos = []
            self.assertEqual(sm.ultimo_archivo("S10_inpp_*.iqy", d, avisos).name, "S10_inpp_x.iqy")
            self.assertEqual(avisos, [])
            self.assertIsNone(sm.ultimo_archivo("S9_*.iqy", d, avisos))


def valores_por_rotulo(oraciones):
    return {o["rotulo"]: (o["valor"], o["origen"]) for o in oraciones}


class NoPublicadas(unittest.TestCase):
    """B1: "No se publica" solo cuando la fuente no trae la serie; sin dato queda vacío."""

    def setUp(self):
        # 316211 se publica pero no trae dato en el último mes; 316212 no viene en la fuente.
        self.tabla = tabla_sintetica(
            ["INPP con petróleo y con servicios", "3162 Fabricación de calzado",
             "316211 Fabricación de calzado con corte de piel y cuero"],
            [("2025/08", "", ["130", "120", "110"]), ("2026/08", "", ["133", "126", ""])])

    def test_inpp(self):
        _t, oraciones, _f, _a, motivo = sm.hoja_inpp({"avisos": [], "tabla": self.tabla}, "3162",
                                                     ["316211", "316212"], "", "prueba.iqy")
        v = valores_por_rotulo(oraciones)
        self.assertEqual(motivo, "")
        self.assertEqual(v["Variación anual INPP, industria"][0], 5.0)
        self.assertEqual(v["Variación anual INPP, clase 316212"][0], sm.NO_SE_PUBLICA)
        self.assertEqual(v["Índice INPP clase 316212"][0], sm.NO_SE_PUBLICA)
        self.assertIsNone(v["Variación anual INPP, clase 316211"][0])
        self.assertIn("sin dato publicado en 2026/08", v["Variación anual INPP, clase 316211"][1])

    def test_inpp_sin_rector_no_es_no_publicada(self):
        _t, oraciones, _f, _a, _m = sm.hoja_inpp({"avisos": [], "tabla": self.tabla}, None,
                                                 ["316211"], "sin rector (9.42)", "prueba.iqy")
        self.assertIsNone(valores_por_rotulo(oraciones)["Variación anual INPP, industria"][0])

    def test_emim(self):
        tabla = tabla_sintetica(["31-33 Industrias manufactureras", "3162 Fabricación de calzado"],
                                [("2025/08", "", ["100", "80"]), ("2026/08", "", ["104", "81.6"])])
        with mock.patch.object(sm.emim, "tabla_indice", return_value={"tabla": tabla, "avisos": []}):
            _t, oraciones, _f, _a = sm.hoja_emim(None, sm.INDICE_VOLUMEN, sm.HOJA_S4, "Variación anual volumen EMIM",
                                                 "Producción (página 5)", "3162", ["316212"], "", "prueba.xlsx")
        v = valores_por_rotulo(oraciones)
        self.assertEqual(v["Variación anual volumen EMIM, industria"][0], 2.0)
        self.assertEqual(v["Variación anual volumen EMIM, clase 316212"][0], sm.NO_SE_PUBLICA)

    def test_emim_usa_la_variacion_publicada_p13(self):
        # P13 (16 dic 2026): si el tabulado trae «Variación anual (Porcentaje)», se usa esa, no la
        # calculada (aquí la calculada sería 2.0 y 2.0; la publicada, 1.7 y NC). Datos SINTÉTICOS.
        tabla = tabla_sintetica(["31-33 Industrias manufactureras", "3162 Fabricación de calzado"],
                                [("2025/08", "", ["100", "80"]), ("2026/08", "", ["102", "81.6"])])
        tabulado = {"variaciones": {"x": 1}}
        publicadas = {"31-33": {"2026/08": "1.7"}, "3162": {"2026/08": "NC"}}
        with mock.patch.object(sm.emim, "tabla_indice", return_value={"tabla": tabla, "avisos": []}), \
                mock.patch.object(sm.emim, "buscar_indice", return_value=sm.INDICE_VOLUMEN), \
                mock.patch.object(sm.emim, "variaciones_publicadas",
                                  side_effect=lambda _t, _n, c: publicadas.get(c)):
            _t, oraciones, _f, avisos = sm.hoja_emim(tabulado, sm.INDICE_VOLUMEN, sm.HOJA_S4,
                                                     "Variación anual volumen EMIM", "Producción (página 5)",
                                                     "3162", [], "", "prueba.xlsx")
        v = valores_por_rotulo(oraciones)
        self.assertEqual(v["Variación anual volumen EMIM, manufacturas"][0], 1.7)
        self.assertIn("tal como lo publica el INEGI", v["Variación anual volumen EMIM, manufacturas"][1])
        self.assertIsNone(v["Variación anual volumen EMIM, industria"][0])      # NC no se calcula
        self.assertIn("NC", v["Variación anual volumen EMIM, industria"][1])
        self.assertFalse([a for a in avisos if "se calculó" in a])

    def test_emim_sin_variacion_publicada_calcula_y_avisa(self):
        tabla = tabla_sintetica(["31-33 Industrias manufactureras", "3162 Fabricación de calzado"],
                                [("2025/08", "", ["100", "80"]), ("2026/08", "", ["104", "81.6"])])
        with mock.patch.object(sm.emim, "tabla_indice", return_value={"tabla": tabla, "avisos": []}):
            _t, oraciones, _f, avisos = sm.hoja_emim({"variaciones": {}}, sm.INDICE_VOLUMEN, sm.HOJA_S4,
                                                     "Variación anual volumen EMIM", "Producción (página 5)",
                                                     "3162", [], "", "viejo.xlsx")
        v = valores_por_rotulo(oraciones)
        self.assertEqual(v["Variación anual volumen EMIM, industria"][0], 2.0)
        self.assertIn("se calcula", v["Variación anual volumen EMIM, industria"][1])
        self.assertTrue([a for a in avisos if "se calculó" in a and "P13" in a])

    def test_variacion_publicada_lee_sin_calcular(self):
        self.assertEqual(sm.variacion_publicada({"2026/10": "-3.46"}, "2026/10"), (-3.5, ""))
        self.assertIsNone(sm.variacion_publicada({"2026/10": ""}, "2026/10")[0])
        self.assertIsNone(sm.variacion_publicada({}, "2026/10")[0])


class HojaSinTabla(unittest.TestCase):
    """B2: si el recorte deja la hoja sin tabla, todos sus rótulos llevan el motivo real."""

    def setUp(self):
        self.tabla = tabla_sintetica(["Otra serie"], [("2025/08", "", ["1"]), ("2026/08", "", ["2"])])

    def test_inpc(self):
        tabla, oraciones, _f, _a, motivo = sm.hoja_inpc({"avisos": [], "tabla": self.tabla},
                                                        [{"nombre": "38 Calzado"}], "", "prueba.iqy")
        self.assertIsNone(tabla)
        self.assertIn("no trae ninguna de las series pedidas", motivo)
        v = valores_por_rotulo(oraciones)
        for r in ("Periodo INPC", "Variación anual INPC general", "Nombre del genérico"):
            self.assertIsNone(v[r][0])
            self.assertIn(motivo, v[r][1])

    def test_inpp(self):
        tabla, oraciones, _f, _a, motivo = sm.hoja_inpp({"avisos": [], "tabla": self.tabla}, "3162",
                                                        ["316211"], "", "prueba.iqy")
        self.assertIsNone(tabla)
        v = valores_por_rotulo(oraciones)
        for r in ("Periodo INPP", "Variación anual INPP, industria", "Índice INPP clase 316211"):
            self.assertIn(r, v)
            self.assertIn(motivo, v[r][1])


if __name__ == "__main__":
    unittest.main()
