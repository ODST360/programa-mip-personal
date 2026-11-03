# -*- coding: utf-8 -*-
"""Pruebas técnicas (unittest) de motores/series_mensuales.py (W-B, 30 oct 2026, EQUIPO WORD).

No necesitan internet ni archivos de datos/: las tablas se arman a mano con la forma del
núcleo (cifras inventadas, identificadas como sintéticas). Comprueban las reglas escritas en
el prompt 07: variación anual del último periodo (mitad hacia arriba, sin correr el periodo
cuando falta el dato), deflactación mensual y anual con el INPC en su base original, el
nombre del periodo en la oración, qué código es "la industria" según el catálogo, cómo se
lee el campo `inpc` del catálogo (ausente, None, uno o varios) y el recorte de una tabla.

    python3 -m unittest pruebas.test_series_mensuales
"""
import sys
import unittest
from pathlib import Path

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


if __name__ == "__main__":
    unittest.main()
