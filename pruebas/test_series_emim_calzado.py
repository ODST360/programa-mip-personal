# -*- coding: utf-8 -*-
"""Pruebas de integración del producto S4/S5 EMIM de Calzado."""

import tempfile
import unittest
from pathlib import Path
from decimal import Decimal
from types import SimpleNamespace

from openpyxl import Workbook, load_workbook

from motores.graficas_series import generar_graficas_emim
from motores.lector_emim_xlsx import (
    NOMBRES_INDICES,
    leer_emim_conjunto,
)
from motores.series_inegi import generar_excel_emim
from motores.series_mensuales import (
    INDICE_PERSONAL,
    INDICE_PRODUCCION,
    calcular_variacion_anual,
    preparar_series_emim,
)


CODIGOS = {
    "31-33": "31-33 Industrias manufactureras",
    "3162": "3162 Fabricación de calzado",
    "316211": "316211 Fabricación de calzado con corte de piel y cuero",
    "316213": "316213 Fabricación de calzado de plástico",
}
MESES = (
    "Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio",
    "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre",
)


def _periodos():
    return [
        (2023, mes) for mes in range(1, 13)
    ] + [(2024, 1)]


def _fila_datos(indicador, codigo, periodos, etiqueta="Dato", valor_final=110):
    nombre = next(
        nombre for clave, nombre in NOMBRES_INDICES.items()
        if clave in indicador
    )
    valores = [100] * len(periodos)
    if etiqueta == "Dato":
        valores[-1] = valor_final
    else:
        valores[-1] = 10
    return [
        f"-{nombre} (Índice Base 2018 = 100)",
        etiqueta,
        CODIGOS[codigo],
        *valores,
    ]


def _crear_tabulado(ruta, duplicar_produccion=False):
    libro = Workbook()
    hoja = libro.active
    hoja.title = "Tabulado"
    periodos = _periodos()
    fila_anios = ["Variable", "Tipo de dato", "Sector SCIAN"]
    fila_meses = ["Variable", "Tipo de dato", "Sector SCIAN"]
    anio_actual = None
    for anio, mes in periodos:
        fila_anios.append(anio if anio != anio_actual else None)
        anio_actual = anio
        fila_meses.append(MESES[mes - 1])
    hoja.append(fila_anios)
    hoja.append(fila_meses)

    por_indicador = {
        INDICE_PRODUCCION: ("indice de volumen fisico de la produccion", CODIGOS),
        INDICE_PERSONAL: ("indice de personal ocupado total", {
            "31-33": CODIGOS["31-33"],
            "3162": CODIGOS["3162"],
            "316211": CODIGOS["316211"],
        }),
    }
    for indicador, (nombre, codigos) in por_indicador.items():
        for codigo in codigos:
            hoja.append(_fila_datos(nombre, codigo, periodos))
            if duplicar_produccion and indicador == INDICE_PRODUCCION and codigo == "316211":
                hoja.append(_fila_datos(nombre, codigo, periodos, valor_final=120))
            hoja.append(
                _fila_datos(nombre, codigo, periodos,
                            etiqueta="Variación anual (Porcentaje)")
            )
    libro.save(ruta)
    libro.close()


class SeriesEMIMCalzadoTests(unittest.TestCase):
    def setUp(self):
        self.temporal = tempfile.TemporaryDirectory()
        self.directorio = Path(self.temporal.name)
        self.tabulado = self.directorio / "tabulado.xlsx"
        _crear_tabulado(self.tabulado)

    def tearDown(self):
        self.temporal.cleanup()

    def test_lector_separa_indices_variaciones_y_codigos_exactos(self):
        resultado = leer_emim_conjunto(
            self.tabulado,
            ["31-33", "3162", "316211", "316213"],
            indicadores=[INDICE_PRODUCCION],
        )

        self.assertEqual(resultado.periodos[0], "2023/01")
        self.assertEqual(resultado.periodos[-1], "2024/01")
        self.assertEqual(resultado.series[(INDICE_PRODUCCION, "31-33")].valores["2024/01"], 110)
        self.assertEqual(
            resultado.variaciones[(INDICE_PRODUCCION, "3162")].valores["2024/01"],
            10,
        )
        self.assertNotIn(
            ("Índice de volumen físico de la producción", "3162110"),
            resultado.series,
        )

    def test_calcula_variacion_y_no_completa_datos_ausentes(self):
        lectura = leer_emim_conjunto(
            self.tabulado,
            ["31-33", "3162", "316211", "316213"],
            indicadores=[INDICE_PRODUCCION, INDICE_PERSONAL],
        )
        resultado = preparar_series_emim(lectura)

        serie = resultado.series[(INDICE_PRODUCCION, "3162")]
        self.assertEqual(calcular_variacion_anual(serie, "2024/01"), 10)
        self.assertNotIn("2022/01", serie.valores)
        self.assertEqual(
            resultado.validacion[-1]["estado_serie"],
            "NO PUBLICADA",
        )
        fila_s5_316213 = next(
            fila for fila in resultado.validacion
            if fila["indicador"] == INDICE_PERSONAL and fila["codigo"] == "316213"
        )
        self.assertEqual(fila_s5_316213["estado_serie"], "NO PUBLICADA")

    def test_control_tolerancia_publicada_y_valores_no_disponibles(self):
        libro = load_workbook(self.tabulado)
        hoja = libro["Tabulado"]
        hoja["D3"] = "NC"
        hoja["P6"] = 9.8
        libro.save(self.tabulado)
        libro.close()

        lectura = leer_emim_conjunto(
            self.tabulado,
            ["31-33", "3162", "316211", "316213"],
            indicadores=[INDICE_PRODUCCION, INDICE_PERSONAL],
        )
        resultado = preparar_series_emim(lectura)
        fila_3162 = next(
            fila for fila in resultado.validacion
            if fila["indicador"] == INDICE_PRODUCCION and fila["codigo"] == "3162"
        )
        fila_3133 = next(
            fila for fila in resultado.validacion
            if fila["indicador"] == INDICE_PRODUCCION and fila["codigo"] == "31-33"
        )

        self.assertEqual(fila_3162["estado_comparacion"], "DIFIERE")
        self.assertAlmostEqual(fila_3162["diferencia_pp"], 0.2)
        self.assertEqual(fila_3133["no_disponibles"], 1)
        self.assertEqual(fila_3133["estado_serie"], "AVISO")

    def test_periodo_sin_columna_se_registra_como_ausencia(self):
        libro = load_workbook(self.tabulado)
        libro["Tabulado"]["H2"] = None
        libro.save(self.tabulado)
        libro.close()

        resultado = leer_emim_conjunto(
            self.tabulado,
            ["31-33"],
            indicadores=[INDICE_PRODUCCION],
        )

        self.assertIn("2023/05", resultado.periodos_sin_columna)
        self.assertIn(
            "2023/05",
            resultado.series[(INDICE_PRODUCCION, "31-33")].faltantes,
        )

    def test_escribe_contrato_y_graficas_sin_rangos_fijos(self):
        salida = self.directorio / "resultado.xlsx"
        ruta, avisos = generar_excel_emim(self.tabulado, salida)
        graficas = generar_graficas_emim(ruta, self.directorio / "graficas")

        libro = load_workbook(ruta, data_only=True)
        try:
            self.assertEqual(
                libro.sheetnames,
                ["S4_EMIM_volumen", "S5_EMIM_personal", "Oraciones", "Validacion"],
            )
            s4 = libro["S4_EMIM_volumen"]
            s5 = libro["S5_EMIM_personal"]
            self.assertEqual(
                [s4.cell(1, columna).value for columna in range(1, 7)],
                [
                    "Periodo",
                    "31-33 - Industrias manufactureras",
                    "3162 - Fabricación de calzado",
                    "316211 - Fabricación de calzado con corte de piel y cuero",
                    "316213 - Fabricación de calzado de plástico",
                    "Unidad",
                ],
            )
            self.assertEqual(s4["A2"].value, "2023/01")
            self.assertEqual(s4.cell(s4.max_row, 1).value, "2024/01")
            self.assertEqual(s4.cell(s4.max_row, 3).value, 110)
            self.assertEqual(s5.max_column, 5)
            self.assertEqual(s5.cell(1, 4).value, "316211 - Fabricación de calzado con corte de piel y cuero")
            self.assertEqual(s5["E2"].value, "Índice Base 2018 = 100")
            self.assertEqual(libro["Oraciones"].max_row, 9)
            validacion = libro["Validacion"]
            encabezados = [celda.value for celda in validacion[1]]
            self.assertIn("Filas duplicadas", encabezados)
            self.assertIn("Variación INEGI (%)", encabezados)
            self.assertIn("Estado de comparación", encabezados)
            filas_val = list(validacion.iter_rows(min_row=2, values_only=True))
            estados_comparacion = [
                fila[encabezados.index("Estado de comparación")]
                for fila in filas_val
            ]
            self.assertIn("COINCIDE", estados_comparacion)
        finally:
            libro.close()

        self.assertEqual(len(graficas), 2)
        self.assertTrue(all(ruta.exists() and ruta.stat().st_size > 0 for ruta in graficas))
        self.assertIsInstance(avisos, list)

    def test_registra_duplicados_sin_seleccionar_una_fila(self):
        _crear_tabulado(self.tabulado, duplicar_produccion=True)
        lectura = leer_emim_conjunto(
            self.tabulado,
            ["316211"],
            indicadores=[INDICE_PRODUCCION],
        )
        serie = lectura.series[(INDICE_PRODUCCION, "316211")]

        self.assertEqual(serie.duplicados, 1)
        self.assertEqual(serie.valores, {})
        self.assertTrue(any("no se eligió ninguna" in aviso for aviso in serie.discrepancias))

    def test_variacion_redondea_a_un_decimal(self):
        serie = SimpleNamespace(valores={"2023/01": 100, "2024/01": 100.05})
        self.assertEqual(calcular_variacion_anual(serie, "2024/01"), Decimal("0.1"))


if __name__ == "__main__":
    unittest.main()
