# -*- coding: utf-8 -*-
"""Pruebas técnicas del lector EMIM; no validan resultados económicos."""

import unittest

from openpyxl import Workbook

from motores.lector_emim_xlsx import (
    FormatoEMIMError,
    NOMBRES_INDICES,
    leer_emim_hoja,
)


class LectorEMIMXlsxTests(unittest.TestCase):
    def crear_libro(self, filas):
        libro = Workbook()
        hoja = libro.active
        hoja.title = "Tabulado"
        for fila in filas:
            hoja.append(fila)
        return libro, hoja

    def test_detecta_periodos_faltantes_y_filtra_codigo_y_tipo(self):
        nombres = list(NOMBRES_INDICES)
        filas = [
            ["Título", None, None, None, None, None],
            ["Variable", "Tipo de dato", "Sector SCIAN", "2022", None, None],
            ["Variable", "Tipo de dato", "Sector SCIAN", "Enero", "Febrero", "Marzo"],
            [f"-{nombres[0]} (Índice Base 2018 = 100)", "Dato",
             "3162 Fabricación de calzado", 12.5, "-", 0],
            [f"-{nombres[0]} (Índice Base 2018 = 100)",
             "Variación anual (Porcentaje)", "3162 Fabricación de calzado", 99, 99, 99],
            [f"-{nombres[0]} (Índice Base 2018 = 100)", "Dato",
             "316211 Fabricación de calzado con corte", 30, 31, 32],
            [f"-{nombres[0]} (Índice Base 2018 = 100)", "Dato",
             "316213 Fabricación de calzado de plástico", 40, 41, 42],
        ]
        libro, hoja = self.crear_libro(filas)
        try:
            resultado = leer_emim_hoja(
                hoja, inicio="2022/01", fin="2022/03"
            )
        finally:
            libro.close()

        serie = resultado.series["Índice de personal ocupado total"]
        self.assertEqual(list(serie.valores.items()), [("2022/01", 12.5), ("2022/03", 0.0)])
        self.assertEqual(serie.faltantes, ["2022/02"])
        self.assertEqual(serie.faltantes_guion, 1)
        self.assertEqual(serie.faltantes_vacios, 0)
        self.assertEqual(serie.codigo_scian, "3162")
        self.assertEqual(serie.frecuencia, "Mensual")
        self.assertEqual(serie.unidad, "Índice Base 2018 = 100")
        self.assertEqual(serie.duplicados, 0)

    def test_reconoce_los_cuatro_rotulos_en_filas_dato(self):
        filas = [
            ["Variable", "Tipo de dato", "Sector SCIAN", "2022"],
            ["Variable", "Tipo de dato", "Sector SCIAN", "Enero"],
        ]
        for clave in NOMBRES_INDICES:
            filas.append([
                f"-{clave} (Índice Base 2018 = 100)",
                "Dato",
                "3162 Fabricación de calzado",
                100,
            ])
        libro, hoja = self.crear_libro(filas)
        try:
            resultado = leer_emim_hoja(
                hoja, inicio="2022/01", fin="2022/01"
            )
        finally:
            libro.close()

        self.assertEqual(set(resultado.series), set(NOMBRES_INDICES.values()))
        self.assertTrue(all(
            len(serie.valores) == 1 for serie in resultado.series.values()
        ))

    def test_no_elige_silenciosamente_filas_duplicadas(self):
        filas = [
            ["Variable", "Tipo de dato", "Sector SCIAN", "2022"],
            ["Variable", "Tipo de dato", "Sector SCIAN", "Enero"],
            ["-indice de personal ocupado total (Índice Base 2018 = 100)",
             "Dato", "3162 Fabricación de calzado", 10],
            ["-indice de personal ocupado total (Índice Base 2018 = 100)",
             "Dato", "3162 Fabricación de calzado", 11],
        ]
        libro, hoja = self.crear_libro(filas)
        try:
            resultado = leer_emim_hoja(
                hoja, inicio="2022/01", fin="2022/01"
            )
        finally:
            libro.close()

        serie = resultado.series["Índice de personal ocupado total"]
        self.assertEqual(serie.duplicados, 1)
        self.assertEqual(serie.valores, {})
        self.assertTrue(any("no se eligió ninguna" in aviso
                            for aviso in serie.discrepancias))

    def test_falla_si_no_hay_encabezados_reconocibles(self):
        libro, hoja = self.crear_libro([["sin encabezados"]])
        try:
            with self.assertRaises(FormatoEMIMError):
                leer_emim_hoja(hoja)
        finally:
            libro.close()


if __name__ == "__main__":
    unittest.main()
