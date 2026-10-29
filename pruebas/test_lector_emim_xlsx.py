#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
test_lector_emim_xlsx.py — Pruebas técnicas del lector del tabulado de la EMIM (28 oct 2026,
EQUIPO EXCEL, fase 2a; motores/lector_emim_xlsx.py).

Usan libros SINTÉTICOS armados aquí, en memoria o en una carpeta temporal del sistema: no
validan cifras económicas, no leen datos/ ni escriben en datos/ o resultados/, y no
consultan internet. Las cifras de los libros de prueba son inventadas y solo sirven para
probar la lectura.

Uso, desde la raíz del repositorio (cmd de Windows):
    python -m unittest pruebas.test_lector_emim_xlsx
    python pruebas\\test_lector_emim_xlsx.py
"""
import hashlib
import os
from pathlib import Path
import sys
import tempfile
import unittest
from unittest import mock

from openpyxl import Workbook

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ / "motores"))
import series_inegi  # noqa: E402  (núcleo del EQUIPO EXCEL)
import lector_emim_xlsx as lector  # noqa: E402

PERSONAL = "-Índice de personal ocupado total (Índice Base 2018 = 100)"
VOLUMEN = "-Índice de volumen físico de la producción (Índice Base 2018 = 100)"
VARIACION = "Variación anual (Porcentaje)"
ENCABEZADO = ["Variable", "Tipo de dato", "Sector SCIAN"]

# Junio a septiembre de 2026; septiembre con guion en todos los renglones Dato (sin
# publicar). El último renglón Dato es de una clase (seis dígitos), el caso en que el
# lector de la prueba de 3162 cortaba la descripción de la rama.
FILAS_TABULADO = [
    ["Instituto Nacional de Estadística y Geografía (INEGI)"],
    ["Encuesta Mensual de la Industria Manufacturera (EMIM) Serie 2018"],
    ["Fecha de consulta: 28/10/2026 09:37:41"],
    ENCABEZADO + ["2026", "2026", "2026", "2026"],
    ENCABEZADO + ["Junio", "Julio", "Agosto", "Septiembre"],
    [PERSONAL, "Dato", "31-33 Industrias manufactureras", 98.5, 98.4, 98.2, "-"],
    [PERSONAL, VARIACION, "31-33 Industrias manufactureras", -1.2, -1.1, -1.0, "-"],
    [PERSONAL, "Dato", "3162 Fabricación de calzado", 81.0, "-", 0, "-"],
    [PERSONAL, VARIACION, "3162 Fabricación de calzado", 2.0, "-", -1.5, "-"],
    [PERSONAL, "Dato", "316211 Fabricación de calzado con corte de piel y cuero",
     85.0, 86.0, 86.1, "-"],
    [VOLUMEN, "Dato", "3162 Fabricación de calzado", 80.0, 80.1, 80.5, "-"],
    [VOLUMEN, "Dato", "316213 Fabricación de calzado de plástico", 79.0, 79.5, 80.0, "-"],
    [None],
    ["Notas:"],
    ["Cifras preliminares: Cifras preliminares a partir de Ago 2026"],
    ["Cifras revisadas: Cifras revisadas a partir de Ene 2026"],
]


def libro_de_prueba(filas, nombre_hoja="Tabulado"):
    libro = Workbook()
    hoja = libro.active
    hoja.title = nombre_hoja
    for fila in filas:
        hoja.append(fila)
    return libro


def tabulado_de_prueba(filas=None, nombre_hoja="Tabulado"):
    return lector.leer_libro(libro_de_prueba(filas or FILAS_TABULADO, nombre_hoja),
                             archivo="prueba.xlsx")


class LectorTabuladoEMIM(unittest.TestCase):

    def test_reconoce_31_33_y_descripcion_completa(self):
        tab = tabulado_de_prueba()
        indice = "Índice de personal ocupado total"
        self.assertEqual(lector.normalizar_codigo("31-33 Industrias manufactureras"), "31-33")
        self.assertEqual(lector.normalizar_codigo("31-33"), "31-33")
        self.assertEqual(tab["series"][(indice, "31-33")]["descripcion"],
                         "Industrias manufactureras")
        self.assertEqual(tab["series"][(indice, "3162")]["descripcion"],
                         "Fabricación de calzado")
        r = lector.tabla_indice(tab, indice, ["31-33", "3162"])
        self.assertEqual([s["nombre"] for s in r["series"]],
                         ["31-33 Industrias manufactureras", "3162 Fabricación de calzado"])

    def test_codigo_exacto_y_sufijo_punto_cero(self):
        self.assertEqual(lector.normalizar_codigo(3162.0), "3162")
        self.assertEqual(lector.normalizar_codigo("3162.0"), "3162")
        self.assertIsNone(lector.normalizar_codigo("Total Industrias manufactureras"))
        r = lector.tabla_indice(tabulado_de_prueba(), "Índice de personal ocupado total",
                                ["3162"])
        self.assertEqual(len(r["series"]), 1)              # no se mezcla 316211
        self.assertEqual(r["series"][0]["nombre"], "3162 Fabricación de calzado")

    def test_meses_sin_publicar_guion_y_cero(self):
        tab = tabulado_de_prueba()
        self.assertEqual(tab["periodos"], ["2026/06", "2026/07", "2026/08"])
        self.assertEqual(tab["periodos_sin_publicar"], ["2026/09"])
        r = lector.tabla_indice(tab, "Índice de personal ocupado total", ["3162"])
        self.assertEqual(r["observaciones"], 3)
        self.assertEqual((r["primer_periodo"], r["ultimo_periodo"]), ("2026/06", "2026/08"))
        self.assertEqual([f[3] for f in r["tabla"]["filas"]], ["81.0", "", "0.0"])
        self.assertEqual(r["series"][0]["vacias"], 1)       # el guion de julio, nunca 0
        self.assertTrue(any("2026/09" in a for a in r["avisos"]))
        self.assertTrue(any("con guion" in a and "2026/07" in a for a in r["avisos"]))

    def test_variacion_publicada_aparte_del_indice(self):
        tab = tabulado_de_prueba()
        indice = "Índice de personal ocupado total"
        self.assertEqual(lector.variaciones_publicadas(tab, indice, "31-33"),
                         {"2026/06": "-1.2", "2026/07": "-1.1", "2026/08": "-1.0"})
        self.assertEqual(lector.variaciones_publicadas(tab, indice, "3162")["2026/07"], "")
        self.assertIsNone(lector.variaciones_publicadas(tab, indice, "316211"))
        self.assertEqual(tab["series"][(indice, "31-33")]["valores"], ["98.5", "98.4", "98.2"])

    def test_unidad_frecuencia_marca_y_area(self):
        r = lector.tabla_indice(tabulado_de_prueba(), "indice de volumen fisico de la produccion",
                                ["3162", "316213"])
        s = r["series"][0]
        self.assertEqual((s["unidad"], s["frecuencia"]), ("Índice Base 2018 = 100", "Mensual"))
        self.assertTrue(all(f[1] == "" and f[2] == "" for f in r["tabla"]["filas"]))
        self.assertTrue(any("Marca queda vacía" in a and "Ago 2026" in a for a in r["avisos"]))
        self.assertTrue(any("Área geográfica queda vacía" in a for a in r["avisos"]))
        self.assertEqual(r["estado"], lector.ESTADO_TABULADO)
        self.assertEqual(r["descarga"], "2026-10-28 09:37:41")
        self.assertEqual(r["fecha_datos"], "2026-10-28")

    def test_codigos_no_publicados_se_avisan(self):
        r = lector.tabla_indice(tabulado_de_prueba(), "Índice de personal ocupado total",
                                ["3162", "316212"])
        self.assertEqual(len(r["series"]), 1)
        self.assertTrue(any("316212" in a and "no se estiman" in a for a in r["avisos"]))
        vacio = lector.tabla_indice(tabulado_de_prueba(), "Índice de personal ocupado total",
                                    ["316212"])
        self.assertEqual(vacio["estado"], series_inegi.ESTADO_SIN_DATOS)
        self.assertIsNone(vacio["tabla"])

    def test_periodo_y_hoja_no_fijos(self):
        filas = [
            ENCABEZADO + ["2019", None, "2020"],              # año como celda combinada
            ENCABEZADO + ["Noviembre", "Diciembre", "Enero"],
            [PERSONAL, "Dato", "3162 Fabricación de calzado", 90, 91, 92],
        ]
        tab = tabulado_de_prueba(filas, nombre_hoja="Hoja de índices")
        self.assertEqual(tab["hoja"], "Hoja de índices")
        self.assertEqual(tab["periodos"], ["2019/11", "2019/12", "2020/01"])
        self.assertIsNone(tab["descarga"])
        self.assertTrue(any("Fecha de consulta" in a for a in tab["avisos"]))

    def test_no_elige_renglones_duplicados(self):
        filas = FILAS_TABULADO[:5] + [
            [PERSONAL, "Dato", "3162 Fabricación de calzado", 10, 11, 12, "-"],
            [PERSONAL, "Dato", "3162 Fabricación de calzado", 10, 11, 13, "-"],
            [PERSONAL, "Dato", "316211 Fabricación de calzado con corte de piel y cuero",
             1, 2, 3, "-"],
        ]
        tab = tabulado_de_prueba(filas)
        self.assertNotIn(("Índice de personal ocupado total", "3162"), tab["series"])
        self.assertTrue(any("no se eligió ninguno" in a for a in tab["avisos"]))

    def test_falla_sin_encabezados_o_sin_datos(self):
        with self.assertRaises(lector.FormatoEMIMError):
            tabulado_de_prueba([["sin encabezados"]])
        with self.assertRaises(lector.FormatoEMIMError):
            tabulado_de_prueba(FILAS_TABULADO[:5] + [
                [PERSONAL, "Dato", "3162 Fabricación de calzado", "-", "-", "-", "-"]])

    def test_misma_estructura_que_el_camino_csv(self):
        """Compara contra obtener_serie leyendo una copia CSV sintética (sin internet: la
        consulta al INEGI se sustituye por un error de conexión), en una carpeta temporal."""
        with tempfile.TemporaryDirectory() as carpeta:
            iqy = Path(carpeta) / "S0_prueba.iqy"
            iqy.write_text("https://www.inegi.org.mx/app/indicadores/exportacion.aspx\n"
                           "cveser=1,2&aamin=2026&aamax=9999\n", encoding="utf-8")
            (Path(carpeta) / "S0_prueba_2026-10-23.csv").write_text(
                "Periodos,Marca,Área geográfica,"
                "A > B > Total Industrias manufactureras (Índice base 2018=100) Mensual /f1,"
                "A > B > 3162 Fabricación de calzado (Índice base 2018=100) Mensual /f1\n"
                "2026/07,r1,00 Estados Unidos Mexicanos,98.4,81.0\n"
                "2026/08,p1,00 Estados Unidos Mexicanos,98.2,80.0\n"
                "Fuente: /f1 INEGI.\n", encoding="utf-8-sig")
            sin_red = series_inegi.SinRespuesta("prueba sin internet")
            with mock.patch.object(series_inegi, "pedir_tabla", side_effect=sin_red):
                por_csv = series_inegi.obtener_serie(iqy)
        por_xlsx = lector.tabla_indice(tabulado_de_prueba(), "Índice de personal ocupado total",
                                       ["31-33", "3162"])
        self.assertEqual(por_csv["estado"], series_inegi.ESTADO_COPIA_ANTERIOR)
        self.assertEqual(set(por_xlsx), set(por_csv))
        self.assertEqual(set(por_xlsx["tabla"]), set(por_csv["tabla"]))
        self.assertEqual(set(por_xlsx["series"][0]), set(por_csv["series"][0]))
        self.assertEqual(por_xlsx["tabla"]["encabezados"][:3], por_csv["tabla"]["encabezados"][:3])
        for r in (por_csv, por_xlsx):
            self.assertTrue(all(len(f) == len(r["tabla"]["encabezados"])
                                for f in r["tabla"]["filas"]))

    def test_lee_el_archivo_sin_modificarlo(self):
        with tempfile.TemporaryDirectory() as carpeta:
            ruta = Path(carpeta) / "Todos los indices EMIM (prueba).xlsx"
            libro_de_prueba(FILAS_TABULADO).save(ruta)
            antes = (hashlib.md5(ruta.read_bytes()).hexdigest(), os.stat(ruta).st_mtime_ns)
            tab = lector.leer_tabulado(ruta)
            despues = (hashlib.md5(ruta.read_bytes()).hexdigest(), os.stat(ruta).st_mtime_ns)
        self.assertEqual(antes, despues)
        self.assertEqual(tab["archivo"], "Todos los indices EMIM (prueba).xlsx")
        self.assertEqual(len(tab["indices"]), 2)


if __name__ == "__main__":
    unittest.main()
