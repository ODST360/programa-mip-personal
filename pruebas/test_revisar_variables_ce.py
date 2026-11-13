# -*- coding: utf-8 -*-
"""Pruebas (unittest) de revisar_variables_ce.py (PLAN_EQUIPO.md 6.4, 9.52 m).

Usa un LIBRO SINTÉTICO y una BASE SINTÉTICA, escritos en una carpeta temporal: cifras
inventadas, no son datos del INEGI. El libro imita la hoja Plantilla_3231 del EQUIPO EXCEL
(textos "Solo en 0 a 10", "Solo a nivel rama" y "No disponible", un renglón extra "0 a 10" por
unidad, una columna de control y ceros reales) con un código que no existe (9999). La base se
arma aquí mismo, con el acomodo de la hoja de Calzado (renglón en blanco entre unidades, sin
los renglones "0 a 10" ni los de estratos sin ninguna cifra); no se usa generar_base_limpia.py,
para que la prueba del revisor no dependa del programa que revisa. Los encabezados se copian,
solo leyendo, de la hoja de Calzado de datos/VariablesCE Requeridas_02NOV25.xlsx. Nada se
escribe en datos/ ni en resultados/.

Desde la raíz del proyecto:  python3 -m unittest pruebas.test_revisar_variables_ce
"""
import shutil
import sys
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ))
import revisar_variables_ce as rv  # noqa: E402

REF = RAIZ / "datos" / "VariablesCE Requeridas_02NOV25.xlsx"
TITULO = "Industria sintética de prueba"
ESTRATOS = ["Total de la actividad", "Hasta 2", "3 a 5", "De 6 a 10", "De 11 a   50",
            "De 51 a 250", "De 251 y más"]
CERO_A_DIEZ = "0 a 10 (Hasta 2 + 3 a 5 + 6 a 10)"
MICRO = {"Hasta 2", "3 a 5", "De 6 a 10"}
GRANDES = {"De 11 a   50", "De 51 a 250", "De 251 y más"}
INFORMALIDAD = (8, 11, 12, 13)          # H, K, L, M
TEMAS_RAMA = range(14, 52)              # N a AY
VARIABLES = range(4, 52)                # D a AY
UNIDADES = [("Rama 9999 Industria sintética", "rama"),
            ("Clase 999901 Clase sintética uno", "clase"),
            ("Clase 999902 Clase sintética con estratos agrupados", "agrupada")]


def valor_sintetico(tipo, est, c, n):
    """Lo que dice la plantilla sintética en una celda (número inventado o texto)."""
    if tipo != "rama" and c in TEMAS_RAMA:
        return "Solo a nivel rama"
    if est in MICRO and (c in INFORMALIDAD or c in TEMAS_RAMA):
        return "Solo en 0 a 10"
    if tipo == "agrupada" and est in GRANDES:
        return "No disponible"
    if est in GRANDES and c in INFORMALIDAD:
        return 0                              # cero real: no hay informales de 11 o más
    return n * 1000 + c + (0.25 if c in (6, 7) else 0)


def encabezados(ws, ref):
    for r in (1, 2, 3):
        for c in range(1, 52):
            if type(ref.cell(r, c)).__name__ != "MergedCell":
                ws.cell(r, c).value = ref.cell(r, c).value
    for rango in ref.merged_cells.ranges:
        ws.merge_cells(str(rango))
    ws.cell(1, 2).value = TITULO


def libro_y_base(carpeta):
    """Escribe el libro sintético (hoja Plantilla_9999) y la base sintética correcta."""
    ref = load_workbook(REF)["Calzado"]
    wl = Workbook()
    wl.active.title = "Notas"
    wl["Notas"]["A1"] = "LIBRO SINTÉTICO DE PRUEBA: cifras inventadas, no son datos del INEGI."
    wp = wl.create_sheet("Plantilla_9999")
    encabezados(wp, ref)
    wp.cell(3, 53).value = "Fila en Valores_Informalidad"
    wb = Workbook()
    wsb = wb.active
    wsb.title = "Sintetica"
    encabezados(wsb, ref)
    rp, rb, n = 4, 4, 1
    for denom, tipo in UNIDADES:
        for est in ESTRATOS:
            fila = {c: valor_sintetico(tipo, est, c, n) for c in VARIABLES}
            if est == ESTRATOS[0]:
                wp.cell(rp, 2).value = denom
            wp.cell(rp, 3).value = est
            for c, v in fila.items():
                wp.cell(rp, c).value = v
            wp.cell(rp, 53).value = rp
            numeros = {c: v for c, v in fila.items() if isinstance(v, (int, float))}
            if numeros:                       # regla d: estrato sin ninguna cifra no se escribe
                if est == ESTRATOS[0]:
                    wsb.cell(rb, 2).value = denom
                wsb.cell(rb, 3).value = est
                for c, v in numeros.items():
                    wsb.cell(rb, c).value = v
                rb += 1
            rp += 1
            n += 1
        wp.cell(rp, 3).value = CERO_A_DIEZ        # renglón extra que la base no lleva
        for c in VARIABLES:
            wp.cell(rp, c).value = 1
        rp += 1
        rb += 1                                   # renglón en blanco entre unidades
    libro, base = carpeta / "libro_sintetico.xlsx", carpeta / "VariablesCE_Sintetica.xlsx"
    wl.save(libro)
    wb.save(base)
    return base, libro


def fila_de(ws, unidad, estrato):
    """Fila de la base sintética donde está (unidad, estrato)."""
    actual = None
    for r in range(4, ws.max_row + 1):
        if ws.cell(r, 2).value:
            actual = str(ws.cell(r, 2).value).split()[1]
        if actual == unidad and str(ws.cell(r, 3).value or "").split() == estrato.split():
            return r
    raise KeyError((unidad, estrato))


@unittest.skipUnless(REF.exists(), "falta datos/VariablesCE Requeridas_02NOV25.xlsx (encabezados)")
class RevisarBase(unittest.TestCase):
    def setUp(self):
        self.dir = Path(tempfile.mkdtemp())
        self.base, self.libro = libro_y_base(self.dir)

    def tearDown(self):
        shutil.rmtree(self.dir, ignore_errors=True)

    def modificar(self, cambio):
        wb = load_workbook(self.base)
        cambio(wb)
        wb.save(self.base)

    def test_base_correcta_aprobada(self):
        res = rv.revisar(self.base, self.libro)
        self.assertEqual(res["veredicto"], "APROBADA", res["errores"][:3])
        self.assertGreater(res["conteo"][rv.CIFRA], 0)
        self.assertGreater(res["conteo"][rv.CERO], 0)
        self.assertGreater(res["conteo"][rv.CONFIDENCIAL], 0)
        self.assertGreater(res["conteo"][rv.AGREGADO], 0)
        # 3 unidades × 7 estratos × 48 columnas: también las de los renglones no escritos
        self.assertEqual(len(res["celdas"]), 3 * 7 * 48)

    def test_numero_cambiado(self):
        def cambio(wb):
            ws = wb.active
            r = fila_de(ws, "9999", "De 51 a 250")
            ws.cell(r, 5).value = ws.cell(r, 5).value + 1
        self.modificar(cambio)
        res = rv.revisar(self.base, self.libro)
        self.assertEqual(res["veredicto"], "NO USAR")
        self.assertTrue(any("la base dice" in e for e in res["errores"]))

    def test_tolerancia_de_digitos(self):
        """38274.626000000004 en el libro y 38274.626 en la base es el mismo número."""
        def en_libro(wb):
            ws = wb["Plantilla_9999"]
            ws.cell(5, 6).value = 38274.626000000004
        wl = load_workbook(self.libro)
        en_libro(wl)
        wl.save(self.libro)
        self.modificar(lambda wb: setattr(wb.active.cell(fila_de(wb.active, "9999", "Hasta 2"), 6), "value", 38274.626))
        self.assertEqual(rv.revisar(self.base, self.libro)["veredicto"], "APROBADA")

    def test_renglon_vacio_de_estrato_confidencial(self):
        """El error de la prueba del 12 nov: escribir vacío un estrato "No disponible"."""
        def cambio(wb):
            ws = wb.active
            ws.insert_rows(ws.max_row + 1)
            ws.cell(ws.max_row + 1, 3).value = "De 251 y más"
        self.modificar(cambio)
        res = rv.revisar(self.base, self.libro)
        self.assertEqual(res["veredicto"], "NO USAR")
        self.assertTrue(any("regla d" in e for e in res["errores"]))

    def test_texto_en_la_base(self):
        def cambio(wb):
            ws = wb.active
            ws.cell(fila_de(ws, "9999", "Hasta 2"), 14).value = "Solo en 0 a 10"
        self.modificar(cambio)
        res = rv.revisar(self.base, self.libro)
        self.assertEqual(res["veredicto"], "NO USAR")
        self.assertTrue(any("texto en la base" in e for e in res["errores"]))

    def test_falta_renglon_con_cifras(self):
        def cambio(wb):
            ws = wb.active
            ws.delete_rows(fila_de(ws, "999901", "3 a 5"))
        self.modificar(cambio)
        res = rv.revisar(self.base, self.libro)
        self.assertEqual(res["veredicto"], "NO USAR")
        self.assertTrue(any("Falta en la base el renglón" in e for e in res["errores"]))

    def test_formula_en_la_base(self):
        def cambio(wb):
            ws = wb.active
            ws.cell(fila_de(ws, "9999", "Hasta 2"), 4).value = "=1+1"
        self.modificar(cambio)
        self.assertEqual(rv.revisar(self.base, self.libro)["veredicto"], "NO USAR")

    def test_dos_hojas(self):
        self.modificar(lambda wb: wb.create_sheet("Otra"))
        res = rv.revisar(self.base, self.libro)
        self.assertEqual(res["veredicto"], "NO USAR")
        self.assertTrue(any("una sola" in e for e in res["errores"]))

    def test_faltante_sin_explicacion(self):
        """Vacía en el libro y en la base, sin texto: se revisa a mano, no es error."""
        wl = load_workbook(self.libro)
        ws = wl["Plantilla_9999"]
        ws.cell(5, 9).value = None              # rama, Hasta 2, Mujeres
        wl.save(self.libro)
        self.modificar(lambda wb: setattr(wb.active.cell(fila_de(wb.active, "9999", "Hasta 2"), 9), "value", None))
        res = rv.revisar(self.base, self.libro)
        self.assertEqual(res["veredicto"], "REVISAR")
        self.assertEqual(res["conteo"][rv.FALTANTE], 1)

    def test_cero_en_estrato_sin_unidades(self):
        """0 en un estrato con 0 unidades económicas: no aplicable, no cero real."""
        wl = load_workbook(self.libro)
        ws = wl["Plantilla_9999"]
        for c in range(4, 14):
            ws.cell(10, c).value = 0            # rama, De 251 y más
        wl.save(self.libro)
        def cambio(wb):
            hoja = wb.active
            r = fila_de(hoja, "9999", "De 251 y más")
            for c in range(4, 14):
                hoja.cell(r, c).value = 0
        self.modificar(cambio)
        res = rv.revisar(self.base, self.libro)
        self.assertEqual(res["veredicto"], "APROBADA", res["errores"][:3])
        self.assertEqual(res["conteo"][rv.NO_APLICA], 10)

    def test_reporte(self):
        res = rv.revisar(self.base, self.libro)
        ruta = self.dir / "Revision.xlsx"
        rv.escribir_reporte(res, ruta)
        wb = load_workbook(ruta)
        self.assertEqual(wb.sheetnames, ["Resumen", "Problemas", "Celdas"])
        self.assertEqual(wb["Resumen"]["B1"].value, "APROBADA")
        self.assertEqual(wb["Celdas"].max_row, 1 + len(res["celdas"]))


if __name__ == "__main__":
    unittest.main()
