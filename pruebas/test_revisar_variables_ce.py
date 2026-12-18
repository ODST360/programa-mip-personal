# -*- coding: utf-8 -*-
"""Pruebas (unittest) de revisar_variables_ce.py (PLAN_EQUIPO.md 6.4, 9.52 m).

Usa un LIBRO SINTÉTICO y una BASE SINTÉTICA, escritos en una carpeta temporal: cifras
inventadas, no son datos del INEGI. El libro imita la hoja Plantilla_3231 del EQUIPO EXCEL
(textos "Solo en 0 a 10", "Solo a nivel rama" y "No disponible", un renglón extra "0 a 10" por
unidad, una columna de control y ceros reales) con un código que no existe (9999). La base se
arma aquí mismo, con el acomodo de la hoja de Calzado (renglón en blanco entre unidades, sin
los renglones de estratos sin ninguna cifra y con el renglón "0 a 10" solo con las columnas que
se publican únicamente así más D, rasgo del 17 nov 2026); no se usa generar_base_limpia.py,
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


def solo_en_0a10(tipo, c):
    """¿La columna c se publica solo en "0 a 10" para ese tipo de unidad? (sus tres micro dicen
    "Solo en 0 a 10" en valor_sintetico)."""
    return all(valor_sintetico(tipo, e, c, 1) == "Solo en 0 a 10" for e in MICRO)


def renglon_0a10(tipo, micros):
    """Renglón "0 a 10" del libro: cifra propia (inventada) en las columnas que solo se
    publican así; la suma de las micro en las demás con cifra (D y las del tabulado 37);
    "Solo a nivel rama" donde las micro lo dicen."""
    fila = {}
    for c in VARIABLES:
        if solo_en_0a10(tipo, c):
            fila[c] = 70000 + c
        elif all(isinstance(m[c], (int, float)) for m in micros):
            fila[c] = sum(m[c] for m in micros)
        else:
            fila[c] = micros[0][c]
    return fila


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
        micros = []
        for est in ESTRATOS:
            fila = {c: valor_sintetico(tipo, est, c, n) for c in VARIABLES}
            if est in MICRO:
                micros.append(fila)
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
        wp.cell(rp, 3).value = CERO_A_DIEZ        # renglón extra del libro
        f10 = renglon_0a10(tipo, micros)
        for c in VARIABLES:
            wp.cell(rp, c).value = f10[c]
        rp += 1
        en_base = {c: f10[c] for c in VARIABLES if solo_en_0a10(tipo, c)}
        if en_base:                               # en la base: solo esas columnas más D
            en_base[4] = f10[4]
            wsb.cell(rb, 3).value = "0 a 10"
            for c, v in en_base.items():
                wsb.cell(rb, c).value = v
            rb += 1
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
        self.assertEqual(res["conteo"][rv.DERIVADA], 3)            # D de "0 a 10", cada unidad
        self.assertGreater(res["conteo"][rv.SUMA_NO_COPIADA], 0)
        # 3 unidades × 8 renglones (7 estratos y "0 a 10") × 48 columnas, también los no escritos
        self.assertEqual(len(res["celdas"]), 3 * 8 * 48)

    def test_falta_renglon_0a10(self):
        self.modificar(lambda wb: wb.active.delete_rows(fila_de(wb.active, "9999", "0 a 10")))
        res = rv.revisar(self.base, self.libro)
        self.assertEqual(res["veredicto"], "NO USAR")
        self.assertTrue(any("Falta en la base el renglón «0 a 10»" in e for e in res["errores"]))

    def test_0a10_con_suma_del_tabulado_37(self):
        """El personal ocupado de "0 a 10" es una suma de las micro: no va en la base."""
        def cambio(wb):
            ws = wb.active
            ws.cell(fila_de(ws, "9999", "0 a 10"), 5).value = 12345
        self.modificar(cambio)
        res = rv.revisar(self.base, self.libro)
        self.assertEqual(res["veredicto"], "NO USAR")
        self.assertTrue(any("suma de las micro" in e for e in res["errores"]))

    def test_0a10_unidades_que_no_suman(self):
        """D de "0 a 10" debe ser Hasta 2 + 3 a 5 + De 6 a 10 (en el libro y en la base)."""
        wl = load_workbook(self.libro)
        ws = wl["Plantilla_9999"]
        r = next(r for r in range(4, ws.max_row + 1) if str(ws.cell(r, 3).value).startswith("0 a 10"))
        ws.cell(r, 4).value = ws.cell(r, 4).value + 1
        wl.save(self.libro)
        self.modificar(lambda wb: setattr(wb.active.cell(fila_de(wb.active, "9999", "0 a 10"), 4), "value",
                                          ws.cell(r, 4).value))
        res = rv.revisar(self.base, self.libro)
        self.assertEqual(res["veredicto"], "NO USAR")
        self.assertTrue(any("no es Hasta 2 + 3 a 5 + De 6 a 10" in e for e in res["errores"]))

    def confidencial_en_3a5(self, ue_0a10_en_base):
        """Libro: unidades de "3 a 5" y de "0 a 10" en "No disponible" (clase 325411, 17 dic
        2026). Base: sin esas dos cifras, o con `ue_0a10_en_base` en "0 a 10"."""
        wl = load_workbook(self.libro)
        ws = wl["Plantilla_9999"]
        filas = {str(ws.cell(r, 3).value): r for r in range(4, 12)}
        ws.cell(filas["3 a 5"], 4).value = "No disponible"
        ws.cell(filas[CERO_A_DIEZ], 4).value = "No disponible"
        wl.save(self.libro)

        def cambio(wb):
            wb.active.cell(fila_de(wb.active, "9999", "3 a 5"), 4).value = None
            wb.active.cell(fila_de(wb.active, "9999", "0 a 10"), 4).value = ue_0a10_en_base
        self.modificar(cambio)
        return rv.revisar(self.base, self.libro)

    def test_0a10_unidades_confidenciales(self):
        """Si una micro es confidencial, las unidades de "0 a 10" también: vacía en la base."""
        res = self.confidencial_en_3a5(None)
        self.assertEqual(res["veredicto"], "APROBADA", res["errores"][:3])
        celda = next(c for c in res["celdas"] if c["unidad"].endswith("9999") and c["estrato"] == "0 a 10"
                     and c["celda_plantilla"].startswith("D"))
        self.assertEqual(celda["estatus"], rv.CONFIDENCIAL)

    def test_0a10_unidades_confidenciales_con_cifra(self):
        res = self.confidencial_en_3a5(123)
        self.assertEqual(res["veredicto"], "NO USAR")
        self.assertTrue(any("la base trae 123" in e for e in res["errores"]))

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

    def test_marca_np_es_solo_agregado(self):
        """«n.p.» (solo agregado; tema que solo existe a nivel subsector o sector, decisión 3 del
        #141) se lee como «Solo a nivel rama»: vacía en la base y estatus solo agregado."""
        res0 = rv.revisar(self.base, self.libro)
        wl = load_workbook(self.libro)
        ws = wl["Plantilla_9999"]
        cambiadas = 0
        for fila in ws.iter_rows(min_row=4):
            for celda in fila:
                if celda.value == "Solo a nivel rama":
                    celda.value = "n.p."
                    cambiadas += 1
        wl.save(self.libro)
        self.assertGreater(cambiadas, 0)
        res = rv.revisar(self.base, self.libro)
        self.assertEqual(res["veredicto"], "APROBADA", res["errores"][:3])
        self.assertEqual(res["conteo"][rv.AGREGADO], res0["conteo"][rv.AGREGADO])
        self.assertTrue(any(c["detalle"].endswith("«n.p.»") for c in res["celdas"]))

    def test_marca_desconocida_sigue_siendo_error(self):
        wl = load_workbook(self.libro)
        wl["Plantilla_9999"].cell(5, 14).value = "n.x."       # rama, Hasta 2, un tema de rama
        wl.save(self.libro)
        res = rv.revisar(self.base, self.libro)
        self.assertEqual(res["veredicto"], "NO USAR")
        self.assertTrue(any("texto desconocido" in e for e in res["errores"]))

    def test_hoja_con_clave_del_catalogo(self):
        """Industria sin código rector (decisión 2 del #141): la hoja se llama con la clave del
        catálogo. La de porcentajes del mismo libro no cuenta como plantilla."""
        wl = load_workbook(self.libro)
        wl["Plantilla_9999"].title = "Plantilla_quimica"
        wl.create_sheet("Plantilla_quimica_Porcentajes")
        wl.save(self.libro)
        res = rv.revisar(self.base, self.libro)
        self.assertEqual(res["hoja_plantilla"], "Plantilla_quimica")
        self.assertEqual(res["veredicto"], "APROBADA", res["errores"][:3])

    def test_dos_plantillas_detiene(self):
        wl = load_workbook(self.libro)
        wl.create_sheet("Plantilla_quimica")
        wl.save(self.libro)
        res = rv.revisar(self.base, self.libro)
        self.assertEqual(res["veredicto"], "NO USAR")
        self.assertTrue(any("una sola hoja Plantilla_" in e for e in res["errores"]))

    def renombrar_unidad(self, viejo, nuevo):
        """Cambia la denominación de una unidad (renglón «Total de la actividad») en el libro y en
        la base sintéticos, para armar bloques «Suma de …» (SINTÉTICOS)."""
        for ruta in (self.libro, self.base):
            wb = load_workbook(ruta)
            for ws in wb.worksheets:
                for fila in ws.iter_rows(min_row=4, max_col=2):
                    if fila[1].value == viejo:
                        fila[1].value = nuevo
            wb.save(ruta)

    def test_industria_suma_aprobada(self):
        """Industria sin rector (contrato del #141): hoja Plantilla_quimica y primer bloque «Suma
        de las N clases» en el renglón «Total de la actividad». Sale APROBADA y la unidad del
        agregado es «Suma de»."""
        self.renombrar_unidad("Rama 9999 Industria sintética", "Suma de las 2 clases (SINTÉTICO)")
        wl = load_workbook(self.libro)
        wl["Plantilla_9999"].title = "Plantilla_quimica"
        wl.save(self.libro)
        res = rv.revisar(self.base, self.libro)
        self.assertEqual(res["hoja_plantilla"], "Plantilla_quimica")
        self.assertEqual(res["veredicto"], "APROBADA", res["errores"][:3])
        self.assertIn("Suma de", {c["unidad"] for c in res["celdas"]})
        self.assertEqual(len(res["celdas"]), 3 * 8 * 48)

    def test_dos_unidades_suma_de_es_error(self):
        """Si otra unidad también empieza con «Suma de», el revisor no la pisa en silencio: ERROR
        (revisión de Alejandro al #145; antes 42 renglones pasaban a 35 sin aviso)."""
        self.renombrar_unidad("Rama 9999 Industria sintética", "Suma de las 2 clases (SINTÉTICO)")
        self.renombrar_unidad("Clase 999901 Clase sintética uno", "Suma de otra cosa (SINTÉTICO)")
        res = rv.revisar(self.base, self.libro)
        self.assertEqual(res["veredicto"], "NO USAR")
        repetidos = [e for e in res["errores"] if "ya apareció en la fila" in e]
        self.assertTrue(any(e.startswith("Base,") for e in repetidos), res["errores"][:3])
        self.assertTrue(any(e.startswith("Plantilla (") for e in repetidos), res["errores"][:3])

    def test_estrato_repetido_es_error(self):
        def cambio(wb):
            ws = wb.active
            ws.cell(fila_de(ws, "9999", "3 a 5"), 3).value = "Hasta 2"
        self.modificar(cambio)
        res = rv.revisar(self.base, self.libro)
        self.assertEqual(res["veredicto"], "NO USAR")
        self.assertTrue(any("«Hasta 2» ya apareció" in e for e in res["errores"]), res["errores"][:3])

    def test_reporte(self):
        res = rv.revisar(self.base, self.libro)
        ruta = self.dir / "Revision.xlsx"
        rv.escribir_reporte(res, ruta)
        wb = load_workbook(ruta)
        self.assertEqual(wb.sheetnames, ["Resumen", "Problemas", "Celdas"])
        self.assertEqual(wb["Resumen"]["B1"].value, "APROBADA")
        self.assertEqual(wb["Celdas"].max_row, 1 + len(res["celdas"]))


class NombreDeLaPlantilla(unittest.TestCase):
    """Qué hojas cuentan como plantilla: código SCIAN de 2 a 6 dígitos (sector, subsector, rama o
    clase: Construcción 23, Mensajería 492) o clave de una industria del catálogo."""

    def test_codigos_y_claves(self):
        for nombre in ("Plantilla_3231", "Plantilla_23", "Plantilla_492", "Plantilla_325110",
                       "plantilla_quimica", "Plantilla_grafica"):
            self.assertTrue(rv.es_plantilla(nombre), nombre)
        for nombre in ("Plantilla_3231_Porcentajes", "Plantilla_quimica_Porcentajes",
                       "Plantilla_1", "Plantilla_1234567", "Plantilla_noexiste", "Valores_37"):
            self.assertFalse(rv.es_plantilla(nombre), nombre)


if __name__ == "__main__":
    unittest.main()
