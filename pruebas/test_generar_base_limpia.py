# -*- coding: utf-8 -*-
"""Pruebas (unittest) de generar_base_limpia.py (PLAN_EQUIPO.md 6.4, reglas a a g).

Usa un LIBRO SINTÉTICO, escrito en una carpeta temporal: cifras inventadas, no son datos del
INEGI. Imita el acomodo de la hoja Plantilla_3231 (sin renglón en blanco entre unidades, un
renglón extra "0 a 10" por unidad, textos "Solo en 0 a 10", "Solo a nivel rama" y "No
disponible", ceros reales y columnas de control) con un código que no existe (9999). Los
encabezados se copian, solo leyendo, de la hoja de Calzado de datos/VariablesCE
Requeridas_02NOV25.xlsx, que es el formato que la base tiene que respetar. Nada se escribe en
datos/ ni en resultados/.

Desde la raíz del proyecto:  python -m unittest pruebas.test_generar_base_limpia
"""
import hashlib
import shutil
import sys
import tempfile
import unittest
import zipfile
from datetime import date
from pathlib import Path

from openpyxl import Workbook, load_workbook

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ))
import generar_base_limpia as gbl  # noqa: E402

REF = gbl.REFERENCIA
FECHA = date(2026, 11, 12)
TITULO = "Industria sintética de prueba (SCIAN 9999)"
ESTRATOS = ["Total de la actividad", "Hasta 2", "3 a 5", "De 6 a 10", "De 11 a   50",
            "De 51 a 250", "De 251 y más", "0 a 10 (Hasta 2 + 3 a 5 + 6 a 10)"]
MICRO = {"Hasta 2", "3 a 5", "De 6 a 10"}
GRANDES = {"De 11 a   50", "De 51 a 250", "De 251 y más"}
INFORMALIDAD = (8, 11, 12, 13)          # H, K, L, M
TEMAS_RAMA = range(14, 52)              # N a AY: discapacidad, TIC, internet, financiamiento
VARIABLES = range(4, 52)                # D a AY


def huella(ruta):
    return hashlib.sha256(Path(ruta).read_bytes()).hexdigest()


def libro_sintetico(ruta, codigo="9999", titulo=TITULO, modificar=None):
    """Libro sintético con la hoja Plantilla_<codigo>: rama + dos clases; la segunda con sus
    estratos de 11 o más "No disponible". Cifras sin ceros salvo la informalidad de los
    estratos de 11 o más (cero real)."""
    ref = load_workbook(REF)["Calzado"]
    wb = Workbook()
    wb.active.title = "Notas"
    wb["Notas"]["A1"] = "LIBRO SINTÉTICO DE PRUEBA: cifras inventadas, no son datos del INEGI."
    ws = wb.create_sheet(f"Plantilla_{codigo}")
    for r in (1, 2, 3):
        for c in range(1, 52):
            if type(ref.cell(r, c)).__name__ != "MergedCell":
                ws.cell(r, c).value = ref.cell(r, c).value
    for rango in ref.merged_cells.ranges:
        ws.merge_cells(str(rango))
    ws.cell(1, 2).value = titulo
    ws.cell(3, 53).value = "Fila en Valores_Informalidad"
    ws.cell(3, 56).value = "Comprobación: celdas con error (debe dar 0)"
    unidades = [(f"Rama {codigo} Industria sintética", "rama"),
                (f"Clase {codigo}01 Clase sintética uno", "clase"),
                (f"Clase {codigo}02 Clase sintética con estratos agrupados", "agrupada")]
    r = 4
    for denom, tipo in unidades:
        for est in ESTRATOS:
            if est == ESTRATOS[0]:
                ws.cell(r, 2).value = denom
            ws.cell(r, 3).value = est
            for c in VARIABLES:
                v = r * 1000 + c + (0.5 if c in (6, 7) else 0)
                if tipo != "rama" and c in TEMAS_RAMA:
                    v = "Solo a nivel rama"
                elif est in MICRO and (c in INFORMALIDAD or c in TEMAS_RAMA):
                    v = "Solo en 0 a 10"
                elif tipo == "agrupada" and est in GRANDES:
                    v = "No disponible"
                elif est in GRANDES and c in INFORMALIDAD:
                    v = 0
                ws.cell(r, c).value = v
            ws.cell(r, 53).value = r
            ws.cell(r, 56).value = 0
            r += 1
    if modificar:
        modificar(ws)
    wb.save(ruta)
    return ruta


def fila_de(ws, codigo, estrato):
    """Fila de la base con ese estrato dentro del bloque de la unidad `codigo`."""
    unidad = None
    for r in range(4, ws.max_row + 1):
        if ws.cell(r, 2).value is not None:
            unidad = str(ws.cell(r, 2).value).split()[1]
        if unidad == codigo and ws.cell(r, 3).value == estrato:
            return r
    return None


@unittest.skipUnless(REF.is_file(), f"falta la base de referencia {REF}")
class PruebaBaseLimpia(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp(prefix="prueba_base_limpia_"))
        self.salida = self.tmp / "salida"

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def generar(self, clave="Prueba", **kw):
        libro = libro_sintetico(self.tmp / "libro_sintetico.xlsx", **kw)
        return libro, gbl.generar(libro, clave, carpeta_salida=self.salida, fecha=FECHA)

    def falla(self, texto, clave="Prueba", **kw):
        libro = libro_sintetico(self.tmp / "libro_sintetico.xlsx", **kw)
        with self.assertRaises(gbl.BaseNoGenerada) as cm:
            gbl.generar(libro, clave, carpeta_salida=self.salida, fecha=FECHA)
        self.assertTrue(any(texto in p for p in cm.exception.problemas),
                        f"se esperaba '{texto}' en: {cm.exception.problemas}")
        self.assertEqual(list(self.salida.glob("*.xlsx")) if self.salida.exists() else [], [],
                         "con un error no debe quedar ningún archivo")
        return cm.exception.problemas

    # ---------------------------------------------------------- caso completo
    def test_base_completa(self):
        libro = libro_sintetico(self.tmp / "libro_sintetico.xlsx")
        antes = huella(libro)
        res = gbl.generar(libro, "Prueba", carpeta_salida=self.salida, fecha=FECHA)
        self.assertEqual(huella(libro), antes, "el libro no debe cambiar")
        self.assertEqual(res["sha256"], antes)
        # regla g: nombre fijo; sin temporales
        self.assertEqual(res["destino"].name, "VariablesCE_Prueba_2026-11-12.xlsx")
        self.assertEqual(sorted(p.name for p in self.salida.iterdir()), [res["destino"].name])
        wb = load_workbook(res["destino"])
        # regla a: una hoja con la clave; encabezados de Calzado; título de la plantilla
        self.assertEqual(wb.sheetnames, ["Prueba"])
        ws = wb["Prueba"]
        ref = load_workbook(REF)["Calzado"]
        self.assertEqual(ws.cell(1, 2).value, TITULO)
        for r in (2, 3):
            for c in range(1, 52):
                self.assertEqual(ws.cell(r, c).value, ref.cell(r, c).value, f"{r},{c}")
        self.assertEqual({str(m) for m in ws.merged_cells.ranges},
                         {str(m) for m in ref.merged_cells.ranges})
        self.assertEqual(gbl.validar_estructura(ws), [])
        # reglas b, c y e: solo números o vacío en D:AY; nada después de AY; sin fórmulas
        for fila in ws.iter_rows(min_row=4):
            for celda in fila:
                if celda.value is None:
                    continue
                self.assertLessEqual(celda.column, 51, celda.coordinate)
                if celda.column >= 4:
                    self.assertIsInstance(celda.value, (int, float), celda.coordinate)
        # regla c (17 nov 2026): el renglón "0 a 10" se escribe como "0 a 10", solo con las
        # columnas cuyas tres micro dicen "Solo en 0 a 10" más D (unidades económicas)
        estratos = [ws.cell(r, 3).value for r in range(4, ws.max_row + 1)]
        self.assertEqual(estratos.count("0 a 10"), 3)
        self.assertFalse(any(str(e).startswith("0 a 10 (") for e in estratos if e))
        self.assertEqual(len(res["cero_a_diez"]), 3)
        r = fila_de(ws, "9999", "0 a 10")
        con_cifra = {c for c in VARIABLES if ws.cell(r, c).value is not None}
        self.assertEqual(con_cifra, {4} | set(INFORMALIDAD) | set(TEMAS_RAMA))
        self.assertEqual(ws.cell(r, 4).value, 11 * 1000 + 4)        # fila 11 del libro, columna D
        for codigo in ("999901", "999902"):                         # temas solo de rama: no van
            r = fila_de(ws, codigo, "0 a 10")
            self.assertEqual({c for c in VARIABLES if ws.cell(r, c).value is not None},
                             {4} | set(INFORMALIDAD))
        # bloques separados por un renglón en blanco, como en Calzado (la plantilla no los trae)
        self.assertEqual(ws.cell(12, 3).value, None)
        self.assertTrue(str(ws.cell(13, 2).value).startswith("Clase 999901"))
        # regla d: los tres estratos "No disponible" de la 999902 no se escriben
        for est in GRANDES:
            self.assertIsNone(fila_de(ws, "999902", est))
        self.assertEqual(sorted(e for c, e, _ in res["omitidos"]), sorted(GRANDES))
        self.assertIsNotNone(fila_de(ws, "999902", "Hasta 2"))
        # regla f: el cero real es 0 numérico; el texto deja la celda vacía
        r = fila_de(ws, "9999", "De 11 a   50")
        self.assertEqual(ws.cell(r, 8).value, 0)
        self.assertIsInstance(ws.cell(r, 8).value, int)
        r = fila_de(ws, "999901", "Hasta 2")
        self.assertIsNone(ws.cell(r, 8).value)    # "Solo en 0 a 10"
        self.assertIsNone(ws.cell(r, 20).value)   # "Solo a nivel rama"
        self.assertEqual(ws.cell(r, 4).value, 13 * 1000 + 4)
        # conteos: rama 48 + 3×6 + 3×48; clase 10 + 3×6 + 3×10; agrupada 10 + 3×6; más los
        # renglones "0 a 10": rama 1 + 4 + 38, cada clase 1 + 4
        self.assertEqual(res["cifras"], 210 + 58 + 28 + 43 + 5 + 5)
        self.assertEqual(res["ceros"], 12 + 12)
        self.assertEqual(res["control"], ["BA «Fila en Valores_Informalidad»",
                                          "BD «Comprobación: celdas con error (debe dar 0)»"])
        self.assertEqual(res["vacios"], [])
        self.assertIn("no se comprobó", res["catalogo"])
        self.assertFalse(res["reemplazado"])
        # segunda corrida el mismo día: se reemplaza y se avisa
        res2 = gbl.generar(libro, "Prueba", carpeta_salida=self.salida, fecha=FECHA)
        self.assertTrue(res2["reemplazado"])

    def test_vacio_sin_explicacion_es_aviso(self):
        def vaciar(ws):
            ws.cell(8, 4).value = None
        _, res = self.generar(modificar=vaciar)
        self.assertEqual([c for _, _, c in res["vacios"]], ["D8"])
        ws = load_workbook(res["destino"])["Prueba"]
        self.assertIsNone(ws.cell(fila_de(ws, "9999", "De 11 a   50"), 4).value)

    def test_cifra_con_17_digitos(self):
        # Excel guarda a veces 17 cifras significativas (ruido de una suma); openpyxl escribe
        # 16. No es un error: se guarda el valor de 16 cifras y la consola lo lista. El libro
        # sintético lo guarda openpyxl, así que el valor de 17 cifras se pone directo en el
        # XML de la hoja, como lo dejaría Excel.
        valor = 38274.626000000004
        libro = libro_sintetico(self.tmp / "libro_sintetico.xlsx",
                                modificar=lambda ws: setattr(ws.cell(9, 6), "value", 38274.626))
        miembros = {}
        with zipfile.ZipFile(libro) as z:
            for nombre in z.namelist():
                miembros[nombre] = z.read(nombre)
        hoja = "xl/worksheets/sheet2.xml"
        self.assertIn(b'<c r="F9" t="n"><v>38274.626</v>', miembros[hoja])
        miembros[hoja] = miembros[hoja].replace(b'<c r="F9" t="n"><v>38274.626</v>',
                                                f'<c r="F9" t="n"><v>{valor!r}</v>'.encode())
        with zipfile.ZipFile(libro, "w", zipfile.ZIP_DEFLATED) as z:
            for nombre, datos in miembros.items():
                z.writestr(nombre, datos)
        res = gbl.generar(libro, "Prueba", carpeta_salida=self.salida, fecha=FECHA)
        self.assertEqual([(c, v) for c, _, _, v in res["digito17"]], [("9999", valor)])
        ws = load_workbook(res["destino"])["Prueba"]
        self.assertEqual(ws.cell(fila_de(ws, "9999", "De 51 a 250"), 6).value, 38274.626)

    # ---------------------------------------------------------- lo que detiene
    def test_texto_desconocido(self):
        self.falla("que no es uno de los motivos",
                   modificar=lambda ws: setattr(ws.cell(5, 4), "value", "n.d."))

    def test_numero_como_texto(self):
        self.falla("escrito como texto",
                   modificar=lambda ws: setattr(ws.cell(4, 5), "value", "1 234"))

    def test_error_de_excel(self):
        self.falla("error de Excel",
                   modificar=lambda ws: setattr(ws.cell(4, 6), "value", "#N/A"))

    def test_formula_sin_valor_calculado(self):
        # openpyxl no calcula: la fórmula queda sin valor guardado, como un libro que no se
        # abrió en Excel después de cambiarlo.
        self.falla("sin valor calculado",
                   modificar=lambda ws: setattr(ws.cell(4, 4), "value", "=1+1"))

    def test_estrato_desconocido(self):
        self.falla("no existe en la referencia",
                   modificar=lambda ws: setattr(ws.cell(10, 3), "value", "De 501 y más"))

    def test_estrato_repetido(self):
        self.falla("está repetido",
                   modificar=lambda ws: setattr(ws.cell(6, 3), "value", "Hasta 2"))

    def test_total_sin_cifras(self):
        def sin_total(ws):
            for c in VARIABLES:
                ws.cell(12, c).value = "No disponible"
        self.falla("no tiene ninguna cifra", modificar=sin_total)

    def test_falta_una_columna(self):
        self.falla("falta la columna",
                   modificar=lambda ws: setattr(ws.cell(3, 20), "value", None))

    def test_datos_sin_unidad_ni_estrato(self):
        self.falla("no dice a qué unidad",
                   modificar=lambda ws: setattr(ws.cell(40, 4), "value", 5))

    def test_titulo_de_otra_industria(self):
        self.falla("es el mismo de la pestaña", titulo="Industria del calzado")

    def test_catalogo_con_otros_codigos(self):
        self.falla("que no están", clave="Calzado")

    def test_codigo_del_catalogo_con_otra_clave(self):
        self.falla("revisa --industria", codigo="3162")

    def test_clave_invalida(self):
        self.falla("nombre de pestaña", clave="Gra/fica")

    def test_nunca_escribe_en_datos(self):
        libro = libro_sintetico(self.tmp / "libro_sintetico.xlsx")
        destino = gbl.DATOS / "_no_debe_existir_base_limpia"
        with self.assertRaises(gbl.BaseNoGenerada) as cm:
            gbl.generar(libro, "Prueba", carpeta_salida=destino, fecha=FECHA)
        self.assertTrue(any("datos/" in p for p in cm.exception.problemas))
        self.assertFalse(destino.exists())


if __name__ == "__main__":
    unittest.main()
