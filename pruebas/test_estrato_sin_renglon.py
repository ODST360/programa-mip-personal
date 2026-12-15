# -*- coding: utf-8 -*-
"""Pruebas de la decisión D3 (Alejandro, 14 dic 2026): un estrato SIN renglón en la base sigue
la regla del #152 (motores/generar_indicadores_SELECTOR.py, sección 3-bis,
completar_estratos_vacios). Caso que la originó: Gráfica, clase 323120, sin «De 11 a 50»,
«De 51 a 250» ni «De 251 y más» (el INEGI los agrupa por confidencialidad; la base limpia no
escribe un renglón sin ninguna cifra, generar_base_limpia.py regla d). Antes, graficas_ce
se detenía con KeyError en siete PNG de esa clase.

Regla: el motor agrega el renglón ausente, vacío, y le aplica la misma prueba de cuadre. Si
los estratos presentes suman el Total en unidades, personal y producción, vale 0 (sin unidades:
«—», fuera de las gráficas y la frase «Esta clase de actividad no tiene unidades económicas…»).
Si no suman, queda faltante: celdas en blanco, barra vacía con su nota y oración [PENDIENTE].

Casos SINTÉTICOS (códigos 9998…, cifras inventadas), del motor a los PNG y a la frase del Word;
y Gráfica 323120 con la base REAL de datos/ (se omite si no está; su SHA-256 no cambia).

Desde la raíz del proyecto:
    python -m unittest pruebas.test_estrato_sin_renglon
"""
import contextlib
import glob
import hashlib
import io
import os
import shutil
import sys
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ / "motores"))
sys.path.insert(0, str(RAIZ))
import generar_indicadores_SELECTOR as motor  # noqa: E402
import graficas_ce  # noqa: E402
from word import censos as word_censos  # noqa: E402

TOTAL = "Total de la actividad"
MEDIANAS, GRANDES = "De 51 a 250", "De 251 y más"
ONCE_O_MAS = motor.STRATA[3:]

# (unidades, personal, producción) por estrato. A: los seis estratos. B: sin renglón de 51 a 250
# ni de 251 y más, y los cuatro presentes suman su Total (cuadra: sin medianas ni grandes).
# C: solo las micro, que suman 10 de 14 unidades (no cuadra, como 323120: 376 de 400).
A = {"Hasta 2": (10, 12, 300), "3 a 5": (9, 30, 2000), "De 6 a 10": (8, 55, 5000),
     "De 11 a 50": (20, 600, 120000), MEDIANAS: (3, 250, 30000), GRANDES: (1, 400, 90000)}
B = {"Hasta 2": (5, 6, 100), "3 a 5": (4, 14, 400), "De 6 a 10": (2, 15, 900),
     "De 11 a 50": (1, 20, 1500)}
C = {"Hasta 2": (6, 8, 200), "3 a 5": (3, 11, 300), "De 6 a 10": (1, 7, 500)}
C_OCULTO = {"De 11 a 50": (4, 34, 1000)}        # lo que no publica la base: solo cuenta en la rama


def suma(*partes):
    out = {}
    for p in partes:
        for e, v in p.items():
            out[e] = tuple(a + b for a, b in zip(out.get(e, (0, 0, 0)), v))
    return out


def total(p):
    return tuple(sum(v[i] for v in p.values()) for i in range(3))


def cifras(ue, personal, prod):
    """Renglón con todas las columnas que lee el motor: las tres del cuadre, mujeres = personal
    y 1 en las demás (0 en hombres informales, para que cuadre la identidad de informales)."""
    c = {k: 1 for k in motor.CAMPOS_ABSOLUTOS}
    c.update(ue=ue, personal=personal, prod=prod, mujeres=personal, hombres=0, inf_hom=0)
    return c


def hoja(bloques):
    """Hoja con la estructura de la base. `bloques` = [(denominación, Total, {estrato: cifras})];
    un estrato que no está en el diccionario NO tiene renglón."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Sintetica"
    ws.cell(1, 2, "Industria sintética 9998")
    r = 4
    for denom, tot, estratos in bloques:
        renglones = [(TOTAL, tot)] + [(e, estratos[e]) for e in motor.STRATA if e in estratos]
        for i, (e, v) in enumerate(renglones):
            ws.cell(r, motor.C["denom"], denom if i == 0 else None)
            ws.cell(r, motor.C["estrato"], e)
            c = cifras(*v)
            for k in motor.CAMPOS_ABSOLUTOS:
                ws.cell(r, motor.C[k], c[k])
            for col, _ in motor.TECH_COLS + motor.SOURCE_COLS:
                ws.cell(r, col, 1)
            r += 1
        r += 1
    return ws


RAMA = suma(A, B, C, C_OCULTO)
BLOQUES = [("Rama 9998 Sintética", total(RAMA), RAMA),
           ("Clase 999801 Sintética completa", total(A), A),
           ("Clase 999802 Sintética sin medianas ni grandes", total(B), B),
           ("Clase 999803 Sintética confidencial", total(suma(C, C_OCULTO)), C)]


def leer():
    return motor.read_blocks_ws(hoja(BLOQUES), "Sintetica")[2]


def renglon(b, e):
    return next(r for r in b["rows"] if motor.norm(r["estrato"]) == e)


class LecturaSintetica(unittest.TestCase):

    @classmethod
    def setUpClass(cls):
        cls.rama, cls.a, cls.b, cls.c = leer()

    def test_los_bloques_traen_los_seis_estratos_en_orden(self):
        for blk in (self.rama, self.a, self.b, self.c):
            self.assertEqual([motor.norm(r["estrato"]) for r in blk["rows"]], [TOTAL] + motor.STRATA)
        self.assertNotIn("estratos_sin_renglon", self.a)

    def test_sin_renglon_que_cuadra_vale_cero(self):
        self.assertEqual(self.b["estratos_sin_renglon"], [MEDIANAS, GRANDES])
        for e in (MEDIANAS, GRANDES):
            r = renglon(self.b, e)
            self.assertTrue(all(r[k] == 0 for k in motor.CAMPOS_ABSOLUTOS), e)
            self.assertEqual(motor.pct_estrato(r, r["digital_si"], r["ue"]), motor.MARCA_NO_APLICABLE)
        self.assertEqual([(e, f) for e, f, _c in self.b["estratos_vacios_cero"]],
                         [(MEDIANAS, None), (GRANDES, None)])
        self.assertNotIn("estratos_vacios_sin_cero", self.b)
        nota = motor.nota_estratos_vacios_cero(self.b)[0]
        self.assertIn("la base no trae el renglón y los demás estratos suman el Total", nota)
        self.assertEqual(motor._concentracion_tamanos(self.b["rows"])[2], "medianas; grandes")

    def test_sin_renglon_que_no_cuadra_queda_faltante(self):
        self.assertEqual(self.c["estratos_sin_renglon"], ONCE_O_MAS)
        for e in ONCE_O_MAS:
            r = renglon(self.c, e)
            self.assertTrue(all(r[k] is None for k in motor.CAMPOS_ABSOLUTOS), e)
            self.assertIsNone(motor.pct_estrato(r, r["digital_si"], r["ue"]))
        self.assertNotIn("estratos_vacios_cero", self.c)
        motivos = {m for _e, _f, m in self.c["estratos_vacios_sin_cero"]}
        self.assertEqual(motivos, {"los demás estratos suman 10 de unidades económicas y el Total es "
                                   "14 (comparados con 3 decimales)"})
        # Sus celdas no se avisan una por una: un aviso por estrato (verificar_ce).
        self.assertFalse([v for v in self.c["vacios"] if v[2] in ONCE_O_MAS])
        self.assertEqual(motor._concentracion_tamanos(self.c["rows"]), (None, None, None))
        self.assertIsNone(motor._estratos_con_unidades(self.c["rows"]))


class CadenaSintetica(unittest.TestCase):
    """Del motor a los 12 Excel, los PNG por clase, la hoja Oraciones y la frase del Word."""

    @classmethod
    def setUpClass(cls):
        cls.dir = tempfile.mkdtemp(prefix="prueba_sin_renglon_")
        previo = os.getcwd()
        os.chdir(cls.dir)
        try:
            with contextlib.redirect_stdout(io.StringIO()):     # el motor imprime sus avisos
                cls.files, _z, cls.verif = motor.procesar_industria(leer(), "Industria sintética 9998",
                                                                    "Sint")
                cls.generados, cls.avisos, cls.datos = graficas_ce.generar_graficas_ce(cls.files)
        finally:
            os.chdir(previo)
        wb = load_workbook(Path(cls.dir) / cls.files[0], data_only=True)
        ws = wb[motor.HOJA_ORACIONES]
        cls.oraciones = {ws.cell(r, 2).value: ws.cell(r, 3).value for r in range(1, ws.max_row + 1)
                         if ws.cell(r, 2).value}

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.dir, ignore_errors=True)

    def test_verificacion_sin_errores_y_un_aviso_por_estrato(self):
        self.assertEqual(self.verif["errores"], [])
        avisos = [m for m in self.verif["datos"] if "999803" in m and "la base no trae el renglón" in m]
        self.assertEqual(len(avisos), 3, avisos)
        self.assertFalse([m for m in self.verif["datos"] if "no trae el estrato" in m])

    def test_graficas_sin_keyerror(self):
        self.assertFalse([a for a in self.avisos if "KeyError" in a], self.avisos)
        for cod in ("999801", "999802", "999803"):
            self.assertIn(f"ce01_tamano_{cod}.png", self.generados)
            self.assertIn(f"ce10_sexo_estrato_{cod}.png", self.generados)

    def test_estrato_sin_unidades_fuera_de_las_graficas(self):
        self.assertEqual(self.datos["01_999802"]["estratos"], motor.STRATA[:4])
        self.assertEqual(self.datos["10_999802"]["etiquetas"], ["Total"] + motor.STRATA[:4])

    def test_estrato_faltante_sin_barra(self):
        """No cuadra: la columna va sin barra ni cifra (y con la nota al pie): decir que la clase
        solo tiene micro sería falso."""
        d = self.datos["01_999803"]
        self.assertEqual(d["estratos"], motor.STRATA)
        self.assertEqual(d["Unidades económicas"][3:], [None, None, None])
        self.assertEqual(self.datos["10_999803"]["Mujeres"][4:], [None, None, None])

    def test_oraciones_y_frase_de_la_maqueta(self):
        o = self.oraciones
        self.assertEqual(o["Tamaños sin unidades económicas (999802)"], "medianas; grandes")
        frase = word_censos.oracion_tamano_unidad(
            o["Unidad (999802)"], o["Tamaños que concentran (999802)"],
            o["Concentra también el personal ocupado (999802)"],
            o["Tamaños sin unidades económicas (999802)"])
        self.assertTrue(frase.endswith("Esta clase de actividad no tiene unidades económicas "
                                       "medianas ni grandes."), frase)
        for rot in ("Tamaños que concentran", "Concentra también el personal ocupado",
                    "Tamaños sin unidades económicas",
                    "Estratos con menor participación de mujeres que de hombres"):
            self.assertIsNone(o[f"{rot} (999803)"], rot)        # el Word pone [PENDIENTE]


BASE_GRAFICA = sorted(glob.glob(str(RAIZ / "datos" / "VariablesCE_Grafica*.xlsx")))


@unittest.skipUnless(BASE_GRAFICA, "OMITIDA: no hay base VariablesCE_Grafica*.xlsx en datos/")
class Grafica323120(unittest.TestCase):

    def test_323120_tres_estratos_faltantes(self):
        ruta = BASE_GRAFICA[-1]
        huella = hashlib.sha256(Path(ruta).read_bytes()).hexdigest()
        wb = load_workbook(ruta, data_only=True)
        blocks = motor.read_blocks_ws(wb["Grafica"], "Grafica")[2]
        b = next(x for x in blocks if "323120" in x["title"])
        self.assertEqual(b["estratos_sin_renglon"], ONCE_O_MAS)
        self.assertNotIn("estratos_vacios_cero", b)
        (_e, _f, motivo), = {(None, None, m) for _e, _f, m in b["estratos_vacios_sin_cero"]}
        self.assertIn("suman 376 de unidades económicas y el Total es 400", motivo)
        for e in ONCE_O_MAS:
            self.assertIsNone(renglon(b, e)["ue"])
        self.assertEqual(motor._concentracion_tamanos(b["rows"]), (None, None, None))
        # Los demás bloques de la base no cambian: traen sus seis renglones.
        for x in blocks:
            if x is not b:
                self.assertNotIn("estratos_sin_renglon", x)
        self.assertEqual(hashlib.sha256(Path(ruta).read_bytes()).hexdigest(), huella)


if __name__ == "__main__":
    unittest.main()
