# -*- coding: utf-8 -*-
"""Pruebas de la decisión D3 (Alejandro, 14 dic 2026): un estrato SIN renglón en la base sigue
la regla del #152 (motores/generar_indicadores_SELECTOR.py, sección 3-bis,
completar_estratos_vacios). Caso que la originó: Gráfica, clase 323120, sin «De 11 a 50»,
«De 51 a 250» ni «De 251 y más» (la base de la tutora los marca «No disponible»; la base limpia no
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
import re
import shutil
import sys
import tempfile
import unittest
from pathlib import Path

from docx import Document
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
# C: solo las micro, que suman 10 de 69 unidades (no cuadra, como 323120: 376 de 400).
A = {"Hasta 2": (10, 12, 300), "3 a 5": (9, 30, 2000), "De 6 a 10": (8, 55, 5000),
     "De 11 a 50": (20, 600, 120000), MEDIANAS: (3, 250, 30000), GRANDES: (1, 400, 90000)}
B = {"Hasta 2": (5, 6, 100), "3 a 5": (4, 14, 400), "De 6 a 10": (2, 15, 900),
     "De 11 a 50": (1, 20, 1500)}
C = {"Hasta 2": (6, 8, 200), "3 a 5": (3, 11, 300), "De 6 a 10": (1, 7, 500)}
# Lo que no publica la base (el peso de las confidenciales de C): solo cuenta en su Total y en la
# rama. Cifras elegidas para que no choquen con ninguna otra del libro (59, 377, 2468.135).
C_OCULTO = {"De 11 a 50": (59, 377, 2468.135)}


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
        # Sin cifras: suma y Total juntos dejarían despejar lo confidencial.
        self.assertEqual(motivos, {"los demás estratos no suman el Total de unidades económicas "
                                   "(comparados con 3 decimales)"})
        # Sus celdas no se avisan una por una: un aviso por estrato (verificar_ce).
        self.assertFalse([v for v in self.c["vacios"] if v[2] in ONCE_O_MAS])
        self.assertEqual(motor._concentracion_tamanos(self.c["rows"]), (None, None, None))
        self.assertIsNone(motor._estratos_con_unidades(self.c["rows"]))


def bloque_a_mano(renglones, no_reconocidos=()):
    """Bloque con `renglones` = [(estrato, (unidades, personal, producción))] puestos TAL CUAL en
    b["rows"], incluso «0 a 10» o «Estratos Agrupados», que read_blocks_ws deja aparte: así llega
    un bloque armado por otro programa (revisión de Lázaro al #168, 15 dic 2026)."""
    rows = []
    for e, v in renglones:
        r = {"estrato": e, "grupo": motor.group_for(e)}
        r.update(cifras(*v))
        r["tech"] = [1] * len(motor.TECH_COLS)
        r["sources"] = [1] * len(motor.SOURCE_COLS)
        rows.append(r)
    return {"rows": rows, "vacios": [], "no_reconocidos": list(no_reconocidos)}


class RenglonFueraDeStrata(unittest.TestCase):
    """Antes, completar_estratos_vacios se detenía con ValueError al ordenar con STRATA.index si
    el bloque traía un renglón fuera de STRATA y le faltaba algún estrato."""

    def test_0a10_sin_estratos_de_11_o_mas(self):
        """Total + «0 a 10» (376 de 400 unidades, como 323120) sin 11 o más: se agregan solo los
        tres de 11 o más, después de «0 a 10»; no suman el Total y quedan faltantes."""
        b = motor.completar_estratos_vacios(
            bloque_a_mano([(TOTAL, (400, 900, 5000)), (motor.ESTRATO_0A10, (376, 700, 3000))]))
        self.assertEqual([motor.norm(r["estrato"]) for r in b["rows"]], [TOTAL] + motor.STRATA_0A10)
        self.assertEqual(b["estratos_sin_renglon"], ONCE_O_MAS)
        self.assertEqual(renglon(b, motor.ESTRATO_0A10)["ue"], 376)
        for e in ONCE_O_MAS:
            self.assertIsNone(renglon(b, e)["ue"], e)
        self.assertEqual([e for e, _f, _m in b["estratos_vacios_sin_cero"]], ONCE_O_MAS)
        self.assertNotIn("estratos_vacios_cero", b)

    def test_estratos_agrupados_no_se_completan(self):
        """Total + «Hasta 2» + «Estratos Agrupados» (regla 4): no se agrega ningún estrato, ni con
        el renglón agrupado en b["rows"] ni en no_reconocidos (como lo deja read_blocks_ws)."""
        agrupado = "13) Estratos Agrupados"
        casos = {
            "en rows": bloque_a_mano([(TOTAL, (20, 90, 900)), ("Hasta 2", (5, 6, 100)),
                                      (agrupado, (15, 84, 800))]),
            "en no_reconocidos": bloque_a_mano([(TOTAL, (20, 90, 900)), ("Hasta 2", (5, 6, 100))],
                                               [("B9", agrupado)]),
        }
        for nombre, b in casos.items():
            with self.subTest(nombre):
                antes = [motor.norm(r["estrato"]) for r in b["rows"]]
                b = motor.completar_estratos_vacios(b)
                self.assertEqual([motor.norm(r["estrato"]) for r in b["rows"]], antes)
                self.assertNotIn("estratos_sin_renglon", b)
                self.assertNotIn("estratos_vacios_cero", b)
                self.assertNotIn("estratos_vacios_sin_cero", b)


def correr_cadena(cls, blocks, industria, corto):
    """Corre procesar_industria y generar_graficas_ce en una carpeta temporal y deja en `cls` los
    archivos, la verificación, los PNG, lo dibujado y lo que se imprimió en la consola."""
    cls.dir = tempfile.mkdtemp(prefix="prueba_sin_renglon_")
    previo = os.getcwd()
    os.chdir(cls.dir)
    consola = io.StringIO()
    try:
        with contextlib.redirect_stdout(consola):              # el motor imprime sus avisos
            cls.files, _z, cls.verif = motor.procesar_industria(blocks, industria, corto)
            cls.generados, cls.avisos, cls.datos = graficas_ce.generar_graficas_ce(cls.files)
    finally:
        os.chdir(previo)
    cls.consola = consola.getvalue()


# ---------------------------------------------------------------- confidencialidad
# Mismo enfoque que test_resto_no_se_escribe.py (revisión de Alejandro al #150 y al #157): lo que
# pesan juntos los estratos confidenciales (Total menos los estratos publicados) no se escribe en
# ninguna celda de ningún libro, ni en la VALIDACION_FORMULAS.docx, ni en lo dibujado en los PNG,
# ni en los avisos de la consola; ni como cifra ni como porcentaje (Lic., 10 dic 2026: no publicar
# ni dejar deducir lo protegido). Se sacan todos los números (las celdas numéricas con repr() y los
# números escritos dentro de los textos tal como se ven) y se comparan a 0, 1, 2, 3 y 4 decimales.
NUMERO = re.compile(r"(?<![\w.])-?\d[\d,]*(?:\.\d+)?(?![\w])")


def numeros_de_la_salida(carpeta, textos, dibujado):
    """[(origen, número como texto, es celda numérica)] de los .xlsx y .docx de `carpeta`, de los
    `textos` (avisos y consola) y de los valores `dibujado` en los PNG."""
    salida = []
    for ruta in sorted(Path(carpeta).rglob("*.xlsx")):
        for ws in load_workbook(ruta).worksheets:
            for fila in ws.iter_rows():
                for c in fila:
                    v = c.value
                    if v is None or isinstance(v, bool):
                        continue
                    origen = f"{ruta.name}!{ws.title}!{c.coordinate}"
                    if isinstance(v, (int, float)):
                        salida.append((origen, repr(v), True))
                    else:
                        salida += [(origen, m.replace(",", ""), False) for m in NUMERO.findall(str(v))]
    for ruta in sorted(Path(carpeta).rglob("*.docx")):
        doc = Document(ruta)
        parrafos = [p.text for p in doc.paragraphs] + [p.text for t in doc.tables for f in t.rows
                                                       for c in f.cells for p in c.paragraphs]
        for i, t in enumerate(parrafos):
            salida += [(f"{ruta.name}#{i}", m.replace(",", ""), False) for m in NUMERO.findall(t)]
    for i, t in enumerate(textos):
        salida += [(f"consola#{i}", m.replace(",", ""), False) for m in NUMERO.findall(t)]
    for clave, d in dibujado.items():
        for serie, vals in d.items():
            for v in vals if isinstance(vals, list) else []:
                if isinstance(v, (int, float)) and not isinstance(v, bool):
                    salida.append((f"PNG {clave} {serie}", repr(v), True))
    return salida


def coincide(valor, s):
    """True si el número escrito `s` es `valor`: exacto, o `valor` redondeado a los k decimales
    (1 a 4) con que está escrito. Un entero solo cuenta si es exacto (como en
    test_resto_no_se_escribe.py)."""
    if valor is None or abs(valor) < 1e-9:
        return False
    n = float(s)
    if abs(n - valor) < 1e-9 * max(1.0, abs(valor)):
        return True
    k = len(s.split(".")[1]) if "." in s else 0
    return 1 <= k <= 4 and round(valor, k) != 0 and abs(n - round(valor, k)) < 1e-9


def pesos_confidenciales(total, publicados):
    """{nombre: cifra} de lo que pesan los estratos confidenciales: Total menos los estratos
    publicados, en unidades, personal y producción, y su porcentaje del Total."""
    nombres = ("unidades", "personal", "producción")
    resto = [total[i] - sum(p[i] for p in publicados) for i in range(3)]
    out = dict(zip(nombres, resto))
    out.update({f"% {n}": r / t * 100 for n, r, t in zip(nombres, resto, total)})
    return out


class CadenaSintetica(unittest.TestCase):
    """Del motor a los 12 Excel, los PNG por clase, la hoja Oraciones y la frase del Word."""

    @classmethod
    def setUpClass(cls):
        correr_cadena(cls, leer(), "Industria sintética 9998", "Sint")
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

    def _numeros(self):
        return numeros_de_la_salida(self.dir, self.consola.splitlines(), self.datos)

    def test_lo_confidencial_no_se_escribe(self):
        pesos = pesos_confidenciales(total(suma(C, C_OCULTO)), list(C.values()))
        self.assertEqual(pesos["unidades"], 59)            # el caso es el que se quiere probar
        numeros = self._numeros()
        for nombre, valor in pesos.items():
            fugas = [o for o, s, _n in numeros if coincide(valor, s)]
            self.assertEqual(fugas, [], f"lo confidencial ({nombre}) aparece en la salida")

    def test_la_prueba_detecta_una_fuga(self):
        """Control: si alguien escribiera el resto (cifra o % a un decimal, en una celda o en un
        aviso), la prueba tiene que verlo."""
        pesos = pesos_confidenciales(total(suma(C, C_OCULTO)), list(C.values()))
        ruta = Path(self.dir) / self.files[0]
        for fuga in (pesos["unidades"], f"las confidenciales pesan {round(pesos['% unidades'], 1)} %",
                     round(pesos["% producción"], 4)):
            with self.subTest(fuga=fuga):
                wb = load_workbook(ruta)
                ws = wb[motor.HOJA_ORACIONES]
                fila = ws.max_row + 1
                ws.cell(fila, 1, fuga)
                wb.save(ruta)
                try:
                    numeros = self._numeros()
                    self.assertTrue(any(coincide(v, s) for v in pesos.values() for _o, s, _n in numeros),
                                    f"no detectó {fuga!r}")
                finally:
                    wb = load_workbook(ruta)
                    wb[motor.HOJA_ORACIONES].delete_rows(fila)
                    wb.save(ruta)


BASE_GRAFICA = sorted(glob.glob(str(RAIZ / "datos" / "VariablesCE_Grafica*.xlsx")))


@unittest.skipUnless(BASE_GRAFICA, "OMITIDA: no hay base VariablesCE_Grafica*.xlsx en datos/")
class Confidencial323120Real(unittest.TestCase):
    """Gráfica con la base REAL: lo que pesan los estratos de 11 o más de 323120 (Total menos las
    micro) no aparece en los 12 Excel, la VALIDACION_FORMULAS.docx, los PNG ni la consola. Tarda
    alrededor de un minuto."""

    @classmethod
    def setUpClass(cls):
        wb = load_workbook(BASE_GRAFICA[-1], data_only=True)
        industria, corto, blocks = motor.read_blocks_ws(wb["Grafica"], "Grafica")
        b = next(x for x in blocks if "323120" in x["title"])
        tot = tuple(b["rows"][0][k] for k in ("ue", "personal", "prod"))
        micro = [tuple(renglon(b, e)[k] for k in ("ue", "personal", "prod")) for e in motor.MICRO]
        cls.pesos = pesos_confidenciales(tot, micro)
        correr_cadena(cls, blocks, industria, corto)
        cls.numeros = numeros_de_la_salida(cls.dir, cls.consola.splitlines(), cls.datos)

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.dir, ignore_errors=True)

    def test_el_caso_es_323120(self):
        self.assertEqual(self.pesos["unidades"], 24)        # 400 del Total menos 376 de las micro

    def test_lo_confidencial_no_se_escribe(self):
        """Con cifras reales hay coincidencias que no son fuga: un porcentaje de OTRA unidad o de
        otro estrato que redondea igual (el personal de 251 y más de la rama 3231 es 24.0 % y el
        Total de 323120 tiene 6.0 % de unidades sin publicar; «De 6 a 10» trae un 6). Por eso
        aquí las cifras absolutas se buscan entre los enteros y los porcentajes solo entre los
        números escritos con decimales, y se descartan las celdas de porcentaje de las hojas
        finales de las demás unidades (bloques que no son 323120). La prueba sintética, sin
        coincidencias, no tiene estas excepciones."""
        fugas = []
        for nombre, valor in self.pesos.items():
            es_pct = nombre.startswith("%")
            for origen, s, numerica in self.numeros:
                if es_pct and "." not in s:
                    continue
                if not es_pct and "." in s and not s.endswith(".0") and numerica:
                    continue
                if coincide(valor, s) and not self._publicado_de_otra_unidad(origen):
                    fugas.append((nombre, origen))
        self.assertEqual(fugas, [])

    def _publicado_de_otra_unidad(self, origen):
        """True si `origen` es una celda numérica de un bloque que no es 323120 (la cifra o el
        porcentaje publicado de otra unidad). Se decide por el título del bloque más cercano hacia
        arriba en la misma columna o en la A, B o C. En los PNG, lo dibujado para otra unidad (la
        gráfica de la industria, «PNG 01 …», o la de otra clase)."""
        if origen.startswith("PNG "):
            return "323120" not in origen.split()[1]
        if "!" not in origen:
            return False
        nombre, hoja, celda = origen.split("!")
        if not hasattr(self, "_libros"):
            self._libros = {}
        ws = self._libros.setdefault(nombre, load_workbook(Path(self.dir) / nombre))[hoja]
        col = re.match(r"[A-Z]+", celda).group(0)
        fila = int(celda[len(col):])
        from openpyxl.utils import column_index_from_string
        c = column_index_from_string(col)
        for r in range(fila, 0, -1):
            for cc in sorted({1, 2, 3, max(1, c - 1), c}):
                t = ws.cell(r, cc).value
                if isinstance(t, str) and re.match(r"^(Clase|Rama)\s+\d", t.strip()):
                    return "323120" not in t
        return False

    def test_estratos_confidenciales_sin_cifra_en_png_y_oraciones(self):
        self.assertEqual(self.datos["01_323120"]["Unidades económicas"][3:], [None, None, None])
        self.assertEqual(self.datos["10_323120"]["Mujeres"][4:], [None, None, None])
        wb = load_workbook(Path(self.dir) / self.files[0], data_only=True)
        ws = wb[motor.HOJA_ORACIONES]
        o = {ws.cell(r, 2).value: ws.cell(r, 3).value for r in range(1, ws.max_row + 1)}
        self.assertIsNone(o["Tamaños que concentran (323120)"])
        self.assertIsNone(o["Estratos con menor participación de mujeres que de hombres (323120)"])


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
        self.assertIn("no suman el Total de unidades económicas", motivo)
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
