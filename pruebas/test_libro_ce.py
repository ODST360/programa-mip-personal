"""Pruebas de las hojas Fuente del libro de Censos (motores/libro_ce.py; diseño 9.60 a, PR #141:
§3 «Salida» y §4 paso 6 «Copiar los renglones a la hoja Fuente»).

Contrato de las hojas Fuente (PASO 45.2, 2 dic 2026), una hoja por cuadro, escrita por
libro_ce.escribir_fuente(libro, cuadro) a partir del Cuadro que entrega motores/tabulados_ce.py:

- Nombre: Fuente_37 (GENNCE24_02), Fuente_31 (FORINCE24_01), Fuente_22 (DISCNCE24_01),
  Fuente_80 (TICSNCE24_01), Fuente_25 (ECOMNCE24_02) y Fuente_18 (CREDNCE24_01); el número es el
  del archivo en la carpeta verificada de la tutora.
- Renglones: solo los que entrega el lector (Cuadro.unidades) para los códigos del catálogo, en el
  orden del tabulado (Renglon.fila). No se agrega, quita, suma ni corrige nada.
- Encabezados en las filas 1 a 6: las filas originales desde la primera no vacía después de la fila
  con el ID «Cuadro …» (la fila 5 en los seis tabulados) hasta la última no vacía antes de los
  datos, sin cambios. Si son menos de 6, las que sobran quedan vacías; si son más de 6, error
  (no se recorta).
- Datos desde la fila 7, en las mismas columnas que el tabulado y sin cambios, salvo lo que hace
  openpyxl al guardar (decisión de Alejandro, opción B del PASO 45.3, 2 dic 2026): los números
  quedan con 16 cifras significativas ("%.16g"; un decimal que necesita 17 pierde la última, y uno
  de valor entero, como 9.0, vuelve como entero) y un texto vacío '' queda como celda vacía. La
  función esperado(v) reproduce exactamente esa regla y las comparaciones son exactas contra ella,
  sin tolerancias.
- Una columna vacía y después «Fila origen» (= Renglon.fila, número escrito, no fórmula) en la
  columna última + 2; «última» es la última columna con contenido de los encabezados o los datos.
- Solo Fuente_37 y Fuente_31: «Código» y «Núm. estrato» en las dos columnas siguientes, con las
  fórmulas del libro manual de Gráfica ajustadas a cada fila. Los rótulos auxiliares, en la fila 6.
  Candado: si en algún renglón la fórmula de «Código» (columnas D, E y F) daría vacío (unidad de
  nivel Sector o Subsector), error y la hoja no se crea; la fórmula no se cambia.
- Un texto que empieza con «=» (encabezado o dato) se escribe como texto, no como fórmula.
- Sin la nota «Fuente: …» ni las filas de identificación y título del tabulado.

1. Casos SINTÉTICOS (rápidos; cuadros armados en memoria con las clases del lector, cifras
   inventadas): nombres de hojas, acomodo y relleno de encabezados, error con más de 6 filas,
   candado de «Código» vacío, textos con «=», datos según esperado(v) tras guardar y volver a
   abrir (con un decimal de 17 cifras, uno de valor entero y un estrato ''), orden del tabulado,
   Fila origen, fórmulas auxiliares solo en 37 y 31.
2. Datos REALES de Gráfica (solo si existe la carpeta de tabulados; si no, OMITIDA): las seis hojas
   generadas contra el libro manual IndustriaGrafica_3231_etapa2_final.xlsx (fijado por SHA-256).
   Carpeta: variable de entorno CE2024_TABULADOS o C:\\INEGI\\Industria_Grafica\\archivos_censos.
   Leer los seis cuadros toma unos 5 minutos.

Más abajo, las pruebas de Valores_Absolutos (8 dic 2026) y de Valores_Informalidad (9 dic 2026),
cada una con su contrato al principio de su sección. Cada cuadro real se lee una sola vez por
industria y por corrida (cuadros_reales).

No escribe en datos/, en la carpeta de tabulados ni en el libro de referencia: el libro generado
va a una carpeta temporal que se borra al terminar.

Desde la raíz del proyecto:
    python -m unittest pruebas.test_libro_ce
Solo los sintéticos:
    python -m unittest pruebas.test_libro_ce.FuenteSintetica
"""
import hashlib
import math
import os
import re
import sys
import tempfile
import unittest
from collections import OrderedDict
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ / "motores"))
import tabulados_ce as tce  # noqa: E402
import libro_ce as lce  # noqa: E402
import catalogo_industrias as catalogo  # noqa: E402

CARPETA_REAL = Path(os.environ.get("CE2024_TABULADOS", r"C:\INEGI\Industria_Grafica\archivos_censos"))
LIBRO_GRAFICA = RAIZ / "documentos" / "industria_grafica" / "IndustriaGrafica_3231_etapa2_final.xlsx"
SHA256_LIBRO_GRAFICA = "c512e0db35c83019b0b43d715557ff27c33cfecd89749e5be518239d115799f9"

HOJAS = OrderedDict([("GENNCE24_02", "Fuente_37"), ("FORINCE24_01", "Fuente_31"),
                     ("DISCNCE24_01", "Fuente_22"), ("TICSNCE24_01", "Fuente_80"),
                     ("ECOMNCE24_02", "Fuente_25"), ("CREDNCE24_01", "Fuente_18")])
CON_AUXILIARES = {"Fuente_37", "Fuente_31"}
FILAS_ENCABEZADO = 6
PRIMERA_FILA_DATOS = 7

DOCE = ["01) Hasta 2", "02) De  3 a  5", "03) De  6 a 10", "04) De  11 a 15", "05) De  16 a 20",
        "06) De  21 a 30", "07) De  31 a 50", "08) De  51 a 100", "09) De 101 a 250",
        "10) De 251 a 500", "11) De 501 a 1 000", "12) De 1 001 y más"]
CUATRO = ["01)      0 a   10", "02)    11 a   50", "03)    51 a 250", "04) 251 y más"]


# --------------------------------------------------------------------------- reglas esperadas
def esperado(v):
    """Lo que queda en la celda al guardar un valor con openpyxl 3.1 y volver a abrirlo (opción B,
    PASO 45.3). Números (int y float, no bool): openpyxl los escribe con "%.16g"
    (openpyxl.compat.strings.safe_string) y al leerlos devuelve float si el texto tiene «.», «E» o
    «e», e int si no (openpyxl.worksheet._reader._cast_number); NaN e infinito se escriben vacíos.
    Texto vacío '': el escritor no lo escribe y la celda queda vacía. Lo demás, sin cambios."""
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float)):
        if isinstance(v, float) and (math.isnan(v) or math.isinf(v)):
            return None
        texto = "%.16g" % v
        return float(texto) if any(ch in texto for ch in ".Ee") else int(texto)
    if v == "":
        return None
    return v


def con_tipo(fila):
    """Renglón como pares (tipo, valor): 9 y 9.0 son iguales para ==, pero no para el contrato."""
    return tuple((type(v).__name__, v) for v in fila)


def formula_codigo(r):
    """Fórmula de «Código» del libro manual (Fuente_37!AM7 y Fuente_31!CQ7), en la fila r."""
    return f'=IF(TRIM(F{r})<>"",TRIM(F{r}),IF(TRIM(E{r})<>"",TRIM(E{r}),TRIM(D{r})))'


def formula_codigo_extendida(r):
    """Fórmula de «Código» extendida a Subsector y Sector (8 dic 2026): toda la hoja la usa si el
    cuadro trae una unidad que solo llena B o B y C."""
    return (f'=IF(TRIM(F{r})<>"",TRIM(F{r}),IF(TRIM(E{r})<>"",TRIM(E{r}),IF(TRIM(D{r})<>"",TRIM(D{r}),'
            f'IF(TRIM(C{r})<>"",TRIM(C{r}),TRIM(B{r})))))')


def codigo_de_la_formula_extendida(fila):
    for c in (5, 4, 3, 2, 1):                     # F, E, D, C, B (base 0)
        t = trim_excel(fila[c] if c < len(fila) else None)
        if t:
            return t
    return ""


def formula_num_estrato(r):
    """Fórmula de «Núm. estrato» del libro manual (Fuente_37!AN7 y Fuente_31!CR7), en la fila r."""
    return f"=IF(ISNUMBER(VALUE(LEFT(G{r},2))),VALUE(LEFT(G{r},2)),0)"


def trim_excel(v):
    """TRIM de Excel: quita espacios de los extremos y deja uno solo entre palabras."""
    return "" if v is None else re.sub(" +", " ", str(v)).strip(" ")


def codigo_de_la_formula(fila):
    """Lo que da la fórmula de «Código» con los valores de las columnas D, E y F del renglón."""
    for c in (5, 4, 3):                           # F, E, D (base 0)
        t = trim_excel(fila[c] if c < len(fila) else None)
        if t:
            return t
    return ""


def num_estrato_de_la_formula(fila):
    """Lo que da la fórmula de «Núm. estrato» con el valor de la columna G del renglón."""
    v = fila[6] if len(fila) > 6 else None
    t = ("" if v is None else str(v))[:2].strip()
    return int(t) if t.isdigit() else 0


def etiqueta_mas_fina(fila, columnas_codigo):
    etiquetas = [fila[c].strip() for c in columnas_codigo
                 if c < len(fila) and isinstance(fila[c], str) and fila[c].strip()]
    return etiquetas[-1] if etiquetas else None


def numero_del_estrato(texto):
    """«01) Hasta 2» -> 1, «13) Estratos Agrupados» -> 13, «99) Todos» -> 99; Total -> 0."""
    m = re.match(r"^\s*(\d+)\)", texto) if isinstance(texto, str) else None
    return int(m.group(1)) if m else 0


def recortar(fila):
    fila = list(fila)
    while fila and (fila[-1] is None or (isinstance(fila[-1], str) and not fila[-1].strip())):
        fila.pop()
    return tuple(fila)


def ajustar_fila(formula, de, a):
    """Cambia el número de fila de las referencias de una fórmula (G7 -> G12)."""
    return re.sub(rf"(?<=[A-Z]){de}(?!\d)", str(a), formula)


def filas_de(ruta, hoja, data_only=False):
    wb = load_workbook(ruta, read_only=True, data_only=data_only)
    try:
        return [list(f) for f in wb[hoja].iter_rows(values_only=True)]
    finally:
        wb.close()


def celda(fila, c):
    """Valor de la columna c (base 0) de un renglón, o None si el renglón es más corto."""
    return fila[c] if c < len(fila) else None


def col_rotulo(filas, rotulo):
    """Columna (base 1) del rótulo en la fila 6, sin espacios en los extremos; None si no está."""
    fila = filas[FILAS_ENCABEZADO - 1] if len(filas) >= FILAS_ENCABEZADO else []
    return next((c + 1 for c, v in enumerate(fila) if isinstance(v, str) and v.strip() == rotulo), None)


# --------------------------------------------------------------------------- cuadro sintético
def codigos_en_columnas(etiqueta, largo):
    """«Clase 999991» -> las columnas de código llenas hasta su nivel, como en el INEGI. Los niveles
    superiores son inventados y solo sirven de relleno."""
    nivel, cod = etiqueta.split()
    orden = list(tce.NIVELES)
    i = orden.index(nivel)
    columnas = [None] * largo
    columnas[0] = "Sector 99" if i else etiqueta
    for j in range(1, i):
        columnas[j] = f"{orden[j]} {cod[:j + 2]}"
    columnas[i] = etiqueta
    return columnas


def cuadro_sintetico(cid, unidades, filas_encabezado=6, fila_id=3, ancho=14):
    """Cuadro como el que entrega el lector. `unidades`: [(etiqueta, [(fila, estrato, cifras)])] en
    el orden del catálogo. GENNCE24_02 y FORINCE24_01 traen código hasta Clase (B-F), estrato en G
    y denominación en H; los otros cuatro, hasta Rama (B-D), estrato en E y denominación en F."""
    largo = 5 if HOJAS[cid] in CON_AUXILIARES else 3
    cuadro = tce.Cuadro(tce.Fuente(cid, Path(f"{cid}_SINTETICO.xlsx"), cid.lower(), fila_id, 12,
                                   "Título SINTÉTICO"))
    enc = [tuple() for _ in range(fila_id - 1)]
    enc[0] = ("INEGI. Censos Económicos 2024 — TABULADO SINTÉTICO DE PRUEBA",)
    enc.append((None,) * 7 + ("Título SINTÉTICO", None, None, None, f"Cuadro {cid}"))
    enc.append(tuple())                           # vacía entre el título y los encabezados
    for k in range(filas_encabezado):
        enc.append(tuple(f"E{k + 1}.{get_column_letter(c + 1)}"
                         if c % 3 == k % 3 or c == ancho - 1 else None for c in range(ancho)))
    enc.append(tuple())                           # vacía antes de los datos
    cuadro.encabezados = tuple(enc)
    cuadro.fila_datos = len(enc) + 1
    cuadro.columnas = {"entidad": 0, "estrato": largo + 1, "denominacion": largo + 2}
    cuadro.columnas_codigo = OrderedDict(zip(list(tce.NIVELES)[:largo], range(1, largo + 1)))
    for etiqueta, renglones in unidades:
        nivel, cod = etiqueta.split()
        unidad = tce.Unidad(cod, nivel)
        for fila, estrato, cifras in renglones:
            valores = (["00 EUM"] + codigos_en_columnas(etiqueta, largo)
                       + [estrato, f"{etiqueta} (SINTÉTICO)"] + list(cifras))
            renglon = tce.Renglon(cuadro, fila, estrato, tce._recortar(valores))
            if estrato is None or not str(estrato).strip():
                unidad.total = renglon
            elif tce.normalizar_estrato(estrato) in tce.AGRUPADOS:
                unidad.agrupados.append(renglon)
            else:
                unidad.estratos[tce.normalizar_estrato(estrato)] = renglon
        cuadro.unidades[cod] = unidad
    return cuadro


def generar(cuadros, carpeta):
    """Escribe las hojas Fuente con libro_ce, guarda el libro y lo vuelve a abrir."""
    libro = Workbook()
    for cuadro in cuadros:
        lce.escribir_fuente(libro, cuadro)
    ruta = Path(carpeta) / "Libro_CE_SINTETICO.xlsx"
    libro.save(ruta)
    return ruta


# Cifras inventadas: un cero publicado, una celda vacía a la mitad, decimales, una marca de texto,
# un decimal que necesita 17 cifras significativas (28.404365985603015; openpyxl guarda
# 28.40436598560301) y un decimal de valor entero (9.0; vuelve como el entero 9).
CIFRAS = [(10, 30, 0, None, 98447.458, "C"), (3, 9.0, 0, 1, 0.1, 2),
          (7, 28.404365985603015, None, None, 12.5)]


class FuenteSintetica(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self._tmp.name)

    def tearDown(self):
        self._tmp.cleanup()

    def rama_y_clase(self, estratos):
        # El total de la clase trae estrato '' (como el renglón Total de los tabulados 80 y 18);
        # el de la rama, sin valor (None).
        return [("Rama 9999", [(20, None, CIFRAS[0]), (21, estratos[0], CIFRAS[1])]),
                ("Clase 999991", [(30, "", CIFRAS[2]), (31, estratos[1], CIFRAS[1])])]

    def unidades_de(self, cid):
        """Rama y clase en los cuadros con código hasta Clase (37 y 31); solo la rama en los otros
        cuatro, que traen código hasta Rama (columnas B-D)."""
        if HOJAS[cid] in CON_AUXILIARES:
            return self.rama_y_clase(DOCE if cid == "GENNCE24_02" else CUATRO)
        return self.rama_y_clase(CUATRO)[:1]

    def filas_origen_de(self, cid):
        return [20, 21, 30, 31] if HOJAS[cid] in CON_AUXILIARES else [20, 21]

    def test_orden_de_los_niveles_del_lector(self):
        # codigos_en_columnas llena las columnas de código en este orden; con código hasta Rama
        # (22, 80, 25 y 18) solo caben Sector, Subsector y Rama.
        self.assertEqual(list(tce.NIVELES), ["Sector", "Subsector", "Rama", "Subrama", "Clase"])

    def test_nombres_de_las_hojas(self):
        self.assertEqual(dict(lce.HOJA_FUENTE), dict(HOJAS))

    def test_seis_filas_de_encabezado_en_las_filas_1_a_6(self):
        cuadro = cuadro_sintetico("GENNCE24_02", self.rama_y_clase(DOCE))
        filas = filas_de(generar([cuadro], self.dir), "Fuente_37")
        ultima = col_rotulo(filas, "Fila origen") - 2
        self.assertEqual(ultima, 14)
        originales = [recortar(f) for f in cuadro.encabezados[4:10]]    # filas 5 a 10
        self.assertEqual([recortar(f[:ultima]) for f in filas[:6]], originales)

    def test_menos_de_seis_filas_se_rellenan_con_vacias(self):
        cuadro = cuadro_sintetico("DISCNCE24_01", self.unidades_de("DISCNCE24_01"), filas_encabezado=4)
        filas = filas_de(generar([cuadro], self.dir), "Fuente_22")
        ultima = col_rotulo(filas, "Fila origen") - 2
        self.assertEqual([recortar(f[:ultima]) for f in filas[:4]],
                         [recortar(f) for f in cuadro.encabezados[4:8]])
        self.assertEqual([recortar(f[:ultima]) for f in filas[4:6]], [(), ()])
        self.assertEqual(filas[6][0], "00 EUM", "Los datos no empiezan en la fila 7")

    def test_encabezados_empiezan_despues_de_la_fila_del_id(self):
        cuadro = cuadro_sintetico("GENNCE24_02", self.rama_y_clase(DOCE), fila_id=2)
        filas = filas_de(generar([cuadro], self.dir), "Fuente_37")
        ultima = col_rotulo(filas, "Fila origen") - 2
        self.assertEqual([recortar(f[:ultima]) for f in filas[:6]],
                         [recortar(f) for f in cuadro.encabezados[3:9]])     # filas 4 a 9

    def test_mas_de_seis_filas_de_encabezado_es_error_y_no_se_recorta(self):
        cuadro = cuadro_sintetico("GENNCE24_02", self.rama_y_clase(DOCE), filas_encabezado=7)
        libro = Workbook()
        with self.assertRaises(tce.ErrorTabulados):
            lce.escribir_fuente(libro, cuadro)
        self.assertNotIn("Fuente_37", libro.sheetnames, "Quedó una hoja a medias")

    def test_sector_o_subsector_usan_la_formula_extendida_en_toda_la_hoja(self):
        # Un Sector o Subsector solo llena B o B y C: con la fórmula del manual «Código» daría vacío.
        # Si el cuadro trae uno, toda la hoja usa la extendida (también los renglones de la rama).
        for cid, etiqueta in (("GENNCE24_02", "Subsector 999"), ("FORINCE24_01", "Sector 99")):
            with self.subTest(cid=cid):
                estratos = DOCE if cid == "GENNCE24_02" else CUATRO
                cuadro = cuadro_sintetico(cid, [(etiqueta, [(20, None, CIFRAS[0]), (21, estratos[0], CIFRAS[1])]),
                                                ("Rama 9999", [(30, None, CIFRAS[0])])])
                carpeta = self.dir / cid
                carpeta.mkdir()
                filas = filas_de(generar([cuadro], carpeta), HOJAS[cid])
                col = col_rotulo(filas, "Fila origen")
                datos = list(enumerate(filas[PRIMERA_FILA_DATOS - 1:], PRIMERA_FILA_DATOS))
                self.assertEqual([f[col] for _, f in datos], [formula_codigo_extendida(r) for r, _ in datos])
                self.assertEqual([codigo_de_la_formula_extendida(f) for _, f in datos],
                                 [etiqueta, etiqueta, "Rama 9999"])
                self.assertEqual([codigo_de_la_formula(f) for _, f in datos], ["", "", "Rama 9999"],
                                 "Con la fórmula del manual los dos primeros quedarían vacíos")

    def test_rama_y_clase_conservan_la_formula_del_manual(self):
        cuadro = cuadro_sintetico("GENNCE24_02", self.rama_y_clase(DOCE))
        filas = filas_de(generar([cuadro], self.dir), "Fuente_37")
        col = col_rotulo(filas, "Fila origen")
        for r, f in enumerate(filas[PRIMERA_FILA_DATOS - 1:], PRIMERA_FILA_DATOS):
            self.assertEqual(f[col], formula_codigo(r))

    def test_codigo_vacio_en_37_o_31_es_error_y_no_crea_la_hoja(self):
        # Sin etiqueta en ninguna columna de código (B a F), ni la fórmula extendida da algo.
        for cid in ("GENNCE24_02", "FORINCE24_01"):
            estratos = DOCE if cid == "GENNCE24_02" else CUATRO
            cuadro = cuadro_sintetico(cid, [("Rama 9999", [(20, None, CIFRAS[0]), (21, estratos[0], CIFRAS[1])])])
            renglon = cuadro.unidades["9999"].estratos[tce.normalizar_estrato(estratos[0])]
            renglon.valores = renglon.valores[:1] + (None,) * 5 + renglon.valores[6:]
            libro = Workbook()
            with self.assertRaises(tce.ErrorTabulados, msg=cid):
                lce.escribir_fuente(libro, cuadro)
            self.assertNotIn(HOJAS[cid], libro.sheetnames, "Quedó una hoja a medias")
        # En los cuadros sin columnas auxiliares no hay «Código»: un Subsector se escribe.
        cuadro = cuadro_sintetico("DISCNCE24_01", [("Subsector 999", [(20, None, CIFRAS[0])])])
        libro = Workbook()
        lce.escribir_fuente(libro, cuadro)
        self.assertIn("Fuente_22", libro.sheetnames)

    def test_texto_que_empieza_con_igual_se_escribe_como_texto(self):
        cuadro = cuadro_sintetico("GENNCE24_02", self.unidades_de("GENNCE24_02"))
        enc = list(cuadro.encabezados)
        enc[4] = ("=A + B (SINTÉTICO)",) + tuple(enc[4][1:])          # primera fila de encabezado, A
        cuadro.encabezados = tuple(enc)
        total = cuadro.unidades["9999"].total
        total.valores = total.valores[:8] + ("=1+1",) + total.valores[9:]  # primera cifra, I
        ruta = generar([cuadro], self.dir)
        ws = load_workbook(ruta)["Fuente_37"]
        self.assertEqual((ws["A1"].value, ws["A1"].data_type), ("=A + B (SINTÉTICO)", "s"))
        self.assertEqual((ws["I7"].value, ws["I7"].data_type), ("=1+1", "s"))
        col = col_rotulo([[c.value for c in f] for f in ws.iter_rows()], "Fila origen")
        formulas = sorted({c.column for f in ws.iter_rows() for c in f if c.data_type == "f"})
        self.assertEqual(formulas, [col + 1, col + 2], "Solo Código y Núm. estrato llevan fórmula")

    def test_sin_identificacion_titulo_ni_nota_fuente(self):
        cuadros = [cuadro_sintetico(cid, self.unidades_de(cid)) for cid in HOJAS]
        ruta = generar(cuadros, self.dir)
        for hoja in HOJAS.values():
            textos = [v for f in filas_de(ruta, hoja) for v in f if isinstance(v, str)]
            self.assertFalse([t for t in textos if "INEGI." in t or "Título SINTÉTICO" in t
                              or t.strip().startswith(("Cuadro ", "Fuente"))], hoja)

    def test_datos_desde_la_fila_7_en_las_mismas_columnas_segun_esperado(self):
        cuadro = cuadro_sintetico("GENNCE24_02", self.rama_y_clase(DOCE))
        filas = filas_de(generar([cuadro], self.dir), "Fuente_37")
        ultima = col_rotulo(filas, "Fila origen") - 2
        renglones = sorted((r for u in cuadro.unidades.values() for r in u.renglones()),
                           key=lambda r: r.fila)
        self.assertEqual(len(filas), PRIMERA_FILA_DATOS - 1 + len(renglones))
        for i, renglon in enumerate(renglones):
            escrita = filas[PRIMERA_FILA_DATOS - 1 + i]
            self.assertEqual(con_tipo(recortar(escrita[:ultima])),
                             con_tipo(recortar([esperado(v) for v in renglon.valores])), f"fila {renglon.fila}")

    def test_esperado_en_los_casos_del_contrato(self):
        # La regla de la opción B, con los valores sintéticos que la ejercen.
        self.assertEqual(con_tipo([esperado(28.404365985603015)]), con_tipo([28.40436598560301]))
        self.assertEqual(con_tipo([esperado(9.0)]), con_tipo([9]))
        self.assertEqual(con_tipo([esperado(98447.458), esperado(0), esperado(17438)]),
                         con_tipo([98447.458, 0, 17438]))
        self.assertEqual([esperado(""), esperado(" "), esperado("C"), esperado(None)], [None, " ", "C", None])
        # En el libro: el decimal de 17 cifras (columna J del total de la clase, fila 9) y el estrato ''
        # (columna G de esa fila) quedan como dice esperado(v).
        cuadro = cuadro_sintetico("GENNCE24_02", self.rama_y_clase(DOCE))
        ws = load_workbook(generar([cuadro], self.dir))["Fuente_37"]
        self.assertEqual(ws["P9"].value, 30, "La fila 9 no es el total de la clase")
        self.assertEqual(con_tipo([ws["J9"].value]), con_tipo([esperado(28.404365985603015)]))
        self.assertNotEqual(ws["J9"].value, 28.404365985603015)
        self.assertIsNone(ws["G9"].value)

    def test_orden_del_tabulado_no_del_catalogo(self):
        unidades = list(reversed(self.rama_y_clase(DOCE)))  # la clase (filas 30-31) va primero
        cuadro = cuadro_sintetico("GENNCE24_02", unidades)
        filas = filas_de(generar([cuadro], self.dir), "Fuente_37")
        col = col_rotulo(filas, "Fila origen")
        self.assertEqual([f[col - 1] for f in filas[PRIMERA_FILA_DATOS - 1:]], [20, 21, 30, 31])

    def test_fila_origen_en_la_columna_ultima_mas_2(self):
        for cid, hoja in HOJAS.items():
            cuadro = cuadro_sintetico(cid, self.unidades_de(cid))
            carpeta = self.dir / hoja
            carpeta.mkdir()
            filas = filas_de(generar([cuadro], carpeta), hoja)
            col = col_rotulo(filas, "Fila origen")
            self.assertEqual(col, 14 + 2, hoja)           # última = 14 (N): Fila origen en P
            self.assertTrue(all(celda(f, col - 2) is None for f in filas),
                            f"{hoja}: la columna {get_column_letter(col - 1)} no está vacía")
            datos = filas[PRIMERA_FILA_DATOS - 1:]
            self.assertEqual([celda(f, col - 1) for f in datos], self.filas_origen_de(cid), hoja)
            self.assertTrue(all(type(celda(f, col - 1)) is int for f in datos),
                            f"{hoja}: Fila origen no es un número escrito")
            self.assertTrue(all(celda(f, col - 1) is None for f in filas[:FILAS_ENCABEZADO - 1]), hoja)

    def test_codigo_y_num_estrato_solo_en_37_y_31(self):
        for cid, hoja in HOJAS.items():
            cuadro = cuadro_sintetico(cid, self.unidades_de(cid))
            carpeta = self.dir / hoja
            carpeta.mkdir()
            filas = filas_de(generar([cuadro], carpeta), hoja)
            col = col_rotulo(filas, "Fila origen")
            ancho = max(len(recortar(f)) for f in filas)
            if hoja in CON_AUXILIARES:
                self.assertEqual(ancho, col + 2, hoja)
                self.assertEqual(filas[FILAS_ENCABEZADO - 1][col:col + 2], ["Código", "Núm. estrato"], hoja)
                for r, f in enumerate(filas[PRIMERA_FILA_DATOS - 1:], PRIMERA_FILA_DATOS):
                    self.assertEqual(f[col], formula_codigo(r), f"{hoja} fila {r}")
                    self.assertEqual(f[col + 1], formula_num_estrato(r), f"{hoja} fila {r}")
                    # Lo que darán las fórmulas, calculado aquí: la etiqueta y el número del estrato.
                    self.assertEqual(codigo_de_la_formula(f),
                                     etiqueta_mas_fina(f, cuadro.columnas_codigo.values()), f"{hoja} fila {r}")
                    self.assertEqual(num_estrato_de_la_formula(f), numero_del_estrato(f[6]), f"{hoja} fila {r}")
            else:
                self.assertEqual(ancho, col, f"{hoja}: no lleva columnas después de Fila origen")


@unittest.skipUnless(CARPETA_REAL.is_dir(),
                     f"OMITIDA: no está la carpeta de tabulados {CARPETA_REAL} "
                     "(se indica con la variable de entorno CE2024_TABULADOS)")
class FuenteGraficaReal(unittest.TestCase):
    """Las seis hojas Fuente de Gráfica (catálogo: 3231, 323111, 323119, 323120) contra el libro
    manual de referencia."""

    # Renglones del libro manual que no son unidades del catálogo: subramas 32311 (total y 12
    # estratos) y 32312 (total, 6 estratos y «Estratos Agrupados») en el 37; las mismas subramas en
    # el 31 (32311: total y 4 estratos; 32312: total y «99) Todos»). 21 + 7 = 28 renglones.
    SOLO_MANUAL = {
        "Fuente_37": [3895, 3896, 3897, 3898, 3899, 3900, 3901, 3902, 3903, 3904, 3905, 3906, 3907,
                      3932, 3933, 3934, 3935, 3936, 3937, 3938, 3939],
        "Fuente_31": [1632, 1633, 1634, 1635, 1636, 1647, 1648],
        "Fuente_22": [], "Fuente_80": [], "Fuente_25": [], "Fuente_18": [],
    }
    CONTEOS = {"Fuente_37": 45, "Fuente_31": 17, "Fuente_22": 5, "Fuente_80": 5, "Fuente_25": 5,
               "Fuente_18": 5}

    @classmethod
    def setUpClass(cls):
        cls._tmp = tempfile.TemporaryDirectory()
        cls.cuadros, _ = tce.leer_industria(CARPETA_REAL, "grafica")
        cls.ruta = generar([cls.cuadros[cid] for cid in HOJAS], cls._tmp.name)
        cls.gen, cls.man, cls.man_f = {}, {}, {}
        for hoja in HOJAS.values():
            cls.gen[hoja] = filas_de(cls.ruta, hoja)
            cls.man[hoja] = filas_de(LIBRO_GRAFICA, hoja, data_only=True)
            cls.man_f[hoja] = filas_de(LIBRO_GRAFICA, hoja)

    @classmethod
    def tearDownClass(cls):
        cls._tmp.cleanup()

    def ultima(self, filas):
        return col_rotulo(filas, "Fila origen") - 2

    def por_fila_origen(self, filas):
        """{Fila origen: (fila de la hoja, renglón)} de los renglones de datos."""
        col = col_rotulo(filas, "Fila origen")
        return {int(f[col - 1]): (i, f) for i, f in enumerate(filas[PRIMERA_FILA_DATOS - 1:], PRIMERA_FILA_DATOS)
                if any(v is not None for v in f)}

    def test_libro_de_referencia_fijado(self):
        self.assertEqual(hashlib.sha256(LIBRO_GRAFICA.read_bytes()).hexdigest(), SHA256_LIBRO_GRAFICA,
                         "El libro de referencia de la industria gráfica no es la versión fijada.")

    def test_conteos(self):
        self.assertEqual({h: len(self.por_fila_origen(self.gen[h])) for h in HOJAS.values()}, self.CONTEOS)

    def test_encabezados_filas_1_a_6_identicos(self):
        for hoja in HOJAS.values():
            gen, man = self.gen[hoja], self.man[hoja]
            self.assertEqual(self.ultima(gen), self.ultima(man), f"{hoja}: otra última columna")
            u = self.ultima(gen)
            self.assertEqual([recortar(f[:u]) for f in gen[:6]], [recortar(f[:u]) for f in man[:6]], hoja)

    def test_columnas_auxiliares_en_la_misma_posicion_que_el_manual(self):
        for hoja in HOJAS.values():
            col_man = next(c + 1 for c, v in enumerate(self.man[hoja][FILAS_ENCABEZADO - 1])
                           if isinstance(v, str) and v.strip() == "Fila origen")
            self.assertEqual(col_rotulo(self.gen[hoja], "Fila origen"), col_man, hoja)

    def test_renglones_iguales_al_manual_por_fila_origen(self):
        for cid, hoja in HOJAS.items():
            with self.subTest(hoja=hoja):
                u = self.ultima(self.gen[hoja])
                gen, man = self.por_fila_origen(self.gen[hoja]), self.por_fila_origen(self.man[hoja])
                lector = {r.fila: r.valores for un in self.cuadros[cid].unidades.values() for r in un.renglones()}
                self.assertEqual(sorted(gen), [k for k in sorted(man) if k in gen], f"{hoja}: renglones que el manual no tiene")
                self.assertEqual(sorted(gen), sorted(lector), f"{hoja}: renglones distintos a los del lector")
                self.assertEqual(list(gen), sorted(gen), f"{hoja}: no va en el orden del tabulado")
                diferencias = []
                for k, (_, f) in gen.items():
                    a = con_tipo(recortar(f[:u]))
                    for origen, valores in (("manual", man[k][1][:u]), ("lector", lector[k])):
                        b = con_tipo(recortar([esperado(v) for v in valores]))
                        diferencias += [(origen, k, get_column_letter(c + 1), celda(a, c), celda(b, c))
                                        for c in range(max(len(a), len(b))) if celda(a, c) != celda(b, c)]
                self.assertEqual(diferencias, [], f"{hoja}: {len(diferencias)} celdas distintas de esperado(v)")

    def test_solo_en_el_manual_las_28_de_las_subramas_32311_y_32312(self):
        for cid, hoja in HOJAS.items():
            gen, man = self.por_fila_origen(self.gen[hoja]), self.por_fila_origen(self.man[hoja])
            solo = sorted(set(man) - set(gen))
            self.assertEqual(solo, self.SOLO_MANUAL[hoja], hoja)
            columnas_codigo = self.cuadros[cid].columnas_codigo.values()
            self.assertEqual({etiqueta_mas_fina(man[k][1], columnas_codigo) for k in solo},
                             {"Subrama 32311", "Subrama 32312"} if solo else set(), hoja)
        self.assertEqual(sum(len(v) for v in self.SOLO_MANUAL.values()), 28)

    def test_formulas_de_codigo_y_num_estrato(self):
        for cid, hoja in HOJAS.items():
            # La llave sale del libro con valores: en el manual «Fila origen» es una fórmula (=AL7+1).
            gen, man_valores = self.por_fila_origen(self.gen[hoja]), self.por_fila_origen(self.man[hoja])
            col = col_rotulo(self.gen[hoja], "Fila origen")
            if hoja not in CON_AUXILIARES:
                self.assertTrue(all(len(recortar(f)) == col for _, f in gen.values()), hoja)
                continue
            columnas_codigo = self.cuadros[cid].columnas_codigo.values()
            for k, (r, f) in gen.items():
                r_man = man_valores[k][0]
                f_man = self.man_f[hoja][r_man - 1]
                for c in (col, col + 1):                  # Código y Núm. estrato
                    self.assertEqual(f[c], ajustar_fila(f_man[c], r_man, r), f"{hoja}, fila origen {k}")
                # Lo que darán las fórmulas, calculado aquí, contra la etiqueta y el estrato del
                # renglón y contra el valor que Excel guardó en el libro manual.
                codigo, num = codigo_de_la_formula(f), num_estrato_de_la_formula(f)
                self.assertEqual(codigo, etiqueta_mas_fina(f, columnas_codigo), f"{hoja}, fila origen {k}")
                self.assertEqual(num, numero_del_estrato(f[6]), f"{hoja}, fila origen {k}")
                self.assertEqual((codigo, num), tuple(man_valores[k][1][col:col + 2]), f"{hoja}, fila origen {k}")


# =========================================================================== Valores_Absolutos
# Contrato (decisiones de Alejandro del 8 dic 2026; libro_ce.escribir_valores_absolutos): la hoja
# del libro manual de Gráfica (filas 1 a 35), con el rango de Fuente_37 hasta su última fila real y
# la regla del estrato ausente en la fórmula de «Disponible» (L). Python calcula las mismas cifras
# a partir de los valores del lector; se comparan con esperado(v) en los dos lados.

# Columnas del tabulado 37 (base 0) y la ruta de encabezado con que las localiza el lector.
RUTAS_37 = [(8, "total de unidades economicas", "numero"),
            (9, "caracteristicas principales > personal ocupado > total", "numero de personas"),
            (10, "caracteristicas principales > personal ocupado > total > mujeres", "numero de personas"),
            (11, "caracteristicas principales > personal ocupado > total > hombres", "numero de personas"),
            (16, "caracteristicas principales > remuneraciones", "millones de pesos"),
            (23, "caracteristicas principales > produccion bruta total", "millones de pesos")]
ESTRATOS_VA = [("   Total de la actividad", 0, 0), ("   Hasta 2", 1, 1), ("   3 a 5", 2, 2),
               ("   De 6 a 10", 3, 3), ("   De 11 a 50", 4, 7), ("   De 51 a 250", 8, 9),
               ("   De 251 y más", 10, 12)]
VARS_VA = "CDEFGH"                       # UE, PO, PBT, remuneraciones, mujeres, hombres
FUENTE_DE = dict(zip(VARS_VA, "IJXQKL"))


def rango_37(col, ultima):
    return f"Fuente_37!${col}$7:${col}${ultima}"


def formula_valor_va(letra, r, ultima, am="AM", an="AN"):
    """Fórmula de C a H del libro manual (Valores_Absolutos!C2), con el rango hasta `ultima`."""
    R = lambda c: rango_37(c, ultima)  # noqa: E731
    return (f'=IF($L{r}="No","No disponible",SUMIFS({R(FUENTE_DE[letra])},{R(am)},$A{r},'
            f'{R(an)},">="&$J{r},{R(an)},"<="&$K{r}))')


def formula_l_va(r, ultima, am="AM", an="AN"):
    """Fórmula de «Disponible» aprobada el 8 dic 2026, escrita aquí aparte del módulo: texto o vacía
    en I, J, K, L, Q o X -> «No»; intervalo completo -> «Sí»; con agrupados -> «No»; si no, «Sí»
    solo si los estratos 1 a 12 suman el Total en I, J y X con ROUND(…,3)."""
    R = lambda c: rango_37(c, ultima)  # noqa: E731
    crit = f'{R(am)},$A{r},{R(an)},">="&$J{r},{R(an)},"<="&$K{r}'
    texto = "+".join(f'COUNTIFS({crit},{R(c)},"*")+COUNTIFS({crit},{R(c)},"")' for c in "IJKLQX")
    cuadre = ",".join(f'ROUND(SUMIFS({R(c)},{R(am)},$A{r},{R(an)},">=1",{R(an)},"<=12"),3)='
                      f'ROUND(SUMIFS({R(c)},{R(am)},$A{r},{R(an)},0),3)' for c in "IJX")
    return (f'=IF({texto}>0,"No",IF(COUNTIFS({crit})=$K{r}-$J{r}+1,"Sí",'
            f'IF(COUNTIFS({R(am)},$A{r},{R(an)},13)>0,"No",IF(AND({cuadre}),"Sí","No"))))')


def cifras_37(ue, po, pbt):
    """Cifras SINTÉTICAS de las columnas I a X de un renglón: mujeres + hombres = personal."""
    v = [None] * 16
    v[0], v[1], v[2], v[3], v[8], v[15] = ue, po, po // 2, po - po // 2, round(pbt / 10, 3), pbt
    return v


def unidad_37(etiqueta, fila0, estratos, agrupado=None, total=None):
    """Unidad SINTÉTICA del tabulado 37. `estratos`: {núm. de estrato: (ue, po, pbt)}; el Total, si
    no se da, es la suma de los estratos y del agrupado."""
    partes = list(estratos.values()) + ([agrupado] if agrupado else [])
    total = total or tuple(sum(p[i] for p in partes) for i in range(3))
    renglones = [(fila0, None, cifras_37(*total))]
    for i, (n, t) in enumerate(sorted(estratos.items()), 1):
        renglones.append((fila0 + i, DOCE[n - 1], cifras_37(*t)))
    if agrupado:
        renglones.append((fila0 + len(renglones), "13) Estratos Agrupados", cifras_37(*agrupado)))
    return (etiqueta, renglones)


def cuadro_37(unidades):
    cuadro = cuadro_sintetico("GENNCE24_02", unidades)
    cuadro.variables = list(RUTAS_37)
    cuadro.esquema = 12
    return cuadro


def generar_va(cuadro, codigos, carpeta):
    """Fuente_37 y Valores_Absolutos con libro_ce; guarda el libro y devuelve (ruta, resultado)."""
    libro = Workbook()
    lce.escribir_fuente(libro, cuadro)
    resultado = lce.escribir_valores_absolutos(libro, cuadro, codigos)
    ruta = Path(carpeta) / "Libro_CE_VA_SINTETICO.xlsx"
    libro.save(ruta)
    return ruta, resultado


def bloque_va(resultado, etiqueta):
    """Los 7 renglones calculados en Python de un bloque, en orden."""
    filas = [(r, f) for r, f in resultado["filas"].items() if f["A"] == etiqueta]
    assert len(filas) == len(ESTRATOS_VA), (etiqueta, len(filas))
    return [f for _, f in filas]


DOCE_COMPLETOS = {n: (10 * n, 30 * n, 1.5 * n) for n in range(1, 13)}


class ValoresAbsolutosSintetica(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self._tmp.name)

    def tearDown(self):
        self._tmp.cleanup()

    def una_clase(self, unidad):
        return cuadro_37([unidad]), [{"codigo": unidad[0].split()[1]}]

    def test_celda_con_texto_o_vacia_en_un_renglon_presente(self):
        etiqueta, renglones = unidad_37("Clase 999991", 20, DOCE_COMPLETOS)
        renglones[1][2][2] = None          # K (mujeres) de «01) Hasta 2»: vacía
        renglones[5][2][8] = "C"           # Q (remuneraciones) de «05) De 16 a 20»: confidencial
        renglones[9][2][15] = ""           # X (producción) de «09) De 101 a 250»: texto vacío
        cuadro, codigos = self.una_clase((etiqueta, renglones))
        ruta, res = generar_va(cuadro, codigos, self.dir)
        b = bloque_va(res, "Clase 999991")
        self.assertEqual([f["L"] for f in b], ["Sí", "No", "Sí", "Sí", "No", "No", "Sí"])
        self.assertTrue(all(f[v] == "No disponible" for f in (b[1], b[4], b[5]) for v in VARS_VA))
        self.assertEqual(b[0]["C"], 780)
        self.assertEqual(len(res["avisos"]), 3)
        for aviso, estrato, celda_f in zip(res["avisos"], ("01) Hasta 2", "05) De  16 a 20", "09) De 101 a 250"),
                                          ("Fuente_37!K8", "Fuente_37!Q12", "Fuente_37!X16")):
            self.assertIn("Clase 999991", aviso)
            self.assertIn(f"estrato «{estrato}»", aviso)
            self.assertIn(celda_f, aviso)
        ws = load_workbook(ruta)["Valores_Absolutos"]
        self.assertEqual(ws["B9"].value, lce.SIN_COMPROBACION_NO_DISPONIBLES)
        notas = [c.value for c in load_workbook(ruta)["Notas"]["A"]]
        self.assertIn("Avisos de Valores_Absolutos:", notas)

    def test_sin_agrupados_y_no_cuadra(self):
        estratos = {n: t for n, t in DOCE_COMPLETOS.items() if n <= 10}
        total = (sum(t[0] for t in estratos.values()) + 7,          # 7 unidades que no aparecen
                 sum(t[1] for t in estratos.values()), sum(t[2] for t in estratos.values()))
        cuadro, codigos = self.una_clase(unidad_37("Clase 999991", 20, estratos, total=total))
        _, res = generar_va(cuadro, codigos, self.dir)
        b = bloque_va(res, "Clase 999991")
        self.assertEqual([f["L"] for f in b], ["Sí"] * 6 + ["No"])
        self.assertEqual(b[6]["C"], "No disponible")
        self.assertEqual(len(res["avisos"]), 1)
        self.assertIn("Clase 999991", res["avisos"][0])
        self.assertIn("11) de 501 a 1 000, 12) de 1 001 y mas", res["avisos"][0])
        self.assertIn("Unidades económicas", res["avisos"][0])

    def test_cuadra_en_unidades_pero_no_en_produccion(self):
        estratos = {n: t for n, t in DOCE_COMPLETOS.items() if n <= 10}
        total = (sum(t[0] for t in estratos.values()), sum(t[1] for t in estratos.values()),
                 sum(t[2] for t in estratos.values()) + 0.002)
        cuadro, codigos = self.una_clase(unidad_37("Clase 999991", 20, estratos, total=total))
        _, res = generar_va(cuadro, codigos, self.dir)
        b = bloque_va(res, "Clase 999991")
        self.assertEqual(b[6]["L"], "No")
        self.assertEqual(len(res["avisos"]), 1)
        self.assertIn("Producción bruta total", res["avisos"][0])
        self.assertNotIn("Unidades económicas", res["avisos"][0])

    def test_sin_agrupados_y_cuadra_con_3_decimales_vale_cero(self):
        # Las cifras de producción de 325130 (Química): su suma en binario es 15372.908000000001.
        # Se comprueba con math.fsum, que da esa suma exacta en cualquier versión de Python: sum()
        # suma de forma compensada solo desde Python 3.12 y en 3.8 a 3.11 da 15372.908.
        pbt = [4.135, 58.305, 21.609, 245.961, 100.204, 216.74, 447.979, 2765.294, 4186.581, 7326.1]
        estratos = {n: (n, 10 * n, p) for n, p in enumerate(pbt, 1)}
        total = (55, 550, 15372.908)
        self.assertNotEqual(math.fsum(pbt), 15372.908)
        cuadro, codigos = self.una_clase(unidad_37("Clase 999991", 20, estratos, total=total))
        ruta, res = generar_va(cuadro, codigos, self.dir)
        b = bloque_va(res, "Clase 999991")
        self.assertEqual([f["L"] for f in b], ["Sí"] * 7)
        self.assertEqual((b[6]["C"], b[6]["D"], b[6]["E"]), (10, 100, 7326.1))
        # Ningún aviso de unidades, personal ni producción. Las remuneraciones sintéticas
        # (producción / 10, redondeada en cada renglón) no suman su Total: solo ese aviso.
        self.assertEqual(len(res["avisos"]), 1)
        self.assertIn("Remuneraciones (mdp)", res["avisos"][0])
        self.assertEqual(load_workbook(ruta)["Valores_Absolutos"]["B9"].value, lce.COMPROBACION)

    def test_remuneraciones_mujeres_u_hombres_que_no_cuadran_solo_avisan(self):
        etiqueta, renglones = unidad_37("Clase 999991", 20, DOCE_COMPLETOS)
        total = renglones[0][2]
        total[2] += 1                      # K (mujeres) del Total: 1 más que sus estratos
        total[8] = round(total[8] + 0.01, 3)   # Q (remuneraciones) del Total
        agrupada = unidad_37("Clase 999992", 40, {n: DOCE_COMPLETOS[n] for n in (1, 2, 3)},
                             agrupado=(5, 50, 2.5))
        agrupada[1][0][2][2] += 1          # con agrupados no se compara: sin aviso
        cuadro = cuadro_37([(etiqueta, renglones), agrupada])
        ruta, res = generar_va(cuadro, [{"codigo": "999991"}, {"codigo": "999992"}], self.dir)
        b = bloque_va(res, "Clase 999991")
        self.assertEqual([f["L"] for f in b], ["Sí"] * 7, "El aviso no cambia «Disponible»")
        self.assertEqual((b[0]["G"], b[0]["F"]), (total[2], total[8]), "Ni las cifras")
        self.assertEqual(len(res["avisos"]), 2)
        self.assertTrue(all(a.startswith("Clase 999991:") for a in res["avisos"]))
        self.assertIn("Remuneraciones (mdp)", res["avisos"][0])
        self.assertIn("Mujeres", res["avisos"][1])
        self.assertFalse(any("Hombres" in a for a in res["avisos"]))
        ws = load_workbook(ruta)["Valores_Absolutos"]
        self.assertEqual(ws["B17"].value, lce.COMPROBACION)   # Clase 999991: filas 10 a 17
        notas = [c.value for c in load_workbook(ruta)["Notas"]["A"]]
        self.assertEqual(notas[-2:], [f"   {a}" for a in res["avisos"]])

    def test_con_agrupados_regla_del_manual(self):
        estratos = {n: DOCE_COMPLETOS[n] for n in (1, 2, 3, 4, 5, 9)}
        cuadro, codigos = self.una_clase(unidad_37("Clase 999991", 20, estratos, agrupado=(4, 40, 9.5)))
        ruta, res = generar_va(cuadro, codigos, self.dir)
        b = bloque_va(res, "Clase 999991")
        self.assertEqual([f["L"] for f in b], ["Sí", "Sí", "Sí", "Sí", "No", "No", "No"])
        self.assertEqual(res["avisos"], [])
        self.assertEqual(load_workbook(ruta)["Valores_Absolutos"]["B9"].value, lce.SIN_COMPROBACION_AGRUPADOS)

    def test_formulas_y_encabezados(self):
        cuadro, codigos = self.una_clase(unidad_37("Clase 999991", 20, DOCE_COMPLETOS))
        ruta, _ = generar_va(cuadro, codigos, self.dir)
        filas = filas_de(ruta, "Fuente_37")
        am = get_column_letter(col_rotulo(filas, "Código"))
        an = get_column_letter(col_rotulo(filas, "Núm. estrato"))
        ultima = len(filas)
        ws = load_workbook(ruta)["Valores_Absolutos"]
        self.assertEqual([c.value for c in ws[1]],
                         ["Código", "Estrato", "Unidades económicas", "Personal ocupado",
                          "Producción bruta total (mdp)", "Remuneraciones (mdp)", "Mujeres", "Hombres",
                          None, "Desde", "Hasta", "Disponible"])
        for k, (texto, j, kk) in enumerate(ESTRATOS_VA):
            r = 2 + k
            self.assertEqual([ws[f"{c}{r}"].value for c in "ABJK"], ["Clase 999991", texto, j, kk])
            for letra in VARS_VA:
                self.assertEqual(ws[f"{letra}{r}"].value, formula_valor_va(letra, r, ultima, am, an))
            self.assertEqual(ws[f"L{r}"].value, formula_l_va(r, ultima, am, an))
        self.assertEqual([ws[f"{c}9"].value for c in "ABC"],
                         ["Clase 999991", "Comprobación (suma de estratos − total)", "=SUM(C3:C8)-C2"])

    def test_suma_sin_rector(self):
        a = unidad_37("Clase 999991", 20, DOCE_COMPLETOS)
        b = unidad_37("Clase 999992", 40, {n: DOCE_COMPLETOS[n] for n in (1, 2, 3, 12)}, agrupado=(5, 50, 2.5))
        cuadro = cuadro_37([a, b])
        ruta, res = generar_va(cuadro, [{"codigo": "999991"}, {"codigo": "999992"}], self.dir)
        ws = load_workbook(ruta)["Valores_Absolutos"]
        self.assertEqual(ws["A2"].value, "Suma de las 2 clases")
        self.assertEqual(ws["C2"].value, '=IF($L2="No","No disponible",C10+C18)')
        self.assertEqual(ws["L5"].value, '=IF(OR(L13="No",L21="No"),"No","Sí")')
        self.assertEqual(ws["B9"].value, lce.SIN_COMPROBACION_AGRUPADOS)
        self.assertEqual([ws[f"A{r}"].value for r in (10, 18)], ["Clase 999991", "Clase 999992"])
        self.assertEqual(ws.max_row, 25, "Sin rector no hay comprobación «suma de clases − rector»")
        s = bloque_va(res, "Suma de las 2 clases")
        self.assertEqual([f["L"] for f in s], ["Sí", "Sí", "Sí", "Sí", "No", "No", "No"])
        partes = [bloque_va(res, "Clase 999991"), bloque_va(res, "Clase 999992")]
        for k in range(4):
            for v in VARS_VA:
                self.assertEqual(s[k][v], partes[0][k][v] + partes[1][k][v])

    def test_rector_con_comprobacion_de_las_clases(self):
        clase = unidad_37("Clase 999991", 40, DOCE_COMPLETOS)
        rama = unidad_37("Rama 9999", 20, DOCE_COMPLETOS)
        cuadro = cuadro_37([rama, clase])
        ruta, _ = generar_va(cuadro, [{"codigo": "9999", "rol": "rector"},
                                      {"codigo": "999991", "rol": "desglose"}], self.dir)
        ws = load_workbook(ruta)["Valores_Absolutos"]
        self.assertEqual([ws["A2"].value, ws["A10"].value], ["Rama 9999", "Clase 999991"])
        self.assertTrue(all(ws.cell(row=18, column=c).value is None for c in range(1, 13)))
        self.assertEqual([ws["B19"].value, ws["C19"].value],
                         ["Comprobación: suma de las 1 clases − rama (total)", "=C10-C2"])

    def test_rector_subsector_con_dos_ramas(self):
        dobles = {n: tuple(2 * x for x in v) for n, v in DOCE_COMPLETOS.items()}
        cuadro = cuadro_37([unidad_37("Subsector 999", 20, dobles), unidad_37("Rama 9991", 40, DOCE_COMPLETOS),
                            unidad_37("Rama 9992", 60, DOCE_COMPLETOS)])
        ruta, res = generar_va(cuadro, [{"codigo": "999", "rol": "rector"}, {"codigo": "9991", "rol": "desglose"},
                                        {"codigo": "9992", "rol": "desglose"}], self.dir)
        fuente = filas_de(ruta, "Fuente_37")
        col = col_rotulo(fuente, "Código")
        self.assertTrue(all(f[col - 1] == formula_codigo_extendida(r)
                            for r, f in enumerate(fuente[PRIMERA_FILA_DATOS - 1:], PRIMERA_FILA_DATOS)))
        ws = load_workbook(ruta)["Valores_Absolutos"]
        self.assertEqual([ws[f"A{r}"].value for r in (2, 10, 18)], ["Subsector 999", "Rama 9991", "Rama 9992"])
        self.assertEqual([ws["B27"].value, ws["C27"].value],
                         ["Comprobación: suma de las 2 ramas − subsector (total)", "=C10+C18-C2"])
        self.assertEqual(res["avisos"], [])

    def test_rector_sector_con_tres_subsectores_y_aviso_si_no_suman(self):
        triples = {n: tuple(3 * x for x in v) for n, v in DOCE_COMPLETOS.items()}
        total = tuple(sum(v[i] for v in triples.values()) for i in range(3))
        sector = unidad_37("Sector 99", 20, triples, total=(total[0] + 1, total[1], total[2]))
        sector[1][1][2][0] += 1           # el estrato «01) Hasta 2» también: el sector cuadra solo
        subs = [unidad_37(f"Subsector 99{k}", 40 + 20 * k, DOCE_COMPLETOS) for k in (1, 2, 3)]
        cuadro = cuadro_37([sector] + subs)
        codigos = [{"codigo": "99", "rol": "rector"}] + [{"codigo": f"99{k}", "rol": "desglose"} for k in (1, 2, 3)]
        ruta, res = generar_va(cuadro, codigos, self.dir)
        ws = load_workbook(ruta)["Valores_Absolutos"]
        self.assertEqual([ws["B35"].value, ws["C35"].value],
                         ["Comprobación: suma de los 3 subsectores − sector (total)", "=C10+C18+C26-C2"])
        self.assertEqual(len(res["avisos"]), 1, res["avisos"])
        self.assertIn("los 3 subsectores no suman el Total de Sector 99 en Unidades económicas",
                      res["avisos"][0])
        self.assertEqual(res["filas"][2]["C"], total[0] + 1, "El aviso no cambia ninguna cifra")

    def test_suma_sin_rector_con_articulo_del_nivel(self):
        cuadro = cuadro_37([unidad_37("Subsector 991", 20, DOCE_COMPLETOS),
                            unidad_37("Subsector 992", 40, DOCE_COMPLETOS)])
        ruta, _ = generar_va(cuadro, [{"codigo": "991"}, {"codigo": "992"}], self.dir)
        self.assertEqual(load_workbook(ruta)["Valores_Absolutos"]["A2"].value, "Suma de los 2 subsectores")

    def test_el_revisor_del_145_reconoce_el_bloque_suma_con_los_dos_articulos(self):
        # revisar_variables_ce.leer_hoja (EQUIPO WORD; se usa sin cambios) identifica la unidad por
        # las dos primeras palabras de la denominación del renglón «Total de la actividad».
        sys.path.insert(0, str(RAIZ))
        import revisar_variables_ce as rv
        for denominacion in ("Suma de los 3 subsectores", "Suma de las 15 clases"):
            with self.subTest(denominacion=denominacion):
                wb = Workbook()
                ws = wb.active
                ws["B3"], ws["C3"] = "Denominación", "Estrato"
                ws["B4"], ws["C4"] = denominacion, "Total de la actividad"
                for i, estrato in enumerate(rv.ce.STRATA, 5):
                    ws[f"C{i}"] = estrato
                ws["B11"], ws["C11"] = "Subsector 236", "Total de la actividad"
                hoja = rv.leer_hoja(ws, ws)
                unidades = {u for u, _ in hoja["renglones"]}
                self.assertEqual(unidades, {"Suma de", "Subsector 236"})
                self.assertEqual(sorted(e for u, e in hoja["renglones"] if u == "Suma de"),
                                 sorted(["Total de la actividad"] + list(rv.ce.STRATA)))

    def test_unidad_sin_total_es_error_y_no_crea_la_hoja(self):
        cuadro = cuadro_37([unidad_37("Clase 999991", 20, DOCE_COMPLETOS)])
        libro = Workbook()
        lce.escribir_fuente(libro, cuadro)
        with self.assertRaises(tce.ErrorTabulados):
            lce.escribir_valores_absolutos(libro, cuadro, [{"codigo": "999991"}, {"codigo": "999993"}])
        self.assertNotIn("Valores_Absolutos", libro.sheetnames)
        self.assertNotIn("Notas", libro.sheetnames)


_FUENTES_REALES = {}
_CUADROS_REALES = {}


def cuadros_reales(clave, ids):
    """Los cuadros `ids` de la carpeta real leídos para los códigos de una industria del catálogo.
    Los archivos de los seis cuadros se localizan una vez por corrida; se excluyen los de universo
    parcial y tiene que quedar uno por cuadro. Cada cuadro se lee una sola vez por industria y por
    corrida (leer el 37 o el 31 toma minutos); las hojas no modifican los cuadros."""
    if not _FUENTES_REALES:
        candidatos, _ = tce.localizar_cuadros(CARPETA_REAL)
        _FUENTES_REALES.update(candidatos)
    leidos = OrderedDict()
    for cid in ids:
        if (clave, cid) not in _CUADROS_REALES:
            cuadros = [c for c in (tce.leer_cuadro(f, tce.codigos_de(clave)) for f in _FUENTES_REALES[cid])
                       if not c.universo_parcial]
            assert len(cuadros) == 1, f"Hay {len(cuadros)} archivos con el cuadro {cid}"
            _CUADROS_REALES[(clave, cid)] = cuadros[0]
        leidos[cid] = _CUADROS_REALES[(clave, cid)]
    return leidos


def cuadro_37_real(clave):
    return cuadros_reales(clave, ["GENNCE24_02"])["GENNCE24_02"]


def generar_va_real(clave, carpeta):
    cuadro = cuadro_37_real(clave)
    libro = Workbook()
    lce.escribir_fuente(libro, cuadro)
    resultado = lce.escribir_valores_absolutos(libro, cuadro, catalogo.obtener(clave)["codigos"])
    ruta = Path(carpeta) / f"Libro_CE_VA_{clave}.xlsx"
    libro.save(ruta)
    return cuadro, ruta, resultado


@unittest.skipUnless(CARPETA_REAL.is_dir(),
                     f"OMITIDA: no está la carpeta de tabulados {CARPETA_REAL} "
                     "(se indica con la variable de entorno CE2024_TABULADOS)")
class ValoresAbsolutosGraficaReal(unittest.TestCase):
    """Valores_Absolutos de Gráfica contra el libro manual: estructura, fórmulas (salvo el fin del
    rango y la columna L) y las cifras que calcula Python contra las que guardó Excel."""

    @classmethod
    def setUpClass(cls):
        cls._tmp = tempfile.TemporaryDirectory()
        cls.cuadro, cls.ruta, cls.res = generar_va_real("grafica", cls._tmp.name)
        cls.gen = filas_de(cls.ruta, "Valores_Absolutos")
        cls.man = filas_de(LIBRO_GRAFICA, "Valores_Absolutos")
        cls.man_v = filas_de(LIBRO_GRAFICA, "Valores_Absolutos", data_only=True)
        cls.ultima = len(filas_de(cls.ruta, "Fuente_37"))

    @classmethod
    def tearDownClass(cls):
        cls._tmp.cleanup()

    def test_libro_de_referencia_fijado(self):
        self.assertEqual(hashlib.sha256(LIBRO_GRAFICA.read_bytes()).hexdigest(), SHA256_LIBRO_GRAFICA)

    def test_fuente_37_termina_en_la_fila_51(self):
        self.assertEqual(self.ultima, 51)              # 45 renglones del catálogo desde la fila 7

    def test_estructura_igual_al_manual(self):
        self.assertEqual(len(self.gen), len(self.man), "Otro número de filas")
        self.assertEqual(len(self.gen), 35)
        for r, (g, m) in enumerate(zip(self.gen, self.man), 1):
            for c in "ABIJK":
                i = ord(c) - ord("A")
                self.assertEqual(celda(g, i), celda(m, i), f"{c}{r}")
            if celda(m, 2) is None or not str(celda(m, 2)).startswith("="):
                self.assertEqual(recortar(g), recortar(m), f"fila {r}")      # encabezado, 33 y 34

    def test_formulas_de_C_a_H_iguales_salvo_el_fin_del_rango(self):
        n = 0
        for r, (g, m) in enumerate(zip(self.gen, self.man), 1):
            for i in range(2, 8):
                if isinstance(celda(m, i), str) and celda(m, i).startswith("="):
                    self.assertEqual(celda(g, i), celda(m, i).replace("$72", f"${self.ultima}"),
                                     f"{get_column_letter(i + 1)}{r}")
                    n += 1
        self.assertEqual(n, 28 * 6 + 3 * 6 + 6)       # 28 renglones, 3 comprobaciones, fila 35

    def test_formula_de_L(self):
        n = 0
        for r, m in enumerate(self.man, 1):
            if isinstance(celda(m, 11), str) and celda(m, 11).startswith("="):
                self.assertEqual(self.gen[r - 1][11], formula_l_va(r, self.ultima), f"L{r}")
                n += 1
            else:
                self.assertEqual(celda(self.gen[r - 1], 11), celda(m, 11), f"L{r}")
        self.assertEqual(n, 28)

    def test_cifras_de_python_contra_las_del_manual(self):
        numeros, no_disp, eles = 0, 0, 0
        for r, mv in enumerate(self.man_v, 1):
            if r not in self.res["filas"]:
                continue
            py = self.res["filas"][r]
            self.assertEqual(py["L"], mv[11], f"L{r}")
            eles += 1
            for i, letra in enumerate(VARS_VA, 2):
                if isinstance(mv[i], str):
                    self.assertEqual((py[letra], mv[i]), ("No disponible", "No disponible"), f"{letra}{r}")
                    no_disp += 1
                else:
                    self.assertEqual(con_tipo([esperado(py[letra])]), con_tipo([esperado(mv[i])]), f"{letra}{r}")
                    numeros += 1
        self.assertEqual((numeros, no_disp, eles), (150, 18, 28))

    def test_sin_avisos_y_con_la_nota(self):
        self.assertEqual(self.res["avisos"], [])
        notas = [c.value for c in load_workbook(self.ruta)["Notas"]["A"]]
        self.assertEqual(notas, lce.NOTA_VALORES_ABSOLUTOS)

    def test_mujeres_mas_hombres_igual_personal(self):
        for r, f in self.res["filas"].items():
            if f["L"] == "Sí":
                self.assertEqual(f["G"] + f["H"], f["D"], f"fila {r}")


@unittest.skipUnless(CARPETA_REAL.is_dir(),
                     f"OMITIDA: no está la carpeta de tabulados {CARPETA_REAL} "
                     "(se indica con la variable de entorno CE2024_TABULADOS)")
class ValoresAbsolutosQuimicaReal(unittest.TestCase):
    """Química (15 clases, sin rector): controles del Total, estratos de la suma y casos revisados a
    mano el 8 dic 2026 (325110, 325120, 325130 y 325411)."""

    CONTROLES = {"C": 3167, "D": 111457, "E": 648277.154, "F": 32099.54, "G": 27796, "H": 83661}

    @classmethod
    def setUpClass(cls):
        cls._tmp = tempfile.TemporaryDirectory()
        cls.cuadro, cls.ruta, cls.res = generar_va_real("quimica", cls._tmp.name)
        cls.ws = load_workbook(cls.ruta)["Valores_Absolutos"]
        cls.ultima = len(filas_de(cls.ruta, "Fuente_37"))

    @classmethod
    def tearDownClass(cls):
        cls._tmp.cleanup()

    def b(self, codigo):
        return bloque_va(self.res, f"Clase {codigo}")

    def test_estructura(self):
        codigos = [c["codigo"] for c in catalogo.obtener("quimica")["codigos"]]
        self.assertEqual(len(codigos), 15)
        self.assertEqual(self.ws.max_row, 1 + 16 * 8, "Sin rector: sin renglón «suma de clases − rector»")
        self.assertEqual([self.ws[f"A{2 + 8 * i}"].value for i in range(16)],
                         ["Suma de las 15 clases"] + [f"Clase {c}" for c in codigos])
        self.assertEqual(self.ws["C2"].value,
                         '=IF($L2="No","No disponible",' + "+".join(f"C{10 + 8 * i}" for i in range(15)) + ")")
        self.assertEqual(self.ws["L10"].value, formula_l_va(10, self.ultima))
        self.assertEqual(self.ws["B9"].value, lce.SIN_COMPROBACION_AGRUPADOS)

    def test_controles_en_el_total_de_la_suma(self):
        total = self.res["filas"][2]
        self.assertEqual((total["A"], total["L"]), ("Suma de las 15 clases", "Sí"))
        self.assertEqual({v: con_tipo([esperado(total[v])]) for v in VARS_VA},
                         {v: con_tipo([esperado(x)]) for v, x in self.CONTROLES.items()})

    def test_los_6_estratos_de_la_suma_no_disponibles(self):
        for r in range(3, 9):
            f = self.res["filas"][r]
            self.assertEqual([f["L"]] + [f[v] for v in VARS_VA], ["No"] + ["No disponible"] * 6, f"fila {r}")

    def test_325110(self):
        b = self.b("325110")
        self.assertEqual(b[0]["C"], 14)
        agrupado = self.cuadro.unidades["325110"].agrupados[0]
        self.assertEqual(agrupado.valores[8], 9)
        self.assertEqual([f["L"] for f in b], ["Sí"] + ["No"] * 6)

    def test_325120(self):
        b = self.b("325120")
        self.assertEqual(b[0]["C"], 67)
        self.assertEqual((b[5]["L"], b[5]["C"], b[5]["D"]), ("Sí", 13, 1439))
        self.assertEqual((b[4]["L"], b[6]["L"]), ("No", "No"))        # falta el 5; faltan 10 a 12

    def test_325130_cuadra_con_3_decimales_y_no_en_float(self):
        b = self.b("325130")
        self.assertEqual((b[0]["C"], b[0]["D"]), (83, 4241))
        self.assertEqual([f["L"] for f in b], ["Sí"] * 7)
        self.assertEqual((b[6]["C"], b[6]["D"]), (3, 1277))
        unidad = self.cuadro.unidades["325130"]
        self.assertEqual(unidad.agrupados, [])
        # math.fsum da la suma exacta en binario en cualquier versión de Python (sum() la da
        # compensada solo desde 3.12; en 3.8 a 3.11 da justo el Total).
        estratos = math.fsum(r.valores[23] for r in unidad.estratos.values())
        total = unidad.total.valores[23]
        # Una comparación en float diría «No» y esta prueba fallaría.
        self.assertNotEqual(estratos, total)
        self.assertEqual(round(estratos, 3), round(total, 3))

    def test_325411(self):
        b = self.b("325411")
        self.assertEqual((b[0]["C"], b[0]["D"]), (22, 3913))

    def test_mujeres_mas_hombres_igual_personal(self):
        n = 0
        for r, f in self.res["filas"].items():
            if f["L"] == "Sí":
                self.assertEqual(f["G"] + f["H"], f["D"], f"fila {r}")
                n += 1
        self.assertGreater(n, 15)

    def test_sin_avisos(self):
        self.assertEqual(self.res["avisos"], [])


class _RectorSectorOSubsectorReal:
    """Pruebas comunes de las industrias con rector de nivel Sector o Subsector (8 dic 2026):
    Fuente_37 y Fuente_31 con la fórmula extendida de «Código», Valores_Absolutos con el rector
    primero, su comprobación con el artículo del nivel y la identidad rector = desglose. Cada
    subclase da CLAVE, IDS, ETIQUETAS, TEXTO_RECTOR, FORMULA_RECTOR y TOTALES (Total del rector)."""

    IDS = ("GENNCE24_02", "FORINCE24_01")

    @classmethod
    def setUpClass(cls):
        cls._tmp = tempfile.TemporaryDirectory()
        cls.cuadros = cuadros_reales(cls.CLAVE, cls.IDS)
        libro = Workbook()
        for cid in cls.IDS:
            lce.escribir_fuente(libro, cls.cuadros[cid])
        cls.res = lce.escribir_valores_absolutos(libro, cls.cuadros["GENNCE24_02"],
                                                 catalogo.obtener(cls.CLAVE)["codigos"])
        cls.ruta = Path(cls._tmp.name) / f"Libro_CE_{cls.CLAVE}.xlsx"
        libro.save(cls.ruta)
        cls.ws = load_workbook(cls.ruta)["Valores_Absolutos"]
        cls.fuentes = {HOJAS[cid]: filas_de(cls.ruta, HOJAS[cid]) for cid in cls.IDS}

    @classmethod
    def tearDownClass(cls):
        cls._tmp.cleanup()

    def test_fuente_37_y_31_con_la_formula_extendida(self):
        for cid in ("GENNCE24_02", "FORINCE24_01"):
            hoja = HOJAS[cid]
            filas = self.fuentes[hoja]
            col = col_rotulo(filas, "Código")
            columnas_codigo = self.cuadros[cid].columnas_codigo.values()
            for r, f in enumerate(filas[PRIMERA_FILA_DATOS - 1:], PRIMERA_FILA_DATOS):
                self.assertEqual(f[col - 1], formula_codigo_extendida(r), f"{hoja} fila {r}")
                self.assertEqual(codigo_de_la_formula_extendida(f), etiqueta_mas_fina(f, columnas_codigo),
                                 f"{hoja} fila {r}")
            self.assertEqual(len(filas) - FILAS_ENCABEZADO, self.RENGLONES[hoja], hoja)

    def test_bloques_en_el_orden_del_catalogo_con_el_rector_primero(self):
        self.assertEqual([self.ws[f"A{2 + 8 * i}"].value for i in range(len(self.ETIQUETAS))], self.ETIQUETAS)

    def test_comprobacion_del_rector(self):
        r = 2 + 8 * len(self.ETIQUETAS) + 1
        self.assertTrue(all(self.ws.cell(row=r - 1, column=c).value is None for c in range(1, 13)))
        self.assertEqual([self.ws[f"B{r}"].value, self.ws[f"C{r}"].value], [self.TEXTO_RECTOR, self.FORMULA_RECTOR])
        self.assertEqual(self.ws.max_row, r)

    def test_total_del_rector_y_desglose_que_lo_suma(self):
        total = self.res["filas"][2]
        self.assertEqual(total["L"], "Sí")
        self.assertEqual({v: con_tipo([esperado(total[v])]) for v in VARS_VA},
                         {v: con_tipo([esperado(x)]) for v, x in self.TOTALES.items()})
        for v in VARS_VA:
            partes = sum(self.res["filas"][2 + 8 * i][v] for i in range(1, len(self.ETIQUETAS)))
            self.assertEqual(round(partes, 3), round(total[v], 3), v)

    def test_sin_avisos(self):
        self.assertEqual(self.res["avisos"], [])

    def test_mujeres_mas_hombres_igual_personal(self):
        for r, f in self.res["filas"].items():
            if f["L"] == "Sí":
                self.assertEqual(f["G"] + f["H"], f["D"], f"fila {r}")


@unittest.skipUnless(CARPETA_REAL.is_dir(),
                     f"OMITIDA: no está la carpeta de tabulados {CARPETA_REAL} "
                     "(se indica con la variable de entorno CE2024_TABULADOS)")
class ConstruccionReal(_RectorSectorOSubsectorReal, unittest.TestCase):
    """Construcción: Sector 23 rector y subsectores 236, 237 y 238; los seis cuadros, para revisar
    en el libro las 14 cifras de control del 1 dic (pruebas/test_tabulados_ce.py)."""

    CLAVE = "construccion"
    IDS = tuple(HOJAS)
    RENGLONES = {"Fuente_37": 4 * 13, "Fuente_31": 4 * 5}
    ETIQUETAS = ["Sector 23", "Subsector 236", "Subsector 237", "Subsector 238"]
    TEXTO_RECTOR = "Comprobación: suma de los 3 subsectores − sector (total)"
    FORMULA_RECTOR = "=C10+C18+C26-C2"
    TOTALES = {"C": 17438, "D": 711553, "E": 973332.76, "F": 98447.458, "G": 102775, "H": 608778}

    def test_todos_los_estratos_disponibles_y_con_comprobacion(self):
        self.assertTrue(all(f["L"] == "Sí" for f in self.res["filas"].values()))
        self.assertEqual([self.ws[f"B{9 + 8 * i}"].value for i in range(4)], [lce.COMPROBACION] * 4)

    def test_las_14_cifras_de_control_en_el_libro(self):
        from pruebas.test_tabulados_ce import CONTROL_SECTOR_23
        self.assertEqual(len(CONTROL_SECTOR_23), 14)
        for nombre, cid, ruta, valor, celda_tab in CONTROL_SECTOR_23:
            with self.subTest(nombre):
                cuadro = self.cuadros[cid]
                columna = next(c for c, r, _ in cuadro.variables if r == ruta)
                total = cuadro.unidades["23"].total
                filas = self.fuentes[HOJAS[cid]]
                origen = col_rotulo(filas, "Fila origen")
                fila = next(f for f in filas[PRIMERA_FILA_DATOS - 1:] if f[origen - 1] == total.fila)
                self.assertEqual(f"{get_column_letter(columna + 1)}{total.fila}", celda_tab)
                self.assertEqual(con_tipo([celda(fila, columna)]), con_tipo([esperado(valor)]))


@unittest.skipUnless(CARPETA_REAL.is_dir(),
                     f"OMITIDA: no está la carpeta de tabulados {CARPETA_REAL} "
                     "(se indica con la variable de entorno CE2024_TABULADOS)")
class MensajeriaReal(_RectorSectorOSubsectorReal, unittest.TestCase):
    """Mensajería: Subsector 492 rector y ramas 4921 y 4922; 4922 con estratos agrupados."""

    CLAVE = "mensajeria"
    RENGLONES = {"Fuente_37": 13 + 13 + 10, "Fuente_31": 5 + 5 + 2}
    ETIQUETAS = ["Subsector 492", "Rama 4921", "Rama 4922"]
    TEXTO_RECTOR = "Comprobación: suma de las 2 ramas − subsector (total)"
    FORMULA_RECTOR = "=C10+C18-C2"
    TOTALES = {"C": 2066, "D": 98959, "E": 35593.532, "F": 10578.275, "G": 20380, "H": 78579}

    def test_4922_con_agrupados(self):
        self.assertEqual([f["L"] for f in bloque_va(self.res, "Rama 4922")], ["Sí"] * 5 + ["No"] * 2)
        self.assertEqual(self.ws["B25"].value, lce.SIN_COMPROBACION_AGRUPADOS)
        filas_31 = [f for f in self.fuentes["Fuente_31"][PRIMERA_FILA_DATOS - 1:]
                    if codigo_de_la_formula_extendida(f) == "Rama 4922"]
        self.assertEqual([str(f[6]).strip() for f in filas_31], ["", "99) Todos"])


@unittest.skipUnless(CARPETA_REAL.is_dir(),
                     f"OMITIDA: no está la carpeta de tabulados {CARPETA_REAL} "
                     "(se indica con la variable de entorno CE2024_TABULADOS)")
class AutotransporteReal(_RectorSectorOSubsectorReal, unittest.TestCase):
    """Autotransporte de carga: Subsector 484 rector y ramas 4841 y 4842 (toda la rama 4842,
    según la Planeación); 4841 + 4842 = 484, con 7 595 unidades económicas."""

    CLAVE = "autotransporte_de_carga"
    RENGLONES = {"Fuente_37": 3 * 13, "Fuente_31": 3 * 5}
    ETIQUETAS = ["Subsector 484", "Rama 4841", "Rama 4842"]
    TEXTO_RECTOR = "Comprobación: suma de las 2 ramas − subsector (total)"
    FORMULA_RECTOR = "=C10+C18-C2"
    TOTALES = {"C": 7595, "D": 447044, "E": 286665.581, "F": 57683.988, "G": 44204, "H": 402840}

    def test_todos_los_estratos_disponibles(self):
        self.assertTrue(all(f["L"] == "Sí" for f in self.res["filas"].values()))


# =========================================================================== Valores_Informalidad
# Contrato (propuesta del paso A aprobada por Alejandro el 9 dic 2026;
# libro_ce.escribir_valores_informalidad): la hoja del libro manual de Gráfica (filas 1 a 27), con el
# rango de Fuente_31 hasta su última fila real, los 4 estratos del tabulado 31 uno por uno, la regla
# de Valores_Absolutos en «Disponible» (J) con «99) Todos» y el Total de UE y personal del 31, sin la
# celda suelta G9 del manual (única diferencia aprobada), y alto si el Total de UE del 31 no es el
# del 37.

# Columnas del tabulado 31 (base 0), con la ruta de encabezado y la unidad que arma el lector (las
# mismas del tabulado real, I a T).
RUTAS_31 = [(8 + i, ruta, medida) for i, (ruta, medida) in enumerate([
    ("unidades economicas > total", "numero"), ("unidades economicas > formales", "numero"),
    ("unidades economicas > informales", "numero")] + [
    (f"caracteristicas principales > personal ocupado > {g}{t}", "numero de personas")
    for g in ("", "mujeres > ", "hombres > ") for t in ("total", "formales", "informales")])]
ESTRATOS_VI = [("Total de la actividad", 0, 0), ("0 a 10", 1, 1), ("De 11 a 50", 2, 2),
               ("De 51 a 250", 3, 3), ("De 251 y más", 4, 4)]
VARS_VI = "CDEF"                         # UE, personal, mujeres y hombres informales
FUENTE_VI = dict(zip(VARS_VI, "KNQT"))
ENCABEZADO_VI = ["Código", "Estrato", "UE informales", "Personal ocupado informal", "Mujeres informales",
                 "Hombres informales", None, "Desde", "Hasta", "Disponible"]
ANCHOS_MANUAL_VI = {"A": 12.28515625, "B": 54.28515625, "C": 13.28515625, "D": 25.42578125,
                    "E": 18.140625, "F": 19.140625, "G": 19.140625}


def rango_31(col, ultima):
    return f"Fuente_31!${col}$7:${col}${ultima}"


def formula_valor_vi(letra, r, ultima, am="CQ", an="CR"):
    """Fórmula de C a F del libro manual (Valores_Informalidad!C2), con el rango hasta `ultima`."""
    R = lambda c: rango_31(c, ultima)  # noqa: E731
    return (f'=IF($J{r}="No","No disponible",SUMIFS({R(FUENTE_VI[letra])},{R(am)},$A{r},'
            f'{R(an)},">="&$H{r},{R(an)},"<="&$I{r}))')


def formula_j_vi(r, ultima, am="CQ", an="CR"):
    """Fórmula de «Disponible» aprobada el 9 dic 2026, escrita aquí aparte del módulo: texto o vacía
    en K, N, Q o T -> «No»; intervalo completo -> «Sí»; con «99) Todos» -> «No»; si no, «Sí» solo si
    los estratos 1 a 4 suman el Total en I y L con ROUND(…,3)."""
    R = lambda c: rango_31(c, ultima)  # noqa: E731
    crit = f'{R(am)},$A{r},{R(an)},">="&$H{r},{R(an)},"<="&$I{r}'
    texto = "+".join(f'COUNTIFS({crit},{R(c)},"*")+COUNTIFS({crit},{R(c)},"")' for c in "KNQT")
    cuadre = ",".join(f'ROUND(SUMIFS({R(c)},{R(am)},$A{r},{R(an)},">=1",{R(an)},"<=4"),3)='
                      f'ROUND(SUMIFS({R(c)},{R(am)},$A{r},{R(an)},0),3)' for c in "IL")
    return (f'=IF({texto}>0,"No",IF(COUNTIFS({crit})=$I{r}-$H{r}+1,"Sí",'
            f'IF(COUNTIFS({R(am)},$A{r},{R(an)},99)>0,"No",IF(AND({cuadre}),"Sí","No"))))')


def cifras_31(ue, ue_inf, po, po_inf, muj_inf):
    """Cifras SINTÉTICAS de las columnas I a T de un renglón del 31 (formales = total − informales;
    hombres informales = personal informal − mujeres informales)."""
    muj = po // 2
    return [ue, ue - ue_inf, ue_inf, po, po - po_inf, po_inf, muj, muj - muj_inf, muj_inf,
            po - muj, po - muj - (po_inf - muj_inf), po_inf - muj_inf]


def unidad_31(etiqueta, fila0, estratos, todos=None, total=None):
    """Unidad SINTÉTICA del tabulado 31. `estratos`: {núm. de estrato (1 a 4): (ue, ue_inf, po,
    po_inf, muj_inf)}; `todos`, el renglón «99) Todos». El Total, si no se da, es el de «99) Todos»
    o la suma de los estratos."""
    partes = [todos] if todos else list(estratos.values())
    total = total or tuple(sum(p[i] for p in partes) for i in range(5))
    renglones = [(fila0, None, cifras_31(*total))]
    for i, (n, t) in enumerate(sorted(estratos.items()), 1):
        renglones.append((fila0 + i, CUATRO[n - 1], cifras_31(*t)))
    if todos:
        renglones.append((fila0 + len(renglones), "99) Todos", cifras_31(*todos)))
    return (etiqueta, renglones)


def cuadro_31(unidades):
    cuadro = cuadro_sintetico("FORINCE24_01", unidades)
    cuadro.variables = list(RUTAS_31)
    cuadro.esquema = 4
    return cuadro


def cuadro_37_de(unidades_31, cambios=None, sin=()):
    """Cuadro 37 SINTÉTICO con el mismo Total de UE que cada unidad del 31 (más `cambios[etiqueta]`);
    las unidades de `sin` no se incluyen. Solo sirve para la comprobación del Total de UE."""
    cambios = cambios or {}
    unidades = [unidad_37(e, 100 + 20 * i, {1: (r[0][2][0] + cambios.get(e, 0), 1, 1.0)})
                for i, (e, r) in enumerate(unidades_31) if e not in sin]
    return cuadro_37(unidades)


def generar_vi(unidades, codigos, carpeta, cuadro37=None):
    """Fuente_31 y Valores_Informalidad con libro_ce; guarda el libro y devuelve (ruta, resultado)."""
    cuadro = cuadro_31(unidades)
    libro = Workbook()
    lce.escribir_fuente(libro, cuadro)
    resultado = lce.escribir_valores_informalidad(libro, cuadro, codigos, cuadro37 or cuadro_37_de(unidades))
    ruta = Path(carpeta) / "Libro_CE_VI_SINTETICO.xlsx"
    libro.save(ruta)
    return ruta, resultado


def bloque_vi(resultado, etiqueta):
    """Los 5 renglones calculados en Python de un bloque, en orden."""
    filas = [f for f in resultado["filas"].values() if f["A"] == etiqueta]
    assert len(filas) == len(ESTRATOS_VI), (etiqueta, len(filas))
    return filas


# (ue, ue_inf, po, po_inf, muj_inf): la informalidad solo en «0 a 10» y ceros publicados en los demás.
CUATRO_COMPLETOS = {1: (50, 20, 120, 30, 10), 2: (10, 0, 200, 0, 0), 3: (3, 0, 300, 0, 0),
                    4: (1, 0, 500, 0, 0)}


class ValoresInformalidadSintetica(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self._tmp.name)

    def tearDown(self):
        self._tmp.cleanup()

    def una(self, unidad, cuadro37=None):
        return generar_vi([unidad], [{"codigo": unidad[0].split()[1]}], self.dir, cuadro37)

    def test_formulas_encabezados_y_anchos(self):
        ruta, _ = self.una(unidad_31("Clase 999991", 20, CUATRO_COMPLETOS))
        filas = filas_de(ruta, "Fuente_31")
        am = get_column_letter(col_rotulo(filas, "Código"))
        an = get_column_letter(col_rotulo(filas, "Núm. estrato"))
        ultima = len(filas)
        ws = load_workbook(ruta)["Valores_Informalidad"]
        self.assertEqual([c.value for c in ws[1]], ENCABEZADO_VI)
        for k, (texto, h, i) in enumerate(ESTRATOS_VI):
            r = 2 + k
            self.assertEqual([ws[f"{c}{r}"].value for c in "ABGHI"], ["Clase 999991", texto, None, h, i])
            for letra in VARS_VI:
                self.assertEqual(ws[f"{letra}{r}"].value, formula_valor_vi(letra, r, ultima, am, an))
            self.assertEqual(ws[f"J{r}"].value, formula_j_vi(r, ultima, am, an))
        self.assertEqual([ws[f"{c}7"].value for c in "ABCF"],
                         ["Clase 999991", lce.COMPROBACION, "=SUM(C3:C6)-C2", "=SUM(F3:F6)-F2"])
        self.assertEqual(ws.max_row, 7)
        self.assertEqual({c: ws.column_dimensions[c].width for c in ANCHOS_MANUAL_VI}, ANCHOS_MANUAL_VI)

    def test_ceros_publicados_son_cero(self):
        _, res = self.una(unidad_31("Clase 999991", 20, CUATRO_COMPLETOS))
        b = bloque_vi(res, "Clase 999991")
        self.assertEqual([f["J"] for f in b], ["Sí"] * 5)
        self.assertEqual([b[0][v] for v in VARS_VI], [20, 30, 10, 20])
        self.assertEqual([b[1][v] for v in VARS_VI], [20, 30, 10, 20])
        for f in b[2:]:
            self.assertEqual(con_tipo([f[v] for v in VARS_VI]), con_tipo([0, 0, 0, 0]), f["B"])
        self.assertEqual(res["avisos"], [])

    def test_99_todos_deja_los_4_estratos_no_disponibles(self):
        ruta, res = self.una(unidad_31("Clase 999991", 20, {}, todos=(64, 20, 1120, 30, 10)))
        b = bloque_vi(res, "Clase 999991")
        self.assertEqual([f["J"] for f in b], ["Sí", "No", "No", "No", "No"])
        self.assertEqual([b[0][v] for v in VARS_VI], [20, 30, 10, 20])
        self.assertTrue(all(f[v] == "No disponible" for f in b[1:] for v in VARS_VI))
        self.assertEqual(load_workbook(ruta)["Valores_Informalidad"]["B7"].value, lce.SIN_COMPROBACION_AGRUPADOS)
        self.assertEqual(res["avisos"], [])

    def test_estrato_ausente_sin_99_que_cuadra_vale_cero(self):
        ruta, res = self.una(unidad_31("Clase 999991", 20, {n: CUATRO_COMPLETOS[n] for n in (1, 2)}))
        b = bloque_vi(res, "Clase 999991")
        self.assertEqual([f["J"] for f in b], ["Sí"] * 5)
        self.assertEqual(con_tipo([b[3][v] for v in VARS_VI] + [b[4][v] for v in VARS_VI]), con_tipo([0] * 8))
        self.assertEqual(load_workbook(ruta)["Valores_Informalidad"]["B7"].value, lce.COMPROBACION)
        self.assertEqual(res["avisos"], [])

    def test_estrato_ausente_sin_99_que_no_cuadra(self):
        estratos = {n: CUATRO_COMPLETOS[n] for n in (1, 2)}
        total = (61, 20, 320, 30, 10)              # una unidad económica que no aparece en los estratos
        ruta, res = self.una(unidad_31("Clase 999991", 20, estratos, total=total))
        b = bloque_vi(res, "Clase 999991")
        self.assertEqual([f["J"] for f in b], ["Sí", "Sí", "Sí", "No", "No"])
        self.assertTrue(all(f[v] == "No disponible" for f in b[3:] for v in VARS_VI))
        self.assertEqual(len(res["avisos"]), 1, res["avisos"])
        self.assertIn("Clase 999991: faltan los estratos 03) 51 a 250, 04) 251 y mas", res["avisos"][0])
        self.assertIn("Unidades económicas (total) (60 contra 61", res["avisos"][0])
        self.assertEqual(load_workbook(ruta)["Valores_Informalidad"]["B7"].value,
                         lce.SIN_COMPROBACION_NO_DISPONIBLES)

    def test_texto_en_las_columnas_de_informales(self):
        etiqueta, renglones = unidad_31("Clase 999991", 20, CUATRO_COMPLETOS)
        renglones[2][2][2] = "C"                    # K (UE informales) de «02) 11 a 50»
        ruta, res = self.una((etiqueta, renglones))
        b = bloque_vi(res, "Clase 999991")
        self.assertEqual([f["J"] for f in b], ["Sí", "Sí", "No", "Sí", "Sí"])
        self.assertEqual(len(res["avisos"]), 1, res["avisos"])
        self.assertIn("Fuente_31!K9, UE informales): texto «C»", res["avisos"][0])
        notas = [c.value for c in load_workbook(ruta)["Notas"]["A"]]
        self.assertEqual(notas, lce.NOTA_VALORES_INFORMALIDAD + ["Avisos de Valores_Informalidad:",
                                                                f"   {res['avisos'][0]}"])

    def test_informales_que_no_cuadran_solo_avisan(self):
        etiqueta, renglones = unidad_31("Clase 999991", 20, CUATRO_COMPLETOS)
        renglones[0][2][5] += 1                    # N (personal informal) del Total
        renglones[0][2][11] += 1                   # T (hombres informales) del Total, para que M + H = P
        _, res = self.una((etiqueta, renglones))
        b = bloque_vi(res, "Clase 999991")
        self.assertEqual([f["J"] for f in b], ["Sí"] * 5, "El aviso no cambia «Disponible»")
        self.assertEqual((b[0]["D"], b[0]["F"]), (31, 21), "Ni las cifras")
        self.assertEqual(len(res["avisos"]), 2, res["avisos"])
        self.assertIn("Personal ocupado informal (30 contra 31", res["avisos"][0])
        self.assertIn("Hombres informales (20 contra 21", res["avisos"][1])

    def test_mujeres_mas_hombres_distinto_del_personal_informal_solo_avisa(self):
        estratos = dict(CUATRO_COMPLETOS)
        etiqueta, renglones = unidad_31("Clase 999991", 20, estratos)
        for r in (renglones[0], renglones[1]):     # Total y «0 a 10»: un hombre informal de más
            r[2][11] += 1
        _, res = self.una((etiqueta, renglones))
        b = bloque_vi(res, "Clase 999991")
        self.assertEqual([f["J"] for f in b], ["Sí"] * 5)
        self.assertEqual(len(res["avisos"]), 2, res["avisos"])
        self.assertTrue(res["avisos"][0].startswith("Clase 999991, Total de la actividad: mujeres más hombres "
                                                    "informales (31) no dan el personal ocupado informal (30)"))
        self.assertTrue(res["avisos"][1].startswith("Clase 999991, 0 a 10: mujeres más hombres"))

    def test_total_de_ue_del_31_distinto_del_37_detiene_el_libro(self):
        unidades = [unidad_31("Clase 999991", 20, CUATRO_COMPLETOS)]
        cuadro = cuadro_31(unidades)
        libro = Workbook()
        lce.escribir_fuente(libro, cuadro)
        with self.assertRaises(tce.ErrorTabulados) as error:
            lce.escribir_valores_informalidad(libro, cuadro, [{"codigo": "999991"}],
                                              cuadro_37_de(unidades, {"Clase 999991": 1}))
        texto = str(error.exception)
        self.assertIn("Clase 999991: el Total de unidades económicas es 64 en el tabulado 31 "
                      "(FORINCE24_01_SINTETICO.xlsx | forince24_01!I20) y 65 en el tabulado 37 "
                      "(GENNCE24_02_SINTETICO.xlsx | gennce24_02!I100); difieren en -1.", texto)
        self.assertIn("No se escribe la hoja Valores_Informalidad.", texto)
        self.assertNotIn("Valores_Informalidad", libro.sheetnames)
        self.assertNotIn("Notas", libro.sheetnames)

    def test_unidad_sin_total_en_el_37_detiene_el_libro(self):
        unidades = [unidad_31("Clase 999991", 20, CUATRO_COMPLETOS), unidad_31("Clase 999992", 40, CUATRO_COMPLETOS)]
        cuadro = cuadro_31(unidades)
        libro = Workbook()
        lce.escribir_fuente(libro, cuadro)
        with self.assertRaises(tce.ErrorTabulados) as error:
            lce.escribir_valores_informalidad(libro, cuadro, [{"codigo": "999991"}, {"codigo": "999992"}],
                                              cuadro_37_de(unidades, sin=("Clase 999992",)))
        self.assertIn("Clase 999992: no tiene renglón Total en el tabulado 37", str(error.exception))
        self.assertNotIn("Valores_Informalidad", libro.sheetnames)

    def test_suma_sin_rector_con_una_clase_99(self):
        unidades = [unidad_31("Clase 999991", 20, CUATRO_COMPLETOS),
                    unidad_31("Clase 999992", 40, {}, todos=(64, 5, 1120, 9, 3))]
        ruta, res = generar_vi(unidades, [{"codigo": "999991"}, {"codigo": "999992"}], self.dir)
        ws = load_workbook(ruta)["Valores_Informalidad"]
        self.assertEqual([ws[f"A{r}"].value for r in (2, 8, 14)],
                         ["Suma de las 2 clases", "Clase 999991", "Clase 999992"])
        self.assertEqual(ws["C2"].value, '=IF($J2="No","No disponible",C8+C14)')
        self.assertEqual(ws["J5"].value, '=IF(OR(J11="No",J17="No"),"No","Sí")')
        self.assertEqual(ws["B7"].value, lce.SIN_COMPROBACION_AGRUPADOS)
        self.assertEqual(ws.max_row, 19, "Sin rector no hay comprobación «suma de clases − rector»")
        s = bloque_vi(res, "Suma de las 2 clases")
        self.assertEqual([f["J"] for f in s], ["Sí", "No", "No", "No", "No"])
        self.assertEqual([s[0][v] for v in VARS_VI], [25, 39, 13, 26])
        self.assertTrue(all(f[v] == "No disponible" for f in s[1:] for v in VARS_VI))

    def test_rector_con_comprobacion_de_las_clases(self):
        clases = [unidad_31("Clase 999991", 40, CUATRO_COMPLETOS), unidad_31("Clase 999992", 60, CUATRO_COMPLETOS)]
        dobles = {n: tuple(2 * x for x in t) for n, t in CUATRO_COMPLETOS.items()}
        unidades = [unidad_31("Rama 9999", 20, dobles)] + clases
        codigos = [{"codigo": "9999", "rol": "rector"}, {"codigo": "999991", "rol": "desglose"},
                   {"codigo": "999992", "rol": "desglose"}]
        ruta, res = generar_vi(unidades, codigos, self.dir)
        ws = load_workbook(ruta)["Valores_Informalidad"]
        self.assertEqual([ws[f"A{r}"].value for r in (2, 8, 14)], ["Rama 9999", "Clase 999991", "Clase 999992"])
        self.assertTrue(all(ws.cell(row=20, column=c).value is None for c in range(1, 11)))
        self.assertEqual([ws["B21"].value, ws["C21"].value],
                         ["Comprobación: suma de las 2 clases − rama (total)", "=C8+C14-C2"])
        self.assertEqual(res["avisos"], [])

    def test_va_e_informalidad_en_el_orden_del_manual_y_las_dos_notas(self):
        u37 = unidad_37("Clase 999991", 20, DOCE_COMPLETOS)
        u31 = unidad_31("Clase 999991", 20, {}, todos=(780, 20, 2340, 30, 10))
        c37, c31 = cuadro_37([u37]), cuadro_31([u31])
        libro = Workbook()
        lce.escribir_fuente(libro, c37)
        lce.escribir_fuente(libro, c31)
        lce.escribir_valores_absolutos(libro, c37, [{"codigo": "999991"}])
        lce.escribir_valores_informalidad(libro, c31, [{"codigo": "999991"}], c37)
        nombres = libro.sheetnames
        self.assertLess(nombres.index("Valores_Absolutos"), nombres.index("Valores_Informalidad"))
        self.assertLess(nombres.index("Valores_Informalidad"), nombres.index("Fuente_37"))
        notas = [c.value for c in libro["Notas"]["A"]]
        self.assertEqual(notas, lce.NOTA_VALORES_ABSOLUTOS + [None] + lce.NOTA_VALORES_INFORMALIDAD)


def generar_vi_real(clave, carpeta, con_va=False):
    """Fuente_31 (y, con `con_va`, Fuente_37 y Valores_Absolutos) y Valores_Informalidad de una
    industria real; guarda el libro y devuelve (cuadros, ruta, resultado de Valores_Informalidad)."""
    cuadros = cuadros_reales(clave, ["GENNCE24_02", "FORINCE24_01"])
    codigos = catalogo.obtener(clave)["codigos"]
    libro = Workbook()
    if con_va:
        lce.escribir_fuente(libro, cuadros["GENNCE24_02"])
    lce.escribir_fuente(libro, cuadros["FORINCE24_01"])
    if con_va:
        lce.escribir_valores_absolutos(libro, cuadros["GENNCE24_02"], codigos)
    resultado = lce.escribir_valores_informalidad(libro, cuadros["FORINCE24_01"], codigos, cuadros["GENNCE24_02"])
    ruta = Path(carpeta) / f"Libro_CE_VI_{clave}.xlsx"
    libro.save(ruta)
    return cuadros, ruta, resultado


@unittest.skipUnless(CARPETA_REAL.is_dir(),
                     f"OMITIDA: no está la carpeta de tabulados {CARPETA_REAL} "
                     "(se indica con la variable de entorno CE2024_TABULADOS)")
class ValoresInformalidadGraficaReal(unittest.TestCase):
    """Valores_Informalidad de Gráfica contra el libro manual, celda por celda: lo único distinto
    es el fin del rango de Fuente_31 ($30 -> $23, sin las subramas), la fórmula de J (se compara
    su resultado) y la celda suelta G9 del manual."""

    @classmethod
    def setUpClass(cls):
        cls._tmp = tempfile.TemporaryDirectory()
        cls.cuadros, cls.ruta, cls.res = generar_vi_real("grafica", cls._tmp.name, con_va=True)
        cls.gen = filas_de(cls.ruta, "Valores_Informalidad")
        cls.man = filas_de(LIBRO_GRAFICA, "Valores_Informalidad")
        cls.man_v = filas_de(LIBRO_GRAFICA, "Valores_Informalidad", data_only=True)
        cls.ultima = len(filas_de(cls.ruta, "Fuente_31"))

    @classmethod
    def tearDownClass(cls):
        cls._tmp.cleanup()

    def test_libro_de_referencia_fijado(self):
        self.assertEqual(hashlib.sha256(LIBRO_GRAFICA.read_bytes()).hexdigest(), SHA256_LIBRO_GRAFICA)

    def test_fuente_31_termina_en_la_fila_23(self):
        self.assertEqual(self.ultima, 23)              # 17 renglones del catálogo desde la fila 7

    def test_celda_por_celda_contra_el_manual(self):
        filas = max(len(self.gen), len(self.man))
        columnas = max(len(f) for f in self.gen + self.man)
        diferencias, formulas_j = [], 0
        for r in range(1, filas + 1):
            g_fila = self.gen[r - 1] if r <= len(self.gen) else []
            m_fila = self.man[r - 1] if r <= len(self.man) else []
            for i in range(columnas):
                g, m = celda(g_fila, i), celda(m_fila, i)
                es_formula = isinstance(m, str) and m.startswith("=")
                if i == 9 and es_formula:
                    formulas_j += 1                     # J: se compara su resultado (otra prueba)
                    continue
                if es_formula:
                    m = m.replace("$30", f"${self.ultima}")
                if g != m:
                    diferencias.append((f"{get_column_letter(i + 1)}{r}", g, m))
        self.assertEqual(diferencias, [("G9", None, 1)], "La única diferencia aprobada es la celda suelta G9")
        self.assertEqual((filas, formulas_j), (27, 20))

    def test_formula_de_j(self):
        for r, f in self.res["filas"].items():
            self.assertEqual(self.gen[r - 1][9], formula_j_vi(r, self.ultima), f"J{r}")

    def test_cifras_y_disponible_de_python_contra_las_del_manual(self):
        numeros, no_disp, jotas = 0, 0, 0
        for r, py in self.res["filas"].items():
            mv = self.man_v[r - 1]
            self.assertEqual(py["J"], mv[9], f"J{r}")
            jotas += 1
            for i, letra in enumerate(VARS_VI, 2):
                if isinstance(mv[i], str):
                    self.assertEqual((py[letra], mv[i]), ("No disponible", "No disponible"), f"{letra}{r}")
                    no_disp += 1
                else:
                    self.assertEqual(con_tipo([esperado(py[letra])]), con_tipo([esperado(mv[i])]), f"{letra}{r}")
                    numeros += 1
        self.assertEqual((numeros, no_disp, jotas), (64, 16, 20))

    def test_anchos_del_manual(self):
        ws = load_workbook(self.ruta)["Valores_Informalidad"]
        man = load_workbook(LIBRO_GRAFICA)["Valores_Informalidad"]
        self.assertEqual({c: ws.column_dimensions[c].width for c in "ABCDEFG"},
                         {c: man.column_dimensions[c].width for c in "ABCDEFG"})

    def test_sin_avisos_y_las_dos_notas(self):
        self.assertEqual(self.res["avisos"], [])
        notas = [c.value for c in load_workbook(self.ruta)["Notas"]["A"]]
        self.assertEqual(notas, lce.NOTA_VALORES_ABSOLUTOS + [None] + lce.NOTA_VALORES_INFORMALIDAD)

    def test_orden_de_las_hojas(self):
        wb = load_workbook(self.ruta, read_only=True)
        try:
            nombres = wb.sheetnames
        finally:
            wb.close()                             # en Windows, un libro abierto no deja borrar la carpeta
        self.assertEqual(nombres, ["Notas", "Sheet", "Valores_Absolutos", "Valores_Informalidad",
                                   "Fuente_37", "Fuente_31"])


class _InformalidadReal:
    """Pruebas comunes de Valores_Informalidad con datos reales de las industrias nuevas. Cada
    subclase da CLAVE, ETIQUETAS (primer renglón de cada bloque), TOTAL (UE, personal, mujeres y
    hombres informales del primer bloque, según la muestra del 1 dic 2026,
    C:\\INEGI\\muestra_tutora_2026-12-02), CON_TODOS (unidades con «99) Todos») y FINAL (texto y
    fórmula de la comprobación del rector, o None sin rector)."""

    CON_TODOS = ()

    @classmethod
    def setUpClass(cls):
        cls._tmp = tempfile.TemporaryDirectory()
        cls.cuadros, cls.ruta, cls.res = generar_vi_real(cls.CLAVE, cls._tmp.name)
        cls.ws = load_workbook(cls.ruta)["Valores_Informalidad"]

    @classmethod
    def tearDownClass(cls):
        cls._tmp.cleanup()

    def test_bloques_en_el_orden_de_la_hoja(self):
        self.assertEqual([self.ws[f"A{2 + 6 * i}"].value for i in range(len(self.ETIQUETAS))], self.ETIQUETAS)

    def test_total_del_primer_bloque(self):
        total = self.res["filas"][2]
        self.assertEqual(total["J"], "Sí")
        self.assertEqual(con_tipo([total[v] for v in VARS_VI]), con_tipo(list(self.TOTAL)))

    def test_99_todos_no_disponible_y_ceros_publicados(self):
        suma = self.ETIQUETAS[0].startswith("Suma de")
        for etiqueta in self.ETIQUETAS[1 if suma else 0:]:
            b = bloque_vi(self.res, etiqueta)
            if etiqueta in self.CON_TODOS:
                self.assertEqual([f["J"] for f in b], ["Sí", "No", "No", "No", "No"], etiqueta)
            else:
                self.assertEqual([f["J"] for f in b], ["Sí"] * 5, etiqueta)
                for f in b[2:]:                    # 11 a 50 y más: ceros publicados por el INEGI
                    self.assertEqual(con_tipo([f[v] for v in VARS_VI]), con_tipo([0] * 4), f"{etiqueta}, {f['B']}")
        if suma:
            esperado_j = ["Sí"] + (["No"] * 4 if self.CON_TODOS else ["Sí"] * 4)
            self.assertEqual([f["J"] for f in bloque_vi(self.res, self.ETIQUETAS[0])], esperado_j)

    def test_comprobacion_final(self):
        ultima_fila = 1 + 6 * len(self.ETIQUETAS)
        if self.FINAL is None:
            self.assertEqual(self.ws.max_row, ultima_fila)
        else:
            self.assertEqual([self.ws[f"B{ultima_fila + 2}"].value, self.ws[f"C{ultima_fila + 2}"].value],
                             list(self.FINAL))
            self.assertEqual(self.ws.max_row, ultima_fila + 2)

    def test_sin_avisos(self):
        self.assertEqual(self.res["avisos"], [])

    def test_mujeres_mas_hombres_igual_personal_informal(self):
        for r, f in self.res["filas"].items():
            if f["J"] == "Sí":
                self.assertEqual(f["E"] + f["F"], f["D"], f"fila {r}")


@unittest.skipUnless(CARPETA_REAL.is_dir(),
                     f"OMITIDA: no está la carpeta de tabulados {CARPETA_REAL} "
                     "(se indica con la variable de entorno CE2024_TABULADOS)")
class InformalidadQuimicaReal(_InformalidadReal, unittest.TestCase):
    """Química (15 clases, sin rector): 325110, 325212 y 325920 traen «99) Todos», así que los 4
    estratos de «Suma de las 15 clases» quedan «No disponible»; su Total es la suma de los 15."""

    CLAVE = "quimica"
    ETIQUETAS = ["Suma de las 15 clases"] + [f"Clase {c['codigo']}" for c in catalogo.obtener("quimica")["codigos"]]
    TOTAL = (1053, 2390, 621, 1769)
    CON_TODOS = ("Clase 325110", "Clase 325212", "Clase 325920")
    FINAL = None


@unittest.skipUnless(CARPETA_REAL.is_dir(),
                     f"OMITIDA: no está la carpeta de tabulados {CARPETA_REAL} "
                     "(se indica con la variable de entorno CE2024_TABULADOS)")
class InformalidadFarmaceuticaReal(_InformalidadReal, unittest.TestCase):
    """Farmacéutica: Rama 3254 rector y clases 325411 (también en Química) y 325412."""

    CLAVE = "farmaceutica"
    ETIQUETAS = ["Rama 3254", "Clase 325411", "Clase 325412"]
    TOTAL = (133, 264, 129, 135)
    FINAL = ("Comprobación: suma de las 2 clases − rama (total)", "=C8+C14-C2")


@unittest.skipUnless(CARPETA_REAL.is_dir(),
                     f"OMITIDA: no está la carpeta de tabulados {CARPETA_REAL} "
                     "(se indica con la variable de entorno CE2024_TABULADOS)")
class InformalidadConstruccionReal(_InformalidadReal, unittest.TestCase):
    """Construcción: Sector 23 rector y subsectores 236, 237 y 238 (fórmula extendida de «Código»)."""

    CLAVE = "construccion"
    ETIQUETAS = ["Sector 23", "Subsector 236", "Subsector 237", "Subsector 238"]
    TOTAL = (2280, 4110, 490, 3620)
    FINAL = ("Comprobación: suma de los 3 subsectores − sector (total)", "=C8+C14+C20-C2")


@unittest.skipUnless(CARPETA_REAL.is_dir(),
                     f"OMITIDA: no está la carpeta de tabulados {CARPETA_REAL} "
                     "(se indica con la variable de entorno CE2024_TABULADOS)")
class InformalidadMensajeriaReal(_InformalidadReal, unittest.TestCase):
    """Mensajería: Subsector 492 rector y ramas 4921 y 4922; 4922 trae «99) Todos»."""

    CLAVE = "mensajeria"
    ETIQUETAS = ["Subsector 492", "Rama 4921", "Rama 4922"]
    TOTAL = (934, 1995, 900, 1095)
    CON_TODOS = ("Rama 4922",)
    FINAL = ("Comprobación: suma de las 2 ramas − subsector (total)", "=C8+C14-C2")


@unittest.skipUnless(CARPETA_REAL.is_dir(),
                     f"OMITIDA: no está la carpeta de tabulados {CARPETA_REAL} "
                     "(se indica con la variable de entorno CE2024_TABULADOS)")
class InformalidadAutotransporteReal(_InformalidadReal, unittest.TestCase):
    """Autotransporte de carga: Subsector 484 rector y ramas 4841 y 4842."""

    CLAVE = "autotransporte_de_carga"
    ETIQUETAS = ["Subsector 484", "Rama 4841", "Rama 4842"]
    TOTAL = (422, 947, 75, 872)
    FINAL = ("Comprobación: suma de las 2 ramas − subsector (total)", "=C8+C14-C2")


# =========================================================================== temas solo por rama
# Contrato (decisión de Alejandro del 11 dic 2026; libro_ce.escribir_valores_tema): las hojas
# Valores_Discapacidad, Valores_TIC, Valores_Ventas_Internet y Valores_Financiamiento del libro
# manual de Gráfica (filas 1 a 8, referencias directas a la hoja Fuente). Rasgo declarado «temas
# solo por rama»: una clase del catálogo se presenta con su rama completa, cada rama por separado
# y con nota; el total de la industria queda vacío (nunca se suman ramas ni se reparte una rama);
# las clases dicen «Solo a nivel rama»; lo confidencial o ausente, «No disponible» (nunca un 0).

# Columnas del tabulado 22 (base 0) en el cuadro sintético: G a L, como en el real.
RUTAS_22 = [(6, "unidades economicas > total", "numero"),
            (7, "unidades economicas > no contrataron personal con discapacidad", "numero"),
            (8, "unidades economicas > si contrataron personal con discapacidad", "numero"),
            (9, "personal ocupado > total", "numero de personas"),
            (10, "personal ocupado > en unidades economicas que no contrataron personal con discapacidad",
             "numero de personas"),
            (11, "personal ocupado > en unidades economicas que si contrataron personal con discapacidad",
             "numero de personas")]
ESTRATOS_TEMA = ["   Total de la actividad", "   0 a 10", "   De 11 a 50", "   De 51 a 250", "   De 251 y más"]
VARS_DISC = "CDEFGH"
HOJAS_TEMA = {"DISCNCE24_01": "Valores_Discapacidad", "TICSNCE24_01": "Valores_TIC",
              "ECOMNCE24_02": "Valores_Ventas_Internet", "CREDNCE24_01": "Valores_Financiamiento"}


def cifras_22(ue_no, ue_si, po_no, po_si):
    """Cifras SINTÉTICAS de las columnas G a L de un renglón del 22 (totales = no + sí)."""
    return [ue_no + ue_si, ue_no, ue_si, po_no + po_si, po_no, po_si]


def unidad_22(etiqueta, fila0, estratos, todos=None):
    """Unidad SINTÉTICA del tabulado 22. `estratos`: {núm. de estrato (1 a 4): (ue_no, ue_si, po_no,
    po_si)}; `todos`, el renglón «99) Todos». El Total es la suma de los estratos y de «99) Todos»."""
    partes = list(estratos.values()) + ([todos] if todos else [])
    total = tuple(sum(p[i] for p in partes) for i in range(4))
    renglones = [(fila0, None, cifras_22(*total))]
    for i, (n, t) in enumerate(sorted(estratos.items()), 1):
        renglones.append((fila0 + i, CUATRO[n - 1], cifras_22(*t)))
    if todos:
        renglones.append((fila0 + len(renglones), "99) Todos", cifras_22(*todos)))
    return (etiqueta, renglones)


def cuadro_22(unidades):
    cuadro = cuadro_sintetico("DISCNCE24_01", unidades)
    cuadro.variables = list(RUTAS_22)
    cuadro.esquema = 4
    return cuadro


CUATRO_22 = {1: (80, 2, 150, 10), 2: (10, 3, 200, 60), 3: (2, 2, 300, 400), 4: (0, 1, 0, 900)}


def generar_tema(unidades_22, codigos, carpeta, unidades_37=()):
    """Fuente_37, Valores_Absolutos (si hay unidades del 37), Fuente_22 y Valores_Discapacidad."""
    c37, c22 = cuadro_37(list(unidades_37)), cuadro_22(unidades_22)
    libro = Workbook()
    if unidades_37:
        lce.escribir_fuente(libro, c37)
        lce.escribir_valores_absolutos(libro, c37, codigos)
    lce.escribir_fuente(libro, c22)
    resultado = lce.escribir_valores_tema(libro, c22, codigos, c37)
    ruta = Path(carpeta) / "Libro_CE_TEMA_SINTETICO.xlsx"
    libro.save(ruta)
    return ruta, resultado


class UnidadesTemas(unittest.TestCase):
    def test_clases_de_varias_ramas_van_por_rama_completa(self):
        codigos = [{"codigo": "325110"}, {"codigo": "325120"}, {"codigo": "325411"}, {"codigo": "325520.0"}]
        u = lce.unidades_temas(codigos)
        self.assertEqual([(x["codigo"], x["nivel"], x["completa"], x["clases"]) for x in u],
                         [("3251", "Rama", True, ["325110", "325120"]), ("3254", "Rama", True, ["325411"]),
                          ("3255", "Rama", True, ["325520"])])
        self.assertEqual(lce.codigos_temas(codigos), ["3251", "3254", "3255"])

    def test_rector_rama_con_sus_clases_es_una_sola_unidad_no_completa(self):
        codigos = [{"codigo": "323111", "rol": "desglose"}, {"codigo": "3231", "rol": "rector"},
                   {"codigo": "323120", "rol": "desglose"}]
        u = lce.unidades_temas(codigos)
        self.assertEqual([(x["codigo"], x["rol"], x["completa"], x["clases"]) for x in u],
                         [("3231", "rector", False, ["323111", "323120"])])

    def test_ramas_subsectores_y_sectores_son_su_propia_unidad(self):
        codigos = [{"codigo": "23", "rol": "rector"}, {"codigo": "236", "rol": "desglose"},
                   {"codigo": "4921"}]
        self.assertEqual([(x["codigo"], x["completa"], x["clases"]) for x in lce.unidades_temas(codigos)],
                         [("23", False, []), ("236", False, []), ("4921", False, [])])

    def test_nota_de_la_3254_de_quimica_nombra_la_325412_de_farmaceutica(self):
        codigos = catalogo.obtener("quimica")["codigos"]
        lineas = lce._notas_unidades(lce.unidades_temas(codigos), codigos, "Suma de las 15 clases")
        rama = next(t for t in lineas if t.startswith("   Rama 3254:"))
        self.assertIn("la clase 325411", rama)
        self.assertIn("325412 (la industria farmacéutica)", rama)
        self.assertTrue(any(t.startswith("   Suma de las 15 clases: queda sin cifras") for t in lineas))


class ValoresTemaSintetica(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self._tmp.name)

    def tearDown(self):
        self._tmp.cleanup()

    def test_rector_rama_igual_al_manual_y_clases_solo_a_nivel_rama(self):
        codigos = [{"codigo": "9999", "rol": "rector"}, {"codigo": "999911", "rol": "desglose"},
                   {"codigo": "999912", "rol": "desglose"}]
        ue = sum(t[0] + t[1] for t in CUATRO_22.values())
        u37 = [unidad_37("Rama 9999", 100, {1: (ue, 2020, 10.0)}),
               unidad_37("Clase 999911", 120, {1: (ue - 1, 1000, 6.0)}),
               unidad_37("Clase 999912", 140, {1: (1, 1020, 4.0)})]
        ruta, res = generar_tema([unidad_22("Rama 9999", 20, CUATRO_22)], codigos, self.dir, u37)
        ws = load_workbook(ruta)["Valores_Discapacidad"]
        self.assertEqual([c.value for c in ws[1]][:10], ["Código", "Estrato", "UE total",
                         "UE que no contrataron personal con discapacidad", "UE que sí contrataron",
                         "Personal ocupado total", "Personal en UE que no contrataron",
                         "Personal en UE que sí contrataron", "Comprobación UE (no + sí − total)",
                         "Comprobación personal (no + sí − total)"])
        for k, texto in enumerate(ESTRATOS_TEMA):
            r = 2 + k
            self.assertEqual([ws[f"A{r}"].value, ws[f"B{r}"].value], ["Rama 9999", texto])
            for letra, col in zip(VARS_DISC, "GHIJKL"):
                self.assertEqual(ws[f"{letra}{r}"].value, f"=Fuente_22!{col}{7 + k}")
            self.assertEqual([ws[f"I{r}"].value, ws[f"J{r}"].value], [f"=D{r}+E{r}-C{r}", f"=G{r}+H{r}-F{r}"])
        self.assertEqual([ws[f"{c}7"].value for c in "ABCH"],
                         ["Rama 9999", lce.COMPROBACION, "=SUM(C3:C6)-C2", "=SUM(H3:H6)-H2"])
        self.assertEqual([ws[f"{c}8"].value for c in "ABCDF"],
                         ["Rama 9999", lce.COMPROBACION_37, "=C2-Valores_Absolutos!C2", None,
                          "=F2-Valores_Absolutos!D2"])
        self.assertTrue(all(c.value is None for c in ws[9]))
        self.assertEqual([[c.value for c in ws[r]][:4] for r in (10, 11)],
                         [["Clase 999911", "Solo a nivel rama", "Solo a nivel rama", "Solo a nivel rama"],
                          ["Clase 999912", "Solo a nivel rama", "Solo a nivel rama", "Solo a nivel rama"]])
        self.assertEqual(ws.max_row, 11)
        self.assertEqual([res["filas"][2][v] for v in VARS_DISC], [100, 92, 8, 2020, 650, 1370])
        self.assertEqual([res["filas"][r]["I"] for r in range(2, 7)], [0] * 5)
        self.assertEqual([res["filas"][8][v] for v in "CF"], [0, 0])
        self.assertEqual(res["avisos"], [])
        notas = [c.value for c in load_workbook(ruta)["Notas"]["A"]]
        self.assertEqual(notas[-len(lce.NOTA_TEMAS) - 2:],
                         lce.NOTA_TEMAS + ["   Solo a nivel rama: 999911, 999912."] + lce.HOJA_DISCAPACIDAD.nota)

    def test_clases_de_dos_ramas_sin_rector(self):
        codigos = [{"codigo": "999811"}, {"codigo": "999911"}, {"codigo": "999912"}]
        ruta, res = generar_tema([unidad_22("Rama 9998", 20, CUATRO_22), unidad_22("Rama 9999", 40, CUATRO_22)],
                                 codigos, self.dir)
        ws = load_workbook(ruta)["Valores_Discapacidad"]
        self.assertEqual([ws[f"A{r}"].value for r in (2, 8, 15)], ["Suma de las 3 clases", "Rama 9998", "Rama 9999"])
        for r in range(2, 7):                               # el total de la industria, sin cifras
            self.assertEqual([ws[f"B{r}"].value] + [ws[f"{c}{r}"].value for c in "CDEFGHIJ"],
                             [ESTRATOS_TEMA[r - 2]] + [None] * 8)
        self.assertEqual(ws["B7"].value, lce.SIN_CIFRAS_INDUSTRIA)
        self.assertEqual([ws["B14"].value, ws["C14"].value], [lce.SIN_COMPROBACION_37, None])
        self.assertEqual(ws["C15"].value, "=Fuente_22!G12")  # la 9999 empieza en la fila 12 de Fuente_22
        self.assertEqual([ws[f"A{r}"].value for r in (23, 24, 25)], ["Clase 999811", "Clase 999911", "Clase 999912"])
        self.assertEqual(ws.max_row, 25)
        notas = [c.value for c in load_workbook(ruta)["Notas"]["A"]]
        self.assertIn("   Rama 9998: es la rama completa. De esta rama, la industria tiene la clase 999811; las "
                      "cifras incluyen todas las clases de la rama. No se reparten entre clases.", notas)
        self.assertIn("   Rama 9999: es la rama completa. De esta rama, la industria tiene las clases 999911, "
                      "999912; las cifras incluyen todas las clases de la rama. No se reparten entre clases.", notas)
        self.assertEqual(res["avisos"], [])

    def test_celda_confidencial_no_disponible_y_sin_comprobacion(self):
        etiqueta, renglones = unidad_22("Rama 9999", 20, CUATRO_22)
        renglones[3][2][2] = "C"                          # I (UE que sí contrataron) de «03) 51 a 250»
        ruta, res = generar_tema([(etiqueta, renglones)], [{"codigo": "9999"}], self.dir)
        f = res["filas"]
        self.assertEqual((f[5]["E"], f[5]["I"], f[5]["J"]), ("No disponible", "Sin comprobación", 0))
        self.assertEqual((f[7]["E"], f[7]["C"]), ("Sin comprobación", 0))
        ws = load_workbook(ruta)["Valores_Discapacidad"]
        self.assertEqual([ws["E5"].value, ws["I5"].value, ws["E7"].value],
                         ["No disponible", "Sin comprobación", "Sin comprobación"])
        self.assertEqual(len(res["avisos"]), 1, res["avisos"])
        self.assertIn("Rama 9999, De 51 a 250 (Fuente_22!I10, UE que sí contrataron): texto «C»", res["avisos"][0])

    def test_99_todos_deja_los_estratos_no_disponibles_sin_ceros(self):
        ruta, res = generar_tema([unidad_22("Rama 9999", 20, {}, todos=(92, 8, 650, 1370))],
                                 [{"codigo": "9999"}], self.dir)
        f = res["filas"]
        self.assertEqual([f[2][v] for v in VARS_DISC], [100, 92, 8, 2020, 650, 1370])
        self.assertTrue(all(f[r][v] == "No disponible" for r in range(3, 7) for v in VARS_DISC))
        self.assertTrue(all(f[7][v] == "Sin comprobación" for v in VARS_DISC))
        self.assertEqual(len(res["avisos"]), 4)
        self.assertIn("estratos agrupados por confidencialidad", res["avisos"][0])

    def test_estrato_ausente_sin_99_no_se_toma_como_cero(self):
        estratos = {n: CUATRO_22[n] for n in (1, 2, 3)}
        _, res = generar_tema([unidad_22("Rama 9999", 20, estratos)], [{"codigo": "9999"}], self.dir)
        self.assertTrue(all(res["filas"][6][v] == "No disponible" for v in VARS_DISC))
        self.assertEqual(len(res["avisos"]), 1, res["avisos"])
        self.assertIn("no trae el estrato «De 251 y más»; su renglón queda «No disponible»: no se toma como 0",
                      res["avisos"][0])

    def test_total_de_ue_distinto_del_37_detiene_la_hoja(self):
        codigos = [{"codigo": "9999", "rol": "rector"}]
        c37 = cuadro_37([unidad_37("Rama 9999", 100, {1: (101, 1500, 10.0)})])
        c22 = cuadro_22([unidad_22("Rama 9999", 20, CUATRO_22)])
        libro = Workbook()
        lce.escribir_fuente(libro, c37)
        lce.escribir_valores_absolutos(libro, c37, codigos)
        lce.escribir_fuente(libro, c22)
        with self.assertRaises(tce.ErrorTabulados) as error:
            lce.escribir_valores_tema(libro, c22, codigos, c37)
        self.assertIn("Rama 9999: UE total del Total es 100 en Valores_Discapacidad", str(error.exception))
        self.assertIn("No se escribe la hoja Valores_Discapacidad.", str(error.exception))
        self.assertNotIn("Valores_Discapacidad", libro.sheetnames)

    def test_unidad_sin_total_detiene_la_hoja(self):
        c22 = cuadro_22([unidad_22("Rama 9999", 20, CUATRO_22)])
        libro = Workbook()
        lce.escribir_fuente(libro, c22)
        with self.assertRaises(tce.ErrorTabulados) as error:
            lce.escribir_valores_tema(libro, c22, [{"codigo": "999811"}, {"codigo": "999911"}], cuadro_37([]))
        self.assertIn("la unidad 9998 no tiene renglón Total", str(error.exception))
        self.assertNotIn("Valores_Discapacidad", libro.sheetnames)
        self.assertNotIn("Notas", libro.sheetnames)


_CUADROS_TEMAS = {}


def cuadros_temas_reales(clave):
    """Los cuatro cuadros de temas de una industria, leídos con codigos_temas (una vez por corrida)."""
    if clave not in _CUADROS_TEMAS:
        cuadros_reales(clave, [])                          # localiza los archivos
        codigos = lce.codigos_temas(catalogo.obtener(clave)["codigos"])
        leidos = OrderedDict()
        for cid in HOJAS_TEMA:
            cuadros = [c for c in (tce.leer_cuadro(f, codigos) for f in _FUENTES_REALES[cid]) if not c.universo_parcial]
            assert len(cuadros) == 1, f"Hay {len(cuadros)} archivos con el cuadro {cid}"
            leidos[cid] = cuadros[0]
        _CUADROS_TEMAS[clave] = leidos
    return _CUADROS_TEMAS[clave]


def generar_temas_real(clave, carpeta):
    """Fuente_37, Valores_Absolutos y las cuatro hojas de temas de una industria real."""
    c37 = cuadro_37_real(clave)
    codigos = catalogo.obtener(clave)["codigos"]
    temas = cuadros_temas_reales(clave)
    libro = Workbook()
    lce.escribir_fuente(libro, c37)
    lce.escribir_valores_absolutos(libro, c37, codigos)
    for cuadro in temas.values():
        lce.escribir_fuente(libro, cuadro)
    resultados = {HOJAS_TEMA[cid]: lce.escribir_valores_tema(libro, cuadro, codigos, c37)
                  for cid, cuadro in temas.items()}
    ruta = Path(carpeta) / f"Libro_CE_TEMAS_{clave}.xlsx"
    libro.save(ruta)
    return temas, ruta, resultados


@unittest.skipUnless(CARPETA_REAL.is_dir(),
                     f"OMITIDA: no está la carpeta de tabulados {CARPETA_REAL} "
                     "(se indica con la variable de entorno CE2024_TABULADOS)")
class TemasGraficaReal(unittest.TestCase):
    """Las cuatro hojas de Gráfica contra el libro manual: filas 1 a 8 celda por celda (fórmulas y
    textos), las cifras de Python contra las que guardó Excel y los anchos. Lo único que el manual
    no tiene son los renglones de las 3 clases («Solo a nivel rama»), desde la fila 10."""

    @classmethod
    def setUpClass(cls):
        cls._tmp = tempfile.TemporaryDirectory()
        cls.temas, cls.ruta, cls.res = generar_temas_real("grafica", cls._tmp.name)

    @classmethod
    def tearDownClass(cls):
        cls._tmp.cleanup()

    def test_se_leen_con_la_rama_3231(self):
        self.assertEqual(lce.codigos_temas(catalogo.obtener("grafica")["codigos"]), ["3231"])

    def test_filas_1_a_8_celda_por_celda(self):
        for hoja in HOJAS_TEMA.values():
            with self.subTest(hoja=hoja):
                gen, man = filas_de(self.ruta, hoja), filas_de(LIBRO_GRAFICA, hoja)
                self.assertEqual(len(man), 8)
                columnas = max(len(f) for f in gen + man)
                diferencias = [(f"{get_column_letter(i + 1)}{r}", celda(gen[r - 1], i), celda(man[r - 1], i))
                               for r in range(1, 9) for i in range(columnas)
                               if celda(gen[r - 1], i) != celda(man[r - 1], i)]
                self.assertEqual(diferencias, [])

    def test_cifras_de_python_contra_las_del_manual(self):
        n = 0
        for hoja, res in self.res.items():
            man_v = filas_de(LIBRO_GRAFICA, hoja, data_only=True)
            for r in range(2, 9):
                for i, v in enumerate(man_v[r - 1]):
                    letra = get_column_letter(i + 1)
                    if i < 2 or v is None:
                        continue
                    self.assertEqual(con_tipo([esperado(res["filas"][r][letra])]), con_tipo([esperado(v)]),
                                     f"{hoja}!{letra}{r}")
                    n += 1
        # 5 renglones × (6 + 2) + 6 + comprobaciones contra el 37: 2 en discapacidad (UE y personal) y 1
        # en ventas (solo UE: el tabulado 37 no trae ingresos por suministro); 5 × 12 + 11 + 1 en TIC;
        # 5 × 16 + 15 + 1 en financiamiento. Son las celdas con valor del libro manual (263).
        self.assertEqual(n, (5 * 8 + 6 + 2) + (5 * 8 + 6 + 1) + (5 * 12 + 11 + 1) + (5 * 16 + 15 + 1))

    def test_clases_solo_a_nivel_rama_desde_la_fila_10(self):
        for hoja in HOJAS_TEMA.values():
            gen = filas_de(self.ruta, hoja)
            self.assertEqual(len(gen), 12, hoja)
            self.assertTrue(all(v is None for v in gen[8]), hoja)
            self.assertEqual([f[0] for f in gen[9:]], ["Clase 323111", "Clase 323119", "Clase 323120"])
            self.assertTrue(all(v == lce.SOLO_RAMA for f in gen[9:] for v in f[1:len(f)] if v is not None))

    def test_anchos_del_manual(self):
        gen, man = load_workbook(self.ruta), load_workbook(LIBRO_GRAFICA)
        for hoja in HOJAS_TEMA.values():
            letras = set(man[hoja].column_dimensions) | set(gen[hoja].column_dimensions)
            self.assertEqual({c: gen[hoja].column_dimensions[c].width for c in letras},
                             {c: man[hoja].column_dimensions[c].width for c in letras}, hoja)

    def test_sin_avisos_y_notas_comunes_una_vez(self):
        self.assertEqual({h: r["avisos"] for h, r in self.res.items()}, {h: [] for h in HOJAS_TEMA.values()})
        notas = [c.value for c in load_workbook(self.ruta)["Notas"]["A"]]
        self.assertEqual(notas.count(lce.NOTA_TEMAS[0]), 1)
        self.assertIn("   Solo a nivel rama: 323111, 323119, 323120.", notas)
        self.assertFalse(any(isinstance(t, str) and "es la rama completa" in t for t in notas))


def celda_tabulado(ruta, hoja, celda_ref):
    """Valor de una celda del tabulado original, leído sin el lector."""
    wb = load_workbook(ruta, read_only=True, data_only=True)
    try:
        return wb[hoja][celda_ref].value
    finally:
        wb.close()


@unittest.skipUnless(CARPETA_REAL.is_dir(),
                     f"OMITIDA: no está la carpeta de tabulados {CARPETA_REAL} "
                     "(se indica con la variable de entorno CE2024_TABULADOS)")
class TemasQuimicaReal(unittest.TestCase):
    """Química (15 clases de 6 ramas, sin rector): «Suma de las 15 clases» sin cifras, una rama
    completa por bloque sin comprobación contra el 37 y las 15 clases «Solo a nivel rama». Tres
    celdas se comparan con el tabulado original leído sin el lector."""

    RAMAS = ["3251", "3252", "3253", "3254", "3255", "3259"]
    # (hoja, celda de la hoja, archivo del tabulado, celda del tabulado): revisadas a mano el 11 dic 2026.
    A_MANO = [("Valores_Discapacidad", "C30", "22_discnce24_01_PO_DiscaRama.xlsx", "G406"),
              ("Valores_TIC", "I11", "80_ticsnce24_01.xlsx", "AE404"),
              ("Valores_Financiamiento", "E45", "18_crednce24_01_UsoFinanciaRama.xlsx", "J432")]

    @classmethod
    def setUpClass(cls):
        cls._tmp = tempfile.TemporaryDirectory()
        cls.temas, cls.ruta, cls.res = generar_temas_real("quimica", cls._tmp.name)

    @classmethod
    def tearDownClass(cls):
        cls._tmp.cleanup()

    def test_se_leen_con_las_6_ramas(self):
        self.assertEqual(lce.codigos_temas(catalogo.obtener("quimica")["codigos"]), self.RAMAS)
        for cuadro in self.temas.values():
            self.assertEqual(list(cuadro.unidades), self.RAMAS, cuadro.id)

    def test_bloques_total_vacio_y_clases(self):
        for hoja in HOJAS_TEMA.values():
            gen = filas_de(self.ruta, hoja)
            self.assertEqual([gen[r - 1][0] for r in [2] + [8 + 7 * i for i in range(6)]],
                             ["Suma de las 15 clases"] + [f"Rama {r}" for r in self.RAMAS], hoja)
            self.assertTrue(all(v is None for f in gen[1:6] for v in f[2:]), f"{hoja}: total con cifras")
            self.assertEqual(gen[6][1], lce.SIN_CIFRAS_INDUSTRIA)
            self.assertEqual([gen[13 + 7 * i][1] for i in range(6)], [lce.SIN_COMPROBACION_37] * 6, hoja)
            clases = [f"Clase {c['codigo']}" for c in catalogo.obtener("quimica")["codigos"]]
            self.assertEqual([f[0] for f in gen[-15:]], clases, hoja)
            self.assertEqual(len(gen), 50 + 15, hoja)

    def test_tres_celdas_contra_el_tabulado_original(self):
        hojas = load_workbook(self.ruta)
        for hoja, ref, archivo, ref_tab in self.A_MANO:
            with self.subTest(hoja=hoja, celda=ref):
                cid = next(c for c, h in HOJAS_TEMA.items() if h == hoja)
                cuadro = self.temas[cid]
                self.assertEqual(cuadro.ruta.name, archivo)
                formula = hojas[hoja][ref].value              # =Fuente_xx!COL fila
                hoja_f, celda_f = formula[1:].split("!")
                fila_f = int(re.sub(r"[A-Z]", "", celda_f))
                origen = hojas[hoja_f].cell(row=fila_f, column=col_rotulo(filas_de(self.ruta, hoja_f), "Fila origen")).value
                self.assertEqual(f"{re.sub(r'[0-9]', '', celda_f)}{origen}", ref_tab)
                self.assertEqual(self.res[hoja]["filas"][int(ref[1:])][ref[0]],
                                 celda_tabulado(cuadro.ruta, cuadro.hoja, ref_tab))

    def test_sin_avisos_y_notas_de_ramas_completas(self):
        self.assertEqual({h: r["avisos"] for h, r in self.res.items()}, {h: [] for h in HOJAS_TEMA.values()})
        notas = [c.value for c in load_workbook(self.ruta)["Notas"]["A"]]
        ramas = [t for t in notas if isinstance(t, str) and "es la rama completa" in t]
        self.assertEqual([t.split(":")[0].strip() for t in ramas], [f"Rama {r}" for r in self.RAMAS])
        self.assertIn("325412 (la industria farmacéutica)", next(t for t in ramas if "Rama 3254" in t))



# =========================================================================== Plantilla (15 dic 2026)
# Contrato (pedido de Alejandro del 15 dic 2026; contrato del nombre en el #169): la hoja
# Plantilla_<código del rector> (Plantilla_<clave> sin rector, con el bloque «Suma de las N …»)
# lleva VALORES, no fórmulas, con el acomodo de la hoja Calzado y el formato de Plantilla_3231 del
# libro manual. Cada cifra es la de la celda de Valores_* que usa el manual; «0 a 10» del 37 es la
# suma de los tres micro; en el 31 y en los temas los micro dicen «Solo en 0 a 10»; los temas de
# una clase y del bloque «Suma» dicen «Solo a nivel rama». Una celda vacía o con otro texto detiene
# la hoja. Pruebas SINTÉTICAS (resultados de las hojas Valores armados a mano) y REALES (Gráfica
# contra el manual y contra la base de datos/; Química).
# datos/ no se versiona: en un worktree sin esos archivos se indica la carpeta con la variable de
# entorno CE_DATOS (solo se lee). Si no están, las pruebas reales de la Plantilla salen OMITIDAS.
CARPETA_DATOS = Path(os.environ.get("CE_DATOS", RAIZ / "datos"))
REFERENCIA_CE = CARPETA_DATOS / "VariablesCE Requeridas_02NOV25.xlsx"
BASE_GRAFICA = CARPETA_DATOS / "VariablesCE_Grafica_2026-11-21.xlsx"
SHA256_BASE_GRAFICA = "42b39648d106f3d20728b9629c3c4a8015a551097172a2264518521c3b1820b0"
LETRAS_VA, LETRAS_VI = "CDEFGH", "CDEF"
HOJAS_VALORES = [lce.HOJA_VALORES_ABSOLUTOS, lce.HOJA_VALORES_INFORMALIDAD] + [h.nombre for h in lce.HOJAS_TEMA.values()]
LETRAS_TEMA = {lce.HOJA_DISCAPACIDAD.nombre: "CDEFGH", lce.HOJA_TIC.nombre: "CDEFGHIJKLM",
               lce.HOJA_VENTAS_INTERNET.nombre: "CDEFGH", lce.HOJA_FINANCIAMIENTO.nombre: "CDEFGHIJKLMNOPQ"}


def referencia_sintetica():
    """Hoja con el acomodo de la de Calzado (SINTÉTICA): B «Denominación», C «Estrato» y desde D las
    columnas de COLUMNAS_PLANTILLA, con su sección combinada en la fila 2."""
    ws = Workbook().active
    ws.title = "Calzado"
    ws["B3"], ws["C3"] = "Denominación", "Estrato"
    grupos = []
    for c, (seccion, encabezado, _, _) in enumerate(lce.COLUMNAS_PLANTILLA, 4):
        ws.cell(3, c, encabezado)
        if grupos and grupos[-1][0] == seccion:
            grupos[-1][2] = c
        else:
            grupos.append([seccion, c, c])
    for seccion, desde, hasta in grupos:
        if seccion:
            ws.cell(2, desde, seccion)
            if hasta > desde:
                ws.merge_cells(start_row=2, start_column=desde, end_row=2, end_column=hasta)
    return ws


def cifra_falsa(hoja, unidad, k, letra):
    """Cifra SINTÉTICA distinta para cada hoja, unidad, renglón y columna."""
    return 100000 * (1 + HOJAS_VALORES.index(hoja)) + 1000 * unidad + 10 * k + ord(letra) - 64


def resultados_falsos(unidades, temas_de, suma=None, cambios=None):
    """Resultados SINTÉTICOS de las seis hojas Valores. `unidades`: [(etiqueta, código)] en el orden
    de Valores_Absolutos (código None = «Suma de …»); `temas_de`: códigos con bloque propio en las
    hojas de tema; `suma`: rótulo del bloque «Suma de …» de las hojas de tema; `cambios`: {(hoja,
    unidad, k, letra): valor}."""
    cambios = cambios or {}

    def valor(hoja, u, k, letra):
        return cambios.get((hoja, u, k, letra), cifra_falsa(hoja, u, k, letra))

    res = OrderedDict()
    for hoja, letras, n, por_bloque in ((lce.HOJA_VALORES_ABSOLUTOS, LETRAS_VA, 7, 8),
                                       (lce.HOJA_VALORES_INFORMALIDAD, LETRAS_VI, 5, 6)):
        filas, bloques = OrderedDict(), []
        for u, (etiqueta, codigo) in enumerate(unidades):
            r0 = 2 + por_bloque * u
            bloques.append((etiqueta, codigo, r0))
            for k in range(n):
                filas[r0 + k] = OrderedDict([("A", etiqueta), ("B", f"estrato {k}")]
                                            + [(l, valor(hoja, u, k, l)) for l in letras])
        res[hoja] = {"filas": filas, "bloques": bloques, "avisos": []}
    for hoja, letras in LETRAS_TEMA.items():
        filas, bloques, r0 = OrderedDict(), [], 2 + (6 if suma else 0)
        for u, (etiqueta, codigo) in enumerate(unidades):
            if codigo not in temas_de:
                continue
            bloques.append({"codigo": codigo, "nivel": tce.nivel_de_codigo(codigo), "etiqueta": etiqueta,
                            "inicio": r0})
            for k in range(5):
                filas[r0 + k] = OrderedDict([("A", etiqueta), ("B", f"estrato {k}")]
                                            + [(l, valor(hoja, u, k, l)) for l in letras])
            r0 += 7
        res[hoja] = {"filas": filas, "bloques": bloques, "avisos": [], "suma": suma}
    return res


CODIGOS_RECTOR = [{"codigo": "9999", "rol": "rector"}, {"codigo": "999911", "rol": "desglose"},
                  {"codigo": "999912", "rol": "desglose"}]
UNIDADES_RECTOR = [("Rama 9999", "9999"), ("Clase 999911", "999911"), ("Clase 999912", "999912")]
NOMBRES_RECTOR = {"9999": "Rama 9999 Rama sintética", "999911": "Clase 999911 Clase uno",
                  "999912": "Clase 999912 Clase dos"}


class PlantillaSintetica(unittest.TestCase):
    """escribir_plantilla con resultados SINTÉTICOS de las hojas Valores."""

    def generar(self, clave="grafica", codigos=CODIGOS_RECTOR, unidades=UNIDADES_RECTOR, temas_de=("9999",),
                suma=None, cambios=None, ref=None, nombres=NOMBRES_RECTOR, mover=None):
        libro = Workbook()
        res = resultados_falsos(unidades, temas_de, suma, cambios)
        if mover:
            res[mover]["bloques"][0]["inicio"] += 7
        salida = lce.escribir_plantilla(libro, clave, codigos, ref or referencia_sintetica(), res, nombres)
        return libro, res, salida

    def test_nombre_y_titulo(self):
        libro, _, salida = self.generar()
        self.assertEqual(libro.sheetnames, ["Notas", "Plantilla_9999", "Sheet"])
        ws = libro["Plantilla_9999"]
        self.assertEqual((ws["B1"].value, ws["B1"].font.b), ("Industria gráfica", True))
        self.assertEqual(salida["titulo"], "Industria gráfica")
        self.assertEqual(lce.titulo_plantilla(catalogo.obtener("autotransporte_de_carga"), "x"),
                         "Autotransporte de carga")
        self.assertEqual(lce.titulo_plantilla(catalogo.obtener("mensajeria"), "x"),
                         "Servicios de mensajería y paquetería")

    def test_casos_sin_decidir_detienen(self):
        for codigos in ([{"codigo": "312120"}], [{"codigo": "31-33", "rol": "rector"}],
                        [{"codigo": "48", "rol": "rector"}, {"codigo": "484"}],
                        [{"codigo": "3231", "rol": "rector"}, {"codigo": "3232", "rol": "rector"}]):
            with self.subTest(codigos=codigos), self.assertRaises(tce.ErrorTabulados):
                lce.nombre_plantilla("x", codigos)
        with self.assertRaises(tce.ErrorTabulados):
            lce.titulo_plantilla({"codigos": []}, "x")

    def test_renglones_y_cifras(self):
        libro, res, salida = self.generar()
        ws = libro["Plantilla_9999"]
        self.assertEqual([ws.cell(r, 3).value for r in range(4, 12)],
                         [e[0] for e in lce.ESTRATOS_PLANTILLA])
        self.assertEqual([ws.cell(4 + 8 * u, 2).value for u in range(3)], list(NOMBRES_RECTOR.values()))
        self.assertEqual(ws.max_row, 3 + 3 * 8)
        va, vi, disc = (lce.HOJA_VALORES_ABSOLUTOS, lce.HOJA_VALORES_INFORMALIDAD,
                        lce.HOJA_DISCAPACIDAD.nombre)
        for u in range(3):
            r = 4 + 8 * u
            self.assertEqual([ws[f"D{r + k}"].value for k in range(7)],
                             [cifra_falsa(va, u, k, "C") for k in range(7)])
            self.assertEqual(ws[f"J{r + 7}"].value, sum(cifra_falsa(va, u, k, "H") for k in (1, 2, 3)))
            self.assertEqual([ws[f"M{r + k}"].value for k in range(8)],
                             [cifra_falsa(vi, u, 0, "F")] + ["Solo en 0 a 10"] * 3
                             + [cifra_falsa(vi, u, k, "F") for k in (2, 3, 4)] + [cifra_falsa(vi, u, 1, "F")])
        self.assertEqual([ws[f"S{4 + k}"].value for k in range(8)],
                         [cifra_falsa(disc, 0, 0, "H")] + ["Solo en 0 a 10"] * 3
                         + [cifra_falsa(disc, 0, k, "H") for k in (2, 3, 4)] + [cifra_falsa(disc, 0, 1, "H")])
        self.assertEqual(ws["AY4"].value, cifra_falsa(lce.HOJA_FINANCIAMIENTO.nombre, 0, 0, "Q"))
        self.assertTrue(all(ws.cell(r, c).value == "Solo a nivel rama" for r in range(12, 28) for c in range(14, 52)))
        self.assertTrue(all(_es_numero(ws.cell(r, c).value) for r in (4, 8, 12, 20) for c in range(4, 14)))
        self.assertEqual((salida["errores"], salida["vacias"]), (0, 0))

    def test_columnas_de_control(self):
        libro, _, _ = self.generar()
        ws = libro["Plantilla_9999"]
        self.assertEqual([ws.cell(3, c).value for c in (53, 54, 56, 57)],
                         [lce.CONTROL_FILA_VI, lce.CONTROL_FILA_TEMA, lce.CONTROL_ERRORES, lce.CONTROL_VACIAS])
        self.assertEqual([ws.cell(r, 53).value for r in range(4, 12)], [2, None, None, None, 4, 5, 6, 3])
        self.assertEqual([ws.cell(r, 54).value for r in range(4, 12)], [2, None, None, None, 4, 5, 6, 3])
        self.assertEqual([ws.cell(r, 53).value for r in (12, 20)], [8, 14])
        self.assertTrue(all(ws.cell(r, 54).value is None for r in range(12, 28)))
        self.assertEqual((ws["BD4"].value, ws["BE4"].value), (0, 0))

    def test_sin_formulas_y_formato_del_manual(self):
        libro, _, _ = self.generar()
        ws = libro["Plantilla_9999"]
        self.assertFalse([c.coordinate for f in ws.iter_rows() for c in f
                          if isinstance(c.value, str) and c.value.startswith("=")])
        self.assertEqual((ws.freeze_panes, ws.sheet_view.zoomScale), ("N4", 70))
        self.assertEqual({k: ws.column_dimensions[k].width for k in lce.ANCHOS_PLANTILLA}, dict(lce.ANCHOS_PLANTILLA))
        self.assertEqual((ws["D4"].number_format, ws["D4"].font.name, ws["D4"].font.sz), ("#,##0", "Arial", 12))
        self.assertEqual((ws["C4"].number_format, ws["AK4"].alignment.horizontal, ws["AJ4"].alignment.horizontal),
                         ("General", "right", None))

    def test_micro_no_disponible_deja_cero_a_diez_no_disponible(self):
        libro, _, _ = self.generar(cambios={(lce.HOJA_VALORES_ABSOLUTOS, 1, 2, "E"): "No disponible"})
        ws = libro["Plantilla_9999"]
        self.assertEqual((ws["F14"].value, ws["F19"].value), ("No disponible", "No disponible"))
        self.assertTrue(_es_numero(ws["E19"].value))

    def test_cero_a_diez_sin_unidades_solo_con_informalidad_avisa_y_sigue(self):
        # Decisión del 15 dic 2026: no se despejan por resta; ningún indicador usa ese denominador.
        libro, _, salida = self.generar(
            cambios={(lce.HOJA_VALORES_ABSOLUTOS, 1, 2, l): "No disponible" for l in LETRAS_VA})
        ws = libro["Plantilla_9999"]
        self.assertEqual(ws["D19"].value, "No disponible")
        self.assertTrue(_es_numero(ws["H19"].value))
        self.assertEqual(len(salida["avisos"]), 1)
        self.assertIn("Clase 999911 Clase uno (fila 19)", salida["avisos"][0])
        self.assertIn("No se despejan por resta", salida["avisos"][0])
        self.assertIn(salida["avisos"][0], " ".join(str(c.value) for c in libro["Notas"]["A"]))

    def test_cero_a_diez_sin_unidades_y_con_temas_detiene(self):
        libro = Workbook()
        res = resultados_falsos(UNIDADES_RECTOR, ("9999",),
                                cambios={(lce.HOJA_VALORES_ABSOLUTOS, 0, 2, l): "No disponible" for l in LETRAS_VA})
        with self.assertRaises(tce.ErrorTabulados) as e:
            lce.escribir_plantilla(libro, "grafica", CODIGOS_RECTOR, referencia_sintetica(), res, NOMBRES_RECTOR)
        texto = " ".join(e.exception.problemas)
        self.assertIn("Rama 9999 Rama sintética (fila 11)", texto)
        self.assertIn("no tiene columna", texto)
        self.assertEqual(libro.sheetnames, ["Sheet"])

    def test_cero_publicado_se_conserva(self):
        libro, _, _ = self.generar(cambios={(lce.HOJA_VALORES_ABSOLUTOS, 0, k, "C"): 0 for k in (1, 2, 3)})
        ws = libro["Plantilla_9999"]
        self.assertEqual([ws[f"D{r}"].value for r in (5, 6, 7, 11)], [0, 0, 0, 0])

    def test_celda_vacia_u_otro_texto_detienen_sin_hoja(self):
        for valor in (None, "Sin comprobación", "C"):
            with self.subTest(valor=valor):
                libro = Workbook()
                res = resultados_falsos(UNIDADES_RECTOR, ("9999",),
                                        cambios={(lce.HOJA_VALORES_INFORMALIDAD, 2, 3, "D"): valor})
                with self.assertRaises(tce.ErrorTabulados) as e:
                    lce.escribir_plantilla(libro, "grafica", CODIGOS_RECTOR, referencia_sintetica(), res,
                                           NOMBRES_RECTOR)
                self.assertIn("K25", " ".join(e.exception.problemas))
                self.assertEqual(libro.sheetnames, ["Sheet"])

    def test_industria_sin_rector_con_bloque_suma(self):
        codigos = [{"codigo": "999911"}, {"codigo": "999912"}]
        unidades = [("Suma de las 2 clases", None), ("Clase 999911", "999911"), ("Clase 999912", "999912")]
        libro, _, _ = self.generar(clave="quimica", codigos=codigos, unidades=unidades, temas_de=(),
                                   suma="Suma de las 2 clases",
                                   nombres={k: v for k, v in NOMBRES_RECTOR.items() if k != "9999"})
        ws = libro["Plantilla_quimica"]
        self.assertEqual((ws["B1"].value, ws["B4"].value, ws["B12"].value),
                         ("Industria química", "Suma de las 2 clases", "Clase 999911 Clase uno"))
        self.assertEqual(ws["D4"].value, cifra_falsa(lce.HOJA_VALORES_ABSOLUTOS, 0, 0, "C"))
        self.assertTrue(all(ws.cell(r, c).value == "Solo a nivel rama" for r in range(4, 28) for c in range(14, 52)))
        self.assertTrue(all(ws.cell(r, 54).value is None for r in range(4, 28)))

    def test_falta_una_columna_en_la_referencia(self):
        ref = referencia_sintetica()
        ref["AY3"] = "Otra cosa"
        with self.assertRaises(tce.ErrorTabulados) as e:
            self.generar(ref=ref)
        self.assertIn("Otra fuente", " ".join(e.exception.problemas))

    def test_unidad_en_otra_fila_de_un_tema_detiene(self):
        with self.assertRaises(tce.ErrorTabulados) as e:
            self.generar(mover=lce.HOJA_TIC.nombre)
        self.assertIn("misma fila", " ".join(e.exception.problemas))

    def test_falta_una_hoja_valores(self):
        libro = Workbook()
        res = resultados_falsos(UNIDADES_RECTOR, ("9999",))
        del res[lce.HOJA_VENTAS_INTERNET.nombre]
        with self.assertRaises(tce.ErrorTabulados):
            lce.escribir_plantilla(libro, "grafica", CODIGOS_RECTOR, referencia_sintetica(), res, NOMBRES_RECTOR)
        self.assertEqual(libro.sheetnames, ["Sheet"])


def _es_numero(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def como_se_guarda(v):
    """El número como lo escribe openpyxl ("%.16g"; opción B del PASO 45.3)."""
    return float("%.16g" % v) if isinstance(v, float) else v


def libro_real(clave, carpeta):
    """El libro completo de una industria real (construir_libro con los cuadros en caché)."""
    cuadros = OrderedDict(cuadros_reales(clave, ["GENNCE24_02", "FORINCE24_01"]))
    cuadros.update(cuadros_temas_reales(clave))
    codigos = catalogo.obtener(clave)["codigos"]
    libro, res, plantilla = lce.construir_libro(clave, codigos, cuadros, load_workbook(REFERENCIA_CE)["Calzado"])
    ruta = Path(carpeta) / f"Libro_CE_{clave}.xlsx"
    libro.save(ruta)
    return ruta, res, plantilla


@unittest.skipUnless(CARPETA_REAL.is_dir() and REFERENCIA_CE.is_file(),
                     f"OMITIDA: falta la carpeta de tabulados {CARPETA_REAL} o la referencia {REFERENCIA_CE}")
class PlantillaGraficaReal(unittest.TestCase):
    """Plantilla_3231 generada contra la del libro manual: los valores que guardó Excel en B4:BE35
    (sin fórmulas), el formato y la base limpia contra la de datos/."""

    @classmethod
    def setUpClass(cls):
        cls._tmp = tempfile.TemporaryDirectory()
        cls.ruta, cls.res, cls.plantilla = libro_real("grafica", cls._tmp.name)
        cls.gen = load_workbook(cls.ruta)["Plantilla_3231"]
        cls.man = load_workbook(LIBRO_GRAFICA, data_only=True)["Plantilla_3231"]

    @classmethod
    def tearDownClass(cls):
        cls._tmp.cleanup()

    def test_hojas_del_libro(self):
        self.assertEqual(load_workbook(self.ruta).sheetnames,
                         ["Notas", "Plantilla_3231", "Valores_Absolutos", "Valores_Informalidad",
                          "Valores_Discapacidad", "Valores_TIC", "Valores_Ventas_Internet",
                          "Valores_Financiamiento", "Fuente_37", "Fuente_31", "Fuente_22", "Fuente_80",
                          "Fuente_25", "Fuente_18"])

    def test_valores_iguales_al_manual(self):
        distintas, n = [], 0
        for r in range(1, 36):
            for c in range(1, 58):
                g, m = self.gen.cell(r, c).value, self.man.cell(r, c).value
                if _es_numero(m):
                    n += 1
                if como_se_guarda(m) != g or type(como_se_guarda(m)) is not type(g) and not (
                        _es_numero(m) and _es_numero(g) and float(m) == float(g) and float(g).is_integer()):
                    distintas.append(f"{self.gen.cell(r, c).coordinate}: {g!r} / manual {m!r}")
        self.assertEqual(distintas, [])
        self.assertGreater(n, 300)
        self.assertEqual(self.gen.max_row, 35)

    def test_sin_formulas(self):
        self.assertFalse([c.coordinate for f in load_workbook(self.ruta)["Plantilla_3231"].iter_rows() for c in f
                          if isinstance(c.value, str) and c.value.startswith("=")])

    def test_formato_igual_al_manual(self):
        man = load_workbook(LIBRO_GRAFICA)["Plantilla_3231"]
        self.assertEqual((self.gen.freeze_panes, self.gen.sheet_view.zoomScale), (man.freeze_panes, man.sheet_view.zoomScale))
        self.assertEqual(sorted(map(str, self.gen.merged_cells.ranges)), sorted(map(str, man.merged_cells.ranges)))
        for letra, d in man.column_dimensions.items():
            if d.width:
                self.assertEqual(self.gen.column_dimensions[letra].width, d.width, letra)
        self.assertEqual(self.gen.row_dimensions[3].height, man.row_dimensions[3].height)
        for r in (2, 3):
            for c in range(1, 52):
                g, m = self.gen.cell(r, c), man.cell(r, c)
                if m.value is not None:
                    self.assertEqual((g.font.name, g.font.sz, g.font.b, g.alignment.horizontal, g.alignment.wrap_text,
                                      g.border.left.style, g.border.bottom.style, g.fill.fill_type),
                                     (m.font.name, m.font.sz, m.font.b, m.alignment.horizontal, m.alignment.wrap_text,
                                      m.border.left.style, m.border.bottom.style, m.fill.fill_type), g.coordinate)
        for r in range(4, 36):
            for c in range(3, 52):
                g, m = self.gen.cell(r, c), man.cell(r, c)
                self.assertEqual((g.number_format, g.font.name, g.font.sz, g.alignment.horizontal),
                                 (m.number_format, m.font.name, m.font.sz, m.alignment.horizontal), g.coordinate)

    @unittest.skipUnless(BASE_GRAFICA.is_file(), f"OMITIDA: no está {BASE_GRAFICA}")
    def test_base_limpia_igual_a_la_de_datos(self):
        self.assertEqual(hashlib.sha256(BASE_GRAFICA.read_bytes()).hexdigest(), SHA256_BASE_GRAFICA)
        sys.path.insert(0, str(RAIZ))
        import generar_base_limpia as gbl
        from datetime import date
        res = gbl.generar(self.ruta, "Grafica", REFERENCIA_CE, Path(self._tmp.name) / "base", date(2026, 11, 21))
        nueva, datos = load_workbook(res["destino"]), load_workbook(BASE_GRAFICA)
        self.assertEqual(nueva.sheetnames, datos.sheetnames)
        a, b = nueva.worksheets[0], datos.worksheets[0]
        self.assertEqual((a.max_row, a.max_column), (b.max_row, b.max_column))
        distintas = [f"{x.coordinate}: {x.value!r} / {y.value!r}" for fa, fb in zip(a.iter_rows(), b.iter_rows())
                     for x, y in zip(fa, fb) if x.value != y.value or type(x.value) is not type(y.value)]
        self.assertEqual(distintas, [])
        self.assertEqual(sorted(map(str, a.merged_cells.ranges)), sorted(map(str, b.merged_cells.ranges)))


@unittest.skipUnless(CARPETA_REAL.is_dir() and REFERENCIA_CE.is_file(),
                     f"OMITIDA: falta la carpeta de tabulados {CARPETA_REAL} o la referencia {REFERENCIA_CE}")
class PlantillaQuimicaReal(unittest.TestCase):
    """Química (sin rector, Plantilla_quimica): 325220 y 325411 traen informalidad en «0 a 10» y el
    tabulado 37 no publica todos sus estratos micro. Decisión del 15 dic 2026: sus unidades de «0 a
    10» quedan «No disponible» (no se despejan por resta) y el libro se escribe con aviso."""

    def test_cero_a_diez_sin_unidades_avisa_y_sigue(self):
        with tempfile.TemporaryDirectory() as tmp:
            ruta, _, plantilla = libro_real("quimica", tmp)
            ws = load_workbook(ruta)["Plantilla_quimica"]
            self.assertEqual(len(plantilla["avisos"]), 2)
            for codigo, aviso in zip(("325220", "325411"), plantilla["avisos"]):
                self.assertIn(f"Clase {codigo}", aviso)
                fila = int(aviso.split("(fila ")[1].split(")")[0])
                self.assertEqual((ws.cell(fila, 3).value, ws[f"D{fila}"].value), (lce.CERO_A_DIEZ, "No disponible"))


class GenerarLibroCE(unittest.TestCase):
    """generar_libro_ce.py: los casos que el contrato no decide se detienen con código 1 antes de
    leer los tabulados y sin escribir nada."""

    def setUp(self):
        sys.path.insert(0, str(RAIZ))
        import generar_libro_ce
        self.g = generar_libro_ce
        self._tmp = tempfile.TemporaryDirectory()

    def tearDown(self):
        self._tmp.cleanup()

    def armar(self, clave):
        with self.assertRaises(tce.ErrorTabulados) as e:
            self.g.armar(clave, self._tmp.name, salida=Path(self._tmp.name) / "salida")
        self.assertFalse((Path(self._tmp.name) / "salida").exists())
        return " ".join(e.exception.problemas)

    def test_industria_fuera_del_catalogo(self):
        self.assertIn("no está en motores/catalogo_industrias.py", self.armar("no_existe"))

    def test_sin_rector_y_una_sola_unidad(self):
        self.assertIn("sin decidir", self.armar("cerveza"))

    def test_main_devuelve_1(self):
        import contextlib
        import io
        with contextlib.redirect_stdout(io.StringIO()):
            self.assertEqual(self.g.main(["--industria", "no_existe", "--tabulados", self._tmp.name]), 1)


if __name__ == "__main__":
    unittest.main()
