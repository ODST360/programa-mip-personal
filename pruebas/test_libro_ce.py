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

    def test_codigo_vacio_en_37_o_31_es_error_y_no_crea_la_hoja(self):
        # Sector o Subsector no tienen etiqueta en D, E ni F: la fórmula de «Código» daría vacío.
        for cid, etiqueta in (("GENNCE24_02", "Subsector 999"), ("FORINCE24_01", "Sector 99")):
            estratos = DOCE if cid == "GENNCE24_02" else CUATRO
            cuadro = cuadro_sintetico(cid, [(etiqueta, [(20, None, CIFRAS[0]), (21, estratos[0], CIFRAS[1])])])
            libro = Workbook()
            with self.assertRaises(tce.ErrorTabulados, msg=f"{cid} {etiqueta}"):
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


if __name__ == "__main__":
    unittest.main()
