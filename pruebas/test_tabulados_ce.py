# -*- coding: utf-8 -*-
"""Pruebas del lector de tabulados de los Censos 2024 (motores/tabulados_ce.py; 9.60 a, diseño
documentos/arquitectura/Diseno_generar_libro_ce_2026-11-30.md, sección 4, pasos 2 a 6).

1. Casos SINTÉTICOS: tabulados mínimos escritos en una carpeta temporal, con el mismo acomodo
   que los del INEGI (título con «Cuadro <ID>», encabezados combinados, renglones por entidad y
   estrato, notas al pie). Sus títulos dicen «SINTÉTICO»; las cifras y los códigos 9999… son
   inventados y nunca salen de la carpeta temporal. Comprueban: «Sector 23» con renglones de la
   entidad «23 Q. Roo»; «Sector 48-49»; estratos ausentes y agrupados; «99) Todos»;
   universo parcial excluido; falta un cuadro; cuadro repetido; estrato desconocido; etiqueta
   con un nivel que no corresponde al código; los códigos salen del catálogo.
2. Datos REALES (solo si existe la carpeta de tabulados; si no, la prueba sale OMITIDA y lo
   dice): los seis cuadros aparecen una sola vez en la carpeta, y los renglones nacionales de
   la rama 3231 y sus tres clases que lee el programa en el tabulado 37 son idénticos, celda
   por celda, a la hoja Fuente_37 del libro de la industria gráfica, que se copió a mano.
   Carpeta: variable de entorno CE2024_TABULADOS o C:\\INEGI\\Industria_Grafica\\archivos_censos.
   Libro de referencia fijado por su SHA-256 (la copia del repo; la de C:\\INEGI\\…\\etapa2\\
   …_NO_EDITAR.xlsx solo difiere en el título de la celda B1 de las dos plantillas).
   Leer el tabulado 37 toma un par de minutos.
3. Datos REALES de Construcción (misma carpeta; si no está, OMITIDA): los seis cuadros traen el
   sector 23 y sus subsectores 236, 237 y 238 (códigos del catálogo), cada uno con su total y
   todos sus estratos, sin renglones agrupados; y 14 cifras de control del renglón nacional del
   sector 23, anotadas por Alejandro el 1 dic 2026 de los tabulados del INEGI, salen idénticas y
   de la celda esperada. Leer los seis cuadros toma unos 6 minutos.

No escribe en datos/ ni en la carpeta de tabulados.

Desde la raíz del proyecto:
    python -m unittest pruebas.test_tabulados_ce
"""
import hashlib
import os
import sys
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ / "motores"))
import catalogo_industrias as catalogo  # noqa: E402
import tabulados_ce as tce  # noqa: E402

CARPETA_REAL = Path(os.environ.get("CE2024_TABULADOS", r"C:\INEGI\Industria_Grafica\archivos_censos"))
LIBRO_GRAFICA = RAIZ / "documentos" / "industria_grafica" / "IndustriaGrafica_3231_etapa2_final.xlsx"
SHA256_LIBRO_GRAFICA = "c512e0db35c83019b0b43d715557ff27c33cfecd89749e5be518239d115799f9"

DOCE = ["01) Hasta 2", "02) De  3 a  5", "03) De  6 a 10", "04) De  11 a 15", "05) De  16 a 20",
        "06) De  21 a 30", "07) De  31 a 50", "08) De  51 a 100", "09) De 101 a 250",
        "10) De 251 a 500", "11) De 501 a 1 000", "12) De 1 001 y más"]
CUATRO = ["01)      0 a   10", "02)    11 a   50", "03)    51 a 250", "04) 251 y más"]


# --------------------------------------------------------------------------- tabulado sintético
def codigos_en_columnas(etiqueta):
    """«Clase 999991» -> las cinco columnas de código (Sector … Clase) llenas hasta su nivel,
    como en el INEGI. Los niveles superiores son inventados y solo sirven de relleno."""
    nivel, cod = etiqueta.split()
    columnas = [None] * 5
    orden = list(tce.NIVELES)
    i = orden.index(nivel)
    if i >= 1:
        columnas[0] = "Sector 99"
    for j in range(1, i):
        columnas[j] = f"{orden[j]} {cod[:j + 2]}"
    columnas[i] = etiqueta
    return columnas


def renglones_de(etiqueta, estratos, entidad="00 EUM", ue=10):
    """Total más un renglón por estrato de una unidad."""
    cods = codigos_en_columnas(etiqueta)
    filas = [[entidad] + cods + [None, f"{etiqueta} (SINTÉTICO)", ue, ue * 3]]
    for k, est in enumerate(estratos, 1):
        filas.append([entidad] + cods + [est, est.split(")", 1)[-1].strip(), k, k * 3])
    return filas


def escribir_tabulado(ruta, cuadro, renglones, notas=(), titulo="Características principales",
                      estrato="Estrato de personal"):
    wb = Workbook()
    ws = wb.active
    ws.title = cuadro.lower()
    ws["H1"] = "INEGI. Censos Económicos 2024 — TABULADO SINTÉTICO DE PRUEBA"
    ws["H3"] = f"{titulo} (SINTÉTICO, cifras inventadas)"
    ws["L3"] = f"Cuadro {cuadro}"
    for col, texto in (("A5", "Entidad federativa"), ("B5", "Código de actividad económica"),
                       ("G5", estrato), ("H5", "Denominación"),
                       ("I5", "Total \nde unidades económicasC"), ("J5", "Personal ocupadoC"),
                       ("B6", "Sector"), ("C6", "Subsector"), ("D6", "Rama"), ("E6", "Subrama"),
                       ("F6", "Clase"), ("I7", "Número"), ("J7", "Número de personas")):
        ws[col] = texto
    fila = 8
    for r in renglones:
        for c, v in enumerate(r, 1):
            ws.cell(fila, c, v)
        fila += 1
    fila += 1
    for nota in notas:
        ws.cell(fila, 1, nota)
        fila += 1
    wb.save(ruta)


def carpeta_completa(carpeta, omitir=(), extra=()):
    """Los seis cuadros mínimos (rama 9999 con su total y sus estratos), salvo `omitir`."""
    for cuadro in tce.CUADROS:
        if cuadro in omitir:
            continue
        estratos = DOCE if cuadro == "GENNCE24_02" else CUATRO
        escribir_tabulado(Path(carpeta) / f"{cuadro}.xlsx", cuadro,
                          renglones_de("Rama 9999", estratos),
                          estrato="Estrato de personal" if cuadro == "GENNCE24_02"
                          else "Tamaño de la\nunidad económica")
    for nombre, cuadro, notas in extra:
        escribir_tabulado(Path(carpeta) / nombre, cuadro, renglones_de("Rama 9999", DOCE), notas=notas)


def leer_uno(carpeta, nombre, codigos):
    candidatos, _ = tce.localizar_cuadros(carpeta)
    fuente = next(f for fs in candidatos.values() for f in fs if f.ruta.name == nombre)
    return tce.leer_cuadro(fuente, codigos)


class CasosSinteticos(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self._tmp.name)

    def tearDown(self):
        self._tmp.cleanup()

    def test_sector_23_no_se_confunde_con_quintana_roo(self):
        nacional = renglones_de("Sector 23", DOCE, ue=100)
        qroo = renglones_de("Sector 23", DOCE[:3], entidad="23 Q. Roo", ue=7)
        otro = renglones_de("Rama 9999", DOCE[:2], entidad="23 Q. Roo", ue=5)
        escribir_tabulado(self.dir / "t.xlsx", "GENNCE24_02", nacional + qroo + otro)
        cuadro = leer_uno(self.dir, "t.xlsx", ["23"])
        unidad = cuadro.unidades["23"]
        self.assertEqual(unidad.nivel, "Sector")
        filas_nacionales = set(range(8, 8 + len(nacional)))
        self.assertEqual({r.fila for r in unidad.renglones()}, filas_nacionales)
        self.assertEqual(unidad.total.valores[0], "00 EUM")
        self.assertEqual(unidad.total.valores[8], 100)
        self.assertEqual(len(unidad.estratos), 12)
        self.assertEqual(unidad.ausentes, [])

    def test_sector_48_49_y_subsector(self):
        escribir_tabulado(self.dir / "t.xlsx", "GENNCE24_02",
                          renglones_de("Sector 48-49", DOCE[:1]) + renglones_de("Subsector 484", DOCE[:1]))
        cuadro = leer_uno(self.dir, "t.xlsx", ["48-49", "484"])
        self.assertEqual(cuadro.unidades["48-49"].nivel, "Sector")
        self.assertEqual(cuadro.unidades["484"].nivel, "Subsector")

    def test_solo_etiqueta_nacional_00_eum(self):
        filas = (renglones_de("Rama 9999", DOCE[:1])
                 + renglones_de("Rama 9998", DOCE[:1], entidad="00 OTRO"))
        escribir_tabulado(self.dir / "t.xlsx", "GENNCE24_02", filas)
        cuadro = leer_uno(self.dir, "t.xlsx", ["9999", "9998"])
        self.assertEqual(list(cuadro.unidades), ["9999"])
        self.assertEqual(cuadro.no_encontrados, ["9998"])
        self.assertTrue(all(r.valores[0] == "00 EUM"
                            for r in cuadro.unidades["9999"].renglones()))

    def test_sector_31_33_y_subrama(self):
        filas = (renglones_de("Sector 31-33", DOCE[:1])
                 + renglones_de("Subrama 99991", DOCE[:1]))
        escribir_tabulado(self.dir / "t.xlsx", "GENNCE24_02", filas)
        cuadro = leer_uno(self.dir, "t.xlsx", ["31-33", "99991"])
        self.assertEqual(list(cuadro.unidades), ["31-33", "99991"])
        self.assertEqual(cuadro.unidades["31-33"].nivel, "Sector")
        self.assertEqual(cuadro.unidades["99991"].nivel, "Subrama")
        self.assertEqual(cuadro.no_encontrados, [])

    def test_estratos_ausentes_y_agrupados(self):
        sin_grandes = renglones_de("Clase 999991", DOCE[:10])          # faltan 501 y más
        confidencial = renglones_de("Clase 999992", DOCE[:5] + ["13) Estratos Agrupados"])
        escribir_tabulado(self.dir / "t.xlsx", "GENNCE24_02", sin_grandes + confidencial)
        cuadro = leer_uno(self.dir, "t.xlsx", ["999991", "999992"])
        self.assertEqual(cuadro.esquema, 12)
        ausente = cuadro.unidades["999991"]
        self.assertEqual(ausente.ausentes, ["de 501 a 1 000", "de 1 001 y mas"])
        self.assertFalse(ausente.confidencial)
        self.assertEqual(ausente.ausencia(), "estrato ausente sin causa comprobada")
        conf = cuadro.unidades["999992"]
        self.assertEqual(len(conf.ausentes), 7)
        self.assertEqual(len(conf.agrupados), 1)
        self.assertEqual(conf.ausencia(), "estrato ausente con renglón agrupado")

    def test_99_todos_en_cuadro_de_4_estratos(self):
        escribir_tabulado(self.dir / "t.xlsx", "FORINCE24_01",
                          renglones_de("Rama 9999", CUATRO) + renglones_de("Clase 999999", ["99) Todos"]),
                          estrato="Tamaño de la\nunidad económica")
        cuadro = leer_uno(self.dir, "t.xlsx", ["9999", "999999"])
        self.assertEqual(cuadro.esquema, 4)
        self.assertEqual(list(cuadro.unidades["9999"].estratos), tce.ESTRATOS_4)
        clase = cuadro.unidades["999999"]
        self.assertEqual(clase.ausentes, tce.ESTRATOS_4)
        self.assertEqual(clase.ausencia(), "estrato ausente con renglón agrupado")

    def test_unidad_sin_total_se_reporta(self):
        filas = renglones_de("Rama 9999", DOCE[:2])[1:]
        escribir_tabulado(self.dir / "t.xlsx", "GENNCE24_02", filas)
        cuadros, avisos = tce.leer_tabulados(self.dir, ["9999", "999991"],
                                             cuadros=("GENNCE24_02",))
        cuadro = cuadros["GENNCE24_02"]
        self.assertIsNone(cuadro.unidades["9999"].total)
        self.assertEqual(len(cuadro.unidades["9999"].estratos), 2)
        self.assertEqual(cuadro.no_encontrados, ["999991"])
        self.assertEqual(cuadro.sin_total, ["9999"])
        self.assertTrue(any("GENNCE24_02" in a and "9999" in a
                            and "sin renglón Total" in a for a in avisos), avisos)

    def test_99_todos_sin_total_se_reporta(self):
        filas = (renglones_de("Rama 9999", CUATRO)
                 + renglones_de("Clase 999999", ["99) Todos"])[1:])
        escribir_tabulado(self.dir / "t.xlsx", "FORINCE24_01", filas)
        cuadro = leer_uno(self.dir, "t.xlsx", ["9999", "999999"])
        self.assertIsNone(cuadro.unidades["999999"].total)
        self.assertEqual(len(cuadro.unidades["999999"].agrupados), 1)
        self.assertEqual(cuadro.sin_total, ["999999"])
        self.assertEqual(cuadro.no_encontrados, [])

    def test_cero_publicado_se_conserva(self):
        filas = renglones_de("Rama 9999", DOCE[:2])
        filas[1][8:10] = [0, 0]
        filas[2][8] = None
        escribir_tabulado(self.dir / "t.xlsx", "GENNCE24_02", filas)
        unidad = leer_uno(self.dir, "t.xlsx", ["9999"]).unidades["9999"]
        renglones = list(unidad.estratos.values())
        self.assertEqual(renglones[0].valores[8:10], (0, 0))
        self.assertIsNone(renglones[1].valores[8])

    def test_universo_parcial_excluido(self):
        carpeta_completa(self.dir, extra=[
            ("grandes.xlsx", "GENNCE24_02",
             ["Nota: el cuadro solo considera a los establecimientos grandes del sector privado."])])
        cuadros, avisos = tce.leer_tabulados(self.dir, ["9999"])
        self.assertEqual(cuadros["GENNCE24_02"].ruta.name, "GENNCE24_02.xlsx")
        self.assertTrue(any("grandes.xlsx" in a and "universo parcial" in a for a in avisos), avisos)

    def test_universo_parcial_con_otra_estructura_no_detiene(self):
        carpeta_completa(self.dir)
        dos_totales = renglones_de("Rama 9999", []) * 2     # como los cuadros de grandes (capex)
        escribir_tabulado(self.dir / "grandes.xlsx", "GENNCE24_02", dos_totales,
                          titulo="Unidades económicas grandes: gastos de capital")
        cuadros, avisos = tce.leer_tabulados(self.dir, ["9999"])
        self.assertEqual(cuadros["GENNCE24_02"].ruta.name, "GENNCE24_02.xlsx")
        self.assertTrue(any("grandes.xlsx" in a for a in avisos), avisos)

    def test_universo_parcial_en_el_titulo(self):
        escribir_tabulado(self.dir / "t.xlsx", "GENNCE24_02", renglones_de("Rama 9999", DOCE),
                          titulo="Unidades económicas pequeños y medianos")
        cuadro = leer_uno(self.dir, "t.xlsx", ["9999"])
        self.assertEqual(cuadro.universo_parcial, ["solo establecimientos pequeños y medianos"])

    def test_falta_un_cuadro(self):
        carpeta_completa(self.dir, omitir=("TICSNCE24_01",))
        with self.assertRaises(tce.ErrorTabulados) as e:
            tce.leer_tabulados(self.dir, ["9999"])
        self.assertIn("Falta el cuadro TICSNCE24_01", str(e.exception))

    def test_cuadro_repetido(self):
        carpeta_completa(self.dir, extra=[("copia.xlsx", "GENNCE24_02", ())])
        with self.assertRaises(tce.ErrorTabulados) as e:
            tce.leer_tabulados(self.dir, ["9999"])
        texto = str(e.exception)
        self.assertIn("GENNCE24_02 viene en 2 archivos", texto)
        self.assertIn("copia.xlsx", texto)
        self.assertIn("GENNCE24_02.xlsx", texto)

    def test_estrato_desconocido_detiene(self):
        escribir_tabulado(self.dir / "t.xlsx", "GENNCE24_02",
                          renglones_de("Rama 9999", ["01) Hasta 2", "02) De 3 a 7"]))
        with self.assertRaises(tce.ErrorTabulados) as e:
            leer_uno(self.dir, "t.xlsx", ["9999"])
        self.assertIn("estrato desconocido", str(e.exception))

    def test_nivel_que_no_corresponde_al_codigo(self):
        filas = renglones_de("Rama 9999", [])
        filas[0][3] = "Rama 999"                  # etiqueta de rama con un código de 3 dígitos
        escribir_tabulado(self.dir / "t.xlsx", "GENNCE24_02", filas)
        with self.assertRaises(tce.ErrorTabulados) as e:
            leer_uno(self.dir, "t.xlsx", ["999"])
        self.assertIn("no corresponde al nivel", str(e.exception))

    def test_unidad_que_el_cuadro_no_trae(self):
        escribir_tabulado(self.dir / "t.xlsx", "GENNCE24_02", renglones_de("Rama 9999", DOCE))
        cuadro = leer_uno(self.dir, "t.xlsx", ["9999", "999991"])
        self.assertEqual(cuadro.no_encontrados, ["999991"])

    def test_origen_de_cada_cifra(self):
        escribir_tabulado(self.dir / "t.xlsx", "GENNCE24_02", renglones_de("Rama 9999", DOCE))
        unidad = leer_uno(self.dir, "t.xlsx", ["9999"]).unidades["9999"]
        self.assertEqual(unidad.total.celda(8), "t.xlsx | gennce24_02!I8")

    def test_encabezados_originales_se_conservan(self):
        ruta = self.dir / "t.xlsx"
        escribir_tabulado(ruta, "GENNCE24_02", renglones_de("Rama 9999", DOCE))
        cuadro = leer_uno(self.dir, "t.xlsx", ["9999"])
        wb = load_workbook(ruta, read_only=True, data_only=True)
        try:
            ws = wb["gennce24_02"]
            esperados = tuple(ws.iter_rows(max_row=7, values_only=True))
        finally:
            wb.close()
        self.assertEqual(cuadro.fila_datos, 8)
        self.assertEqual(cuadro.encabezados, esperados)    

    def test_codigos_salen_del_catalogo(self):
        esperados = [c["codigo"] for c in catalogo.CATALOGO["grafica"]["codigos"]]
        self.assertEqual(tce.codigos_de("Grafica"), esperados)
        with self.assertRaises(tce.ErrorTabulados):
            tce.codigos_de("industria_que_no_existe")


@unittest.skipUnless(CARPETA_REAL.is_dir(),
                     f"OMITIDA: no está la carpeta de tabulados {CARPETA_REAL} "
                     "(se indica con la variable de entorno CE2024_TABULADOS)")
class DatosReales(unittest.TestCase):
    def test_los_seis_cuadros_una_sola_vez(self):
        candidatos, _ = tce.localizar_cuadros(CARPETA_REAL)
        tce.exigir_uno_por_cuadro(candidatos)

    def test_grafica_igual_a_fuente_37(self):
        self.assertEqual(hashlib.sha256(LIBRO_GRAFICA.read_bytes()).hexdigest(), SHA256_LIBRO_GRAFICA,
                         "El libro de referencia de la industria gráfica no es la versión fijada.")
        codigos = tce.codigos_de("grafica")
        candidatos, _ = tce.localizar_cuadros(CARPETA_REAL)
        cuadro = tce.leer_cuadro(candidatos["GENNCE24_02"][0], codigos)
        leidos = {r.fila: r.valores for u in cuadro.unidades.values() for r in u.renglones()}

        ws = load_workbook(LIBRO_GRAFICA, read_only=True, data_only=True)["Fuente_37"]
        filas = [list(f) for f in ws.iter_rows(values_only=True)]
        col_origen = next(c for f in filas for c, v in enumerate(f) if v == "Fila origen")
        esperados, otros = {}, 0
        for f in filas:
            if f[0] != "00 EUM":
                continue
            etiquetas = [v for v in f[1:6] if isinstance(v, str) and v.strip()]
            codigo = etiquetas[-1].split()[-1]
            if codigo in codigos:
                esperados[int(f[col_origen])] = tce._recortar(f[:col_origen])
            else:
                otros += 1                        # subramas 32311 y 32312: no son unidades del catálogo

        self.assertEqual(sorted(leidos), sorted(esperados), "Filas distintas a las de Fuente_37")
        diferencias = [(fila, c, esperados[fila][c] if c < len(esperados[fila]) else None, v)
                       for fila, valores in leidos.items() for c, v in enumerate(valores)
                       if (esperados[fila][c] if c < len(esperados[fila]) else None) != v]
        diferencias += [(fila, c, v, None) for fila, valores in esperados.items()
                        for c, v in enumerate(valores) if c >= len(leidos[fila]) and v is not None]
        self.assertEqual(diferencias, [], f"{len(diferencias)} celdas distintas de Fuente_37")
        # Rama 3231: total + 12 estratos; 323111: total + 10 (sin renglones de 501 y más);
        # 323119: total + 12; 323120: total + 6 + «Estratos Agrupados». Las 66 filas de
        # Fuente_37 (3882 a 3947) incluyen además las de las subramas 32311 y 32312.
        self.assertEqual(len(esperados), 13 + 11 + 13 + 8)
        self.assertEqual(len(esperados) + otros, 66)


# Cifras de control del sector 23 (Construcción), renglón nacional de total: las anotó Alejandro
# el 1 dic 2026 de los tabulados del INEGI (fecha de actualización del 37: 05/09/2025). Cada una
# con su cuadro, la ruta de encabezados de su columna (tal como la normaliza el lector; la
# columna se busca por esa ruta, no por posición) y la celda donde está en el tabulado. La de
# tecnología digital es la variable digital_si del motor (generar_indicadores_SELECTOR.py); no
# es «contaron con servicio de internet», que es otra columna del mismo cuadro (14 318).
CONTROL_SECTOR_23 = [
    ("Unidades económicas", "GENNCE24_02", "total de unidades economicas", 17438, "I826"),
    ("Personal ocupado total", "GENNCE24_02",
     "caracteristicas principales > personal ocupado > total", 711553, "J826"),
    ("Personal ocupado: mujeres", "GENNCE24_02",
     "caracteristicas principales > personal ocupado > total > mujeres", 102775, "K826"),
    ("Personal ocupado: hombres", "GENNCE24_02",
     "caracteristicas principales > personal ocupado > total > hombres", 608778, "L826"),
    ("Remuneraciones (millones de pesos)", "GENNCE24_02",
     "caracteristicas principales > remuneraciones", 98447.458, "Q826"),
    ("Producción bruta total (millones de pesos)", "GENNCE24_02",
     "caracteristicas principales > produccion bruta total", 973332.760, "X826"),
    ("Unidades económicas informales", "FORINCE24_01", "unidades economicas > informales", 2280, "K385"),
    ("Personal ocupado informal", "FORINCE24_01",
     "caracteristicas principales > personal ocupado > informales", 4110, "N385"),
    ("Mujeres en la informalidad", "FORINCE24_01",
     "caracteristicas principales > personal ocupado > mujeres > informales", 490, "Q385"),
    ("Hombres en la informalidad", "FORINCE24_01",
     "caracteristicas principales > personal ocupado > hombres > informales", 3620, "T385"),
    ("UE que sí contrataron personal con discapacidad", "DISCNCE24_01",
     "unidades economicas > si contrataron personal con discapacidad", 593, "I122"),
    ("UE que utilizaron algún tipo de tecnología digital", "TICSNCE24_01",
     "utilizaron algun tipo de tecnologia digital > si", 13611, "Y127"),
    ("UE que sí realizaron ventas por internet", "ECOMNCE24_02",
     "unidades economicas > si realizaron ventas por internet", 5374, "I121"),
    ("UE que sí obtuvieron financiamiento", "CREDNCE24_01", "obtuvieron financiamiento > si", 4006, "I126"),
]


@unittest.skipUnless(CARPETA_REAL.is_dir(),
                     f"OMITIDA: no está la carpeta de tabulados {CARPETA_REAL} "
                     "(se indica con la variable de entorno CE2024_TABULADOS)")
class DatosRealesConstruccion(unittest.TestCase):
    """Construcción (sector 23; subsectores 236, 237 y 238) leída de los seis cuadros reales."""

    @classmethod
    def setUpClass(cls):
        cls.codigos = tce.codigos_de("construccion")
        cls.cuadros, cls.avisos = tce.leer_industria(CARPETA_REAL, "construccion")

    def test_codigos_del_catalogo(self):
        self.assertEqual(self.codigos, ["23", "236", "237", "238"])

    def test_encabezados_de_los_seis_cuadros(self):
        self.assertEqual(len(self.cuadros), 6)
        for cuadro_id, cuadro in self.cuadros.items():
            with self.subTest(cuadro=cuadro_id):
                wb = load_workbook(cuadro.ruta, read_only=True, data_only=True)
                try:
                    ws = wb[cuadro.hoja]
                    esperados = tuple(ws.iter_rows(
                        max_row=cuadro.fila_datos - 1, values_only=True))
                finally:
                    wb.close()
                self.assertTrue(esperados)
                self.assertEqual(cuadro.encabezados, esperados)    

    def test_24_combinaciones_completas(self):
        """6 cuadros × 4 códigos: encontrada, con total, todos los estratos de su esquema y
        ningún renglón agrupado; ningún aviso de unidad faltante o sin total."""
        problemas = [a for a in self.avisos if "no trae renglones" in a or "sin renglón Total" in a]
        self.assertEqual(problemas, [])
        for cuadro_id, cuadro in self.cuadros.items():
            esquema = 12 if cuadro_id == "GENNCE24_02" else 4
            self.assertEqual(cuadro.esquema, esquema, cuadro_id)
            self.assertEqual(cuadro.no_encontrados, [], cuadro_id)
            self.assertEqual(cuadro.sin_total, [], cuadro_id)
            self.assertEqual(list(cuadro.unidades), self.codigos, cuadro_id)
            for cod, unidad in cuadro.unidades.items():
                quien = f"{cuadro_id} {cod}"
                self.assertIsNotNone(unidad.total, quien)
                self.assertEqual(len(unidad.estratos), esquema, quien)
                self.assertEqual(unidad.agrupados, [], quien)
                self.assertEqual(unidad.ausentes, [], quien)
                self.assertTrue(all(r.valores[0] == "00 EUM" for r in unidad.renglones()), quien)

    def test_cifras_de_control_del_sector_23(self):
        for nombre, cuadro_id, ruta, esperado, celda in CONTROL_SECTOR_23:
            with self.subTest(nombre):
                cuadro = self.cuadros[cuadro_id]
                columnas = [c for c, r, _ in cuadro.variables if r == ruta]
                self.assertEqual(len(columnas), 1, f"{cuadro_id}: columnas con la ruta «{ruta}»")
                total = cuadro.unidades["23"].total
                self.assertEqual(total.valores[columnas[0]], esperado)
                self.assertEqual(total.celda(columnas[0]).split(" | ")[1], f"{cuadro.hoja}!{celda}")


if __name__ == "__main__":
    unittest.main()
