# -*- coding: utf-8 -*-
"""Pruebas (unittest) de motores/estados_ce.py (estados e históricos de los Censos; 9.67).

SINTÉTICAS: ZIP con el acomodo de los Datos Abiertos del INEGI (tabla, catálogo de entidades y de
actividades) armados en una carpeta temporal, con un código que no existe (999991 y 999992) y
cifras inventadas. Comprueban las reglas del diseño: suma de unidades y «n.d.», entidad sin
renglón, orden, regla de certeza de las seis entidades, empate en el sexto lugar, verbo de las
mujeres, clase dividida en el SCIAN 2023, denominador cero y el candado que impide escribir el
libro encima de los ZIP (error del 9 dic 2026: el libro se guardó sobre el último ZIP leído).

REALES (opcional): si existe la carpeta de la variable CE_DATOS_ABIERTOS, o la de omisión del
motor, compara con la maqueta VF de Calzado (pp. 8, 14, 44, 78 y 79). Si no, salen OMITIDAS.

Desde la raíz del proyecto:  python -m unittest pruebas.test_estados_ce
"""
import hashlib
import os
import shutil
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest import mock

from openpyxl import load_workbook

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ / "motores"))
import estados_ce as ec  # noqa: E402

ENC = "E03,E04,SECTOR,SUBSECTOR,RAMA,SUBRAMA,CLASE,ID_ESTRATO,CODIGO,UE,H001A,A111A,H001B,H001C"
NOMBRES = ["Aguascalientes", "Baja California", "Baja California Sur", "Campeche",
           "Coahuila de Zaragoza", "Colima", "Chiapas", "Chihuahua", "Ciudad de México", "Durango",
           "Guanajuato", "Guerrero", "Hidalgo", "Jalisco", "México", "Michoacán de Ocampo", "Morelos",
           "Nayarit", "Nuevo León", "Oaxaca", "Puebla", "Querétaro", "Quintana Roo", "San Luis Potosí",
           "Sinaloa", "Sonora", "Tabasco", "Tamaulipas", "Tlaxcala", "Veracruz de Ignacio de la Llave",
           "Yucatán", "Zacatecas"]


def renglon(codigo, ue, po, pb, h, m, e03="", e04="", estrato=""):
    t = lambda v: "" if v is None else str(v)
    return f"{e03},{e04},,,,,,{estrato},{codigo},{t(ue)},{t(po)},{t(pb)},{t(h)},{t(m)}"


def escribir_zip(carpeta, clave, censo, renglones, catalogos=False):
    ruta = Path(carpeta) / censo / ec.nombre_zip(clave, censo)
    ruta.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(ruta, "w") as z:
        z.writestr(f"conjunto_de_datos/tr_ce_{clave}_{censo}.csv", "\n".join([ENC] + renglones) + "\n")
        if catalogos:
            z.writestr("catalogos/tc_entidad_municipio.csv", "CVEGEO,E03,NOM_ENT,NOM_ABR,E04,NOM_MUN\n" +
                       "\n".join(f"{i:02d}001,{i:02d},{n},X.,001,Municipio" for i, n in enumerate(NOMBRES, 1)) + "\n")
            z.writestr("catalogos/tc_codigo_actividad.csv", "CODIGO,DESC_CODIGO,CLASIFICADOR_CODIGO\n"
                       "999991,Clase sintética uno,Clase\n999992,Clase sintética dos,Clase\n")
    return ruta


class Datos:
    """Carpeta temporal con un caso armado: `por_entidad` = {clave: (ue, po, pb)} para 999991."""

    def __init__(self, nacional, por_entidad, historico=None):
        self.dir = Path(tempfile.mkdtemp())
        escribir_zip(self.dir, "nac", "2024", [renglon("999991", *nacional, h=nacional[1] - 40, m=40)],
                     catalogos=True)
        for clave in ec.CLAVES_ENTIDAD:
            filas = [renglon("999991", ue, po, pb, None, None, e03="01")
                     for ue, po, pb in [por_entidad[clave]]] if clave in por_entidad else []
            escribir_zip(self.dir, clave, "2024", filas + [renglon("999991", 1, 1, 1, 0, 1, e03="01", e04="001")])
        for censo in ("2019", "2014", "2009", "2004"):
            ue, po, m = (historico or {}).get(censo, (10, 100, 30))
            escribir_zip(self.dir, "nac", censo, [renglon("999991", ue, po, 5.0, po - m, m)])
        self.fuente = ec.Fuente(self.dir)

    def borrar(self):
        shutil.rmtree(self.dir)


def caso_base():
    # 8 entidades publicadas (100, 90, …, 30) y una confidencial que pesa 5: total 525.
    publicas = dict(zip(ec.CLAVES_ENTIDAD[:8], [(5, 50, v) for v in (100, 90, 80, 70, 60, 50, 40, 30)]))
    publicas[ec.CLAVES_ENTIDAD[8]] = (1, None, None)      # dos confidenciales: con una sola
    publicas[ec.CLAVES_ENTIDAD[9]] = (1, None, None)      # la regla de certeza no se aplica
    return Datos((42, 500, 525), publicas)


class Valor(unittest.TestCase):
    def test_suma_nd_y_sin_unidades(self):
        t = {"1": {"A111A": 10}, "2": {"A111A": 5}, "3": {"A111A": None}}
        self.assertEqual(ec.valor(t, ["1", "2"], "A111A"), (15, "publicado"))
        self.assertEqual(ec.valor(t, ["1", "3"], "A111A"), (None, "n.d."))
        self.assertEqual(ec.valor(t, ["9"], "A111A"), (None, "sin unidades"))

    def test_denominador_cero_queda_vacio(self):
        self.assertIsNone(ec.pct(5, 0))
        self.assertIsNone(ec.pct(None, 10))
        self.assertEqual(ec.r1(97.55), 97.6)


class Estados(unittest.TestCase):
    def setUp(self):
        self.d = caso_base()

    def tearDown(self):
        self.d.borrar()

    def test_orden_confidenciales_al_final_y_sin_renglon_fuera(self):
        t = ec.estados(self.d.fuente, ["999991"], "A111A")
        self.assertEqual([f["valor"] for f in t["filas"]], [100, 90, 80, 70, 60, 50, 40, 30, None, None])
        self.assertEqual(t["filas"][-1]["estado"], "n.d.")
        self.assertEqual(len(t["filas"]), 10)                 # las otras 22 no tienen renglón
        self.assertEqual((t["publicadas"], t["confidenciales"]), (8, 2))
        self.assertAlmostEqual(t["resto"], 5)

    def test_principales_de_1_por_ciento_o_mas(self):
        # preguntas 7 y 10 (16 dic 2026): las 8 publicadas pesan de 19.0 a 5.7 %: todas van; las 2
        # confidenciales (5 de 525 = 0.95 %) van en el «Resto de las entidades federativas»
        t = ec.estados(self.d.fuente, ["999991"], "A111A")
        self.assertTrue(t["seguro"])
        self.assertEqual(len(t["entidades"]), 8)
        self.assertEqual(ec.r1(t["entidades_pct"]), ec.r1(520 / 525 * 100))
        self.assertEqual(t["resto_fila"]["entidad"], ec.RESTO)
        self.assertAlmostEqual(t["resto_fila"]["pct"], 100 - sum(f["pct"] for f in t["principales"]))

    def test_resto_junta_las_confidenciales_aunque_pesen_mas_que_el_corte(self):
        d = Datos((42, 500, 600), dict(caso_base_dict(), **{ec.CLAVES_ENTIDAD[8]: (1, None, None), ec.CLAVES_ENTIDAD[9]: (1, None, None)}))
        try:
            t = ec.estados(d.fuente, ["999991"], "A111A")   # confidenciales = 80 de 600: en el «Resto»
            self.assertTrue(t["seguro"])
            self.assertEqual(t["resto_fila"]["estado"], "resto")
            self.assertEqual(ec.r1(t["resto_fila"]["pct"]), ec.r1(80 / 600 * 100))
        finally:
            d.borrar()

    def test_abajo_del_corte_va_en_el_resto(self):
        base = dict(caso_base_dict(), **{ec.CLAVES_ENTIDAD[8]: (1, 5, 1)})   # 1 de 521: 0.19 %
        d = Datos((41, 505, 521), base)
        try:
            t = ec.estados(d.fuente, ["999991"], "A111A")
            self.assertEqual(len(t["entidades"]), 8)
            self.assertEqual([f["valor"] for f in t["bajo_corte"]], [1])
            self.assertEqual(ec.r1(t["resto_fila"]["pct"]), ec.r1(1 / 521 * 100))
        finally:
            d.borrar()

    def test_empate_ya_no_importa(self):
        # en unidades las 10 entidades publican (8 con 5 y 2 con 1, de 42): todas pasan de 1 % y los
        # empates ya no dejan la oración sin valor (antes, empate en el sexto lugar)
        t = ec.estados(self.d.fuente, ["999991"], "UE")
        self.assertTrue(t["seguro"])
        self.assertEqual(len(t["entidades"]), 10)

    def test_pocas_entidades(self):
        d = Datos((2, 20, 20), {ec.CLAVES_ENTIDAD[0]: (1, 10, 10), ec.CLAVES_ENTIDAD[1]: (1, 10, 10)})
        try:
            t = ec.estados(d.fuente, ["999991"], "A111A")
            self.assertTrue(t["seguro"])
            self.assertEqual(len(t["entidades"]), 2)
            self.assertIsNone(t["resto_fila"])                 # no hay nada que juntar
        finally:
            d.borrar()

    def test_una_sola_confidencial_no_aplica_la_regla(self):
        # 8 publicadas suman 520 y el nacional 525: la única confidencial vale 5 (< sexto lugar),
        # pero escribir la oración acotaría su cifra; queda sin valor y sin cifras en el motivo
        d = Datos((41, 500, 525), dict(caso_base_dict(), **{ec.CLAVES_ENTIDAD[8]: (1, None, None)}))
        try:
            t = ec.estados(d.fuente, ["999991"], "A111A")
            self.assertFalse(t["seguro"])
            self.assertIn("una sola entidad confidencial", t["motivo"])
            self.assertFalse(any(c.isdigit() for c in t["motivo"].replace("T-2", "")))
            self.assertNotIn("resto_pct", t)
            self.assertIsNone(t["resto_fila"]["pct"])           # el «Resto» sería su cifra: n.d.
            self.assertEqual(t["resto_fila"]["estado"], "n.d.")
        finally:
            d.borrar()

    def test_una_confidencial_con_publicada_abajo_del_corte_tambien_va_nd(self):
        # revisión de Alejandro al #176: 1 confidencial (vale 6) y 1 publicada de menos de 1 % (2 de
        # 530 = 0.4 %). La publicada sale con su cifra en el Excel; si el «Resto» llevara su %,
        # Resto − ella despejaría la confidencial. Va «n.d.».
        datos = dict(caso_base_dict(), **{ec.CLAVES_ENTIDAD[8]: (1, 10, 2),
                                          ec.CLAVES_ENTIDAD[9]: (1, None, None)})
        d = Datos((42, 510, 530), datos)
        try:
            t = ec.estados(d.fuente, ["999991"], "A111A")
            self.assertEqual(len(t["bajo_corte"]), 1)
            self.assertEqual(t["confidenciales"], 1)
            self.assertIsNone(t["resto_fila"]["pct"])
            self.assertEqual(t["resto_fila"]["estado"], "n.d.")
        finally:
            d.borrar()

    def test_resto_negativo_mayor_que_el_redondeo_no_es_seguro(self):
        # las publicadas suman 520 y el nacional dice 400: inconsistencia, no «seguro»
        d = Datos((41, 500, 400), dict(caso_base_dict(), **{ec.CLAVES_ENTIDAD[8]: (1, None, None)}))
        try:
            t = ec.estados(d.fuente, ["999991"], "A111A")
            self.assertFalse(t["seguro"])
            self.assertIn("suman más que el total nacional", t["motivo"])
        finally:
            d.borrar()

    def test_resto_negativo_de_redondeo_cuenta_como_cero(self):
        # 8 publicadas suman 520 y el nacional publica 519.999: 0.001 cabe en el redondeo (8 × 0.0005)
        d = Datos((42, 500, 519.999), dict(caso_base_dict(), **{ec.CLAVES_ENTIDAD[8]: (1, None, None), ec.CLAVES_ENTIDAD[9]: (1, None, None)}))
        try:
            t = ec.estados(d.fuente, ["999991"], "A111A")
            self.assertEqual(t["resto"], 0.0)
            self.assertTrue(t["seguro"])
        finally:
            d.borrar()

    def test_total_nacional_cero_conserva_absolutos_y_deja_el_porcentaje_vacio(self):
        d = Datos((41, 500, 0), caso_base_dict())
        try:
            t = ec.estados(d.fuente, ["999991"], "A111A")
            self.assertIsNone(t["denominador"])
            self.assertEqual([f["valor"] for f in t["filas"]][:2], [100, 90])
            self.assertTrue(all(f["pct"] is None for f in t["filas"]))
            self.assertFalse(t["seguro"])
            self.assertIn("decisión 5", t["motivo"])
            with mock.patch.object(ec, "unidades", return_value=[("999991", "Clase sintética uno",
                                                                    ["999991"], "única")]):
                ruta = d.dir.parent / f"{d.dir.name}_cero.xlsx"
                ec.generar("calzado", d.fuente, ruta)
                filas = list(load_workbook(ruta)["Estados_PB"].iter_rows(min_row=2, values_only=True))
                ruta.unlink()
            self.assertEqual(filas[0][3:7], ("Total nacional", 0, None, "publicado"))
            self.assertEqual(filas[1][4:7], (100, None, "publicado"))     # absoluto sí, % vacío, sin n.d.
        finally:
            d.borrar()


class AgregadoNacional(unittest.TestCase):
    def test_no_suma_solo_las_partes_presentes(self):
        t = {"1": {"H001A": 10}, "2": {"H001A": 5}}
        self.assertEqual(ec.valor(t, ["1", "2", "3"], "H001A"), (15, "publicado"))      # entidad
        v, e = ec.valor(t, ["1", "2", "3"], "H001A", completo=True)                      # nacional
        self.assertIsNone(v)
        self.assertIn("incompleto", e)
        self.assertIn("3", e)
        # la parte que una clase dividida trae dentro (INCLUYE_ANTES) no cuenta como faltante
        self.assertEqual(ec.valor(t, ["1", "3"], "H001A", completo=True, cubiertos=("3",)), (10, "publicado"))


def caso_base_dict():
    return dict(zip(ec.CLAVES_ENTIDAD[:8], [(5, 50, v) for v in (100, 90, 80, 70, 60, 50, 40, 30)]))


class Historicos(unittest.TestCase):
    def test_verbo_y_clase_dividida(self):
        d = Datos((41, 500, 525), caso_base_dict(), historico={"2004": (10, 100, 30)})
        try:
            h = ec.historicos(d.fuente, ["999991"])
            self.assertEqual(sorted(h), [2003, 2008, 2013, 2018, 2023])
            self.assertEqual(h[2003]["UE"], 10)
            with mock.patch.dict(ec.CLASES_DIVIDIDAS, {"999991": "999990 (sintética)"}), \
                    mock.patch.object(ec, "unidades", return_value=[("999991", "Clase sintética uno",
                                                                    ["999991"], "única")]):
                ruta = d.dir.parent / f"{d.dir.name}_libro.xlsx"
                avisos = ec.generar("calzado", d.fuente, ruta)
                self.assertTrue(any("clase dividida" in a for a in avisos))
                filas = list(load_workbook(ruta)["Hist_UE"].iter_rows(min_row=2, values_only=True))
                self.assertEqual(filas[0][2:7], (None, None, None, None, 41))
                ruta.unlink()
        finally:
            d.borrar()


class Libro(unittest.TestCase):
    def setUp(self):
        self.d = caso_base()
        self.unidad = mock.patch.object(ec, "unidades", return_value=[("999991", "Clase sintética uno",
                                                                        ["999991"], "única")])
        self.unidad.start()

    def tearDown(self):
        self.unidad.stop()
        self.d.borrar()

    def huellas(self):
        return {p: hashlib.sha256(p.read_bytes()).hexdigest() for p in self.d.dir.rglob("*.zip")}

    def test_hojas_oraciones_y_zip_intactos(self):
        antes = self.huellas()
        ruta = Path(tempfile.mkdtemp()) / "CE_Estados_x_Resultados.xlsx"
        ec.generar("calzado", self.d.fuente, ruta)
        self.assertEqual(self.huellas(), antes)               # el error del 9 dic no vuelve
        wb = load_workbook(ruta)
        self.assertEqual(wb.sheetnames, list(ec.HOJAS))
        rotulos = {r[1]: r[2] for r in wb["Oraciones"].iter_rows(min_row=2, values_only=True)}
        self.assertEqual(rotulos["Entidades principales, producción bruta (999991)"].count(";"), 7)
        self.assertEqual(len(rotulos), wb["Oraciones"].max_row - 1)      # rótulos únicos
        enc = [c.value for c in wb["Estados_PB"][1]]
        filas = [r for r in wb["Estados_PB"].iter_rows(min_row=2, values_only=True)]
        en_word = [r[enc.index("Entidad federativa")] for r in filas if r[enc.index("En el Word")] == "Sí"]
        self.assertEqual(en_word[0], "Total nacional")
        self.assertEqual(en_word[-1], ec.RESTO)
        self.assertTrue(all(r[enc.index("En el Word")] == "No" for r in filas if r[enc.index("Estado")] == "n.d."))
        self.assertEqual(rotulos["Mujeres % 2003 (999991)"], 30.0)
        self.assertIsNone(rotulos["Unidades económicas 2025 (999991)"])
        u03, u23 = rotulos["Unidades económicas 2003 (999991)"], rotulos["Unidades económicas 2023 (999991)"]
        self.assertEqual(rotulos["Verbo unidades económicas (999991)"],
                         None if u03 == u23 else ("creció" if u23 > u03 else "disminuyó"))
        shutil.rmtree(ruta.parent)

    def test_candado_no_escribe_en_la_carpeta_de_los_zip(self):
        antes = self.huellas()
        for destino in (self.d.dir / "2024" / ec.nombre_zip("zac", "2024"), self.d.dir / "libro.xlsx",
                        Path(tempfile.gettempdir()) / "libro.txt"):
            with self.assertRaises(ec.ErrorEstados):
                ec.generar("calzado", self.d.fuente, destino)
        self.assertEqual(self.huellas(), antes)

    def test_candado_reconoce_la_carpeta_de_los_zip_y_datos(self):
        import graficas_estados as ge
        self.assertIn("datos/", ge.ruta_prohibida(RAIZ / "datos" / "x" / "libro.xlsx"))
        # sin pasarle la carpeta: la reconoce por sus ZIP del INEGI
        self.assertIsNotNone(ge.ruta_prohibida(self.d.dir / "2024" / "graficas"))
        otra = Path(tempfile.mkdtemp())
        try:
            self.assertIsNone(ge.ruta_prohibida(otra / "CE_Estados" / "libro.xlsx"))
            self.assertFalse(ge.dentro_de(otra, self.d.dir))
        finally:
            shutil.rmtree(otra)

    def test_graficas_no_escriben_ni_borran_en_la_carpeta_de_los_zip(self):
        import graficas_estados as ge
        antes = self.huellas()
        generados, avisos = ge.generar_graficas_estados(self.d.dir / "2024" / "libro.xlsx")
        self.assertEqual(generados, [])
        self.assertIn("parece la carpeta de los ZIP", avisos[0])
        self.assertFalse((self.d.dir / "2024" / "graficas").exists())
        self.assertEqual(self.huellas(), antes)


class GraficaP78(unittest.TestCase):
    """Orden de la p. 78 y barras sin una de las dos cifras (observación de Alejandro, 10 dic)."""

    def setUp(self):
        from openpyxl import Workbook
        self.dir = Path(tempfile.mkdtemp())
        wb = Workbook()
        wb.remove(wb.active)
        ws = wb.create_sheet("Hist_UE")
        ws.append(("Código", "Unidad", "2003", "2023", "2025 (DENUE)", "Origen"))
        ws.append(("999991", "Clase", 10, 12, None, "x"))
        ws = wb.create_sheet("Hist_Mujeres")
        ws.append(("Código", "Unidad", "Año", "Personal ocupado", "Mujeres", "Hombres", "% Mujeres",
                   "% Hombres", "Origen"))
        ws.append(("999991", "Clase", 2003, 100, None, 70, None, 70.0, "x"))   # sin mujeres publicadas
        ws.append(("999991", "Clase", 2023, 100, 40, 60, 40.0, 60.0, "x"))
        self.wb = wb
        self.libro = self.dir / "CE_Estados" / "libro.xlsx"
        self.libro.parent.mkdir()

    def sectores(self, filas):
        ws = self.wb.create_sheet("Mujeres_Sectores")
        ws.append(("Grupo", "Códigos que se suman", "Personal ocupado", "Mujeres", "Hombres", "% Mujeres",
                   "% Hombres", "% Mujeres sin redondear", "% Hombres sin redondear"))
        for f in filas:
            ws.append(f)
        ws.append((None,))
        ws.append(("«Servicios» = … nota de la hoja, no es un grupo",))
        self.wb.save(self.libro)

    def tearDown(self):
        shutil.rmtree(self.dir)

    def dibujar(self):
        import graficas_estados as ge
        dibujados = {}
        with mock.patch.object(ge, "dibujar_sectores", lambda ruta, g: dibujados.setdefault("e78", g)), \
                mock.patch.object(ge, "dibujar_sexo_anios", lambda ruta, a, h, m: dibujados.setdefault("e79", (h, m))), \
                mock.patch.object(ge, "dibujar_ue", lambda *x: None):
            generados, avisos = ge.generar_graficas_estados(self.libro)
        return dibujados, generados, avisos

    def test_orden_sin_redondear(self):
        # Calzado contra manufacturas (maqueta p. 78): las dos barras dicen 39.5, pero 39.51 > 39.45
        # y la industria va arriba; el orden sale de la columna sin redondear, no de la escrita.
        self.sectores([("Economía total", "TOTAL DE SECTOR", 100, 43, 57, 43.2, 56.8, 43.2, 56.8),
                       ("Industrias manufactureras", "31-33", 100, 39, 61, 39.5, 60.5, 39.45, 60.55),
                       ("Comercios", "43 + 46", 100, 48, 52, 48.1, 51.9, 48.1, 51.9),
                       ("Industria del calzado", "3162", 100, 40, 60, 39.5, 60.5, 39.51, 60.49)])
        dibujados, _g, _a = self.dibujar()
        self.assertEqual([g for g, _m, _h in dibujados["e78"]],
                         ["Comercios", "Economía total", "Industria del calzado", "Industrias manufactureras"])
        self.assertEqual(dibujados["e78"][2][1:], (39.5, 60.5))      # se escribe la cifra redondeada

    def test_orden_y_barras_incompletas(self):
        self.sectores([("Economía total", "TOTAL DE SECTOR", 100, 43, 57, 43.0, 57.0, 43.0, 57.0),
                       ("Industrias manufactureras", "31-33", 100, 39, 61, 39.0, 61.0, 39.0, 61.0),
                       ("la industria sintética", "999991", 100, None, 60, None, 60.0, None, 60.0)])  # sin % mujeres
        dibujados, generados, avisos = self.dibujar()
        # la industria sin % de mujeres no se pierde ni cede su lugar a un grupo: va al final, con su
        # barra de hombres; la nota de la hoja no es un grupo
        self.assertEqual([g for g, _m, _h in dibujados["e78"]],
                         ["Economía total", "Industrias manufactureras", "La industria sintética"])
        self.assertEqual(dibujados["e78"][-1][1:], (None, 60.0))
        # 2003 con hombres y sin mujeres: la gráfica se dibuja y ese año lleva solo hombres
        self.assertEqual(dibujados["e79"], ([70.0, 60.0], [None, 40.0]))
        self.assertIn("e79_999991.png", generados)
        self.assertTrue(any("sin el % de mujeres" in a for a in avisos))


class ComparacionP78(unittest.TestCase):
    """Qué grupos van en cada parte de la oración de la p. 78 (etapa 1; el Word solo escribe)."""

    GRUPOS = [("Economía total", 43.2), ("Industrias manufactureras", 39.45), ("Comercios", 48.1),
              ("Servicios", 45.04)]

    def test_calzado_dos_partes(self):
        menores, mayores, motivo = ec.comparar_p78(39.51, self.GRUPOS)
        self.assertEqual(motivo, "")
        self.assertEqual(menores, ["Industrias manufactureras"])
        self.assertEqual(mayores, ["Comercios", "Servicios", "Economía total"])    # de mayor a menor %

    def test_cemento_una_parte(self):
        menores, mayores, _m = ec.comparar_p78(12.3, self.GRUPOS)
        self.assertEqual(menores, [])
        self.assertEqual(mayores, ["Comercios", "Servicios", "Economía total", "Industrias manufactureras"])

    def test_empate_exacto_o_grupo_sin_cifra(self):
        self.assertEqual(ec.comparar_p78(39.45, self.GRUPOS)[:2], (None, None))
        self.assertIn("empate exacto", ec.comparar_p78(39.45, self.GRUPOS)[2])
        self.assertIn("Comercios", ec.comparar_p78(40.0, [("Comercios", None)])[2])
        self.assertIn("la industria", ec.comparar_p78(None, self.GRUPOS)[2])

    def test_termino(self):
        self.assertEqual(ec.termino("la industria del cemento"), "Industria del cemento")
        self.assertEqual(ec.termino("los servicios de mensajería y paquetería"), "Servicios de mensajería y paquetería")
        self.assertEqual(ec.termino("Elaboración de tequila"), "Elaboración de tequila")


CARPETA_REAL = Path(os.environ.get("CE_DATOS_ABIERTOS", ec.CARPETA_POR_OMISION))


@unittest.skipUnless((CARPETA_REAL / "2024" / ec.nombre_zip("nac", "2024")).is_file(),
                     "sin la carpeta de los Datos Abiertos (variable CE_DATOS_ABIERTOS)")
class CalzadoContraLaMaqueta(unittest.TestCase):
    """Maqueta VF de Calzado: pp. 8 y 14 (seis entidades), 44 (unidades 2003), 78 y 79 (mujeres)."""

    @classmethod
    def setUpClass(cls):
        cls.fuente = ec.Fuente(CARPETA_REAL)

    def test_entidades_principales(self):
        # Con el corte de 1 % (16 dic 2026) salen las seis de la maqueta donde la séptima pesa menos
        # de 1 % (97.6, 98.8 y 97.3); donde la séptima pasa de 1 % entra también (316213 PB, 3162 y
        # 316213 PO), así que esas ya no reproducen el «seis» de la maqueta, por la regla nueva.
        for codigo, var, n, esperado in (("3162", "A111A", 6, 97.6), ("316211", "A111A", 6, 98.8),
                                         ("316211", "H001A", 6, 97.3), ("316213", "A111A", 7, 98.3),
                                         ("3162", "H001A", 7, 95.7), ("316213", "H001A", 7, 97.8)):
            t = ec.estados(self.fuente, [codigo], var)
            self.assertTrue(t["seguro"], (codigo, var))
            self.assertEqual((len(t["entidades"]), ec.r1(t["entidades_pct"])), (n, esperado), (codigo, var))

    def test_historicos(self):
        for codigo, (ue, m0, m1) in {"3162": (4911, 38.7, 39.5), "316212": (195, 41.6, 40.2),
                                     "316214": (109, 33.9, 41.5)}.items():
            h = ec.historicos(self.fuente, [codigo])
            self.assertEqual(h[2003]["UE"], ue)
            self.assertEqual(ec.r1(ec.pct(h[2003]["H001C"], h[2003]["H001A"])), m0)
            self.assertEqual(ec.r1(ec.pct(h[2023]["H001C"], h[2023]["H001A"])), m1)

    def test_grupos_de_la_pagina_78(self):
        nac = self.fuente.tabla("nac", "2024")
        for (_g, cods), esperado in zip(ec.GRUPOS_P78, (43.2, 39.5, 48.1, 45.0)):
            po, mu = ec.valor(nac, cods, "H001A")[0], ec.valor(nac, cods, "H001C")[0]
            self.assertEqual(ec.r1(ec.pct(mu, po)), esperado)


if __name__ == "__main__":
    unittest.main()
