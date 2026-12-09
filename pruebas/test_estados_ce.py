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
    publicas[ec.CLAVES_ENTIDAD[8]] = (1, None, None)
    return Datos((41, 500, 525), publicas)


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
        self.assertEqual([f["valor"] for f in t["filas"]], [100, 90, 80, 70, 60, 50, 40, 30, None])
        self.assertEqual(t["filas"][-1]["estado"], "n.d.")
        self.assertEqual(len(t["filas"]), 9)                  # las otras 23 no tienen renglón
        self.assertEqual((t["publicadas"], t["confidenciales"]), (8, 1))
        self.assertAlmostEqual(t["resto"], 5)

    def test_seis_seguras_cuando_lo_confidencial_no_alcanza(self):
        t = ec.estados(self.d.fuente, ["999991"], "A111A")
        self.assertTrue(t["seguro"])
        self.assertEqual(len(t["seis"]), 6)
        self.assertEqual(ec.r1(t["seis_pct"]), ec.r1(450 / 525 * 100))

    def test_no_seguras_si_lo_confidencial_puede_superar_al_sexto(self):
        d = Datos((41, 500, 600), dict(caso_base_dict(), **{ec.CLAVES_ENTIDAD[8]: (1, None, None)}))
        try:
            t = ec.estados(d.fuente, ["999991"], "A111A")   # confidencial = 600 − 520 = 80 ≥ 50
            self.assertFalse(t["seguro"])
            self.assertIn("regla de certeza", t["motivo"])
        finally:
            d.borrar()

    def test_empate_en_el_sexto_lugar(self):
        t = ec.estados(self.d.fuente, ["999991"], "UE")      # todas las publicadas tienen 5 unidades
        self.assertFalse(t["seguro"])
        self.assertIn("empate", t["motivo"])

    def test_menos_de_seis_entidades(self):
        d = Datos((2, 20, 20), {ec.CLAVES_ENTIDAD[0]: (1, 10, 10), ec.CLAVES_ENTIDAD[1]: (1, 10, 10)})
        try:
            t = ec.estados(d.fuente, ["999991"], "A111A")
            self.assertFalse(t["seguro"])
            self.assertIn("solo 2 entidades", t["motivo"])
        finally:
            d.borrar()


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
        self.assertEqual(rotulos["Seis entidades, producción bruta (999991)"].count(";"), 5)
        self.assertEqual(len(rotulos), wb["Oraciones"].max_row - 1)      # rótulos únicos
        self.assertIsNone(rotulos["Seis entidades, unidades económicas (999991)"])   # empate
        self.assertEqual(rotulos["Mujeres % 2003 (999991)"], 30.0)
        self.assertIsNone(rotulos["Unidades económicas 2025 (999991)"])
        shutil.rmtree(ruta.parent)

    def test_candado_no_escribe_en_la_carpeta_de_los_zip(self):
        antes = self.huellas()
        for destino in (self.d.dir / "2024" / ec.nombre_zip("zac", "2024"), self.d.dir / "libro.xlsx",
                        Path(tempfile.gettempdir()) / "libro.txt"):
            with self.assertRaises(ec.ErrorEstados):
                ec.generar("calzado", self.d.fuente, destino)
        self.assertEqual(self.huellas(), antes)


CARPETA_REAL = Path(os.environ.get("CE_DATOS_ABIERTOS", ec.CARPETA_POR_OMISION))


@unittest.skipUnless((CARPETA_REAL / "2024" / ec.nombre_zip("nac", "2024")).is_file(),
                     "sin la carpeta de los Datos Abiertos (variable CE_DATOS_ABIERTOS)")
class CalzadoContraLaMaqueta(unittest.TestCase):
    """Maqueta VF de Calzado: pp. 8 y 14 (seis entidades), 44 (unidades 2003), 78 y 79 (mujeres)."""

    @classmethod
    def setUpClass(cls):
        cls.fuente = ec.Fuente(CARPETA_REAL)

    def test_seis_entidades(self):
        for codigo, var, esperado in (("3162", "A111A", 97.6), ("316211", "A111A", 98.8),
                                      ("316213", "A111A", 97.2), ("3162", "H001A", 94.4),
                                      ("316211", "H001A", 97.3), ("316213", "H001A", 96.2)):
            t = ec.estados(self.fuente, [codigo], var)
            self.assertTrue(t["seguro"], (codigo, var))
            self.assertEqual(ec.r1(t["seis_pct"]), esperado, (codigo, var))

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
