# -*- coding: utf-8 -*-
"""Pruebas (unittest) de herramientas/bajar_datos_abiertos_ce.py.

Sin internet: la descarga se sustituye por una función que escribe ZIP SINTÉTICOS (una tabla
inventada con el nombre que usa el INEGI) o una página de error, en una carpeta temporal.
Nada se escribe en datos/ ni en resultados/.

Desde la raíz del proyecto:  python -m unittest pruebas.test_bajar_datos_abiertos_ce
"""
import csv
import io
import shutil
import urllib.error
import sys
import tempfile
import unittest
import zipfile
from unittest import mock
from contextlib import redirect_stdout
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ / "herramientas"))
import bajar_datos_abiertos_ce as bd  # noqa: E402


def zip_sintetico(ruta, clave, censo, con_tabla=True):
    with zipfile.ZipFile(ruta, "w") as z:
        z.writestr("catalogos/tc_estrato_ce2024.csv", "ID_ESTRATO,DESC_ESTRATO\n")
        if con_tabla:
            z.writestr(f"conjunto_de_datos/tr_ce_{clave}_{censo}.csv",
                       "E03,E04,CODIGO,UE\n,,9999,1\n")   # cifra inventada


def descarga_falsa(pedidas):
    """Escribe un ZIP sintético con la tabla que corresponde al nombre de la URL."""
    def descargar(url, ruta):
        pedidas.append(url)
        partes = url.rsplit("/", 1)[1].split("_")       # conjunto_de_datos_ce_<clave>_<censo>_csv.zip
        zip_sintetico(ruta, partes[4], partes[5])
    return descargar


class ListaDeArchivos(unittest.TestCase):
    def test_por_omision_censo_2024_completo_y_nacional_historico(self):
        lista = bd.lista_archivos()
        self.assertEqual(len(lista), 37)
        self.assertEqual(sum(1 for x in lista if x[2] == "2024"), 33)
        historicos = [x for x in lista if x[2] != "2024"]
        self.assertEqual({x[2] for x in historicos}, {"2019", "2014", "2009", "2004"})
        self.assertTrue(all(x[0] == "nac" for x in historicos))

    def test_todo_son_165(self):
        self.assertEqual(len(bd.lista_archivos(todo=True)), 165)

    def test_direccion_con_el_patron_del_inegi(self):
        clave, _, censo, nombre, url = bd.lista_archivos()[11]
        self.assertEqual((clave, censo), ("gto", "2024"))
        self.assertEqual(url, bd.leer_direccion() + "/conjunto_de_datos_ce_gto_2024_csv.zip")

    def test_la_direccion_no_esta_en_el_codigo(self):
        codigo = (RAIZ / "herramientas" / "bajar_datos_abiertos_ce.py").read_text(encoding="utf-8")
        self.assertNotIn("http", codigo)
        self.assertTrue(bd.leer_direccion().startswith("https://www.inegi.org.mx/"))


class Instrucciones(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp())

    def tearDown(self):
        shutil.rmtree(self.tmp)

    def test_lee_la_linea_base_e_ignora_comentarios(self):
        ruta = self.tmp / "instr.txt"
        ruta.write_text("# base = http://no.es\n\nbase = https://ejemplo.mx/ce/ \n", encoding="utf-8")
        self.assertEqual(bd.leer_direccion(ruta), "https://ejemplo.mx/ce")

    def test_sin_archivo_o_sin_base_avisa(self):
        with self.assertRaises(bd.ErrorInstrucciones):
            bd.leer_direccion(self.tmp / "no_existe.txt")
        ruta = self.tmp / "vacio.txt"
        ruta.write_text("# solo comentarios\n", encoding="utf-8")
        with self.assertRaises(bd.ErrorInstrucciones):
            bd.leer_direccion(ruta)


class Descarga(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp())

    def tearDown(self):
        shutil.rmtree(self.tmp)

    def correr(self, archivos, descargar):
        with redirect_stdout(io.StringIO()):
            return bd.bajar(self.tmp, archivos, descargar=descargar, espera=0)

    def test_baja_valida_y_registra_huella(self):
        archivos = bd.lista_archivos()[:3]
        pedidas = []
        bajados, ya, fallas = self.correr(archivos, descarga_falsa(pedidas))
        self.assertEqual((len(bajados), len(ya), fallas), (3, 0, []))
        for _, _, censo, nombre, _ in archivos:
            self.assertTrue((self.tmp / censo / nombre).exists())
            self.assertFalse((self.tmp / censo / (nombre + ".part")).exists())
        with open(self.tmp / bd.REGISTRO, encoding="utf-8") as f:
            filas = list(csv.DictReader(f))
        self.assertEqual(len(filas), 3)
        self.assertTrue(all(len(f["sha256"]) == 64 and f["url"].startswith(bd.leer_direccion()) for f in filas))

    def test_no_repite_los_que_ya_estan(self):
        archivos = bd.lista_archivos()[:2]
        self.correr(archivos, descarga_falsa([]))
        pedidas = []
        bajados, ya, fallas = self.correr(archivos, descarga_falsa(pedidas))
        self.assertEqual((bajados, len(ya), fallas, pedidas), ([], 2, [], []))

    def test_pagina_de_error_no_deja_archivo(self):
        def html(url, ruta):
            Path(ruta).write_text("<html>No encontrado</html>", encoding="utf-8")
        archivos = bd.lista_archivos()[:1]
        bajados, ya, fallas = self.correr(archivos, html)
        self.assertEqual((bajados, ya, len(fallas)), ([], [], 1))
        self.assertEqual(list((self.tmp / "2024").iterdir()), [])

    def test_zip_sin_su_tabla_se_rechaza(self):
        def sin_tabla(url, ruta):
            zip_sintetico(ruta, "gto", "2024", con_tabla=False)
        bajados, ya, fallas = self.correr(bd.lista_archivos()[:1], sin_tabla)
        self.assertEqual(len(fallas), 1)
        self.assertIn("tabla de datos", fallas[0][1])

    def test_sin_red_se_detiene_tras_los_primeros_intentos(self):
        intentos = []
        def sin_red(url, ruta):
            intentos.append(url)
            raise urllib.error.URLError("nodename nor servname provided")
        with self.assertRaises(bd.SinConexion) as ctx:
            self.correr(bd.lista_archivos(), sin_red)       # 37 archivos
        self.assertEqual(len(intentos), bd.INTENTOS)          # no 37 × 3
        self.assertIn("Sin conexión con el INEGI", str(ctx.exception))
        self.assertNotIn("nodename", str(ctx.exception))      # sin el error técnico
        self.assertTrue((self.tmp / bd.REGISTRO).exists())    # el registro queda guardado

    def test_se_pierde_la_red_a_medio_camino_conserva_lo_bajado(self):
        pedidas = []
        buena = descarga_falsa(pedidas)
        def falla_desde_el_tercero(url, ruta):
            if len(pedidas) >= 2:
                raise TimeoutError("timed out")
            buena(url, ruta)
        with self.assertRaises(bd.SinConexion) as ctx:
            self.correr(bd.lista_archivos(), falla_desde_el_tercero)
        self.assertEqual(len(ctx.exception.bajados), 2)
        with open(self.tmp / bd.REGISTRO, encoding="utf-8") as f:
            self.assertEqual(len(list(csv.DictReader(f))), 2)

    def test_error_http_no_es_falta_de_red_y_sigue(self):
        def no_encontrado(url, ruta):
            raise urllib.error.HTTPError(url, 404, "Not Found", None, None)
        bajados, ya, fallas = self.correr(bd.lista_archivos()[:4], no_encontrado)
        self.assertEqual(len(fallas), 4)
        self.assertEqual(fallas[0][1], "el INEGI respondió con el error 404")

    def test_main_sin_red_mensaje_claro(self):
        def sin_red(url, ruta):
            raise urllib.error.URLError("sin red")
        salida = io.StringIO()
        with mock.patch.object(bd, "descargar_url", sin_red), \
                mock.patch.object(bd, "ESPERA_ENTRE_INTENTOS", 0), redirect_stdout(salida):
            codigo = bd.main(["--destino", str(self.tmp)])
        self.assertEqual(codigo, 1)
        self.assertIn("Sin conexión con el INEGI: revisa internet y vuelve a correr", salida.getvalue())
        self.assertNotIn("Traceback", salida.getvalue())

    def test_zip_danado_no_pasa_la_prueba_crc(self):
        # el índice del ZIP se lee y la tabla está, pero un byte de su contenido cambió
        def danado(url, ruta):
            zip_sintetico(ruta, "gto", "2024")
            datos = Path(ruta).read_bytes()
            Path(ruta).write_bytes(datos.replace(b",,9999,1", b",,9998,1"))
        bajados, ya, fallas = self.correr(bd.lista_archivos()[:1], danado)
        self.assertEqual((bajados, ya, len(fallas)), ([], [], 1))

    def test_zip_sustituido_a_mano_actualiza_la_huella(self):
        archivos = bd.lista_archivos()[:1]
        _, _, censo, nombre, _ = archivos[0]
        self.correr(archivos, descarga_falsa([]))
        with open(self.tmp / bd.REGISTRO, encoding="utf-8") as f:
            antes = next(csv.DictReader(f))
        ruta = self.tmp / censo / nombre                   # otro ZIP válido, otro contenido
        with zipfile.ZipFile(ruta, "w") as z:
            z.writestr(f"conjunto_de_datos/tr_ce_{archivos[0][0]}_{censo}.csv", "E03,CODIGO,UE\n,9999,2\n")
        pedidas = []
        bajados, ya, fallas = self.correr(archivos, descarga_falsa(pedidas))
        self.assertEqual((bajados, len(ya), fallas, pedidas), ([], 1, [], []))
        with open(self.tmp / bd.REGISTRO, encoding="utf-8") as f:
            despues = next(csv.DictReader(f))
        self.assertNotEqual(antes["sha256"], despues["sha256"])
        self.assertEqual(despues["sha256"], bd.huella(ruta))
        self.assertIn("sustituido a mano", despues["fecha_descarga"])


class Destino(unittest.TestCase):
    def test_rechaza_guardar_en_datos(self):
        with redirect_stdout(io.StringIO()):
            codigo = bd.main(["--destino", str(RAIZ / "datos" / "censos")])
        self.assertEqual(codigo, 1)
        self.assertFalse((RAIZ / "datos" / "censos").exists())

    def test_bajar_directo_tampoco_escribe_en_datos_ni_en_el_repo(self):
        # el candado vive en bajar(), no solo en main(): llamarla directo tampoco escribe
        for destino in (RAIZ / "datos" / "censos", RAIZ / "Datos_INEGI_prueba"):
            with self.assertRaises(bd.ErrorDestino):
                bd.bajar(destino, bd.lista_archivos()[:1], descargar=descarga_falsa([]), espera=0)
            self.assertFalse(destino.exists())

    def test_main_rechaza_una_carpeta_dentro_del_repo(self):
        with redirect_stdout(io.StringIO()):
            codigo = bd.main(["--destino", str(RAIZ / "Datos_INEGI_prueba")])
        self.assertEqual(codigo, 1)
        self.assertFalse((RAIZ / "Datos_INEGI_prueba").exists())

    def test_fuera_del_repo_si_se_acepta(self):
        tmp = Path(tempfile.mkdtemp())
        try:
            bd.revisar_destino(tmp / "zips")                 # no lanza
            self.assertFalse(bd.dentro_de(tmp, RAIZ))
        finally:
            shutil.rmtree(tmp)


if __name__ == "__main__":
    unittest.main()
