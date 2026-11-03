#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
test_series_inegi.py — Pruebas técnicas del núcleo de series del INEGI
(motores/series_inegi.py): qué filas de la respuesta llegan a la tabla de datos y cómo se
avisan las que no son periodos (30 oct 2026, EQUIPO EXCEL).

Las respuestas se imitan con HTML SINTÉTICO armado aquí, con la maquetación que devuelve
el Banco de Indicadores (comprobada el 30 oct 2026 en los 5 IQY de Calzado): la tabla de
datos va dentro de una tabla de maquetación, que después trae una fila espaciadora vacía
y la tabla de notas. Las cifras son inventadas. No consultan internet ni escriben
archivos; la última prueba de FilasDeLaRespuesta solo LEE las copias CSV reales de
datos/series/calzado/.

ArchivosFaltantes (1 nov 2026, tarea 9.48 e): qué devuelve obtener_serie en
`archivos_faltantes` cuando no existe el IQY o el INEGI no responde y no hay copia, y qué
sección de datos/series/comunes/INSTRUCCIONES.md le toca a cada nombre. La respuesta del
INEGI se simula (unittest.mock sobre pedir_tabla): no hay consulta real. Los IQY y las
copias son sintéticos y se escriben solo en una carpeta temporal del sistema;
INSTRUCCIONES.md solo se LEE.

Uso, desde la raíz del repositorio (cmd de Windows):
    python -m unittest pruebas.test_series_inegi
    python pruebas\\test_series_inegi.py
"""
import contextlib
import csv
import io
from pathlib import Path
import re
import sys
import tempfile
import unittest
from unittest import mock

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ / "motores"))
sys.path.insert(0, str(RAIZ))
import series_inegi  # noqa: E402  (núcleo del EQUIPO EXCEL)
import consola  # noqa: E402  (compartido: solo presenta mensajes)

INSTRUCCIONES = RAIZ / "datos" / "series" / "comunes" / "INSTRUCCIONES.md"

ENCABEZADOS = ("<tr><th>Periodos</th><th>Área geográfica</th>"
               "<th>A &gt; 3162 Fabricación de calzado (Millones de pesos) Trimestral /f1</th></tr>")
NOTAS = ('<table id="tableContainerNotaFuente">'
         "<tr><td>Notas y Llamadas:<br/> /p1 Preliminar /r1 Revisada</td></tr>"
         "<tr><td></td></tr>"
         "<tr><td>Fuente:<br/> /f1 INEGI.</td></tr></table>")
ESPACIADORA = "<tr>\r\n\t\t<td></td>\r\n\t</tr>"          # tal como la manda el INEGI
VACIA = "<tr><td></td><td></td><td></td></tr>"


def fila(periodo, valor):
    return f"<tr><td>{periodo}</td><td>00 Estados Unidos Mexicanos</td><td>{valor}</td></tr>"


def respuesta(filas_datos, espaciadoras=1):
    """HTML con la maquetación del Banco: tabla de maquetación > tabla de datos; después,
    `espaciadoras` filas vacías de la tabla de maquetación y la tabla de notas."""
    return ('<html><body><table id="tablePrincipalSinScroll">'
            '<tr id="TableRowTabContainer"><td id="TableCell1TabContainer">'
            '<table id="tableContainerSinScroll">' + ENCABEZADOS + "".join(filas_datos)
            + "</table></td></tr>" + ESPACIADORA * espaciadoras
            + '<tr id="TableRow1"><td id="TableCell2">' + NOTAS + "</td></tr>"
            "</table></body></html>")


TRES = [fila("2025/04", "14601.243"), fila("2026/01 r1", "13573.794"),
        fila("2026/02 r1", "14340.394")]


def avisos_de_filas(tabla):
    return [a for a in tabla["avisos"] if "no son periodos" in a]


class FilasDeLaRespuesta(unittest.TestCase):

    def test_tablas_anidadas_cada_fila_en_su_tabla(self):
        p = series_inegi._Tablas()
        p.feed("<table><tr><td>a</td></tr><tr><td><table><tr><td>b</td></tr></table></td></tr>"
               "<tr><td>c</td></tr></table>")
        self.assertEqual(p.tablas, [[["a"], [""], ["c"]], [["b"]]])

    def test_espaciadora_de_la_maquetacion_no_entra_a_los_datos(self):
        t = series_inegi.leer_tabla(respuesta(TRES))
        self.assertEqual(avisos_de_filas(t), [])
        self.assertEqual([f[:2] for f in t["filas"]],
                         [["2025/04", ""], ["2026/01", "r1"], ["2026/02", "r1"]])
        self.assertEqual([f[3] for f in t["filas"]], ["14601.243", "13573.794", "14340.394"])
        self.assertEqual(t["notas"], ["Notas y Llamadas: /p1 Preliminar /r1 Revisada",
                                      "Fuente: /f1 INEGI."])

    def test_varias_espaciadoras_tampoco(self):
        t = series_inegi.leer_tabla(respuesta(TRES, espaciadoras=3))
        self.assertEqual(avisos_de_filas(t), [])
        self.assertEqual(len(t["filas"]), 3)

    def test_fila_vacia_entre_periodos_se_avisa_con_su_lugar(self):
        t = series_inegi.leer_tabla(respuesta([TRES[0], VACIA, TRES[1], TRES[2]]))
        self.assertEqual(len(t["filas"]), 3)
        (aviso,) = avisos_de_filas(t)
        self.assertIn("fila 2 (vacía, entre 2025/04 y 2026/01 r1)", aviso)

    def test_vacia_en_medio_y_espaciadora_al_final_solo_avisa_la_de_en_medio(self):
        t = series_inegi.leer_tabla(respuesta([TRES[0], VACIA, TRES[1], TRES[2]], espaciadoras=2))
        (aviso,) = avisos_de_filas(t)
        self.assertTrue(aviso.startswith("1 fila(s)"))
        self.assertIn("entre 2025/04 y 2026/01 r1", aviso)

    def test_fila_vacia_al_final_dentro_de_los_datos_se_avisa(self):
        t = series_inegi.leer_tabla(respuesta(TRES + [VACIA]))
        (aviso,) = avisos_de_filas(t)
        self.assertIn("fila 4 (vacía, después del último periodo, 2026/02 r1)", aviso)

    def test_tabla_sin_filas_raras_queda_igual(self):
        t = series_inegi.leer_tabla(respuesta(TRES))
        self.assertEqual(t["encabezados"][:3], ["Periodos", "Marca", "Área geográfica"])
        self.assertEqual(t["avisos"], [])
        (s,) = t["series"]
        self.assertEqual((s["nombre"], s["unidad"], s["columna"], s["vacias"]),
                         ("3162 Fabricación de calzado", "Millones de pesos", 3, 0))

    def test_periodo_sin_valor_se_conserva(self):
        t = series_inegi.leer_tabla(respuesta(TRES + [fila("2026/03 p1", "")]))
        self.assertEqual(t["filas"][-1][:2], ["2026/03", "p1"])
        self.assertEqual(t["series"][0]["vacias"], 1)
        self.assertEqual(avisos_de_filas(t), [])

    def test_espacios_y_nbsp_son_vacios_un_simbolo_no(self):
        con_espacios = "<tr><td> &nbsp; </td><td>  </td><td>\t</td></tr>"
        con_simbolo = "<tr><td>*</td><td></td><td></td></tr>"
        t = series_inegi.leer_tabla(respuesta([TRES[0], con_espacios, TRES[1], con_simbolo,
                                               TRES[2]]))
        (aviso,) = avisos_de_filas(t)
        self.assertTrue(aviso.startswith("2 fila(s)"))
        self.assertIn("fila 2 (vacía, entre 2025/04 y 2026/01 r1)", aviso)
        self.assertIn("fila 4 («*», entre 2026/01 r1 y 2026/02 r1)", aviso)

    def test_dato_sin_periodo_no_se_llama_vacio(self):
        sin_periodo = "<tr><td></td><td>00 Estados Unidos Mexicanos</td><td>99.9</td></tr>"
        t = series_inegi.leer_tabla(respuesta([TRES[0], sin_periodo, TRES[1], TRES[2]]))
        (aviso,) = avisos_de_filas(t)
        self.assertIn("sin periodo; trae ['00 Estados Unidos Mexicanos', '99.9']", aviso)

    def test_tabla_sin_periodos_es_tabla_no_esperada(self):
        with self.assertRaisesRegex(series_inegi.TablaNoEsperada, "no viene ninguna fila"):
            series_inegi.leer_tabla(respuesta([]))
        with self.assertRaisesRegex(series_inegi.TablaNoEsperada,
                                    r"fila 1 \(vacía, la tabla no trae ningún periodo\)"):
            series_inegi.leer_tabla(respuesta([VACIA]))

    def test_copias_csv_reales_de_calzado_sin_avisos_de_filas(self):
        """Solo lee la última copia CSV de cada IQY del Banco de Indicadores en
        datos/series/calzado/ (los IQY del sistema de índices de precios tienen otro lector
        y otra forma de copia): ninguna trae filas que no sean periodos (salvo notas y
        fuente, que van a notas), y se leen todos sus periodos."""
        periodo = re.compile(r"^\d{4}(/\d{2})?$")
        leidas = 0
        for iqy in sorted((RAIZ / "datos" / "series" / "calzado").glob("*.iqy")):
            direccion, _parametros, _avisos = series_inegi.leer_iqy(iqy)
            ruta, _fecha = series_inegi.ultima_copia(iqy)
            if series_inegi.DIRECCION_ESPERADA not in direccion or ruta is None:
                continue
            leidas += 1
            with self.subTest(copia=ruta.name):
                with open(ruta, newline="", encoding="utf-8-sig") as f:
                    esperados = sum(1 for r in csv.reader(f) if r and periodo.match(r[0].strip()))
                t = series_inegi.leer_copia(ruta)
                self.assertEqual(avisos_de_filas(t), [])
                self.assertEqual(len(t["filas"]), esperados)
        self.assertTrue(leidas, "no hay copias CSV de IQY del Banco en datos/series/calzado/")


IQY_SINTETICO = ("WEB\n1\nhttps://www.inegi.org.mx/app/indicadores/exportacion.aspx\n"
                 "cveser=733719,733692&aamin=1993&aamax=9999\n")
SIN_INTERNET = series_inegi.SinRespuesta("No se pudo conectar con el INEGI (simulado).")


class ArchivosFaltantes(unittest.TestCase):

    def setUp(self):
        self._temporal = tempfile.TemporaryDirectory()
        self.carpeta = Path(self._temporal.name)
        self.iqy = self.carpeta / "S1_S2_pib_trimestral_prueba.iqy"

    def tearDown(self):
        self._temporal.cleanup()

    def escribir_iqy(self):
        self.iqy.write_text(IQY_SINTETICO, encoding="utf-8")

    def test_iqy_que_no_existe_no_se_cae_y_se_da_como_faltante(self):
        with mock.patch.object(series_inegi, "pedir_tabla") as pedir:
            r = series_inegi.obtener_serie(self.iqy)
        pedir.assert_not_called()
        self.assertEqual(r["estado"], series_inegi.ESTADO_SIN_DATOS)
        self.assertEqual(r["archivos_faltantes"], [self.iqy.name])
        self.assertIsNone(r["direccion"])
        self.assertIsNone(r["tabla"])
        self.assertTrue(any("no existe" in a for a in r["avisos"]))

    def test_sin_internet_y_sin_copia_falta_la_copia_no_el_iqy(self):
        self.escribir_iqy()
        with mock.patch.object(series_inegi, "pedir_tabla", side_effect=SIN_INTERNET):
            r = series_inegi.obtener_serie(self.iqy)
        self.assertEqual(r["estado"], series_inegi.ESTADO_SIN_DATOS)
        self.assertEqual(r["archivos_faltantes"], ["S1_S2_pib_trimestral_prueba_AAAA-MM-DD.csv"])
        self.assertTrue(any("no hay copia anterior" in a for a in r["avisos"]))

    def test_sin_internet_con_copia_no_falta_nada(self):
        self.escribir_iqy()
        series_inegi.guardar_copia(series_inegi.leer_tabla(respuesta(TRES)), self.iqy,
                                   "2026-10-30")
        with mock.patch.object(series_inegi, "pedir_tabla", side_effect=SIN_INTERNET):
            r = series_inegi.obtener_serie(self.iqy)
        self.assertEqual(r["estado"], series_inegi.ESTADO_COPIA_ANTERIOR)
        self.assertEqual(r["fecha_datos"], "2026-10-30")
        self.assertEqual(r["archivos_faltantes"], [])

    def test_copia_que_no_se_lee_no_es_faltante(self):
        self.escribir_iqy()
        (self.carpeta / "S1_S2_pib_trimestral_prueba_2026-10-30.csv").write_text(
            "", encoding="utf-8")
        with mock.patch.object(series_inegi, "pedir_tabla", side_effect=SIN_INTERNET):
            r = series_inegi.obtener_serie(self.iqy)
        self.assertEqual(r["estado"], series_inegi.ESTADO_SIN_DATOS)
        self.assertEqual(r["archivos_faltantes"], [])
        self.assertTrue(any("no se pudo leer" in a for a in r["avisos"]))

    def test_cada_faltante_cae_en_su_seccion_de_instrucciones(self):
        """Lee el INSTRUCCIONES.md real: la copia que falta cae en la sección de las copias
        CSV y un IQY común en la de su herramienta."""
        titulo, lineas = consola.instrucciones_insumo(
            "S1_S2_pib_trimestral_prueba_AAAA-MM-DD.csv", INSTRUCCIONES)
        self.assertIn("Copias CSV", titulo)
        self.assertTrue(lineas)
        titulo, _lineas = consola.instrucciones_insumo("S9_inpc_general_y_calzado.iqy",
                                                       INSTRUCCIONES)
        self.assertIn("INPC", titulo)

    def test_sin_seccion_la_tarjeta_lo_dice_y_no_inventa_pasos(self):
        md = self.carpeta / "INSTRUCCIONES.md"
        md.write_text("# Prueba\n\n## PIB\n\nArchivo: S1_S2_pib_trimestral*.iqy\nQué es: algo.\n",
                      encoding="utf-8")
        salida = io.StringIO()
        with contextlib.redirect_stdout(salida):
            encontro = consola.tarjeta_insumo("S3_vab_anual_ramas_corrientes.iqy", md,
                                              self.carpeta)
        self.assertFalse(encontro)
        self.assertIn("No hay instrucciones para este archivo", salida.getvalue())


if __name__ == "__main__":
    unittest.main()
