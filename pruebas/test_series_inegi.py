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

    def test_s7_y_s8_tienen_su_seccion_de_instrucciones(self):
        for nombre, texto in (("S7_puestos_dependientes_y_no_dependientes.iqy", "S7"),
                              ("S8_remuneracion_media_anual.iqy", "S8")):
            titulo, lineas = consola.instrucciones_insumo(nombre, INSTRUCCIONES)
            self.assertIn(texto, titulo)
            self.assertTrue(lineas)


class ColumnasRepetidas(unittest.TestCase):
    """Regla de quitar_repetidas (decisión del 9 dic 2026): repetida = mismo encabezado completo
    (la ruta entera) y mismos valores; una columna sin ningún número nunca cuenta como repetida.
    Tablas SINTÉTICAS con la forma de leer_tabla, cifras inventadas; la última prueba solo LEE la
    copia real de S7 de datos/series/comunes/."""

    DEP = "Insumos > Puestos de trabajo ocupados remunerados, dependientes de la razón social"
    NOD = "Insumos > Puestos de trabajo no dependientes de la razón social"

    def tabla(self, columnas):
        """columnas = [(ruta, último tramo, [valores])]."""
        encab = ["Periodos", "Marca", "Área geográfica"]
        series = []
        for k, (ruta, tramo, _v) in enumerate(columnas):
            encab.append(f"{ruta} > {tramo} (Número de unidades) Anual /a")
            info = series_inegi.describir_encabezado(encab[-1])
            info["columna"] = 3 + k
            series.append(info)
        anios = [str(2020 + i) for i in range(len(columnas[0][2]))]
        filas = [[a, "", "00 Nacional"] + [c[2][i] for c in columnas] for i, a in enumerate(anios)]
        return {"encabezados": encab, "series": series, "filas": filas, "notas": [], "avisos": []}

    def test_dependientes_y_no_dependientes_todo_nd_se_conservan(self):
        t = self.tabla([(self.DEP, "4842 Autotransporte especializado", ["ND", "ND"]),
                        (self.NOD, "4842 Autotransporte especializado", ["ND", "ND"])])
        r = series_inegi.quitar_repetidas(t, 2)
        self.assertEqual(len(r["series"]), 2)
        self.assertEqual(r["columnas_quitadas"], [])
        self.assertFalse(any(a.startswith("Quedan ") for a in r["avisos"]))

    def test_mismo_ultimo_tramo_y_valores_con_otra_ruta_se_conservan(self):
        t = self.tabla([(self.DEP, "3162 Calzado", ["10", "20"]), (self.NOD, "3162 Calzado", ["10", "20"])])
        self.assertEqual(len(series_inegi.quitar_repetidas(t, 2)["series"]), 2)

    def test_rama_igual_a_su_subsector_se_conserva(self):
        t = self.tabla([(self.NOD, "Total subsector 315", ["2168"]), (self.NOD, "3152 Confección", ["2168"])])
        self.assertEqual(len(series_inegi.quitar_repetidas(t, 2)["series"]), 2)

    def test_misma_ruta_y_mismos_valores_se_quita(self):
        t = self.tabla([(self.DEP, "3162 Calzado", ["10", "20"]), (self.DEP, "3162 Calzado", ["10", "20"])])
        r = series_inegi.quitar_repetidas(t, 1)
        self.assertEqual(len(r["series"]), 1)
        self.assertEqual(len(r["columnas_quitadas"]), 1)

    def test_misma_ruta_con_valores_distintos_se_conserva(self):
        t = self.tabla([(self.DEP, "3162 Calzado", ["10", "20"]), (self.DEP, "3162 Calzado", ["10", "21"])])
        self.assertEqual(len(series_inegi.quitar_repetidas(t, 2)["series"]), 2)

    def test_copia_real_de_s7_conserva_las_106_series(self):
        # La misma copia que usa el programa: la de fecha más reciente en el nombre. Con
        # glob() el orden depende del sistema y podía tocar la del 9 dic (100 series).
        iqy = RAIZ / "datos" / "series" / "comunes" / "S7_puestos_dependientes_y_no_dependientes.iqy"
        copia, _fecha = series_inegi.ultima_copia(iqy)
        if copia is None:
            self.skipTest("no está la copia de S7 en datos/series/comunes/")
        r = series_inegi.quitar_repetidas(series_inegi.leer_copia(copia), 106)
        # 106 = 100 del 9 dic + «Total subsector» 484, 492 y 722 en dependientes y no
        # dependientes (15 dic 2026; claves 785530, 785557, 785689, 785899, 785926, 786058).
        self.assertEqual(len(r["series"]), 106)
        self.assertEqual(r["columnas_quitadas"], [])
        for sub in ("484", "492", "722"):
            for concepto in ("ocupados remunerados", "no dependientes"):
                self.assertEqual(sum(1 for s in r["series"] if s["nombre"] == f"Total subsector {sub}"
                                     and concepto in s["encabezado"]), 1, (sub, concepto))

        def valor(tramo_concepto, nombre, anio):
            s = next(s for s in r["series"] if s["nombre"] == nombre and tramo_concepto in s["encabezado"])
            return next(f[s["columna"]] for f in r["filas"] if f[0] == anio)
        # Los dos casos del 9 dic 2026: valores iguales, series distintas, las dos se quedan.
        self.assertEqual(float(valor("no dependientes", "3152 Confección de prendas de vestir", "2025")),
                         float(valor("no dependientes", "Total subsector 315", "2025")))
        self.assertEqual(float(valor("ocupados remunerados", "2389 Otros trabajos especializados para la "
                                     "construcción", "2025")),
                         float(valor("ocupados remunerados", "Total subsector 238", "2025")))


if __name__ == "__main__":
    unittest.main()
