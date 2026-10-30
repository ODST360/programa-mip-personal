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
archivos; la última prueba solo LEE las copias CSV reales de datos/series/calzado/.

Uso, desde la raíz del repositorio (cmd de Windows):
    python -m unittest pruebas.test_series_inegi
    python pruebas\\test_series_inegi.py
"""
import csv
from pathlib import Path
import re
import sys
import unittest

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ / "motores"))
import series_inegi  # noqa: E402  (núcleo del EQUIPO EXCEL)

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


if __name__ == "__main__":
    unittest.main()
