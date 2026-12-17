# -*- coding: utf-8 -*-
"""Pruebas de los PNG de la familia mensual (motores/graficas_series.py; paso 2 del plan del
2 nov 2026, EQUIPO EXCEL).

1. Con el libro de series de las seis industrias con resultados (escrito con
   motores/excel_series.py en una carpeta temporal, sin internet, con la familia mensual y el
   PIB trimestral juntos como en ejecutar_series.py), el Word encuentra los PNG con
   `imagen_series` de word/series.py. Una hoja "Sin datos" no se dibuja y se avisa, y solo se
   acepta si su motivo es legítimo (MOTIVOS_VALIDOS: S6 por la fórmula pendiente; S1, S2, S4 o
   S5 en industrias sin serie propia, sin código rector o no manufactureras, 9.42 y 9.49).
2. Calzado contra la maqueta VF, cada página con su fecha de corte. Las gráficas de la VF son
   imágenes sin etiquetas de valor: de ellas se transcribieron (y se comprobaron a la vista,
   2 nov 2026) las series de la leyenda, en su orden, y el primer mes del eje. Las cifras
   salen del TEXTO de cada página, que es el último punto de la gráfica (pp. 92 a 95) o su
   variación anual (pp. 5 y 76); la prueba comprueba con pdftotext que cada cifra está
   escrita en su página. Las diferencias conocidas se listan con su motivo: si aparece una
   nueva, o una conocida deja de serlo, la prueba falla.
   Diferencias de rótulo que no se prueban (aspecto): la VF llama "INPC" al "Índice general",
   "Calzado y otros tipos de calzado" al genérico "38 Calzado", "INPP" al "INPP con Petróleo y
   con Servicios", y escribe "33162" (p. 95) y "31621" (p. 94) por 3162.
3. Desde el 3 nov 2026 (acuerdo: s01 y s02 los escribe el EQUIPO WORD con revisión del EQUIPO
   EXCEL), también el PIB trimestral (p. 4, variación del 4T 2025 en el texto) y la
   participación en las manufacturas (p. 6, último punto: 0.3).
4. Desde el 8 dic 2026, s03_ranking.png, la tabla de la p. 7 (TablaDelRanking): Calzado con el
   total, los lugares 1 a 59, 3162 resaltada con 0.3 y «Resto de las ramas» 4.3, como la VF;
   el Word la encuentra; colores y tamaño de las constantes de graficas_series.py; Cemento con
   renglones de 0.15"; Química «Sin datos» sin PNG; y con hojas SINTÉTICAS, el aviso pasado el
   lugar 59 y que sin total en el pie no se dibuja.
5. Desde el 9 dic 2026, el libro de la parte 1 lleva también S7 y S8 (s07_puestos.png y
   s08_remuneraciones_anuales.png): el Word encuentra sus PNG o la hoja va «Sin datos» con un
   motivo legítimo (clase o clases que el SCNM no publica por rama, sin rector). Desde la misma
   fecha también S6 (motores/series_s6.py, s06_emim_remuneraciones.png): líneas mensuales de la
   rama y sus clases publicadas desde 2018/01, sin 31-33.

    python -m unittest pruebas.test_graficas_series
"""
import re
import shutil
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ / "motores"))
sys.path.insert(0, str(RAIZ))
import catalogo_industrias as catalogo  # noqa: E402
import excel_series as es  # noqa: E402
import graficas_series as gs  # noqa: E402
import series_mensuales as sm  # noqa: E402
import series_pib as sp  # noqa: E402
import series_scnm as ss  # noqa: E402
import series_s6 as s6  # noqa: E402
import ejecutar_series as ej  # noqa: E402
from openpyxl import load_workbook  # noqa: E402
from word.series import IMAGENES_SERIES, imagen_series  # noqa: E402

INDUSTRIAS = ("Automotriz", "Calzado", "Cemento", "Cerveza", "Chocolate", "TextilConfecc")
DIBUJA = {g[0] for g in gs.GRAFICAS}     # los PNG que dibuja hoy graficas_series.py
# Motivos por los que una hoja queda "Sin datos" de forma LEGÍTIMA: un rasgo de la industria (el
# INEGI no publica su código, no tiene código rector, no es manufacturera) o una decisión pendiente
# (la fórmula de la p. 91). Con ellos no se espera PNG; con cualquier otro motivo (falta un
# archivo, el IQY no trae una serie, hoja vacía) la prueba falla (Alejandro, 4 nov 2026).
# Desde el 9 dic 2026, también los de S7 y S8 (motores/series_scnm.py): clase o clases que el SCNM
# no publica por rama, y unidad que la consulta común no trae.
MOTIVOS_VALIDOS = re.compile(r"no publica el código|ningún código rector|no es manufacturera|"
                             r"la EMIM cubre solo la industria manufacturera|fórmula de la remuneración media|"
                             r"el SCNM publica los puestos de trabajo y las remuneraciones por rama|"
                             r"no trae la unidad|la EMIM no publica ninguno de los códigos pedidos")
PDF_VF = RAIZ / "prompts" / "referencias" / "MaquetaCalzado26_VF.pdf"

# PNG: (página, corte, primer mes del eje, cifra del texto, {serie de la leyenda: cifra}).
# Series en el orden de la leyenda de la VF; "general" = INPC o INPP general, "generico" =
# genérico del INPC. Cifra "variacion": variación anual del corte (pp. 5 y 76, cuya gráfica
# es de índices); "ultimo": último punto dibujado.
VF = {
    "s01_pib_trimestral.png": (4, "2025/04", "1993/01", "variacion", {"3162": -6.0}),
    "s02_participacion.png": (6, "2025/04", "1993/01", "ultimo", {"participacion": 0.3}),
    "s04_emim_volumen.png": (5, "2025/12", "2007/01", "variacion",
                             {"31-33": 4.3, "3162": -5.8, "316211": -10.3, "316213": 12.6}),
    "s05_emim_personal.png": (76, "2025/11", "2007/01", "variacion",
                              {"31-33": -2.5, "3162": -1.5, "316211": -2.5, "316213": 2.0}),
    "s09_inpc_variacion.png": (92, "2026/02", "2020/01", "ultimo", {"general": 4.0, "generico": 1.7}),
    "s09_inpc_indice.png": (93, "2026/02", "2020/01", "ultimo", {"general": 144.3, "generico": 125.5}),
    "s10_inpp_variacion.png": (94, "2026/02", "2020/01", "ultimo",
                               {"general": 1.1, "3162": 3.0, "316211": 3.3, "316219": 0.3}),
    "s10_inpp_indice.png": (95, "2026/02", "2020/01", "ultimo",
                            {"general": 133.6, "3162": 126.0, "316211": 126.3, "316219": 123.1}),
}
EMIM = ("la VF no coincide con la variación que publica hoy el tabulado de la EMIM (3162: 0.1 % "
        "en dic 2025, PLAN W-B); la VF usó otros datos o una versión anterior: tutora")
DIFERENCIAS_CONOCIDAS = {
    ("s04_emim_volumen.png", "31-33"): EMIM, ("s04_emim_volumen.png", "3162"): EMIM,
    ("s04_emim_volumen.png", "316211"): EMIM,
    ("s05_emim_personal.png", "31-33"): EMIM, ("s05_emim_personal.png", "3162"): EMIM,
    ("s05_emim_personal.png", "316211"): EMIM, ("s05_emim_personal.png", "316213"): EMIM,
    ("s09_inpc_indice.png", "generico"): ("la variación 1.7 coincide pero el índice no (125.7 contra "
                                          "125.5): la VF nombra otro genérico ('Calzado y otros tipos "
                                          "de calzado'); P-21, tutora"),
    ("s01_pib_trimestral.png", "3162"): ("revisión del INEGI: la VF tomó la primera estimación del 4T "
                                         "2025 (feb 2026); hoy el Banco publica el dato revisado, ya sin "
                                         "marca, y la variación da -6.2 en lugar de -6.0"),
    ("s10_inpp_variacion.png", "general"): "variante del INPP general (prompt 07, hallazgo del 22 oct)",
    ("s10_inpp_indice.png", "general"): "variante del INPP general (prompt 07, hallazgo del 22 oct)",
}


def clave_serie(png, nombre):
    """Clave de una serie de la leyenda para compararla con la VF."""
    plano = sm.sin_acentos(nombre)
    if plano.startswith(("indice general", "inpp con")):
        return "general"
    if png.startswith("s09"):
        return "generico"
    if png.startswith("s02"):
        return "participacion"
    return sm.codigo_de(nombre)


def texto_vf(pagina):
    """Texto de una página de la VF con pdftotext, o None si no está disponible."""
    exe = shutil.which("pdftotext") or next(
        (str(p) for p in (Path(r"C:\Program Files\Git\mingw64\bin\pdftotext.exe"),) if p.is_file()), None)
    if exe is None:
        return None
    salida = subprocess.run([exe, "-q", "-raw", "-enc", "UTF-8", "-f", str(pagina), "-l", str(pagina),
                             str(PDF_VF), "-"], capture_output=True, check=True)
    return " ".join(salida.stdout.decode("utf-8").split())


class GraficasDeSeries(unittest.TestCase):

    @classmethod
    def setUpClass(cls):
        cls.tmp = Path(tempfile.mkdtemp(prefix="graficas_series_"))
        cls.corridas = {}
        for carpeta in INDUSTRIAS:
            clave = catalogo.ALIASES.get(carpeta.lower(), carpeta.lower())
            # Desde el 9 dic 2026 también S7 y S8 (series_scnm.series_puestos_remuneraciones), como en
            # ejecutar_series.py; S3 tiene su propia clase de pruebas (TablaDelRanking).
            resultado = ej.juntar([sm.series_mensuales(clave, solo_copias=True),
                                   sp.series_pib(clave, solo_copias=True),
                                   ss.series_puestos_remuneraciones(clave, solo_copias=True),
                                   s6.series_s6(clave, solo_copias=True)],
                                  ["motores/series_mensuales.py", "motores/series_pib.py", "motores/series_scnm.py",
                                   "motores/series_s6.py"])
            ruta = es.escribir(resultado, cls.tmp / carpeta / "Series" / es.nombre_archivo(carpeta.lower()))
            cls.corridas[carpeta] = (ruta, gs.generar_graficas_series(ruta))
        ruta = cls.corridas["Calzado"][0]
        cortes = {png: corte for png, (_p, corte, *_r) in VF.items()}
        cls.vf = gs.generar_graficas_series(ruta, cls.tmp / "vf_corte", cortes=cortes)

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.tmp, ignore_errors=True)

    def test_el_word_encuentra_los_png(self):
        for carpeta in INDUSTRIAS:
            with self.subTest(industria=carpeta):
                ruta, (generados, avisos, _d) = self.corridas[carpeta]
                for clave, png in IMAGENES_SERIES.items():
                    if png not in DIBUJA:     # s03 es una tabla y se prueba en TablaDelRanking
                        continue
                    encontrado = imagen_series(ruta.parent, clave)
                    sin_datos = [a for a in avisos if a.startswith(png) and "Sin datos" in a]
                    if sin_datos:
                        self.assertRegex(sin_datos[0], MOTIVOS_VALIDOS, f"{png}: hoja sin datos con un motivo no válido")
                        self.assertIsNone(encontrado)
                    else:
                        self.assertIsNotNone(encontrado, png)
                        self.assertIn(png, generados)

    def test_marca_y_unidad_no_son_series(self):
        for carpeta in INDUSTRIAS:
            _ruta, (_g, _a, datos) = self.corridas[carpeta]
            for png, d in datos.items():
                with self.subTest(industria=carpeta, png=png):
                    self.assertFalse({"Marca", "Unidad", "Periodo"} & set(d["series"]))
                    self.assertFalse([s for s in d["series"] if s.startswith("Variación")])

    def test_hoja_sin_datos_no_se_dibuja(self):
        resultado = sm.series_mensuales("calzado", solo_copias=True)
        resultado["hojas"][sm.HOJA_S9] = {"tabla": None, "fuente": None, "motivo": "prueba sintética"}
        ruta = es.escribir(resultado, self.tmp / "sin_s9" / "Series" / es.nombre_archivo("calzado"))
        generados, avisos, _d = gs.generar_graficas_series(ruta)
        self.assertNotIn("s09_inpc_variacion.png", generados)
        self.assertNotIn("s09_inpc_indice.png", generados)
        self.assertTrue([a for a in avisos if "s09_inpc_indice.png" in a and "prueba sintética" in a])
        self.assertIn("s10_inpp_indice.png", generados)

    def test_calzado_contra_la_vf_al_corte(self):
        generados, _avisos, datos = self.vf
        diferencias = {}
        wb = load_workbook(self.corridas["Calzado"][0], data_only=True)
        for png, (pagina, corte, primero, tipo, esperadas) in VF.items():
            with self.subTest(png=png, pagina=pagina):
                self.assertIn(png, generados)
                d = datos[png]
                claves = [clave_serie(png, n) for n in d["series"]]
                self.assertEqual(claves, list(esperadas))             # leyenda y su orden
                self.assertEqual((d["primer"], d["ultimo"]), (primero, corte))
                texto = texto_vf(pagina)
                if tipo == "variacion":
                    periodos, series = gs.leer_hoja(wb[d["hoja"]], "series")
                    programa = {clave_serie(png, n): sm.variacion_anual(dict(zip(periodos, v)), corte)[0]
                                for n, v in series}
                else:
                    programa = {clave_serie(png, n): sm.redondear(v) for n, v in d["ultimos"].items()}
                for clave, vf in esperadas.items():
                    if texto is not None:                       # la cifra está escrita en su página
                        self.assertRegex(texto, rf"(?<![\d.]){re.escape(f'{abs(vf):.1f}')}(?!\d)",
                                         f"p. {pagina}: no aparece {vf}")
                    if programa[clave] != vf:
                        diferencias[(png, clave)] = (vf, programa[clave])
        self.assertEqual(set(diferencias), set(DIFERENCIAS_CONOCIDAS),
                         f"diferencias contra la VF distintas de las conocidas: {diferencias}")


def colores_png(ruta):
    """Colores (r, g, b) exactos de un PNG, como conjunto."""
    import matplotlib.image as mpimg
    pixeles = (mpimg.imread(ruta)[:, :, :3] * 255).round().astype(int).reshape(-1, 3)
    return {tuple(p) for p in pixeles.tolist()}, mpimg.imread(ruta).shape


def hex_rgb(color):
    return tuple(int(color[i:i + 2], 16) for i in (1, 3, 5))


class TablaDelRanking(unittest.TestCase):
    """s03_ranking.png (8 dic 2026): la tabla de la p. 7 leída de la hoja S3_Ranking_ramas que
    escribe motores/series_scnm.py con la copia CSV del 26 oct (sin internet)."""

    @classmethod
    def setUpClass(cls):
        cls.tmp = Path(tempfile.mkdtemp(prefix="tabla_ranking_"))
        cls.corridas = {}
        for clave in ("calzado", "cemento", "quimica"):
            r = dict(ss.series_scnm(clave, solo_copias=True), clases=[], familias=["motores/series_scnm.py"])
            ruta = es.escribir(r, cls.tmp / clave / "Series" / es.nombre_archivo(clave))
            cls.corridas[clave] = (ruta, gs.generar_graficas_series(ruta))

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.tmp, ignore_errors=True)

    def test_calzado_como_la_vf(self):
        ruta, (generados, avisos, datos) = self.corridas["calzado"]
        self.assertIn(gs.PNG_RANKING, generados)
        self.assertEqual([a for a in avisos if gs.PNG_RANKING in a], [])
        d = datos[gs.PNG_RANKING]
        self.assertEqual(d["total"], ("31-33 - Industrias manufactureras", 100))
        self.assertEqual([x[0] for x in d["renglones"]], list(range(1, 60)))
        self.assertEqual(d["renglones"][-1], (59, "3162 - Fabricación de calzado", 0.3, True))
        self.assertFalse(any(x[3] for x in d["renglones"][:-1]), "solo la industria va resaltada")
        self.assertEqual(d["resto"], (ss.RESTO, 4.3))
        self.assertIn("3327 - Maquinado de piezas y fabricación de tornillos", d["series"])

    def test_el_word_la_encuentra(self):
        # La misma condición con la que word/series.py quita el [PENDIENTE] de la p. 7.
        ruta, _ = self.corridas["calzado"]
        self.assertEqual(IMAGENES_SERIES["s03"], gs.PNG_RANKING)
        self.assertIsNotNone(imagen_series(ruta.parent, "s03"))

    def test_colores_y_tamano(self):
        ruta, _ = self.corridas["calzado"]
        colores, forma = colores_png(ruta.parent / "graficas" / gs.PNG_RANKING)
        self.assertIn(hex_rgb(gs.COLOR_INDUSTRIA_TABLA), colores)
        self.assertIn(hex_rgb(gs.COLOR_ENCABEZADO_TABLA), colores)
        self.assertEqual(forma[1], round(gs.ANCHO_TABLA * gs.DPI))
        self.assertLessEqual(forma[0], round(gs.ALTO_MAXIMO_TABLA * gs.DPI))

    def test_tabla_corta_con_renglones_de_015(self):
        _r, (_g, _a, datos) = self.corridas["cemento"]
        d = datos[gs.PNG_RANKING]
        self.assertEqual((d["lugar"], d["renglones"][-1][2], d["resto"]), (15, 1.7, (ss.RESTO, 40.5)))
        self.assertEqual(d["alto_renglon"], gs.ALTO_RENGLON_TABLA)

    def test_hoja_sin_datos_no_se_dibuja(self):
        ruta, (generados, avisos, _d) = self.corridas["quimica"]
        self.assertNotIn(gs.PNG_RANKING, generados)
        self.assertTrue([a for a in avisos if a.startswith(gs.PNG_RANKING) and "Sin datos" in a])
        self.assertIsNone(imagen_series(ruta.parent, "s03"))

    def _hoja_sintetica(self, lugar, pie=True):
        """Libro SINTÉTICO con la forma de la hoja S3: 86 ramas inventadas, la industria en `lugar`."""
        from openpyxl import Workbook
        wb = Workbook()
        ws = wb.active
        ws.title = ss.HOJA_S3
        ws.append(["Lugar", "Código", "Rama", "PIB 2024 (x)", "Participación %", "Industria"])
        for k in range(1, 87):
            ws.append([k, f"3{k:03d}", f"Rama sintética {k}", 1.0, 1.2, "Sí" if k == lugar else ""])
        ws.append([])
        if pie:
            ws.append(["", "31-33", "Industrias manufactureras", 86.0, 100.0, ""])
            ws.append(["", "", ss.RESTO, 6.0, 7.0, ""])
        ws.append([])
        ws.append(["Nota sintética"])
        ruta = self.tmp / f"sintetico_{lugar}_{pie}" / "Series_Sintetico.xlsx"
        ruta.parent.mkdir(parents=True)
        wb.save(ruta)
        return ruta

    def test_lugar_alto_con_aviso_y_cabe_en_la_pagina(self):
        generados, avisos, datos = gs.generar_graficas_series(self._hoja_sintetica(80))
        self.assertIn(gs.PNG_RANKING, generados)
        self.assertTrue([a for a in avisos if "lugar 80" in a and str(gs.LUGAR_MAXIMO_VF) in a])
        self.assertEqual(len(datos[gs.PNG_RANKING]["renglones"]), 80)
        self.assertLessEqual(datos[gs.PNG_RANKING]["alto"], gs.ALTO_MAXIMO_TABLA + 1e-9)

    def test_sin_total_en_el_pie_no_se_dibuja(self):
        generados, avisos, _d = gs.generar_graficas_series(self._hoja_sintetica(10, pie=False))
        self.assertNotIn(gs.PNG_RANKING, generados)
        self.assertTrue([a for a in avisos if "no trae en su pie el total" in a])


class GraficaDeLaSuma(unittest.TestCase):
    """Notas de alcance (15 dic 2026, regla B): si la hoja trae la columna «Suma de …», la gráfica
    de la serie es la de la suma; las series sumadas quedan en la hoja como respaldo."""

    def test_solo_la_columna_de_la_suma(self):
        from openpyxl import Workbook
        ws = Workbook().active
        ws.append(["Periodo", "Marca", "3361 - Autos", "3362 - Carrocerías",
                   f"{sp.PREFIJO_SUMA}las ramas 3361 y 3362", "Unidad"])
        ws.append(["2026/01", None, 1.0, 2.0, 3.0, "sintética"])       # cifras SINTÉTICAS
        periodos, series = gs.leer_hoja(ws, "series")
        self.assertEqual(periodos, ["2026/01"])
        self.assertEqual(series, [(f"{sp.PREFIJO_SUMA}las ramas 3361 y 3362", [3.0])])

    def test_sin_suma_todas_las_series(self):
        from openpyxl import Workbook
        ws = Workbook().active
        ws.append(["Periodo", "Marca", "3162 - Calzado", "Unidad"])
        ws.append(["2026/01", None, 1.0, "sintética"])
        self.assertEqual(gs.leer_hoja(ws, "series")[1], [("3162 - Calzado", [1.0])])


if __name__ == "__main__":
    unittest.main()
