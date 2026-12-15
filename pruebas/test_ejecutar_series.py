# -*- coding: utf-8 -*-
"""Pruebas de ejecutar_series.py, el paso 1b (familia mensual desde el 2 nov 2026 y PIB
trimestral S1 y S2; EQUIPO EXCEL). Sin internet y en carpetas temporales del sistema: no escriben en datos/ ni en
resultados/.

Comprueban: qué industrias ofrece el menú (también las que no tienen Censos), que se detiene si en datos/series/comunes/ hay dos
archivos para el mismo dato (issue #88), que cada corrida con --actualizar tiene su propia
carpeta de copias y nunca reutiliza una, cómo se juntan las familias, y una industria de punta
a punta (Calzado con las copias de datos/series/comunes/): libro, PNG, la hoja Validacion con
el archivo y la fecha de cada hoja, y que datos/ no cambia.

    python -m unittest pruebas.test_ejecutar_series
"""
import io
import shutil
import sys
import tempfile
import unittest
from contextlib import redirect_stdout
from datetime import datetime
from pathlib import Path
from unittest import mock

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ))
import ejecutar_series as ejs  # noqa: E402
from openpyxl import load_workbook  # noqa: E402


def hoja(tabla):
    return {"tabla": tabla, "fuente": None, "motivo": "" if tabla else "motivo de prueba"}


def resultado_sintetico(hojas, rotulo, aviso):
    """Diccionario con la forma de series_mensuales.series_mensuales (contenido inventado)."""
    return {"industria": "prueba", "nombre_editorial": "la industria de prueba", "codigo_industria": "9999",
            "clases": [], "hojas": hojas, "oraciones": [{"rotulo": rotulo}], "validacion": [{"hoja": rotulo}],
            "avisos": [aviso], "archivos_faltantes": []}


class EjecutarSeries(unittest.TestCase):

    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp(prefix="ejecutar_series_"))

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_industrias_con_resultados_del_paso_1(self):
        for nombre in ("Calzado", "Cerveza", "Desconocida"):
            (self.tmp / nombre / "Indicadores_CE").mkdir(parents=True)
        (self.tmp / "Construccion" / "MIP").mkdir(parents=True)          # sin Censos: entra (14 dic 2026)
        (self.tmp / "Vacia").mkdir()                                       # sin resultados del paso 1
        solo_mip = self.tmp / "MIP_por_industria"
        for nombre in ("quimica", "calzado", "sin_excel"):                # opción 2 de ejecutar.py
            (solo_mip / nombre).mkdir(parents=True)
        (solo_mip / "quimica" / "MIP_quimica_Resultados.xlsx").write_text("prueba")
        (solo_mip / "calzado" / "MIP_calzado_Resultados.xlsx").write_text("prueba")
        pares, sin_clave = ejs.industrias(self.tmp)
        self.assertEqual([c.relative_to(self.tmp).as_posix() for c, _k in pares],
                         ["Calzado", "Cerveza", "Construccion", "MIP_por_industria/quimica"])
        self.assertEqual([k for _c, k in pares], ["calzado", "cerveza", "construccion", "quimica"])
        self.assertEqual(sin_clave, ["Desconocida"])                       # calzado repetida: se queda la de Censos

    def test_se_detiene_con_dos_archivos_para_el_mismo_dato(self):
        for nombre in ("S9_inpc_general_y_genericos_industrias.iqy", "S9_inpc_general_2026.iqy",
                       "S9_inpc_general_y_genericos_industrias_2026-11-01.csv", "S10_inpp_general.iqy"):
            (self.tmp / nombre).write_text("prueba")
        self.assertEqual(ejs.archivos_repetidos(self.tmp),
                         {"S9_inpc_*.iqy": ["S9_inpc_general_2026.iqy",
                                            "S9_inpc_general_y_genericos_industrias.iqy"]})
        with mock.patch.object(ejs, "archivos_repetidos", return_value={"S9_inpc_*.iqy": ["a", "b"]}), \
                mock.patch.object(ejs, "industrias", return_value=([(self.tmp, "calzado")], [])), \
                redirect_stdout(io.StringIO()) as salida:
            self.assertEqual(ejs.main([]), 1)
        self.assertIn("#88", salida.getvalue())

    def test_las_copias_de_cada_corrida_van_a_una_carpeta_nueva(self):
        momento = datetime(2026, 11, 2, 18, 30, 5)
        primera = ejs.carpeta_descargas(momento, self.tmp)
        self.assertEqual(primera.name, "2026-11-02_183005")
        primera.mkdir(parents=True)
        segunda = ejs.carpeta_descargas(momento, self.tmp)
        self.assertEqual(segunda.name, "2026-11-02_183005_2")
        self.assertNotIn("datos", primera.parts)

    def test_juntar_familias(self):
        a = resultado_sintetico({"S4_EMIM_volumen": hoja({"x": 1}), "S6_EMIM_remuneraciones": hoja(None)},
                                "rótulo A", "aviso A")
        b = resultado_sintetico({"S1_PIB_trimestral": hoja({"y": 2}), "S4_EMIM_volumen": hoja({"z": 3})},
                                "rótulo B", "aviso B")
        junto = ejs.juntar([a, b], ["motores/a.py", "motores/b.py"])
        self.assertEqual(list(junto["hojas"]), ["S4_EMIM_volumen", "S6_EMIM_remuneraciones", "S1_PIB_trimestral"])
        self.assertEqual(junto["hojas"]["S4_EMIM_volumen"]["tabla"], {"x": 1})    # se queda la primera
        self.assertEqual([o["rotulo"] for o in junto["oraciones"]], ["rótulo A", "rótulo B"])
        self.assertEqual(len(junto["validacion"]), 2)
        self.assertEqual(junto["familias"], ["motores/a.py", "motores/b.py"])
        self.assertTrue([x for x in junto["avisos"] if "dos familias" in x])
        self.assertEqual(a["oraciones"], [{"rotulo": "rótulo A"}])               # no cambia la original

    def test_calzado_de_punta_a_punta_sin_tocar_datos(self):
        comunes = ejs.sm.COMUNES
        antes = sorted((p.name, p.stat().st_mtime) for p in comunes.iterdir())
        carpeta = self.tmp / "Calzado"
        (carpeta / "Indicadores_CE").mkdir(parents=True)
        with redirect_stdout(io.StringIO()):
            estado, texto, faltan = ejs.procesar(carpeta, "calzado", None, True)
        self.assertEqual(sorted((p.name, p.stat().st_mtime) for p in comunes.iterdir()), antes)
        self.assertEqual(estado, "aviso")                       # avisos de los tabulados y del INPC
        self.assertNotIn("Sin datos", texto)                    # S6 con datos desde el 9 dic 2026
        self.assertIn("10 hojas con datos", texto)             # S4, S5, S6, S9, S10, S1, S2, S3, S7 y S8
        self.assertIn("S6_EMIM_remuneraciones", texto)          # motores/series_s6.py
        self.assertIn("S1_PIB_trimestral", texto)
        self.assertIn("S2_PIB_manufacturas", texto)
        self.assertIn("S3_Ranking_ramas", texto)                # 30 nov 2026, motores/series_scnm.py
        self.assertIn("S7_Puestos", texto)                      # 9 dic 2026, motores/series_scnm.py
        self.assertIn("S8_Remuneraciones_anuales", texto)
        self.assertEqual(faltan, [])
        ruta = carpeta / "Series" / "Series_calzado_Resultados.xlsx"
        self.assertTrue(ruta.is_file())
        pngs = sorted(p.name for p in (carpeta / "Series" / "graficas").glob("s*.png"))
        self.assertEqual(len(pngs), 12)           # s01 a s10 (con s06 desde el 9 dic 2026) y s03
        self.assertIn("s01_pib_trimestral.png", pngs)
        self.assertIn("s02_participacion.png", pngs)
        self.assertIn("s03_ranking.png", pngs)
        self.assertIn("s07_puestos.png", pngs)                 # 9 dic 2026
        self.assertIn("s08_remuneraciones_anuales.png", pngs)
        self.assertIn("s06_emim_remuneraciones.png", pngs)     # 9 dic 2026, motores/series_s6.py
        filas = [f for f in load_workbook(ruta, data_only=True)["Validacion"].iter_rows(values_only=True)]
        encabezado = next(f for f in filas if f and f[0] == "Hoja")
        j_copia, j_fecha = encabezado.index("Copia CSV usada"), encabezado.index("Fecha de los datos")
        por_hoja = {}                     # el primer renglón de cada hoja: la tabla de arriba
        for f in filas:
            if f and f[0] in ("S9_INPC", "S10_INPP", "S4_EMIM_volumen", "S1_PIB_trimestral",
                              "S2_PIB_manufacturas", "S3_Ranking_ramas"):
                por_hoja.setdefault(f[0], f)
        for nombre in ("S9_INPC", "S10_INPP", "S1_PIB_trimestral", "S2_PIB_manufacturas", "S3_Ranking_ramas"):
            self.assertTrue(str(por_hoja[nombre][j_copia]).endswith(".csv"), nombre)
            self.assertRegex(str(por_hoja[nombre][j_fecha]), r"^\d{4}-\d{2}-\d{2}$")
        self.assertTrue(por_hoja["S4_EMIM_volumen"][j_fecha])


if __name__ == "__main__":
    unittest.main()
