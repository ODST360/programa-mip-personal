# -*- coding: utf-8 -*-
"""Pruebas (unittest) de menu.py, el menú de doble clic (Programa_MIP .bat y .command).

Comprueban lo que el menú muestra y decide sin correr ningún programa de verdad: la fecha de la
última corrida de cada paso (fecha de los archivos de resultados/), el paso sugerido, el conteo
de [PENDIENTE] de los Word y la regla de «Todo en orden» (se detiene si un paso falla). Todo con
carpetas y Word SINTÉTICOS en una carpeta temporal; no toca resultados/ ni datos/.

    python3 -m unittest pruebas.test_menu
"""
import io
import os
import sys
import tempfile
import time
import unittest
from contextlib import redirect_stdout
from pathlib import Path
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import menu  # noqa: E402
from docx import Document  # noqa: E402


def archivo(ruta, segundos_atras):
    """Crea un archivo vacío con fecha de modificación `segundos_atras` antes de ahora."""
    ruta.parent.mkdir(parents=True, exist_ok=True)
    ruta.write_bytes(b"")
    t = time.time() - segundos_atras
    os.utime(ruta, (t, t))
    return ruta


class ConResultadosTemporales(unittest.TestCase):
    """Apunta menu.RESULTADOS y menu.CARPETA_WORD a una carpeta temporal."""

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.res = Path(self.tmp.name) / "resultados"
        self.res.mkdir()
        self.parches = [mock.patch.object(menu, "RESULTADOS", self.res),
                        mock.patch.object(menu, "CARPETA_WORD", self.res / "Reportes_Word")]
        for p in self.parches:
            p.start()

    def tearDown(self):
        for p in self.parches:
            p.stop()
        self.tmp.cleanup()


class FechasYSugerido(ConResultadosTemporales):

    def test_sin_resultados_sugiere_el_paso_1(self):
        textos = menu.estados()
        self.assertIn("sugerido", textos["1"])
        self.assertIn("sin correr", textos["2"])

    def test_ultima_fecha_toma_el_archivo_mas_nuevo_y_cuenta(self):
        archivo(self.res / "Calzado" / "MIP" / "MIP_calzado.xlsx", 3600)
        nuevo = archivo(self.res / "Hule" / "Indicadores_CE" / "01_hule.xlsx", 60)
        marca, n = menu.ultima_fecha(menu.PASOS[0])
        self.assertEqual(n, 2)
        self.assertAlmostEqual(marca, nuevo.stat().st_mtime, places=3)

    def test_ignora_temporales_de_office(self):
        archivo(self.res / "Reportes_Word" / "~$calzado.docx", 10)
        self.assertEqual(menu.ultima_fecha(menu.PASOS[2]), (None, 0))

    def test_excel_mas_nuevo_que_el_word_sugiere_el_paso_2(self):
        archivo(self.res / "Reportes_Word" / "calzado.docx", 7200)
        archivo(self.res / "Calzado" / "MIP" / "MIP_calzado.xlsx", 60)
        textos = menu.estados()
        self.assertIn("sugerido", textos["2"])
        self.assertIn("más nuevo", textos["2"])

    def test_word_al_dia_no_sugiere_nada(self):
        archivo(self.res / "Calzado" / "MIP" / "MIP_calzado.xlsx", 7200)
        archivo(self.res / "Reportes_Word" / "calzado.docx", 60)
        textos = menu.estados()
        self.assertFalse([k for k, t in textos.items() if "sugerido" in t])

    def test_fecha_corta_en_espanol(self):
        from datetime import datetime
        marca = datetime(2026, 12, 17, 9, 5).timestamp()
        self.assertEqual(menu.fecha_corta(marca), "17 dic 09:05")


class PendientesDeLosWord(ConResultadosTemporales):

    def word(self, nombre, parrafos, celda=None):
        doc = Document()
        for p in parrafos:
            doc.add_paragraph(p)
        if celda is not None:
            doc.add_table(rows=1, cols=1).rows[0].cells[0].text = celda
        ruta = self.res / "Reportes_Word" / nombre
        ruta.parent.mkdir(parents=True, exist_ok=True)
        doc.save(str(ruta))
        return ruta

    def test_cuenta_parrafos_y_celdas_sin_repetir(self):
        ruta = self.word("hule_MIP2018.docx",
                         ["Texto normal.", "[PENDIENTE: organismo de prueba]", "[PENDIENTE: organismo de prueba]"],
                         celda="Precios\n[PENDIENTE: genérico de prueba]")
        pend = menu.leer_pendientes(ruta)
        self.assertEqual(len(pend), 2)                 # el repetido cuenta una vez
        self.assertTrue(all("[PENDIENTE" in t for t in pend))
        self.assertFalse([t for t in pend if "\n" in t])

    def test_word_sin_pendientes(self):
        ruta = self.word("calzado_MIP2018.docx", ["Todo bien."])
        self.assertEqual(menu.leer_pendientes(ruta), [])

    def test_lista_omite_vista_previa_y_temporales(self):
        self.word("calzado_MIP2018.docx", ["Todo bien."])
        self.word("VISTA_PREVIA_Calzado.docx", ["[PENDIENTE: no debe contarse]"])
        salida = io.StringIO()
        with redirect_stdout(salida), mock.patch.object(menu.c, "pregunta", return_value=""):
            menu.ver_pendientes()
        texto = salida.getvalue()
        self.assertIn("Calzado", texto)
        self.assertNotIn("Vista", texto)
        self.assertIn("sin pendientes", texto)


class TodoEnOrden(unittest.TestCase):

    def test_se_detiene_en_el_primer_error(self):
        corridos = []

        def correr(paso):
            corridos.append(paso["clave"])
            return paso["clave"] != "1b"              # el paso 1b falla
        with mock.patch.object(menu, "correr", side_effect=correr), redirect_stdout(io.StringIO()):
            menu.correr_todo()
        self.assertEqual(corridos, ["1", "1b"])        # el Word no se arma con datos a medias

    def test_sin_errores_corre_los_tres(self):
        with mock.patch.object(menu, "correr", return_value=True) as m, redirect_stdout(io.StringIO()):
            menu.correr_todo()
        self.assertEqual([c.args[0]["clave"] for c in m.call_args_list], ["1", "1b", "2"])

    def test_correr_usa_el_mismo_python_y_la_carpeta_del_programa(self):
        r = mock.Mock(returncode=0)
        with mock.patch.object(menu, "DETALLE", True), \
                mock.patch.object(menu.subprocess, "run", return_value=r) as m, redirect_stdout(io.StringIO()):
            ok = menu.correr(menu.PASOS[2])
        self.assertTrue(ok)
        orden = m.call_args.args[0]
        self.assertEqual(orden[0], sys.executable)
        self.assertTrue(orden[1].endswith("reporte_mip.py"))
        self.assertEqual(m.call_args.kwargs["cwd"], str(menu.RAIZ))

    def test_codigo_distinto_de_cero_es_error(self):
        with mock.patch.object(menu, "DETALLE", True), \
                mock.patch.object(menu.subprocess, "run", return_value=mock.Mock(returncode=1)), \
                redirect_stdout(io.StringIO()) as salida:
            self.assertFalse(menu.correr(menu.PASOS[0]))
        self.assertIn("terminó con error", salida.getvalue())


class ProcesoFalso:
    """Sustituto de subprocess.Popen: entrega las líneas dadas y un código de salida."""

    def __init__(self, lineas, codigo=0):
        self.stdout = iter(l + "\n" for l in lineas)
        self.codigo = codigo
        self.argumentos = None

    def __call__(self, *args, **kwargs):
        self.argumentos = (args, kwargs)
        return self

    def wait(self):
        return self.codigo

    def terminate(self):
        pass


class CorridaResumida(ConResultadosTemporales):
    """Modo resumido (18 dic 2026): avance en una línea, resumen del programa y registro completo."""

    SALIDA = ["texto de arranque", "░░ 0/2  Industria 1 de 2: Calzado", "   ▸ muchas líneas", "aviso A", "aviso B",
              "── RESUMEN DE LA CORRIDA (2 industrias) ──", "  ✔ Calzado  todo bien", "  ✔ Cemento  todo bien", "",
              "  ✔ Todo generado sin errores ni avisos.", ""]

    def correr(self, proceso, color=False):
        with mock.patch.object(menu, "REGISTROS", self.res / "Registros"), \
                mock.patch.object(menu.c, "COLOR", color), redirect_stdout(io.StringIO()) as salida:
            ok = menu.correr_resumido(menu.PASOS[0], popen=proceso)
        return ok, salida.getvalue()

    def test_muestra_solo_el_resumen_y_guarda_todo(self):
        proceso = ProcesoFalso(self.SALIDA)
        ok, texto = self.correr(proceso)
        self.assertTrue(ok)
        self.assertIn("RESUMEN DE LA CORRIDA", texto)
        self.assertIn("Todo generado sin errores", texto)
        self.assertNotIn("muchas líneas", texto)            # el detalle no va a la pantalla
        self.assertNotIn("aviso A", texto)
        registros = list((self.res / "Registros").glob("paso1_*.txt"))
        self.assertEqual(len(registros), 1)
        guardado = registros[0].read_text(encoding="utf-8")
        self.assertIn("muchas líneas", guardado)             # pero sí queda en el registro
        self.assertIn("aviso B", guardado)

    def test_corre_sin_teclado_con_el_mismo_python(self):
        proceso = ProcesoFalso(self.SALIDA)
        self.correr(proceso)
        args, kwargs = proceso.argumentos
        self.assertEqual(args[0][0], sys.executable)
        self.assertTrue(args[0][1].endswith("ejecutar.py"))
        self.assertEqual(kwargs["stdin"], menu.subprocess.DEVNULL)    # toma las opciones recomendadas
        self.assertEqual(kwargs["cwd"], str(menu.RAIZ))
        self.assertEqual(kwargs["env"]["NO_COLOR"], "1")

    def test_error_se_dice_y_devuelve_falso(self):
        ok, texto = self.correr(ProcesoFalso(["algo salió mal", "Traceback: detalle"], codigo=1))
        self.assertFalse(ok)
        self.assertIn("terminó con error (código 1)", texto)
        self.assertIn("algo salió mal", texto)               # sin RESUMEN se muestran las últimas líneas

    def test_la_linea_de_avance_no_rompe_en_una_terminal(self):
        ok, texto = self.correr(ProcesoFalso(self.SALIDA), color=True)
        self.assertTrue(ok)
        self.assertIn("industria 1 de 2: Calzado", texto)

    def test_bloque_resumen(self):
        self.assertEqual(menu.bloque_resumen(["a", "RESUMEN uno", "b", "RESUMEN dos", "c", ""]), ["RESUMEN dos", "c"])
        self.assertEqual(menu.bloque_resumen(["", "x", "", "y"]), ["x", "y"])
        self.assertEqual(menu.bloque_resumen([]), [])

    def test_d_cambia_el_modo_y_correr_obedece(self):
        with mock.patch.object(menu, "DETALLE", False):
            menu.cambiar_detalle()
            self.assertTrue(menu.DETALLE)
            with mock.patch.object(menu, "correr_detalle", return_value=True) as det, \
                    mock.patch.object(menu, "correr_resumido", return_value=True) as res:
                menu.correr(menu.PASOS[0])
            self.assertEqual((det.call_count, res.call_count), (1, 0))
            menu.cambiar_detalle()
            self.assertFalse(menu.DETALLE)


class AyudaYProgramas(unittest.TestCase):

    def test_cada_paso_apunta_a_un_programa_que_existe(self):
        for p in menu.PASOS:
            self.assertTrue((menu.RAIZ / p["programa"]).is_file(), p["programa"])

    def test_ayuda_trae_corre_y_salta_de_cada_paso(self):
        salida = io.StringIO()
        with redirect_stdout(salida):
            menu.ayuda()
        texto = salida.getvalue()
        for p in menu.PASOS:
            self.assertIn(p["titulo"], texto)
        self.assertEqual(texto.count("Córrelo:"), len(menu.PASOS))
        self.assertEqual(texto.count("Sáltalo:"), len(menu.PASOS))


if __name__ == "__main__":
    unittest.main()
