# -*- coding: utf-8 -*-
"""Prueba propuesta para el #157 (revisión de Alejandro al #150, punto a): lo que pesan juntas las
entidades confidenciales («resto» de la regla de certeza) no se escribe en NINGUNA celda de NINGUNA
hoja del libro de estados ni en los avisos que se imprimen en la consola, ni como cifra ni como
porcentaje, y con una sola confidencial la regla no se aplica.

16 dic 2026 (respuesta de la tutora a las preguntas 7 y 10): la tabla lleva al final «Resto de las
entidades federativas» = 100 − suma de las entidades de 1 % o más, que junta las de menos de 1 % y
las confidenciales. Ese renglón PUEDE traer lo que pesan juntas las confidenciales (es lo que pidió
la tutora y junta varias entidades); en cualquier otra celda o aviso sigue sin aparecer, y con una
sola confidencial el «Resto» va «n.d.» (nunca revela la cifra de una entidad).

Se recorren todas las celdas: las numéricas se comparan con el resto y con su porcentaje; en las de
texto se sacan todos los números escritos y se comparan igual, a 0, 1, 2, 3 y 4 decimales.

SINTÉTICAS: el código 999991 no existe y las cifras son inventadas (restos 17.77 y 3.33, elegidos
para que no choquen con ninguna otra cifra del libro).
REALES (opcional): con los ZIP en CE_DATOS_ABIERTOS o en la carpeta de omisión del motor, Calzado.

Desde la raíz del proyecto:  python -m unittest pruebas.test_resto_no_se_escribe
"""
import os
import re
import shutil
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

from openpyxl import load_workbook

RAIZ = Path(os.environ.get("RAIZ_PR157", Path(__file__).resolve().parent.parent))
sys.path.insert(0, str(RAIZ / "motores"))
sys.path.insert(0, str(RAIZ / "pruebas"))
import estados_ce as ec  # noqa: E402
import test_estados_ce as tec  # noqa: E402  (reutiliza el armado de ZIP sintéticos)

NUMERO = re.compile(r"(?<![\w.])-?\d[\d,]*(?:\.\d+)?(?![\w])")
HOJAS_ESTADOS = (("Estados_PB", "A111A"), ("Estados_PO", "H001A"), ("Estados_UE", "UE"))


def numeros_del_libro(ruta, avisos):
    """Todos los números del libro y de los avisos, como texto: las celdas numéricas con repr() y
    los números escritos dentro de los textos tal como se ven.
    Se dejan fuera solo las celdas «Valor» de los renglones «publicado» de Estados_*: son la cifra
    del INEGI leída tal cual, y un entero del personal de otra entidad o clase puede coincidir por
    casualidad con el resto (pasa en Calzado: 316214, personal ocupado). Que los renglones «n.d.» no
    traigan ni valor ni porcentaje lo comprueba confidenciales_sin_cifra()."""
    salida = []
    wb = load_workbook(ruta)
    textos = list(avisos)
    for ws in wb.worksheets:
        enc = [c.value for c in ws[1]]
        omitir = (enc.index("Valor"), enc.index("Estado")) if ws.title.startswith("Estados_") else None
        j_clave = enc.index("Clave") if ws.title.startswith("Estados_") else None
        for fila in ws.iter_rows(values_only=True):
            for j, v in enumerate(fila):
                if isinstance(v, bool) or v is None:
                    continue
                if omitir and j == omitir[0] and fila[omitir[1]] == "publicado":
                    continue
                if j_clave is not None and fila[j_clave] == "resto" and j == enc.index("%"):
                    continue          # el «Resto de las entidades federativas» (16 dic 2026, ver arriba)
                if isinstance(v, (int, float)):
                    salida.append(repr(v))
                else:
                    textos.append(str(v))
    for t in textos:
        salida += [m.replace(",", "") for m in NUMERO.findall(t)]
    return salida


def confidenciales_sin_cifra(prueba, ruta):
    """Los renglones «n.d.» de Estados_* no llevan valor ni porcentaje."""
    wb = load_workbook(ruta)
    for hoja, _var in HOJAS_ESTADOS:
        ws = wb[hoja]
        enc = [c.value for c in ws[1]]
        iv, ip, ie = enc.index("Valor"), enc.index("%"), enc.index("Estado")
        for fila in ws.iter_rows(min_row=2, values_only=True):
            if fila[ie] == "n.d.":
                prueba.assertIsNone(fila[iv], f"{hoja}: un renglón n.d. trae valor")
                prueba.assertIsNone(fila[ip], f"{hoja}: un renglón n.d. trae porcentaje")


def aparece(valor, numeros):
    """True si `valor` está en `numeros`: exacto, o redondeado a los k decimales (1 a 4) con que
    está escrito el número. Un entero solo cuenta si es exacto (así «T-3» o un «1» no confunden
    al resto 3.33; un resto entero, como el del personal ocupado, sí se detecta)."""
    if valor is None or abs(valor) < 1e-9:
        return False
    for s in numeros:
        n = float(s)
        if abs(n - valor) < 1e-9 * max(1.0, abs(valor)):
            return True
        k = len(s.split(".")[1]) if "." in s else 0
        if 1 <= k <= 4 and abs(n - round(valor, k)) < 1e-9 and round(valor, k) != 0:
            return True
    return False


class RestoNoSeEscribe(unittest.TestCase):
    def generar(self, datos):
        unidad = [("999991", "Clase sintética uno", ["999991"], "única")]
        ruta = Path(tempfile.mkdtemp()) / "CE_Estados_x_Resultados.xlsx"
        with mock.patch.object(ec, "unidades", return_value=unidad):
            avisos = ec.generar("calzado", datos.fuente, ruta)
        return ruta, avisos

    def revisar(self, datos, n_confidenciales, resto_esperado):
        t = ec.estados(datos.fuente, ["999991"], "A111A")
        self.assertEqual(t["confidenciales"], n_confidenciales)
        self.assertAlmostEqual(t["resto"], resto_esperado)
        ruta, avisos = self.generar(datos)
        try:
            confidenciales_sin_cifra(self, ruta)
            numeros = numeros_del_libro(ruta, avisos)
            self.assertFalse(aparece(t["resto"], numeros), "el resto aparece en el libro o en los avisos")
            self.assertFalse(aparece(t["resto"] / t["denominador"] * 100, numeros),
                             "el porcentaje del resto aparece en el libro o en los avisos")
        finally:
            shutil.rmtree(ruta.parent)
        return t

    def test_dos_confidenciales(self):
        base = tec.caso_base_dict()
        base[ec.CLAVES_ENTIDAD[8]] = (1, None, None)
        base[ec.CLAVES_ENTIDAD[9]] = (1, None, None)
        d = tec.Datos((42, 500, 537.77), base)            # publicadas 520: resto 17.77 (3.30 %)
        try:
            t = self.revisar(d, 2, 17.77)
            self.assertTrue(t["seguro"])                   # 17.77 < 50: la regla sí se aplica
        finally:
            d.borrar()

    def test_una_sola_confidencial_no_aplica_y_no_se_escribe(self):
        base = tec.caso_base_dict()
        base[ec.CLAVES_ENTIDAD[8]] = (1, None, None)
        d = tec.Datos((41, 500, 523.33), base)            # resto 3.33 = la cifra de la única confidencial
        try:
            t = self.revisar(d, 1, 3.33)
            self.assertFalse(t["seguro"])                  # aunque 3.33 < sexto lugar
            self.assertIn("una sola entidad confidencial", t["motivo"])
        finally:
            d.borrar()

    def test_la_prueba_detecta_una_fuga(self):
        # control: si alguien escribiera el resto (cifra, % a un decimal en un texto o % a cuatro
        # decimales en una celda), esta prueba tiene que verlo
        base = tec.caso_base_dict()
        base[ec.CLAVES_ENTIDAD[8]] = (1, None, None)
        base[ec.CLAVES_ENTIDAD[9]] = (1, None, None)
        d = tec.Datos((42, 500, 537.77), base)
        try:
            ruta, avisos = self.generar(d)
            resto, pct = 17.77, 17.77 / 537.77 * 100
            for fuga in ("17.77", f"las confidenciales pesan {round(pct, 1)} %", round(pct, 4)):
                wb = load_workbook(ruta)
                wb["Validacion"].cell(wb["Validacion"].max_row + 1, 1, fuga)
                wb.save(ruta)
                numeros = numeros_del_libro(ruta, avisos)
                self.assertTrue(aparece(resto, numeros) or aparece(pct, numeros), f"no detectó {fuga!r}")
                wb = load_workbook(ruta)
                wb["Validacion"].delete_rows(wb["Validacion"].max_row)
                wb.save(ruta)
            shutil.rmtree(ruta.parent)
        finally:
            d.borrar()


CARPETA_REAL = Path(os.environ.get("CE_DATOS_ABIERTOS", ec.CARPETA_POR_OMISION))


@unittest.skipUnless((CARPETA_REAL / "2024" / ec.nombre_zip("nac", "2024")).exists(),
                     "sin los ZIP de los Datos Abiertos (CE_DATOS_ABIERTOS)")
class RestoNoSeEscribeReal(unittest.TestCase):
    def test_calzado(self):
        fuente = ec.Fuente(CARPETA_REAL)
        ruta = Path(tempfile.mkdtemp()) / "CE_Estados_calzado_Resultados.xlsx"
        try:
            avisos = ec.generar("calzado", fuente, ruta)
            confidenciales_sin_cifra(self, ruta)
            numeros = numeros_del_libro(ruta, avisos)
            revisados = 0
            for u in ec.unidades("calzado", fuente):
                for _hoja, var in HOJAS_ESTADOS:
                    t = ec.estados(fuente, u[2], var)
                    if not t["confidenciales"] or not t["resto"]:
                        continue
                    revisados += 1
                    # sin imprimir el valor: el mensaje solo dice dónde
                    self.assertFalse(aparece(t["resto"], numeros), f"resto de {u[0]} {var} en el libro")
                    self.assertFalse(aparece(t["resto"] / t["denominador"] * 100, numeros),
                                     f"% del resto de {u[0]} {var} en el libro")
            self.assertGreater(revisados, 0)
        finally:
            shutil.rmtree(ruta.parent)


if __name__ == "__main__":
    unittest.main()
