# -*- coding: utf-8 -*-
"""Pruebas del rasgo «estrato vacío sin unidades» del motor de Censos
(motores/generar_indicadores_SELECTOR.py, sección 3-bis, completar_estratos_vacios).

Decisión 6 de la tutora (3 dic 2026): en Hule, clase 326212, el renglón «De 251 y más» viene
vacío en la base y los demás estratos suman las 53 unidades del Total; «se pone cero dentro
del programa, no hay unidades de ese tamaño». Decisiones de Alejandro (7 dic 2026): D1, con
dos o más renglones vacíos todos valen 0; D2, además de las unidades deben cuadrar el personal
ocupado y la producción bruta (desde el 9 dic 2026, suma y Total redondeados los dos a 3
decimales, los que publica el INEGI; una diferencia de 0.001 sigue sin cuadrar); D3 (14 dic
2026), un estrato SIN renglón sigue la misma regla: sus pruebas están en
pruebas/test_estrato_sin_renglon.py.

Casos SINTÉTICOS: hojas armadas en memoria con openpyxl (códigos 9999…, cifras inventadas).
Casos con datos REALES: leen las bases VariablesCE de datos/ sin escribir nada (se comprueba
su SHA-256 antes y después); si no están, salen OMITIDOS.

Desde la raíz del proyecto:
    python -m unittest pruebas.test_estrato_vacio_cero
"""
import glob
import hashlib
import sys
import unittest
from pathlib import Path
from unittest import mock

from openpyxl import Workbook, load_workbook

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ / "motores"))
import generar_indicadores_SELECTOR as motor  # noqa: E402

TOTAL = "Total de la actividad"
GRANDES = "De 251 y más"
# Bloque sintético: cinco estratos con cifras y «De 251 y más» vacío. Las tres variables del
# tabulado 37 suman el Total: 50 unidades, 947 personas y 1 573 000 de producción bruta.
UE = {"Hasta 2": 10, "3 a 5": 9, "De 6 a 10": 8, "De 11 a 50": 20, "De 51 a 250": 3}
PERSONAL = {"Hasta 2": 12, "3 a 5": 30, "De 6 a 10": 55, "De 11 a 50": 600, "De 51 a 250": 250}
PROD = {"Hasta 2": 3000, "3 a 5": 20000, "De 6 a 10": 50000, "De 11 a 50": 1200000,
        "De 51 a 250": 300000}
# Producción con 3 decimales (como la publica el INEGI, millones de pesos) cuya suma decimal es
# 48083.823 y en float da 48083.823000000004 (D2 con round(x, 3), 9 dic 2026).
PROD_RUIDO = {"Hasta 2": 11832.129, "3 a 5": 12029.467, "De 6 a 10": 3195.759,
              "De 11 a 50": 19065.258, "De 51 a 250": 1961.21}


def cifras(ue, personal, prod):
    """Renglón con TODAS las columnas que lee el motor: las tres del cuadre y 1 en las demás."""
    c = {k: 1 for k in motor.CAMPOS_ABSOLUTOS}
    c.update(ue=ue, personal=personal, prod=prod, mujeres=personal, hombres=0)
    return c


def total_de(ue=None, personal=None, prod=None):
    return cifras(sum(UE.values()) if ue is None else ue,
                  sum(PERSONAL.values()) if personal is None else personal,
                  sum(PROD.values()) if prod is None else prod)


def estratos_hule_sintetico(vacios=(GRANDES,)):
    """Los seis estratos en orden; los de `vacios` sin ninguna cifra (None)."""
    filas = []
    for e in motor.STRATA:
        if e in vacios:
            filas.append((e, None))
        else:
            filas.append((e, cifras(UE.get(e, 0), PERSONAL.get(e, 0), PROD.get(e, 0))))
    return filas


def hoja(bloques):
    """Hoja sintética con la estructura de la base. `bloques` = [(denominación, [(estrato,
    cifras o None), …])]; el primer renglón de cada bloque es el Total. None = renglón vacío
    completo (solo el estrato); un dict con alguna llave en None deja esa celda vacía."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Sintetica"
    ws.cell(1, 2, "Industria sintética 9999")
    r = 4
    for denom, renglones in bloques:
        for i, (estrato, c) in enumerate(renglones):
            ws.cell(r, motor.C["denom"], denom if i == 0 else None)
            ws.cell(r, motor.C["estrato"], estrato)
            if c is not None:
                for k in motor.CAMPOS_ABSOLUTOS:
                    ws.cell(r, motor.C[k], c.get(k))
                for col, _ in motor.TECH_COLS:
                    ws.cell(r, col, c.get("tech", 1))
                for col, _ in motor.SOURCE_COLS:
                    ws.cell(r, col, c.get("sources", 1))
            r += 1
        r += 1
    return ws


def leer(bloques):
    _ind, _short, blocks = motor.read_blocks_ws(hoja(bloques), "Sintetica")
    return blocks


def renglon(b, estrato):
    return next(r for r in b["rows"] if motor.norm(r["estrato"]) == estrato)


def todo_cero(rec):
    return (all(rec[k] == 0 for k in motor.CAMPOS_ABSOLUTOS)
            and all(v == 0 for v in rec["tech"]) and all(v == 0 for v in rec["sources"]))


def todo_vacio(rec):
    return (all(rec[k] is None for k in motor.CAMPOS_ABSOLUTOS)
            and all(v is None for v in rec["tech"]) and all(v is None for v in rec["sources"]))


class EstratoVacioSintetico(unittest.TestCase):

    def test_un_estrato_vacio_que_cuadra_vale_cero(self):
        """El caso de Hule 326212 con cifras inventadas: todas sus variables valen 0, ya no es
        faltante, queda registrado y el resto del motor lo trata como estrato sin unidades."""
        b = leer([("Clase 999991 Sintética A", [(TOTAL, total_de())] + estratos_hule_sintetico())])[0]
        g = renglon(b, GRANDES)
        self.assertTrue(todo_cero(g))
        self.assertEqual(b["vacios"], [])
        self.assertEqual(len(b["estratos_vacios_cero"]), 1)
        e, fila, cuadre = b["estratos_vacios_cero"][0]
        self.assertEqual((e, fila), (GRANDES, 10))
        self.assertEqual(cuadre, {"ue": 50, "personal": 947, "prod": 1573000})
        self.assertNotIn("estratos_vacios_sin_cero", b)
        self.assertEqual(motor.pct_estrato(g, g["digital_si"], g["ue"]), motor.MARCA_NO_APLICABLE)
        self.assertEqual(motor._estratos_con_unidades(b["rows"]), motor.STRATA[:5])
        self.assertEqual(motor._concentracion_tamanos(b["rows"])[2], "grandes")

    def test_dos_estratos_vacios_valen_cero_D1(self):
        """D1: con dos renglones vacíos y los demás sumando el Total, los dos valen 0."""
        vacios = ("De 51 a 250", GRANDES)
        tot = total_de(ue=sum(UE.values()) - UE["De 51 a 250"],
                       personal=sum(PERSONAL.values()) - PERSONAL["De 51 a 250"],
                       prod=sum(PROD.values()) - PROD["De 51 a 250"])
        b = leer([("Clase 999992 Sintética B", [(TOTAL, tot)] + estratos_hule_sintetico(vacios))])[0]
        for e in vacios:
            self.assertTrue(todo_cero(renglon(b, e)), e)
        self.assertEqual([x[0] for x in b["estratos_vacios_cero"]], list(vacios))
        self.assertEqual(b["vacios"], [])

    def _sin_cambio(self, b, motivo_contiene):
        """El renglón vacío sigue vacío (faltante), sus 40 celdas siguen avisadas y el motivo
        dice qué condición falló."""
        self.assertTrue(todo_vacio(renglon(b, GRANDES)))
        self.assertEqual(len(b["vacios"]), len(motor.COLUMNAS_LEIDAS))
        self.assertNotIn("estratos_vacios_cero", b)
        (e, _fila, motivo), = b["estratos_vacios_sin_cero"]
        self.assertEqual(e, GRANDES)
        self.assertIn(motivo_contiene, motivo)

    def test_unidades_no_cuadran(self):
        """Como Gráfica 323120 (376 de 400): a la suma le faltan unidades; no se pone 0."""
        b = leer([("Clase 999993 Sintética C", [(TOTAL, total_de(ue=60))] + estratos_hule_sintetico())])[0]
        self._sin_cambio(b, "suman 50 de unidades económicas y el Total es 60")

    def test_personal_no_cuadra_D2(self):
        b = leer([("Clase 999994 Sintética D", [(TOTAL, total_de(personal=1000))] + estratos_hule_sintetico())])[0]
        self._sin_cambio(b, "personal ocupado")

    def test_produccion_no_cuadra_D2(self):
        b = leer([("Clase 999995 Sintética E", [(TOTAL, total_de(prod=1573001))] + estratos_hule_sintetico())])[0]
        self._sin_cambio(b, "producción bruta y el Total es 1573001")

    def _con_produccion(self, prod_total):
        """Bloque con la producción de los cinco estratos con cifras en PROD_RUIDO (suma
        decimal 48083.823) y el Total de producción `prod_total`; unidades y personal cuadran."""
        filas = [(e, None) if e == GRANDES else (e, cifras(UE[e], PERSONAL[e], PROD_RUIDO[e]))
                 for e in motor.STRATA]
        return leer([("Clase 999988 Sintética L", [(TOTAL, total_de(prod=prod_total))] + filas)])[0]

    def test_produccion_con_ruido_de_float_cuadra_D2(self):
        """D2 con 3 decimales (9 dic 2026): los cinco estratos suman 48083.823 en decimal, pero
        en float dan 48083.823000000004 (el mismo tipo de ruido que Construcción 237, «De 11 a
        50»: 55352.941000000006). Comparando en float no cuadraría; con round(x, 3) en los dos
        lados cuadra y el renglón vacío vale 0."""
        valores = list(PROD_RUIDO.values())
        self.assertNotEqual(sum(valores), 48083.823, "el caso debe fallar si se compara en float")
        acumulado = 0.0
        for v in valores:                        # como suma Excel o Python anterior a 3.12
            acumulado += v
        self.assertNotEqual(acumulado, 48083.823, "el caso debe fallar si se compara en float")
        self.assertEqual(round(sum(valores), 3), 48083.823)
        b = self._con_produccion(48083.823)
        self.assertTrue(todo_cero(renglon(b, GRANDES)))
        self.assertEqual(b["vacios"], [])
        self.assertNotIn("estratos_vacios_sin_cero", b)
        self.assertEqual(b["estratos_vacios_cero"][0][2]["prod"], 48083.823)

    def test_descuadre_real_de_0001_no_se_oculta_D2(self):
        """El redondeo no oculta diferencias verdaderas: con el Total 0.001 arriba o abajo de la
        suma publicada, el renglón sigue vacío (faltante) y el motivo da las dos cifras."""
        for prod_total, texto in ((48083.824, "suman 48083.823 de producción bruta y el Total es 48083.824"),
                                  (48083.822, "suman 48083.823 de producción bruta y el Total es 48083.822")):
            with self.subTest(total=prod_total):
                self._sin_cambio(self._con_produccion(prod_total), texto)

    def test_total_sin_unidades(self):
        tot = total_de()
        tot["ue"] = None
        b = leer([("Clase 999996 Sintética F", [(TOTAL, tot)] + estratos_hule_sintetico())])[0]
        self.assertTrue(todo_vacio(renglon(b, GRANDES)))
        self.assertIn("el Total no trae unidades económicas", b["estratos_vacios_sin_cero"][0][2])

    def test_otro_estrato_sin_unidades(self):
        filas = estratos_hule_sintetico()
        filas[0] = ("Hasta 2", dict(filas[0][1], ue=None))
        b = leer([("Clase 999997 Sintética G", [(TOTAL, total_de())] + filas)])[0]
        self.assertTrue(todo_vacio(renglon(b, GRANDES)))
        self.assertIn("otro estrato no trae unidades económicas", b["estratos_vacios_sin_cero"][0][2])

    def test_estratos_agrupados_no_aplica_aunque_cuadre(self):
        """Con un renglón «Estratos Agrupados» no se pone 0, aunque las sumas cuadren."""
        filas = [(TOTAL, total_de())] + estratos_hule_sintetico() + [("13) Estratos Agrupados", None)]
        b = leer([("Clase 999998 Sintética H", filas)])[0]
        self.assertTrue(todo_vacio(renglon(b, GRANDES)))
        self.assertIn("Estratos Agrupados", b["estratos_vacios_sin_cero"][0][2])

    def test_renglon_vacio_en_parte_no_cambia(self):
        """Como Cemento 327399: una sola celda vacía no es un renglón vacío; nada cambia."""
        filas = estratos_hule_sintetico(vacios=())
        filas[5] = (GRANDES, dict(cifras(0, 0, 0), fin_si=None))
        b = leer([("Clase 999999 Sintética I", [(TOTAL, total_de())] + filas)])[0]
        self.assertIsNone(renglon(b, GRANDES)["fin_si"])
        self.assertEqual(len(b["vacios"]), 1)
        self.assertNotIn("estratos_vacios_cero", b)
        self.assertNotIn("estratos_vacios_sin_cero", b)

    def test_micro_vacias_con_0_a_10_no_cambian(self):
        """Rasgo «micro solo en 0 a 10» (9.52 i): si las tres micro vienen vacías y la cifra
        está en «0 a 10», los estratos de 11 o más no suman el Total y nada se pone en 0."""
        micro = sum(UE[e] for e in motor.MICRO)
        filas = [(TOTAL, total_de())] + estratos_hule_sintetico(vacios=motor.MICRO)
        filas.insert(1, ("0 a 10", cifras(micro, 97, 73000)))
        b = leer([("Clase 999990 Sintética J", filas)])[0]
        for e in motor.MICRO:
            self.assertTrue(todo_vacio(renglon(b, e)), e)
        self.assertIsNotNone(b.get("cero_a_diez"))
        self.assertIn("unidades económicas", b["estratos_vacios_sin_cero"][0][2])

    def test_bloque_completo_no_cambia(self):
        filas = estratos_hule_sintetico(vacios=())
        b = leer([("Clase 999989 Sintética K", [(TOTAL, total_de())] + filas)])[0]
        self.assertNotIn("estratos_vacios_cero", b)
        self.assertNotIn("estratos_vacios_sin_cero", b)
        self.assertEqual(b["vacios"], [])

    def test_nota_de_validacion_y_fuente(self):
        """La nota (hoja Fuente de los 12 Excel y aviso metodológico) dice dónde, el cuadre con
        las cifras completas, la marca y la decisión."""
        b = leer([("Clase 999991 Sintética A", [(TOTAL, total_de())] + estratos_hule_sintetico())])[0]
        nota, = motor.nota_estratos_vacios_cero(b)
        for texto in ("Clase 999991 Sintética A", GRANDES, "fila 10", "unidades económicas (50)",
                      "personal ocupado (947)", "producción bruta (1573000)",
                      f"«{motor.MARCA_NO_APLICABLE}»", "Decisión 6", "La base no se modifica"):
            self.assertIn(texto, nota)

    def test_la_marca_sale_de_un_solo_lugar(self):
        """Si se cambia MARCA_NO_APLICABLE (decisión 3 de la tutora, por confirmar), cambian el
        porcentaje de las hojas finales y la nota, sin tocar nada más del motor."""
        b = leer([("Clase 999991 Sintética A", [(TOTAL, total_de())] + estratos_hule_sintetico())])[0]
        g = renglon(b, GRANDES)
        with mock.patch.object(motor, "MARCA_NO_APLICABLE", "MARCA DE PRUEBA"):
            self.assertEqual(motor.pct_estrato(g, g["fin_si"], g["ue"]), "MARCA DE PRUEBA")
            self.assertIn("«MARCA DE PRUEBA»", motor.nota_estratos_vacios_cero(b)[0])
        self.assertEqual(motor.MARCA_NO_APLICABLE, motor.MARCAS_ESTATUS["no_aplicable"])


BASES = sorted(glob.glob(str(RAIZ / "datos" / "VariablesCE*.xlsx")))


def sha256(ruta):
    return hashlib.sha256(Path(ruta).read_bytes()).hexdigest()


def leer_bases(con_regla=True):
    """{(hoja, título): bloque} de todas las hojas de todas las bases de datos/."""
    salida = {}
    for ruta in BASES:
        wb = load_workbook(ruta, data_only=True)
        for nombre in wb.sheetnames:
            if con_regla:
                _i, _s, blocks = motor.read_blocks_ws(wb[nombre], nombre)
            else:
                with mock.patch.object(motor, "completar_estratos_vacios", lambda b: b):
                    _i, _s, blocks = motor.read_blocks_ws(wb[nombre], nombre)
            for b in blocks:
                salida[(nombre, b["title"])] = b
    return salida


@unittest.skipUnless(any("Hule" in load_workbook(r, read_only=True).sheetnames for r in BASES),
                     "OMITIDA: no hay una base VariablesCE con la hoja Hule en datos/")
class EstratoVacioDatosReales(unittest.TestCase):

    @classmethod
    def setUpClass(cls):
        cls.huellas = {r: sha256(r) for r in BASES}
        cls.con = leer_bases(con_regla=True)
        cls.sin = leer_bases(con_regla=False)
        cls.hule = next(b for (h, t), b in cls.con.items() if h == "Hule" and "326212" in t)

    def test_solo_cambia_hule_326212_de_251_y_mas(self):
        # Se compara cada estrato con el MISMO estrato sin la regla (por nombre, no por posición):
        # la regla también agrega en blanco los estratos sin renglón (D3), y con las bases del 17
        # dic 2026 (Farmacéutica y Química, con estratos confidenciales a media tabla) comparar por
        # posición desalineaba los renglones y contaba 14 «cambios» donde solo hay uno.
        cambiados = []
        for (h, t), b in self.con.items():
            antes = {motor.norm(r["estrato"]): r for r in self.sin[(h, t)]["rows"]}
            for r1 in b["rows"]:
                r0 = antes.get(motor.norm(r1["estrato"]))
                if r0 is not None and r1 != r0:
                    cambiados.append((h, t, motor.norm(r1["estrato"])))
        self.assertEqual(len(cambiados), 1, cambiados)
        hoja_, titulo, estrato = cambiados[0]
        self.assertEqual((hoja_, estrato), ("Hule", GRANDES))
        self.assertIn("326212", titulo)
        aplicados = [(h, t) for (h, t), b in self.con.items() if b.get("estratos_vacios_cero")]
        sin_aplicar = [(h, t) for (h, t), b in self.con.items() if b.get("estratos_vacios_sin_cero")]
        self.assertEqual(len(aplicados), 1)
        # En los bloques donde la regla NO aplica (no cuadran: estratos confidenciales), ningún
        # estrato vacío se vuelve 0: siguen como faltantes. Con las bases del 17 dic 2026 son varios
        # (Farmacéutica 325411 y clases de Química), no solo Gráfica.
        for h, t in sin_aplicar:
            b = self.con[(h, t)]
            vacios = [r for r in b["rows"][1:] if motor.norm(r["estrato"]) in motor.STRATA and motor._renglon_vacio(r)]
            self.assertTrue(vacios, (h, t))
            self.assertFalse(any(todo_cero(r) for r in vacios), (h, t))
        # D3 (14 dic 2026): Gráfica 323120, cuyos tres estratos de 11 o más no vienen en la base y
        # no cuadran (376 de 400 unidades; confidenciales), sigue sin aplicar.
        grafica = [(h, t) for h, t in sin_aplicar if h == "Grafica" and "323120" in t]
        if any(h == "Grafica" for h, _t in self.con):
            self.assertEqual(len(grafica), 1, sin_aplicar)
            self.assertEqual(self.con[grafica[0]]["estratos_sin_renglon"], motor.STRATA[3:])

    def test_hule_326212_cuadre_y_oraciones(self):
        """El cuadre de la tutora (53 unidades) y los valores que vuelven a la hoja Oraciones."""
        b = self.hule
        self.assertTrue(todo_cero(renglon(b, GRANDES)))
        (_e, _fila, cuadre), = b["estratos_vacios_cero"]
        self.assertEqual(cuadre, {"ue": 53, "personal": 1008, "prod": 1660384})
        self.assertEqual(motor._concentracion_tamanos(b["rows"]), ("pequeñas", "sí", "grandes"))
        valores = {f[1]: f[2] for f in motor._filas_comparativas_unidad(b, "326212")}
        esperado = {
            "Tendencia uso de tecnología por tamaño (326212)": "creciente",
            "Estratos con más ventas por internet (326212)": "3 a 5; De 6 a 10; De 11 a 50; De 51 a 250",
            "Tendencia financiamiento por tamaño (326212)": "creciente con excepción de De 6 a 10",
            "Estratos con menor participación de mujeres que de hombres (326212)": "todos",
            "Tendencia discapacidad por tamaño (326212)": "creciente",
        }
        for rotulo, v in esperado.items():
            self.assertEqual(valores[rotulo], v, rotulo)

    def test_las_bases_no_cambian(self):
        for ruta, huella in self.huellas.items():
            self.assertEqual(sha256(ruta), huella, ruta)


if __name__ == "__main__":
    unittest.main()
