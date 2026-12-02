# -*- coding: utf-8 -*-
"""Pruebas: el catálogo de industrias es copia fiel de la Planeación de la tutora.

Por qué existen (30 nov 2026; diseño 9.60 a, punto 9 b, documentos/arquitectura/
Diseno_generar_libro_ce_2026-11-30.md): el alcance de cada industria lo define la Planeación
de las 17 industrias (prompts/referencias/Planeacion_17_Industrias_2026-10-05.xlsx, hoja
CatalogoPython), y los programas toman las industrias solo del catálogo
(motores/catalogo_industrias.py). Si los dos se separan, una industria se calcularía con otras
unidades que las que pidió la tutora sin que nadie lo note.

Qué compara, por industria (el campo "planeacion" del catálogo dice qué renglón le toca):
    - los códigos SCIAN y su orden (orden_unidad de la Planeación);
    - los roles: «rector» y «desglose» iguales; «componente» de la Planeación = sin "rol" en el
      catálogo;
    - el tipo: el declarado en "planeacion" es el tipo_delimitacion de la Planeación, y es
      coherente con los roles del catálogo («suma» = sin rector; «individual» = un rector, o un
      solo código, que es la industria, como hace unidad_clave del motor).
Cada diferencia se lista con su industria. Las que el equipo ya decidió están en
DIFERENCIAS_APROBADAS con su motivo y su referencia en PLAN_EQUIPO.md; cualquier otra hace
fallar la prueba, y también falla una diferencia aprobada que ya no exista (la lista no se
queda vieja). Además: el SHA-256 de la Planeación versionada, y que la clase 325411 está en
Química y en Farmacéutica y la 325412 solo en Farmacéutica (nota de la Planeación; 9.22 l).

Solo lee el catálogo en memoria y la Planeación de prompts/referencias/; no escribe archivos
ni toca datos/.

Desde la raíz del proyecto:
    python -m unittest pruebas.test_catalogo_planeacion
"""
import copy
import hashlib
import sys
import unittest
from pathlib import Path

from openpyxl import load_workbook

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ / "motores"))
import catalogo_industrias as catalogo  # noqa: E402

PLANEACION = RAIZ / "prompts" / "referencias" / "Planeacion_17_Industrias_2026-10-05.xlsx"
HOJA = "CatalogoPython"
# Copia sin modificar de datos/Planeacion_17_Industrias_para Python.xlsx (bitácora del 30 nov
# 2026, PR #140). Si cambia, la tutora mandó otra Planeación: se versiona con otro nombre y se
# revisa esta prueba.
SHA256_PLANEACION = "a56b7c3343e0404c542a9a193003995e2c8398cd9da2650c3cedfacc9c4d5a7a"

# (id de la Planeación, aspecto, detalle) -> (motivo, referencia en PLAN_EQUIPO.md)
DIFERENCIAS_APROBADAS = {
    (2, "rol", "312120: Planeación rector, catálogo sin rol"): (
        "Cerveza tiene un solo código, que ya es la industria; agregar el rol rector cambia el "
        "texto y el agregado de la hoja Validacion del Excel MIP",
        "bitácora del 30 nov 2026 (rama alejandro/catalogo-planeacion, PR #140)"),
    (11, "rol", "8122: Planeación rector, catálogo sin rol"): (
        "Lavanderías tiene un solo código, que ya es la industria; agregar el rol rector cambia "
        "el texto y el agregado de la hoja Validacion del Excel MIP",
        "bitácora del 30 nov 2026 (rama alejandro/catalogo-planeacion, PR #140)"),
    (14, "codigos", "Planeación: 312142; catálogo: mezcal 312145; tequila 312144"): (
        "la Planeación pide una industria con la clase 312142 (SCIAN 2018); los Censos 2024 "
        "publican 312144 y 312145 (SCIAN 2023) y el catálogo las tiene como dos entradas",
        "pendiente 9.63; tabla comparativa SCIAN, bitácora del 30 nov 2026"),
}

ROL_CATALOGO = {"rector": "rector", "desglose": "desglose", "componente": None}


def texto_codigo(valor):
    """Código SCIAN como texto; solo se quita un sufijo .0 (regla del proyecto)."""
    t = str(valor).strip()
    return t[:-2] if t.endswith(".0") else t


def leer_planeacion(ruta=PLANEACION):
    """{industria_id: {"nombre", "tipo", "unidades": [(código, rol)] en orden_unidad}} de los
    renglones con incluir_calculo = SI. Las columnas se reconocen por su encabezado."""
    wb = load_workbook(ruta, read_only=True, data_only=True)
    try:
        filas = wb[HOJA].iter_rows(values_only=True)
        encabezado = [str(c).strip().lower() if c is not None else "" for c in next(filas)]
        col = {nombre: i for i, nombre in enumerate(encabezado) if nombre}
        industrias = {}
        for fila in filas:
            if fila is None or fila[col["industria_id"]] is None:
                continue
            if str(fila[col["incluir_calculo"]]).strip().upper() != "SI":
                continue
            ind = industrias.setdefault(int(fila[col["industria_id"]]), {
                "nombre": str(fila[col["nombre_corto"]]).strip(),
                "tipo": str(fila[col["tipo_delimitacion"]]).strip().lower(),
                "unidades": []})
            ind["unidades"].append((int(fila[col["orden_unidad"]]),
                                    texto_codigo(fila[col["codigo_scian_calculo"]]),
                                    str(fila[col["rol_unidad"]]).strip().lower()))
    finally:
        wb.close()
    for ind in industrias.values():
        ind["unidades"] = [(cod, rol) for _orden, cod, rol in sorted(ind["unidades"])]
    return industrias


def diferencias(planeacion, cat):
    """Conjunto de (id, aspecto, detalle) entre la Planeación y el catálogo `cat`."""
    difs = set()
    por_id = {}
    for clave, entrada in cat.items():
        liga = entrada.get("planeacion")
        if not isinstance(liga, dict) or "id" not in liga:
            difs.add((None, "liga", f"{clave}: el catálogo no trae el campo planeacion"))
            continue
        por_id.setdefault(liga["id"], []).append((clave, entrada))
    for id_ in sorted(set(por_id) - set(planeacion)):
        difs.add((id_, "liga", "el id no existe en la Planeación: "
                  + ", ".join(sorted(c for c, _ in por_id[id_]))))
    for id_, plan in sorted(planeacion.items()):
        entradas = sorted(por_id.get(id_, []), key=lambda x: x[0])
        if not entradas:
            difs.add((id_, "liga", f"{plan['nombre']}: ninguna industria del catálogo"))
            continue
        for clave, entrada in entradas:
            if entrada["planeacion"].get("tipo") != plan["tipo"]:
                difs.add((id_, "tipo", f"{clave}: Planeación {plan['tipo']}, catálogo "
                                       f"{entrada['planeacion'].get('tipo')}"))
            difs |= _tipo_incoherente(id_, clave, entrada)
        codigos_plan = [c for c, _ in plan["unidades"]]
        if len(entradas) > 1 or [c["codigo"] for c in entradas[0][1]["codigos"]] != codigos_plan:
            difs.add((id_, "codigos", f"Planeación: {', '.join(codigos_plan)}; catálogo: "
                      + "; ".join(f"{clave} {', '.join(c['codigo'] for c in e['codigos'])}"
                                  for clave, e in entradas)))
            continue                        # sin los mismos códigos no se comparan los roles
        for (codigo, rol_plan), unidad in zip(plan["unidades"], entradas[0][1]["codigos"]):
            esperado = ROL_CATALOGO.get(rol_plan, rol_plan)
            if unidad.get("rol") != esperado:
                difs.add((id_, "rol", f"{codigo}: Planeación {rol_plan}, catálogo "
                                      f"{unidad.get('rol') or 'sin rol'}"))
    return difs


def _tipo_incoherente(id_, clave, entrada):
    rectores = [c["codigo"] for c in entrada["codigos"] if c.get("rol") == "rector"]
    tipo = entrada["planeacion"].get("tipo")
    if tipo == "suma" and rectores:
        return {(id_, "tipo", f"{clave}: «suma» con rector {', '.join(rectores)}")}
    if tipo == "individual" and len(rectores) != 1 and len(entrada["codigos"]) != 1:
        return {(id_, "tipo", f"{clave}: «individual» sin un rector y con "
                              f"{len(entrada['codigos'])} códigos")}
    return set()


def listar(difs):
    return "\n".join(f"  n.º {i}, {aspecto}: {detalle}" for i, aspecto, detalle
                     in sorted(difs, key=lambda d: (d[0] or 0, d[1], d[2])))


class PruebaCatalogoContraPlaneacion(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.planeacion = leer_planeacion()
        cls.difs = diferencias(cls.planeacion, catalogo.CATALOGO)

    def test_planeacion_es_la_versionada(self):
        h = hashlib.sha256(PLANEACION.read_bytes()).hexdigest()
        self.assertEqual(h, SHA256_PLANEACION,
                         f"{PLANEACION.name} no es la Planeación versionada el 30 nov 2026")

    def test_planeacion_trae_las_17(self):
        self.assertEqual(sorted(self.planeacion), list(range(1, 18)))

    def test_sin_diferencias_no_aprobadas(self):
        nuevas = self.difs - set(DIFERENCIAS_APROBADAS)
        self.assertFalse(nuevas, "El catálogo difiere de la Planeación:\n" + listar(nuevas)
                         + "\nCorrige motores/catalogo_industrias.py o, si el equipo lo decidió, "
                           "agrega la diferencia a DIFERENCIAS_APROBADAS con su motivo.")

    def test_diferencias_aprobadas_vigentes(self):
        viejas = set(DIFERENCIAS_APROBADAS) - self.difs
        self.assertFalse(viejas, "Estas diferencias aprobadas ya no existen; quítalas de "
                                 "DIFERENCIAS_APROBADAS:\n" + listar(viejas))

    def test_325411_en_quimica_y_farmaceutica_325412_solo_farmaceutica(self):
        def industrias_con(codigo):
            return sorted(k for k, e in catalogo.CATALOGO.items()
                          if codigo in {c["codigo"] for c in e["codigos"]})
        self.assertEqual(industrias_con("325411"), ["farmaceutica", "quimica"])
        self.assertEqual(industrias_con("325412"), ["farmaceutica"])
        en_plan = lambda codigo: sorted(i for i, p in self.planeacion.items()  # noqa: E731
                                        if codigo in {c for c, _ in p["unidades"]})
        self.assertEqual(en_plan("325411"), [8, 12])
        self.assertEqual(en_plan("325412"), [8])


class PruebaQueLaComparacionDetecta(unittest.TestCase):
    """La comparación sí encuentra cada tipo de diferencia (catálogo alterado en una copia)."""

    @classmethod
    def setUpClass(cls):
        cls.planeacion = leer_planeacion()

    def alterado(self, clave, cambio):
        cat = copy.deepcopy(catalogo.CATALOGO)
        cambio(cat[clave])
        return diferencias(self.planeacion, cat) - set(DIFERENCIAS_APROBADAS)

    def test_orden_distinto(self):
        difs = self.alterado("chocolate_y_confiteria", lambda e: e["codigos"].reverse())
        self.assertEqual({d[1] for d in difs}, {"codigos"})

    def test_codigo_que_falta(self):
        difs = self.alterado("quimica", lambda e: e["codigos"].pop())
        self.assertEqual({(d[0], d[1]) for d in difs}, {(12, "codigos")})

    def test_rol_distinto(self):
        difs = self.alterado("calzado", lambda e: e["codigos"][1].pop("rol"))
        self.assertEqual(difs, {(6, "rol", "316211: Planeación desglose, catálogo sin rol")})

    def test_suma_con_rector(self):
        difs = self.alterado("automotriz", lambda e: e["codigos"][0].update(rol="rector"))
        self.assertIn((1, "tipo", "automotriz: «suma» con rector 3361"), difs)

    def test_tipo_declarado_distinto(self):
        difs = self.alterado("hule", lambda e: e["planeacion"].update(tipo="suma"))
        self.assertIn((9, "tipo", "hule: Planeación individual, catálogo suma"), difs)

    def test_industria_sin_liga(self):
        difs = self.alterado("grafica", lambda e: e.pop("planeacion"))
        self.assertIn((None, "liga", "grafica: el catálogo no trae el campo planeacion"), difs)
        self.assertIn((17, "liga", "Gráfica: ninguna industria del catálogo"), difs)


if __name__ == "__main__":
    unittest.main()
