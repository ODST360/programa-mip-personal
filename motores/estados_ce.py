# -*- coding: utf-8 -*-
"""
LA INDUSTRIA EN LOS ESTADOS Y SU EVOLUCIÓN EN LOS CENSOS (etapa 1; pendiente 9.67)
==================================================================================
Diseño: documentos/Diseno_estados_e_historicos_CE_2026-12-07.md (revisado por Alejandro el 9 dic
2026 en el #150: lo programa Lázaro y Alejandro revisa las cifras; ZIP fuera del repositorio con
ruta configurable; Excel independiente, como el de series).

QUÉ HACE
    Para una industria del catálogo (motores/catalogo_industrias.py) escribe
    resultados/<Industria>/CE_Estados/CE_Estados_<industria>_Resultados.xlsx con las cifras de
    estas páginas de la maqueta de Calzado (prompts/referencias/MaquetaCalzado26_VF.pdf):
        Estados_PB   pp. 8 a 13   producción bruta por entidad, de la industria y de cada unidad
        Estados_PO   pp. 14 a 19  personal ocupado por entidad
        Estados_UE   p. 20        unidades económicas por entidad (MaquetaCerveza25: «datos de
                                  los Censos, no del DENUE»; pregunta T-5)
        Hist_UE      pp. 44 a 46  unidades económicas de 2003 a 2023
        Hist_Mujeres pp. 79 a 81  participación de mujeres y hombres de 2003 a 2023
        Mujeres_Sectores p. 78    mujeres en la economía total, manufacturas, comercios y servicios
        Oraciones    las cifras de las oraciones, cada una con su regla y su origen
        Validacion   archivos leídos (con SHA-256), reglas y avisos
    El Word solo lee este libro: no calcula, no ordena ni redondea (contrato del 28 sep 2026).

DE DÓNDE SALEN LOS DATOS
    Conjunto de Datos Abiertos de los Censos Económicos del INEGI (pestaña «Datos abiertos» de
    https://www.inegi.org.mx/programas/ce/2024/), un ZIP por entidad y censo, que baja
    herramientas/bajar_datos_abiertos_ce.py a una carpeta FUERA del repositorio (por omisión
    ~/Datos_INEGI/CE_datos_abiertos, con una subcarpeta por censo). Dentro de cada ZIP:
        conjunto_de_datos/tr_ce_<entidad>_<censo>.csv   la tabla
        catalogos/tc_entidad_municipio.csv              nombres de las entidades
        catalogos/tc_codigo_actividad.csv               nombres de las actividades SCIAN 2023
    Renglones que se leen: E04 vacío (total de la entidad, sin municipios) e ID_ESTRATO vacío
    (suma de estratos). Columnas: CODIGO (SCIAN 2023, «31-33» o «TOTAL DE SECTOR»), UE (unidades
    económicas), H001A (personal ocupado total), H001B (hombres), H001C (mujeres) y A111A
    (producción bruta total, millones de pesos corrientes). Año de los datos = censo − 1.
    Celda vacía = el INEGI la suprimió por confidencialidad («n.d.»). Una entidad SIN renglón
    para un código no tiene unidades de esa actividad: el INEGI muestra todos los renglones
    existentes, también los confidenciales (nota de confidencialidad de los Datos Abiertos,
    p. 24 de datos_abiertosce2024.pdf).

REGLAS (sección 4 del diseño; cifras DERIVADAS marcadas así)
    Total de una unidad: el renglón de su código. Industria con código rector: el renglón del
        rector. Industria sin rector: SUMA de sus unidades (CIFRA DERIVADA); si en una entidad
        alguna unidad viene en blanco, el total de esa entidad es «n.d.» (no se suman partes).
    Participación de una entidad = valor de la entidad / valor nacional × 100. El denominador es
        el renglón del archivo NACIONAL, no la suma de entidades, que tiene celdas en blanco.
    Tablas y oración de estados (respuesta de la tutora a las preguntas 7 y 10, 16 dic 2026):
        van las entidades con cifra publicada de 1 % o más (CORTE_PCT, un decimal), de mayor a
        menor, y al final «Resto de las entidades federativas» = 100 − suma de sus porcentajes
        (CIFRA DERIVADA), que junta las de menos de 1 % y las confidenciales: la misma solución para
        los dos problemas. Sin número fijo de entidades. La oración «se concentró en N entidades…
        representaron el X%» usa esas mismas entidades; X = suma de sus valores / total (CIFRA
        DERIVADA). La maqueta suma porcentajes ya redondeados (Cerveza25, p. 20); aquí, valores.
        Las confidenciales van en el «Resto», como pidió la tutora, también para la oración: habla
        de las entidades publicadas de 1 % o más y del porcentaje que suman, que no depende de las
        confidenciales (16 dic 2026; antes la regla de certeza omitía la oración si una
        confidencial podía llegar al corte).
        CONFIDENCIALIDAD: el «Resto» junta varias entidades, así que no revela ninguna. Si fuera
        UNA sola confidencial, el «Resto» va «n.d.» aunque haya publicadas abajo del corte: esas se
        escriben con su cifra en el mismo Excel y «Resto» menos ellas daría la de la confidencial
        (revisión de Alejandro al #150, 11 dic, y al #176, 16 dic). Los avisos y Origen nunca dicen cuánto
        pesan las confidenciales; con una sola confidencial la oración queda sin valor.
    Participación de mujeres = H001C / H001A × 100; de hombres = H001B / H001A × 100. Verbo de la
        p. 79: «aumentó» o «disminuyó» comparando las dos cifras ya redondeadas a un decimal
        (CÁLCULO de esta etapa); iguales = sin valor.
    Resto negativo: si las entidades publicadas suman más que el nacional, hasta el redondeo de
        lo publicado (MEDIA_UNIDAD por entidad) se toma como 0; más allá, datos inconsistentes: la
        oración queda sin valor y se pregunta a la tutora.
    Agregados nacionales completos: una suma nacional (industria sin rector, grupos de la p. 78,
        históricos) exige el renglón de todas sus partes; si falta alguno es «incompleto» y no se
        suman las presentes, salvo la parte que una clase dividida trae dentro (INCLUYE_ANTES).
    Denominador cero o total nacional confidencial (decisión 5 de la tutora, «no se pone»): la
        tabla conserva las cifras absolutas y el porcentaje queda vacío, sin «n.d.» en el %.
    Origen de cada renglón: columna Origen de Estados_*, Hist_UE e Hist_Mujeres (archivo, columna
        y código; la suma de unidades y los porcentajes van marcados CIFRA DERIVADA).
    p. 78, grupos de la economía: TOTAL DE SECTOR; 31-33; comercios = 43 + 46; servicios = 48-49
        + 51 + 52 + 53 + 54 + 55 + 56 + 61 + 62 + 71 + 72 + 81 (ver la nota de GRUPOS_P78). Los %
        se guardan también sin redondear (columnas «sin redondear» de Mujeres_Sectores) y con
        ellos se compara y se ordena (Calzado 39.51 > manufacturas 39.45, aunque los dos se
        escriban 39.5). Oración de las maquetas de Calzado y Cemento: los grupos con menor % de
        mujeres que la industria («mayor a la de…») y los de mayor % («menor a…»), cada lista de
        mayor a menor %, como las barras (CÁLCULO de esta etapa); con un empate exacto o un
        grupo sin cifra, sin valor.
    Clase dividida en el SCIAN 2023 (rasgo; CLASES_DIVIDIDAS): en la serie homologada la clase
        vieja quedó en uno de los códigos nuevos (312144 de 2003 a 2018 incluye al mezcal); esa
        unidad sola no tiene serie comparable antes de 2023 y se omite con aviso.
    Dato de 2025 de la p. 44 (DENUE): no está en esta fuente; su columna queda vacía (pregunta
        T-8). Mientras, la oración «creció de X en 2003, a Y en 2025» llega a 2023, el último censo,
        con «creció» o «disminuyó» (rótulo «Verbo unidades económicas», CÁLCULO de esta etapa;
        propuesta de Alejandro del 15 dic 2026).
"""
import argparse
import csv
import hashlib
import io
import sys
import zipfile
from datetime import datetime
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

AQUI = Path(__file__).resolve().parent
RAIZ = AQUI.parent
sys.path.insert(0, str(AQUI))
sys.path.insert(0, str(RAIZ))
import catalogo_industrias as catalogo  # noqa: E402
import graficas_estados  # noqa: E402

CARPETA_POR_OMISION = Path.home() / "Datos_INEGI" / "CE_datos_abiertos"
RESULTADOS = RAIZ / "resultados"

# Censo → año de los datos. El actual va primero; los demás son la serie homologada al SCIAN 2023.
CENSOS = {"2024": 2023, "2019": 2018, "2014": 2013, "2009": 2008, "2004": 2003}
CENSO_ACTUAL = "2024"
# Claves de entidad con las que el INEGI nombra los archivos, en el orden de su clave (01 a 32).
CLAVES_ENTIDAD = ("ags", "bc", "bcs", "camp", "coah", "col", "chis", "chih", "cdmx", "dgo", "gto",
                  "gro", "hgo", "jal", "mex", "mich", "mor", "nay", "nl", "oax", "pue", "qro", "qroo",
                  "slp", "sin", "son", "tab", "tamps", "tlax", "ver", "yuc", "zac")
VARIABLES = ("UE", "H001A", "H001B", "H001C", "A111A")
NOMBRE_VARIABLE = {"UE": "unidades económicas", "H001A": "personal ocupado",
                   "A111A": "producción bruta total (millones de pesos)"}
TOTAL_ECONOMIA = "TOTAL DE SECTOR"
# Grupos de la p. 78: (rótulo de la barra en la maqueta, códigos que se suman).
# NOTA sobre «Servicios»: NO es la agrupación «Servicios privados no financieros» de los metadatos
# del INEGI (sin 48-49 ni 52), que da 48.3 % de mujeres. Se usa 48-49 + 51 a 56 + 61 + 62 + 71 +
# 72 + 81 porque reproduce la maqueta: con el ZIP nacional de los Censos 2024 da exactamente
# 48.1 (comercios), 45.0 (servicios), 43.2 (economía total), 39.5 (manufacturas), Calzado 39.5 y
# Cemento 12.3 (validado por Alejandro en Excel, 15 dic 2026; pregunta T-3).
GRUPOS_P78 = (
    ("Economía total", (TOTAL_ECONOMIA,)),
    ("Industrias manufactureras", ("31-33",)),
    ("Comercios", ("43", "46")),
    ("Servicios", ("48-49", "51", "52", "53", "54", "55", "56", "61", "62", "71", "72", "81")),
)
# Cómo nombra cada grupo la oración de la p. 78 (maquetas de Calzado y Cemento, copiado tal cual).
EN_ORACION_P78 = {"Economía total": "la economía total", "Industrias manufactureras": "las Industrias manufactureras",
                  "Comercios": "los comercios", "Servicios": "los servicios"}
# Valor de una lista vacía en la hoja Oraciones (ningún grupo por encima o por debajo de la
# industria). word/estados.py lo reconoce con la misma constante; no es una cifra.
NINGUNO = "ninguno"
# Rasgo «clase dividida en el SCIAN 2023»: código nuevo que en la serie homologada (censos 2004 a
# 2019) trae la clase vieja completa, con la otra parte incluida. Fuente: tabla comparativa SCIAN
# 2018-2023 del INEGI (bitácora del 30 nov 2026) y los Datos Abiertos (312145 no existe antes de
# 2024; 312144 pasa de 779 unidades en 2018 a 179 en 2023).
CLASES_DIVIDIDAS = {"312144": "312142 (tequila y mezcal, SCIAN 2018)"}
# La otra parte que esa clase trae dentro en los censos anteriores a 2024 (312145, mezcal, no tiene
# renglón propio antes de 2024 porque está en 312144). Sirve para la regla de agregados completos.
INCLUYE_ANTES = {"312144": ("312145",)}
# Corte de las tablas y oraciones de estados (respuesta de la tutora a las preguntas 7 y 10, 16 dic
# 2026): van las entidades con cifra publicada cuyo porcentaje, redondeado a un decimal, es 1.0 o
# más, de mayor a menor; lo demás (las de menos de 1 % y las confidenciales) va junto en «Resto de
# las entidades federativas» = 100 − suma de las principales (CIFRA DERIVADA). Sin número fijo de
# entidades: «yo nunca hice seis»; cada industria corta donde le toque.
CORTE_PCT = 1.0
RESTO = "Resto de las entidades federativas"
# Redondeo con que el INEGI publica cada variable: media unidad del último decimal, por entidad,
# es lo más que puede descuadrar una suma de cifras publicadas (A111A en millones con 3 decimales;
# unidades y personal, enteros). Más allá de eso un resto negativo es una inconsistencia.
MEDIA_UNIDAD = {"A111A": 0.0005, "UE": 0.0, "H001A": 0.0, "H001B": 0.0, "H001C": 0.0}

HOJAS = ("Estados_PB", "Estados_PO", "Estados_UE", "Hist_UE", "Hist_Mujeres", "Mujeres_Sectores",
         "Oraciones", "Validacion")
ENCABEZADOS_ORACIONES = ("Sección del Word", "Rótulo", "Valor", "Regla", "Origen")
ENCABEZADOS_ESTADOS = ("Unidad", "Nombre de la unidad", "Clave", "Entidad federativa", "Valor", "%", "Estado",
                       "En el Word", "Origen")
NEGRITA = Font(bold=True)


class ErrorEstados(Exception):
    """Falta un archivo o un renglón sin el cual no se puede escribir el libro."""


def nombre_zip(clave, censo):
    return f"conjunto_de_datos_ce_{clave}_{censo}_csv.zip"


def numero(texto):
    """Cifra del CSV del INEGI o None si la celda viene vacía (confidencial)."""
    t = (texto or "").strip()
    if not t:
        return None
    v = float(t)
    return int(v) if v.is_integer() else v


# ------------------------------------------------------------------ lectura de los ZIP
class Fuente:
    """Lee los ZIP de una carpeta, una sola vez cada uno, y guarda solo los renglones que usa
    (total de la entidad y suma de estratos) con las columnas de VARIABLES."""

    def __init__(self, carpeta):
        self.carpeta = Path(carpeta)
        self._tablas, self._origen = {}, {}
        self._entidades = self._actividades = None

    def ruta(self, clave, censo):
        return self.carpeta / censo / nombre_zip(clave, censo)

    def _abrir(self, clave, censo):
        ruta = self.ruta(clave, censo)
        if not ruta.is_file():
            raise ErrorEstados(f"falta {ruta} (córrelo con herramientas/bajar_datos_abiertos_ce.py)")
        return ruta, zipfile.ZipFile(ruta)

    def tabla(self, clave, censo):
        """{CODIGO: {variable: cifra o None}} del total de la entidad (o del país)."""
        if (clave, censo) in self._tablas:
            return self._tablas[(clave, censo)]
        ruta, z = self._abrir(clave, censo)
        miembro = f"conjunto_de_datos/tr_ce_{clave}_{censo}.csv"
        if miembro not in z.namelist():
            raise ErrorEstados(f"{ruta.name} no trae {miembro}")
        filas = {}
        with z.open(miembro) as f:
            lector = csv.reader(io.TextIOWrapper(f, encoding="utf-8-sig", newline=""))
            enc = next(lector)
            j = {n: enc.index(n) for n in ("E04", "ID_ESTRATO", "CODIGO") + VARIABLES}
            for r in lector:
                if r[j["E04"]].strip() or r[j["ID_ESTRATO"]].strip():
                    continue
                filas[r[j["CODIGO"]].strip()] = {v: numero(r[j[v]]) for v in VARIABLES}
        self._tablas[(clave, censo)] = filas
        self._origen[(clave, censo)] = (ruta, miembro, hashlib.sha256(ruta.read_bytes()).hexdigest())
        return filas

    def _catalogo(self, miembro):
        ruta, z = self._abrir("nac", CENSO_ACTUAL)
        with z.open(miembro) as f:
            return list(csv.DictReader(io.TextIOWrapper(f, encoding="utf-8-sig", newline="")))

    def entidades(self):
        """{clave de archivo: nombre oficial} («Coahuila de Zaragoza», como la maqueta)."""
        if self._entidades is None:
            nombres = {}
            for r in self._catalogo("catalogos/tc_entidad_municipio.csv"):
                nombres.setdefault(r["E03"].strip(), r["NOM_ENT"].strip())
            self._entidades = {c: nombres[f"{i:02d}"] for i, c in enumerate(CLAVES_ENTIDAD, 1)}
        return self._entidades

    def actividades(self):
        """{código SCIAN 2023: nombre}."""
        if self._actividades is None:
            self._actividades = {r["CODIGO"].strip(): r["DESC_CODIGO"].strip()
                                 for r in self._catalogo("catalogos/tc_codigo_actividad.csv")}
        return self._actividades

    def leidos(self):
        return [(c, s) + self._origen[(c, s)] for (c, s) in sorted(self._origen)]


# ------------------------------------------------------------------ unidades de la industria
def unidades(clave_industria, fuente):
    """[(código o «Industria», nombre, [códigos que se suman], tipo)] en el orden de la maqueta:
    primero la industria y después cada unidad del desglose. Tipo: «rector», «suma» o «única»
    (rasgo una sola unidad: no hay tablas por unidad)."""
    ind = catalogo.obtener(clave_industria)
    if ind is None:
        raise ErrorEstados(f"la industria «{clave_industria}» no está en el catálogo")
    codigos = [d["codigo"] for d in ind["codigos"]]
    rector = [d["codigo"] for d in ind["codigos"] if d.get("rol") == "rector"]
    desglose = [c for c in codigos if c not in rector]
    nombres = fuente.actividades()
    # Sin nombre editorial en el catálogo (Tequila y Mezcal, 9.63): el nombre SCIAN de la unidad.
    nombre_ind = ind.get("nombre_editorial") or nombres.get(codigos[0], codigos[0])
    if rector:
        total = (rector[0], nombre_ind, [rector[0]], "rector")
    elif len(codigos) == 1:
        return [(codigos[0], nombre_ind, codigos, "única")]
    else:
        total = ("Industria", nombre_ind, codigos, "suma")
    return [total] + [(c, nombres.get(c, ""), [c], "unidad") for c in desglose]


def valor(tabla, codigos, variable, completo=False, cubiertos=()):
    """(cifra, estado): estado «publicado», «n.d.» (alguna parte en blanco), «sin unidades»
    (ningún código tiene renglón) o «incompleto». Con varios códigos es una suma (CIFRA DERIVADA).

    En una ENTIDAD, un código sin renglón no tiene unidades ahí (nota de los Datos Abiertos) y la
    suma de los demás es correcta. En un agregado NACIONAL (completo=True) eso no basta: si falta
    el renglón de alguna parte, la suma de las presentes no es el agregado y el estado es
    «incompleto», salvo que esa parte esté dentro de otra presente (`cubiertos`: clase dividida,
    INCLUYE_ANTES, en los censos anteriores a 2024)."""
    presentes = [tabla[c] for c in codigos if c in tabla]
    if not presentes:
        return None, "sin unidades"
    faltan = [c for c in codigos if c not in tabla and c not in cubiertos]
    if completo and faltan:
        return None, f"incompleto (sin renglón de {', '.join(faltan)})"
    if any(r[variable] is None for r in presentes):
        return None, "n.d."
    return sum(r[variable] for r in presentes), "publicado"


def pct(num, den):
    """Porcentaje sin redondear; None si falta el numerador o el denominador es 0 (decisión 5)."""
    if num is None or not den:
        return None
    return num / den * 100


def r1(x):
    """Un decimal, mitad hacia arriba (como ROUND de Excel)."""
    if x is None:
        return None
    return float(Decimal(repr(x)).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP))


def termino(nombre):
    """El nombre editorial como término, sin el artículo inicial y con mayúscula: «la industria del
    cemento» → «Industria del cemento», como la etiqueta de la barra en la maqueta (p. 78) y como
    word/inicio.py (_termino). Solo cambia el texto; el nombre lo da el catálogo."""
    for articulo in ("la ", "el ", "los ", "las "):
        if nombre.lower().startswith(articulo):
            nombre = nombre[len(articulo):]
            break
    return nombre[:1].upper() + nombre[1:]


def comparar_p78(industria, grupos):
    """Oración de la p. 78. `industria`: % de mujeres sin redondear; `grupos`: [(rótulo, % sin
    redondear)]. Devuelve (menores, mayores, motivo): los rótulos con MENOR % que la industria
    (la industria «fue mayor a la de» ellos) y con MAYOR %, cada lista de mayor a menor %, como
    las barras; o (None, None, motivo) si no se puede escribir. CÁLCULO de esta etapa."""
    if industria is None:
        return None, None, "la industria no tiene % de mujeres publicado"
    sin = [g for g, p in grupos if p is None]
    if sin:
        return None, None, f"sin % de mujeres de {', '.join(sin)}"
    iguales = [g for g, p in grupos if p == industria]
    if iguales:
        return None, None, (f"empate exacto con {', '.join(iguales)}: la oración de la maqueta solo "
                            "dice «mayor» o «menor»")
    orden = sorted(grupos, key=lambda g: -g[1])
    return ([g for g, p in orden if p < industria], [g for g, p in orden if p > industria], "")


def y_lista(nombres):
    return nombres[0] if len(nombres) == 1 else ", ".join(nombres[:-1]) + " y " + nombres[-1]


# ------------------------------------------------------------------ estados
def estados(fuente, codigos, variable):
    """Tabla de una unidad por entidad con la regla de certeza (ver docstring del módulo)."""
    nac, estado_nac = valor(fuente.tabla("nac", CENSO_ACTUAL), codigos, variable, completo=True)
    if estado_nac == "sin unidades":
        raise ErrorEstados(f"el archivo nacional no trae el renglón de {', '.join(codigos)}")
    # Denominador (decisión 5 de la tutora): sin total nacional publicado, o con total 0, la tabla
    # conserva las cifras absolutas y el porcentaje queda vacío; no se marca «n.d.» en el %.
    den = nac if estado_nac == "publicado" and nac else None
    filas = []
    for clave, nombre in fuente.entidades().items():
        v, e = valor(fuente.tabla(clave, CENSO_ACTUAL), codigos, variable)
        if e != "sin unidades":
            filas.append({"clave": clave, "entidad": nombre, "valor": v, "estado": e, "pct": pct(v, den)})
    pub = sorted((f for f in filas if f["estado"] == "publicado"), key=lambda f: -f["valor"])
    nd = sorted((f for f in filas if f["estado"] == "n.d."), key=lambda f: f["entidad"])
    principales = [f for f in pub if den is not None and r1(f["pct"]) >= CORTE_PCT]
    bajo = [f for f in pub if f not in principales]
    resto = None
    if den is not None:
        resto = den - sum(f["valor"] for f in pub)                 # CIFRA DERIVADA
        tolerancia = MEDIA_UNIDAD.get(variable, 0.0) * len(pub) + 1e-6 * max(1.0, abs(den))
        if abs(resto) < 1e-6 * max(1.0, abs(den)) or -tolerancia <= resto < 0:
            resto = 0.0                                            # redondeo de lo publicado
    if den is None:
        seguro, motivo = False, (f"el total nacional es «{estado_nac if estado_nac != 'publicado' else 0}»: "
                                 "sin denominador no hay participaciones; la tabla lleva las cifras "
                                 "absolutas y el porcentaje vacío (decisión 5)")
    elif resto < 0:
        seguro, motivo = False, ("las entidades publicadas suman más que el total nacional, más que el "
                                 "redondeo de las cifras publicadas: datos inconsistentes; se pregunta "
                                 "a la tutora")
    elif len(nd) == 1:
        seguro, motivo = False, ("hay una sola entidad confidencial: la regla de certeza no se aplica "
                                 "porque revelaría su cifra (pregunta T-2)")
    elif not principales:
        seguro, motivo = False, "ninguna entidad con cifra publicada llega a 1 % del total nacional"
    else:
        # Las confidenciales van en el «Resto» (preguntas 7 y 10): la oración habla de las entidades
        # publicadas de 1 % o más y del porcentaje que suman, que no depende de las confidenciales.
        seguro, motivo = True, ""
    # Renglón «Resto de las entidades federativas» (preguntas 7 y 10): 100 − suma de las principales.
    # Junta las de menos de 1 % y las confidenciales. Con UNA sola confidencial va «n.d.», haya o no
    # publicadas abajo del corte: esas salen con su cifra en el Excel (renglones «En el Word: No»)
    # y «Resto» menos ellas sería la cifra de la confidencial (revisión de Alejandro al #176).
    resto_fila = None
    if den is not None and resto is not None and resto >= 0 and (bajo or nd):
        revela = len(nd) == 1
        resto_fila = {"clave": "resto", "entidad": RESTO, "valor": None,
                      "pct": None if revela else 100 - sum(f["pct"] for f in principales),
                      "estado": "n.d." if revela else "resto"}
    return {"nacional": nac, "estado_nacional": estado_nac, "denominador": den, "filas": pub + nd,
            "publicadas": len(pub), "confidenciales": len(nd),
            "resto": resto,       # interno; lo visible es resto_fila (100 − principales, preguntas 7 y 10)
            "seguro": seguro, "motivo": motivo,
            "principales": principales, "bajo_corte": bajo, "resto_fila": resto_fila,
            "entidades": [f["entidad"] for f in principales],
            "entidades_pct": pct(sum(f["valor"] for f in principales), den) if principales else None}


# ------------------------------------------------------------------ históricos
def historicos(fuente, codigos):
    """{año: {UE, H001A, H001B, H001C, estado}} de los cinco censos, nacional."""
    serie = {}
    for censo, anio in CENSOS.items():
        t = fuente.tabla("nac", censo)
        cubiertos = (() if censo == CENSO_ACTUAL else
                     tuple(x for c in codigos if c in t for x in INCLUYE_ANTES.get(c, ())))
        fila = {v: valor(t, codigos, v, completo=True, cubiertos=cubiertos)[0] for v in VARIABLES}
        fila["estado"] = valor(t, codigos, "UE", completo=True, cubiertos=cubiertos)[1]
        serie[anio] = fila
    return serie


def divididas(codigos):
    return [c for c in codigos if c in CLASES_DIVIDIDAS]


# ------------------------------------------------------------------ libro
def _encabezado(ws, fila, textos):
    for j, t in enumerate(textos, 1):
        ws.cell(fila, j, t).font = NEGRITA


def _anchos(ws, anchos):
    for j, a in enumerate(anchos, 1):
        ws.column_dimensions[get_column_letter(j)].width = a


def _rotulo(u, texto):
    return f"{texto} ({u[0]})"


def generar(clave_industria, fuente, ruta):
    """Escribe el libro de la industria en `ruta`. Devuelve la lista de avisos."""
    avisos, oraciones = [], []
    us = unidades(clave_industria, fuente)
    wb = Workbook()
    wb.remove(wb.active)

    def ora(seccion, u, texto, val, regla, origen):
        oraciones.append((seccion, _rotulo(u, texto), val, regla, origen))

    # --- Estados (PB, PO y UE)
    for hoja, var, seccion, corto in (("Estados_PB", "A111A", "Producción bruta en los estados", "producción bruta"),
                                      ("Estados_PO", "H001A", "Personal ocupado en los estados", "personal ocupado"),
                                      ("Estados_UE", "UE", "Unidades económicas en los estados",
                                       "unidades económicas")):
        # Tabla plana (la lee word/estados.py por encabezado): una fila por unidad y entidad, con
        # el «Total nacional» primero y las confidenciales al final, en el orden de la maqueta.
        ws = wb.create_sheet(hoja)
        _encabezado(ws, 1, ENCABEZADOS_ESTADOS)
        fila = 2
        for u in us:
            try:
                t = estados(fuente, u[2], var)
            except ErrorEstados as e:
                avisos.append(f"{hoja}, {u[0]}: sin datos: {e}")
                for r in (f"Entidades principales, {corto}", f"Porcentaje de las entidades principales, {corto}"):
                    ora(seccion, u, r, None, "", f"{hoja}; sin valor: {e}")
                continue
            # Origen de cada renglón (archivo, columna, código); lo que el programa deriva en
            # lugar de leer va marcado como CIFRA DERIVADA: la suma de unidades de una industria
            # sin rector y el porcentaje.
            suma = f"; suma de {' + '.join(u[2])} (CIFRA DERIVADA)" if len(u[2]) > 1 else ""
            de_pct = "; % = valor / total nacional × 100 (CIFRA DERIVADA)" if t["denominador"] else ""
            nacional = {"clave": "nac", "entidad": "Total nacional", "valor": t["nacional"],
                        "pct": 100.0 if t["denominador"] else None, "estado": t["estado_nacional"]}
            # «En el Word»: Sí para el total, las principales y el resto; No para las demás (van
            # dentro del resto). Sin denominador no hay corte: van todas, como antes (decisión 5).
            if t["denominador"] is None:
                renglones = [(nacional, "Sí")] + [(f, "Sí") for f in t["filas"]]
            else:
                renglones = ([(nacional, "Sí")] + [(f, "Sí") for f in t["principales"]]
                             + ([(t["resto_fila"], "Sí")] if t["resto_fila"] else [])
                             + [(f, "No") for f in t["bajo_corte"]]
                             + [(f, "No") for f in t["filas"] if f["estado"] == "n.d."])
            for f, en_word in renglones:
                if f["clave"] == "resto":
                    origen_fila = (f"{RESTO}: 100 − suma de los % de las entidades con 1 % o más "
                                   "(CIFRA DERIVADA; preguntas 7 y 10 a la tutora, 16 dic 2026)"
                                   + ("; n.d.: sería la cifra de una sola entidad confidencial"
                                      if f["pct"] is None else ""))
                else:
                    origen_fila = (f"{nombre_zip(f['clave'], CENSO_ACTUAL)}, columna {var}, renglón "
                                   f"{', '.join(u[2])}{suma}" + (de_pct if f["pct"] is not None else ""))
                for j, v in enumerate((u[0], u[1], f["clave"], f["entidad"], f["valor"],
                                       None if f["pct"] is None else round(f["pct"], 4), f["estado"],
                                       en_word, origen_fila), 1):
                    ws.cell(fila, j, v)
                fila += 1
            regla = ("entidades con cifra publicada de 1 % o más (un decimal), de mayor a menor; su % = "
                     "suma de sus VALORES / total nacional × 100, un decimal (preguntas 7 y 10, 16 dic "
                     "2026); las confidenciales van en el «Resto»; sin oración con una sola confidencial "
                     "o si lo publicado pasa del total nacional")
            origen = (f"{hoja}; {nombre_zip('nac', CENSO_ACTUAL)} y los 32 de entidad, columna {var}, "
                      f"renglón del código {', '.join(u[2])}; publicadas {t['publicadas']}, "
                      f"confidenciales {t['confidenciales']}"
                      + (" (sin denominador)" if t["denominador"] is None else ""))
            if hoja == "Estados_UE":
                origen += ("; p. 20 con los Censos y no con el DENUE, como dice MaquetaCerveza25 "
                           "(fuente por confirmar: pregunta T-5)")
            if t["seguro"]:
                ora(seccion, u, f"Entidades principales, {corto}", "; ".join(t["entidades"]), regla, origen)
                ora(seccion, u, f"Porcentaje de las entidades principales, {corto}", r1(t["entidades_pct"]),
                    regla, origen)
            else:
                for r in (f"Entidades principales, {corto}", f"Porcentaje de las entidades principales, {corto}"):
                    ora(seccion, u, r, None, regla, origen + "; sin valor: " + t["motivo"])
                avisos.append(f"{hoja}, {u[0]}: sin la oración de las entidades principales: {t['motivo']}")
        _anchos(ws, (10, 50, 8, 34, 22, 10, 14, 11, 90))

    # --- Históricos
    wsu, wsm = wb.create_sheet("Hist_UE"), wb.create_sheet("Hist_Mujeres")
    anios = sorted(CENSOS.values())
    _encabezado(wsu, 1, ("Código", "Unidad") + tuple(str(a) for a in anios) + ("2025 (DENUE)", "Origen"))
    _encabezado(wsm, 1, ("Código", "Unidad", "Año", "Personal ocupado", "Mujeres", "Hombres",
                         "% Mujeres", "% Hombres", "Origen"))
    censo_de = {a: c for c, a in CENSOS.items()}
    fu, fm = 2, 2
    for u in us:
        h = historicos(fuente, u[2])
        partidas = divididas(u[2])
        if partidas and len(u[2]) == 1:
            avisos.append(f"Hist: {u[0]} es una clase dividida en el SCIAN 2023; antes de 2023 su "
                          f"código trae la clase vieja {CLASES_DIVIDIDAS[partidas[0]]}: sin serie comparable")
            vacio = dict({v: None for v in VARIABLES}, estado="no comparable")
            h = {a: (f if a == CENSOS[CENSO_ACTUAL] else dict(vacio)) for a, f in h.items()}
        wsu.cell(fu, 1, u[0])
        wsu.cell(fu, 2, u[1])
        for j, a in enumerate(anios, 3):
            wsu.cell(fu, j, h[a]["UE"])
        suma = f"; suma de {' + '.join(u[2])} (CIFRA DERIVADA)" if len(u[2]) > 1 else ""
        estados_raros = {a: h[a]["estado"] for a in anios if h[a]["estado"] not in ("publicado",)}
        wsu.cell(fu, len(anios) + 4,
                 f"columna UE del archivo nacional de cada censo ({nombre_zip('nac', '<censo>')}), renglón "
                 f"{', '.join(u[2])}{suma}"
                 + ("; sin cifra: " + ", ".join(f"{a} {e}" for a, e in estados_raros.items()) if estados_raros else ""))
        fu += 1
        for a in anios:
            f = h[a]
            pm, ph = pct(f["H001C"], f["H001A"]), pct(f["H001B"], f["H001A"])
            origen_m = (f"{nombre_zip('nac', censo_de[a])}, columnas H001A, H001C y H001B, renglón "
                        f"{', '.join(u[2])}{suma}; % = H001C (o H001B) / H001A × 100, un decimal (CIFRA DERIVADA)"
                        + (f"; sin cifra: {f['estado']}" if f["estado"] != "publicado" else ""))
            for j, v in enumerate((u[0], u[1], a, f["H001A"], f["H001C"], f["H001B"],
                                   r1(pm), r1(ph), origen_m), 1):
                wsm.cell(fm, j, v)
            fm += 1
            if f["H001A"] is not None and f["H001C"] is None:
                avisos.append(f"Hist_Mujeres, {u[0]}, {a}: el INEGI no publica las mujeres (celda en blanco)")
            if f["H001A"] == 0:
                avisos.append(f"Hist_Mujeres, {u[0]}, {a}: personal ocupado 0; los porcentajes quedan "
                              "vacíos (decisión 5)")
        a0, a1 = anios[0], anios[-1]
        origen = f"Hist_UE; columna UE de {', '.join(nombre_zip('nac', c) for c in CENSOS)}"
        regla = "unidades económicas del archivo nacional de cada censo (año de los datos = censo − 1)"
        ora("Número de unidades económicas", u, f"Unidades económicas {a0}", h[a0]["UE"], regla, origen)
        ora("Número de unidades económicas", u, f"Unidades económicas {a1}", h[a1]["UE"], regla, origen)
        ora("Número de unidades económicas", u, "Unidades económicas 2025", None, "DENUE",
            "sin valor: el dato de 2025 sale del DENUE, que esta fuente no trae (pregunta T-8)")
        # Verbo de la oración de las pp. 44 a 46 (CÁLCULO de esta etapa, como el de la p. 79): la
        # maqueta dice «creció de X en 2003, a Y en 2025»; mientras no llegue el dato del DENUE
        # (T-8) la oración llega a 2023, el último censo (propuesta de Alejandro, 15 dic 2026).
        u0, u1 = h[a0]["UE"], h[a1]["UE"]
        if u0 is None or u1 is None or u0 == u1:
            verbo_ue, nota_ue = None, "; sin valor: falta una de las dos cifras o son iguales"
        else:
            verbo_ue, nota_ue = ("creció" if u1 > u0 else "disminuyó"), ""
        ora("Número de unidades económicas", u, "Verbo unidades económicas", verbo_ue,
            f"«creció» si las unidades de {a1} son más que las de {a0}; «disminuyó» si son menos",
            origen + nota_ue)
        m0, m1 = r1(pct(h[a0]["H001C"], h[a0]["H001A"])), r1(pct(h[a1]["H001C"], h[a1]["H001A"]))
        origen_m = f"Hist_Mujeres; H001C / H001A × 100 de {nombre_zip('nac', '2004')} y {nombre_zip('nac', '2024')}"
        regla_m = "mujeres / personal ocupado total × 100, un decimal"
        ora("Evolución del personal ocupado según sexo", u, f"Mujeres % {a0}", m0, regla_m, origen_m)
        ora("Evolución del personal ocupado según sexo", u, f"Mujeres % {a1}", m1, regla_m, origen_m)
        if m0 is None or m1 is None or m0 == m1:
            verbo, nota = None, "; sin valor: falta una de las dos cifras o son iguales"
        else:
            verbo, nota = ("aumentó" if m1 > m0 else "disminuyó"), ""
        ora("Evolución del personal ocupado según sexo", u, "Verbo mujeres", verbo,
            "«aumentó» si la cifra de 2023 es mayor que la de 2003 ya redondeadas; «disminuyó» si es "
            "menor", origen_m + nota)
    _anchos(wsu, (10, 50) + (10,) * (len(anios) + 1) + (90,))
    _anchos(wsm, (10, 50, 8, 16, 12, 12, 11, 11, 90))

    # --- p. 78: mujeres en la economía total y otros sectores
    ws = wb.create_sheet("Mujeres_Sectores")
    # Los % van redondeados a un decimal (los que se escriben en las barras) y sin redondear (con
    # los que se compara y se ordena: Calzado 39.51 > manufacturas 39.45).
    _encabezado(ws, 1, ("Grupo", "Códigos que se suman", "Personal ocupado", "Mujeres", "Hombres",
                        "% Mujeres", "% Hombres", "% Mujeres sin redondear", "% Hombres sin redondear"))
    nac = fuente.tabla("nac", CENSO_ACTUAL)
    # La industria es el ÚLTIMO renglón (graficas_estados.py la reconoce así), con su nombre como
    # término, como la etiqueta de la maqueta: «Industria del cemento».
    grupos = list(GRUPOS_P78) + [(termino(us[0][1]), tuple(us[0][2]))]
    pm_grupo = {}
    for i, (g, cods) in enumerate(grupos, 2):
        # agregado nacional: si falta el renglón de alguna parte no se suman las presentes
        po, mu, ho = (valor(nac, cods, v, completo=True)[0] for v in ("H001A", "H001C", "H001B"))
        pm, ph = pct(mu, po), pct(ho, po)
        pm_grupo[g] = pm
        for j, v in enumerate((g, " + ".join(cods), po, mu, ho, r1(pm), r1(ph), pm, ph), 1):
            ws.cell(i, j, v)
    ws.cell(len(grupos) + 3, 1, "«Servicios» = 48-49 + 51 + 52 + 53 + 54 + 55 + 56 + 61 + 62 + 71 + 72 + 81 NO es "
            "la agrupación «Servicios privados no financieros» del INEGI (sin 48-49 ni 52), que daría 48.3; se usa "
            "porque reproduce la maqueta (48.1, 45.0, 43.2, 39.5; Calzado 39.5 y Cemento 12.3).")
    _anchos(ws, (40, 40, 16, 14, 14, 11, 11, 22, 22))
    ind_g = grupos[-1][0]
    menores, mayores, motivo = comparar_p78(pm_grupo[ind_g], [(g, pm_grupo[g]) for g, _c in GRUPOS_P78])
    seccion78 = "Personal ocupado en la economía total y otros sectores económicos según sexo"
    origen78 = ("Mujeres_Sectores; H001C / H001A × 100 de " + nombre_zip("nac", CENSO_ACTUAL)
                + ", columnas «sin redondear»")
    regla78 = ("grupos con % de mujeres sin redondear menor (o mayor) que el de la industria, de mayor a "
               f"menor %, separados por «; »; «{NINGUNO}» si no hay; empate exacto o grupo sin cifra: sin valor")
    ora(seccion78, us[0], "Mujeres % de la industria, economía total y otros sectores", r1(pm_grupo[ind_g]),
        "mujeres / personal ocupado total × 100, un decimal", origen78)
    if motivo:
        avisos.append(f"Mujeres_Sectores: sin la oración de la p. 78: {motivo}")
    for rotulo, lista in (("Grupos con menor % de mujeres que la industria", menores),
                          ("Grupos con mayor % de mujeres que la industria", mayores)):
        val = None if lista is None else ("; ".join(EN_ORACION_P78[g] for g in lista) or NINGUNO)
        ora(seccion78, us[0], rotulo, val, regla78, origen78 + (f"; sin valor: {motivo}" if motivo else ""))

    # --- Oraciones
    ws = wb.create_sheet("Oraciones")
    _encabezado(ws, 1, ENCABEZADOS_ORACIONES)
    for i, o in enumerate(oraciones, 2):
        for j, v in enumerate(o, 1):
            ws.cell(i, j, v)
    _anchos(ws, (40, 50, 40, 60, 80))

    # --- Validacion
    ws = wb.create_sheet("Validacion")
    ws.cell(1, 1, f"Generado el {datetime.now():%Y-%m-%d %H:%M} con motores/estados_ce.py "
                  f"(industria «{clave_industria}»). Diseño: documentos/Diseno_estados_e_historicos_CE_"
                  "2026-12-07.md.").font = NEGRITA
    _encabezado(ws, 3, ("Entidad", "Censo", "Archivo", "Tabla", "SHA-256"))
    fila = 4
    for clave, censo, archivo_zip, miembro, sha in fuente.leidos():
        for j, v in enumerate((clave, censo, str(archivo_zip), miembro, sha), 1):
            ws.cell(fila, j, v)
        fila += 1
    fila += 1
    ws.cell(fila, 1, "Reglas").font = NEGRITA
    for linea in (__doc__.split("REGLAS (sección 4 del diseño; cifras DERIVADAS marcadas así)")[1]
                  .strip().split("\n    ")):
        fila += 1
        ws.cell(fila, 1, " ".join(linea.split()))
    fila += 2
    ws.cell(fila, 1, "Avisos").font = NEGRITA
    for a in avisos or ["ninguno"]:
        fila += 1
        ws.cell(fila, 1, a)
    _anchos(ws, (12, 8, 70, 40, 66))

    ruta = Path(ruta)
    if ruta.suffix.lower() != ".xlsx":
        raise ErrorEstados(f"no se escribe {ruta}: el libro debe ser .xlsx")
    prohibida = graficas_estados.ruta_prohibida(ruta, fuente.carpeta)
    if prohibida:
        raise ErrorEstados(f"no se escribe {ruta}: {prohibida}")
    ruta.parent.mkdir(parents=True, exist_ok=True)
    wb.save(ruta)
    return avisos


# ------------------------------------------------------------------ uso desde la consola
def industrias_con_resultados(raiz=RESULTADOS):
    """[(carpeta, clave del catálogo)] con resultados del paso 1, como ejecutar_series.py."""
    pares = []
    for carpeta in sorted(p for p in Path(raiz).iterdir() if (p / "Indicadores_CE").is_dir()):
        nombre = catalogo.clave(carpeta.name)
        if catalogo.obtener(nombre) is not None:
            pares.append((carpeta, catalogo.ALIASES.get(nombre, nombre)))
    return pares


def main(argv=None):
    ap = argparse.ArgumentParser(description="Estados e históricos de los Censos por industria.")
    ap.add_argument("--datos", default=str(CARPETA_POR_OMISION),
                    help="carpeta de los ZIP de los Datos Abiertos (fuera del repositorio)")
    ap.add_argument("industrias", nargs="*", help="claves del catálogo; sin nada, las que tienen resultados")
    args = ap.parse_args(argv)
    fuente = Fuente(args.datos)
    todas = industrias_con_resultados() if RESULTADOS.is_dir() else []
    if args.industrias:
        carpetas = {c: d for d, c in todas}
        pares = [(carpetas.get(c, RESULTADOS / c), c) for c in args.industrias]
    else:
        pares = todas
    codigo = 0
    for carpeta, clave in pares:
        ruta = Path(carpeta) / "CE_Estados" / f"CE_Estados_{clave}_Resultados.xlsx"
        try:
            avisos = generar(clave, fuente, ruta)
            png, avisos_png = graficas_estados.generar_graficas_estados(ruta)
            avisos += avisos_png
            print(f"OK     {clave}: {ruta} ({len(png)} gráficas, {len(avisos)} avisos)")
            for a in avisos:
                print(f"         aviso: {a}")
        except ErrorEstados as e:
            codigo = 1
            print(f"ERROR  {clave}: {e}")
    return codigo


if __name__ == "__main__":
    sys.exit(main())
