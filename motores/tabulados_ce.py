# -*- coding: utf-8 -*-
"""
LECTOR DE LOS TABULADOS DE LOS CENSOS ECONÓMICOS 2024 (EQUIPO EXCEL)
====================================================================
Primera pieza del programa que arma el libro de Censos de una industria (pendiente 9.60 a;
diseño en documentos/arquitectura/Diseno_generar_libro_ce_2026-11-30.md, sección 4, pasos 2
a 6). Hace a máquina lo que se hizo a mano para la industria gráfica (guía «Cómo trabajamos
los Censos Económicos 2024», pasos 3 a 5): ubicar en los tabulados del INEGI los renglones
nacionales de las unidades SCIAN de una industria y clasificarlos. No suma, no reparte, no
estima ni corrige ninguna cifra: devuelve los renglones tal como vienen, con su archivo, hoja
y fila de origen, para que la siguiente pieza arme las hojas Fuente_, Valores_ y Plantilla_.

QUÉ HACE
    1. Localiza los seis cuadros que usa la plantilla de variables por el ID que traen dentro
       (la celda «Cuadro GENNCE24_02» del título), nunca por el nombre del archivo. Si falta
       uno o hay dos archivos con el mismo cuadro, se detiene: no se adivina cuál usar.
    2. Localiza por TEXTO las columnas de entidad, de código (Sector, Subsector, Rama, Subrama,
       Clase), de estrato, de denominación y de variables, con la ruta de encabezados de cada
       columna (los encabezados combinados se arrastran a la derecha, como en
       analizar_bases_ce.py de la industria gráfica). Nunca por letra ni por posición fija.
    3. Lee solo los renglones nacionales (entidad «00 EUM»).
    4. Ubica cada unidad por su ETIQUETA en la columna de código de su nivel («Sector 23»,
       «Subsector 484», «Rama 4841», «Clase 325110», «Sector 48-49»), nunca por el número
       suelto. Por eso la clave de entidad «23 Q. Roo» no se confunde con el sector 23: esos
       renglones no son nacionales y, además, el 23 de la entidad no lleva la etiqueta
       «Sector» (inventario del 25 nov 2026, bitácora del 30 nov).
    5. Clasifica los renglones de cada unidad: total (sin estrato), estratos del esquema de 12
       (tabulado 37: Hasta 2 … De 1 001 y más) o de 4 (0 a 10, 11 a 50, 51 a 250, 251 y más),
       renglones agrupados por confidencialidad («Estratos Agrupados», «99) Todos») y estratos
       ausentes. Distingue las ausencias con renglón agrupado de aquellas sin causa
       comprobada, sin inferir ceros ni causas por variable. Su interpretación
       queda sujeta a las reglas metodológicas autorizadas por la tutora.
    6. Excluye los cuadros de universo parcial (solo establecimientos grandes, o pequeños y
       medianos), detectados por frases del título o de las notas al pie: no son comparables
       ni sumables con los totales (regla aprobada el 5 nov 2026 en analizar_bases_ce.py).

ORIGEN DE LOS DATOS (CLAUDE.md)
    Cada renglón devuelto lleva el archivo, su SHA-256, la hoja y la fila del tabulado del
    INEGI; Renglon.celda(col) da la celda exacta de cualquier cifra. Los códigos SCIAN de una
    industria salen del catálogo (motores/catalogo_industrias.py); aquí no hay ninguno escrito.
    Lo único fijo son reglas que valen para cualquier industria: los seis cuadros, las frases
    de universo parcial y los nombres de estrato que publica el INEGI.

TIEMPO
    Localizar los seis cuadros entre los 96 archivos de la carpeta toma unos 10 segundos (solo
    lee las primeras filas). Leer los seis completos toma unos 5 minutos (30 nov 2026): el 37
    y el 31 tienen más de 100 mil filas y las notas al pie, que se revisan por el universo
    parcial, están al final.

Uso desde otro módulo:
    import tabulados_ce as tce
    cuadros, avisos = tce.leer_industria(carpeta_tabulados, "grafica")
    unidad = cuadros["GENNCE24_02"].unidades["3231"]
"""
import hashlib
import re
import unicodedata
from collections import OrderedDict
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

import catalogo_industrias as catalogo

# Los seis cuadros de la plantilla de variables (guía de la industria gráfica, «Qué archivos
# usamos»; el número es el del archivo en la carpeta verificada de la tutora). Valen para
# cualquier industria: lo que cambia por industria son las filas y el nivel que alcanza cada
# tema.
CUADROS = OrderedDict([
    ("GENNCE24_02", "características principales, hasta clase y estrato de personal (37)"),
    ("FORINCE24_01", "unidades formales e informales (31)"),
    ("DISCNCE24_01", "contratación de personal con discapacidad (22)"),
    ("TICSNCE24_01", "uso de tecnología digital (80)"),
    ("ECOMNCE24_02", "ventas por internet (25)"),
    ("CREDNCE24_01", "financiamiento (18)"),
])

# Universo parcial (regla aprobada por Alejandro el 5 nov 2026 en analizar_bases_ce.py): si el
# título o una nota al pie trae alguna de estas frases (ya normalizadas), el cuadro no cubre el
# total de unidades económicas y no se usa.
FRASES_UNIVERSO_PARCIAL = OrderedDict([
    ("establecimientos grandes", "solo establecimientos grandes"),
    ("unidades economicas grandes", "solo establecimientos grandes"),
    ("pequenos y medianos", "solo establecimientos pequeños y medianos"),
])

# Nombres de estrato que publica el INEGI, normalizados (sin el número «01)», sin acentos, en
# minúsculas, con espacios simples). Tabulado 37: 12 estratos de personal ocupado y
# «13) Estratos Agrupados». Tabulados de temas (31, 22, 80, 25, 18): 4 estratos y «99) Todos».
ESTRATOS_12 = ["hasta 2", "de 3 a 5", "de 6 a 10", "de 11 a 15", "de 16 a 20", "de 21 a 30",
               "de 31 a 50", "de 51 a 100", "de 101 a 250", "de 251 a 500", "de 501 a 1 000",
               "de 1 001 y mas"]
ESTRATOS_4 = ["0 a 10", "11 a 50", "51 a 250", "251 y mas"]
AGRUPADOS = {"estratos agrupados", "todos"}

NIVELES = OrderedDict([("Sector", r"\d{2}(?:-\d{2})?"), ("Subsector", r"\d{3}"),
                       ("Rama", r"\d{4}"), ("Subrama", r"\d{5}"), ("Clase", r"\d{6}")])
PATRON_ETIQUETA = re.compile(r"^(Sector|Subsector|Rama|Subrama|Clase)\s+(\S+)$")
PATRON_CUADRO = re.compile(r"Cuadro\s+([A-Z]+\d{2}_\d+)")
PATRON_ENTIDAD = re.compile(r"^\d{2}\s+\S")
PATRON_UNIDADES = re.compile(
    r"^(numero|numero de personas|millones de pesos|miles de pesos|pesos|porcentaje|absoluto|"
    r"unidades|miles de horas.*|horas.*|toneladas|dias|personas|tasa)$")
PATRON_FORMULA = re.compile(r"^([A-Z]{1,2}(\s*=.*)?|.*=.*)$")

FILAS_ENCABEZADO = 40           # filas iniciales donde están título, ID y encabezados
FILAS_ID = 15                   # el ID «Cuadro …» va en las primeras filas (fila 3 en los 96)
MAX_FILAS_VACIAS = 5000         # corte de lectura: algunos libros declaran 1 048 576 filas


class ErrorTabulados(Exception):
    """El lector no puede seguir sin adivinar; `problemas` explica cada motivo."""

    def __init__(self, problemas):
        self.problemas = list(problemas)
        super().__init__("\n".join(self.problemas))


# --------------------------------------------------------------------------- utilidades
def quitar_acentos(texto):
    return "".join(c for c in unicodedata.normalize("NFD", texto) if unicodedata.category(c) != "Mn")


def normalizar(texto):
    """Encabezado normalizado para compararlo: sin la «C» de cifras corregidas, sin números de
    nota pegados, sin acentos, en minúsculas y con espacios simples (analizar_bases_ce.py)."""
    if texto is None:
        return ""
    s = str(texto).replace("\n", " ").replace("\r", " ")
    s = re.sub(r"(?<=[a-záéíóúñ\)])C(?=\s|$)", "", s)
    s = re.sub(r"(?<=3D)C(?=\s|$)", "", s)
    s = re.sub(r"(?<=[a-záéíóúñ])\d+(?=\s|$)", "", s)
    s = quitar_acentos(s).lower()
    return re.sub(r"\s+", " ", s).strip(" .:")


def normalizar_estrato(texto):
    """«02) De  3 a  5» -> «de 3 a 5»; «04) 251 y más» -> «251 y mas»."""
    s = re.sub(r"^\s*\d+\)\s*", "", str(texto))
    return re.sub(r"\s+", " ", quitar_acentos(s).lower()).strip()


def es_texto(v):
    return isinstance(v, str) and v.strip() != ""


def es_numero(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def vacio(v):
    return v is None or (isinstance(v, str) and v.strip() == "")


def sha256(ruta):
    h = hashlib.sha256()
    with open(ruta, "rb") as f:
        for bloque in iter(lambda: f.read(1 << 20), b""):
            h.update(bloque)
    return h.hexdigest()


def nivel_de_codigo(codigo):
    """Nivel SCIAN que corresponde a la forma del código («23» y «48-49» Sector, 3 dígitos
    Subsector, 4 Rama, 5 Subrama, 6 Clase), o None si no es un código SCIAN."""
    for nivel, patron in NIVELES.items():
        if re.fullmatch(patron, codigo):
            return nivel
    return None


def codigos_de(clave):
    """Códigos SCIAN de una industria, tal como los registra el catálogo, en su orden."""
    entrada = catalogo.obtener(clave)
    if entrada is None:
        raise ErrorTabulados([f"La industria «{clave}» no está en motores/catalogo_industrias.py."])
    return [str(c["codigo"]) for c in entrada["codigos"]]


# --------------------------------------------------------------------------- estructuras
class Fuente:
    """Un archivo que trae un cuadro: dónde está su ID."""

    def __init__(self, cuadro, ruta, hoja, fila, columna, titulo):
        self.cuadro, self.ruta, self.hoja = cuadro, Path(ruta), hoja
        self.fila, self.columna, self.titulo = fila, columna, titulo

    def __repr__(self):
        return f"{self.ruta.name} (hoja {self.hoja}, celda {get_column_letter(self.columna)}{self.fila})"


class Renglon:
    """Un renglón nacional del tabulado, sin cambios."""

    def __init__(self, cuadro, fila, estrato, valores):
        self.cuadro = cuadro                      # el Cuadro al que pertenece (archivo y hoja)
        self.fila = fila                          # fila del tabulado (base 1)
        self.estrato = estrato                    # texto del INEGI en la columna de estrato
        self.valores = valores                    # tupla con todo el renglón, tal cual

    def celda(self, col):
        """Origen de una cifra: «archivo | hoja!I3882» (col en base 0)."""
        return f"{self.cuadro.ruta.name} | {self.cuadro.hoja}!{get_column_letter(col + 1)}{self.fila}"


class Unidad:
    """Los renglones nacionales de una unidad SCIAN en un cuadro, clasificados."""

    def __init__(self, codigo, nivel):
        self.codigo, self.nivel = codigo, nivel
        self.total = None                         # renglón sin estrato
        self.estratos = OrderedDict()             # nombre normalizado -> Renglon
        self.agrupados = []                       # «Estratos Agrupados» o «99) Todos»
        self.ausentes = []                        # estratos del esquema que no vienen

    @property
    def confidencial(self):
        """Indica presencia de renglones agrupados, no la causa de cada celda ausente."""
        return bool(self.agrupados)

    def ausencia(self):
        """Describe la ausencia observada, sin inferir ceros ni causas por variable."""
        if not self.ausentes:
            return None
        return ("estrato ausente con renglón agrupado" if self.agrupados
                else "estrato ausente sin causa comprobada")

    def renglones(self):
        return ([self.total] if self.total else []) + list(self.estratos.values()) + self.agrupados


class Cuadro:
    """Lo que el lector obtuvo de un cuadro para las unidades pedidas."""

    def __init__(self, fuente):
        self.id, self.ruta, self.hoja = fuente.cuadro, fuente.ruta, fuente.hoja
        self.titulo = fuente.titulo
        self.sha256 = None
        self.fila_datos = None
        self.encabezados = ()  # filas originales anteriores a los datos
        self.columnas = {}                        # entidad, estrato, denominacion -> col
        self.columnas_codigo = OrderedDict()      # nivel -> col
        self.variables = []                       # (col, ruta de encabezados, unidad de medida)
        self.esquema = None                       # 12, 4 o None (sin estratos)
        self.unidades = OrderedDict()             # código -> Unidad
        self.no_encontrados = []                  # códigos pedidos que el cuadro no trae
        self.sin_total = []                       # unidades encontradas sin renglón Total
        self.notas = []
        self.universo_parcial = []
        self.problemas_ignorados = []             # solo en un cuadro de universo parcial

    def __repr__(self):
        return f"{self.ruta.name} (hoja {self.hoja})"


# --------------------------------------------------------------------------- 1. cuadros
def localizar_cuadros(carpeta, cuadros=CUADROS):
    """{ID: [Fuente, …]} con todos los archivos .xlsx de la carpeta que traen cada cuadro pedido
    en sus primeras filas, y avisos de los archivos que no se pudieron revisar."""
    carpeta = Path(carpeta)
    if not carpeta.is_dir():
        raise ErrorTabulados([f"No existe la carpeta de tabulados: {carpeta}"])
    encontrados = OrderedDict((c, []) for c in cuadros)
    avisos = []
    for ruta in sorted(carpeta.iterdir()):
        if not ruta.is_file() or ruta.name.startswith(("~$", ".")):
            continue
        if ruta.suffix.lower() != ".xlsx":
            avisos.append(f"{ruta.name}: no es .xlsx; no se revisó (si trae un cuadro necesario, "
                          "hay que guardarlo como .xlsx).")
            continue
        try:
            wb = load_workbook(ruta, read_only=True, data_only=True)
        except Exception as e:                    # archivo dañado o protegido
            avisos.append(f"{ruta.name}: no se pudo abrir ({e}); no se revisó.")
            continue
        try:
            for ws in wb.worksheets:
                for i, fila in enumerate(ws.iter_rows(max_row=FILAS_ID, values_only=True), 1):
                    for j, v in enumerate(fila, 1):
                        if not es_texto(v):
                            continue
                        for m in PATRON_CUADRO.finditer(v):
                            if m.group(1) in encontrados:
                                titulo = max((x for x in fila if es_texto(x)), key=len)
                                encontrados[m.group(1)].append(
                                    Fuente(m.group(1), ruta, ws.title, i, j, re.sub(r"\s+", " ", titulo).strip()))
        finally:
            wb.close()
    return encontrados, avisos


def exigir_uno_por_cuadro(candidatos):
    """Se detiene si a algún cuadro le falta archivo o tiene más de uno."""
    problemas = []
    for cuadro, fuentes in candidatos.items():
        if not fuentes:
            problemas.append(f"Falta el cuadro {cuadro} ({CUADROS.get(cuadro, 'cuadro pedido')}): "
                             "ningún archivo de la carpeta lo trae.")
        elif len(fuentes) > 1:
            problemas.append(f"El cuadro {cuadro} viene en {len(fuentes)} archivos: "
                             + "; ".join(repr(f) for f in fuentes)
                             + ". Deja uno solo en la carpeta; el programa no elige.")
    if problemas:
        raise ErrorTabulados(problemas)


# --------------------------------------------------------------------------- 2. encabezados
def _tipo_fila(fila):
    textos = [v for v in fila if es_texto(v)]
    if not textos:
        return "vacia"
    if sum(1 for v in textos if PATRON_UNIDADES.match(normalizar(v))) / len(textos) >= 0.5:
        return "unidades"
    if sum(1 for v in textos if PATRON_FORMULA.match(v.strip())) / len(textos) >= 0.5:
        return "formulas"
    return "texto"


def _rutas(filas_texto, ancho):
    """Ruta jerárquica de cada columna. Una celda combinada solo guarda el texto en su primera
    columna: se arrastra a la derecha, y se corta donde un nivel superior empieza otro grupo."""
    relleno = [[None] * ancho for _ in filas_texto]
    for c in range(ancho):
        nuevo_arriba = False
        for r, fila in enumerate(filas_texto):
            v = fila[c] if c < len(fila) else None
            if es_texto(v):
                relleno[r][c] = v.strip()
                nuevo_arriba = True
            elif not nuevo_arriba and c > 0:
                relleno[r][c] = relleno[r][c - 1]
    rutas = []
    for c in range(ancho):
        niveles = []
        for r in range(len(filas_texto)):
            t = normalizar(relleno[r][c]) if relleno[r][c] else ""
            if t and (not niveles or niveles[-1] != t):
                niveles.append(t)
        rutas.append(" > ".join(niveles))
    return rutas


def _es_fila_de_datos(fila):
    return any(es_texto(v) and (PATRON_ENTIDAD.match(v.strip()) or PATRON_ETIQUETA.match(v.strip()))
               for v in fila[:10])


def analizar_encabezados(cuadro, filas, fila_titulo):
    """Llena columnas, columnas_codigo, variables y fila_datos del cuadro. `filas` son las
    primeras filas de la hoja (listas de valores) y `fila_titulo` la del ID (base 1)."""
    fila_datos = next((i for i in range(fila_titulo, len(filas)) if _es_fila_de_datos(filas[i])), None)
    if fila_datos is None:
        raise ErrorTabulados([f"{cuadro.ruta.name}: no se encontró el primer renglón de datos "
                              f"en las primeras {FILAS_ENCABEZADO} filas."])
    cuadro.fila_datos = fila_datos + 1
    texto, unidades = [], None
    for i in range(fila_titulo, fila_datos):
        tipo = _tipo_fila(filas[i])
        if tipo == "texto":
            texto.append(filas[i])
        elif tipo == "unidades":
            unidades = filas[i]
    ancho = max((c + 1 for f in texto + ([unidades] if unidades else [])
                 for c, v in enumerate(f) if es_texto(v)), default=0)
    rutas = _rutas(texto, ancho)
    medida, actual = [], ""
    for c in range(ancho):
        v = unidades[c] if unidades and c < len(unidades) else None
        if es_texto(v):
            actual = normalizar(v)
        medida.append(actual)
    niveles_min = {n.lower(): n for n in NIVELES}
    for c, ruta in enumerate(rutas):
        partes = ruta.split(" > ") if ruta else []
        if not partes:
            continue
        if "entidad federativa" in partes[0]:
            cuadro.columnas.setdefault("entidad", c)
        elif partes[-1] in niveles_min and partes[0].startswith("codigo"):
            cuadro.columnas_codigo[niveles_min[partes[-1]]] = c
        elif partes[0].startswith("estrato") or partes[0].startswith("tamano de la unidad"):
            cuadro.columnas.setdefault("estrato", c)
        elif partes[0] == "denominacion":
            cuadro.columnas.setdefault("denominacion", c)
    den = cuadro.columnas.get("denominacion")
    for c, ruta in enumerate(rutas):
        if ruta and den is not None and c > den:
            cuadro.variables.append((c, ruta, medida[c]))
    faltan = [n for n, ok in (("entidad federativa", "entidad" in cuadro.columnas),
                              ("código de actividad (Sector … Clase)", bool(cuadro.columnas_codigo)),
                              ("denominación", den is not None)) if not ok]
    if faltan:
        raise ErrorTabulados([f"{cuadro.ruta.name}: no se encontraron por su encabezado las "
                              f"columnas de {', '.join(faltan)}."])


# --------------------------------------------------------------------------- 3 a 6. renglones
def _universo_parcial(textos):
    vistos = []
    for t in textos:
        n = normalizar(t)
        for frase, universo in FRASES_UNIVERSO_PARCIAL.items():
            if frase in n and universo not in vistos:
                vistos.append(universo)
    return vistos


def leer_cuadro(fuente, codigos):
    """Lee un cuadro completo y devuelve un Cuadro con las unidades pedidas (`codigos`, como
    texto). Se detiene ante lo que no sabe clasificar: estrato desconocido, estrato repetido,
    etiqueta de nivel que no corresponde al código, dos esquemas de estratos."""
    pedidos = OrderedDict()
    for cod in codigos:
        cod = str(cod).strip()
        cod = cod[:-2] if cod.endswith(".0") else cod
        nivel = nivel_de_codigo(cod)
        if nivel is None:
            raise ErrorTabulados([f"El código «{cod}» no tiene forma de código SCIAN."])
        pedidos[cod] = nivel
    cuadro = Cuadro(fuente)
    cuadro.sha256 = sha256(fuente.ruta)
    wb = load_workbook(fuente.ruta, read_only=True, data_only=True)
    try:
        ws = wb[fuente.hoja]
        filas = [list(f) for f in ws.iter_rows(max_row=FILAS_ENCABEZADO, values_only=True)]
        analizar_encabezados(cuadro, filas, fuente.fila)
        cuadro.encabezados = tuple(tuple(f) for f in filas[:cuadro.fila_datos - 1])
        problemas, esquemas_vistos = [], set()
        col_ent = cuadro.columnas["entidad"]
        col_est = cuadro.columnas.get("estrato")
        vacias = 0
        for i, fila in enumerate(ws.iter_rows(min_row=cuadro.fila_datos, values_only=True),
                                 cuadro.fila_datos):
            if all(vacio(v) for v in fila):
                vacias += 1
                if vacias > MAX_FILAS_VACIAS:
                    break
                continue
            vacias = 0
            etiquetas = []
            for nivel, c in cuadro.columnas_codigo.items():
                v = fila[c] if c < len(fila) else None
                if es_texto(v):
                    m = PATRON_ETIQUETA.match(v.strip())
                    if m:
                        etiquetas.append((list(NIVELES).index(m.group(1)), m.group(1), m.group(2)))
            ent = fila[col_ent] if col_ent < len(fila) else None
            if not etiquetas:
                textos = [v for v in fila if es_texto(v)]
                es_entidad = es_texto(ent) and PATRON_ENTIDAD.match(ent.strip())
                if textos and not es_entidad and not any(es_numero(v) for v in fila):
                    nota = max(textos, key=len)
                    if len(nota) > 40:
                        cuadro.notas.append(re.sub(r"\s+", " ", nota).strip())
                continue
            if not (es_texto(ent) and normalizar(ent) == "00 eum"):
                continue                          # renglón de una entidad federativa
            _, nivel, cod = max(etiquetas)        # el nivel más fino del renglón es la unidad
            if cod not in pedidos:
                continue
            if nivel != pedidos[cod]:
                problemas.append(f"{cuadro.ruta.name}, fila {i}: «{nivel} {cod}» no corresponde "
                                 f"al nivel de ese código ({pedidos[cod]}).")
                continue
            unidad = cuadro.unidades.setdefault(cod, Unidad(cod, nivel))
            texto_est = fila[col_est] if col_est is not None and col_est < len(fila) else None
            renglon = Renglon(cuadro, i, texto_est, _recortar(fila))
            if vacio(texto_est):
                if unidad.total is not None:
                    problemas.append(f"{cuadro.ruta.name}: la unidad {cod} trae dos renglones de "
                                     f"total (filas {unidad.total.fila} y {i}).")
                unidad.total = renglon
                continue
            est = normalizar_estrato(texto_est)
            if est in AGRUPADOS:
                unidad.agrupados.append(renglon)
            elif est in ESTRATOS_12 or est in ESTRATOS_4:
                esquemas_vistos.add(12 if est in ESTRATOS_12 else 4)
                if est in unidad.estratos:
                    problemas.append(f"{cuadro.ruta.name}: la unidad {cod} repite el estrato "
                                     f"«{texto_est}» (filas {unidad.estratos[est].fila} y {i}).")
                unidad.estratos[est] = renglon
            else:
                problemas.append(f"{cuadro.ruta.name}, fila {i}: estrato desconocido «{texto_est}»; "
                                 "no se adivina a cuál corresponde.")
        if len(esquemas_vistos) > 1:
            problemas.append(f"{cuadro.ruta.name}: mezcla estratos de 12 y de 4; no se sabe cuál usar.")
        cuadro.universo_parcial = _universo_parcial([cuadro.titulo] + cuadro.notas)
        if cuadro.universo_parcial:
            # Un cuadro de universo parcial no se usa (no es comparable ni sumable con los
            # totales): se devuelve marcado para excluirlo con aviso, sin detenerse por su
            # estructura, que puede ser otra (p. ej. varios renglones por unidad).
            cuadro.problemas_ignorados = problemas
            return cuadro
        if problemas:
            raise ErrorTabulados(problemas)
        cuadro.esquema = esquemas_vistos.pop() if esquemas_vistos else None
        lista = ESTRATOS_12 if cuadro.esquema == 12 else ESTRATOS_4 if cuadro.esquema == 4 else []
        for unidad in cuadro.unidades.values():
            unidad.ausentes = [e for e in lista if e not in unidad.estratos]
            unidad.estratos = OrderedDict((e, unidad.estratos[e]) for e in lista if e in unidad.estratos)
        cuadro.no_encontrados = [c for c in pedidos if c not in cuadro.unidades]
        cuadro.sin_total = [c for c in pedidos if c in cuadro.unidades
                            and cuadro.unidades[c].total is None]
        cuadro.unidades = OrderedDict((c, cuadro.unidades[c]) for c in pedidos if c in cuadro.unidades)
    finally:
        wb.close()
    return cuadro


def _recortar(fila):
    fila = list(fila)
    while fila and fila[-1] is None:
        fila.pop()
    return tuple(fila)


# --------------------------------------------------------------------------- entrada principal
def leer_tabulados(carpeta, codigos, cuadros=CUADROS):
    """({ID: Cuadro}, avisos) con los seis cuadros leídos para los `codigos` pedidos. Los
    archivos de universo parcial se excluyen con aviso; después tiene que quedar exactamente
    un archivo por cuadro."""
    candidatos, avisos = localizar_cuadros(carpeta, cuadros)
    leidos = OrderedDict()
    for cuadro_id, fuentes in candidatos.items():
        validos = []
        for fuente in fuentes:
            cuadro = leer_cuadro(fuente, codigos)
            if cuadro.universo_parcial:
                avisos.append(f"{fuente!r}: se excluye, universo parcial "
                              f"({'; '.join(cuadro.universo_parcial)}): no es comparable ni "
                              "sumable con los totales.")
                continue
            validos.append(cuadro)
        candidatos[cuadro_id] = validos
    exigir_uno_por_cuadro(candidatos)
    for cuadro_id, validos in candidatos.items():
        leidos[cuadro_id] = validos[0]
        for cod in validos[0].no_encontrados:
            avisos.append(f"{cuadro_id}: no trae renglones nacionales de {cod}.")
        for cod in validos[0].sin_total:
            avisos.append(f"{cuadro_id}: unidad {cod} sin renglón Total.")
    return leidos, avisos


def leer_industria(carpeta, clave):
    """leer_tabulados con los códigos de la industria tal como los registra el catálogo."""
    return leer_tabulados(carpeta, codigos_de(clave))
