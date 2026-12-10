# -*- coding: utf-8 -*-
"""
NÚCLEO DE LAS SERIES DEL INEGI (paso 1b, tarea S-B del EQUIPO EXCEL)
=====================================================================
Contrato: prompts/07_Series_INEGI.md, sección "Cómo lee un IQY el programa"; plan de
trabajo: PLAN_EQUIPO.md, sección 6.3. Parte de la semilla pruebas/prueba_iqy.py (EQUIPO
WORD, 22-23 oct 2026), que no se modifica.

Este archivo NO se ejecuta solo como programa del paso 1b: lo usarán series_inegi.py (en
la raíz, cuando exista el contrato 5.7 del Excel de series) y las familias
motores/series_scnm.py y motores/series_mensuales.py. Solo librería estándar.

QUÉ HACE
    Lee un IQY del Banco de Indicadores (un archivo de texto con la dirección de la
    consulta y sus parámetros) y pide esa misma consulta al INEGI por POST, igual que
    Excel cuando actualiza la conexión. No usa token.

    El núcleo NO imprime: devuelve los datos y una lista de avisos en español, y quien
    lo llama decide cómo mostrarlos (consola.py, hoja Validacion).

    Si falta un archivo (el IQY, o la copia CSV cuando el INEGI no responde), el nombre
    va en `archivos_faltantes` del resultado (tarea 9.48 e). Quien llama muestra para cada
    uno la tarjeta de instrucciones: consola.tarjeta_insumo(nombre,
    datos/series/comunes/INSTRUCCIONES.md, carpeta), como pruebas/prueba_series_inegi.py.
"""
import csv
from datetime import datetime
from html.parser import HTMLParser
import os
from pathlib import Path
import re
import socket
import tempfile
import urllib.error
import urllib.request

# Dirección que usan hoy los IQY del Banco (formato fijado el 22 oct 2026 con el primer
# IQY real). Si un IQY trae otra, se avisa: puede que el INEGI la haya cambiado y el
# lector necesite revisión.
DIRECCION_ESPERADA = "inegi.org.mx/app/indicadores/exportacion.aspx"
TIEMPO_ESPERA = 90               # segundos que se espera la respuesta del INEGI
AGENTE = "Mozilla/5.0 (programa MIP, series del INEGI)"

# Tabla de datos de la respuesta: la identifican sus encabezados, nunca su posición.
ENCABEZADO_PERIODO = "Periodos"
ENCABEZADO_GEO = "Área geográfica"
ENCABEZADO_MARCA = "Marca"
# Periodo "AAAA" o "AAAA/MM" (mes o trimestre) con una marca opcional separada por espacio
# ("2026/02 r1" revisado, "2026/08 p1" preliminar). Decisión de la tutora del 23 oct 2026:
# se usa siempre el último periodo, aunque traiga marca.
PATRON_PERIODO = re.compile(r"^(\d{4}(?:/\d{2})?)(?:\s+/?([A-Za-z]\d+))?$")
NO_DISPONIBLE = "ND"             # así escribe el Banco lo que no publica; nunca se vuelve 0
FRECUENCIAS = ("Anual", "Semestral", "Trimestral", "Mensual", "Quincenal", "Semanal", "Diaria")
SEPARADOR_RUTA = " > "           # el encabezado de cada serie es su ruta en el árbol del Banco

# Copia CSV de cada consulta: junto al IQY, "<nombre del IQY>_AAAA-MM-DD.csv", en UTF-8 con
# BOM (utf-8-sig) para que Excel en español lea bien los acentos. Guarda la respuesta
# COMPLETA del INEGI, columnas repetidas incluidas; la regla de repetidas se aplica al
# leerla (decisión de Alejandro, 25 oct 2026). Es la evidencia de cada cifra.
CODIFICACION_COPIA = "utf-8-sig"
PATRON_NOTA = re.compile(r"(?i)^(fuente|notas? y llamadas|/[a-z]\d)")

# Estado de cada serie para Validacion (prompt 07, "Cómo lee un IQY", punto 5).
ESTADO_ACTUALIZADA = "actualizada"
ESTADO_COPIA_ANTERIOR = "con copia anterior"
ESTADO_SIN_DATOS = "sin datos"


class SinRespuesta(Exception):
    """El INEGI no respondió: sin internet, tiempo agotado o error del servidor. El
    mensaje está en español y se puede mostrar tal cual."""


class TablaNoEsperada(Exception):
    """La respuesta no trae la tabla de datos con los encabezados esperados. No se escribe
    nada: quien llama usa la copia anterior y lo avisa (prompt 07, "Cómo lee un IQY",
    punto 5)."""


def leer_iqy(ruta):
    """Lee un IQY y devuelve (dirección, parámetros, avisos).

    La dirección es la primera línea que empieza con "http"; los parámetros son las
    líneas que siguen, tal cual (en los IQY del Banco es una sola línea, con cveser=,
    ramas=, aamin=, aamax= y demás). Si vienen en varias líneas se unen con "&", que es
    como se separan los parámetros de una consulta. No se cambia ni se quita ninguno.
    Si el archivo no trae una dirección http, no es un IQY del Banco: ValueError."""
    ruta = Path(ruta)
    lineas = [l.strip() for l in ruta.read_text(encoding="utf-8-sig", errors="replace").splitlines()
              if l.strip()]
    i_dir = next((i for i, l in enumerate(lineas) if l.lower().startswith("http")), None)
    if i_dir is None:
        raise ValueError(f"El archivo {ruta.name} no trae una dirección http: no es un IQY del "
                         "Banco de Indicadores.")
    direccion = lineas[i_dir]
    parametros = "&".join(lineas[i_dir + 1:])
    avisos = []
    if DIRECCION_ESPERADA not in direccion:
        avisos.append(f"{ruta.name}: la dirección no es la conocida ({DIRECCION_ESPERADA}); si el "
                      "INEGI la cambió, hay que revisar el lector.")
    if not parametros:
        avisos.append(f"{ruta.name}: el IQY no trae parámetros después de la dirección.")
    return direccion, parametros, avisos


def pedir_tabla(direccion, parametros):
    """Pide la consulta al INEGI por POST, con los parámetros del IQY tal cual (igual que
    Excel). Devuelve (texto de la respuesta, fecha y hora de la descarga "AAAA-MM-DD
    HH:MM:SS"). El texto se decodifica con el charset que declara el INEGI (UTF-8 si no
    declara ninguno).

    Si no hay internet, se agota el tiempo de espera o el servidor responde con error,
    lanza SinRespuesta con un mensaje claro; quien llama decide si usa la última copia."""
    req = urllib.request.Request(direccion, data=parametros.encode("utf-8"),
                                 headers={"User-Agent": AGENTE})
    try:
        with urllib.request.urlopen(req, timeout=TIEMPO_ESPERA) as r:
            cuerpo = r.read()
            charset = r.headers.get_content_charset() or "utf-8"
    except urllib.error.HTTPError as e:
        raise SinRespuesta(f"El INEGI respondió con error {e.code} ({e.reason}).") from e
    except urllib.error.URLError as e:
        raise SinRespuesta(f"No se pudo conectar con el INEGI (sin internet o dirección "
                           f"inaccesible): {e.reason}.") from e
    except (TimeoutError, socket.timeout) as e:      # en Python 3.8 son clases distintas
        raise SinRespuesta(f"El INEGI no respondió en {TIEMPO_ESPERA} segundos.") from e
    momento = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    return cuerpo.decode(charset, errors="replace"), momento


class _Tablas(HTMLParser):
    """Todas las tablas del HTML como listas de filas de texto (espacios normalizados).

    Cada fila va a la tabla que la contiene, aunque haya tablas dentro de tablas. La
    respuesta del INEGI trae la tabla de datos (tableContainerSinScroll) dentro de una
    tabla de maquetación (tablePrincipalSinScroll), que después de ella tiene una fila
    espaciadora vacía (<tr><td></td></tr>) y luego la tabla de notas. Hasta el 30 oct 2026
    este lector no seguía los </table>: esa fila se sumaba a la tabla de datos y se avisaba
    en cada descarga como "(fila vacía)" (comprobado en los 5 IQY de Calzado). Por eso se
    lleva la lista de tablas abiertas: la que se cierra ya no recibe filas."""

    def __init__(self):
        super().__init__()
        self.tablas = []
        # Tablas abiertas, la más interna al final; de cada una, sus filas y la fila y la
        # celda que se están leyendo (None si no hay ninguna abierta).
        self.abiertas = []

    def handle_starttag(self, tag, attrs):
        if tag == "table":
            self.tablas.append([])
            self.abiertas.append({"filas": self.tablas[-1], "fila": None, "celda": None})
        elif self.abiertas and tag == "tr":
            self.abiertas[-1]["fila"] = []
        elif self.abiertas and tag in ("td", "th"):
            self.abiertas[-1]["celda"] = ""

    def handle_endtag(self, tag):
        if not self.abiertas:
            return
        t = self.abiertas[-1]
        if tag == "table":
            self.abiertas.pop()
        elif tag in ("td", "th") and t["fila"] is not None and t["celda"] is not None:
            t["fila"].append(re.sub(r"\s+", " ", t["celda"]).strip())
            t["celda"] = None
        elif tag == "tr" and t["fila"] is not None:
            t["filas"].append(t["fila"])
            t["fila"] = None

    def handle_data(self, data):
        if self.abiertas and self.abiertas[-1]["celda"] is not None:
            self.abiertas[-1]["celda"] += data


def describir_encabezado(encabezado):
    """Partes de un encabezado de serie del Banco. El encabezado es la ruta completa en el
    árbol, con " > " entre carpetas; la serie es el ÚLTIMO tramo, por ejemplo
    "3162 Fabricación de calzado (Millones de pesos a precios de 2018) Trimestral /f1 /p1 /r1".
    Puede haber paréntesis en tramos anteriores ("(EMIM). Serie 2018", "(SCIAN 2018)"), así
    que la unidad es el ÚLTIMO paréntesis del ÚLTIMO tramo. Devuelve un diccionario con
    encabezado (completo), nombre (último tramo sin unidad, frecuencia ni llamadas),
    unidad, frecuencia y llamadas (lista sin repetir, en el orden en que aparecen: una ruta
    de la EMIM las trae dos veces). Lo que no se encuentra queda como texto vacío."""
    tramo = encabezado.split(SEPARADOR_RUTA)[-1].strip()
    nombre, unidad, resto = tramo, "", ""
    i_abre = tramo.rfind("(")
    i_cierra = tramo.find(")", i_abre) if i_abre >= 0 else -1
    if i_abre >= 0 and i_cierra > i_abre:
        nombre = tramo[:i_abre].strip()
        unidad = tramo[i_abre + 1:i_cierra].strip()
        resto = tramo[i_cierra + 1:]
    llamadas = []
    for ll in re.findall(r"/[A-Za-z]\d*", resto):
        if ll not in llamadas:
            llamadas.append(ll)
    sin_llamadas = re.sub(r"/[A-Za-z]\d*", " ", resto).split()
    frecuencia = next((p for p in sin_llamadas if p in FRECUENCIAS), "")
    if not unidad:
        # Sin paréntesis no hay unidad que separar: el nombre es el tramo sin frecuencia
        # ni llamadas.
        nombre = re.sub(r"/[A-Za-z]\d*", " ", tramo)
        nombre = " ".join(p for p in nombre.split() if p not in FRECUENCIAS)
        frecuencia = frecuencia or next((p for p in tramo.split() if p in FRECUENCIAS), "")
        llamadas = llamadas or list(dict.fromkeys(re.findall(r"/[A-Za-z]\d*", tramo)))
    return {"encabezado": encabezado, "nombre": nombre, "unidad": unidad,
            "frecuencia": frecuencia, "llamadas": llamadas}


def es_no_disponible(valor):
    """True si el Banco marcó la celda como no disponible ("ND"). Nunca se vuelve 0."""
    return valor.strip().upper() == NO_DISPONIBLE


def leer_tabla(html):
    """Saca de la respuesta del INEGI la tabla de datos y lo que pedirá Validacion.

    La tabla de datos es la que empieza con los encabezados "Periodos" y "Área
    geográfica"; si no aparece, lanza TablaNoEsperada y no se escribe nada. Cada fila
    queda como [periodo sin marca, marca ("r1", "p1" o vacía), área geográfica, valores…].
    Los valores se guardan como TEXTO, tal como los da el INEGI ("6760914.2520000003"): se
    convierten a número cuando se calcule, no aquí, para que la copia CSV sea exactamente
    la respuesta. Una celda vacía queda vacía y "ND" queda como "ND" (no disponible);
    ninguna se convierte en 0.

    Devuelve un diccionario:
        encabezados  Periodos, Marca, Área geográfica y el encabezado completo de cada serie
        series       una entrada por serie (describir_encabezado) con su columna, más
                     cuántas celdas vienen vacías y cuántas "ND"
        filas        las filas de datos, en el orden del INEGI
        notas        notas, llamadas y fuente del pie de la respuesta
        avisos       lo que el usuario debe saber (filas que no son periodos, "ND")
    Las columnas repetidas se quitan aparte (quitar_repetidas), no aquí."""
    p = _Tablas()
    p.feed(html)
    datos, notas = None, []
    for t in p.tablas:
        if datos is None and t and t[0] and t[0][0].strip().lower() == ENCABEZADO_PERIODO.lower():
            datos = t
            continue
        for f in t:
            for c in f:
                if PATRON_NOTA.match(c) and c not in notas:
                    notas.append(c)
    if datos is None:
        raise TablaNoEsperada("La respuesta del INEGI no trae una tabla con el encabezado "
                              f"\"{ENCABEZADO_PERIODO}\": cambió el formato o la consulta falló.")
    return _armar_tabla(datos[0], datos[1:], notas)


def _fila_descartada(posicion, fila, antes, filas):
    """Cómo se nombra en el aviso una fila de la tabla de datos que no es un periodo: su
    posición, qué trae y entre qué periodos quedó, para que quien lea vea si puede faltar
    un dato. Es "vacía" solo si TODAS sus celdas están vacías o traen solo espacios; si el
    periodo está vacío pero otra celda trae algo, es "sin periodo" y se muestra lo que
    trae. `antes` = cuántos periodos se leyeron antes de ella; `filas` = los periodos de
    toda la tabla."""
    primera = fila[0].strip() if fila else ""
    textos = [c.strip() for c in fila if c and c.strip()]
    if not textos:
        que = "vacía"
    elif not primera:
        que = f"sin periodo; trae {textos[:3]}"
    else:
        que = f"«{primera[:60]}{'…' if len(primera) > 60 else ''}»"
    previo = " ".join(filas[antes - 1][:2]).strip() if antes else ""
    siguiente = " ".join(filas[antes][:2]).strip() if antes < len(filas) else ""
    if previo and siguiente:
        lugar = f"entre {previo} y {siguiente}"
    elif previo:
        lugar = f"después del último periodo, {previo}"
    elif siguiente:
        lugar = f"antes del primer periodo, {siguiente}"
    else:
        lugar = "la tabla no trae ningún periodo"
    return f"fila {posicion} ({que}, {lugar})"


def _armar_tabla(crudo, filas_crudas, notas):
    """Parte común de leer_tabla y leer_copia. crudo = encabezados tal como los da el
    INEGI (Periodos, Área geográfica, una columna por serie); filas_crudas = filas con el
    periodo y su marca juntos en la primera celda ("2026/02 r1"). Ver leer_tabla."""
    if len(crudo) < 3 or crudo[1].strip().lower() != ENCABEZADO_GEO.lower():
        raise TablaNoEsperada(f"Encabezados inesperados en la tabla de datos: {crudo[:3]}.")

    avisos, filas, descartadas = [], [], []
    ancho = len(crudo)
    for posicion, f in enumerate(filas_crudas, 1):
        primera = f[0].strip() if f else ""
        m = PATRON_PERIODO.match(primera)
        if not m:
            # Nunca se descarta una fila en silencio (decisión del 23 oct 2026): se avisa con
            # su posición y los periodos entre los que quedó (_fila_descartada).
            descartadas.append((posicion, f, len(filas)))
            continue
        resto = (list(f[1:]) + [""] * ancho)[:ancho - 1]
        filas.append([m.group(1), m.group(2) or ""] + resto)
    detalle = "; ".join(_fila_descartada(p, f, antes, filas) for p, f, antes in descartadas)
    if descartadas:
        avisos.append(f"{len(descartadas)} fila(s) de la tabla no son periodos y no se guardan "
                      f"(contadas desde la primera fila después de los encabezados): {detalle}.")
    if not filas:
        motivo = (f"trae {len(descartadas)} fila(s) y ninguna es un periodo: {detalle}"
                  if descartadas else "después de los encabezados no viene ninguna fila")
        raise TablaNoEsperada(f"La tabla de datos no trae ningún periodo reconocible: {motivo}.")

    encabezados = [crudo[0], ENCABEZADO_MARCA] + crudo[1:]
    series = []
    for j in range(3, len(encabezados)):
        if not encabezados[j]:
            continue
        info = describir_encabezado(encabezados[j])
        valores = [f[j] for f in filas]
        info["columna"] = j
        info["vacias"] = sum(1 for v in valores if not v.strip())
        info["no_disponibles"] = sum(1 for v in valores if es_no_disponible(v))
        if not info["unidad"]:
            avisos.append(f"Serie sin unidad entre paréntesis en su último tramo: "
                          f"{encabezados[j][-120:]}")
        if info["no_disponibles"]:
            periodos_nd = [f"{f[0]} {f[1]}".strip() for f in filas if es_no_disponible(f[j])]
            avisos.append(f"\"{info['nombre']}\" ({info['unidad']}): {info['no_disponibles']} "
                          f"periodo(s) sin dato publicado (ND): {periodos_nd}")
        series.append(info)
    return {"encabezados": encabezados, "series": series, "filas": filas,
            "notas": notas, "avisos": avisos}


def _es_numero(texto):
    """True si la celda trae una cifra ("125104.0000000000", "-3.5"); False si está vacía o
    trae "ND", "-" u otro texto. Solo la usa quitar_repetidas; aquí no se convierte nada."""
    t = str(texto).strip().replace(",", "") if texto is not None else ""
    if t.lower() in ("nan", "inf", "+inf", "-inf", "infinity", "+infinity", "-infinity"):
        return False
    try:
        float(t)
    except ValueError:
        return False
    return True


def claves_distintas(parametros):
    """Claves de serie del parámetro cveser= del IQY, sin repetir y en su orden. Un IQY
    puede pedir dos veces la misma clave (S4_S5_S6 trae 702139 y 702145 dos veces, una
    por cada carpeta del árbol); cuenta una sola vez."""
    m = re.search(r"(?:^|&)cveser=([^&]*)", parametros)
    if not m:
        return []
    return list(dict.fromkeys(c.strip() for c in m.group(1).split(",") if c.strip()))


def quitar_repetidas(tabla, n_claves=None):
    """Quita las columnas repetidas de una tabla de leer_tabla y devuelve una tabla NUEVA
    (la original no se toca) con dos campos más para Validacion:
        columnas_quitadas  una entrada por columna quitada: su encabezado completo y el de
                           la columna que se conservó
        claves_esperadas   número de claves distintas del IQY (n_claves), o None
    Al final compara cuántas series quedan con n_claves: si no coincide lo anota en los
    avisos con las dos cifras. No detiene la lectura; Validacion lo registra.

    REGLA (decisión de Alejandro del 9 dic 2026; la anterior, del 25 oct 2026, comparaba
    solo el nombre del último tramo): una columna es la misma serie que otra ya conservada
    SOLO si coinciden las DOS cosas:
      1. el ENCABEZADO COMPLETO: la ruta entera en el árbol del Banco, con su unidad,
         frecuencia y llamadas, y
      2. todos sus valores, periodo por periodo.
    Además, una columna SIN NINGÚN NÚMERO (todo "ND", vacía o "-") nunca cuenta como
    repetida: no trae ninguna cifra que pruebe que es la misma serie, y quitarla borraría la
    evidencia de que el INEGI no la publica.
    Los casos que justifican la regla:
      - S7 (puestos de trabajo): la serie de "dependientes" y la de "no dependientes" de una
        rama tienen el MISMO último tramo ("4842 Autotransporte de carga especializado
        (Número de unidades)"); cambian en un tramo anterior de la ruta. En 2381, 2382, 2383,
        4842 y 4922 las dos vienen todas en "ND": con la regla del 25 oct se perdían las
        cinco de "no dependientes" y quedaban 95 series de 100 claves (comprobado el 9 dic
        2026 con la consulta común de S7).
      - S3, S4_S5_S6 y S7: series DISTINTAS con valores iguales y nombres distintos: un
        subsector de una sola rama y esa rama (323 y 3231 en S3), una rama de una sola clase
        y esa clase (3161 y 316110 en la EMIM), o una rama que iguala a su subsector (3152 y
        Total 315, no dependientes de 2025: 2,168; 2389 y Total 238, dependientes): se
        conservan. La semilla pruebas/prueba_iqy.py quitaba por valores iguales y perdía
        3231, 3241 y 316110 sin nombrarlos."""
    encab = tabla["encabezados"]
    filas = tabla["filas"]
    conservadas = {}                   # (encabezado completo, valores) -> encabezado conservado
    quitar, columnas_quitadas, avisos = set(), [], list(tabla["avisos"])
    for info in tabla["series"]:
        j = info["columna"]
        valores = tuple(f[j] for f in filas)
        if not any(_es_numero(v) for v in valores):
            continue                   # sin cifras no hay con qué probar que es la misma serie
        llave = (encab[j].strip(), valores)
        if llave in conservadas:
            quitar.add(j)
            columnas_quitadas.append({"encabezado": encab[j], "se_conserva": conservadas[llave]})
            avisos.append(f"Columna repetida quitada: «{encab[j]}» (mismo encabezado completo y "
                          "mismos valores que otra columna, que se conserva).")
        else:
            conservadas[llave] = encab[j]
    quedan = [j for j in range(len(encab)) if j not in quitar]
    nueva_pos = {j: k for k, j in enumerate(quedan)}
    series = []
    for info in tabla["series"]:
        if info["columna"] not in quitar:
            series.append(dict(info, columna=nueva_pos[info["columna"]]))
    if n_claves is not None and len(series) != n_claves:
        avisos.append(f"Quedan {len(series)} series y el IQY pide {n_claves} claves distintas: "
                      "revisar la respuesta del INEGI antes de usarla.")
    return {"encabezados": [encab[j] for j in quedan],
            "series": series,
            "filas": [[f[j] for j in quedan] for f in filas],
            "notas": list(tabla["notas"]),
            "avisos": avisos,
            "columnas_quitadas": columnas_quitadas,
            "claves_esperadas": n_claves}


# ----------------------------------------------------------------- copias CSV
def _patron_copia(ruta_iqy):
    """Nombre exacto de las copias de un IQY: "<nombre del IQY>_AAAA-MM-DD.csv". Así el
    CSV de un IQY no se confunde con el de otro cuyo nombre empiece igual."""
    return re.compile(rf"^{re.escape(Path(ruta_iqy).stem)}_(\d{{4}}-\d{{2}}-\d{{2}})\.csv$")


def ultima_copia(ruta_iqy, carpeta_copias=None):
    """(ruta, fecha "AAAA-MM-DD") de la copia con la fecha MÁS RECIENTE en el nombre, entre
    las que tienen exactamente la forma "<nombre del IQY>_AAAA-MM-DD.csv" en la carpeta del
    IQY y, si se indica, también en carpeta_copias; (None, None) si no hay ninguna. A igual
    fecha gana la de carpeta_copias, que es donde se acaba de guardar."""
    patron = _patron_copia(ruta_iqy)
    carpetas = [Path(ruta_iqy).parent]
    if carpeta_copias is not None and Path(carpeta_copias).is_dir():
        carpetas.append(Path(carpeta_copias))
    copias = sorted((m.group(1), k, p) for k, carpeta in enumerate(carpetas)
                    for p in carpeta.iterdir()
                    if p.is_file() and (m := patron.match(p.name)))
    if not copias:
        return None, None
    fecha, _k, ruta = copias[-1]
    return ruta, fecha


def guardar_copia(tabla, ruta_iqy, fecha, carpeta_copias=None):
    """Guarda la respuesta COMPLETA del INEGI (tabla de leer_tabla, antes de quitar
    repetidas) como "<nombre del IQY>_<fecha>.csv" junto al IQY, en utf-8-sig: encabezados
    (Periodos, Marca, Área geográfica, una columna por serie), una fila por periodo con los
    valores como texto, y al final las notas y la fuente, una por fila. Solo se llama
    después de leer bien la respuesta (tabla encontrada y periodos leídos). Si se indica
    carpeta_copias, la copia va ahí en lugar de junto al IQY (por ejemplo, para probar
    sin escribir en datos/); la carpeta se crea si no existe.

    Se escribe primero en un archivo temporal de la MISMA carpeta y después se renombra:
    si algo corta la escritura a la mitad, la copia anterior del día sigue intacta. Si el
    renombrado falla (por ejemplo, la copia está abierta en Excel), se borra el temporal y
    se lanza OSError con el motivo. Devuelve la ruta de la copia."""
    carpeta = Path(carpeta_copias) if carpeta_copias is not None else Path(ruta_iqy).parent
    carpeta.mkdir(parents=True, exist_ok=True)
    destino = carpeta / f"{Path(ruta_iqy).stem}_{fecha}.csv"
    fd, temporal = tempfile.mkstemp(prefix=f".{destino.stem}_", suffix=".tmp", dir=carpeta)
    try:
        with os.fdopen(fd, "w", newline="", encoding=CODIFICACION_COPIA) as f:
            w = csv.writer(f)
            w.writerow(tabla["encabezados"])
            w.writerows(tabla["filas"])
            for n in tabla["notas"]:
                w.writerow([n])
        os.replace(temporal, destino)
    except OSError as e:
        if os.path.exists(temporal):
            os.remove(temporal)
        raise OSError(f"No se pudo guardar la copia {destino.name} ({e}); la copia anterior "
                      "no se tocó. ¿Está abierta en Excel?") from e
    return destino


def leer_copia(ruta_copia):
    """Lee una copia CSV y la devuelve con la misma forma que leer_tabla (respuesta
    completa, antes de quitar repetidas). Acepta las dos formas de copia: las nuevas, con
    la columna "Marca" (desde el 23 oct 2026), y las del 22 oct, sin ella (Periodos, Área
    geográfica, series), a las que se les pone la marca vacía. Lee utf-8 con o sin BOM.
    Las filas de una sola celda que son notas o fuente van a notas; cualquier otra fila
    que no sea un periodo se avisa. Si la copia no trae los encabezados esperados, lanza
    TablaNoEsperada."""
    with open(ruta_copia, newline="", encoding=CODIFICACION_COPIA) as f:
        filas = [r for r in csv.reader(f)]
    if not filas:
        raise TablaNoEsperada(f"La copia {Path(ruta_copia).name} está vacía.")
    encab = filas[0]
    con_marca = len(encab) > 2 and encab[1].strip() == ENCABEZADO_MARCA
    crudo = [encab[0]] + encab[2:] if con_marca else list(encab)
    filas_crudas, notas = [], []
    for r in filas[1:]:
        celdas = [c for c in r if c.strip()]
        if len(celdas) == 1 and PATRON_NOTA.match(celdas[0]):
            notas.append(celdas[0])
            continue
        if con_marca and len(r) > 1:
            # Periodo y marca vuelven a juntarse como los da el INEGI ("2026/02 r1") para
            # leerlos con la misma regla que la respuesta.
            r = [f"{r[0]} {r[1]}".strip()] + r[2:]
        filas_crudas.append(r)
    return _armar_tabla(crudo, filas_crudas, notas)


# ------------------------------------------------------------- serie completa
def obtener_serie(ruta_iqy, carpeta_copias=None):
    """Trae la serie de un IQY y devuelve todo lo que pedirá la hoja Validacion.
    carpeta_copias (opcional): dónde guardar la copia del día y dónde buscar también la
    última copia; por omisión, la carpeta del IQY.

    1. Lee el IQY y pide la consulta al INEGI.
    2. Si la respuesta trae la tabla esperada: guarda la copia del día (respuesta completa)
       y la serie queda "actualizada".
    3. Si no hay internet o la respuesta no trae la tabla esperada: no escribe nada, usa la
       copia con la fecha más reciente y la serie queda "con copia anterior", con la fecha
       de esos datos en los avisos. Si tampoco hay copia, queda "sin datos" y no se inventa
       nada.
    En los dos primeros casos se quitan las columnas repetidas (quitar_repetidas) y se
    comprueba que queden tantas series como claves distintas pide el IQY.
    Si el IQY no existe, la serie queda "sin datos" sin consultar al INEGI.

    Devuelve un diccionario con: iqy, direccion, estado, descarga (fecha y hora, o None si
    no se descargó), copia (ruta de la copia guardada o usada, o None), fecha_datos
    ("AAAA-MM-DD" de la descarga o de la copia usada), observaciones, primer_periodo y
    ultimo_periodo (con su marca, "2026/02 r1"), series (nombre, unidad, frecuencia,
    llamadas, encabezado, columna, celdas vacías y "ND"), notas, columnas_quitadas,
    claves_esperadas, tabla (la tabla sin repetidas, para los cálculos), avisos y
    archivos_faltantes: lista vacía, o el nombre del IQY si no existe, o
    "<nombre del IQY>_AAAA-MM-DD.csv" si el INEGI no respondió y no hay copia (el IQY sí
    está; lo que falta es la copia que escribe el programa). Una copia que existe pero no
    se puede leer no es un archivo faltante: va en los avisos."""
    ruta_iqy = Path(ruta_iqy)
    resultado = {"iqy": ruta_iqy.name, "direccion": None, "estado": ESTADO_SIN_DATOS,
                 "descarga": None, "copia": None, "fecha_datos": None, "observaciones": 0,
                 "primer_periodo": None, "ultimo_periodo": None, "series": [], "notas": [],
                 "columnas_quitadas": [], "claves_esperadas": None, "tabla": None,
                 "avisos": [], "archivos_faltantes": []}
    if not ruta_iqy.is_file():
        resultado["avisos"].append(f"{ruta_iqy.name}: no existe en {ruta_iqy.parent}; la serie "
                                   "queda sin datos.")
        resultado["archivos_faltantes"].append(ruta_iqy.name)
        return resultado
    direccion, parametros, avisos = leer_iqy(ruta_iqy)
    n_claves = len(claves_distintas(parametros))
    resultado.update(direccion=direccion, claves_esperadas=n_claves, avisos=avisos)
    try:
        html, momento = pedir_tabla(direccion, parametros)
        completa = leer_tabla(html)
    except (SinRespuesta, TablaNoEsperada) as e:
        avisos.append(f"{ruta_iqy.name}: {e}")
        ruta_copia, fecha = ultima_copia(ruta_iqy, carpeta_copias)
        if ruta_copia is None:
            avisos.append(f"{ruta_iqy.name}: no hay copia anterior; la serie queda sin datos.")
            # El nombre lleva la forma de las copias (_patron_copia) con la fecha en letras,
            # para que la tarjeta muestre la sección de las copias CSV, no la del IQY.
            resultado["archivos_faltantes"].append(f"{ruta_iqy.stem}_AAAA-MM-DD.csv")
            return resultado
        try:
            completa = leer_copia(ruta_copia)
        except TablaNoEsperada as e2:
            avisos.append(f"{ruta_iqy.name}: la copia {ruta_copia.name} no se pudo leer ({e2}); "
                          "la serie queda sin datos.")
            return resultado
        avisos.append(f"{ruta_iqy.name}: se usan los datos del {fecha} (copia {ruta_copia.name}); "
                      "no están actualizados.")
        resultado.update(estado=ESTADO_COPIA_ANTERIOR, copia=str(ruta_copia), fecha_datos=fecha)
    else:
        resultado.update(estado=ESTADO_ACTUALIZADA, descarga=momento, fecha_datos=momento[:10])
        try:
            resultado["copia"] = str(guardar_copia(completa, ruta_iqy, momento[:10],
                                                   carpeta_copias))
        except OSError as e:
            avisos.append(f"{ruta_iqy.name}: {e}")
    tabla = quitar_repetidas(completa, n_claves)
    claves_no_cuadran = bool(n_claves) and len(tabla["series"]) != n_claves
    copia_vieja = resultado["estado"] == ESTADO_COPIA_ANTERIOR
    # Con copia anterior, el aviso general de claves ("revisar la respuesta del INEGI") no
    # aplica: lo sustituye el de la copia, que dice su fecha.
    avisos.extend(f"{ruta_iqy.name}: {a}" for a in tabla["avisos"]
                  if not (copia_vieja and claves_no_cuadran and a.startswith("Quedan ")))
    if copia_vieja and claves_no_cuadran:
        avisos.append(f"{ruta_iqy.name}: la copia del {resultado['fecha_datos']} no pasa la "
                      f"comprobación de claves: trae {len(tabla['series'])} series y el IQY "
                      f"pide {n_claves} (probablemente se hizo con el lector anterior, que "
                      "quitaba series distintas con valores iguales).")
    filas = tabla["filas"]
    resultado.update(observaciones=len(filas),
                     primer_periodo=f"{filas[0][0]} {filas[0][1]}".strip(),
                     ultimo_periodo=f"{filas[-1][0]} {filas[-1][1]}".strip(),
                     series=tabla["series"], notas=tabla["notas"],
                     columnas_quitadas=tabla["columnas_quitadas"], tabla=tabla)
    return resultado
