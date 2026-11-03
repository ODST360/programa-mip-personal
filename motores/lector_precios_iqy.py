# -*- coding: utf-8 -*-
"""
LECTOR DE IQY DE LA HERRAMIENTA DE ÍNDICES DE PRECIOS DEL INEGI
================================================================
28 oct 2026, EQUIPO WORD, como exploración en `pruebas/`; el 30 oct 2026 pasó a `motores/`
porque la familia mensual (`motores/series_mensuales.py`, tarea W-B) lo necesita para el
INPC por genérico (S9) y el INPP por rama y clase (S10), fuentes decididas el 29 oct (PLAN
6.3, vía híbrida). Solo librería estándar. Formato de la respuesta:
`pruebas/prueba_iqy_precios.py` y la sección 6 de
`documentos/Exploracion_fuentes_series_2026-10-28.md`. Lo revisa el EQUIPO EXCEL como dueño
de `motores/`; si prefiere fundirlo con el núcleo, la salida ya es la misma.

QUÉ HACE
    Lee un IQY generado por inegi.org.mx/app/indicesdeprecios (INPC por genérico, INPP por
    rama y clase), pide la consulta al INEGI por POST sin token y devuelve LA MISMA
    ESTRUCTURA que `obtener_serie` del núcleo del EQUIPO EXCEL (rama borrador/s-b-nucleo):
    el mismo diccionario, la misma tabla (Periodos, Marca, Área geográfica, una columna por
    serie) y los mismos estados ("actualizada", "con copia anterior", "sin datos"). Así
    quien consuma series no distingue si vinieron del Banco de Indicadores o de índices de
    precios, salvo por los campos que dicen el origen.

DIFERENCIAS CON EL IQY DEL BANCO (se avisan en cada resultado)
    - El IQY viene en Windows-1252 y trae preguntas de Excel entre corchetes (años) y los
      campos _tipo e _info; enviados tal cual el servidor da error 500. Aquí los años se
      sustituyen por 1900 y 9999 (todo lo disponible) y _tipo e _info se quitan.
    - La respuesta no trae Área geográfica ni marca p1/r1 por periodo: las dos columnas
      quedan vacías. Los periodos vienen como "Ene 1969" y se escriben "1969/01", igual que
      el Banco.
    - No trae la ruta del árbol con " > ": el encabezado de cada serie se arma con el Título
      (ruta separada por comas) en la forma que lee describir_encabezado del núcleo:
      "<ruta> > <código y nombre> (<unidad>) <periodicidad>".
    - La fila "Fecha" de los metadatos trae en realidad la CLAVE de la serie; se guarda como
      clave y se compara con las claves pedidas en _series.
    - Los valores se guardan como texto tal como llegan (doce decimales); una celda vacía
      queda vacía; nunca se convierte en 0.
"""
import csv
import os
import re
import socket
import tempfile
import urllib.error
import urllib.request
from datetime import datetime
from html.parser import HTMLParser
from pathlib import Path

DIRECCION_ESPERADA = "inegi.org.mx/app/indicesdepreciosv2/Exportacion.aspx"
TIEMPO_ESPERA = 90
AGENTE = "Mozilla/5.0 (programa MIP, series del INEGI)"
CODIFICACION_IQY = "latin-1"           # así lo escribe la herramienta de índices de precios
CODIFICACION_COPIA = "utf-8-sig"
ENCABEZADO_PERIODO, ENCABEZADO_MARCA, ENCABEZADO_GEO = "Periodos", "Marca", "Área geográfica"
SEPARADOR_RUTA = " > "
MESES = {"ene": "01", "feb": "02", "mar": "03", "abr": "04", "may": "05", "jun": "06",
         "jul": "07", "ago": "08", "sep": "09", "oct": "10", "nov": "11", "dic": "12"}
PATRON_PERIODO_INEGI = re.compile(r"^([A-Za-z]{3})\s+(\d{4})$")     # "Ene 1969"
PATRON_PERIODO = re.compile(r"^(\d{4})/(\d{2})$")                     # "1969/01"
# Filas de metadatos de la respuesta, por su rótulo (primera celda); nunca por posición.
ROTULO_TITULO, ROTULO_UNIDAD, ROTULO_PERIODICIDAD = "título", "unidad", "periodicidad"
ROTULO_CLAVE = "fecha"                 # el INEGI rotula "Fecha" la fila que trae la clave
ROTULOS_NOTA = ("fuente", "aviso")
ROTULOS_META = (ROTULO_TITULO, "periodo disponible", ROTULO_PERIODICIDAD, "tipo cifra",
                ROTULO_UNIDAD, "fuente", "aviso", ROTULO_CLAVE)
# Último tramo del Título que empieza con un código ("38 Calzado", "3162 Fabricación de
# calzado", "2.2.1. Calzado"); hay nombres con comas, por eso no basta la última coma.
PATRON_TRAMO_CON_CODIGO = re.compile(r",\s+(?=(?:\d{2}-\d{2}|\d+(?:\.\d+)*\.?)\s)")
ESTADO_ACTUALIZADA, ESTADO_COPIA_ANTERIOR, ESTADO_SIN_DATOS = "actualizada", "con copia anterior", "sin datos"


class SinRespuesta(Exception):
    """El INEGI no respondió (sin internet, tiempo agotado o error del servidor)."""


class TablaNoEsperada(Exception):
    """La respuesta no trae la tabla de metadatos y periodos esperada."""


# ------------------------------------------------------------------------- IQY
def leer_iqy(ruta):
    """(dirección, parámetros listos para Python, avisos). Sustituye las preguntas de Excel
    por años y quita _tipo e _info; pide la respuesta en HTML, como con el Banco."""
    ruta = Path(ruta)
    lineas = [l.strip() for l in ruta.read_bytes().decode(CODIFICACION_IQY).splitlines() if l.strip()]
    i_dir = next((i for i, l in enumerate(lineas) if l.lower().startswith("http")), None)
    if i_dir is None:
        raise ValueError(f"El archivo {ruta.name} no trae una dirección http: no es un IQY.")
    direccion, avisos = lineas[i_dir], []
    if DIRECCION_ESPERADA not in direccion:
        avisos.append(f"{ruta.name}: la dirección no es la de índices de precios "
                      f"({DIRECCION_ESPERADA}); este lector puede no aplicar.")
    p = "&".join(lineas[i_dir + 1:])
    p = re.sub(r"_anioI=\[[^\]]*\]", "_anioI=1900", p)
    p = re.sub(r"_anioF=\[[^\]]*\]", "_anioF=9999", p)
    p = re.sub(r"&_tipo=[^&]*|&_info=[^&]*", "", p)
    p = re.sub(r"_formato=\w+", "_formato=HTML", p)
    if not p:
        avisos.append(f"{ruta.name}: el IQY no trae parámetros después de la dirección.")
    return direccion, p, avisos


def claves_distintas(parametros):
    """Claves pedidas en `_series=e|c1,c2,…`, sin repetir y en su orden."""
    m = re.search(r"(?:^|&)_series=[a-z]\|([^&]*)", parametros)
    if not m:
        return []
    return list(dict.fromkeys(c.strip() for c in m.group(1).split(",") if c.strip()))


def pedir_tabla(direccion, parametros):
    """(texto HTML, "AAAA-MM-DD HH:MM:SS"). Errores de red o del servidor → SinRespuesta."""
    req = urllib.request.Request(direccion, data=parametros.encode("utf-8"),
                                 headers={"User-Agent": AGENTE})
    try:
        with urllib.request.urlopen(req, timeout=TIEMPO_ESPERA) as r:
            cuerpo, charset = r.read(), r.headers.get_content_charset() or "utf-8"
    except urllib.error.HTTPError as e:
        raise SinRespuesta(f"El INEGI respondió con error {e.code} ({e.reason}).") from e
    except urllib.error.URLError as e:
        raise SinRespuesta(f"No se pudo conectar con el INEGI: {e.reason}.") from e
    except (TimeoutError, socket.timeout) as e:
        raise SinRespuesta(f"El INEGI no respondió en {TIEMPO_ESPERA} segundos.") from e
    return cuerpo.decode(charset, errors="replace"), datetime.now().strftime("%Y-%m-%d %H:%M:%S")


# ------------------------------------------------------------------ respuesta
class _Tablas(HTMLParser):
    def __init__(self):
        super().__init__()
        self.tablas, self.fila, self.celda = [], None, None

    def handle_starttag(self, tag, attrs):
        if tag == "table":
            self.tablas.append([])
        elif tag == "tr":
            self.fila = []
        elif tag in ("td", "th"):
            self.celda = ""

    def handle_endtag(self, tag):
        if tag in ("td", "th") and self.fila is not None and self.celda is not None:
            self.fila.append(re.sub(r"\s+", " ", self.celda).strip())
            self.celda = None
        elif tag == "tr" and self.tablas and self.fila is not None:
            self.tablas[-1].append(self.fila)
            self.fila = None

    def handle_data(self, data):
        if self.celda is not None:
            self.celda += data


def nombre_serie(titulo):
    """Último tramo del Título que empieza con un código; sin código, el último tramo."""
    partes = PATRON_TRAMO_CON_CODIGO.split(titulo)
    return partes[-1].strip() if len(partes) > 1 else titulo.rsplit(",", 1)[-1].strip()


def encabezado_serie(titulo, unidad, periodicidad):
    """Encabezado en la forma del Banco, legible por describir_encabezado del núcleo:
    "<ruta> > <código y nombre> (<unidad>) <periodicidad>"."""
    nombre = nombre_serie(titulo)
    ruta = titulo[: len(titulo) - len(nombre)].rstrip(", ").strip()
    # La ruta se parte solo donde empieza un tramo con código, para no romper nombres con
    # comas ("316 Curtido y acabado de cuero y piel, y fabricación de productos…").
    ruta = SEPARADOR_RUTA.join(t.strip() for t in PATRON_TRAMO_CON_CODIGO.split(ruta) if t.strip())
    tramo = f"{nombre} ({unidad})" if unidad else nombre
    if periodicidad:
        tramo += f" {periodicidad}"
    return f"{ruta}{SEPARADOR_RUTA}{tramo}" if ruta else tramo


def leer_tabla(html):
    """Tabla con la misma forma que leer_tabla del núcleo, más `claves` (fila "Fecha")."""
    p = _Tablas()
    p.feed(html)
    datos = next((t for t in p.tablas if t and t[0] and t[0][0].strip().lower() == ROTULO_TITULO), None)
    if datos is None:
        raise TablaNoEsperada("La respuesta del INEGI no trae la tabla que empieza con \"Título\": "
                              "cambió el formato o la consulta falló.")
    meta, filas, descartadas = {}, [], []
    for f in datos:
        rot = f[0].strip().lower()
        m = PATRON_PERIODO_INEGI.match(f[0].strip())
        if rot in ROTULOS_META:
            meta[rot] = [c.strip() for c in f[1:]]
        elif m and m.group(1).lower() in MESES:
            filas.append([f"{m.group(2)}/{MESES[m.group(1).lower()]}", "", ""] + f[1:])
        else:
            descartadas.append(f[0] or "(fila vacía)")
    return _armar_tabla(meta, filas, descartadas)


def _armar_tabla(meta, filas, descartadas):
    """Parte común de leer_tabla y leer_copia."""
    titulos = meta.get(ROTULO_TITULO)
    if not titulos or not filas:
        raise TablaNoEsperada("La tabla no trae títulos de serie o ningún periodo reconocible.")
    n = len(titulos)
    unidades = (meta.get(ROTULO_UNIDAD) or [""] * n) + [""] * n
    periodicidades = (meta.get(ROTULO_PERIODICIDAD) or [""] * n) + [""] * n
    claves = (meta.get(ROTULO_CLAVE) or [""] * n) + [""] * n
    avisos = []
    if descartadas:
        avisos.append(f"{len(descartadas)} fila(s) de la tabla no son periodos ni metadatos y no "
                      f"se guardan: {descartadas[:5]}")
    avisos.append("La columna Marca queda vacía: la herramienta de índices de precios no marca cada "
                  "periodo como preliminar o revisado.")
    avisos.append("La columna Área geográfica queda vacía: la respuesta no la trae (índices nacionales).")
    encabezados = [ENCABEZADO_PERIODO, ENCABEZADO_MARCA, ENCABEZADO_GEO]
    series = []
    for j, titulo in enumerate(titulos):
        enc = encabezado_serie(titulo, unidades[j], periodicidades[j])
        encabezados.append(enc)
        valores = [f[3 + j] if 3 + j < len(f) else "" for f in filas]
        info = {"encabezado": enc, "nombre": nombre_serie(titulo), "unidad": unidades[j],
                "frecuencia": periodicidades[j], "llamadas": [], "clave": claves[j],
                "columna": 3 + j, "vacias": sum(1 for v in valores if not v.strip()),
                "no_disponibles": 0}
        if not info["unidad"]:
            avisos.append(f"Serie sin unidad en los metadatos: {titulo[-120:]}")
        if info["vacias"] == len(filas):
            # Hallazgo del 29 oct 2026: si el IQY mezcla series de dos estructuras del árbol
            # (por ejemplo "Producción total según actividad económica" e "Insumos de obras
            # públicas"), el servidor devuelve VACÍAS todas las series que siguen a la primera
            # de la otra estructura, aunque solas sí traigan datos. Nunca se rellena: se avisa.
            avisos.append(f"Serie completamente vacía en la respuesta: «{info['nombre']}» (clave "
                          f"{info['clave']}). Si sola sí trae datos, el IQY mezcla estructuras del "
                          "árbol y hay que separarlo.")
        series.append(info)
    ancho = len(encabezados)
    filas = [(f + [""] * ancho)[:ancho] for f in filas]
    notas = []
    for rot in ROTULOS_NOTA:
        for c in dict.fromkeys(meta.get(rot, [])):
            if c:
                notas.append(f"{rot.capitalize()}: {c}")
    return {"encabezados": encabezados, "series": series, "filas": filas, "notas": notas,
            "avisos": avisos, "claves": [s["clave"] for s in series],
            "columnas_quitadas": [], "claves_esperadas": None}


# ------------------------------------------------------------------ copias CSV
def _patron_copia(ruta_iqy):
    return re.compile(rf"^{re.escape(Path(ruta_iqy).stem)}_(\d{{4}}-\d{{2}}-\d{{2}})\.csv$")


def ultima_copia(ruta_iqy, carpeta_copias=None):
    """(ruta, fecha) de la copia más reciente "<IQY>_AAAA-MM-DD.csv"; (None, None) si no hay."""
    patron, carpetas = _patron_copia(ruta_iqy), [Path(ruta_iqy).parent]
    if carpeta_copias is not None and Path(carpeta_copias).is_dir():
        carpetas.append(Path(carpeta_copias))
    copias = sorted((m.group(1), k, p) for k, carpeta in enumerate(carpetas)
                    for p in carpeta.iterdir() if p.is_file() and (m := patron.match(p.name)))
    return (copias[-1][2], copias[-1][0]) if copias else (None, None)


def guardar_copia(tabla, ruta_iqy, fecha, carpeta_copias=None):
    """Copia CSV con la MISMA forma que la del núcleo: encabezados, filas, notas; más una fila
    "Clave" después de los encabezados (la trae la respuesta y el Banco no). Escritura en
    temporal y renombrado, para no dejar una copia a medias."""
    carpeta = Path(carpeta_copias) if carpeta_copias is not None else Path(ruta_iqy).parent
    carpeta.mkdir(parents=True, exist_ok=True)
    destino = carpeta / f"{Path(ruta_iqy).stem}_{fecha}.csv"
    fd, temporal = tempfile.mkstemp(prefix=f".{destino.stem}_", suffix=".tmp", dir=carpeta)
    try:
        with os.fdopen(fd, "w", newline="", encoding=CODIFICACION_COPIA) as f:
            w = csv.writer(f)
            w.writerow(tabla["encabezados"])
            w.writerow(["Clave", "", ""] + tabla["claves"])
            w.writerows(tabla["filas"])
            for n in tabla["notas"]:
                w.writerow([n])
        os.replace(temporal, destino)
    except OSError as e:
        if os.path.exists(temporal):
            os.remove(temporal)
        raise OSError(f"No se pudo guardar la copia {destino.name} ({e}); la anterior no se tocó.") from e
    return destino


def leer_copia(ruta_copia):
    """Lee una copia CSV de este lector y la devuelve con la forma de leer_tabla."""
    with open(ruta_copia, newline="", encoding=CODIFICACION_COPIA) as f:
        filas = list(csv.reader(f))
    if len(filas) < 2 or filas[0][:3] != [ENCABEZADO_PERIODO, ENCABEZADO_MARCA, ENCABEZADO_GEO]:
        raise TablaNoEsperada(f"La copia {Path(ruta_copia).name} no trae los encabezados esperados.")
    encabezados = filas[0]
    claves = filas[1][3:] if filas[1] and filas[1][0] == "Clave" else [""] * (len(encabezados) - 3)
    datos, notas = [], []
    inicio = 2 if filas[1] and filas[1][0] == "Clave" else 1
    for r in filas[inicio:]:
        celdas = [c for c in r if c.strip()]
        if len(celdas) == 1 and re.match(r"(?i)^(fuente|aviso)", celdas[0]):
            notas.append(celdas[0])
        elif r and PATRON_PERIODO.match(r[0].strip()):
            datos.append((r + [""] * len(encabezados))[:len(encabezados)])
    if not datos:
        raise TablaNoEsperada(f"La copia {Path(ruta_copia).name} no trae periodos.")
    # Los metadatos se recuperan del encabezado armado: "<ruta> > <nombre> (<unidad>) <periodicidad>".
    series = []
    for j, enc in enumerate(encabezados[3:], 3):
        tramo = enc.split(SEPARADOR_RUTA)[-1]
        m = re.match(r"^(.*?)\s*\(([^()]*)\)\s*(\S*)$", tramo)
        nombre, unidad, per = (m.group(1), m.group(2), m.group(3)) if m else (tramo, "", "")
        valores = [f[j] for f in datos]
        series.append({"encabezado": enc, "nombre": nombre, "unidad": unidad, "frecuencia": per,
                       "llamadas": [], "clave": claves[j - 3] if j - 3 < len(claves) else "",
                       "columna": j, "vacias": sum(1 for v in valores if not v.strip()),
                       "no_disponibles": 0})
    return {"encabezados": encabezados, "series": series, "filas": datos, "notas": notas,
            "avisos": [], "claves": [s["clave"] for s in series], "columnas_quitadas": [],
            "claves_esperadas": None}


# --------------------------------------------------------------- serie completa
def obtener_serie(ruta_iqy, carpeta_copias=None):
    """Misma salida que obtener_serie del núcleo (ver su docstring); además `tabla["claves"]`."""
    ruta_iqy = Path(ruta_iqy)
    direccion, parametros, avisos = leer_iqy(ruta_iqy)
    n_claves = len(claves_distintas(parametros))
    resultado = {"iqy": ruta_iqy.name, "direccion": direccion, "estado": ESTADO_SIN_DATOS,
                 "descarga": None, "copia": None, "fecha_datos": None, "observaciones": 0,
                 "primer_periodo": None, "ultimo_periodo": None, "series": [], "notas": [],
                 "columnas_quitadas": [], "claves_esperadas": n_claves, "tabla": None,
                 "avisos": avisos}
    try:
        html, momento = pedir_tabla(direccion, parametros)
        tabla = leer_tabla(html)
    except (SinRespuesta, TablaNoEsperada) as e:
        avisos.append(f"{ruta_iqy.name}: {e}")
        ruta_copia, fecha = ultima_copia(ruta_iqy, carpeta_copias)
        if ruta_copia is None:
            avisos.append(f"{ruta_iqy.name}: no hay copia anterior; la serie queda sin datos.")
            return resultado
        try:
            tabla = leer_copia(ruta_copia)
        except TablaNoEsperada as e2:
            avisos.append(f"{ruta_iqy.name}: la copia {ruta_copia.name} no se pudo leer ({e2}).")
            return resultado
        avisos.append(f"{ruta_iqy.name}: se usan los datos del {fecha} (copia {ruta_copia.name}); "
                      "no están actualizados.")
        resultado.update(estado=ESTADO_COPIA_ANTERIOR, copia=str(ruta_copia), fecha_datos=fecha)
    else:
        resultado.update(estado=ESTADO_ACTUALIZADA, descarga=momento, fecha_datos=momento[:10])
        try:
            resultado["copia"] = str(guardar_copia(tabla, ruta_iqy, momento[:10], carpeta_copias))
        except OSError as e:
            avisos.append(f"{ruta_iqy.name}: {e}")
    tabla["claves_esperadas"] = n_claves
    pedidas, recibidas = claves_distintas(parametros), [c for c in tabla["claves"] if c]
    if n_claves and len(tabla["series"]) != n_claves:
        tabla["avisos"].append(f"Quedan {len(tabla['series'])} series y el IQY pide {n_claves} claves: "
                               "revisar la respuesta del INEGI antes de usarla.")
    faltan = [c for c in pedidas if recibidas and c not in recibidas]
    if faltan:
        tabla["avisos"].append(f"Claves pedidas que no vinieron en la respuesta: {faltan}")
    avisos.extend(f"{ruta_iqy.name}: {a}" for a in tabla["avisos"])
    filas = tabla["filas"]
    resultado.update(observaciones=len(filas), primer_periodo=filas[0][0], ultimo_periodo=filas[-1][0],
                     series=tabla["series"], notas=tabla["notas"], tabla=tabla)
    return resultado
