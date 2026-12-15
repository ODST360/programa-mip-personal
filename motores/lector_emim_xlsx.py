# -*- coding: utf-8 -*-
"""
LECTOR DEL TABULADO DE LA EMIM EN EXCEL (fuente de la EMIM para las series del INEGI)
=====================================================================================
Origen: los tabulados comunes de la Encuesta Mensual de la Industria Manufacturera (EMIM),
serie 2018, que se descargan del INEGI a datos/series/comunes/ (decisión del 29 oct 2026: la
EMIM se lee del tabulado común, no de un IQY por industria; los pasos de descarga están en
datos/series/comunes/INSTRUCCIONES.md):
    EMIM_indices_<fecha>.xlsx     índices mensuales (base 2018 = 100) desde enero de 2007:
                                  personal ocupado total, volumen físico de la producción,
                                  volumen físico de ventas y remuneraciones medias reales
    EMIM_absolutos_<fecha>.xlsx   valores absolutos desde enero de 2018: personal ocupado
                                  total (personas) y remuneraciones pagadas
Los dos traen todos los niveles SCIAN de la industria manufacturera (sector 31-33,
subsectores, ramas y clases), con un renglón "Dato" por código; el tabulado puede traer
además un renglón "Variación anual (Porcentaje)" (los del 29 oct 2026 no lo traen). El
lector se escribió con el libro "Todos los indices EMIM.xlsx" que entregó la tutora (28 oct
2026), de la misma forma, a partir del lector provisional de la prueba de 3162 (sin
versionar), con sus dos fallas corregidas: la descripción SCIAN ya no se corta y el código
"31-33" se reconoce. No fija el periodo ni el nombre de la hoja.

Lo usará motores/series_mensuales.py (rama word-series-mensuales, W-B, del EQUIPO WORD),
que llama leer_tabulado y tabla_indice; también pruebas/test_lector_emim_xlsx.py y
pruebas/comparar_fuentes_emim.py. Solo openpyxl y librería estándar.

QUÉ HACE
    Abre el libro en modo de solo lectura (nunca lo escribe, lo convierte ni lo copia) y
    devuelve, por índice, la MISMA estructura que el camino IQY → CSV del núcleo
    (motores/series_inegi.py, obtener_serie): la tabla se arma con la misma función con
    que el núcleo lee sus copias CSV (_armar_tabla) y pasa por la misma regla de columnas
    repetidas (quitar_repetidas). Quien consuma las series no distingue la fuente, salvo
    por los campos que dicen el origen (iqy, direccion, estado, copia).

    Como el núcleo, no imprime ni calcula: devuelve los datos y una lista de avisos en
    español. La variación anual que publica el tabulado se entrega aparte y tal cual
    (variaciones_publicadas), para compararla con la que calcule la etapa de series; nunca
    se mezcla con el índice.

DIFERENCIAS CON LA TABLA DEL BANCO (se avisan en cada resultado)
    - Marca: el tabulado no marca cada mes como preliminar (p1) o revisado (r1); solo lo
      dicen sus notas del pie. La columna Marca queda vacía (decisión del 28 oct 2026 para
      la fase 2a: vacía y con aviso; no se deduce de las notas).
    - Área geográfica: el tabulado no trae esa columna; queda vacía y con aviso (misma
      decisión).
    - Encabezado de cada serie: el tabulado no trae la ruta del Banco, así que se arma con
      lo que sí publica, en la forma que lee describir_encabezado del núcleo:
      "<títulos del tabulado> > <índice> > <código> <descripción> (<unidad>) Mensual".
      La unidad es el último paréntesis del rótulo de la variable, escrita como la publica
      el tabulado ("Índice Base 2018 = 100"; el Banco escribe "Índice base 2018=100").
      "Mensual" sale de que las columnas del tabulado son meses. El sector se llama
      "31-33 Industrias manufactureras" (el Banco: "Total Industrias manufactureras").
    - Valores: el libro los guarda como número; aquí pasan a texto con repr(float), por
      ejemplo "102.4", porque el núcleo guarda texto. El Banco los escribe con diez
      decimales ("102.4000000000"): cambia el texto, no el número.
    - Meses sin publicar: el tabulado trae columnas con guion "-" en TODOS sus renglones
      Dato al final (en los tabulados del 29 oct, septiembre a diciembre de 2026). Esos meses
      no están publicados y no entran a la tabla; se avisa cuáles son. Un guion dentro del
      periodo publicado es un mes sin dato de esa serie: celda vacía, nunca 0.
"""
from datetime import date, datetime
from pathlib import Path
import re
import sys
import unicodedata

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

AQUI = Path(__file__).resolve().parent
sys.path.insert(0, str(AQUI))
import series_inegi as nucleo      # núcleo: misma tabla que el camino IQY → CSV (no calcula)

# Encabezados del tabulado: se buscan por su texto (sin acentos ni mayúsculas), nunca por
# posición. La columna de códigos se reconoce porque su encabezado dice "SCIAN" ("Sector
# SCIAN" en el libro de la tutora).
ETIQUETA_VARIABLE = "variable"
ETIQUETA_TIPO = "tipo de dato"
ETIQUETA_SCIAN = "scian"
# Tipo de dato de cada renglón: "Dato" es el índice; "Variación anual (Porcentaje)" es la
# variación que publica el INEGI.
TIPO_DATO = "dato"
TIPO_VARIACION = "variacion anual"
GUIONES = ("-", "–", "—")          # así escribe el tabulado un mes sin dato
NO_CALCULABLE = "NC"               # nota del pie: "NC Dato no calculable"; nunca se vuelve 0
FRECUENCIA = "Mensual"
ESTADO_TABULADO = "leída del tabulado"
# Los cuatro índices del libro de la tutora (28 oct 2026). El lector lee cualquier variable
# que traiga el tabulado; esta lista solo sirve para avisar si falta alguno.
INDICES_ESPERADOS = (
    "Índice de personal ocupado total",
    "Índice de volumen físico de la producción",
    "Índice de volumen físico de ventas",
    "Índice de remuneraciones medias reales del personal ocupado remunerado",
)
MESES = {"enero": 1, "febrero": 2, "marzo": 3, "abril": 4, "mayo": 5, "junio": 6,
         "julio": 7, "agosto": 8, "septiembre": 9, "octubre": 10, "noviembre": 11,
         "diciembre": 12}
# Código SCIAN al principio de la celda y, después, su descripción completa: "31-33
# Industrias manufactureras", "3162 Fabricación de calzado". El sector manufacturero se
# publica como "31-33". Del código se quita únicamente un sufijo ".0" (celda numérica).
PATRON_CODIGO = re.compile(r"^\s*(\d{2}-\d{2}|\d{2,6})(?:\.0)?(?:\s+(.*?))?\s*$")
PATRON_UNIDAD = re.compile(r"^(.*?)\s*\(([^()]*)\)\s*$")
PATRON_PERIODO = re.compile(r"^(\d{4})/(\d{2})$")
# "Fecha de consulta: 28/10/2026 09:37:41": día/mes/año, como la escribe el INEGI.
PATRON_FECHA_CONSULTA = re.compile(r"(?i)fecha de consulta:?\s*(\d{1,2})/(\d{1,2})/(\d{4})"
                                   r"(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?")
# Notas del pie que dicen desde cuándo las cifras son preliminares o revisadas: se citan en
# el aviso de la columna Marca para que quien lea sepa qué meses son p1 o r1.
PATRON_NOTA_ESTATUS = re.compile(r"^cifras (preliminares|revisadas)")


class FormatoEMIMError(ValueError):
    """El libro no tiene la forma de un tabulado de la EMIM (encabezados, meses o datos).
    El mensaje está en español y se puede mostrar tal cual."""


def _sin_acentos(valor):
    """Texto en minúsculas, sin acentos ni espacios repetidos, para comparar rótulos."""
    texto = unicodedata.normalize("NFKD", str(valor))
    return " ".join("".join(c for c in texto if not unicodedata.combining(c)).lower().split())


def _texto(valor):
    return "" if valor is None else str(valor).strip()


def _en(fila, columna):
    """La celda de una fila leída con iter_rows, o None si la fila es más corta."""
    return fila[columna] if columna < len(fila) else None


def codigo_y_descripcion(valor):
    """("3162", "Fabricación de calzado") de la celda "3162 Fabricación de calzado".

    La descripción es todo lo que sigue al código, completa: sale de la misma coincidencia
    que el código (el lector de la prueba de 3162 la cortaba con la longitud del código
    del último renglón leído, de seis dígitos). (None, "") si la celda no empieza con un
    código SCIAN."""
    m = PATRON_CODIGO.match(_texto(valor))
    if not m:
        return None, ""
    return m.group(1), (m.group(2) or "").strip()


def normalizar_codigo(valor):
    """El código SCIAN como texto ("3162" de "3162", "3162.0", 3162.0 o "3162 Fabricación
    de calzado"; "31-33" de "31-33" o "31-33 Industrias manufactureras"), o None."""
    return codigo_y_descripcion(valor)[0]


def _indice_y_unidad(variable):
    """("Índice de personal ocupado total", "Índice Base 2018 = 100") del rótulo
    "-Índice de personal ocupado total (Índice Base 2018 = 100)": sin el guion con que el
    tabulado sangra la variable; la unidad es el último paréntesis. Sin paréntesis al
    final, la unidad queda vacía."""
    texto = _texto(variable).lstrip("".join(GUIONES) + " ").strip()
    m = PATRON_UNIDAD.match(texto)
    if not m:
        return texto, ""
    return m.group(1).strip(), m.group(2).strip()


def _celda(valor):
    """(texto para la tabla, clase) de una celda de datos. Clases: "numero", "guion",
    "vacia", "nd" (no disponible), "nc" (no calculable) e "invalida". Solo un número da
    texto con valor; "ND" se conserva como "ND", que el núcleo reconoce como no
    disponible; lo demás queda vacío. Ninguna se convierte en 0 (un 0 publicado sí es 0)."""
    if valor is None or (isinstance(valor, str) and not valor.strip()):
        return "", "vacia"
    if isinstance(valor, bool):
        return "", "invalida"
    if isinstance(valor, (int, float)):
        return repr(float(valor)), "numero"
    texto = str(valor).strip()
    if texto in GUIONES:
        return "", "guion"
    if nucleo.es_no_disponible(texto):
        return nucleo.NO_DISPONIBLE, "nd"
    if texto.upper() == NO_CALCULABLE:
        return "", "nc"
    try:
        return repr(float(texto)), "numero"      # número guardado como texto en el libro
    except ValueError:
        return "", "invalida"


def _mes(valor):
    return MESES.get(_sin_acentos(valor)) if isinstance(valor, str) else None


def _anio(valor):
    if valor is None or isinstance(valor, bool):
        return None
    texto = _texto(valor)
    return int(float(texto)) if re.fullmatch(r"\d{4}(?:\.0)?", texto) else None


def _buscar_encabezados(filas):
    """(índice de la primera fila de encabezados, {"variable", "tipo", "scian": columna}),
    o (None, None) si ninguna fila trae los tres."""
    for i, fila in enumerate(filas):
        columnas = {}
        for j, valor in enumerate(fila):
            texto = _sin_acentos(valor) if valor is not None else ""
            if texto == ETIQUETA_VARIABLE:
                columnas.setdefault("variable", j)
            elif texto == ETIQUETA_TIPO:
                columnas.setdefault("tipo", j)
            elif ETIQUETA_SCIAN in texto.split():
                columnas.setdefault("scian", j)
        if len(columnas) == 3:
            return i, columnas
    return None, None


def _periodos(bloque, desde):
    """[(periodo "AAAA/MM", columna)] de las filas de encabezado, en orden cronológico.

    Acepta el año y el mes en filas distintas (si el año viene solo en el primer mes, como
    en una celda combinada, se arrastra a los meses que siguen) o una fecha o "AAAA/MM" en
    una sola celda. Las columnas sin mes se ignoran. Un mes sin año identificable o un
    periodo repetido detienen la lectura (FormatoEMIMError): no se adivina."""
    ancho = max((len(f) for f in bloque), default=0)
    salida, anio_actual = [], None
    for j in range(desde, ancho):
        celdas = [_en(f, j) for f in bloque]
        periodo = None
        for c in celdas:
            m = PATRON_PERIODO.match(_texto(c))
            if isinstance(c, date):
                periodo = f"{c.year:04d}/{c.month:02d}"
            elif m and 1 <= int(m.group(2)) <= 12:
                periodo = m.group(0)
        if periodo is None:
            anio = next((a for a in map(_anio, celdas) if a is not None), None)
            if anio is not None:
                anio_actual = anio
            mes = next((m for m in map(_mes, celdas) if m is not None), None)
            if mes is None:
                continue
            if anio_actual is None:
                raise FormatoEMIMError(f"El mes de la columna {get_column_letter(j + 1)} no "
                                       "tiene año identificable en los encabezados.")
            periodo = f"{anio_actual:04d}/{mes:02d}"
        else:
            anio_actual = int(periodo[:4])
        salida.append((periodo, j))
    vistos, repetidos = set(), []
    for p, _j in salida:
        if p in vistos and p not in repetidos:
            repetidos.append(p)
        vistos.add(p)
    if repetidos:
        raise FormatoEMIMError(f"Hay meses repetidos en los encabezados: {repetidos}.")
    return sorted(salida)


def _meses_faltantes(periodos):
    """Meses que faltan entre el primero y el último de una lista ordenada "AAAA/MM"."""
    if not periodos:
        return []
    anio, mes = int(periodos[0][:4]), int(periodos[0][5:])
    presentes, faltan = set(periodos), []
    while f"{anio:04d}/{mes:02d}" != periodos[-1]:
        mes += 1
        if mes == 13:
            anio, mes = anio + 1, 1
        if f"{anio:04d}/{mes:02d}" not in presentes:
            faltan.append(f"{anio:04d}/{mes:02d}")
    return faltan


def _fecha_consulta(m):
    """"AAAA-MM-DD HH:MM:SS" de la coincidencia de PATRON_FECHA_CONSULTA, o None si la
    fecha no es válida."""
    dia, mes, anio = int(m.group(1)), int(m.group(2)), int(m.group(3))
    hora, minuto, segundo = (int(m.group(k)) if m.group(k) else 0 for k in (4, 5, 6))
    try:
        return datetime(anio, mes, dia, hora, minuto, segundo).strftime("%Y-%m-%d %H:%M:%S")
    except ValueError:
        return None


def _elegir_hoja(libro, archivo, nombre_hoja):
    """(hoja, filas, fila de encabezados, columnas, avisos). Con nombre_hoja se usa esa
    (con o sin acentos); sin él, la primera hoja que traiga los encabezados del tabulado.
    Si hay más de una, se avisa cuáles no se leyeron."""
    if nombre_hoja is not None:
        candidatas = [h for h in libro.worksheets
                      if _sin_acentos(h.title) == _sin_acentos(nombre_hoja)]
        if not candidatas:
            raise FormatoEMIMError(f"No existe la hoja «{nombre_hoja}» en {archivo}; hojas: "
                                   f"{libro.sheetnames}.")
    else:
        candidatas = list(libro.worksheets)
    elegida, otras = None, []
    for hoja in candidatas:
        filas = list(hoja.iter_rows(values_only=True))
        i, columnas = _buscar_encabezados(filas)
        if i is None:
            continue
        if elegida is None:
            elegida = (hoja, filas, i, columnas)
        else:
            otras.append(hoja.title)
    if elegida is None:
        raise FormatoEMIMError(f"Ninguna hoja de {archivo} trae los encabezados Variable, Tipo "
                               "de dato y una columna SCIAN: no es un tabulado de la EMIM.")
    avisos = []
    if otras:
        avisos.append(f"Se leyó la hoja «{elegida[0].title}»; también tienen encabezados de "
                      f"tabulado y no se leyeron: {otras}.")
    return elegida + (avisos,)


def leer_libro(libro, archivo="<memoria>", nombre_hoja=None, indices_esperados=INDICES_ESPERADOS):
    """Lee un libro de openpyxl ya abierto (leer_tabulado lo abre en solo lectura) y
    devuelve el tabulado en un diccionario. indices_esperados: las variables que se espera que
    traiga, solo para avisar si falta alguna; por omisión, los cuatro índices del tabulado de
    índices (el de dependientes de S6, motores/series_s6.py, pasa sus dos variables; 9 dic 2026).
    Devuelve:
        archivo, hoja      de dónde salen las cifras
        titulos            renglones de título sobre los encabezados (sin la fecha)
        descarga           "Fecha de consulta" del tabulado, "AAAA-MM-DD HH:MM:SS", o None
        periodos           meses publicados, "AAAA/MM", en orden
        periodos_sin_publicar  meses del encabezado sin ningún dato (no entran)
        indices            nombres de los índices, en el orden del tabulado
        series             {(índice, código): descripcion, unidad, variable, fila, valores
                           (texto por mes publicado), clases, celdas}; solo renglones Dato
        variaciones        lo mismo para los renglones "Variación anual (Porcentaje)"
        duplicados         {(tipo, índice, código): filas}; esos renglones no se usan
        notas              notas del pie, tal cual
        avisos             lo que cambia respecto a la tabla del Banco y lo que no se leyó
    Si el libro no tiene la forma del tabulado, lanza FormatoEMIMError."""
    hoja, filas, i, columnas, avisos = _elegir_hoja(libro, archivo, nombre_hoja)
    fin = i
    while fin < len(filas) and _sin_acentos(_en(filas[fin], columnas["variable"]) or "") == \
            ETIQUETA_VARIABLE:
        fin += 1
    periodos_columnas = _periodos(filas[i:fin], max(columnas.values()) + 1)
    if not periodos_columnas:
        raise FormatoEMIMError(f"La hoja «{hoja.title}» no trae columnas de meses junto a sus "
                               "encabezados.")

    titulos, descarga = [], None
    for fila in filas[:i]:
        for valor in fila:
            texto = _texto(valor)
            m = PATRON_FECHA_CONSULTA.search(texto)
            if m:
                descarga = _fecha_consulta(m)
            elif texto:
                titulos.append(texto)

    series, variaciones, filas_por_llave, notas = {}, {}, {}, []
    indices, no_reconocidas, otros_tipos = [], [], {}
    variable_actual = None
    for n, fila in enumerate(filas[fin:], fin + 1):          # n = número de fila en Excel
        tipo = _texto(_en(fila, columnas["tipo"]))
        scian = _en(fila, columnas["scian"])
        if not tipo and not _texto(scian):
            notas.extend(t for t in (_texto(c) for c in fila) if t)     # pie del tabulado
            continue
        variable = _texto(_en(fila, columnas["variable"]))
        if variable:
            variable_actual = variable           # una celda combinada deja vacías las demás
        codigo, descripcion = codigo_y_descripcion(scian)
        if codigo is None or not variable_actual:
            no_reconocidas.append(n)
            continue
        if _sin_acentos(tipo) == TIPO_DATO:
            destino, clase_tipo = series, "Dato"
        elif _sin_acentos(tipo).startswith(TIPO_VARIACION):
            destino, clase_tipo = variaciones, "Variación anual"
        else:
            otros_tipos[tipo or "(vacío)"] = otros_tipos.get(tipo or "(vacío)", 0) + 1
            continue
        indice, unidad = _indice_y_unidad(variable_actual)
        if indice not in indices:
            indices.append(indice)
        filas_por_llave.setdefault((clase_tipo, indice, codigo), []).append(n)
        destino.setdefault((indice, codigo), {
            "fila": n, "variable": variable_actual, "descripcion": descripcion,
            "unidad": unidad, "celdas": [_en(fila, j) for _p, j in periodos_columnas]})

    duplicados = {ll: ns for ll, ns in filas_por_llave.items() if len(ns) > 1}
    for clase_tipo, indice, codigo in duplicados:
        (series if clase_tipo == "Dato" else variaciones).pop((indice, codigo), None)
        avisos.append(f"«{indice}» {codigo}: {len(duplicados[(clase_tipo, indice, codigo)])} "
                      f"renglones {clase_tipo} (filas {duplicados[(clase_tipo, indice, codigo)]}); "
                      "no se eligió ninguno.")

    # Meses publicados: del primero al último con algún número en los renglones Dato. Los
    # de antes o de después no tienen ningún dato en ninguna serie: no se han publicado.
    con_dato = [k for k in range(len(periodos_columnas))
                if any(_celda(s["celdas"][k])[1] == "numero" for s in series.values())]
    if not con_dato:
        raise FormatoEMIMError(f"La hoja «{hoja.title}» no trae ningún número en sus renglones "
                               "Dato.")
    k0, k1 = con_dato[0], con_dato[-1]
    periodos = [p for p, _j in periodos_columnas[k0:k1 + 1]]
    sin_publicar = [p for k, (p, _j) in enumerate(periodos_columnas) if k < k0 or k > k1]
    for s in list(series.values()) + list(variaciones.values()):
        s["celdas"] = s["celdas"][k0:k1 + 1]
        s["valores"], s["clases"] = (list(t) for t in zip(*(_celda(c) for c in s["celdas"])))

    estatus = [nota for nota in notas if PATRON_NOTA_ESTATUS.match(_sin_acentos(nota))]
    avisos.append("La columna Marca queda vacía: el tabulado no marca cada mes como preliminar "
                  "(p1) o revisado (r1)" + (f"; sus notas dicen: {' / '.join(estatus)}."
                                            if estatus else "."))
    avisos.append("La columna Área geográfica queda vacía: el tabulado no la trae.")
    if sin_publicar:
        avisos.append(f"{len(sin_publicar)} mes(es) del encabezado sin ningún dato publicado no "
                      f"entran a la tabla: {sin_publicar}.")
    faltan = _meses_faltantes(periodos)
    if faltan:
        avisos.append(f"Faltan las columnas de {len(faltan)} mes(es) dentro del periodo "
                      f"publicado: {faltan}; esos meses no se estiman.")
    if no_reconocidas:
        avisos.append(f"{len(no_reconocidas)} renglón(es) sin código SCIAN reconocible no se "
                      f"leen: filas {no_reconocidas[:20]}.")
    if otros_tipos:
        avisos.append(f"Renglones con otro tipo de dato, no se leen: {otros_tipos}.")
    faltan_indices = [e for e in indices_esperados
                      if _sin_acentos(e) not in {_sin_acentos(x) for x in indices}]
    if faltan_indices:
        avisos.append(f"El tabulado no trae estos índices: {faltan_indices}.")
    if descarga is None:
        avisos.append("No se encontró una «Fecha de consulta» válida sobre los encabezados; la "
                      "fecha de los datos queda vacía.")
    return {"archivo": str(archivo), "hoja": hoja.title, "titulos": titulos,
            "descarga": descarga, "periodos": periodos, "periodos_sin_publicar": sin_publicar,
            "indices": indices, "series": series, "variaciones": variaciones,
            "duplicados": duplicados, "notas": notas, "avisos": avisos}


def leer_tabulado(ruta, nombre_hoja=None, indices_esperados=INDICES_ESPERADOS):
    """Abre el libro en modo de solo lectura (read_only, data_only: los valores que guardó
    Excel, nunca las fórmulas), lo lee con leer_libro y lo cierra. No escribe nada.
    indices_esperados: ver leer_libro."""
    ruta = Path(ruta)
    if not ruta.is_file():
        raise FileNotFoundError(f"No se encontró el tabulado de la EMIM: {ruta}")
    libro = load_workbook(ruta, read_only=True, data_only=True)
    try:
        return leer_libro(libro, archivo=ruta.name, nombre_hoja=nombre_hoja,
                          indices_esperados=indices_esperados)
    finally:
        libro.close()


def buscar_indice(tabulado, nombre):
    """El nombre del índice tal como lo publica el tabulado, buscado sin acentos ni
    mayúsculas: igual, o el único que empieza con ese texto. None si no hay o hay varios."""
    buscado = _sin_acentos(nombre)
    iguales = [i for i in tabulado["indices"] if _sin_acentos(i) == buscado]
    if iguales:
        return iguales[0]
    empiezan = [i for i in tabulado["indices"] if _sin_acentos(i).startswith(buscado)]
    return empiezan[0] if len(empiezan) == 1 else None


def codigos_publicados(tabulado, indice):
    """[(código, descripción)] con renglón Dato de ese índice, en el orden del tabulado."""
    filas = sorted((s["fila"], c, s["descripcion"])
                   for (i, c), s in tabulado["series"].items() if i == indice)
    return [(c, d) for _f, c, d in filas]


def variaciones_publicadas(tabulado, indice, codigo):
    """{periodo: texto} de la variación anual (porcentaje) que publica el tabulado para ese
    índice y código, por mes publicado ("" = sin dato), o None si no la publica. Es la
    cifra del INEGI tal cual, para compararla con la calculada; aquí no se calcula nada."""
    v = tabulado["variaciones"].get((indice, normalizar_codigo(codigo)))
    return None if v is None else dict(zip(tabulado["periodos"], v["valores"]))


def _encabezado(tabulado, indice, codigo, serie):
    """Encabezado de la serie en la forma de la ruta del Banco (ver el docstring del
    módulo): el último tramo es "<código> <descripción> (<unidad>) Mensual"."""
    ultimo = " ".join(p for p in (codigo, serie["descripcion"]) if p)
    if serie["unidad"]:
        ultimo += f" ({serie['unidad']})"
    return nucleo.SEPARADOR_RUTA.join(tabulado["titulos"] + [indice, f"{ultimo} {FRECUENCIA}"])


def tabla_indice(tabulado, indice, codigos):
    """Un índice del tabulado para los códigos pedidos, con las mismas claves que devuelve
    obtener_serie del núcleo:
        iqy               nombre del libro (en el camino IQY, el del IQY)
        direccion         libro y hoja leídos (no hay consulta al INEGI)
        estado            "leída del tabulado", o "sin datos" si no hay ninguna serie
        descarga          "Fecha de consulta" del tabulado; copia: None (el libro es la
                          evidencia); fecha_datos: la fecha de esa consulta
        observaciones, primer_periodo, ultimo_periodo, series, notas, columnas_quitadas,
        claves_esperadas (códigos encontrados), tabla y avisos, como en el núcleo.
        archivos_faltantes siempre vacía: el tabulado ya se leyó, así que aquí no falta
                          ningún archivo (en el núcleo, el IQY o su copia CSV; 9.48 e).
    Las series van en el orden de `codigos`. Los códigos que el tabulado no publica para
    ese índice se avisan y no se estiman."""
    archivo = tabulado["archivo"]
    avisos = [f"{archivo}: {a}" for a in tabulado["avisos"]]
    resultado = {"iqy": archivo, "direccion": f"libro {archivo}, hoja {tabulado['hoja']} "
                                              "(tabulado de la EMIM; no se consulta al INEGI)",
                 "estado": nucleo.ESTADO_SIN_DATOS, "descarga": tabulado["descarga"],
                 "copia": None,
                 "fecha_datos": tabulado["descarga"][:10] if tabulado["descarga"] else None,
                 "observaciones": 0, "primer_periodo": None, "ultimo_periodo": None,
                 "series": [], "notas": [], "columnas_quitadas": [], "claves_esperadas": None,
                 "tabla": None, "avisos": avisos, "archivos_faltantes": []}
    nombre = buscar_indice(tabulado, indice)
    if nombre is None:
        avisos.append(f"{archivo}: el tabulado no trae el índice «{indice}»; trae "
                      f"{tabulado['indices']}.")
        return resultado

    pedidos, invalidos = [], []
    for c in codigos:
        n = normalizar_codigo(c)
        if n is None:
            invalidos.append(c)
        elif n not in pedidos:
            pedidos.append(n)
    if invalidos:
        avisos.append(f"{archivo}: códigos SCIAN no válidos, no se buscan: {invalidos}.")
    encontrados, no_publicados = [], []
    for c in pedidos:
        if (nombre, c) in tabulado["series"]:
            encontrados.append((c, tabulado["series"][(nombre, c)]))
        elif ("Dato", nombre, c) not in tabulado["duplicados"]:
            no_publicados.append(c)
    if no_publicados:
        avisos.append(f"{archivo}: «{nombre}»: el tabulado no publica {len(no_publicados)} de "
                      f"los {len(pedidos)} códigos pedidos: {no_publicados}; no se estiman.")
    if not encontrados:
        avisos.append(f"{archivo}: «{nombre}»: ninguno de los códigos pedidos tiene datos; el "
                      "índice queda sin datos.")
        return resultado

    for c, s in encontrados:
        for clase, texto in (("guion", "con guion (sin dato)"), ("nc", "no calculables (NC)")):
            meses = [p for p, cl in zip(tabulado["periodos"], s["clases"]) if cl == clase]
            if meses:
                avisos.append(f"{archivo}: «{nombre}» {c}: {len(meses)} mes(es) {texto}: {meses}.")
        raros = [(p, v) for p, cl, v in zip(tabulado["periodos"], s["clases"], s["celdas"])
                 if cl == "invalida"]
        if raros:
            avisos.append(f"{archivo}: «{nombre}» {c}: {len(raros)} celda(s) que no son número "
                          f"quedan vacías: {raros[:10]}.")

    crudo = [nucleo.ENCABEZADO_PERIODO, nucleo.ENCABEZADO_GEO] + \
            [_encabezado(tabulado, nombre, c, s) for c, s in encontrados]
    filas_crudas = [[p, ""] + [s["valores"][k] for _c, s in encontrados]
                    for k, p in enumerate(tabulado["periodos"])]
    # Misma función con que el núcleo arma la tabla de una copia CSV: misma forma.
    completa = nucleo._armar_tabla(crudo, filas_crudas, list(tabulado["notas"]))
    tabla = nucleo.quitar_repetidas(completa, len(encontrados))
    avisos.extend(f"{archivo}: {a}" for a in tabla["avisos"])
    filas = tabla["filas"]
    resultado.update(estado=ESTADO_TABULADO, observaciones=len(filas),
                     primer_periodo=f"{filas[0][0]} {filas[0][1]}".strip(),
                     ultimo_periodo=f"{filas[-1][0]} {filas[-1][1]}".strip(),
                     series=tabla["series"], notas=tabla["notas"],
                     columnas_quitadas=tabla["columnas_quitadas"],
                     claves_esperadas=len(encontrados), tabla=tabla)
    return resultado


def tablas_emim(tabulado, codigos):
    """{índice: tabla_indice(...)} para todos los índices del tabulado, en su orden. Una
    tabla por índice, no una con todos: el nombre de cada serie es "<código> <descripción>",
    igual en los cuatro índices, y mezclados no se distinguirían por nombre."""
    return {indice: tabla_indice(tabulado, indice, codigos) for indice in tabulado["indices"]}
