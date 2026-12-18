# -*- coding: utf-8 -*-
"""
FAMILIA MENSUAL DE LAS SERIES DEL INEGI (S4, S5, S9, S10 y la deflactación), por industria
==========================================================================================
Tarea W-B del PLAN_EQUIPO.md (6.3): la escribe el EQUIPO WORD (Lázaro, 30 oct 2026) con
acuerdo previo y revisión del EQUIPO EXCEL, dueño de `motores/`. Es una etapa de CÁLCULO
(la única que deriva cifras de series): todo lo que el Word escribe en el texto automático de
las páginas 5, 76, 92, 93, 94 y 95 de la maqueta sale de aquí con su regla; el Word solo lee.

QUÉ HACE
    `series_mensuales(clave_industria, ...)` recorta los archivos COMUNES de
    `datos/series/comunes/` (decisión del 29 oct 2026) a una industria del catálogo
    `motores/catalogo_industrias.py` y devuelve, sin imprimir ni escribir nada:
      - una tabla por hoja del Excel de series (S4_EMIM_volumen, S5_EMIM_personal, S9_INPC,
        S10_INPP), con la MISMA forma que da el núcleo (`series_inegi.obtener_serie`):
        encabezados, series (nombre, unidad, frecuencia, columna), filas [periodo, marca,
        área, valores...]; quien escriba el Excel (`series_inegi.py` raíz, EQUIPO EXCEL) no
        distingue de qué fuente vino cada hoja;
      - las filas de la hoja `Oraciones` (sección, rótulo, valor, regla, origen), con los
        rótulos EXACTOS que espera el Word (prompt 03 v2.11, capítulo de producción,
        personal, remuneraciones y precios); `valor` None = no se pudo calcular y el origen
        dice por qué (el Word deja [PENDIENTE] con ese motivo); `valor` "No se publica" =
        la fuente no publica la serie de ese código (el Word lo dice en una nota; B1);
      - las filas de la hoja `Validacion` por hoja: archivo, dirección o libro, estado,
        fecha de los datos, copia, observaciones, periodos, unidad y base, códigos pedidos,
        recibidos y no publicados, más las series omitidas con su causa;
      - avisos en español, para la consola y Validacion.

FUENTES (todas sin token ni registro; PLAN 6.3, DECISIÓN DEL 29 OCT)
    S4, S5  Tabulado interactivo de la EMIM, XLSX manual mensual
            `datos/series/comunes/EMIM_indices_*.xlsx` (el más reciente), leído por
            `motores/lector_emim_xlsx.py` (EQUIPO EXCEL). Índices base 2018 = 100 por
            sector, rama y clase; el Banco de Indicadores solo baja a subsector (S-8).
    S9      IQY de la herramienta de índices de precios `S9_inpc_*.iqy`: INPC general y el
            genérico o agrupación de cada industria (campo `inpc` del catálogo, DECISIÓN DEL
            30 OCT), leído por `motores/lector_precios_iqy.py`.
    S10     IQY `S10_inpp_*.iqy`: INPP general "con petróleo y con servicios" (el de los
            boletines del INEGI; prompt 07, hallazgo del 22 oct) y las ramas y clases de
            31-33, base julio 2025 (la que reproduce la maqueta, P-22).
    Los IQY se reconsultan al correr; sin internet se usa la última copia CSV y se avisa.

CÁLCULOS (prompt 07, "Cálculos derivados"; cada uno con su razón económica)
    Variación anual del último periodo: (valor del último periodo / valor del mismo periodo
        del año anterior − 1) × 100, un decimal, mitad hacia arriba (misma regla de redondeo
        que Censos, 9.29). Compara contra el mismo mes del año anterior para quitar la
        estacionalidad: es la lectura estándar de coyuntura y la que usa la maqueta. Siempre
        el ÚLTIMO periodo publicado aunque traiga marca p1 o r1 (decisión de la tutora, 23
        oct). Si en ese periodo la serie no trae dato, el valor queda vacío con el motivo:
        no se corre el periodo hacia atrás, porque mezclaría meses en una misma oración.
        EMIM (S4 y S5), desde la P13 (tutora, 16 dic 2026): NO se calcula; se lee la variación
        anual que publica el INEGI en el renglón «Variación anual (Porcentaje)» del tabulado,
        porque la encuesta corrige cifras hacia atrás y la publicada ya trae el ajuste. «NC»
        queda sin valor. Solo si el tabulado no trae esos renglones (descarga vieja) se
        calcula con la regla de arriba y se avisa.
    Índice del último periodo: tal como lo publica el INEGI, un decimal.
    Deflactación a pesos de 2018 (`deflactar`): valor corriente / INPC del periodo × 100, con
        el INPC en su base original (2a quincena de julio de 2018 = 100); para series anuales,
        el INPC promedio de los 12 meses del año. Es la regla escrita en el prompt 07 (D-6,
        resuelta para S8 el 25 oct: reproduce la página 90). Se escribe aquí una sola vez y
        `series_scnm.py` la reutiliza. S6 (remuneraciones medias EMIM, página 91) ya no se
        arma aquí: desde el 9 dic 2026 la calcula motores/series_s6.py con el método de Cemento
        que decidió la tutora (media mensual por persona dependiente / INPC del mes); este
        módulo ya no escribe su hoja vacía ni sus rótulos (MOTIVO_S6 queda solo como texto).

QUÉ SERIE ES "LA INDUSTRIA" Y CUÁLES SON "LAS CLASES"
    Industria = el código con rol "rector" del catálogo; si no hay rector y la industria
    tiene un solo código, ese código. Sin rector y con varios códigos (automotriz, textil,
    química, chocolate, juguetes; pendiente 9.42) no hay serie "industria": su rótulo queda
    vacío con el motivo y se reportan los códigos uno por uno. Clases = los demás códigos
    del catálogo. Manufacturas = "31-33". Lo que una fuente no publica se lista como "no
    publicado", no se estima y su rótulo lleva el valor "No se publica" (en Calzado la EMIM
    no trae 316212, 316214 ni 316219; el INPP no trae 316212, 316213 ni 316214).

CÓDIGO NUEVO SIN ORIGEN NO SE DA POR TERMINADO: el origen de cada cifra queda en la fila
de Oraciones (serie, periodos, archivo) y en Validacion; el detalle de las fuentes está en
`datos/series/comunes/INSTRUCCIONES.md` y en el documento de exploración.
"""
import re
import unicodedata
from datetime import date
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

import series_inegi as nucleo
import lector_precios_iqy as precios
import lector_emim_xlsx as emim
import catalogo_industrias as catalogo

AQUI = Path(__file__).resolve().parent
COMUNES = AQUI.parent / "datos" / "series" / "comunes"

# Archivos comunes (patrones; el programa toma el más reciente que cumpla cada uno).
PATRON_EMIM_INDICES = "EMIM_indices_*.xlsx"
PATRON_INPC = "S9_inpc_*.iqy"
PATRON_INPP = "S10_inpp_*.iqy"
INSTRUCCIONES = COMUNES / "INSTRUCCIONES.md"

# Nombres de los índices tal como los publica el tabulado de la EMIM.
INDICE_VOLUMEN = "Índice de volumen físico de la producción"
INDICE_PERSONAL = "Índice de personal ocupado total"

# Hojas del Excel de series (prompt 07, "Especificación del Excel de series").
HOJA_S4 = "S4_EMIM_volumen"
HOJA_S5 = "S5_EMIM_personal"
HOJA_S6 = "S6_EMIM_remuneraciones"
HOJA_S9 = "S9_INPC"
HOJA_S10 = "S10_INPP"

CODIGO_MANUFACTURAS = "31-33"
NOMBRE_INPC_GENERAL = "Índice general"
# INPP general que usa el programa mientras la tutora no diga otra variante (prompt 07,
# hallazgo del 22 oct 2026; la maqueta da 133.6 y el Banco 133.8 en feb 2026: abierto).
NOMBRE_INPP_GENERAL = "INPP con petróleo y con servicios"

REGLA_VARIACION = ("(valor del último periodo / valor del mismo periodo del año anterior − 1) "
                   "× 100, un decimal, mitad hacia arriba")
REGLA_INDICE = "valor del último periodo tal como lo publica el INEGI, un decimal"
# P13 (respuesta de la tutora del 16 dic 2026): en la EMIM se usa la variación anual que publica el
# INEGI, no la calculada, porque la encuesta corrige cifras hacia atrás y la publicada ya trae el
# ajuste. Solo si el tabulado no trae los renglones «Variación anual (Porcentaje)» (descargas viejas)
# se calcula con REGLA_VARIACION y se avisa.
REGLA_VARIACION_EMIM = ("variación anual que publica el INEGI en el tabulado (renglón «Variación anual "
                        "(Porcentaje)»), un decimal; si el tabulado no la trae, " + REGLA_VARIACION)
REGLA_PERIODO = "último periodo publicado de la serie, aunque traiga marca p1 o r1"
REGLA_TEXTO = "texto tomado del catálogo de industrias o de la unidad de la serie; no se calcula"
MOTIVO_S6 = ("la fórmula de la remuneración media a pesos de 2018 de la página 91 no se ha "
             "reproducido (documento de exploración, sección 10); pendiente con la tutora (S-3, S-9)")
# Valor de Oraciones cuando la FUENTE no publica la serie de un código (B1, revisión de
# Alejandro del 1 nov 2026; PLAN 5.7). Es el único caso en que el Word escribe "no se
# publica". Un valor vacío significa "no se pudo calcular" (por ejemplo, sin dato en el
# último periodo) y el Word deja [PENDIENTE] con el motivo de Origen; antes los dos casos
# quedaban vacíos y el Word no podía distinguirlos.
NO_SE_PUBLICA = "No se publica"

PATRON_CODIGO = re.compile(r"^(\d{2}-\d{2}|\d{2,6})\b")
PATRON_PERIODO = re.compile(r"^(\d{4})(?:/(\d{2}))?$")
PATRON_FECHA = re.compile(r"\d{4}-\d{2}-\d{2}")
MESES = ("enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto",
         "septiembre", "octubre", "noviembre", "diciembre")
TRIMESTRES = ("primer", "segundo", "tercer", "cuarto")


# ------------------------------------------------------------------ utilidades de texto
def sin_acentos(texto):
    """Minúsculas, sin acentos y con espacios sencillos, para comparar nombres del INEGI."""
    plano = unicodedata.normalize("NFKD", str(texto))
    plano = "".join(c for c in plano if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", plano).strip().lower()


def codigo_de(nombre):
    """Código SCIAN con el que empieza el nombre de una serie ("3162 Fabricación de
    calzado" → "3162"; "31-33 Industrias manufactureras" → "31-33"), o None."""
    m = PATRON_CODIGO.match(str(nombre).strip())
    return m.group(1) if m else None


def periodo_en_texto(periodo, frecuencia):
    """Cómo se nombra el periodo en la oración: "agosto de 2026" (mensual), "segundo
    trimestre de 2026" (trimestral), "2025" (anual). Devuelve el periodo tal cual si no
    se reconoce, para no inventar."""
    m = PATRON_PERIODO.match(str(periodo).strip())
    if not m:
        return str(periodo)
    anio, sub = m.group(1), m.group(2)
    frec = sin_acentos(frecuencia)
    if sub is None:
        return anio
    n = int(sub)
    if frec.startswith("mensual") and 1 <= n <= 12:
        return f"{MESES[n - 1]} de {anio}"
    if frec.startswith("trimestral") and 1 <= n <= 4:
        return f"{TRIMESTRES[n - 1]} trimestre de {anio}"
    return str(periodo)


def periodo_anterior(periodo):
    """El mismo periodo del año anterior: "2026/08" → "2025/08"; "2025" → "2024"."""
    m = PATRON_PERIODO.match(str(periodo).strip())
    if not m:
        return None
    anio = int(m.group(1)) - 1
    return f"{anio}/{m.group(2)}" if m.group(2) else str(anio)


# ------------------------------------------------------------------- cálculos
def a_decimal(texto):
    """Decimal del texto que guarda la tabla, o None si está vacío o no es número
    (el INEGI escribe "ND" o "-" en lo que no publica; nunca se vuelve 0)."""
    t = str(texto).strip() if texto is not None else ""
    if not t:
        return None
    try:
        return Decimal(t.replace(",", ""))
    except InvalidOperation:
        return None


def redondear(valor, decimales=1):
    """Redondeo mitad hacia arriba (el ROUND de Excel, 9.29), como float."""
    q = Decimal(1).scaleb(-decimales)
    return float(Decimal(valor).quantize(q, rounding=ROUND_HALF_UP))


def valores_por_periodo(tabla, columna):
    """{periodo: texto} de una columna de la tabla del núcleo (periodo sin marca)."""
    return {f[0]: f[columna] for f in tabla["filas"]}


def variacion_anual(valores, periodo):
    """Variación anual del periodo: (valor / valor del mismo periodo del año anterior − 1)
    × 100, un decimal. Devuelve (valor o None, motivo). Con cero en el denominador no se
    divide: queda None con motivo."""
    anterior = periodo_anterior(periodo)
    if anterior is None:
        return None, f"periodo no reconocido: {periodo}"
    actual, previo = a_decimal(valores.get(periodo)), a_decimal(valores.get(anterior))
    if actual is None:
        return None, f"sin dato publicado en {periodo}"
    if previo is None:
        return None, f"sin dato publicado en {anterior} (el mismo periodo del año anterior)"
    if previo == 0:
        return None, f"el valor de {anterior} es cero; no se divide"
    return redondear((actual / previo - 1) * 100), ""


def deflactar(corrientes, inpc, anual=False):
    """Pesos de 2018 = valor corriente / INPC × 100, con el INPC en su base original (2a
    quincena de julio de 2018 = 100). `corrientes` e `inpc` son {periodo: texto}. Series
    mensuales: el INPC del mismo mes. Series anuales (anual=True): el INPC promedio de los
    12 meses del año, y si el año no tiene los 12 meses el valor queda fuera con aviso.
    Devuelve ({periodo: float con dos decimales}, avisos). Regla del prompt 07 (D-6)."""
    avisos, salida = [], {}
    promedios = {}
    if anual:
        por_anio = {}
        for p, v in inpc.items():
            m = PATRON_PERIODO.match(str(p))
            d = a_decimal(v)
            if m and m.group(2) and d is not None:
                por_anio.setdefault(m.group(1), []).append(d)
        for anio, meses in por_anio.items():
            if len(meses) == 12:
                promedios[anio] = sum(meses) / 12
            else:
                avisos.append(f"INPC de {anio}: {len(meses)} meses publicados, no 12; "
                              "ese año no se deflacta")
    for p, v in corrientes.items():
        valor = a_decimal(v)
        if valor is None:
            continue
        deflactor = promedios.get(str(p)) if anual else a_decimal(inpc.get(p))
        if deflactor is None:
            avisos.append(f"{p}: sin INPC para deflactar; el periodo queda fuera")
            continue
        if deflactor == 0:
            avisos.append(f"{p}: INPC igual a cero; no se divide")
            continue
        salida[p] = redondear(valor / deflactor * 100, 2)
    return salida, avisos


# ------------------------------------------------------------------- catálogo
def codigos_industria(entrada):
    """(código de la industria o None, [clases], motivo). Industria = rol "rector"; si
    no hay rector y solo hay un código, ese; si no, None con el motivo (9.42)."""
    codigos = [c["codigo"] for c in entrada["codigos"]]
    rectores = [c["codigo"] for c in entrada["codigos"] if c.get("rol") == "rector"]
    if rectores:
        industria = rectores[0]
    elif len(codigos) == 1:
        industria = codigos[0]
    else:
        return None, codigos, ("la industria tiene varias unidades SCIAN y ningún código rector "
                               "en el catálogo (pendiente 9.42); se reportan sus códigos uno por uno")
    return industria, [c for c in codigos if c != industria], ""


def genericos_inpc(entrada):
    """Lista de {"nombre", "tipo"} del campo `inpc` del catálogo (DECISIÓN DEL 30 OCT
    2026), y motivo cuando no hay: campo ausente (tarea 9.48 j) o None (la industria no
    tiene genérico: el consumidor no compra lo que produce)."""
    if "inpc" not in entrada:
        return [], ("el catálogo todavía no trae el campo `inpc` de esta industria (tarea 9.48 j "
                    "del EQUIPO EXCEL); la página 92 va solo con el INPC general")
    campo = entrada["inpc"]
    if campo is None:
        return [], ("la industria no tiene genérico del INPC (el consumidor no compra lo que "
                    "produce); la página 92 va solo con el INPC general")
    lista = campo if isinstance(campo, (list, tuple)) else [campo]
    limpios = []
    for g in lista:
        if isinstance(g, dict) and g.get("nombre"):
            limpios.append({"nombre": str(g["nombre"]), "tipo": str(g.get("tipo", ""))})
        elif isinstance(g, str) and g.strip():
            limpios.append({"nombre": g.strip(), "tipo": ""})
    if not limpios:
        return [], "el campo `inpc` del catálogo está vacío o mal formado; se usa solo el general"
    return limpios, ""


# ------------------------------------------------------------------- recorte de tablas
def ultimo_archivo(patron, carpeta, avisos=None):
    """El archivo más reciente que cumple el patrón, o None. Más reciente = la última fecha
    AAAA-MM-DD del nombre (la de la descarga, como en `EMIM_indices_2007_2026-10-29.xlsx`) o,
    si el nombre no la trae (los IQY), la fecha de modificación. Si hay varios, agrega a
    `avisos` cuál se usa (B3, revisión de Alejandro del 1 nov 2026: el orden alfabético podía
    tomar uno viejo sin decirlo)."""
    archivos = list(Path(carpeta).glob(patron))
    if not archivos:
        return None

    def fecha(ruta):
        en_nombre = PATRON_FECHA.findall(ruta.name)
        modificado = ruta.stat().st_mtime
        return (en_nombre[-1] if en_nombre else date.fromtimestamp(modificado).isoformat(), modificado)

    archivos.sort(key=fecha)
    elegido = archivos[-1]
    if len(archivos) > 1 and avisos is not None:
        otros = ", ".join(a.name for a in archivos[:-1])
        avisos.append(f"hay {len(archivos)} archivos {patron} en {carpeta}: se usa {elegido.name}, el de "
                      f"fecha más reciente, y no se leen {otros}; si no es el correcto, deja solo uno "
                      "(INSTRUCCIONES.md)")
    return elegido


def buscar_serie(tabla, codigo=None, nombre=None):
    """La serie de la tabla cuyo nombre empieza con `codigo` o coincide con `nombre` (sin
    acentos ni mayúsculas; también si el nombre del INEGI empieza con el buscado), o None."""
    for s in tabla["series"]:
        if codigo is not None and codigo_de(s["nombre"]) == codigo:
            return s
    if nombre is not None:
        buscado = sin_acentos(nombre)
        iguales = [s for s in tabla["series"] if sin_acentos(s["nombre"]) == buscado]
        if iguales:
            return iguales[0]
        empiezan = [s for s in tabla["series"] if sin_acentos(s["nombre"]).startswith(buscado)]
        if len(empiezan) == 1:
            return empiezan[0]
    return None


def recortar(tabla, series):
    """Tabla NUEVA con solo las series dadas (en ese orden), misma forma que el núcleo:
    Periodos, Marca, Área geográfica y una columna por serie. Las series se renumeran."""
    columnas = [0, 1, 2] + [s["columna"] for s in series]
    nuevas = [dict(s, columna=3 + k) for k, s in enumerate(series)]
    return {"encabezados": [tabla["encabezados"][j] for j in columnas],
            "series": nuevas,
            "filas": [[f[j] for j in columnas] for f in tabla["filas"]],
            "notas": list(tabla.get("notas", [])),
            "avisos": list(tabla.get("avisos", []))}


def ultimo_periodo(tabla):
    """Último periodo de la tabla (sin marca) y su marca."""
    f = tabla["filas"][-1]
    return f[0], f[1]


def _fila_validacion(hoja, fuente, tabla, pedidos, recibidos, no_publicados, base=""):
    """Una fila de Validacion por hoja, con el origen completo de sus cifras."""
    unidades = sorted({s["unidad"] for s in tabla["series"]}) if tabla else []
    return {"hoja": hoja, "archivo": fuente.get("iqy"), "direccion": fuente.get("direccion"),
            "estado": fuente.get("estado"), "descarga": fuente.get("descarga"),
            "copia": fuente.get("copia"), "fecha_datos": fuente.get("fecha_datos"),
            "observaciones": len(tabla["filas"]) if tabla else 0,
            "primer_periodo": " ".join(tabla["filas"][0][:2]).strip() if tabla else None,
            "ultimo_periodo": " ".join(tabla["filas"][-1][:2]).strip() if tabla else None,
            "unidad": "; ".join(unidades), "base": base,
            "codigos_pedidos": list(pedidos), "codigos_recibidos": list(recibidos),
            "codigos_no_publicados": list(no_publicados),
            "notas": list(fuente.get("notas", []))}


def _oracion(seccion, rotulo, valor, regla, origen):
    return {"seccion": seccion, "rotulo": rotulo, "valor": valor, "regla": regla, "origen": origen}


# ------------------------------------------------------------------- EMIM (S4, S5)
def hoja_emim(tabulado, indice, hoja, rotulo_base, seccion, industria, clases, motivo_ind, archivo):
    """Tabla, oraciones, fila de Validacion y avisos de un índice de la EMIM para una
    industria: manufacturas (31-33), industria y clases, en ese orden."""
    pedidos = [CODIGO_MANUFACTURAS] + ([industria] if industria else []) + list(clases)
    fuente = emim.tabla_indice(tabulado, indice, pedidos)
    avisos = list(fuente["avisos"])
    oraciones, no_publicados = [], []
    tabla = fuente["tabla"]
    if tabla is None:
        for c in pedidos:
            no_publicados.append(c)
        # Todos los rótulos de la hoja, vacíos y con el motivo real (B2): si faltaran, el Word
        # daría un motivo genérico ("no trae el rótulo") en lugar de este.
        motivo = f"{hoja}: el tabulado {archivo} no trae el índice «{indice}» para ningún código pedido"
        oraciones.append(_oracion(seccion, "Periodo EMIM", None, REGLA_PERIODO, motivo))
        for r in ([f"{rotulo_base}, manufacturas", f"{rotulo_base}, industria"]
                  + [f"{rotulo_base}, clase {c}" for c in clases]):
            oraciones.append(_oracion(seccion, r, None, REGLA_VARIACION, motivo))
        return tabla, oraciones, _fila_validacion(hoja, fuente, None, pedidos, [], no_publicados,
                                                  base="Índice base 2018 = 100"), avisos
    recibidos = [codigo_de(s["nombre"]) for s in tabla["series"]]
    no_publicados = [c for c in pedidos if c not in recibidos]
    periodo, marca = ultimo_periodo(tabla)
    frecuencia = tabla["series"][0]["frecuencia"] or "Mensual"
    oraciones.append(_oracion(seccion, "Periodo EMIM", periodo_en_texto(periodo, frecuencia),
                              REGLA_PERIODO, f"{hoja}: último periodo {periodo} {marca}".strip()
                              + f"; {archivo}"))

    calculadas = []

    def agregar(rotulo, codigo, motivo_fijo=""):
        s = buscar_serie(tabla, codigo=codigo) if codigo else None
        if codigo is None:
            oraciones.append(_oracion(seccion, rotulo, None, REGLA_VARIACION, f"{hoja}: {motivo_fijo}"))
            return
        if s is None:
            oraciones.append(_oracion(seccion, rotulo, NO_SE_PUBLICA, REGLA_VARIACION,
                                      f"{hoja}: la EMIM no publica el código {codigo}; no se estima"))
            return
        publicadas = _variaciones_emim(tabulado, indice, codigo)
        if publicadas is not None:
            valor, motivo = variacion_publicada(publicadas, periodo)
            origen = (f"{hoja}, renglón «Variación anual (Porcentaje)» de «{indice}» {codigo}, periodo "
                      f"{periodo}, tal como lo publica el INEGI (P13); {archivo}")
        else:
            valor, motivo = variacion_anual(valores_por_periodo(tabla, s["columna"]), periodo)
            origen = (f"{hoja}, serie «{s['nombre']}», periodos {periodo} y {periodo_anterior(periodo)}; "
                      f"{archivo}; el tabulado no trae la variación publicada: se calcula")
            calculadas.append(codigo)
        oraciones.append(_oracion(seccion, rotulo, valor, REGLA_VARIACION_EMIM,
                                  origen if not motivo else f"{origen}; {motivo}"))

    agregar(f"{rotulo_base}, manufacturas", CODIGO_MANUFACTURAS)
    agregar(f"{rotulo_base}, industria", industria, motivo_ind)
    for c in clases:
        agregar(f"{rotulo_base}, clase {c}", c)
    if no_publicados:
        avisos.append(f"{hoja}: la EMIM no publica {no_publicados}; se omiten y van a Validacion")
    if calculadas:
        avisos.append(f"{hoja}: {archivo} no trae la variación anual publicada de {calculadas}; se calculó "
                      "sobre el índice (P13 pide la publicada: baja el tabulado con «Dato» y «Variación anual»)")
    fila = _fila_validacion(hoja, fuente, tabla, pedidos, recibidos, no_publicados,
                            base="Índice base 2018 = 100")
    return tabla, oraciones, fila, avisos


def _variaciones_emim(tabulado, indice, codigo):
    """{periodo: texto} de la variación anual que publica el tabulado de la EMIM para ese índice y
    código (lector_emim_xlsx.variaciones_publicadas), o None si el tabulado no la trae."""
    if not tabulado or not tabulado.get("variaciones"):
        return None
    nombre = emim.buscar_indice(tabulado, indice)
    return emim.variaciones_publicadas(tabulado, nombre, codigo) if nombre else None


def variacion_publicada(publicadas, periodo):
    """(valor a un decimal o None, motivo) de la variación anual publicada en ese periodo. Se lee,
    no se calcula: «NC» (no calculable) o una celda vacía quedan sin valor, con su motivo."""
    texto = (publicadas.get(periodo) or "").strip()
    if texto.upper() == emim.NO_CALCULABLE:
        return None, f"el INEGI la publica como NC (no calculable) en {periodo}; no se calcula"
    valor = a_decimal(texto)
    if valor is None:
        return None, f"sin variación anual publicada en {periodo}; no se calcula"
    return redondear(float(valor), 1), ""


# ------------------------------------------------------------------- precios (S9, S10)
def _fuente_precios(ruta_iqy, carpeta_copias, solo_copias):
    """Resultado de `obtener_serie` del lector de precios o, con solo_copias, la última
    copia CSV sin consultar al INEGI (para pruebas sin internet)."""
    if not solo_copias:
        return precios.obtener_serie(ruta_iqy, carpeta_copias)
    ruta_copia, fecha = precios.ultima_copia(ruta_iqy, carpeta_copias)
    resultado = {"iqy": Path(ruta_iqy).name, "direccion": "copia local (no se consultó al INEGI)",
                 "estado": nucleo.ESTADO_SIN_DATOS, "descarga": None, "copia": None,
                 "fecha_datos": None, "notas": [], "tabla": None, "avisos": []}
    if ruta_copia is None:
        resultado["avisos"].append(f"{Path(ruta_iqy).name}: no hay copia CSV; la hoja queda sin datos")
        return resultado
    tabla = precios.leer_copia(ruta_copia)
    resultado.update(estado=nucleo.ESTADO_COPIA_ANTERIOR, copia=str(ruta_copia), fecha_datos=fecha,
                     notas=tabla.get("notas", []), tabla=tabla,
                     avisos=[f"{Path(ruta_iqy).name}: se usan los datos del {fecha} (copia "
                             f"{ruta_copia.name}); no se consultó al INEGI"])
    return resultado


def hoja_inpc(fuente, genericos, motivo_gen, archivo):
    """S9: INPC general y el genérico o agrupación de la industria (páginas 92 y 93)."""
    seccion, hoja = "Precios al consumidor (páginas 92 y 93)", HOJA_S9
    avisos = list(fuente["avisos"])
    tabla_completa = fuente["tabla"]
    oraciones = []
    pedidos = [NOMBRE_INPC_GENERAL] + [g["nombre"] for g in genericos]

    def sin_datos(motivo, no_publicados):
        # Todos los rótulos de la hoja, vacíos y con el motivo real (B2).
        vacias = [_oracion(seccion, r, None, REGLA_INDICE, f"{hoja}: {motivo}")
                  for r in ("Periodo INPC", "Variación anual INPC general", "Índice INPC general, último mes",
                            "Variación anual INPC genérico", "Índice INPC genérico, último mes",
                            "Nombre del genérico")]
        return None, vacias, _fila_validacion(hoja, fuente, None, pedidos, [], no_publicados), avisos, motivo

    if tabla_completa is None:
        return sin_datos(f"sin datos en {archivo}" + (f" ({fuente['avisos'][0]})" if fuente["avisos"] else ""),
                         pedidos)
    general = buscar_serie(tabla_completa, nombre=NOMBRE_INPC_GENERAL)
    encontrados = [s for s in [general] if s]
    nombres_gen, no_publicados = [], []
    if general is None:
        no_publicados.append(NOMBRE_INPC_GENERAL)
        avisos.append(f"{hoja}: el IQY no trae «{NOMBRE_INPC_GENERAL}»")
    for g in genericos:
        s = buscar_serie(tabla_completa, nombre=g["nombre"])
        if s is None:
            no_publicados.append(g["nombre"])
            avisos.append(f"{hoja}: el IQY común del INPC no trae «{g['nombre']}»; hay que volver a "
                          "bajarlo con esa serie (INSTRUCCIONES.md)")
        else:
            encontrados.append(s)
            nombres_gen.append(s["nombre"])
    tabla = recortar(tabla_completa, encontrados) if encontrados else None
    if tabla is None:
        return sin_datos(f"{archivo} no trae ninguna de las series pedidas ({', '.join(no_publicados)}); "
                         "hay que volver a bajarlo (INSTRUCCIONES.md)", no_publicados)
    periodo, marca = ultimo_periodo(tabla)
    frecuencia = tabla["series"][0]["frecuencia"] or "Mensual"
    base = tabla["series"][0]["unidad"]
    oraciones.append(_oracion(seccion, "Periodo INPC", periodo_en_texto(periodo, frecuencia),
                              REGLA_PERIODO, f"{hoja}: último periodo {periodo} {marca}".strip() + f"; {archivo}"))

    def agregar(rotulo_var, rotulo_ind, s, motivo_fijo=""):
        if s is None:
            for r in (rotulo_var, rotulo_ind):
                oraciones.append(_oracion(seccion, r, None, REGLA_VARIACION, f"{hoja}: {motivo_fijo}"))
            return
        valores = valores_por_periodo(tabla, s["columna"])
        valor, motivo = variacion_anual(valores, periodo)
        origen = f"{hoja}, serie «{s['nombre']}», periodos {periodo} y {periodo_anterior(periodo)}; {archivo}"
        oraciones.append(_oracion(seccion, rotulo_var, valor, REGLA_VARIACION,
                                  origen if not motivo else f"{origen}; {motivo}"))
        indice = a_decimal(valores.get(periodo))
        oraciones.append(_oracion(seccion, rotulo_ind, redondear(indice) if indice is not None else None,
                                  REGLA_INDICE, f"{hoja}, serie «{s['nombre']}», periodo {periodo}; {archivo}"
                                  + ("" if indice is not None else f"; sin dato publicado en {periodo}")))

    agregar("Variación anual INPC general", "Índice INPC general, último mes", general,
            f"el IQY no trae «{NOMBRE_INPC_GENERAL}»")
    if nombres_gen:
        # Con varias agrupaciones (textil) cada una lleva su rótulo con el nombre; la primera
        # lleva además el rótulo simple que lee la página 92.
        for k, nombre in enumerate(nombres_gen):
            s = buscar_serie(tabla, nombre=nombre)
            sufijo = "" if k == 0 else f" {nombre}"
            agregar(f"Variación anual INPC genérico{sufijo}", f"Índice INPC genérico, último mes{sufijo}", s)
        oraciones.append(_oracion(seccion, "Nombre del genérico", " y ".join(nombres_gen), REGLA_TEXTO,
                                  f"{hoja}: campo `inpc` del catálogo de industrias; nombre tal como lo "
                                  "publica el INEGI"))
    else:
        motivo = motivo_gen or f"el IQY común del INPC no trae el genérico pedido {no_publicados}"
        agregar("Variación anual INPC genérico", "Índice INPC genérico, último mes", None, motivo)
        oraciones.append(_oracion(seccion, "Nombre del genérico", None, REGLA_TEXTO, f"{hoja}: {motivo}"))
    fila = _fila_validacion(hoja, fuente, tabla, pedidos, [s["nombre"] for s in tabla["series"]],
                            no_publicados, base=base)
    return tabla, oraciones, fila, avisos, ""


def hoja_inpp(fuente, industria, clases, motivo_ind, archivo):
    """S10: INPP general, industria y clases (páginas 94 y 95); la base sale de la unidad."""
    seccion, hoja = "Precios productor (páginas 94 y 95)", HOJA_S10
    avisos = list(fuente["avisos"])
    tabla_completa = fuente["tabla"]
    oraciones = []
    pedidos = [NOMBRE_INPP_GENERAL] + ([industria] if industria else []) + list(clases)

    def sin_datos(motivo, no_publicados):
        # Todos los rótulos de la hoja, vacíos y con el motivo real (B2).
        rotulos = (["Periodo INPP", "Base INPP", "Variación anual INPP, general", "Índice INPP general, último mes",
                    "Variación anual INPP, industria", "Índice INPP industria"]
                   + [r for c in clases for r in (f"Variación anual INPP, clase {c}", f"Índice INPP clase {c}")])
        vacias = [_oracion(seccion, r, None, REGLA_INDICE, f"{hoja}: {motivo}") for r in rotulos]
        return None, vacias, _fila_validacion(hoja, fuente, None, pedidos, [], no_publicados), avisos, motivo

    if tabla_completa is None:
        return sin_datos(f"sin datos en {archivo}" + (f" ({fuente['avisos'][0]})" if fuente["avisos"] else ""),
                         pedidos)
    general = buscar_serie(tabla_completa, nombre=NOMBRE_INPP_GENERAL)
    encontrados, recibidos, no_publicados = [], [], []
    if general is None:
        no_publicados.append(NOMBRE_INPP_GENERAL)
        avisos.append(f"{hoja}: el IQY no trae «{NOMBRE_INPP_GENERAL}»")
    else:
        encontrados.append(general)
        recibidos.append(general["nombre"])
    for c in ([industria] if industria else []) + list(clases):
        s = buscar_serie(tabla_completa, codigo=c)
        if s is None or (s["vacias"] >= len(tabla_completa["filas"])):
            no_publicados.append(c)
            continue
        encontrados.append(s)
        recibidos.append(c)
    tabla = recortar(tabla_completa, encontrados) if encontrados else None
    if tabla is None:
        return sin_datos(f"{archivo} no trae ninguna de las series pedidas ({', '.join(no_publicados)})",
                         no_publicados)
    periodo, marca = ultimo_periodo(tabla)
    frecuencia = tabla["series"][0]["frecuencia"] or "Mensual"
    base = tabla["series"][0]["unidad"]
    oraciones.append(_oracion(seccion, "Periodo INPP", periodo_en_texto(periodo, frecuencia),
                              REGLA_PERIODO, f"{hoja}: último periodo {periodo} {marca}".strip() + f"; {archivo}"))
    oraciones.append(_oracion(seccion, "Base INPP", base, REGLA_TEXTO,
                              f"{hoja}: unidad de la serie tal como la publica el INEGI; {archivo}"))

    def agregar(rotulo_var, rotulo_ind, s, motivo_fijo="", no_publica=False):
        # no_publica: el INPP no trae la serie de ese código (B1); sin serie por otra causa
        # (sin rector, el IQY no trae el general) el valor queda vacío.
        if s is None:
            for r in (rotulo_var, rotulo_ind):
                oraciones.append(_oracion(seccion, r, NO_SE_PUBLICA if no_publica else None,
                                          REGLA_VARIACION, f"{hoja}: {motivo_fijo}"))
            return
        valores = valores_por_periodo(tabla, s["columna"])
        valor, motivo = variacion_anual(valores, periodo)
        origen = f"{hoja}, serie «{s['nombre']}», periodos {periodo} y {periodo_anterior(periodo)}; {archivo}"
        oraciones.append(_oracion(seccion, rotulo_var, valor, REGLA_VARIACION,
                                  origen if not motivo else f"{origen}; {motivo}"))
        indice = a_decimal(valores.get(periodo))
        oraciones.append(_oracion(seccion, rotulo_ind, redondear(indice) if indice is not None else None,
                                  REGLA_INDICE, f"{hoja}, serie «{s['nombre']}», periodo {periodo}; {archivo}"
                                  + ("" if indice is not None else f"; sin dato publicado en {periodo}")))

    agregar("Variación anual INPP, general", "Índice INPP general, último mes",
            buscar_serie(tabla, nombre=NOMBRE_INPP_GENERAL), f"el IQY no trae «{NOMBRE_INPP_GENERAL}»")
    if industria is None:
        agregar("Variación anual INPP, industria", "Índice INPP industria", None, motivo_ind)
    else:
        agregar("Variación anual INPP, industria", "Índice INPP industria",
                buscar_serie(tabla, codigo=industria), f"el INPP no publica el código {industria}; no se estima",
                no_publica=True)
    for c in clases:
        agregar(f"Variación anual INPP, clase {c}", f"Índice INPP clase {c}", buscar_serie(tabla, codigo=c),
                f"el INPP no publica la clase {c}; no se estima", no_publica=True)
    if no_publicados:
        avisos.append(f"{hoja}: el INPP no publica {no_publicados}; se omiten y van a Validacion")
    fila = _fila_validacion(hoja, fuente, tabla, pedidos, recibidos, no_publicados, base=base)
    return tabla, oraciones, fila, avisos, ""


# ------------------------------------------------------------------- entrada principal
def series_mensuales(clave_industria, carpeta_comunes=None, carpeta_copias=None, solo_copias=False):
    """Familia mensual de una industria del catálogo. Devuelve un diccionario con:
        industria, nombre_editorial, codigo_industria, clases,
        hojas       {nombre de hoja: {"tabla": tabla del núcleo o None, "fuente": resultado de
                     la fuente, "motivo": por qué está vacía}} para S4, S5, S6, S9 y S10
        oraciones   filas de la hoja Oraciones (seccion, rotulo, valor, regla, origen)
        validacion  una fila por hoja con el origen de sus cifras
        avisos      textos en español para la consola
    carpeta_comunes: dónde están los archivos comunes (por omisión datos/series/comunes/);
    carpeta_copias: dónde guardar y buscar las copias CSV de los IQY (por omisión, junto al
    IQY); solo_copias=True no consulta al INEGI (pruebas sin internet). Si falta un archivo
    común, la hoja queda sin datos y el aviso remite a INSTRUCCIONES.md (la consola puede
    mostrar la tarjeta con consola.tarjeta_insumo)."""
    comunes = Path(carpeta_comunes) if carpeta_comunes else COMUNES
    entrada = catalogo.obtener(clave_industria)
    if entrada is None:
        raise ValueError(f"La industria «{clave_industria}» no está en motores/catalogo_industrias.py")
    industria, clases, motivo_ind = codigos_industria(entrada)
    genericos, motivo_gen = genericos_inpc(entrada)
    salida = {"industria": clave_industria, "nombre_editorial": entrada["nombre_editorial"],
              "codigo_industria": industria, "clases": clases, "hojas": {}, "oraciones": [],
              "validacion": [], "avisos": [], "archivos_faltantes": []}
    if motivo_ind:
        salida["avisos"].append(f"{clave_industria}: {motivo_ind}")
    if motivo_gen:
        salida["avisos"].append(f"{clave_industria}: {motivo_gen}")

    # S4 y S5: tabulado de la EMIM (solo manufacturas).
    es_manufactura = any(c.startswith(("31", "32", "33")) for c in ([industria] if industria else []) + clases)
    ruta_emim = ultimo_archivo(PATRON_EMIM_INDICES, comunes, salida["avisos"])
    if not es_manufactura:
        motivo = "la EMIM cubre solo la industria manufacturera (31-33); esta industria no está en ella"
        for hoja in (HOJA_S4, HOJA_S5):
            salida["hojas"][hoja] = {"tabla": None, "fuente": None, "motivo": motivo}
        salida["avisos"].append(f"{clave_industria}: {motivo}; sin páginas 5 y 76")
    elif ruta_emim is None:
        motivo = f"falta {PATRON_EMIM_INDICES} en {comunes}"
        salida["archivos_faltantes"].append(PATRON_EMIM_INDICES)
        for hoja in (HOJA_S4, HOJA_S5):
            salida["hojas"][hoja] = {"tabla": None, "fuente": None, "motivo": motivo}
        salida["avisos"].append(f"{motivo}; cómo se descarga: {INSTRUCCIONES}")
    else:
        tabulado = emim.leer_tabulado(ruta_emim)
        for indice, hoja, rotulo_base, seccion in (
                (INDICE_VOLUMEN, HOJA_S4, "Variación anual volumen EMIM", "Producción (página 5)"),
                (INDICE_PERSONAL, HOJA_S5, "Variación anual personal EMIM", "Personal ocupado (página 76)")):
            tabla, oraciones, fila, avisos = hoja_emim(tabulado, indice, hoja, rotulo_base, seccion,
                                                       industria, clases, motivo_ind, ruta_emim.name)
            salida["hojas"][hoja] = {"tabla": tabla, "fuente": fila, "motivo": "" if tabla else
                                     f"el tabulado no trae «{indice}» para los códigos pedidos"}
            salida["oraciones"].extend(oraciones)
            salida["validacion"].append(fila)
            salida["avisos"].extend(avisos)

    # S9: INPC general y genérico.
    ruta_inpc = ultimo_archivo(PATRON_INPC, comunes, salida["avisos"])
    if ruta_inpc is None:
        motivo = f"falta {PATRON_INPC} en {comunes}"
        salida["archivos_faltantes"].append(PATRON_INPC)
        salida["hojas"][HOJA_S9] = {"tabla": None, "fuente": None, "motivo": motivo}
        salida["avisos"].append(f"{motivo}; cómo se descarga: {INSTRUCCIONES}")
    else:
        fuente = _fuente_precios(ruta_inpc, carpeta_copias, solo_copias)
        tabla, oraciones, fila, avisos, motivo = hoja_inpc(fuente, genericos, motivo_gen, ruta_inpc.name)
        salida["hojas"][HOJA_S9] = {"tabla": tabla, "fuente": fila, "motivo": motivo}
        salida["oraciones"].extend(oraciones)
        salida["validacion"].append(fila)
        salida["avisos"].extend(avisos)

    # S10: INPP general, industria y clases.
    ruta_inpp = ultimo_archivo(PATRON_INPP, comunes, salida["avisos"])
    if ruta_inpp is None:
        motivo = f"falta {PATRON_INPP} en {comunes}"
        salida["archivos_faltantes"].append(PATRON_INPP)
        salida["hojas"][HOJA_S10] = {"tabla": None, "fuente": None, "motivo": motivo}
        salida["avisos"].append(f"{motivo}; cómo se descarga: {INSTRUCCIONES}")
    else:
        fuente = _fuente_precios(ruta_inpp, carpeta_copias, solo_copias)
        tabla, oraciones, fila, avisos, motivo = hoja_inpp(fuente, industria, clases, motivo_ind, ruta_inpp.name)
        salida["hojas"][HOJA_S10] = {"tabla": tabla, "fuente": fila, "motivo": motivo}
        salida["oraciones"].extend(oraciones)
        salida["validacion"].append(fila)
        salida["avisos"].extend(avisos)

    # "Periodo precios": el Word lo lee para las páginas 92 a 95; si INPC e INPP no cierran
    # el mismo mes, queda vacío con el motivo y cada hoja conserva su propio periodo.
    periodos = {o["rotulo"]: o["valor"] for o in salida["oraciones"] if o["rotulo"] in ("Periodo INPC", "Periodo INPP")}
    if len(periodos) == 2 and periodos["Periodo INPC"] == periodos["Periodo INPP"]:
        salida["oraciones"].append(_oracion("Precios (páginas 92 a 95)", "Periodo precios", periodos["Periodo INPC"],
                                            REGLA_PERIODO, "mismo último periodo en S9_INPC y S10_INPP"))
    else:
        salida["oraciones"].append(_oracion("Precios (páginas 92 a 95)", "Periodo precios", None, REGLA_PERIODO,
                                            f"INPC e INPP no cierran el mismo periodo o falta uno: {periodos}"))
        if len(periodos) == 2:
            salida["avisos"].append(f"INPC e INPP cierran en periodos distintos: {periodos}")
    return salida
