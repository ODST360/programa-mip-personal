# -*- coding: utf-8 -*-
"""
S6: REMUNERACIONES MEDIAS MENSUALES DE LA EMIM, A PESOS DE 2018 (página 91; EQUIPO EXCEL)
=========================================================================================
Plan: PLAN_EQUIPO.md 6.3 y 5.7. Contrato: prompts/07_Series_INEGI.md (S6). Propuesta y
validación: C:\\INEGI\\referencias\\s6_scripts\\Propuesta_S6_2026-12-09.md (9 dic 2026). Es una
etapa de CÁLCULO: las cifras del texto automático de la página 91 salen de aquí con su regla y su
origen; el Word solo lee.

DECISIÓN DE LA TUTORA (9 dic 2026, consulta directa de Alejandro): el procedimiento de su libro de
Cemento, `REmuneracionesEMIM_3.xlsx`, con el personal y las remuneraciones «pagados por esa razón
social» (dependientes de la razón social). Sustituye al método anterior de la maqueta de Calzado
(remuneraciones totales), así que la p. 91 de Calzado no coincide con su maqueta.

FUENTE (tabulado común, no IQY; se lee con motores/lector_emim_xlsx.py)
    `EMIM_dependiente_*.xlsx`: Tabulados interactivos de la EMIM, serie 2018, valores absolutos
    corrientes (cuadro EMIM_NACIONAL_0), variables «Personal dependiente de la razón social»
    (número de personas) y «Remuneraciones pagadas al personal dependiente de la razón social»
    (miles de pesos corrientes), todos los códigos SCIAN, mensual desde enero de 2018, con su
    «Dato» y su «Variación anual». Pasos de descarga: datos/series/comunes/INSTRUCCIONES.md.
    INPC: el índice general del IQY común de S9 (base segunda quincena de julio de 2018, sin
    rebasar), de su copia más reciente: el mismo que usan las páginas 90 y 92.

MÉTODO (celdas del libro de la tutora entre paréntesis)
    Media nominal = remuneraciones (miles de pesos) / personal × 1000: pesos por persona al mes
        (Calc!L4 = (H4/D4)*1000).
    Media real = nominal / (INPC del mes / 100) (Calc!P4 = L4/$C4).
    Variación anual = (real del último mes / real del mismo mes del año anterior − 1) × 100, un
        decimal, mitad hacia arriba (Tablas!K101 = ((G101−G89)/G89)*100; ROUND de Excel, 9.29).
        Se calcula con las medias SIN redondear, como el libro de la tutora.
    Último mes: el último publicado en el tabulado (hoy 2026/09), aunque sea preliminar (tutora,
        23 oct); si una serie no trae ese mes, su cifra queda vacía y no se corre el mes.
    Razón económica: la remuneración media por persona dependiente mide lo que paga la propia
    razón social a quien contrata; deflactada con el INPC mide su poder de compra. Se divide entre
    el personal dependiente, no el total, porque a los no dependientes les paga otra razón social.

QUÉ CÓDIGOS (por rasgo, nunca por el nombre de la industria)
    La industria y sus clases son las de series_mensuales.codigos_industria: con rector, el
    renglón del rector tal como lo publica la EMIM y cada clase del desglose; sin rector, cada
    código por separado (9.42). Si algún día hay que agregar varias unidades, se suman numeradores
    y denominadores, nunca medias. Una clase que la EMIM no publica lleva «No se publica» (B1). La
    EMIM solo cubre 31-33: las demás industrias quedan «Sin datos» con su motivo. «-», «ND» o una
    celda vacía = sin dato: la media queda vacía, nunca 0.

HOJA S6_EMIM_remuneraciones (lo que leen word/series.py y motores/graficas_series.py)
    `Periodo`, `Marca` (vacía: el tabulado no marca cada mes), una columna por código publicado
    («<código> - <descripción>», la media real) y `Unidad`, desde 2018/01. Sin 31-33: el PNG
    s06_emim_remuneraciones.png dibuja la rama y sus clases. Las medias van con diez decimales para
    que la variación se pueda rehacer desde la hoja; la nominal y el INPC de cada mes se rehacen
    con las filas del tabulado que dice Validacion.
"""
from decimal import Decimal
from pathlib import Path

import catalogo_industrias as catalogo
import lector_emim_xlsx as emim
import series_inegi as nucleo
import series_mensuales as sm

AQUI = Path(__file__).resolve().parent
COMUNES = AQUI.parent / "datos" / "series" / "comunes"
INSTRUCCIONES = COMUNES / "INSTRUCCIONES.md"

PATRON_EMIM_DEPENDIENTE = "EMIM_dependiente_*.xlsx"
HOJA_S6 = sm.HOJA_S6
SECCION_S6 = "Remuneraciones EMIM (página 91)"
VARIABLE_PERSONAL = "Personal dependiente de la razón social"
VARIABLE_REMUNERACIONES = "Remuneraciones pagadas al personal dependiente de la razón social"
VARIABLES = (VARIABLE_PERSONAL, VARIABLE_REMUNERACIONES)
MILES = Decimal(1000)                 # las remuneraciones vienen en miles de pesos
CIEN = Decimal(100)
DECIMALES_HOJA = 10
UNIDAD_REAL = "Pesos de 2018 por persona al mes"

R_PERIODO = "Periodo remuneraciones EMIM"
ROTULO_BASE = "Variación anual remuneraciones EMIM"
R_INDUSTRIA = f"{ROTULO_BASE}, industria"
REGLA_MEDIA = ("media real = (remuneraciones pagadas al personal dependiente de la razón social, miles de "
               "pesos / personal dependiente de la razón social × 1000) / (INPC general del mes / 100), INPC "
               "base segunda quincena de julio de 2018; variación = (media real del último mes / la del mismo "
               "mes del año anterior − 1) × 100, con las medias sin redondear, un decimal, mitad hacia arriba")
REGLA_PERIODO_S6 = "último mes publicado en el tabulado de la EMIM, aunque sea preliminar"
MOTIVO_NO_MANUFACTURA = "la EMIM cubre solo la industria manufacturera (31-33); esta industria no está en ella"


def rotulo_clase(codigo):
    return f"{ROTULO_BASE}, clase {codigo}"


def _serie(tabulado, variable, codigo):
    """La serie de una variable y un código del tabulado ({periodo: texto}, fila del libro,
    descripción), o None si el tabulado no la publica."""
    nombre = emim.buscar_indice(tabulado, variable)
    s = tabulado["series"].get((nombre, codigo)) if nombre else None
    if s is None:
        return None
    return {"valores": dict(zip(tabulado["periodos"], s["valores"])), "fila": s["fila"],
            "descripcion": s["descripcion"], "unidad": s["unidad"]}


def medias_reales(personal, remuneraciones, inpc):
    """{periodo: (nominal, real)} con Decimal SIN redondear, y {periodo: motivo} de los meses sin
    media. personal y remuneraciones son {periodo: texto} del tabulado; inpc, {periodo: texto}
    del INPC general. Sin dato («-», «ND», vacío), personal en cero o sin INPC del mes: no hay media
    (nunca 0)."""
    medias, sin_media = {}, {}
    for periodo in personal:
        p, r = sm.a_decimal(personal.get(periodo)), sm.a_decimal(remuneraciones.get(periodo))
        i = sm.a_decimal(inpc.get(periodo))
        if p is None or r is None:
            sin_media[periodo] = "sin dato publicado del personal o de las remuneraciones"
        elif p == 0:
            sin_media[periodo] = "personal igual a cero; no se divide"
        elif i is None or i == 0:
            sin_media[periodo] = "sin INPC del mes para deflactar"
        else:
            nominal = r / p * MILES
            medias[periodo] = (nominal, nominal / (i / CIEN))
    return medias, sin_media


def comparar_variacion_publicada(tabulado, codigo):
    """(comparadas, [(variable, periodo, publicada, calculada)] que no coinciden) de la variación
    anual que publica el INEGI contra la calculada sobre los Dato, al número de decimales que
    publica. Control de que el tabulado se leyó bien; no cambia ninguna cifra."""
    comparadas, distintas = 0, []
    for variable in VARIABLES:
        nombre = emim.buscar_indice(tabulado, variable)
        if nombre is None or (nombre, codigo) not in tabulado["series"]:
            continue
        dato = _serie(tabulado, variable, codigo)["valores"]
        publicadas = emim.variaciones_publicadas(tabulado, nombre, codigo) or {}
        for periodo, texto in publicadas.items():
            publicada = sm.a_decimal(texto)
            anterior = sm.periodo_anterior(periodo)
            a, b = sm.a_decimal(dato.get(periodo)), sm.a_decimal(dato.get(anterior))
            if publicada is None or a is None or b in (None, 0):
                continue
            decimales = -publicada.as_tuple().exponent if publicada.as_tuple().exponent < 0 else 0
            calculada = sm.redondear((a / b - 1) * 100, decimales)
            comparadas += 1
            if Decimal(str(calculada)) != publicada.quantize(Decimal(1).scaleb(-decimales)):
                distintas.append((variable, periodo, str(publicada), str(calculada)))
    return comparadas, distintas


def _fuente_tabulado(tabulado, archivo):
    """La fuente en la forma que pide series_mensuales._fila_validacion."""
    return {"iqy": archivo, "direccion": f"libro {archivo}, hoja {tabulado['hoja']} (tabulado de la EMIM; "
                                          "no se consulta al INEGI)",
            "estado": emim.ESTADO_TABULADO, "descarga": tabulado["descarga"], "copia": None,
            "fecha_datos": tabulado["descarga"][:10] if tabulado["descarga"] else None,
            "notas": list(tabulado["notas"])}


def hoja_s6(tabulado, archivo, inpc, archivo_inpc, industria, clases, motivo_ind):
    """S6 de una industria: (tabla para el Excel o None, oraciones, fila de Validacion, avisos,
    motivo). tabulado = lector_emim_xlsx.leer_tabulado del archivo de dependientes; inpc =
    {periodo: texto} del INPC general, o None si no se encontró."""
    pedidos = ([industria] if industria else []) + list(clases)
    fuente = _fuente_tabulado(tabulado, archivo)
    avisos = []

    def sin_datos(motivo, no_publicados=None):
        oraciones = [sm._oracion(SECCION_S6, R_PERIODO, None, REGLA_PERIODO_S6, f"{HOJA_S6}: {motivo}"),
                     sm._oracion(SECCION_S6, R_INDUSTRIA, None, REGLA_MEDIA, f"{HOJA_S6}: {motivo}")]
        oraciones += [sm._oracion(SECCION_S6, rotulo_clase(c), None, REGLA_MEDIA, f"{HOJA_S6}: {motivo}")
                      for c in clases]
        fila = sm._fila_validacion(HOJA_S6, fuente, None, pedidos, [],
                                   pedidos if no_publicados is None else no_publicados)
        return None, oraciones, fila, avisos, motivo

    faltan = [v for v in VARIABLES if emim.buscar_indice(tabulado, v) is None]
    if faltan:
        return sin_datos(f"el tabulado {archivo} no trae {faltan}; hay que volver a bajarlo (INSTRUCCIONES.md)")
    if inpc is None:
        return sin_datos(f"sin el INPC general para deflactar: falta {archivo_inpc} o su copia CSV", [])

    periodo = tabulado["periodos"][-1]
    publicados, no_publicados, notas = [], [], []
    for codigo in pedidos:
        personal = _serie(tabulado, VARIABLE_PERSONAL, codigo)
        remuneraciones = _serie(tabulado, VARIABLE_REMUNERACIONES, codigo)
        if personal is None or remuneraciones is None:
            no_publicados.append(codigo)
            continue
        medias, sin_media = medias_reales(personal["valores"], remuneraciones["valores"], inpc)
        publicados.append({"codigo": codigo, "descripcion": personal["descripcion"], "medias": medias,
                           "sin_media": sin_media})
        notas.append(f"{codigo}: personal en la fila {personal['fila']} ({personal['unidad']}) y remuneraciones "
                     f"en la fila {remuneraciones['fila']} ({remuneraciones['unidad']}) de la hoja "
                     f"{tabulado['hoja']}")
        if sin_media:
            meses = sorted(sin_media)
            texto = f"{codigo}: {len(meses)} mes(es) sin media (celda vacía, nunca 0): {meses[:12]}"
            notas.append(texto)
            avisos.append(f"{HOJA_S6}: {texto}")
        comparadas, distintas = comparar_variacion_publicada(tabulado, codigo)
        notas.append(f"{codigo}: variación anual publicada por el INEGI igual a la calculada sobre los Dato en "
                     f"{comparadas - len(distintas)} de {comparadas} meses (personal y remuneraciones)")
        if distintas:
            avisos.append(f"{HOJA_S6}: {codigo}: la variación publicada no coincide con la calculada en "
                          f"{len(distintas)} mes(es): {distintas[:5]}; revisar el tabulado")
    if no_publicados:
        avisos.append(f"{HOJA_S6}: la EMIM no publica {no_publicados}; se omiten y van a Validacion")
    if not publicados:
        return sin_datos(f"la EMIM no publica ninguno de los códigos pedidos ({', '.join(pedidos)})", pedidos)

    encabezados = [nucleo.ENCABEZADO_PERIODO, nucleo.ENCABEZADO_MARCA, nucleo.ENCABEZADO_GEO]
    series = []
    for k, x in enumerate(publicados):
        nombre = f"{x['codigo']} {x['descripcion']}".strip()
        encabezado = nucleo.SEPARADOR_RUTA.join(
            tabulado["titulos"] + [f"Cálculo de la etapa 1b: {REGLA_MEDIA}", f"{nombre} ({UNIDAD_REAL}) Mensual"])
        encabezados.append(encabezado)
        series.append({"nombre": nombre, "unidad": UNIDAD_REAL, "frecuencia": "Mensual", "llamadas": [],
                       "encabezado": encabezado, "columna": 3 + k,
                       "vacias": len(x["sin_media"]), "no_disponibles": 0})
    cuantizar = Decimal(1).scaleb(-DECIMALES_HOJA)
    filas = [[p, "", ""] + [f"{x['medias'][p][1].quantize(cuantizar):f}" if p in x["medias"] else ""
                             for x in publicados]
             for p in tabulado["periodos"]]
    tabla = {"encabezados": encabezados, "series": series, "filas": filas, "notas": list(tabulado["notas"]),
             "avisos": []}

    origen_base = (f"{HOJA_S6}: personal y remuneraciones dependientes de la razón social de {archivo}, INPC "
                   f"general de {archivo_inpc}")
    oraciones = [sm._oracion(SECCION_S6, R_PERIODO, sm.periodo_en_texto(periodo, "Mensual"), REGLA_PERIODO_S6,
                             f"{HOJA_S6}: último mes publicado {periodo}; {archivo}")]

    def agregar(rotulo, codigo, motivo_fijo=""):
        if codigo is None:
            oraciones.append(sm._oracion(SECCION_S6, rotulo, None, REGLA_MEDIA, f"{HOJA_S6}: {motivo_fijo}"))
            return
        x = next((x for x in publicados if x["codigo"] == codigo), None)
        if x is None:
            oraciones.append(sm._oracion(SECCION_S6, rotulo, sm.NO_SE_PUBLICA, REGLA_MEDIA,
                                         f"{HOJA_S6}: la EMIM no publica el código {codigo}; no se estima"))
            return
        reales = {p: f"{m[1]:f}" for p, m in x["medias"].items()}
        valor, motivo = sm.variacion_anual(reales, periodo)
        origen = f"{origen_base}; código {codigo}, meses {periodo} y {sm.periodo_anterior(periodo)}"
        if motivo:
            causa = x["sin_media"].get(periodo) or x["sin_media"].get(sm.periodo_anterior(periodo)) or motivo
            origen += f"; {causa} (no se corre el mes)"
        oraciones.append(sm._oracion(SECCION_S6, rotulo, valor, REGLA_MEDIA, origen))

    agregar(R_INDUSTRIA, industria, motivo_ind)
    for c in clases:
        agregar(rotulo_clase(c), c)
    fila = sm._fila_validacion(HOJA_S6, fuente, tabla, pedidos, [x["codigo"] for x in publicados], no_publicados,
                               base=f"pesos de 2018: INPC general base segunda quincena de julio de 2018 ({archivo_inpc})")
    fila["notas"] = list(fila["notas"]) + [f"Método: {REGLA_MEDIA}"] + notas
    return tabla, oraciones, fila, avisos, ""


def _inpc_general(comunes, carpeta_copias):
    """({periodo: texto} del INPC general o None, nombre del archivo, fila de origen) de la copia más
    reciente del IQY común de S9 (la misma que lee S9_INPC)."""
    ruta = sm.ultimo_archivo(sm.PATRON_INPC, comunes)
    if ruta is None:
        return None, sm.PATRON_INPC
    fuente = sm._fuente_precios(ruta, carpeta_copias, True)
    tabla = fuente.get("tabla")
    general = sm.buscar_serie(tabla, nombre=sm.NOMBRE_INPC_GENERAL) if tabla else None
    if general is None:
        return None, ruta.name
    copia = Path(str(fuente.get("copia"))).name
    return sm.valores_por_periodo(tabla, general["columna"]), f"{ruta.name} (copia {copia})"


def series_s6(clave_industria, carpeta_comunes=None, carpeta_copias=None, solo_copias=False):
    """S6 de una industria del catálogo, con la misma forma que series_scnm: industria,
    nombre_editorial, codigo_industria, hojas ({S6_EMIM_remuneraciones: {"tabla", "fuente",
    "motivo"}}), oraciones, validacion, avisos y archivos_faltantes. carpeta_comunes y
    carpeta_copias como en las demás familias; solo_copias no cambia nada aquí (el tabulado es un
    archivo local y el INPC se lee siempre de la copia más reciente de S9)."""
    comunes = Path(carpeta_comunes) if carpeta_comunes else COMUNES
    entrada = catalogo.obtener(clave_industria)
    if entrada is None:
        raise ValueError(f"La industria «{clave_industria}» no está en motores/catalogo_industrias.py")
    industria, clases, motivo_ind = sm.codigos_industria(entrada)
    salida = {"industria": clave_industria, "nombre_editorial": entrada["nombre_editorial"],
              "codigo_industria": industria, "hojas": {}, "oraciones": [], "validacion": [], "avisos": [],
              "archivos_faltantes": []}

    def sin_datos(motivo, fuente=None):
        sin_tabla = {"iqy": PATRON_EMIM_DEPENDIENTE, "notas": []}
        fila = sm._fila_validacion(HOJA_S6, fuente or sin_tabla, None, ([industria] if industria else []) + clases,
                                   [], [])
        salida["hojas"][HOJA_S6] = {"tabla": None, "fuente": fila, "motivo": motivo}
        salida["oraciones"] += ([sm._oracion(SECCION_S6, R_PERIODO, None, REGLA_PERIODO_S6, f"{HOJA_S6}: {motivo}"),
                                 sm._oracion(SECCION_S6, R_INDUSTRIA, None, REGLA_MEDIA, f"{HOJA_S6}: {motivo}")]
                                + [sm._oracion(SECCION_S6, rotulo_clase(c), None, REGLA_MEDIA, f"{HOJA_S6}: {motivo}")
                                   for c in clases])
        salida["validacion"].append(fila)
        return salida

    if not any(c.startswith(("31", "32", "33")) for c in ([industria] if industria else []) + clases):
        return sin_datos(MOTIVO_NO_MANUFACTURA)
    ruta = sm.ultimo_archivo(PATRON_EMIM_DEPENDIENTE, comunes, salida["avisos"])
    if ruta is None:
        motivo = f"falta {PATRON_EMIM_DEPENDIENTE} en {comunes}"
        salida["archivos_faltantes"].append(PATRON_EMIM_DEPENDIENTE)
        salida["avisos"].append(f"{motivo}; cómo se descarga: {INSTRUCCIONES}")
        return sin_datos(motivo)
    tabulado = emim.leer_tabulado(ruta, indices_esperados=VARIABLES)
    salida["avisos"] += [f"{ruta.name}: {a}" for a in tabulado["avisos"]]
    inpc, archivo_inpc = _inpc_general(comunes, carpeta_copias)
    tabla, oraciones, fila, avisos, motivo = hoja_s6(tabulado, ruta.name, inpc, archivo_inpc, industria, clases,
                                                     motivo_ind)
    salida["hojas"][HOJA_S6] = {"tabla": tabla, "fuente": fila, "motivo": motivo}
    salida["oraciones"] += oraciones
    salida["validacion"].append(fila)
    salida["avisos"] += avisos
    return salida
