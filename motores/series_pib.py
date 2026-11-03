# -*- coding: utf-8 -*-
"""
PIB TRIMESTRAL DE LAS SERIES DEL INEGI (S1 y S2), por industria
===============================================================
Reparto del 2 nov 2026 (PLAN_EQUIPO.md 6.3): Alejandro (EQUIPO EXCEL) aceptó que el EQUIPO
WORD (Lázaro) escriba S1 y S2 de la familia SCNM con el mismo molde que
`motores/series_mensuales.py`, en un archivo del EQUIPO EXCEL y con su revisión en el PR.
S3, S7 y S8 siguen siendo de Alejandro. Es una etapa de CÁLCULO: todo lo que el Word
escribe en el texto automático de las páginas 4 y 6 de la maqueta sale de aquí con su regla;
el Word solo lee.

QUÉ HACE
    `series_pib(clave_industria, ...)` recorta los IQY COMUNES del PIB trimestral de
    `datos/series/comunes/` (decisión del 29 oct 2026) a una industria del catálogo
    `motores/catalogo_industrias.py` y devuelve, sin imprimir ni escribir nada, lo mismo que
    `series_mensuales`: una tabla por hoja con la forma del núcleo, las filas de `Oraciones`,
    las de `Validacion`, los avisos y los archivos que faltan.

FUENTES (Banco de Indicadores, IQY sin token; los lee el núcleo `series_inegi.py`)
    S1  `S1_S2_pib_trimestral_nacional_*.iqy`: PIB trimestral base 2018, valores a precios de
        2018 (tema 600917, el del enlace de la tutora), 117 series: total nacional, sector 23
        con sus subsectores, 31-33 con sus 21 subsectores y 86 ramas, y los subsectores de
        servicios 484, 492, 722 y 812. Página 4: "Millones de pesos a precios de 2018".
    S2  `S2_pib_trimestral_corrientes_*.iqy`: las mismas 117 series a precios corrientes
        (tema 600916, "Valores a precios corrientes"; claves 734407 a 734587, las de precios
        de 2018 más 736, comprobado serie por serie el 2 nov 2026). Página 6.
    Los IQY se reconsultan al correr; sin internet se usa la última copia CSV y se avisa.
    Dentro de una misma corrida cada IQY se consulta una sola vez (`_FUENTES`).

POR QUÉ LA PARTICIPACIÓN VA A PRECIOS CORRIENTES (D-5, 2 nov 2026)
    La página 6 de la maqueta VF la grafica de 1.0 % en 1993 a 0.28 % en 2025. A precios
    corrientes se reproduce trimestre por trimestre (1993: 1.01, 1.01, 1.19, 1.09; 2025: 0.26,
    0.27, 0.30, 0.28; 4T 2025 = 0.3 %, el texto de la maqueta). A precios de 2018 no: arranca
    en 0.77 % porque los precios relativos del calzado bajaron frente a los de las
    manufacturas, y la participación a precios constantes mezcla ese cambio de precios con el
    de volumen. Razón económica: la participación mide qué parte del valor que genera la
    industria manufacturera aporta la industria; ese valor se mide a los precios de cada año.
    El PIB de la página 4, en cambio, va a precios de 2018 porque ahí se mide la evolución del
    volumen, sin inflación. Es la lectura "series a precios constantes, participaciones y
    ranking a precios corrientes" de D-5, ahora con la evidencia de la maqueta (regla 1 de la
    delegación de la tutora del 21 oct); el cierre lo confirma Alejandro en el PR.

CÁLCULOS (prompt 07, "Cálculos derivados")
    Variación anual del último trimestre (S1): (valor del último trimestre / valor del mismo
        trimestre del año anterior − 1) × 100, un decimal, mitad hacia arriba; la misma función
        que la familia mensual (`series_mensuales.variacion_anual`). Siempre el ÚLTIMO
        trimestre publicado aunque traiga marca p1 o r1 (tutora, 23 oct); si falta el dato no
        se corre el periodo hacia atrás.
    Participación en las manufacturas (S2): PIB corriente de la industria / PIB corriente del
        total 31-33 × 100 en cada trimestre. En la hoja va con cuatro decimales, porque la
        gráfica de la página 6 traza la línea sin redondear (0.26 a 1.19); en la oración, un
        decimal, mitad hacia arriba, calculado desde los valores publicados y no desde la
        columna ya redondeada.

QUÉ SERIE ES "LA INDUSTRIA"
    El código de la industria es el mismo que usa la familia mensual
    (`series_mensuales.codigos_industria`: el rector del catálogo o el único código). Se busca
    exacto en el IQY: "3162 Fabricación de calzado" o, para los totales, "Total sector 23" y
    "Total subsector 316", que el Banco nombra así. El PIB trimestral llega a rama (4
    dígitos) en las manufacturas y a subsector en los servicios, así que una industria cuyo
    código es una clase (Cerveza 312120) o una rama de servicios (Lavanderías 8122) no tiene
    serie propia: la hoja queda sin datos con el motivo y el nivel publicado que la contiene,
    y no se sustituye por él (usar el nivel superior es una decisión pendiente, 9.49). Sin
    rector y con varios códigos (9.42) tampoco hay serie de la industria. La participación en
    las manufacturas solo aplica a industrias de 31-33; para las demás, S2 queda sin datos
    con el motivo (contra qué total se mide es parte de 9.49).

CÓDIGO NUEVO SIN ORIGEN NO SE DA POR TERMINADO: el origen de cada cifra queda en la fila de
Oraciones (serie, periodos, archivo) y en Validacion; cómo se descarga cada IQY, en
`datos/series/comunes/INSTRUCCIONES.md`.
"""
import re
from pathlib import Path

import series_inegi as nucleo
import series_mensuales as sm
import catalogo_industrias as catalogo

AQUI = Path(__file__).resolve().parent
COMUNES = AQUI.parent / "datos" / "series" / "comunes"
INSTRUCCIONES = COMUNES / "INSTRUCCIONES.md"

# IQY comunes (patrones; el programa toma el más reciente que cumpla cada uno).
PATRON_PIB_CONSTANTES = "S1_S2_pib_trimestral_nacional_*.iqy"
PATRON_PIB_CORRIENTES = "S2_pib_trimestral_corrientes_*.iqy"

# Hojas del Excel de series (prompt 07, "Especificación del Excel de series").
HOJA_S1 = "S1_PIB_trimestral"
HOJA_S2 = "S2_PIB_manufacturas"

CODIGO_MANUFACTURAS = "31-33"
SECCION_S1 = "Producción, PIB (página 4)"
SECCION_S2 = "Producción, participación en manufacturas (página 6)"

REGLA_PARTICIPACION = ("PIB a precios corrientes de la industria / PIB a precios corrientes del total "
                       "31-33 × 100 en el último trimestre, un decimal, mitad hacia arriba")
# Los totales de sector y subsector el Banco los nombra "Total sector 31-33", "Total
# subsector 316"; su código y nombre SCIAN vienen en el tramo anterior de la ruta.
PATRON_TOTAL = re.compile(r"^Total (?:sector|subsector) (\d{2}-\d{2}|\d{2,6})$")
DECIMALES_PARTICIPACION = 4


# ------------------------------------------------------------------- lectura de los IQY
_FUENTES = {}


def _fuente_banco(ruta_iqy, carpeta_copias, solo_copias):
    """Resultado de `nucleo.obtener_serie` o, con solo_copias, el de la última copia CSV
    sin consultar al INEGI (pruebas sin internet). Cada IQY se lee una vez por corrida."""
    llave = (str(ruta_iqy), str(carpeta_copias), solo_copias)
    if llave in _FUENTES:
        return _FUENTES[llave]
    if not solo_copias:
        resultado = nucleo.obtener_serie(ruta_iqy, carpeta_copias)
    else:
        resultado = {"iqy": Path(ruta_iqy).name, "direccion": "copia local (no se consultó al INEGI)",
                     "estado": nucleo.ESTADO_SIN_DATOS, "descarga": None, "copia": None,
                     "fecha_datos": None, "notas": [], "tabla": None, "avisos": [],
                     "archivos_faltantes": []}
        ruta_copia, fecha = nucleo.ultima_copia(ruta_iqy, carpeta_copias)
        if ruta_copia is None:
            resultado["avisos"].append(f"{Path(ruta_iqy).name}: no hay copia CSV; la hoja queda sin datos")
            resultado["archivos_faltantes"].append(f"{Path(ruta_iqy).stem}_AAAA-MM-DD.csv")
        else:
            _d, parametros, _a = nucleo.leer_iqy(ruta_iqy)
            tabla = nucleo.quitar_repetidas(nucleo.leer_copia(ruta_copia),
                                            len(nucleo.claves_distintas(parametros)))
            resultado.update(estado=nucleo.ESTADO_COPIA_ANTERIOR, copia=str(ruta_copia),
                             fecha_datos=fecha, notas=tabla["notas"], tabla=tabla,
                             avisos=[f"{Path(ruta_iqy).name}: se usan los datos del {fecha} (copia "
                                     f"{ruta_copia.name}); no se consultó al INEGI"]
                             + [f"{Path(ruta_iqy).name}: {a}" for a in tabla["avisos"]])
    _FUENTES[llave] = resultado
    return resultado


def con_nombre_scian(serie):
    """La serie con su nombre SCIAN "<código> <nombre>": a los totales ("Total sector 31-33")
    se les pone el tramo anterior de la ruta ("31-33 Industrias manufactureras"), que es
    como los nombra el SCIAN; así el Excel lleva `31-33 - Industrias manufactureras` como las
    demás hojas. El encabezado completo se conserva para Validacion."""
    m = PATRON_TOTAL.match(serie["nombre"].strip())
    if not m:
        return serie
    tramos = [t.strip() for t in serie["encabezado"].split(nucleo.SEPARADOR_RUTA)]
    padre = tramos[-2] if len(tramos) > 1 else ""
    if sm.codigo_de(padre) == m.group(1):
        return dict(serie, nombre=padre)
    return dict(serie, nombre=f"{m.group(1)} {serie['nombre']}")


def buscar_codigo(tabla, codigo):
    """La serie del IQY con ese código SCIAN exacto (ya con su nombre SCIAN), o None."""
    for s in tabla["series"]:
        s2 = con_nombre_scian(s)
        if sm.codigo_de(s2["nombre"]) == codigo:
            return s2
    return None


def desde_el_primer_dato(tabla):
    """La tabla recortada sin los trimestres del principio en que ninguna de sus series trae
    valor: el IQY común empieza en 1980 por el PIB nacional, pero las ramas empiezan en 1993.
    Solo se quitan los del principio; un hueco en medio se conserva para que se vea."""
    filas = tabla["filas"]
    k = next((i for i, f in enumerate(filas) if any(str(v).strip() for v in f[3:])), len(filas))
    tabla["filas"] = filas[k:]
    for s in tabla["series"]:
        s["vacias"] = sum(1 for f in tabla["filas"] if not str(f[s["columna"]]).strip())
    return tabla


def nivel_que_contiene(tabla, codigo):
    """Nombre de la serie publicada más fina que contiene al código (3121 para 312120), para
    decirlo en el motivo; None si no hay ninguna. No se usa en su lugar (9.49)."""
    for largo in range(len(codigo) - 1, 1, -1):
        s = buscar_codigo(tabla, codigo[:largo])
        if s is not None:
            return s["nombre"]
    return None


# ------------------------------------------------------------------- S1, PIB de la industria
def hoja_pib(fuente, industria, motivo_ind, archivo):
    """S1: PIB trimestral de la industria a precios de 2018 (página 4)."""
    avisos = list(fuente["avisos"])
    tabla_completa = fuente["tabla"]
    pedidos = [industria] if industria else []
    reglas = {"Periodo PIB": sm.REGLA_PERIODO, "Variación anual PIB, último trimestre": sm.REGLA_VARIACION,
              "Unidad PIB": sm.REGLA_TEXTO}

    def sin_datos(motivo):
        oraciones = [sm._oracion(SECCION_S1, r, None, regla, f"{HOJA_S1}: {motivo}") for r, regla in reglas.items()]
        fila = sm._fila_validacion(HOJA_S1, fuente, None, pedidos, [], pedidos)
        return None, oraciones, fila, avisos, motivo

    if tabla_completa is None:
        return sin_datos(f"sin datos ({archivo})")
    if industria is None:
        return sin_datos(motivo_ind)
    serie = buscar_codigo(tabla_completa, industria)
    if serie is None:
        contiene = nivel_que_contiene(tabla_completa, industria)
        motivo = (f"el PIB trimestral del INEGI no publica el código {industria} (llega a rama en las "
                  "manufacturas y a subsector en los servicios)"
                  + (f"; el nivel publicado que lo contiene es «{contiene}» y usarlo en su lugar es "
                     "una decisión pendiente (9.49)" if contiene else ""))
        avisos.append(f"{HOJA_S1}: {motivo}")
        return sin_datos(motivo)
    tabla = desde_el_primer_dato(sm.recortar(tabla_completa, [serie]))
    periodo, marca = sm.ultimo_periodo(tabla)
    frecuencia = serie["frecuencia"] or "Trimestral"
    valor, motivo = sm.variacion_anual(sm.valores_por_periodo(tabla, 3), periodo)
    origen = (f"{HOJA_S1}, serie «{serie['nombre']}» ({serie['unidad']}), periodos {periodo} y "
              f"{sm.periodo_anterior(periodo)}; {archivo}")
    oraciones = [
        sm._oracion(SECCION_S1, "Periodo PIB", sm.periodo_en_texto(periodo, frecuencia), sm.REGLA_PERIODO,
                    f"{HOJA_S1}: último periodo {periodo} {marca}".strip() + f"; {archivo}"),
        sm._oracion(SECCION_S1, "Variación anual PIB, último trimestre", valor, sm.REGLA_VARIACION,
                    origen if not motivo else f"{origen}; {motivo}"),
        sm._oracion(SECCION_S1, "Unidad PIB", serie["unidad"], sm.REGLA_TEXTO,
                    f"{HOJA_S1}: unidad de la serie tal como la publica el INEGI; {archivo}"),
    ]
    fila = sm._fila_validacion(HOJA_S1, fuente, tabla, pedidos, [industria], [], base=serie["unidad"])
    return tabla, oraciones, fila, avisos, ""


# ------------------------------------------------------------------- S2, participación
def participacion(valor_industria, valor_total):
    """PIB de la industria / PIB del total × 100, como Decimal, o None si falta un dato o el
    total es cero (no se divide)."""
    a, b = sm.a_decimal(valor_industria), sm.a_decimal(valor_total)
    if a is None or b is None or b == 0:
        return None
    return a / b * 100


def hoja_participacion(fuente, industria, motivo_ind, archivo):
    """S2: PIB a precios corrientes del total 31-33 y de la industria, y la participación de
    la industria en cada trimestre (página 6)."""
    avisos = list(fuente["avisos"])
    tabla_completa = fuente["tabla"]
    pedidos = [CODIGO_MANUFACTURAS] + ([industria] if industria else [])
    reglas = {"Periodo participación": sm.REGLA_PERIODO,
              "Participación en manufacturas, último trimestre": REGLA_PARTICIPACION}

    def sin_datos(motivo, recibidos=(), no_publicados=None):
        oraciones = [sm._oracion(SECCION_S2, r, None, regla, f"{HOJA_S2}: {motivo}") for r, regla in reglas.items()]
        fila = sm._fila_validacion(HOJA_S2, fuente, None, pedidos, list(recibidos),
                                   pedidos if no_publicados is None else no_publicados)
        return None, oraciones, fila, avisos, motivo

    if tabla_completa is None:
        return sin_datos(f"sin datos ({archivo})")
    if industria is None:
        return sin_datos(motivo_ind)
    if not industria.startswith(("31", "32", "33")):
        return sin_datos(f"la industria ({industria}) no es manufacturera: la participación en el PIB de "
                         "las manufacturas no aplica; contra qué total se mide es una decisión pendiente (9.49)")
    total = buscar_codigo(tabla_completa, CODIGO_MANUFACTURAS)
    serie = buscar_codigo(tabla_completa, industria)
    if total is None:
        avisos.append(f"{HOJA_S2}: el IQY no trae el total {CODIGO_MANUFACTURAS}")
        return sin_datos(f"el IQY {archivo} no trae el total {CODIGO_MANUFACTURAS}", no_publicados=[CODIGO_MANUFACTURAS])
    if serie is None:
        contiene = nivel_que_contiene(tabla_completa, industria)
        motivo = (f"el PIB trimestral del INEGI no publica el código {industria}"
                  + (f"; el nivel publicado que lo contiene es «{contiene}» (decisión pendiente, 9.49)"
                     if contiene else ""))
        return sin_datos(motivo, recibidos=[CODIGO_MANUFACTURAS], no_publicados=[industria])

    tabla = desde_el_primer_dato(sm.recortar(tabla_completa, [total, serie]))
    # Columna derivada: la participación de cada trimestre, con cuatro decimales para la
    # gráfica. Va como una serie más de la tabla, con su regla en el nombre del encabezado.
    nombre_part = f"Participación de {industria} en {CODIGO_MANUFACTURAS} (%)"
    vacias = 0
    for f in tabla["filas"]:
        p = participacion(f[4], f[3])
        if p is None:
            vacias += 1
        f.append("" if p is None else f"{sm.redondear(p, DECIMALES_PARTICIPACION):.{DECIMALES_PARTICIPACION}f}")
    tabla["encabezados"].append(f"Cálculo de la etapa 1b: {serie['nombre']} / {total['nombre']} × 100, "
                                "ambos a precios corrientes")
    tabla["series"].append({"nombre": nombre_part, "unidad": "Porcentaje", "frecuencia": serie["frecuencia"],
                            "llamadas": [], "encabezado": tabla["encabezados"][-1], "columna": 5,
                            "vacias": vacias, "no_disponibles": 0})

    periodo, marca = sm.ultimo_periodo(tabla)
    frecuencia = serie["frecuencia"] or "Trimestral"
    ultima = tabla["filas"][-1]
    p = participacion(ultima[4], ultima[3])
    origen = (f"{HOJA_S2}, series «{serie['nombre']}» y «{total['nombre']}» ({serie['unidad']}), "
              f"periodo {periodo}; {archivo}")
    if p is None:
        valor, origen = None, f"{origen}; sin dato publicado de los dos en {periodo} (no se corre el periodo)"
    else:
        valor = sm.redondear(p)
    oraciones = [
        sm._oracion(SECCION_S2, "Periodo participación", sm.periodo_en_texto(periodo, frecuencia),
                    sm.REGLA_PERIODO, f"{HOJA_S2}: último periodo {periodo} {marca}".strip() + f"; {archivo}"),
        sm._oracion(SECCION_S2, "Participación en manufacturas, último trimestre", valor,
                    REGLA_PARTICIPACION, origen),
    ]
    fila = sm._fila_validacion(HOJA_S2, fuente, tabla, pedidos, [CODIGO_MANUFACTURAS, industria], [],
                               base=serie["unidad"])
    return tabla, oraciones, fila, avisos, ""


# ------------------------------------------------------------------- entrada principal
def series_pib(clave_industria, carpeta_comunes=None, carpeta_copias=None, solo_copias=False):
    """S1 y S2 de una industria del catálogo. Devuelve un diccionario con la misma forma que
    `series_mensuales.series_mensuales`:
        industria, nombre_editorial, codigo_industria
        hojas       {nombre de hoja: {"tabla", "fuente", "motivo"}} para S1 y S2
        oraciones   filas de la hoja Oraciones (seccion, rotulo, valor, regla, origen)
        validacion  una fila por hoja con el origen de sus cifras
        avisos      textos en español para la consola
        archivos_faltantes  nombres para consola.tarjeta_insumo
    carpeta_comunes: dónde están los IQY comunes (por omisión datos/series/comunes/);
    carpeta_copias: dónde guardar y buscar las copias CSV (por omisión, junto al IQY);
    solo_copias=True no consulta al INEGI (pruebas sin internet)."""
    comunes = Path(carpeta_comunes) if carpeta_comunes else COMUNES
    entrada = catalogo.obtener(clave_industria)
    if entrada is None:
        raise ValueError(f"La industria «{clave_industria}» no está en motores/catalogo_industrias.py")
    industria, _clases, motivo_ind = sm.codigos_industria(entrada)
    salida = {"industria": clave_industria, "nombre_editorial": entrada["nombre_editorial"],
              "codigo_industria": industria, "hojas": {}, "oraciones": [], "validacion": [],
              "avisos": [], "archivos_faltantes": []}
    if motivo_ind:
        salida["avisos"].append(f"{clave_industria}: {motivo_ind}")

    for hoja, patron, armar in ((HOJA_S1, PATRON_PIB_CONSTANTES, hoja_pib),
                                (HOJA_S2, PATRON_PIB_CORRIENTES, hoja_participacion)):
        ruta = sm.ultimo_archivo(patron, comunes, salida["avisos"])
        if ruta is None:
            # Sin el IQY no hay nada que leer: la hoja y sus oraciones quedan vacías con el
            # motivo, y el nombre va a archivos_faltantes para la tarjeta de instrucciones.
            motivo = f"falta {patron} en {comunes}"
            salida["archivos_faltantes"].append(patron)
            salida["avisos"].append(f"{motivo}; cómo se descarga: {INSTRUCCIONES}")
            fuente = {"iqy": patron, "avisos": [], "tabla": None, "notas": []}
            _t, oraciones, fila, _a, _m = armar(fuente, industria, motivo_ind, patron)
            for o in oraciones:
                o["origen"] = f"{hoja}: {motivo}"
            salida["hojas"][hoja] = {"tabla": None, "fuente": fila, "motivo": motivo}
            salida["oraciones"].extend(oraciones)
            salida["validacion"].append(fila)
            continue
        fuente = _fuente_banco(ruta, carpeta_copias, solo_copias)
        for nombre in fuente.get("archivos_faltantes", []):
            if nombre not in salida["archivos_faltantes"]:
                salida["archivos_faltantes"].append(nombre)
        tabla, oraciones, fila, avisos, motivo = armar(fuente, industria, motivo_ind, ruta.name)
        salida["hojas"][hoja] = {"tabla": tabla, "fuente": fila, "motivo": motivo}
        salida["oraciones"].extend(oraciones)
        salida["validacion"].append(fila)
        salida["avisos"].extend(avisos)
    return salida
