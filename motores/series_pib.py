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
    S2 contra la economía total (15 dic 2026, solo con el rasgo del catálogo "participacion_en":
        "economía total"): `S2_vab_total_*.iqy`, «Valor agregado bruto» total (734409) y «Total
        sector 23» (734424), los dos a precios corrientes (hoja_participacion_economia).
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
    dígitos) en las manufacturas y a subsector en los servicios. Desde el 15 dic 2026 (sección
    «alcance» de abajo): una industria cuyo código es una clase (Cerveza 312120) o una rama de
    servicios (Lavanderías 8122) usa el nivel publicado que la contiene, completo, con una nota
    (regla C); una sin rector y con varios códigos (9.42) usa la suma de sus unidades publicadas,
    con una nota (regla B). La participación en las manufacturas solo aplica a industrias de
    31-33; Construcción la mide contra la economía total, como su maqueta (rasgo del catálogo
    "participacion_en"); para las demás, S2 queda sin datos con el motivo (9.49).

CÓDIGO NUEVO SIN ORIGEN NO SE DA POR TERMINADO: el origen de cada cifra queda en la fila de
Oraciones (serie, periodos, archivo) y en Validacion; cómo se descarga cada IQY, en
`datos/series/comunes/INSTRUCCIONES.md`.
"""
import re
from decimal import Decimal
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
    decirlo en el motivo; None si no hay ninguna."""
    for largo in range(len(codigo) - 1, 1, -1):
        s = buscar_codigo(tabla, codigo[:largo])
        if s is not None:
            return s["nombre"]
    return None


# ------------------------------------------------------------------- alcance (15 dic 2026)
# NOTAS DE ALCANCE. Criterio de la tutora: «se pone hasta donde llegue; el programa debe entender
# el alcance» (3 dic 2026) y «se usa lo disponible, se pone una nota y el programa sigue y avisa»
# (3 nov 2026, 9.51 b). Decisión de Alejandro del 15 dic 2026 para las series del SCNM, por rasgo
# del catálogo y de la consulta, nunca por el nombre de la industria:
#   B  Industria sin rector, con varias unidades (9.42): se SUMAN sus unidades publicadas, con una
#      nota que dice cuáles. Solo en S1 a S3. Se puede sumar porque el PIB trimestral base 2018 es
#      ADITIVO también a precios de 2018 (comprobado el 15 dic 2026 con las copias de datos/series/
#      comunes/: en los 134 trimestres de 1993 a 2026, «Total sector 31-33» es igual a la suma de
#      sus 21 subsectores y a la de sus 86 ramas, y 311, 312, 313, 314, 315, 325, 336 y 339 a la de
#      sus ramas; la mayor diferencia es de 0.0000000015 millones de pesos, el redondeo de los tres
#      decimales con que publica el INEGI; igual a precios corrientes). La hoja Validacion repite la
#      comprobación con la consulta de cada corrida (comprobar_aditividad).
#   C  El SCNM no publica el nivel de la unidad (una clase, o la rama 8122 en el PIB trimestral,
#      que en los servicios llega a subsector): se usa la rama o el subsector publicado que la
#      contiene, con una nota que dice que la cifra es de esa rama o subsector COMPLETO, que incluye
#      otras actividades. Si las unidades caen en varias ramas, se suman (B).
# Si con esto no se puede (ningún nivel publicado la contiene, o un código contendría a otro y se
# contaría dos veces), la hoja queda sin datos con su motivo y el Word pone [PENDIENTE]. La nota va
# en Oraciones con su rótulo (NOTA_*); el Word la pone bajo la gráfica, como las notas «no aplica».
ROTULO_NOTA_S1 = "Nota de alcance PIB"
ROTULO_NOTA_S2 = "Nota de alcance participación"
REGLA_NOTA = ("qué series publicadas representan a la industria cuando el SCNM no la publica tal cual "
              "(suma de sus unidades o la rama o el subsector completo que la contiene); vacía si no hace falta")
# Encabezado de la columna derivada con la suma de las unidades (S1 y S2). graficas_series.py dibuja
# solo esta columna cuando la hoja la trae.
PREFIJO_SUMA = "Suma de "
NIVELES = {2: ("el sector", "los sectores", "completo", "completos"),
           3: ("el subsector", "los subsectores", "completo", "completos"),
           4: ("la rama", "las ramas", "completa", "completas"),
           5: ("la subrama", "las subramas", "completa", "completas"),
           6: ("la clase", "las clases", "completa", "completas")}


def _nivel(codigos, plural=None):
    """«la rama» / «las ramas» para una lista de códigos del mismo largo; «las unidades» si mezcla
    niveles. plural=None: según cuántos son."""
    plural = len(codigos) > 1 if plural is None else plural
    largos = {len(c) for c in codigos}
    if len(largos) != 1 or next(iter(largos)) not in NIVELES or not all(c.isdigit() for c in codigos):
        return "las unidades" if plural else "la unidad"
    return NIVELES[next(iter(largos))][1 if plural else 0]


def _lista(textos):
    textos = list(textos)
    return textos[0] if len(textos) == 1 else ", ".join(textos[:-1]) + " y " + textos[-1]


def alcance(codigos_catalogo, industria, publicados):
    """Qué códigos PUBLICADOS representan a la industria (reglas B y C de arriba). codigos_catalogo:
    los códigos del catálogo, en su orden; industria: el rector o el único código (o None); publicados:
    los códigos que trae la consulta. Devuelve {"usar": [códigos publicados, en orden y sin repetir],
    "sustituidos": [(código del catálogo, código publicado que lo contiene)], "motivo": ""}; con motivo
    si no se puede."""
    pedidos = [industria] if industria else list(codigos_catalogo)
    salida = {"usar": [], "sustituidos": [], "motivo": ""}
    sin_nivel = []
    for c in pedidos:
        p = c if c in publicados else None
        if p is None and c.isdigit():
            # el nivel publicado más fino que lo contiene, hasta subsector (3 dígitos)
            p = next((c[:k] for k in range(len(c) - 1, 2, -1) if c[:k] in publicados), None)
            if p is not None:
                salida["sustituidos"].append((c, p))
        if p is None:
            sin_nivel.append(c)
        elif p not in salida["usar"]:
            salida["usar"].append(p)
    salida["usar"].sort()
    if sin_nivel:
        salida["motivo"] = (f"la consulta no publica {_nivel(sin_nivel)} {_lista(sin_nivel)} ni una rama o un "
                            "subsector que la contenga")
    elif any(a != b and b.startswith(a) for a in salida["usar"] for b in salida["usar"]):
        salida["motivo"] = (f"los códigos publicados {_lista(salida['usar'])} se contienen entre sí y su suma "
                            "contaría dos veces lo mismo")
    return salida


def nota_alcance(alc, nombres, fuente_texto, sujeto="la cifra es", que="la suma de"):
    """Texto de la nota («Nota: …») para el Word, o "" si la industria se publica tal cual.
    nombres: {código publicado: «3121 Industria de las bebidas»}; fuente_texto: «el PIB
    trimestral», «los puestos de trabajo»…; que: cómo se juntan varias unidades («la suma de»; en
    la remuneración media, el promedio ponderado). Solo describe qué series se usaron; no lleva
    cifras."""
    usar, sustituidos = alc["usar"], alc["sustituidos"]
    if len(usar) == 1 and not sustituidos:
        return ""
    nombrados = [nombres.get(c, c) for c in usar]
    if not sustituidos:
        return f"Nota: {sujeto} {que} {_nivel(usar, True)} {_lista(nombrados)}."
    originales = [c for c, _p in sustituidos]
    texto = f"Nota: el SCNM no publica {_nivel(originales)} {_lista(originales)} en {fuente_texto}; "
    propios = [c for c in usar if c not in {p for _c, p in sustituidos}]
    if len(usar) == 1:
        nivel = _nivel(usar)
        largo = len(usar[0]) if usar[0].isdigit() else 0
        completo = NIVELES.get(largo, ("", "", "completo", ""))[2]
        de = "del " + nivel[3:] if nivel.startswith("el ") else "de " + nivel
        return f"{texto}{sujeto} {de} {completo} {nombrados[0]}, que incluye otras actividades."
    if propios:
        return (f"{texto}{sujeto} {que} {_lista(nombrados)}, con las que contienen a esas unidades "
                "completas, que incluyen otras actividades.")
    completas = NIVELES.get(len(usar[0]), ("", "", "", "completas"))[3] if len({len(c) for c in usar}) == 1 else "completas"
    contienen = "la contienen" if len(originales) == 1 else "las contienen"
    return (f"{texto}{sujeto} {que} {_nivel(usar, True)} {completas} que {contienen}, {_lista(nombrados)}, "
            "que incluyen otras actividades.")


def comprobar_aditividad(tabla):
    """Texto para Validacion: «Total sector 31-33» contra la suma de sus subsectores y de sus ramas
    en todos los periodos con dato, con la mayor diferencia. "" si la consulta no trae el total."""
    series = {}
    for s in tabla["series"]:
        c = sm.codigo_de(con_nombre_scian(s)["nombre"])
        if c:
            series.setdefault(c, s)
    if CODIGO_MANUFACTURAS not in series:
        return ""
    partes = []
    for nombre, largo in (("subsectores", 3), ("ramas", 4)):
        hijos = [c for c in series if c.isdigit() and len(c) == largo and c[:2] in ("31", "32", "33")]
        if not hijos:
            continue
        mayor, n = Decimal(0), 0
        for f in tabla["filas"]:
            total = sm.a_decimal(f[series[CODIGO_MANUFACTURAS]["columna"]])
            valores = [sm.a_decimal(f[series[c]["columna"]]) for c in hijos]
            if total is None or any(v is None for v in valores):
                continue
            n += 1
            mayor = max(mayor, abs(sum(valores, Decimal(0)) - total))
        if n:
            partes.append(f"suma de sus {len(hijos)} {nombre} en {n} periodos: mayor diferencia {mayor:f}")
    if not partes:
        return ""
    return ("Comprobación de aditividad (la suma de unidades solo vale si la consulta es aditiva): "
            f"«Total sector {CODIGO_MANUFACTURAS}» contra la " + "; contra la ".join(partes))


# ------------------------------------------------------------------- S1, PIB de la industria
def hoja_pib(fuente, industria, motivo_ind, archivo, codigos=None):
    """S1: PIB trimestral de la industria a precios de 2018 (página 4). codigos: los del catálogo,
    para las industrias sin rector (regla B) o cuyo código no se publica (regla C)."""
    avisos = list(fuente["avisos"])
    tabla_completa = fuente["tabla"]
    pedidos = [industria] if industria else list(codigos or [])
    reglas = {"Periodo PIB": sm.REGLA_PERIODO, "Variación anual PIB, último trimestre": sm.REGLA_VARIACION,
              "Unidad PIB": sm.REGLA_TEXTO}

    def sin_datos(motivo):
        oraciones = [sm._oracion(SECCION_S1, r, None, regla, f"{HOJA_S1}: {motivo}") for r, regla in reglas.items()]
        fila = sm._fila_validacion(HOJA_S1, fuente, None, pedidos, [], pedidos)
        return None, oraciones, fila, avisos, motivo

    if tabla_completa is None:
        return sin_datos(f"sin datos ({archivo})")
    if industria is None and not codigos:
        return sin_datos(motivo_ind)
    serie = buscar_codigo(tabla_completa, industria) if industria else None
    nota, notas_val = "", []
    if serie is None:
        # Reglas B y C (notas de alcance, arriba): la suma de las unidades o el nivel publicado que
        # la contiene, con su nota.
        publicados = series_publicadas(tabla_completa)
        alc = alcance(codigos or [], industria, publicados)
        if alc["motivo"]:
            motivo = (f"el PIB trimestral del INEGI no publica el código {industria} (llega a rama en las "
                      "manufacturas y a subsector en los servicios) ni un nivel que lo contenga" if industria
                      else f"{alc['motivo']} ({motivo_ind})")
            avisos.append(f"{HOJA_S1}: {motivo}")
            return sin_datos(motivo)
        nombres = {c: s["nombre"] for c, s in publicados.items()}
        nota = nota_alcance(alc, nombres, "el PIB trimestral")
        avisos.append(f"{HOJA_S1}: {nota[len('Nota: '):]}")
        if len(alc["usar"]) > 1:
            return _hoja_pib_suma(fuente, tabla_completa, [publicados[c] for c in alc["usar"]], pedidos,
                                  archivo, nota, avisos)
        serie, industria = publicados[alc["usar"][0]], alc["usar"][0]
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
    if nota:
        oraciones.append(sm._oracion(SECCION_S1, ROTULO_NOTA_S1, nota, REGLA_NOTA, origen))
    fila = sm._fila_validacion(HOJA_S1, fuente, tabla, pedidos, [industria], [], base=serie["unidad"])
    if nota:
        fila["notas"] = list(fila["notas"]) + [nota]
    return tabla, oraciones, fila, avisos, ""


def series_publicadas(tabla):
    """{código SCIAN: serie con su nombre SCIAN} de la consulta (el primero si se repite)."""
    publicados = {}
    for s in tabla["series"]:
        s2 = con_nombre_scian(s)
        c = sm.codigo_de(s2["nombre"])
        if c and c not in publicados:
            publicados[c] = s2
    return publicados


def tabla_con_suma(tabla_completa, componentes, antes=()):
    """Tabla recortada a las series `antes` (S2: el total 31-33, que no se suma) y a las que se
    suman, con la columna derivada «Suma de …» al final (vacía en el periodo en que falte alguna,
    nunca con ceros). Devuelve (tabla, serie de la suma) o (None, motivo) si las series no traen la
    misma unidad (no se suman unidades distintas)."""
    unidades = sorted({s["unidad"] for s in list(antes) + list(componentes)})
    if len(unidades) != 1:
        return None, f"las series que se sumarían traen unidades distintas: {unidades}"
    tabla = desde_el_primer_dato(sm.recortar(tabla_completa, list(antes) + list(componentes)))
    columnas = [s["columna"] for s in tabla["series"][len(antes):]]
    vacias = 0
    for f in tabla["filas"]:
        valores = [sm.a_decimal(f[j]) for j in columnas]
        if any(v is None for v in valores):
            vacias += 1
            f.append("")
        else:
            f.append(f"{sum(valores, Decimal(0)):f}")
    codigos = [sm.codigo_de(s["nombre"]) for s in componentes]
    tabla["encabezados"].append("Cálculo de la etapa 1b: suma de " + _lista([s["nombre"] for s in componentes]))
    suma = {"nombre": f"{PREFIJO_SUMA}{_nivel(codigos, True)} {_lista(codigos)}", "unidad": unidades[0],
            "frecuencia": componentes[0]["frecuencia"], "llamadas": [], "encabezado": tabla["encabezados"][-1],
            "columna": len(tabla["encabezados"]) - 1, "vacias": vacias, "no_disponibles": 0}
    tabla["series"].append(suma)
    return tabla, suma


def _hoja_pib_suma(fuente, tabla_completa, componentes, pedidos, archivo, nota, avisos):
    """S1 de una industria que se representa con varias series publicadas (regla B): su suma."""
    reglas = {"Periodo PIB": sm.REGLA_PERIODO, "Variación anual PIB, último trimestre": sm.REGLA_VARIACION,
              "Unidad PIB": sm.REGLA_TEXTO}
    tabla, suma = tabla_con_suma(tabla_completa, componentes)
    if tabla is None:
        avisos.append(f"{HOJA_S1}: {suma}")
        oraciones = [sm._oracion(SECCION_S1, r, None, regla, f"{HOJA_S1}: {suma}") for r, regla in reglas.items()]
        return None, oraciones, sm._fila_validacion(HOJA_S1, fuente, None, pedidos, [], pedidos), avisos, suma
    periodo, marca = sm.ultimo_periodo(tabla)
    frecuencia = suma["frecuencia"] or "Trimestral"
    valor, motivo = sm.variacion_anual(sm.valores_por_periodo(tabla, suma["columna"]), periodo)
    recibidos = [sm.codigo_de(s["nombre"]) for s in componentes]
    origen = (f"{HOJA_S1}, «{suma['nombre']}» ({suma['unidad']}) = {_lista([s['nombre'] for s in componentes])}, "
              f"periodos {periodo} y {sm.periodo_anterior(periodo)}; {archivo}")
    oraciones = [
        sm._oracion(SECCION_S1, "Periodo PIB", sm.periodo_en_texto(periodo, frecuencia), sm.REGLA_PERIODO,
                    f"{HOJA_S1}: último periodo {periodo} {marca}".strip() + f"; {archivo}"),
        sm._oracion(SECCION_S1, "Variación anual PIB, último trimestre", valor,
                    "variación anual de la suma de las series: " + sm.REGLA_VARIACION,
                    origen if not motivo else f"{origen}; {motivo}"),
        sm._oracion(SECCION_S1, "Unidad PIB", suma["unidad"], sm.REGLA_TEXTO,
                    f"{HOJA_S1}: unidad de las series tal como la publica el INEGI; {archivo}"),
        sm._oracion(SECCION_S1, ROTULO_NOTA_S1, nota, REGLA_NOTA, origen),
    ]
    fila = sm._fila_validacion(HOJA_S1, fuente, tabla, pedidos, recibidos, [], base=suma["unidad"])
    fila["notas"] = list(fila["notas"]) + [nota] + [t for t in [comprobar_aditividad(tabla_completa)] if t]
    return tabla, oraciones, fila, avisos, ""


# ------------------------------------------------------------------- S2, participación
def participacion(valor_industria, valor_total):
    """PIB de la industria / PIB del total × 100, como Decimal, o None si falta un dato o el
    total es cero (no se divide)."""
    a, b = sm.a_decimal(valor_industria), sm.a_decimal(valor_total)
    if a is None or b is None or b == 0:
        return None
    return a / b * 100


def hoja_participacion(fuente, industria, motivo_ind, archivo, codigos=None):
    """S2: PIB a precios corrientes del total 31-33 y de la industria, y la participación de
    la industria en cada trimestre (página 6). codigos: los del catálogo (reglas B y C)."""
    avisos = list(fuente["avisos"])
    tabla_completa = fuente["tabla"]
    pedidos = [CODIGO_MANUFACTURAS] + ([industria] if industria else list(codigos or []))
    reglas = {"Periodo participación": sm.REGLA_PERIODO,
              "Participación en manufacturas, último trimestre": REGLA_PARTICIPACION}

    def sin_datos(motivo, recibidos=(), no_publicados=None):
        oraciones = [sm._oracion(SECCION_S2, r, None, regla, f"{HOJA_S2}: {motivo}") for r, regla in reglas.items()]
        fila = sm._fila_validacion(HOJA_S2, fuente, None, pedidos, list(recibidos),
                                   pedidos if no_publicados is None else no_publicados)
        return None, oraciones, fila, avisos, motivo

    if tabla_completa is None:
        return sin_datos(f"sin datos ({archivo})")
    if industria is None and not codigos:
        return sin_datos(motivo_ind)
    propios = [industria] if industria else list(codigos)
    if not all(c.startswith(("31", "32", "33")) for c in propios):
        return sin_datos(f"la industria ({', '.join(propios)}) no es manufacturera: la participación en el PIB de "
                         "las manufacturas no aplica; contra qué total se mide es una decisión pendiente (9.49)")
    total = buscar_codigo(tabla_completa, CODIGO_MANUFACTURAS)
    serie = buscar_codigo(tabla_completa, industria) if industria else None
    if total is None:
        avisos.append(f"{HOJA_S2}: el IQY no trae el total {CODIGO_MANUFACTURAS}")
        return sin_datos(f"el IQY {archivo} no trae el total {CODIGO_MANUFACTURAS}", no_publicados=[CODIGO_MANUFACTURAS])
    nota = ""
    if serie is None:
        # Reglas B y C (notas de alcance): la suma de las unidades o el nivel publicado que la contiene.
        publicados = series_publicadas(tabla_completa)
        alc = alcance(codigos or [], industria, publicados)
        if alc["motivo"]:
            motivo = (f"el PIB trimestral del INEGI no publica el código {industria} ni un nivel que lo contenga"
                      if industria else f"{alc['motivo']} ({motivo_ind})")
            return sin_datos(motivo, recibidos=[CODIGO_MANUFACTURAS], no_publicados=[industria] if industria else propios)
        nota = nota_alcance(alc, {c: s["nombre"] for c, s in publicados.items()}, "el PIB trimestral")
        avisos.append(f"{HOJA_S2}: {nota[len('Nota: '):]}")
        if len(alc["usar"]) > 1:
            return _hoja_participacion_suma(fuente, tabla_completa, total, [publicados[c] for c in alc["usar"]],
                                            pedidos, archivo, nota, avisos)
        serie, industria = publicados[alc["usar"][0]], alc["usar"][0]

    tabla = desde_el_primer_dato(sm.recortar(tabla_completa, [total, serie]))
    # Columna derivada: la participación de cada trimestre, con cuatro decimales para la
    # gráfica. Va como una serie más de la tabla, con su regla en el nombre del encabezado.
    nombre_part = f"Participación de {industria} en {CODIGO_MANUFACTURAS} (%)"
    columna_participacion(tabla, 4, 3, nombre_part,
                          f"Cálculo de la etapa 1b: {serie['nombre']} / {total['nombre']} × 100, "
                          "ambos a precios corrientes", serie["frecuencia"])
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
    if nota:
        oraciones.append(sm._oracion(SECCION_S2, ROTULO_NOTA_S2, nota, REGLA_NOTA, origen))
    fila = sm._fila_validacion(HOJA_S2, fuente, tabla, pedidos, [CODIGO_MANUFACTURAS, industria], [],
                               base=serie["unidad"])
    if nota:
        fila["notas"] = list(fila["notas"]) + [nota]
    return tabla, oraciones, fila, avisos, ""


def columna_participacion(tabla, j_parte, j_total, nombre, encabezado, frecuencia):
    """Agrega a la tabla la columna derivada de la participación de cada trimestre (parte / total
    × 100, cuatro decimales para la gráfica), como una serie más con su regla en el encabezado."""
    vacias = 0
    for f in tabla["filas"]:
        p = participacion(f[j_parte], f[j_total])
        if p is None:
            vacias += 1
        f.append("" if p is None else f"{sm.redondear(p, DECIMALES_PARTICIPACION):.{DECIMALES_PARTICIPACION}f}")
    tabla["encabezados"].append(encabezado)
    tabla["series"].append({"nombre": nombre, "unidad": "Porcentaje", "frecuencia": frecuencia,
                            "llamadas": [], "encabezado": tabla["encabezados"][-1],
                            "columna": len(tabla["encabezados"]) - 1, "vacias": vacias, "no_disponibles": 0})


def _hoja_participacion_suma(fuente, tabla_completa, total, componentes, pedidos, archivo, nota, avisos):
    """S2 de una industria que se representa con varias series publicadas (regla B): la suma de
    sus series a precios corrientes contra el total 31-33."""
    reglas = {"Periodo participación": sm.REGLA_PERIODO,
              "Participación en manufacturas, último trimestre": REGLA_PARTICIPACION}
    tabla, suma = tabla_con_suma(tabla_completa, componentes, antes=[total])
    if tabla is None:
        avisos.append(f"{HOJA_S2}: {suma}")
        oraciones = [sm._oracion(SECCION_S2, r, None, regla, f"{HOJA_S2}: {suma}") for r, regla in reglas.items()]
        return None, oraciones, sm._fila_validacion(HOJA_S2, fuente, None, pedidos, [], pedidos), avisos, suma
    codigos = [sm.codigo_de(s["nombre"]) for s in componentes]
    j = suma["columna"]
    columna_participacion(tabla, j, 3, f"Participación de la suma de {_lista(codigos)} en {CODIGO_MANUFACTURAS} (%)",
                          f"Cálculo de la etapa 1b: {suma['nombre']} / {total['nombre']} × 100, ambos a precios "
                          "corrientes", suma["frecuencia"])
    periodo, marca = sm.ultimo_periodo(tabla)
    frecuencia = suma["frecuencia"] or "Trimestral"
    ultima = tabla["filas"][-1]
    p = participacion(ultima[j], ultima[3])
    origen = (f"{HOJA_S2}, «{suma['nombre']}» ({_lista([s['nombre'] for s in componentes])}) y «{total['nombre']}» "
              f"({suma['unidad']}), periodo {periodo}; {archivo}")
    if p is None:
        valor, origen = None, f"{origen}; sin dato publicado de los dos en {periodo} (no se corre el periodo)"
    else:
        valor = sm.redondear(p)
    oraciones = [
        sm._oracion(SECCION_S2, "Periodo participación", sm.periodo_en_texto(periodo, frecuencia),
                    sm.REGLA_PERIODO, f"{HOJA_S2}: último periodo {periodo} {marca}".strip() + f"; {archivo}"),
        sm._oracion(SECCION_S2, "Participación en manufacturas, último trimestre", valor,
                    "suma de las series a precios corrientes / total 31-33 a precios corrientes × 100 en el último "
                    "trimestre, un decimal, mitad hacia arriba", origen),
        sm._oracion(SECCION_S2, ROTULO_NOTA_S2, nota, REGLA_NOTA, origen),
    ]
    fila = sm._fila_validacion(HOJA_S2, fuente, tabla, pedidos, [CODIGO_MANUFACTURAS] + codigos, [],
                               base=suma["unidad"])
    fila["notas"] = list(fila["notas"]) + [nota] + [t for t in [comprobar_aditividad(tabla_completa)] if t]
    return tabla, oraciones, fila, avisos, ""


# ------------------------------------------------------------------- S2 contra la economía total
# RASGO DECLARADO EN EL CATÁLOGO (15 dic 2026): "participacion_en": "economía total". La maqueta de
# Construcción (prompts/referencias/maquetas_2026-12-09/revisados/MaquetaConstrucción25.docx, p. 6:
# «En el tercer trimestre de 2025, la Industria de la construcción representó 6.8% del PIB de la
# economía total») mide la participación contra la economía total. Su gráfica se reproduce con
# «Total sector 23» / «Valor agregado bruto» total, los dos a precios corrientes (1T 1993 5.6,
# 2T 1993 5.1, 3T 1994 7.0, 2T 1995 4.5, 2T 2020 5.0 y 4T 2023 7.4, comprobado el 15 dic 2026); contra
# el PIB a precios de mercado daría 5.4, 4.9, 6.7, 4.3, 4.7 y 6.9. Razón económica (tutora, 3 nov
# 2026; CLAUDE.md): valor agregado contra valor agregado, nunca contra el PIB total, que incluye los
# impuestos a los productos netos de subsidios. Los últimos trimestres de la maqueta (3T 2025 6.8)
# son de una publicación anterior; el INEGI los revisó (r1) y hoy da 6.6.
# FUENTE: `S2_vab_total_*.iqy` (Banco de Indicadores, PIB trimestral base 2018, precios corrientes):
# «Valor agregado bruto» (clave 734409) y «Total sector 23» (734424), en una consulta aparte del IQY
# de S2 para que numerador y denominador sean de la misma publicación sin cambiar la copia de las
# demás industrias.
PATRON_VAB_TOTAL = "S2_vab_total_*.iqy"
ECONOMIA_TOTAL = "economía total"
NOMBRE_VAB_TOTAL = "Valor agregado bruto"
R_PARTICIPACION_ECONOMIA = "Participación en la economía total, último trimestre"
REGLA_PARTICIPACION_ECONOMIA = ("PIB a precios corrientes de la industria / valor agregado bruto total a precios "
                                "corrientes × 100 en el último trimestre, un decimal, mitad hacia arriba")


ROTULO_NOTA_TOTAL_S2 = "Nota de total participación"
NOTA_ECONOMIA_TOTAL = ("Nota: la industria no forma parte de las industrias manufactureras; su participación se "
                       "mide contra el valor agregado bruto total de la economía, a precios corrientes.")
REGLA_NOTA_TOTAL = ("industria no manufacturera sin total declarado en el catálogo: se mide contra el valor "
                    "agregado bruto total, como la maqueta de Construcción; vacía si no hace falta")


def hoja_participacion_economia(fuente, industria, motivo_ind, archivo, codigos=None, con_nota=False):
    """S2 contra la economía total: el PIB a precios corrientes de la industria contra el valor
    agregado bruto total, en cada trimestre (página 6 de la maqueta de Construcción). Por rasgo:
    el catálogo lo declara ("participacion_en": "economía total", sin nota, como esa maqueta) o la
    industria no es manufacturera (con_nota=True: NOTA_ECONOMIA_TOTAL, 15 dic 2026). codigos: los
    del catálogo, para la regla C (la rama o el subsector que contiene a la industria, con nota)."""
    avisos = list(fuente["avisos"])
    tabla_completa = fuente["tabla"]
    pedidos = [NOMBRE_VAB_TOTAL] + ([industria] if industria else [])
    reglas = {"Periodo participación": sm.REGLA_PERIODO, R_PARTICIPACION_ECONOMIA: REGLA_PARTICIPACION_ECONOMIA}

    def sin_datos(motivo, recibidos=(), no_publicados=None):
        oraciones = [sm._oracion(SECCION_S2, r, None, regla, f"{HOJA_S2}: {motivo}") for r, regla in reglas.items()]
        fila = sm._fila_validacion(HOJA_S2, fuente, None, pedidos, list(recibidos),
                                   pedidos if no_publicados is None else no_publicados)
        return None, oraciones, fila, avisos, motivo

    if tabla_completa is None:
        return sin_datos(f"sin datos ({archivo})")
    if industria is None:
        return sin_datos(motivo_ind)
    total = next((s for s in tabla_completa["series"] if sm.sin_acentos(s["nombre"]) == sm.sin_acentos(NOMBRE_VAB_TOTAL)),
                 None)
    serie = buscar_codigo(tabla_completa, industria)
    if total is None:
        avisos.append(f"{HOJA_S2}: el IQY {archivo} no trae «{NOMBRE_VAB_TOTAL}»")
        return sin_datos(f"el IQY {archivo} no trae «{NOMBRE_VAB_TOTAL}»", no_publicados=[NOMBRE_VAB_TOTAL])
    nota = ""
    if serie is None:
        # Regla C (notas de alcance): la rama o el subsector publicado que contiene a la industria.
        publicados = series_publicadas(tabla_completa)
        alc = alcance(codigos or [industria], industria, publicados)
        if alc["motivo"] or len(alc["usar"]) > 1:
            avisos.append(f"{HOJA_S2}: el IQY {archivo} no trae el código {industria}")
            return sin_datos(f"el IQY {archivo} no trae el código {industria} ni un nivel que lo contenga; se "
                             "agrega su clave al IQY (INSTRUCCIONES.md)", recibidos=[NOMBRE_VAB_TOTAL],
                             no_publicados=[industria])
        nota = nota_alcance(alc, {c: s["nombre"] for c, s in publicados.items()}, "el PIB trimestral")
        avisos.append(f"{HOJA_S2}: {nota[len('Nota: '):]}")
        serie, industria = publicados[alc["usar"][0]], alc["usar"][0]
    if total["unidad"] != serie["unidad"]:
        return sin_datos(f"«{NOMBRE_VAB_TOTAL}» y {serie['nombre']} no traen la misma unidad")
    tabla = desde_el_primer_dato(sm.recortar(tabla_completa, [total, serie]))
    columna_participacion(tabla, 4, 3, f"Participación de {industria} en el valor agregado bruto total (%)",
                          f"Cálculo de la etapa 1b: {serie['nombre']} / {NOMBRE_VAB_TOTAL} total × 100, ambos a "
                          "precios corrientes", serie["frecuencia"])
    periodo, marca = sm.ultimo_periodo(tabla)
    frecuencia = serie["frecuencia"] or "Trimestral"
    ultima = tabla["filas"][-1]
    p = participacion(ultima[4], ultima[3])
    origen = (f"{HOJA_S2}, series «{serie['nombre']}» y «{NOMBRE_VAB_TOTAL}» ({serie['unidad']}), "
              f"periodo {periodo}; {archivo}")
    if p is None:
        valor, origen = None, f"{origen}; sin dato publicado de los dos en {periodo} (no se corre el periodo)"
    else:
        valor = sm.redondear(p)
    oraciones = [
        sm._oracion(SECCION_S2, "Periodo participación", sm.periodo_en_texto(periodo, frecuencia),
                    sm.REGLA_PERIODO, f"{HOJA_S2}: último periodo {periodo} {marca}".strip() + f"; {archivo}"),
        sm._oracion(SECCION_S2, R_PARTICIPACION_ECONOMIA, valor, REGLA_PARTICIPACION_ECONOMIA, origen),
    ]
    if nota:
        oraciones.append(sm._oracion(SECCION_S2, ROTULO_NOTA_S2, nota, REGLA_NOTA, origen))
    if con_nota:
        oraciones.append(sm._oracion(SECCION_S2, ROTULO_NOTA_TOTAL_S2, NOTA_ECONOMIA_TOTAL, REGLA_NOTA_TOTAL, origen))
        avisos.append(f"{HOJA_S2}: {NOTA_ECONOMIA_TOTAL[len('Nota: '):]}")
    fila = sm._fila_validacion(HOJA_S2, fuente, tabla, pedidos, [NOMBRE_VAB_TOTAL, industria], [],
                               base=f"{serie['unidad']}; contra el valor agregado bruto total (maqueta de Construcción)")
    fila["notas"] = list(fila["notas"]) + [n for n in (nota, NOTA_ECONOMIA_TOTAL if con_nota else "") if n]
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

    codigos = [c["codigo"] for c in entrada["codigos"]]

    def pib(fuente, industria_, motivo_, archivo):
        return hoja_pib(fuente, industria_, motivo_, archivo, codigos)

    def participacion_(fuente, industria_, motivo_, archivo):
        return hoja_participacion(fuente, industria_, motivo_, archivo, codigos)

    # Contra qué total se mide la participación de la p. 6 (15 dic 2026), por rasgo: el catálogo lo
    # declara (la maqueta de la industria, sin nota) o la industria no es manufacturera (con nota).
    propios = [industria] if industria else codigos
    no_manufacturera = bool(propios) and not all(c.startswith(("31", "32", "33")) for c in propios)
    declarada = entrada.get("participacion_en") == ECONOMIA_TOTAL
    if declarada or no_manufacturera:
        def economia(fuente, industria_, motivo_, archivo):
            return hoja_participacion_economia(fuente, industria_, motivo_, archivo, codigos, not declarada)
        s2 = (HOJA_S2, PATRON_VAB_TOTAL, economia)
    else:
        s2 = (HOJA_S2, PATRON_PIB_CORRIENTES, participacion_)
    for hoja, patron, armar in ((HOJA_S1, PATRON_PIB_CONSTANTES, pib), s2):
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
