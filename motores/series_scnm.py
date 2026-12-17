# -*- coding: utf-8 -*-
"""
FAMILIA SCNM DE LAS SERIES DEL INEGI: S3 RANKING DE LAS RAMAS, S7 PUESTOS DE TRABAJO Y S8
REMUNERACIÓN MEDIA ANUAL (EQUIPO EXCEL)
==========================================================================================
Plan: PLAN_EQUIPO.md 6.3 (familia SCNM; S3, S7 y S8 son de Alejandro). Contrato: prompts/
07_Series_INEGI.md («Series por indicador», «Cálculos derivados» y «Especificación del Excel
de series»). Es una etapa de CÁLCULO: todo lo que el Word escribe en el texto automático de las
páginas 7, 75 y 90 de la maqueta sale de aquí con su regla y su origen; el Word solo lee.

Rehecho el 30 nov 2026 desde `main` con la lógica de `clasificar_columnas`, `_padre` y
`ranking_ramas` de la rama local `borrador/s-b-scnm` (commit 9fc40a2, 26 oct), con sus
comprobaciones. Los S1 y S2 de esa rama no se usan: los hace motores/series_pib.py. S7 y S8
se agregaron el 9 dic 2026 (sección «S7 Y S8» al final de este archivo).

QUÉ HACE
    `series_scnm(clave_industria, ...)` lee el IQY COMÚN del valor agregado anual por rama de
    `datos/series/comunes/` y devuelve, sin imprimir ni escribir nada, lo mismo que
    `series_pib.series_pib`: la hoja S3_Ranking_ramas, las filas de `Oraciones`, la de
    `Validacion`, los avisos y los archivos que faltan.
    `series_puestos_remuneraciones(clave_industria, ...)` hace lo mismo para S7_Puestos y
    S8_Remuneraciones_anuales (páginas 75 y 90).

FUENTE (Banco de Indicadores, IQY sin token; lo lee el núcleo `series_inegi.py`)
    `S3_vab_anual_ramas_*.iqy`: Cuentas de bienes y servicios, base 2018, a precios
    corrientes, valor agregado bruto en valores básicos por rama de actividad, 31-33 completo:
    el total, los 21 subsectores y las 86 ramas (claves 780967 a 781074; 108 series). Es la
    misma consulta para todas las industrias manufactureras: solo cambia la rama que se
    resalta. La página 7 de la maqueta es FIJA en 2024 y el IQY pide solo ese año (aamax
    editado a mano; prompt 07, bitácora del 25 oct 2026).

REGLA DEL RANKING (prompt 07, «Ranking de ramas»)
    Participación = valor agregado de la rama / valor agregado del total 31-33 publicado × 100,
    un decimal, mitad hacia arriba (el ROUND de Excel). Solo ramas, sin los totales de
    subsector; de mayor a menor monto y, si empatan, por código. Lugar de la industria = su
    posición; número de ramas = las que trae la consulta (86).
    Razón económica (tutora, 3 nov 2026; CLAUDE.md, «Participaciones y pesos»): las
    participaciones van a precios corrientes y valor agregado contra valor agregado. El valor
    agregado en valores básicos excluye los impuestos a los productos netos de subsidios, así
    que es comparable entre ramas. Con esta regla Calzado da 0.3 % y el lugar 59 de 86 en
    2024, igual que la maqueta VF (p. 7).

COMPROBACIONES (si alguna falla, no se calcula: una rama de menos cambia el lugar)
    Las columnas se reconocen por la forma de su nombre (el núcleo no devuelve la clave):
    «Total sector 31-33», «Total subsector 316», «3162 Fabricación de calzado». Se exige: un
    solo total; ningún subsector ni rama repetidos; al menos una rama; la misma unidad en
    todas; cada rama con el total de su subsector y colgada de él en la ruta del Banco;
    ninguna rama ni subsector sin dato en el año; cada subsector igual a la suma de sus ramas
    y el total igual a la suma de todas (tolerancia: media milésima por monto sumado más la
    del publicado, porque el INEGI publica tres decimales).

QUÉ RAMA ES LA INDUSTRIA (por rasgo, nunca por el nombre de la industria)
    El código de la industria es el de la familia mensual (`series_mensuales.
    codigos_industria`: el rector del catálogo o el único código). La hoja queda «Sin datos»
    con su motivo, y el Word pone su [PENDIENTE], cuando:
      - la industria tiene varias unidades sin código rector (pendiente 9.42);
      - no es manufacturera (el ranking es entre las ramas de 31-33);
      - su código no es una rama: una clase o subrama (Cerveza 312120) o un subsector. Se
        dice cuál rama la contiene, pero no se usa en su lugar (decisión pendiente, 9.49);
      - la rama no está entre las que trae la consulta.

CIFRA DERIVADA Y PIE DE LA HOJA (8 dic 2026)
    «Resto de las ramas» = suma de los montos de las ramas que siguen a la industria / total ×
    100, un decimal (`resto_de_las_ramas`). Va en el pie de la hoja S3, bajo las 86 ramas y un
    renglón vacío, con el total de las manufacturas (100.0), cuyo nombre sale de la ruta del
    Banco. Es lo que muestra la tabla de la p. 7 de la VF: el total, los lugares 1 al de la
    industria y «Resto de las ramas» (pregunta S-C, resuelta por la VF). El PNG s03_ranking.png
    lo dibuja motores/graficas_series.py leyendo esta hoja; aquí no se dibuja nada.
"""
import re
from decimal import Decimal
from pathlib import Path

import catalogo_industrias as catalogo
import series_inegi as nucleo
import series_mensuales as sm
import series_pib as sp

AQUI = Path(__file__).resolve().parent
COMUNES = AQUI.parent / "datos" / "series" / "comunes"
INSTRUCCIONES = COMUNES / "INSTRUCCIONES.md"

PATRON_S3 = "S3_vab_anual_ramas_*.iqy"
HOJA_S3 = "S3_Ranking_ramas"
SECCION_S3 = "Producción, ranking de las ramas manufactureras (página 7)"
TOTAL_MANUFACTURAS = "31-33"

R_ANIO = "Año del ranking"
R_PARTICIPACION = "Participación en manufacturas, año del ranking"
R_LUGAR = "Lugar en el ranking"
R_RAMAS = "Número de ramas"
ROTULO_NOTA_S3 = "Nota de alcance ranking"
# Ranking por subsectores (15 dic 2026, maqueta de Textil, p. 7): rótulo que dice entre qué unidades
# se ordena; solo se escribe cuando no son las ramas, para que el Word use el texto de esa maqueta.
R_NIVEL = "Unidades del ranking"
NIVEL_SUBSECTORES = "subsectores"
ENCABEZADOS_RANKING_SUBSECTORES = ("Lugar", "Código", "Subsector", "PIB {anio} ({unidad})", "Participación %",
                                   "Industria")
REGLA_ANIO = ("año del último periodo con dato del total 31-33 en el IQY, con su marca (la página 7 "
              "es FIJA en 2024: el IQY pide solo ese año)")
REGLA_PARTICIPACION = ("valor agregado bruto de la rama / valor agregado bruto del total 31-33 × 100, "
                       "ambos a precios corrientes, un decimal, mitad hacia arriba")
REGLA_LUGAR = ("posición de la rama de la industria entre las ramas manufactureras ordenadas de mayor a "
               "menor valor agregado (empates por código), sin los totales de subsector")
REGLA_RAMAS = "número de ramas manufactureras que trae la consulta (sin el total ni los subsectores)"

# Cómo nombra el Banco cada columna de la consulta (comprobado el 26 oct 2026 en las 108
# series: 86 ramas, 21 subsectores y el total, sin excepciones).
# "3162 Fabricación de calzado". El Banco nombra una rama con guion: «3327 - Maquinado de piezas
# y fabricación de tornillos»; el guion separa código y nombre, no es parte del nombre (sin
# quitarlo, la tabla de la p. 7 decía «3327 - - Maquinado…»; comprobado el 8 dic 2026).
PATRON_RAMA = re.compile(r"^(\d{4})\s+(?:-\s+)?(.+)$")
PATRON_SUBSECTOR = re.compile(r"^Total subsector (\d{3})$")           # "Total subsector 316"
PATRON_TOTAL = re.compile(rf"^Total sector {TOTAL_MANUFACTURAS}$")    # "Total sector 31-33"
# El INEGI publica los montos con tres decimales (millones de pesos): cada monto sumado y el
# publicado contra el que se compara pueden traer media milésima de redondeo.
TOLERANCIA_POR_MONTO = Decimal("0.0005")
# Cada participación redondeada a un decimal se aleja a lo más 0.05 de la exacta: con 86
# ramas, que la suma de las redondeadas no dé 100.0 es normal; pasar de n × 0.05 sería error.
MEDIO_DECIMAL = Decimal("0.05")

ENCABEZADOS_RANKING = ("Lugar", "Código", "Rama", "PIB {anio} ({unidad})", "Participación %", "Industria")
# Pie de la hoja S3 (decisión de Alejandro del 8 dic 2026), lo que la tabla de la p. 7 de la VF
# pone además de los lugares: el total de las manufacturas (100.0) arriba y «Resto de las ramas»
# al final. Van bajo las 86 ramas, separados por un renglón vacío; las 86 se conservan completas
# para la auditoría. graficas_series.py los reconoce por estos textos.
RESTO = "Resto de las ramas"
MARCA_INDUSTRIA = "Sí"


# ------------------------------------------------------------------- columnas de la consulta
def clasificar_columnas(series):
    """Separa las series por la forma de su nombre, sin el catálogo: el total («Total sector
    31-33»), los subsectores («Total subsector 316», por código) y las ramas («3162
    Fabricación de calzado», con su código y su concepto). Lo que no tiene ninguna de las tres
    formas queda en `otras` para avisarlo. Devuelve (total, subsectores, ramas, otras); total y
    cada subsector son listas para detectar si llegan repetidos."""
    total, subsectores, ramas, otras = [], {}, [], []
    for s in series:
        nombre = s["nombre"].strip()
        m_sub = PATRON_SUBSECTOR.match(nombre)
        m_rama = PATRON_RAMA.match(nombre)
        if PATRON_TOTAL.match(nombre):
            total.append(s)
        elif m_sub:
            subsectores.setdefault(m_sub.group(1), []).append(s)
        elif m_rama:
            ramas.append(dict(s, codigo=m_rama.group(1), concepto=m_rama.group(2)))
        else:
            otras.append(s)
    return total, subsectores, ramas, otras


def _padre(serie):
    """El tramo de la ruta del Banco justo arriba de la serie («316 Curtido y acabado de
    cuero…» para 3162); texto vacío si la ruta no tiene más de un tramo."""
    tramos = serie["encabezado"].split(nucleo.SEPARADOR_RUTA)
    return tramos[-2].strip() if len(tramos) > 1 else ""


def ranking_ramas(fuente):
    """Ranking de todas las ramas de la consulta, con sus comprobaciones. `fuente` es lo que
    devuelve el núcleo (o `series_pib._fuente_banco`), con su tabla. Devuelve un diccionario:
    periodo y marca, ranking (lugar, codigo, rama, monto y participacion como Decimal,
    participacion_1d como float), total (monto, nombre, unidad), comprobaciones, problemas
    (si no están vacíos, no hay ranking) y avisos."""
    salida = {"periodo": None, "marca": None, "ranking": [], "total": None,
              "comprobaciones": [], "problemas": [], "avisos": []}
    tabla = fuente.get("tabla")
    iqy = fuente.get("iqy")
    problemas, avisos = salida["problemas"], salida["avisos"]
    if tabla is None:
        problemas.append(f"{iqy}: sin datos")
        return salida
    series = tabla["series"]
    total, subsectores, ramas, otras = clasificar_columnas(series)
    if otras:
        avisos.append(f"{iqy}: {len(otras)} serie(s) no son rama, subsector ni el total "
                      f"{TOTAL_MANUFACTURAS} y no se usan: {[s['nombre'] for s in otras]}")
    if len(total) != 1:
        problemas.append(f"se esperaba una serie «Total sector {TOTAL_MANUFACTURAS}» y llegaron {len(total)}")
    sub_repetidos = sorted(c for c, lista in subsectores.items() if len(lista) > 1)
    if sub_repetidos:
        problemas.append(f"subsectores repetidos: {sub_repetidos}")
    codigos = [r["codigo"] for r in ramas]
    ramas_repetidas = sorted({c for c in codigos if codigos.count(c) > 1})
    if ramas_repetidas:
        problemas.append(f"ramas repetidas: {ramas_repetidas}")
    if not ramas:
        problemas.append("no llegó ninguna rama")
    unidades = sorted({s["unidad"] for s in series if s not in otras})
    if len(unidades) != 1:
        problemas.append(f"las series no traen la misma unidad: {unidades}")
    sin_subsector = [r["nombre"] for r in ramas if r["codigo"][:3] not in subsectores]
    if sin_subsector:
        problemas.append(f"ramas sin el total de su subsector: {sin_subsector}")
    fuera_de_ruta = [r["nombre"] for r in ramas if not _padre(r).startswith(r["codigo"][:3] + " ")]
    if fuera_de_ruta:
        problemas.append(f"ramas que en la ruta del Banco no cuelgan de su subsector: {fuera_de_ruta}")
    if problemas:
        return salida

    # Periodo: el último con dato en el total, con su marca. Un total de 0 no sirve de
    # denominador y se trata como sin dato.
    total = total[0]
    con_total = [f for f in tabla["filas"] if sm.a_decimal(f[total["columna"]]) not in (None, 0)]
    if not con_total:
        problemas.append(f"el total {TOTAL_MANUFACTURAS} no tiene ningún periodo con dato")
        return salida
    fila = con_total[-1]
    salida.update(periodo=fila[0], marca=fila[1], fila=fila)

    def monto(serie):
        return sm.a_decimal(fila[serie["columna"]])

    sin_dato = ([r["nombre"] for r in ramas if monto(r) is None]
                + [lista[0]["nombre"] for lista in subsectores.values() if monto(lista[0]) is None])
    if sin_dato:
        problemas.append(f"en {fila[0]} no tienen dato (vacío o ND): {sin_dato}; el lugar de la "
                         "industria dependería de las ramas que faltan")
        return salida
    valor_total = monto(total)
    salida["total"] = {"monto": valor_total, "nombre": total["nombre"], "unidad": unidades[0],
                       "encabezado": total["encabezado"]}

    comprobaciones = salida["comprobaciones"]

    def comprobar(descripcion, publicado, sumandos):
        suma = sum(sumandos, Decimal(0))
        tolerancia = TOLERANCIA_POR_MONTO * (len(sumandos) + 1)
        comprobaciones.append({"comprobacion": descripcion, "publicado": publicado, "suma": suma,
                               "diferencia": suma - publicado, "tolerancia": tolerancia,
                               "cuadra": abs(suma - publicado) <= tolerancia})

    comprobar(f"Suma de las {len(ramas)} ramas contra «{total['nombre']}»", valor_total,
              [monto(r) for r in ramas])
    for c in sorted(subsectores):
        comprobar(f"Ramas {c} contra «{subsectores[c][0]['nombre']}»", monto(subsectores[c][0]),
                  [monto(r) for r in ramas if r["codigo"][:3] == c])
    no_cuadran = [x["comprobacion"] for x in comprobaciones if not x["cuadra"]]
    if no_cuadran:
        problemas.append(f"los montos no cuadran en {no_cuadran}")
        return salida

    orden = sorted(ramas, key=lambda r: (-monto(r), r["codigo"]))
    empates = [f"{a['codigo']} y {b['codigo']}" for a, b in zip(orden, orden[1:]) if monto(a) == monto(b)]
    if empates:
        avisos.append(f"{HOJA_S3}: ramas con el mismo monto, ordenadas por código: {empates}")
    for lugar, r in enumerate(orden, 1):
        participacion = monto(r) / valor_total * 100
        salida["ranking"].append({"lugar": lugar, "codigo": r["codigo"], "rama": r["concepto"],
                                  "monto": monto(r), "participacion": participacion,
                                  "participacion_1d": sm.redondear(participacion)})
    suma_1d = sum((Decimal(str(x["participacion_1d"])) for x in salida["ranking"]), Decimal(0))
    maximo = MEDIO_DECIMAL * len(salida["ranking"])
    comprobaciones.append({"comprobacion": "Suma de las participaciones redondeadas a un decimal",
                           "publicado": Decimal(100), "suma": suma_1d, "diferencia": suma_1d - 100,
                           "tolerancia": maximo, "cuadra": abs(suma_1d - 100) <= maximo})
    if not comprobaciones[-1]["cuadra"]:
        problemas.append(f"las participaciones redondeadas de las {len(orden)} ramas suman {suma_1d}, más "
                         f"lejos de 100.0 de lo que permite el redondeo ({len(orden)} × {MEDIO_DECIMAL})")
    return salida


def resto_de_las_ramas(ranking, lugar, valor_total):
    """CIFRA DERIVADA para la tabla de la página 7: suma de los MONTOS de las ramas que siguen
    a la industria / total × 100, un decimal; no es 100 menos los porcentajes ya redondeados
    (Calzado 2024: 4.3 %, como la maqueta; la resta daría 4.4). None si la industria es la
    última. Se usa cuando se decida la tabla (pregunta S-C)."""
    siguientes = ranking[lugar:]
    if not siguientes:
        return None
    monto = sum((x["monto"] for x in siguientes), Decimal(0))
    return {"monto": monto, "participacion_1d": sm.redondear(monto / valor_total * 100),
            "numero_ramas": len(siguientes)}


# ------------------------------------------------------------------- qué rama es la industria
def nivel_de(codigo):
    """Nivel SCIAN por la forma del código."""
    if re.fullmatch(r"\d{2}(?:-\d{2})?", codigo):
        return "sector"
    return {3: "subsector", 4: "rama", 5: "subrama", 6: "clase"}.get(len(codigo))


def motivo_no_aplica(industria, motivo_ind):
    """Motivo por el que el ranking de ramas no aplica a la industria, o "" si aplica. Por
    rasgo del código (nivel y sector), nunca por el nombre de la industria."""
    if industria is None:
        return motivo_ind
    if not industria.startswith(("31", "32", "33")) or nivel_de(industria) == "sector":
        return (f"no aplica: el ranking es entre las ramas de las industrias manufactureras "
                f"({TOTAL_MANUFACTURAS}) y la industria ({industria}) no es una de ellas")
    nivel = nivel_de(industria)
    if nivel in ("clase", "subrama"):
        return (f"no aplica: el ranking es por rama y la industria es la {nivel} {industria}; la rama "
                f"que la contiene es {industria[:4]} y usarla en su lugar es una decisión pendiente (9.49)")
    if nivel != "rama":
        return (f"no aplica: el ranking es por rama y la industria es el {nivel} {industria}; si se "
                "ubica por sus ramas o por el subsector es una decisión pendiente (9.49)")
    return ""


# ------------------------------------------------------------------- hoja S3
def _oraciones(valores, origen):
    reglas = ((R_ANIO, REGLA_ANIO), (R_PARTICIPACION, REGLA_PARTICIPACION),
              (R_LUGAR, REGLA_LUGAR), (R_RAMAS, REGLA_RAMAS))
    return [sm._oracion(SECCION_S3, r, valores.get(r), regla, origen) for r, regla in reglas]


def hoja_ranking(fuente, industria, motivo_ind, archivo, codigos=None, nombre="", pendiente=""):
    """S3: tabla del ranking de las ramas y las cuatro cifras de la página 7. Devuelve
    (tabla para el Excel o None, oraciones, fila de Validacion, avisos, motivo). codigos: los
    del catálogo, para las industrias que no son una rama (notas de alcance, 15 dic 2026: la
    rama publicada que contiene a sus unidades, con nota; si son varias ramas, la suma no tiene
    un lugar entre las ramas y la hoja queda sin datos con ese motivo). Una industria sin rector
    hecha de subsectores manufactureros se ubica entre los subsectores, como la maqueta de Textil
    (`_ranking_subsectores`; nombre: el nombre editorial, para su renglón). pendiente: el campo
    "ranking_pendiente" del catálogo (la maqueta de la industria arma la página de otra forma que
    no se reproduce con los datos publicados): la hoja queda sin datos con ese motivo."""
    avisos = list(fuente.get("avisos", []))
    pedidos = [TOTAL_MANUFACTURAS] + ([industria] if industria else list(codigos or []))

    def sin_datos(motivo, tabla_val=None, recibidos=(), no_publicados=None):
        fila = sm._fila_validacion(HOJA_S3, fuente, tabla_val, pedidos, list(recibidos),
                                   pedidos if no_publicados is None else no_publicados)
        return None, _oraciones({}, f"{HOJA_S3}: {motivo}"), fila, avisos, motivo

    if pendiente:
        return sin_datos(pendiente)
    motivo = motivo_no_aplica(industria, motivo_ind)
    # Notas de alcance (series_pib.py, reglas B y C): una clase o subrama, o varias unidades sin
    # rector de las manufacturas, se ubican por la rama publicada que las contiene. Lo demás (no
    # manufacturera) sigue con su motivo.
    propios = [industria] if industria else list(codigos or [])
    manufactureras = bool(propios) and all(c.startswith(("31", "32", "33")) and c.isdigit() for c in propios)
    if industria is None and manufactureras and all(len(c) == 3 for c in propios):
        return _ranking_subsectores(fuente, propios, archivo, nombre, pedidos, avisos, sin_datos)
    if industria is None and manufactureras and any(len(c) < 4 for c in propios):
        return sin_datos(f"la industria se forma con {sp._nivel(propios)} {sp._lista(propios)}, que agrupan "
                         "varias ramas; el ranking ordena las ramas una por una y su suma no tiene un lugar "
                         "entre ellas")
    por_rama = manufactureras and (industria is None or nivel_de(industria) in ("clase", "subrama"))
    if motivo and not por_rama:
        return sin_datos(motivo)
    r = ranking_ramas(fuente)
    avisos += r["avisos"]
    if r["problemas"]:
        motivo = f"{archivo}: el ranking no se calcula: {'; '.join(r['problemas'])}"
        avisos.append(f"{HOJA_S3}: {motivo}")
        return sin_datos(motivo)
    tabla_val = {"series": fuente["tabla"]["series"], "filas": [r["fila"]]}
    nota_alc = ""
    if por_rama:
        ramas = {x["codigo"]: f"{x['codigo']} {x['rama']}" for x in r["ranking"]}
        alc = sp.alcance(codigos or [], industria, ramas)
        if alc["motivo"]:
            motivo = f"{alc['motivo']} entre las {len(r['ranking'])} ramas de {archivo}"
            avisos.append(f"{HOJA_S3}: {motivo}")
            return sin_datos(motivo, tabla_val, [TOTAL_MANUFACTURAS], propios)
        if len(alc["usar"]) > 1:
            motivo = (f"la industria se representa con {len(alc['usar'])} ramas ({sp._lista(alc['usar'])}); el "
                      "ranking ordena las ramas una por una y su suma no tiene un lugar entre ellas")
            avisos.append(f"{HOJA_S3}: {motivo}")
            return sin_datos(motivo, tabla_val, [TOTAL_MANUFACTURAS], propios)
        industria = alc["usar"][0]
        nota_alc = sp.nota_alcance(alc, ramas, "el valor agregado por rama", "la cifra y el lugar son")
        avisos.append(f"{HOJA_S3}: {nota_alc[len('Nota: '):]}")
    ind = next((x for x in r["ranking"] if x["codigo"] == industria), None)
    if ind is None:
        motivo = f"la rama {industria} no está entre las {len(r['ranking'])} ramas de {archivo}"
        avisos.append(f"{HOJA_S3}: {motivo}")
        return sin_datos(motivo, tabla_val, [TOTAL_MANUFACTURAS], [industria])

    periodo, marca, total = r["periodo"], r["marca"], r["total"]
    anio = sm.periodo_en_texto(periodo, "Anual")
    unidad = total["unidad"]
    nota = (f"Valor agregado bruto en valores básicos, a precios corrientes, {anio}"
            f"{' ' + marca if marca else ''}; participación = monto de la rama / "
            f"«{total['nombre']}» ({float(total['monto']):,.3f}) × 100, un decimal.")
    # Pie. El nombre del total sale de la ruta del Banco («31-33 Industrias manufactureras >
    # Total sector 31-33»), no se escribe a mano.
    nombre_total = sp.con_nombre_scian({"nombre": total["nombre"], "encabezado": total["encabezado"]})["nombre"]
    m_total = re.match(rf"^{re.escape(TOTAL_MANUFACTURAS)}\s+(.+)$", nombre_total)
    pie = [["", TOTAL_MANUFACTURAS, m_total.group(1) if m_total else total["nombre"], float(total["monto"]),
            100.0, ""]]
    resto = resto_de_las_ramas(r["ranking"], ind["lugar"], total["monto"])
    if resto is not None:
        pie.append(["", "", RESTO, float(resto["monto"]), resto["participacion_1d"], ""])
        nota += (f" Pie: «{RESTO}» = suma de los montos de las {resto['numero_ramas']} ramas de los lugares "
                 f"{ind['lugar'] + 1} a {len(r['ranking'])} / total × 100, un decimal (no 100 menos los "
                 "porcentajes ya redondeados).")
    else:
        nota += f" Pie: sin «{RESTO}»: la industria es la última rama del ranking."
    tabla = {"tipo": "tabla",
             "encabezados": [h.format(anio=anio, unidad=unidad) for h in ENCABEZADOS_RANKING],
             "filas": [[x["lugar"], x["codigo"], x["rama"], float(x["monto"]), x["participacion_1d"],
                        MARCA_INDUSTRIA if x["codigo"] == industria else ""] for x in r["ranking"]],
             "pie": pie,
             "nota": nota}
    origen = (f"{HOJA_S3}: {len(r['ranking'])} ramas de «{total['nombre']}» ({unidad}), periodo "
              f"{periodo}{' ' + marca if marca else ''}; {archivo}")
    valores = {R_ANIO: anio, R_PARTICIPACION: ind["participacion_1d"], R_LUGAR: ind["lugar"],
               R_RAMAS: len(r["ranking"])}
    no_cuadra_100 = r["comprobaciones"][-1]
    if no_cuadra_100["suma"] != 100:
        avisos.append(f"{HOJA_S3}: las participaciones redondeadas de las {len(r['ranking'])} ramas suman "
                      f"{no_cuadra_100['suma']}; con tantas ramas unas décimas de diferencia son redondeo, "
                      "no error")
    fila = sm._fila_validacion(HOJA_S3, fuente, tabla_val, pedidos, [TOTAL_MANUFACTURAS, industria], [],
                               base="valor agregado bruto en valores básicos, precios corrientes")
    fila["notas"] = list(fila["notas"]) + [
        f"Comprobación: {c['comprobacion']}: suma {_cifra(c['suma'])} contra {_cifra(c['publicado'])} "
        f"(diferencia {_cifra(c['diferencia'])}, tolerancia {_cifra(c['tolerancia'])})"
        for c in r["comprobaciones"]]
    oraciones = _oraciones(valores, origen)
    if nota_alc:
        oraciones.append(sm._oracion(SECCION_S3, ROTULO_NOTA_S3, nota_alc, sp.REGLA_NOTA, origen))
        fila["notas"].append(nota_alc)
    return tabla, oraciones, fila, avisos, ""


def nombre_renglon(nombre_editorial):
    """«la industria textil y de la confección» → «Industria textil y de la confección», como el
    renglón de la industria en la tabla de la maqueta de Textil (p. 7). Solo quita el artículo."""
    texto = re.sub(r"^(la|el|los|las)\s+", "", str(nombre_editorial).strip(), flags=re.IGNORECASE)
    return texto[:1].upper() + texto[1:]


def _ranking_subsectores(fuente, propios, archivo, nombre, pedidos, avisos, sin_datos):
    """S3 de una industria sin rector hecha de subsectores manufactureros (15 dic 2026), como la
    maqueta de Textil (p. 7): los 21 subsectores y un renglón más con la industria (la SUMA de sus
    subsectores, CIFRA DERIVADA; el PIB trimestral es aditivo, series_pib.py), ordenados de mayor a
    menor valor agregado; sus subsectores siguen en la lista, como en la maqueta. La tabla muestra
    todos los renglones (sin «Resto»). Mismas comprobaciones que el ranking de ramas."""
    r = ranking_ramas(fuente)
    avisos += r["avisos"]
    if r["problemas"]:
        motivo = f"{archivo}: el ranking no se calcula: {'; '.join(r['problemas'])}"
        avisos.append(f"{HOJA_S3}: {motivo}")
        return sin_datos(motivo)
    tabla_val = {"series": fuente["tabla"]["series"], "filas": [r["fila"]]}
    _t, subsectores, _r, _o = clasificar_columnas(fuente["tabla"]["series"])
    faltan = [c for c in propios if c not in subsectores]
    if faltan:
        motivo = f"la consulta {archivo} no trae {sp._nivel(faltan)} {sp._lista(faltan)}"
        avisos.append(f"{HOJA_S3}: {motivo}")
        return sin_datos(motivo, tabla_val, [TOTAL_MANUFACTURAS], faltan)
    fila_datos, total = r["fila"], r["total"]
    nombres = {c: sp.con_nombre_scian(lista[0])["nombre"] for c, lista in subsectores.items()}
    concepto = {c: re.sub(rf"^{c}\s+", "", nombres[c]) for c in subsectores}
    montos = {c: sm.a_decimal(fila_datos[lista[0]["columna"]]) for c, lista in subsectores.items()}
    renglon = nombre_renglon(nombre) or f"Suma de {sp._nivel(propios, True)} {sp._lista(propios)}"
    monto_ind = sum((montos[c] for c in propios), Decimal(0))
    # La industria va como una unidad más; en un empate, después de los subsectores.
    unidades = [(montos[c], c, concepto[c], False) for c in subsectores] + [(monto_ind, "~", renglon, True)]
    orden = sorted(unidades, key=lambda u: (-u[0], u[1]))
    filas, ind = [], None
    for lugar, (monto, codigo, texto, es_ind) in enumerate(orden, 1):
        part = sm.redondear(monto / total["monto"] * 100)
        filas.append([lugar, "" if es_ind else codigo, texto, float(monto), part, MARCA_INDUSTRIA if es_ind else ""])
        if es_ind:
            ind = {"lugar": lugar, "participacion_1d": part}
    periodo, marca = r["periodo"], r["marca"]
    anio = sm.periodo_en_texto(periodo, "Anual")
    unidad = total["unidad"]
    nombre_total = sp.con_nombre_scian({"nombre": total["nombre"], "encabezado": total["encabezado"]})["nombre"]
    m_total = re.match(rf"^{re.escape(TOTAL_MANUFACTURAS)}\s+(.+)$", nombre_total)
    nota = (f"Valor agregado bruto en valores básicos, a precios corrientes, {anio}{' ' + marca if marca else ''}; "
            f"participación = monto del subsector / «{total['nombre']}» ({float(total['monto']):,.3f}) × 100, un "
            f"decimal. «{renglon}» = suma de {sp._nivel(propios, True)} {sp._lista(propios)} (cálculo de la etapa "
            "1b); como la maqueta de Textil (p. 7), sus subsectores siguen en la lista y la tabla los muestra todos.")
    tabla = {"tipo": "tabla",
             "encabezados": [h.format(anio=anio, unidad=unidad) for h in ENCABEZADOS_RANKING_SUBSECTORES],
             "filas": filas,
             "pie": [["", TOTAL_MANUFACTURAS, m_total.group(1) if m_total else total["nombre"],
                      float(total["monto"]), 100.0, ""]],
             "nota": nota}
    origen = (f"{HOJA_S3}: {len(subsectores)} subsectores de «{total['nombre']}» ({unidad}) y la suma de "
              f"{sp._lista(propios)}, periodo {periodo}{' ' + marca if marca else ''}; {archivo}")
    valores = {R_ANIO: anio, R_PARTICIPACION: ind["participacion_1d"], R_LUGAR: ind["lugar"],
               R_RAMAS: len(subsectores)}
    nota_alc = sp.nota_alcance({"usar": list(propios), "sustituidos": []},
                               {c: nombres[c] for c in propios}, "el valor agregado por subsector")
    oraciones = _oraciones(valores, origen) + [
        sm._oracion(SECCION_S3, R_NIVEL, NIVEL_SUBSECTORES, "entre qué unidades se ordena la industria cuando no "
                    "son las ramas (maqueta de Textil, p. 7)", origen),
        sm._oracion(SECCION_S3, ROTULO_NOTA_S3, nota_alc, sp.REGLA_NOTA, origen)]
    fila = sm._fila_validacion(HOJA_S3, fuente, tabla_val, pedidos, [TOTAL_MANUFACTURAS] + list(propios), [],
                               base="valor agregado bruto en valores básicos, precios corrientes")
    fila["notas"] = list(fila["notas"]) + [
        f"Comprobación: {c['comprobacion']}: suma {_cifra(c['suma'])} contra {_cifra(c['publicado'])} "
        f"(diferencia {_cifra(c['diferencia'])}, tolerancia {_cifra(c['tolerancia'])})"
        for c in r["comprobaciones"]] + [nota_alc]
    avisos.append(f"{HOJA_S3}: {nota_alc[len('Nota: '):]}")
    return tabla, oraciones, fila, avisos, ""


def _cifra(d):
    """Decimal con hasta cuatro decimales y sin ceros sobrantes, para las notas de Validacion."""
    texto = f"{d:,.4f}".rstrip("0").rstrip(".")
    return "0" if texto in ("-0", "") else texto


# ------------------------------------------------------------------- entrada principal
def series_scnm(clave_industria, carpeta_comunes=None, carpeta_copias=None, solo_copias=False):
    """S3 de una industria del catálogo, con la misma forma que `series_pib.series_pib`:
    industria, nombre_editorial, codigo_industria, hojas ({S3_Ranking_ramas: {"tabla",
    "fuente", "motivo"}}), oraciones, validacion, avisos y archivos_faltantes.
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
    ruta = sm.ultimo_archivo(PATRON_S3, comunes, salida["avisos"])
    if ruta is None:
        motivo = f"falta {PATRON_S3} en {comunes}"
        salida["archivos_faltantes"].append(PATRON_S3)
        salida["avisos"].append(f"{motivo}; cómo se descarga: {INSTRUCCIONES}")
        fuente = {"iqy": PATRON_S3, "avisos": [], "tabla": None, "notas": []}
        no_aplica = motivo_no_aplica(industria, motivo_ind)
        _t, oraciones, fila, _a, _m = hoja_ranking(fuente, industria, motivo_ind, PATRON_S3)
        motivo = no_aplica or motivo
        for o in oraciones:
            o["origen"] = f"{HOJA_S3}: {motivo}"
        salida["hojas"][HOJA_S3] = {"tabla": None, "fuente": fila, "motivo": motivo}
        salida["oraciones"].extend(oraciones)
        salida["validacion"].append(fila)
        return salida
    fuente = sp._fuente_banco(ruta, carpeta_copias, solo_copias)
    for nombre in fuente.get("archivos_faltantes", []):
        if nombre not in salida["archivos_faltantes"]:
            salida["archivos_faltantes"].append(nombre)
    tabla, oraciones, fila, avisos, motivo = hoja_ranking(fuente, industria, motivo_ind, ruta.name,
                                                          [c["codigo"] for c in entrada["codigos"]],
                                                          entrada["nombre_editorial"],
                                                          entrada.get("ranking_pendiente", ""))
    salida["hojas"][HOJA_S3] = {"tabla": tabla, "fuente": fila, "motivo": motivo}
    salida["oraciones"].extend(oraciones)
    salida["validacion"].append(fila)
    salida["avisos"].extend(avisos)
    return salida


# =================================================================================================
# S7 Y S8: PUESTOS DE TRABAJO (PÁGINA 75) Y REMUNERACIÓN MEDIA MENSUAL A PESOS DE 2018 (PÁGINA 90)
# 9 dic 2026. Contrato: prompt 07 («Series por indicador», S7 y S8) y PLAN_EQUIPO.md 5.7.
#
# FUENTES (Banco de Indicadores, Cuentas de bienes y servicios, base 2018 › Insumos de mano de obra;
# IQY comunes sin token, uno por concepto, con todas las unidades que piden las industrias):
#   S7_puestos_*.iqy           puestos de trabajo ocupados remunerados DEPENDIENTES de la razón social y
#                              puestos NO DEPENDIENTES de la razón social (número de unidades), 50 + 50
#                              series, anual desde 2003.
#   S8_remuneracion_media_*.iqy remuneración media anual de los puestos dependientes de la razón social
#                              (pesos corrientes por puesto), 50 series, anual desde 2003.
#   S9_inpc_*.iqy              el INPC general («Índice general», base segunda quincena de julio de 2018),
#                              el MISMO IQY común de la página 92 (series_mensuales.py): S8 lee su copia más
#                              reciente, así S8 y S9 usan el mismo INPC en cada corrida.
# Cada serie se reconoce por el tramo de su ruta que dice qué mide (CONCEPTO_*) y por el código SCIAN
# de su nombre; nunca por la clave ni por la posición de la columna.
#
# REGLAS (decisión de Alejandro del 9 dic 2026; razón económica en el prompt 07)
#   S7  Total de puestos = dependientes + no dependientes: la maqueta cuenta a todos los que trabajan en
#       la rama, también a los que contrata otra razón social (subcontratación); así reproduce la VF de
#       2003 a 2023. Participación de los no dependientes = no dependientes / total × 100, un decimal.
#       Variación anual = (total del año / total del año anterior − 1) × 100, un decimal.
#   S8  Remuneración media mensual real = (remuneración media anual corriente por puesto dependiente / 12)
#       / (INPC general promedio de los 12 meses del año / 100). El INPC va en su base original, sin
#       rebasar. La deflactación es la de series_mensuales.deflactar (anual=True), escrita una sola vez.
#       Control: INPC promedio de 2024 / 100 = 1.3538458333.
#   «ND» o celda sin número = sin dato: queda VACÍA, nunca 0, y su motivo va en Validacion y, si es el
#   año de corte, en Oraciones. Si en un año falta un componente de S7, el total de ese año queda vacío.
#   Año de corte: el último publicado en la consulta, con su marca (hoy 2025 p1); ANIO_CORTE_SCNM permite
#   fijar otro año mientras la tutora decide la fecha de corte (S-11). Regla F (notas de alcance, 15 dic
#   2026; 9.51 b): si el año de corte no trae el dato completo (ND), se presenta el último año que sí, con
#   una nota que dice por qué (nota_ultimo_anio); la tabla sigue hasta el año de corte, con sus celdas
#   vacías.
#
# QUÉ UNIDAD ES LA INDUSTRIA (por rasgo, nunca por el nombre de la industria)
#   El código de la industria es el de la familia mensual (series_mensuales.codigos_industria: el rector
#   del catálogo o, si la industria tiene una sola unidad, esa). Si la consulta no lo trae (el SCNM
#   publica estas series por rama), se usa la rama publicada que lo contiene, con nota (regla C de
#   series_pib.py, unidad_s7_s8). Sin datos, con su motivo:
#     - la industria queda en varias unidades publicadas (sin rector, 9.42): aquí no se suman, porque la
#       suma de unidades (regla B) es solo de S1 a S3 y la remuneración media no se suma;
#     - ni la unidad ni una rama o subsector que la contenga vienen en la consulta: el motivo dice qué pasa
#       con su desglose del catálogo (publicado o ND).
# =================================================================================================
PATRON_S7 = "S7_puestos_*.iqy"
PATRON_S8 = "S8_remuneracion_media_*.iqy"
HOJA_S7 = "S7_Puestos"
HOJA_S8 = "S8_Remuneraciones_anuales"
SECCION_S7 = "Personal ocupado, puestos de trabajo (página 75)"
SECCION_S8 = "Remuneraciones, remuneración media mensual (página 90)"

# Año de corte de S7 y S8. None = el último año publicado en la consulta, con su marca (hoy 2025 p1).
# Para fijar otro (por ejemplo, si la tutora decide cortar en 2024, S-11), se escribe aquí el año como
# texto: ANIO_CORTE_SCNM = "2024". Es la única línea que cambia.
ANIO_CORTE_SCNM = None

# Tramo de la ruta del Banco que dice qué mide cada serie (comprobado el 9 dic 2026 en las 150 claves de
# las dos consultas, cada una pedida sola al Banco con pruebas/nombres_por_clave.py).
CONCEPTO_DEPENDIENTES = "Puestos de trabajo ocupados remunerados, dependientes de la razón social"
CONCEPTO_NO_DEPENDIENTES = "Puestos de trabajo no dependientes de la razón social"
CONCEPTO_REMUNERACION = ("Remuneraciones medias de los puestos de trabajo ocupados, dependientes de la "
                         "razón social")

# Encabezados de las columnas que calcula la etapa 1b. graficas_series.py dibuja las PNG de las páginas
# 75 y 90 con la columna cuyo encabezado empieza con ENCABEZADO_TOTAL_PUESTOS o ENCABEZADO_REMUNERACION_REAL.
ENCABEZADO_TOTAL_PUESTOS = "Total de puestos de trabajo"
ENCABEZADO_REMUNERACION_REAL = "Remuneración media mensual a pesos de 2018"
UNIDAD_PORCENTAJE = "Porcentaje"
UNIDAD_PESOS_2018 = "Pesos de 2018 por puesto al mes"
DECIMALES_PARTICIPACION_NO_DEPENDIENTES = 1
DECIMALES_REMUNERACION_REAL = 2           # los de series_mensuales.deflactar
DECIMALES_INPC_PROMEDIO = 6               # columna de control de S8; el cálculo usa el promedio exacto

R_ANIO_PUESTOS = "Año puestos"
R_PUESTOS = "Puestos de trabajo, último año"
R_VARIACION_PUESTOS = "Variación anual puestos"
R_ANIO_REMUNERACION = "Año remuneraciones"
R_REMUNERACION = "Remuneración media mensual, último año"
R_VARIACION_REMUNERACION = "Variación anual remuneración media"
# Notas de alcance (15 dic 2026): la rama que contiene a la industria (regla C) y el último año con
# dato completo (regla F). Solo se escriben cuando hacen falta; el Word las pone bajo la gráfica.
ROTULO_NOTA_S7 = "Nota de alcance puestos"
ROTULO_NOTA_ANIO_S7 = "Nota de año puestos"
ROTULO_NOTA_S8 = "Nota de alcance remuneraciones"
ROTULO_NOTA_ANIO_S8 = "Nota de año remuneraciones"
REGLA_NOTA_ANIO = ("el año de corte no trae dato completo publicado (ND): se presenta el último año que sí, "
                   "con su nota; vacía si no hace falta")
NOTA_CORTE = "fecha de corte pendiente con la tutora (S-11)"
REGLA_ANIO_SCNM = ("último año publicado en la consulta, con su marca (p1 = preliminar), salvo que "
                   f"ANIO_CORTE_SCNM fije otro; {NOTA_CORTE}")
REGLA_PUESTOS = ("puestos de trabajo ocupados remunerados dependientes de la razón social + puestos no "
                 "dependientes de la razón social, en el año de corte; vacío si falta alguno de los dos")
REGLA_REMUNERACION = ("(remuneración media anual por puesto dependiente de la razón social, pesos corrientes "
                      "/ 12) / (INPC general promedio de los 12 meses del año / 100), con el INPC en base "
                      "segunda quincena de julio de 2018; en la hoja con dos decimales, aquí sin decimales "
                      "(mitad hacia arriba)")
REGLA_VARIACION_S8 = ("(remuneración media mensual a pesos de 2018 del año / la del año anterior − 1) × 100, "
                      "con los valores de la hoja (dos decimales), un decimal, mitad hacia arriba")

_SIN_FIJAR = object()      # el año de corte no se pasó: se usa ANIO_CORTE_SCNM


def _concepto(serie):
    """CONCEPTO_* que mide la serie según los tramos de su ruta en el Banco, o "" si no es ninguno."""
    tramos = {sm.sin_acentos(t) for t in serie["encabezado"].split(nucleo.SEPARADOR_RUTA)}
    for concepto in (CONCEPTO_DEPENDIENTES, CONCEPTO_NO_DEPENDIENTES, CONCEPTO_REMUNERACION):
        if sm.sin_acentos(concepto) in tramos:
            return concepto
    return ""


def series_de(tabla, codigo, concepto):
    """Las series de la consulta con ese código SCIAN EXACTO y ese concepto, con su nombre SCIAN
    («Total sector 23» → «23 Construcción», series_pib.con_nombre_scian). Es una lista: más de una
    es un problema de la consulta y quien llama no elige."""
    return [s2 for s2 in (sp.con_nombre_scian(s) for s in tabla["series"])
            if sm.codigo_de(s2["nombre"]) == codigo and _concepto(s2) == concepto]


def publicados_s7_s8(tabla, conceptos):
    """{código: «3121 Industria de las bebidas»} de las unidades que la consulta trae con TODOS los
    conceptos pedidos (S7: dependientes y no dependientes; S8: remuneración media)."""
    por_codigo = {}
    for s in tabla["series"]:
        s2 = sp.con_nombre_scian(s)
        codigo, concepto = sm.codigo_de(s2["nombre"]), _concepto(s2)
        if codigo and concepto in conceptos:
            por_codigo.setdefault(codigo, {})[concepto] = s2["nombre"]
    return {c: next(iter(d.values())) for c, d in por_codigo.items() if len(d) == len(conceptos)}


QUE_PONDERADA = ("el promedio de las remuneraciones medias, ponderado por los puestos dependientes de la "
                 "razón social, de")
REGLA_PONDERADA = ("Σ(remuneración media anual × puestos dependientes de la razón social) / Σ puestos "
                   "dependientes de la razón social")


def unidad_s7_s8(tabla, entrada, industria, desglose, motivo_ind, conceptos, archivo, periodo, fuente_texto,
                 que="la suma de"):
    """([códigos publicados que representan a la industria], nota de alcance, motivo). Notas de
    alcance (series_pib.py, reglas B y C; 15 dic 2026): si la consulta no trae la unidad de la
    industria, se usa la rama publicada que la contiene, con nota; si la industria queda en VARIAS
    unidades (sin rector), quien llama suma los puestos (S7) o pondera la remuneración media por los
    puestos dependientes (S8; nunca se suman medias, regla del 9 dic 2026), con nota (que: cómo lo
    dice la nota). motivo != "" = sin datos."""
    if industria and any(series_de(tabla, industria, c) for c in conceptos):
        return [industria], "", ""    # se publica tal cual (si le falta un concepto, quien llama lo dice)
    publicados = publicados_s7_s8(tabla, conceptos)
    alc = sp.alcance([c["codigo"] for c in entrada["codigos"]], industria, publicados)
    if alc["motivo"]:
        if industria:
            return [], "", _motivo_unidad_ausente(tabla, industria, desglose, conceptos, archivo, periodo)
        return [], "", f"{alc['motivo']} en {archivo} ({motivo_ind})"
    return list(alc["usar"]), sp.nota_alcance(alc, publicados, fuente_texto, que=que), ""


def con_columna(tabla, nombre, unidad, encabezado, valores):
    """Copia de la tabla con una columna derivada más al final (valores: {periodo: Decimal o None};
    None = celda vacía, nunca 0) y su serie. Devuelve (tabla nueva, serie)."""
    columna = len(tabla["encabezados"])
    filas = [list(f) + [_texto(valores.get(f[0]))] for f in tabla["filas"]]
    serie = _serie_derivada(nombre, unidad, encabezado, columna, filas)
    return dict(tabla, encabezados=list(tabla["encabezados"]) + [encabezado], filas=filas,
                series=list(tabla["series"]) + [serie]), serie


def suma_por_periodo(tablas_series):
    """{periodo: suma} de varias series [(tabla, serie)]; None en el periodo en que falte alguna
    (nunca se suman partes). CIFRA DERIVADA."""
    por_serie = [{f[0]: sm.a_decimal(f[s["columna"]]) for f in t["filas"]} for t, s in tablas_series]
    periodos = [f[0] for f in tablas_series[0][0]["filas"]]
    salida = {}
    for p in periodos:
        valores = [d.get(p) for d in por_serie]
        salida[p] = None if any(v is None for v in valores) else sum(valores, Decimal(0))
    return salida


def ponderada_por_periodo(remuneraciones, dependientes):
    """{periodo: Σ(remuneración media_i × puestos dependientes_i) / Σ puestos dependientes_i} de
    varias unidades (S8 sin rector; regla del 9 dic 2026: nunca se suman ni se promedian medias sin
    peso). La remuneración media del SCNM es por puesto dependiente, así que el numerador es la
    remuneración total de cada unidad y el cociente es la media del conjunto. None en el periodo en
    que falte alguna parte o la suma de puestos sea 0. CIFRA DERIVADA.
    remuneraciones y dependientes: listas [(tabla, serie)] en el mismo orden de unidades."""
    rem = [{f[0]: sm.a_decimal(f[s["columna"]]) for f in t["filas"]} for t, s in remuneraciones]
    dep = [{f[0]: sm.a_decimal(f[s["columna"]]) for f in t["filas"]} for t, s in dependientes]
    salida = {}
    for p in [f[0] for f in remuneraciones[0][0]["filas"]]:
        r, d = [x.get(p) for x in rem], [x.get(p) for x in dep]
        if any(v is None for v in r + d) or sum(d, Decimal(0)) == 0:
            salida[p] = None
        else:
            salida[p] = sum((ri * di for ri, di in zip(r, d)), Decimal(0)) / sum(d, Decimal(0))
    return salida


def series_por_unidad(tabla, unidades, concepto, archivo, hoja):
    """([(tabla, serie)] de cada unidad, motivo). Una sola serie por unidad; si falta o hay más de
    una, el motivo dice cuál y no se arma la suma ni el promedio (nunca se elige una a ciegas)."""
    partes = []
    for codigo in unidades:
        series = series_de(tabla, codigo, concepto)
        if len(series) != 1:
            que = "más de una serie" if series else "sin la serie"
            return [], (f"la consulta {archivo} trae {que} «{concepto}» de la unidad {codigo}; {hoja} de "
                        f"{' + '.join(unidades)} no se arma")
        partes.append((tabla, series[0]))
    return partes, ""


def _anexar_componentes(tabla, componentes):
    """Agrega al final de la tabla de la hoja las series de cada unidad usada (respaldo de la suma o
    del promedio). componentes: [(tabla de origen, serie, nombre)]. No cambian las columnas que leen
    la gráfica (por el inicio de su encabezado) ni las oraciones."""
    for t, s, nombre in componentes:
        valores = {f[0]: f[s["columna"]] for f in t["filas"]}
        columna = len(tabla["encabezados"])
        tabla["encabezados"].append(s["encabezado"])
        for f in tabla["filas"]:
            f.append(valores.get(f[0], ""))
        tabla["series"].append(dict(s, nombre=nombre, columna=columna))


def nota_ultimo_anio(periodo, causa, anio):
    """Regla F (notas de alcance, 15 dic 2026; 9.51 b: «se usa lo disponible, se pone una nota y el
    programa sigue y avisa»): el año de corte no trae dato completo y se presenta el último que sí.
    causa: «sin dato publicado (ND) de los no dependientes»…"""
    return f"Nota: {periodo} {causa}; se presenta {anio}, el último año con dato completo."


def fila_de_corte(tabla, anio_corte):
    """(índice de la fila del año de corte, motivo). anio_corte None = la última fila de la consulta."""
    filas = tabla["filas"]
    if anio_corte is None:
        return len(filas) - 1, ""
    for i, f in enumerate(filas):
        if f[0] == str(anio_corte):
            return i, ""
    return None, (f"el año de corte fijado en ANIO_CORTE_SCNM ({anio_corte}) no está en la consulta, que va "
                  f"de {filas[0][0]} a {' '.join(filas[-1][:2]).strip()}")


def _motivo_unidad_ausente(tabla, industria, desglose, conceptos, archivo, periodo):
    """Motivo cuando la consulta no trae la unidad de la industria: qué pasa con su desglose."""
    motivo = f"la consulta {archivo} no trae la unidad {industria}"
    con_dato, sin_dato, ausentes = [], [], []
    for codigo in desglose:
        series = [s for c in conceptos for s in series_de(tabla, codigo, c)]
        if len(series) < len(conceptos):
            ausentes.append(codigo)
        elif any(sm.a_decimal(_valor(tabla, s, periodo)) is None for s in series):
            sin_dato.append(codigo)
        else:
            con_dato.append(codigo)
    partes = []
    if con_dato:
        partes.append(f"con dato en {periodo}: {', '.join(con_dato)}")
    if sin_dato:
        partes.append(f"sin dato publicado (ND) en {periodo}: {', '.join(sin_dato)}")
    if ausentes:
        partes.append(f"no vienen en la consulta: {', '.join(ausentes)}")
    if partes:
        motivo += "; de su desglose en el catálogo, " + "; ".join(partes)
        motivo += (", así que tampoco se puede armar con sus ramas" if sin_dato or ausentes
                   else "; armarla con sus ramas es una decisión pendiente")
    return motivo


AVISO_ND_NUCLEO = "sin dato publicado (ND)"


def _avisos_de_la_fuente(fuente):
    """Avisos de la consulta común sin los de «ND» de cada serie: la consulta trae 50 unidades y esos
    avisos son de todas; los de la unidad de la industria los da hoja_puestos u hoja_remuneraciones
    con su motivo. Los demás avisos (copia usada, columnas, claves) se conservan."""
    return [a for a in fuente.get("avisos", []) if AVISO_ND_NUCLEO not in a]


def _valor(tabla, serie, periodo):
    return next((f[serie["columna"]] for f in tabla["filas"] if f[0] == periodo), "")


def _texto(valor):
    """Decimal → texto como lo guarda la tabla del núcleo (sin notación científica); None → vacío."""
    return "" if valor is None else f"{valor:f}"


def _serie_derivada(nombre, unidad, encabezado, columna, filas):
    return {"nombre": nombre, "unidad": unidad, "frecuencia": "Anual", "llamadas": [],
            "encabezado": encabezado, "columna": columna,
            "vacias": sum(1 for f in filas if not str(f[columna]).strip()), "no_disponibles": 0}


def _filas_hasta_corte(tabla, corte, columnas):
    """Filas desde la primera con algún número en `columnas` hasta la del año de corte."""
    filas = tabla["filas"][:corte + 1]
    inicio = next((i for i, f in enumerate(filas) if any(sm.a_decimal(f[c]) is not None for c in columnas)),
                  len(filas))
    return [list(f[:3]) + [f[c] for c in columnas] for f in filas[inicio:]]


def _anios(lista):
    return ", ".join(lista) if len(lista) <= 3 else f"{lista[0]} a {lista[-1]} ({len(lista)} años)"


def hoja_puestos(fuente, entrada, industria, desglose, motivo_ind, archivo, anio_corte):
    """S7: puestos dependientes y no dependientes de la industria, su total, la participación de los
    no dependientes y la variación anual del total; las tres cifras de la página 75. Devuelve
    (tabla para el Excel o None, oraciones, fila de Validacion, avisos, motivo)."""
    avisos = _avisos_de_la_fuente(fuente)
    pedidos = [industria] if industria else [c["codigo"] for c in entrada["codigos"]]
    reglas = ((R_ANIO_PUESTOS, REGLA_ANIO_SCNM), (R_PUESTOS, REGLA_PUESTOS),
              (R_VARIACION_PUESTOS, sm.REGLA_VARIACION))

    def sin_datos(motivo, recibidos=(), no_publicados=None):
        oraciones = [sm._oracion(SECCION_S7, r, None, regla, f"{HOJA_S7}: {motivo}") for r, regla in reglas]
        fila = sm._fila_validacion(HOJA_S7, fuente, None, pedidos, list(recibidos),
                                   pedidos if no_publicados is None else no_publicados)
        return None, oraciones, fila, avisos, motivo

    tabla_completa = fuente.get("tabla")
    if tabla_completa is None:
        return sin_datos(f"sin datos ({archivo})")
    corte, motivo = fila_de_corte(tabla_completa, anio_corte)
    if corte is None:
        return sin_datos(motivo)
    periodo_corte = tabla_completa["filas"][corte][0]
    conceptos = (CONCEPTO_DEPENDIENTES, CONCEPTO_NO_DEPENDIENTES)
    unidades, nota_alc, motivo = unidad_s7_s8(tabla_completa, entrada, industria, desglose, motivo_ind,
                                              conceptos, archivo, periodo_corte, "los puestos de trabajo")
    if motivo:
        if industria:
            avisos.append(f"{HOJA_S7}: {motivo}")
        return sin_datos(motivo, no_publicados=pedidos)
    if nota_alc:
        avisos.append(f"{HOJA_S7}: {nota_alc[len('Nota: '):]}")
    componentes = []
    if len(unidades) == 1:
        industria = unidades[0]
        dep = series_de(tabla_completa, industria, CONCEPTO_DEPENDIENTES)
        nod = series_de(tabla_completa, industria, CONCEPTO_NO_DEPENDIENTES)
        if len(dep) > 1 or len(nod) > 1:
            return sin_datos(f"la consulta {archivo} trae más de una serie de la unidad {industria} para el mismo "
                             "concepto; no se elige una a ciegas", recibidos=[industria], no_publicados=[])
        if not dep or not nod:
            falta = CONCEPTO_DEPENDIENTES if not dep else CONCEPTO_NO_DEPENDIENTES
            motivo = f"la consulta {archivo} trae la unidad {industria} sin la serie «{falta}»; el total no se arma"
            avisos.append(f"{HOJA_S7}: {motivo}")
            return sin_datos(motivo, recibidos=[industria], no_publicados=[industria])
        dep, nod = dep[0], nod[0]
    else:
        # Sin rector (notas de alcance, 15 dic 2026): los puestos de la industria son la suma de los de
        # sus unidades publicadas, año por año; un año en que falte una unidad queda vacío, nunca 0.
        # CIFRA DERIVADA; las series de cada unidad quedan al final de la hoja como respaldo.
        industria = " + ".join(unidades)
        nombres = publicados_s7_s8(tabla_completa, conceptos)
        nombre_suma = f"{sp.PREFIJO_SUMA}{sp._lista([nombres[c] for c in unidades])}"
        suma = {}
        for concepto in conceptos:
            partes, motivo = series_por_unidad(tabla_completa, unidades, concepto, archivo, "la suma de puestos")
            if motivo:
                avisos.append(f"{HOJA_S7}: {motivo}")
                return sin_datos(motivo, recibidos=unidades, no_publicados=[])
            componentes += [(t, s, f"{concepto}: {nombres[c]}") for (t, s), c in zip(partes, unidades)]
            tabla_completa, suma[concepto] = con_columna(
                tabla_completa, nombre_suma, partes[0][1]["unidad"],
                f"Cálculo de la etapa 1b: suma de «{concepto}» de {sp._lista(unidades)}", suma_por_periodo(partes))
        dep, nod = suma[CONCEPTO_DEPENDIENTES], suma[CONCEPTO_NO_DEPENDIENTES]
    recibidos = list(unidades)

    filas = _filas_hasta_corte(tabla_completa, corte, [dep["columna"], nod["columna"]])
    if not filas:
        motivo = f"la consulta {archivo} no trae ningún año con dato de la unidad {industria} hasta {periodo_corte}"
        avisos.append(f"{HOJA_S7}: {motivo}")
        return sin_datos(motivo, recibidos=recibidos, no_publicados=recibidos)
    totales, sin_total = {}, []
    for f in filas:
        d, n = sm.a_decimal(f[3]), sm.a_decimal(f[4])
        total = d + n if d is not None and n is not None else None
        if total is None:
            faltan = [nombre for nombre, v in (("dependientes", d), ("no dependientes", n)) if v is None]
            sin_total.append((f[0], " y ".join(faltan)))
        totales[f[0]] = _texto(total)
        participacion = (sm.redondear(n / total * 100, DECIMALES_PARTICIPACION_NO_DEPENDIENTES)
                         if total not in (None, 0) else None)
        f += [_texto(total),
              "" if participacion is None else f"{participacion:.{DECIMALES_PARTICIPACION_NO_DEPENDIENTES}f}"]
    for f in filas:
        variacion, _m = sm.variacion_anual(totales, f[0])
        f.append("" if variacion is None else f"{variacion:.1f}")

    nombre_ind = dep["nombre"]
    encabezados = ([tabla_completa["encabezados"][0], nucleo.ENCABEZADO_MARCA, nucleo.ENCABEZADO_GEO,
                    dep["encabezado"], nod["encabezado"],
                    "Cálculo de la etapa 1b: dependientes + no dependientes de la razón social",
                    "Cálculo de la etapa 1b: no dependientes / total × 100, un decimal",
                    f"Cálculo de la etapa 1b: {sm.REGLA_VARIACION}"])
    series = [dict(dep, nombre=f"Puestos dependientes de la razón social: {nombre_ind}", columna=3),
              dict(nod, nombre=f"Puestos no dependientes de la razón social: {nombre_ind}", columna=4)]
    series += [_serie_derivada(f"{ENCABEZADO_TOTAL_PUESTOS}: {nombre_ind}", dep["unidad"], encabezados[5], 5, filas),
               _serie_derivada("Participación de los no dependientes en el total (%)", UNIDAD_PORCENTAJE,
                               encabezados[6], 6, filas),
               _serie_derivada("Variación anual del total de puestos (%)", UNIDAD_PORCENTAJE, encabezados[7], 7,
                               filas)]
    tabla = {"encabezados": encabezados, "series": series, "filas": filas,
             "notas": list(tabla_completa.get("notas", [])), "avisos": []}
    _anexar_componentes(tabla, componentes)

    periodo, marca = filas[-1][0], filas[-1][1]
    nota_anio = ""
    if sm.a_decimal(totales[periodo]) is None:
        # Regla F (nota_ultimo_anio): el último año con total, con su nota.
        previo = next((f for f in reversed(filas) if sm.a_decimal(totales[f[0]]) is not None), None)
        if previo is not None:
            nota_anio = nota_ultimo_anio(periodo, f"sin dato publicado (ND) de los {dict(sin_total)[periodo]}",
                                         previo[0])
            avisos.append(f"{HOJA_S7}: {industria}: {nota_anio[len('Nota: '):]}")
            periodo, marca = previo[0], previo[1]
    origen = (f"{HOJA_S7}: series «{CONCEPTO_DEPENDIENTES}» y «{CONCEPTO_NO_DEPENDIENTES}» de {nombre_ind} "
              f"({dep['unidad']}), año {periodo}{' ' + marca if marca else ''}; {archivo}; {NOTA_CORTE}")
    total_corte = sm.a_decimal(totales[periodo])
    falta_corte = dict(sin_total).get(periodo)
    if total_corte is None:
        motivo_corte = (f"; sin dato publicado en {periodo}: {falta_corte} en ND, así que el total queda vacío "
                        "y ningún año anterior trae el total completo")
        valor_puestos, valor_var, origen_var = None, None, origen + motivo_corte
        origen_puestos = origen + motivo_corte
    else:
        valor_puestos = float(total_corte)
        valor_var, motivo_v = sm.variacion_anual(totales, periodo)
        origen_puestos = origen
        origen_var = f"{origen}; años {periodo} y {sm.periodo_anterior(periodo)}" + (f"; {motivo_v}" if motivo_v else "")
    oraciones = [
        sm._oracion(SECCION_S7, R_ANIO_PUESTOS, sm.periodo_en_texto(periodo, "Anual"), REGLA_ANIO_SCNM,
                    f"{HOJA_S7}: año {periodo}{' ' + marca if marca else ''}; {archivo}; {NOTA_CORTE}"),
        sm._oracion(SECCION_S7, R_PUESTOS, valor_puestos, REGLA_PUESTOS, origen_puestos),
        sm._oracion(SECCION_S7, R_VARIACION_PUESTOS, valor_var, sm.REGLA_VARIACION, origen_var),
    ]
    if nota_alc:
        oraciones.append(sm._oracion(SECCION_S7, ROTULO_NOTA_S7, nota_alc, sp.REGLA_NOTA, origen))
    if nota_anio:
        oraciones.append(sm._oracion(SECCION_S7, ROTULO_NOTA_ANIO_S7, nota_anio, REGLA_NOTA_ANIO, origen))
    fila = sm._fila_validacion(HOJA_S7, fuente, tabla, pedidos, recibidos, [],
                               base="puestos dependientes + no dependientes de la razón social")
    fila["notas"] = (list(fila["notas"]) + [f"Año de corte: {periodo}{' ' + marca if marca else ''} ({NOTA_CORTE})"]
                     + [n for n in (nota_alc, nota_anio) if n])
    if sin_total:
        por_motivo = {}
        for anio, falta in sin_total:
            por_motivo.setdefault(falta, []).append(anio)
        for falta, anios in por_motivo.items():
            texto = (f"{industria}: sin dato publicado (ND) de {falta} en {_anios(anios)}; el total de esos años "
                     "queda vacío, nunca 0")
            fila["notas"].append(texto)
            avisos.append(f"{HOJA_S7}: {texto}")
    return tabla, oraciones, fila, avisos, ""


def inpc_promedio_anual(mensual, anio):
    """Promedio de los 12 meses del INPC de un año, o None si el año no los trae todos (la misma
    regla de series_mensuales.deflactar). Solo para la columna de control de la hoja S8."""
    meses = [sm.a_decimal(v) for p, v in mensual.items() if str(p).startswith(f"{anio}/")]
    meses = [m for m in meses if m is not None]
    return sum(meses) / 12 if len(meses) == 12 else None


def hoja_remuneraciones(fuente, fuente_inpc, archivo_inpc, entrada, industria, desglose, motivo_ind, archivo,
                        anio_corte, fuente_puestos=None, archivo_puestos=""):
    """S8: remuneración media anual por puesto dependiente (pesos corrientes), el INPC promedio del año,
    la remuneración media mensual a pesos de 2018 y su variación anual; las tres cifras de la página
    90. fuente_puestos / archivo_puestos: la consulta de S7, de la que salen los puestos dependientes
    que ponderan la media cuando la industria tiene varias unidades (sin rector). Devuelve (tabla o
    None, oraciones, fila de Validacion, avisos, motivo)."""
    avisos = _avisos_de_la_fuente(fuente)
    pedidos = [industria] if industria else [c["codigo"] for c in entrada["codigos"]]
    reglas = ((R_ANIO_REMUNERACION, REGLA_ANIO_SCNM), (R_REMUNERACION, REGLA_REMUNERACION),
              (R_VARIACION_REMUNERACION, REGLA_VARIACION_S8))

    def sin_datos(motivo, recibidos=(), no_publicados=None):
        oraciones = [sm._oracion(SECCION_S8, r, None, regla, f"{HOJA_S8}: {motivo}") for r, regla in reglas]
        fila = sm._fila_validacion(HOJA_S8, fuente, None, pedidos, list(recibidos),
                                   pedidos if no_publicados is None else no_publicados)
        return None, oraciones, fila, avisos, motivo

    tabla_completa = fuente.get("tabla")
    if tabla_completa is None:
        return sin_datos(f"sin datos ({archivo})")
    corte, motivo = fila_de_corte(tabla_completa, anio_corte)
    if corte is None:
        return sin_datos(motivo)
    periodo_corte = tabla_completa["filas"][corte][0]
    unidades, nota_alc, motivo = unidad_s7_s8(tabla_completa, entrada, industria, desglose, motivo_ind,
                                              (CONCEPTO_REMUNERACION,), archivo, periodo_corte,
                                              "las remuneraciones", que=QUE_PONDERADA)
    if motivo:
        if industria:
            avisos.append(f"{HOJA_S8}: {motivo}")
        return sin_datos(motivo, no_publicados=pedidos)
    if nota_alc:
        avisos.append(f"{HOJA_S8}: {nota_alc[len('Nota: '):]}")
    recibidos = list(unidades)
    componentes = []
    if len(unidades) == 1:
        industria = unidades[0]
        rem = series_de(tabla_completa, industria, CONCEPTO_REMUNERACION)
        if len(rem) > 1:
            return sin_datos(f"la consulta {archivo} trae más de una serie de remuneración media de la unidad "
                             f"{industria}; no se elige una a ciegas", recibidos=[industria], no_publicados=[])
        rem = rem[0]
    else:
        # Sin rector (notas de alcance, 15 dic 2026; regla del 9 dic 2026: nunca se suman medias): la
        # remuneración media de la industria es el promedio de las de sus unidades ponderado por los
        # puestos dependientes de la razón social de cada una (consulta de S7), año por año
        # (ponderada_por_periodo). CIFRA DERIVADA; las series usadas quedan al final de la hoja.
        industria = " + ".join(unidades)
        tabla_puestos = (fuente_puestos or {}).get("tabla")
        if tabla_puestos is None:
            motivo = (f"la industria se representa con {sp._lista(unidades)} y el promedio ponderado necesita "
                      f"los puestos dependientes de S7, que no se leyeron ({archivo_puestos or PATRON_S7})")
            avisos.append(f"{HOJA_S8}: {motivo}")
            return sin_datos(motivo, recibidos=recibidos, no_publicados=[])
        rems, motivo = series_por_unidad(tabla_completa, unidades, CONCEPTO_REMUNERACION, archivo,
                                         "el promedio ponderado")
        deps, motivo_d = (series_por_unidad(tabla_puestos, unidades, CONCEPTO_DEPENDIENTES, archivo_puestos,
                                            "el promedio ponderado") if not motivo else ([], ""))
        if motivo or motivo_d:
            avisos.append(f"{HOJA_S8}: {motivo or motivo_d}")
            return sin_datos(motivo or motivo_d, recibidos=recibidos, no_publicados=[])
        nombres = publicados_s7_s8(tabla_completa, (CONCEPTO_REMUNERACION,))
        nombres_dep = publicados_s7_s8(tabla_puestos, (CONCEPTO_DEPENDIENTES,))
        componentes = ([(t, s, f"{CONCEPTO_REMUNERACION}: {nombres[c]}") for (t, s), c in zip(rems, unidades)]
                       + [(t, s, f"{CONCEPTO_DEPENDIENTES} ({archivo_puestos}): {nombres_dep[c]}")
                          for (t, s), c in zip(deps, unidades)])
        tabla_completa, rem = con_columna(
            tabla_completa, f"Promedio ponderado de {sp._lista([nombres[c] for c in unidades])}",
            rems[0][1]["unidad"],
            f"Cálculo de la etapa 1b: {REGLA_PONDERADA} de {sp._lista(unidades)}",
            ponderada_por_periodo(rems, deps))
    tabla_inpc = (fuente_inpc or {}).get("tabla")
    general = sm.buscar_serie(tabla_inpc, nombre=sm.NOMBRE_INPC_GENERAL) if tabla_inpc else None
    if general is None:
        motivo = (f"sin el INPC general para deflactar: {archivo_inpc} o su copia no trae «{sm.NOMBRE_INPC_GENERAL}»"
                  if tabla_inpc else f"sin el INPC general para deflactar: falta {archivo_inpc} o su copia CSV")
        avisos.append(f"{HOJA_S8}: {motivo}")
        return sin_datos(motivo, recibidos=recibidos, no_publicados=[])
    mensual = sm.valores_por_periodo(tabla_inpc, general["columna"])

    filas = _filas_hasta_corte(tabla_completa, corte, [rem["columna"]])
    if not filas:
        motivo = f"la consulta {archivo} no trae ningún año con dato de la unidad {industria} hasta {periodo_corte}"
        avisos.append(f"{HOJA_S8}: {motivo}")
        return sin_datos(motivo, recibidos=recibidos, no_publicados=recibidos)
    anios = {f[0] for f in filas}
    corrientes_mes = {f[0]: _texto(sm.a_decimal(f[3]) / 12) for f in filas if sm.a_decimal(f[3]) is not None}
    reales, avisos_deflactor = sm.deflactar(corrientes_mes,
                                            {p: v for p, v in mensual.items() if str(p)[:4] in anios}, anual=True)
    avisos += [f"{HOJA_S8}: {a}" for a in avisos_deflactor]
    reales_texto = {p: f"{v:.{DECIMALES_REMUNERACION_REAL}f}" for p, v in reales.items()}
    sin_dato = []
    for f in filas:
        promedio = inpc_promedio_anual(mensual, f[0])
        if sm.a_decimal(f[3]) is None:
            sin_dato.append(f[0])
        f += ["" if promedio is None else f"{promedio:.{DECIMALES_INPC_PROMEDIO}f}", reales_texto.get(f[0], "")]
    for f in filas:
        variacion, _m = sm.variacion_anual(reales_texto, f[0])
        f.append("" if variacion is None else f"{variacion:.1f}")

    nombre_ind = rem["nombre"]
    encabezados = ([tabla_completa["encabezados"][0], nucleo.ENCABEZADO_MARCA, nucleo.ENCABEZADO_GEO,
                    rem["encabezado"], general["encabezado"],
                    f"Cálculo de la etapa 1b: {REGLA_REMUNERACION}",
                    f"Cálculo de la etapa 1b: {REGLA_VARIACION_S8}"])
    series = [dict(rem, nombre=f"Remuneración media anual por puesto dependiente, pesos corrientes: {nombre_ind}",
                   columna=3),
              _serie_derivada("INPC general, promedio de los 12 meses del año", general["unidad"],
                              encabezados[4], 4, filas),
              _serie_derivada(f"{ENCABEZADO_REMUNERACION_REAL}: {nombre_ind}", UNIDAD_PESOS_2018,
                              encabezados[5], 5, filas),
              _serie_derivada("Variación anual de la remuneración media mensual a pesos de 2018 (%)",
                              UNIDAD_PORCENTAJE, encabezados[6], 6, filas)]
    tabla = {"encabezados": encabezados, "series": series, "filas": filas,
             "notas": list(tabla_completa.get("notas", [])), "avisos": []}
    _anexar_componentes(tabla, componentes)

    periodo, marca = filas[-1][0], filas[-1][1]
    nota_anio = ""
    if reales.get(periodo) is None:
        # Regla F (nota_ultimo_anio): el último año con remuneración real, con su nota.
        previo = next((f for f in reversed(filas) if reales.get(f[0]) is not None), None)
        if previo is not None:
            causa = ("sin dato publicado (ND) de la remuneración media" if periodo in sin_dato
                     else "sin los 12 meses del INPC para deflactar")
            nota_anio = nota_ultimo_anio(periodo, causa, previo[0])
            avisos.append(f"{HOJA_S8}: {industria}: {nota_anio[len('Nota: '):]}")
            periodo, marca = previo[0], previo[1]
    origen = (f"{HOJA_S8}: serie «{CONCEPTO_REMUNERACION}» de {nombre_ind} ({rem['unidad']}), año "
              f"{periodo}{' ' + marca if marca else ''}, {archivo}; INPC «{general['nombre']}» ({general['unidad']}), "
              f"promedio de los 12 meses, {archivo_inpc}; {NOTA_CORTE}")
    real = reales.get(periodo)
    if real is None:
        motivo_corte = (f"; sin dato publicado en {periodo}" if periodo in sin_dato
                        else f"; el INPC de {periodo} no trae los 12 meses")
        valor_rem, valor_var = None, None
        origen_rem = origen_var = origen + motivo_corte + " (y ningún año anterior trae el dato completo)"
    else:
        valor_rem = sm.redondear(real, 0)
        valor_var, motivo_v = sm.variacion_anual(reales_texto, periodo)
        origen_rem = origen
        origen_var = f"{origen}; años {periodo} y {sm.periodo_anterior(periodo)}" + (f"; {motivo_v}" if motivo_v else "")
    oraciones = [
        sm._oracion(SECCION_S8, R_ANIO_REMUNERACION, sm.periodo_en_texto(periodo, "Anual"), REGLA_ANIO_SCNM,
                    f"{HOJA_S8}: año {periodo}{' ' + marca if marca else ''}; {archivo}; {NOTA_CORTE}"),
        sm._oracion(SECCION_S8, R_REMUNERACION, valor_rem, REGLA_REMUNERACION, origen_rem),
        sm._oracion(SECCION_S8, R_VARIACION_REMUNERACION, valor_var, REGLA_VARIACION_S8, origen_var),
    ]
    if nota_alc:
        oraciones.append(sm._oracion(SECCION_S8, ROTULO_NOTA_S8, nota_alc, sp.REGLA_NOTA, origen))
    if nota_anio:
        oraciones.append(sm._oracion(SECCION_S8, ROTULO_NOTA_ANIO_S8, nota_anio, REGLA_NOTA_ANIO, origen))
    fila = sm._fila_validacion(HOJA_S8, fuente, tabla, pedidos, recibidos, [],
                               base=f"pesos de 2018: INPC general, {general['unidad']}, promedio de los 12 meses")
    fila["notas"] = list(fila["notas"]) + [
        f"INPC: {archivo_inpc}, copia {Path(str(fuente_inpc.get('copia'))).name}, datos del "
        f"{fuente_inpc.get('fecha_datos')} (la misma copia que la hoja S9_INPC)",
        f"Año de corte: {periodo}{' ' + marca if marca else ''} ({NOTA_CORTE})"] + [
        n for n in (nota_alc, nota_anio) if n]
    if sin_dato:
        texto = f"{industria}: sin dato publicado (ND) en {_anios(sin_dato)}; esas celdas quedan vacías, nunca 0"
        fila["notas"].append(texto)
        avisos.append(f"{HOJA_S8}: {texto}")
    return tabla, oraciones, fila, avisos, ""


def _fuente_comun(patron, comunes, carpeta_copias, solo_copias, salida):
    """(fuente del núcleo, nombre del archivo) del IQY común más reciente que cumple el patrón. Si
    falta, la fuente va sin tabla y el patrón queda en archivos_faltantes (tarjeta de insumos)."""
    ruta = sm.ultimo_archivo(patron, comunes, salida["avisos"])
    if ruta is None:
        if patron not in salida["archivos_faltantes"]:
            salida["archivos_faltantes"].append(patron)
        salida["avisos"].append(f"falta {patron} en {comunes}; cómo se descarga: {INSTRUCCIONES}")
        return {"iqy": patron, "avisos": [], "tabla": None, "notas": []}, patron
    fuente = sp._fuente_banco(ruta, carpeta_copias, solo_copias)
    for nombre in fuente.get("archivos_faltantes", []):
        if nombre not in salida["archivos_faltantes"]:
            salida["archivos_faltantes"].append(nombre)
    return fuente, ruta.name


def series_puestos_remuneraciones(clave_industria, carpeta_comunes=None, carpeta_copias=None, solo_copias=False,
                                  anio_corte=_SIN_FIJAR):
    """S7 y S8 de una industria del catálogo, con la misma forma que `series_scnm`: industria,
    nombre_editorial, codigo_industria, hojas ({S7_Puestos, S8_Remuneraciones_anuales: {"tabla",
    "fuente", "motivo"}}), oraciones, validacion, avisos y archivos_faltantes.
    carpeta_comunes, carpeta_copias y solo_copias, como en `series_scnm`. El INPC se lee siempre de
    la copia más reciente del IQY común de S9 (en carpeta_copias o junto al IQY): con --actualizar,
    la que acaba de bajar la familia mensual, que corre antes. anio_corte: un año ("2024") o None
    (el último publicado); si no se pasa, ANIO_CORTE_SCNM."""
    comunes = Path(carpeta_comunes) if carpeta_comunes else COMUNES
    entrada = catalogo.obtener(clave_industria)
    if entrada is None:
        raise ValueError(f"La industria «{clave_industria}» no está en motores/catalogo_industrias.py")
    if anio_corte is _SIN_FIJAR:
        anio_corte = ANIO_CORTE_SCNM
    industria, desglose, motivo_ind = sm.codigos_industria(entrada)
    salida = {"industria": clave_industria, "nombre_editorial": entrada["nombre_editorial"],
              "codigo_industria": industria, "hojas": {}, "oraciones": [], "validacion": [],
              "avisos": [], "archivos_faltantes": []}

    fuente7, archivo7 = _fuente_comun(PATRON_S7, comunes, carpeta_copias, solo_copias, salida)
    resultado7 = hoja_puestos(fuente7, entrada, industria, desglose, motivo_ind, archivo7, anio_corte)

    fuente8, archivo8 = _fuente_comun(PATRON_S8, comunes, carpeta_copias, solo_copias, salida)
    ruta_inpc = sm.ultimo_archivo(sm.PATRON_INPC, comunes)
    fuente_inpc = sm._fuente_precios(ruta_inpc, carpeta_copias, True) if ruta_inpc else None
    archivo_inpc = ruta_inpc.name if ruta_inpc else sm.PATRON_INPC
    resultado8 = hoja_remuneraciones(fuente8, fuente_inpc, archivo_inpc, entrada, industria, desglose,
                                     motivo_ind, archivo8, anio_corte, fuente_puestos=fuente7,
                                     archivo_puestos=archivo7)

    for hoja, (tabla, oraciones, fila, avisos, motivo) in ((HOJA_S7, resultado7), (HOJA_S8, resultado8)):
        salida["hojas"][hoja] = {"tabla": tabla, "fuente": fila, "motivo": motivo}
        salida["oraciones"].extend(oraciones)
        salida["validacion"].append(fila)
        salida["avisos"].extend(avisos)
    return salida
