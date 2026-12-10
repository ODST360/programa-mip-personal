# -*- coding: utf-8 -*-
"""
FAMILIA SCNM DE LAS SERIES DEL INEGI: S3, RANKING DE LAS RAMAS MANUFACTURERAS (EQUIPO EXCEL)
==========================================================================================
Plan: PLAN_EQUIPO.md 6.3 (familia SCNM; S3, S7 y S8 son de Alejandro). Contrato: prompts/
07_Series_INEGI.md («Series por indicador», «Cálculos derivados» y «Especificación del Excel
de series»). Es una etapa de CÁLCULO: todo lo que el Word escribe en el texto automático de la
página 7 de la maqueta sale de aquí con su regla y su origen; el Word solo lee.

Rehecho el 30 nov 2026 desde `main` con la lógica de `clasificar_columnas`, `_padre` y
`ranking_ramas` de la rama local `borrador/s-b-scnm` (commit 9fc40a2, 26 oct), con sus
comprobaciones. Los S1 y S2 de esa rama no se usan: los hace motores/series_pib.py.

QUÉ HACE
    `series_scnm(clave_industria, ...)` lee el IQY COMÚN del valor agregado anual por rama de
    `datos/series/comunes/` y devuelve, sin imprimir ni escribir nada, lo mismo que
    `series_pib.series_pib`: la hoja S3_Ranking_ramas, las filas de `Oraciones`, la de
    `Validacion`, los avisos y los archivos que faltan.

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


def hoja_ranking(fuente, industria, motivo_ind, archivo):
    """S3: tabla del ranking de las ramas y las cuatro cifras de la página 7. Devuelve
    (tabla para el Excel o None, oraciones, fila de Validacion, avisos, motivo)."""
    avisos = list(fuente.get("avisos", []))
    pedidos = [TOTAL_MANUFACTURAS] + ([industria] if industria else [])

    def sin_datos(motivo, tabla_val=None, recibidos=(), no_publicados=None):
        fila = sm._fila_validacion(HOJA_S3, fuente, tabla_val, pedidos, list(recibidos),
                                   pedidos if no_publicados is None else no_publicados)
        return None, _oraciones({}, f"{HOJA_S3}: {motivo}"), fila, avisos, motivo

    motivo = motivo_no_aplica(industria, motivo_ind)
    if motivo:
        return sin_datos(motivo)
    r = ranking_ramas(fuente)
    avisos += r["avisos"]
    if r["problemas"]:
        motivo = f"{archivo}: el ranking no se calcula: {'; '.join(r['problemas'])}"
        avisos.append(f"{HOJA_S3}: {motivo}")
        return sin_datos(motivo)
    tabla_val = {"series": fuente["tabla"]["series"], "filas": [r["fila"]]}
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
    return tabla, _oraciones(valores, origen), fila, avisos, ""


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
    tabla, oraciones, fila, avisos, motivo = hoja_ranking(fuente, industria, motivo_ind, ruta.name)
    salida["hojas"][HOJA_S3] = {"tabla": tabla, "fuente": fila, "motivo": motivo}
    salida["oraciones"].extend(oraciones)
    salida["validacion"].append(fila)
    salida["avisos"].extend(avisos)
    return salida
