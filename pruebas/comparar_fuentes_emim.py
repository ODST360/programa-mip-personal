#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
comparar_fuentes_emim.py — Compara las dos fuentes de la EMIM (28 oct 2026, EQUIPO EXCEL,
fase 2a de la prueba del tabulado de la tutora): el camino IQY → CSV del núcleo
(motores/series_inegi.py) y el tabulado en Excel que lee motores/lector_emim_xlsx.py.

No forma parte del programa: no la corren ejecutar.py ni reporte_mip.py. Solo lee y todo
sale en la consola; no escribe ningún archivo.
  - El tabulado se pasa por argumento y se abre en solo lectura; nunca se copia al repo.
  - Del camino IQY usa la última copia CSV de datos/series/<industria>/ con ultima_copia y
    leer_copia del núcleo. Nunca obtener_serie: descargaría del INEGI y escribiría una
    copia nueva en datos/.
  - Las industrias salen de datos/Parametros*.xlsx (nombre_corto, solo lectura) y sus
    códigos del catálogo motores/catalogo_industrias.py.

Uso, desde la raíz del repositorio (cmd de Windows):
    python pruebas\\comparar_fuentes_emim.py "C:\\ruta\\Todos los indices EMIM.xlsx" --industria calzado
    python pruebas\\comparar_fuentes_emim.py "C:\\ruta\\Todos los indices EMIM.xlsx" --cobertura

--industria NOMBRE (se puede repetir): para esa industria compara
    1. la estructura que devuelven las dos fuentes (claves de la tabla y de cada serie);
    2. cada serie EMIM de las copias CSV contra las del tabulado con el mismo código y la
       misma unidad, mes por mes en los meses comunes;
    3. el último periodo de cada fuente, con su marca;
    4. las series del tabulado de los códigos de la industria sin pareja en los IQY;
    5. la variación anual que publica el tabulado contra la calculada con sus índices.
--cobertura: qué códigos e índices publica el tabulado para las industrias manufactureras
    (todos sus códigos en 31, 32 o 33), cuántos meses con dato y el último.

Regla de la variación calculada (prompt 07, "Cálculos derivados"): (índice del mes / índice
del mismo mes del año anterior − 1) × 100, a un decimal, mitad hacia arriba (ROUND de
Excel). Se calcula con los índices tal como los publica el tabulado (un decimal). Se reporta
junto a la publicada; ninguna sustituye a la otra.
"""
import argparse
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
import re
import sys

from openpyxl import load_workbook

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ / "motores"))
import catalogo_industrias  # noqa: E402
import series_inegi as nucleo  # noqa: E402  (núcleo del EQUIPO EXCEL)
import lector_emim_xlsx as lector  # noqa: E402

SERIES = RAIZ / "datos" / "series"
SECTOR = "31-33"
MANUFACTURAS = ("31", "32", "33")
# El Banco nombra al sector "Total Industrias manufactureras" (o "Total industrias
# manufactureras") y el tabulado "31-33 Industrias manufactureras": misma serie, otro rótulo.
PATRON_TOTAL_BANCO = re.compile(r"^total industrias manufactureras$")
# Las series de la EMIM se reconocen en la ruta del Banco por el nombre de la encuesta.
EMIM_EN_RUTA = "encuesta mensual de la industria manufacturera"
TOLERANCIA = 1e-9                  # los dos publican los mismos decimales: igual es igual
UN_DECIMAL = Decimal("0.1")
MAX_EJEMPLOS = 5


def _norm(texto):
    return lector._sin_acentos(texto or "")


def _unidad_norm(unidad):
    """"Índice Base 2018 = 100" y "Índice base 2018=100" son la misma unidad."""
    return re.sub(r"\s+", "", _norm(unidad))


def _numero(texto):
    t = (texto or "").strip()
    if not t or nucleo.es_no_disponible(t):
        return None
    try:
        return float(t)
    except ValueError:
        return None


def _valores(tabla, serie):
    """{periodo: número o None} de una columna, leída de la estructura común (sirve igual
    para la tabla de una copia CSV y para la del tabulado)."""
    return {f[0]: _numero(f[serie["columna"]]) for f in tabla["filas"]}


def _marcas(tabla):
    return {f[0]: f[1] for f in tabla["filas"]}


def _codigo_iqy(serie):
    """Código SCIAN de una serie del Banco por su nombre; el total del sector es 31-33."""
    if PATRON_TOTAL_BANCO.match(_norm(serie["nombre"])):
        return SECTOR
    return lector.normalizar_codigo(serie["nombre"])


def _concepto_iqy(serie):
    """El concepto de una serie del Banco: el tramo más profundo de su ruta que no es un
    código SCIAN ni la carpeta genérica "Índice" (la ruta trae carpetas por nivel SCIAN)."""
    tramos = serie["encabezado"].split(nucleo.SEPARADOR_RUTA)[:-1]
    for t in reversed(tramos):
        if lector.normalizar_codigo(t) is None and _norm(t) != "indice":
            return t.strip()
    return serie["nombre"]


def _redondear(x):
    return Decimal(repr(x)).quantize(UN_DECIMAL, rounding=ROUND_HALF_UP)


def _anio_anterior(periodo):
    return f"{int(periodo[:4]) - 1}{periodo[4:]}"


def comparar_variaciones(tabulado, indice, codigo, valores):
    """Variación publicada contra calculada de una serie del tabulado. Devuelve un
    diccionario con comparables, iguales, distintas (lista de ejemplos), solo_publicada
    (meses sin el mismo mes del año anterior en el tabulado), solo_calculada y el último
    mes con las dos cifras."""
    publicadas = lector.variaciones_publicadas(tabulado, indice, codigo) or {}
    r = {"comparables": 0, "iguales": 0, "distintas": [], "solo_publicada": 0,
         "solo_calculada": 0, "ultimo": None, "max_dif": Decimal("0")}
    for p, v in valores.items():
        previo = valores.get(_anio_anterior(p))
        calc = _redondear((v / previo - 1) * 100) if v is not None and previo else None
        pub_txt = publicadas.get(p, "")
        pub = _redondear(float(pub_txt)) if _numero(pub_txt) is not None else None
        if calc is None and pub is None:
            continue
        if calc is None:
            r["solo_publicada"] += 1
            continue
        if pub is None:
            r["solo_calculada"] += 1
            continue
        r["comparables"] += 1
        r["ultimo"] = (p, v, previo, calc, pub)
        if calc == pub:
            r["iguales"] += 1
        else:
            r["distintas"].append((p, v, previo, calc, pub))
            r["max_dif"] = max(r["max_dif"], abs(calc - pub))
    return r


def industrias_parametros():
    """(archivo, [nombre_corto en su orden]) de datos/Parametros*.xlsx, en solo lectura;
    (None, None) si no hay archivo. Los encabezados se buscan por su texto."""
    archivos = sorted(p for p in (RAIZ / "datos").glob("Parametros*.xlsx")
                      if not p.name.startswith("~$"))
    if not archivos:
        return None, None
    libro = load_workbook(archivos[0], read_only=True, data_only=True)
    try:
        for hoja in libro.worksheets:
            columna, nombres = None, []
            for fila in hoja.iter_rows(values_only=True):
                if columna is None:
                    textos = [_norm(c) if c is not None else "" for c in fila]
                    if "nombre_corto" in textos:
                        columna = textos.index("nombre_corto")
                    continue
                valor = fila[columna] if columna < len(fila) else None
                if valor is not None and str(valor).strip() and str(valor).strip() not in nombres:
                    nombres.append(str(valor).strip())
            if columna is not None:
                return archivos[0], nombres
    finally:
        libro.close()
    return archivos[0], []


def codigos_industria(nombre):
    meta = catalogo_industrias.obtener(nombre)
    return None if meta is None else [c["codigo"] for c in meta["codigos"]]


def es_manufactura(codigos):
    return bool(codigos) and all(c.startswith(MANUFACTURAS) for c in codigos)


def copias_emim(industria):
    """[(iqy, ruta de la copia, fecha, tabla sin repetidas)] de los IQY de la industria cuya
    última copia CSV trae series de la EMIM. Solo lee: ultima_copia y leer_copia.
    Una copia sin la forma de la tabla del Banco (la del INPP de la herramienta de índices
    de precios no trae "Área geográfica") no es de la EMIM: se omite con su motivo."""
    salida, omitidos = [], []
    carpeta = SERIES / industria
    for iqy in sorted(carpeta.glob("*.iqy")) if carpeta.is_dir() else []:
        ruta, fecha = nucleo.ultima_copia(iqy)
        if ruta is None:
            omitidos.append(f"{iqy.name} (sin copia CSV)")
            continue
        try:
            completa = nucleo.leer_copia(ruta)
        except nucleo.TablaNoEsperada as e:
            omitidos.append(f"{ruta.name} (no tiene la forma de la tabla del Banco: {e})")
            continue
        if not any(EMIM_EN_RUTA in _norm(s["encabezado"]) for s in completa["series"]):
            omitidos.append(f"{ruta.name} (no es de la EMIM)")
            continue
        _d, parametros, _a = nucleo.leer_iqy(iqy)
        tabla = nucleo.quitar_repetidas(completa, len(nucleo.claves_distintas(parametros)))
        salida.append((iqy, ruta, fecha, tabla))
    return salida, omitidos


def _estructura(tabla_csv, tabla_xlsx):
    """Lista de diferencias de forma entre las dos tablas (vacía = misma estructura)."""
    dif = []
    if set(tabla_csv) != set(tabla_xlsx):
        dif.append(f"claves de la tabla: CSV {sorted(tabla_csv)} | tabulado {sorted(tabla_xlsx)}")
    if tabla_csv["series"] and tabla_xlsx["series"] and \
            set(tabla_csv["series"][0]) != set(tabla_xlsx["series"][0]):
        dif.append("claves de cada serie distintas")
    if tabla_csv["encabezados"][:3] != tabla_xlsx["encabezados"][:3]:
        dif.append(f"primeros encabezados: {tabla_csv['encabezados'][:3]} | "
                   f"{tabla_xlsx['encabezados'][:3]}")
    for nombre, t in (("CSV", tabla_csv), ("tabulado", tabla_xlsx)):
        if any(len(f) != len(t["encabezados"]) for f in t["filas"]):
            dif.append(f"filas del {nombre} con otro ancho que sus encabezados")
    return dif


def _series_tabulado(resultados):
    """{(índice, código): (tabla, serie)} de los resultados de tablas_emim."""
    salida = {}
    for indice, r in resultados.items():
        for s in r["series"]:
            salida[(indice, lector.normalizar_codigo(s["nombre"]))] = (r["tabla"], s)
    return salida


def comparar_industria(tabulado, industria):
    print(f"\n=== {industria}: tabulado contra la copia CSV de sus IQY")
    codigos = codigos_industria(industria)
    if codigos is None:
        print(f"  ERROR: «{industria}» no está en motores/catalogo_industrias.py.")
        return
    if not es_manufactura(codigos):
        print(f"  Códigos {codigos}: no son manufactura (31-33); la EMIM no la cubre.")
        return
    copias, omitidos = copias_emim(industria)
    print(f"  Códigos del catálogo: {codigos} (se agrega {SECTOR})")
    for o in omitidos:
        print(f"  Copia que no se compara: {o}")
    if not copias:
        print("  No hay copia CSV de la EMIM para esta industria: solo se reporta el tabulado.")
    codigos_iqy = [c for _i, _r, _f, t in copias for c in map(_codigo_iqy, t["series"]) if c]
    pedidos = [SECTOR] + codigos + [c for c in codigos_iqy if c not in codigos and c != SECTOR]
    resultados = lector.tablas_emim(tabulado, pedidos)
    del_tabulado = _series_tabulado(resultados)
    primera = next((r["tabla"] for r in resultados.values() if r["tabla"]), None)

    print("\n  1. Estructura")
    for iqy, ruta, fecha, tabla in copias:
        print(f"     Copia leída (sin descargar): {ruta.name} (datos del {fecha}; IQY {iqy.name}, "
              f"{tabla['claves_esperadas']} claves, {len(tabla['series'])} series)")
        dif = _estructura(tabla, primera) if primera else ["el tabulado no dio ninguna tabla"]
        print("     Misma estructura que la tabla del tabulado (claves de la tabla y de cada "
              "serie, encabezados Periodos, Marca y Área geográfica, ancho de las filas): "
              + ("sí" if not dif else "NO: " + "; ".join(dif)))
    print("     Claves del resultado completo iguales a obtener_serie: lo comprueba "
          "test_lector_emim_xlsx (test_misma_estructura_que_el_camino_csv), sin internet.")

    print("\n  2. Series del IQY contra el tabulado, mes por mes en los meses comunes")
    emparejadas = set()
    for iqy, _ruta, _fecha, tabla in copias:
        for s in tabla["series"]:
            if EMIM_EN_RUTA not in _norm(s["encabezado"]):
                continue
            codigo = _codigo_iqy(s)
            vals_csv = _valores(tabla, s)
            etiqueta = f"{_concepto_iqy(s)[:70]} | {codigo} ({s['unidad']})"
            candidatas = []
            for (indice, c), (t2, s2) in del_tabulado.items():
                if c != codigo or _unidad_norm(s2["unidad"]) != _unidad_norm(s["unidad"]):
                    continue
                vals_x = _valores(t2, s2)
                comunes = [p for p in vals_csv if vals_csv[p] is not None
                           and vals_x.get(p) is not None]
                difs = [abs(vals_csv[p] - vals_x[p]) for p in comunes]
                n_dif = sum(1 for d in difs if d > TOLERANCIA)
                candidatas.append((n_dif, max(difs, default=0.0), indice, comunes, difs))
            if not candidatas:
                print(f"     - {etiqueta}: sin serie del tabulado con ese código y esa unidad")
                continue
            n_dif, maxd, indice, comunes, difs = min(candidatas, key=lambda x: (x[0], x[1]))
            rango = f"{comunes[0]} a {comunes[-1]}" if comunes else "sin meses comunes"
            if comunes and n_dif == 0:
                emparejadas.add((indice, codigo))
                print(f"     - {etiqueta}: IDÉNTICA a «{indice}» en {len(comunes)} de "
                      f"{len(comunes)} meses comunes ({rango})")
            else:
                ej = [(p, vals_csv[p], _valores(*del_tabulado[(indice, codigo)])[p])
                      for p, d in zip(comunes, difs) if d > TOLERANCIA][:3]
                print(f"     - {etiqueta}: DISTINTA de las {len(candidatas)} del tabulado con ese "
                      f"código; la más cercana, «{indice}», difiere en {n_dif} de {len(comunes)} "
                      f"meses comunes ({rango}), hasta {maxd:.1f} puntos. "
                      f"Ejemplos (mes, IQY, tabulado): {ej}")

    print("\n  3. Último periodo")
    for iqy, _ruta, _fecha, tabla in copias:
        f = tabla["filas"][-1]
        print(f"     IQY {iqy.stem}: {f[0]} {f[1]}".rstrip())
    for indice, r in resultados.items():
        print(f"     Tabulado, «{indice}»: {r['ultimo_periodo']} (marca vacía)")

    print("\n  4. Series del tabulado con códigos de la industria y sin pareja en los IQY")
    for indice, r in resultados.items():
        sin = [lector.normalizar_codigo(s["nombre"]) for s in r["series"]
               if (indice, lector.normalizar_codigo(s["nombre"])) not in emparejadas
               and lector.normalizar_codigo(s["nombre"]) in [SECTOR] + codigos]
        no_pub = [c for c in codigos if (indice, c) not in del_tabulado]
        print(f"     «{indice}»: solo en el tabulado {sin}; no publicados {no_pub}")

    print("\n  5. Variación anual: publicada por el tabulado contra calculada con sus índices")
    for indice, r in resultados.items():
        for s in r["series"]:
            codigo = lector.normalizar_codigo(s["nombre"])
            if codigo not in [SECTOR] + codigos:
                continue
            v = comparar_variaciones(tabulado, indice, codigo, _valores(r["tabla"], s))
            u = v["ultimo"]
            ult = (f"último {u[0]}: índice {u[1]} contra {u[2]}, calculada {u[3]}, publicada "
                   f"{u[4]}" if u else "sin mes comparable")
            print(f"     - «{indice[:45]}» {codigo}: {v['comparables']} comparables, "
                  f"{v['iguales']} iguales, {len(v['distintas'])} distintas"
                  + (f" (hasta {v['max_dif']})" if v["distintas"] else "")
                  + f"; {v['solo_publicada']} solo publicadas (falta el mismo mes del año "
                  f"anterior en el tabulado); {ult}")
            for d in v["distintas"][:MAX_EJEMPLOS]:
                print(f"         {d[0]}: índice {d[1]} contra {d[2]}, calculada {d[3]}, "
                      f"publicada {d[4]}")

    print("\n  6. Avisos")
    vistos = []
    for _iqy, ruta, _fecha, tabla in copias:
        for a in tabla["avisos"]:
            if a not in vistos:
                vistos.append(a)
                print(f"     IQY {ruta.name}: {a}")
    for r in resultados.values():
        for a in r["avisos"]:
            if a not in vistos:
                vistos.append(a)
                print(f"     {a[:300]}")


def cobertura(tabulado):
    archivo, nombres = industrias_parametros()
    if archivo is None:
        print("\nERROR: no hay datos/Parametros*.xlsx; no se sabe qué industrias revisar.")
        return
    print(f"\n=== Cobertura del tabulado ({tabulado['archivo']}, hoja {tabulado['hoja']}; meses "
          f"publicados {tabulado['periodos'][0]} a {tabulado['periodos'][-1]}, "
          f"{len(tabulado['periodos'])} meses)")
    print(f"Industrias de {archivo.name}: {len(nombres)}")
    manufactureras, fuera = [], []
    for n in nombres:
        cods = codigos_industria(n)
        (manufactureras if es_manufactura(cods) else fuera).append((n, cods))
    print(f"Manufactureras (todos sus códigos en 31, 32 o 33): {len(manufactureras)}. "
          f"No manufactureras (la EMIM no las cubre): "
          f"{', '.join(f'{n} {c}' for n, c in fuera)}")
    solo_catalogo = [k for k in catalogo_industrias.CATALOGO if k not in nombres]
    if solo_catalogo:
        print(f"En el catálogo pero no en {archivo.name} (no se revisan): {solo_catalogo}")
    indices = tabulado["indices"]
    print("Índices: " + "; ".join(f"[{k}] {i}" for k, i in enumerate(indices, 1)))
    print("Cada celda: meses con dato · último mes con dato; «no» = el tabulado no publica ese "
          "código en ese índice.\n")
    print("| Industria | Código | Descripción | " + " | ".join(f"[{k}]" for k in
                                                              range(1, len(indices) + 1)) + " |")
    print("|---|---|---|" + "---|" * len(indices))
    totales = {"comparables": 0, "iguales": 0, "distintas": [], "max_dif": Decimal("0")}

    def fila(industria, codigos):
        resultados = lector.tablas_emim(tabulado, codigos)
        del_tab = _series_tabulado(resultados)
        publicados = []
        for c in codigos:
            celdas, desc = [], ""
            for indice in indices:
                par = del_tab.get((indice, c))
                if par is None:
                    celdas.append("no")
                    continue
                tabla, s = par
                desc = s["nombre"][len(c):].strip()
                vals = _valores(tabla, s)
                con = [p for p, v in vals.items() if v is not None]
                celdas.append(f"{len(con)} · {con[-1]}" if con else "0")
                v = comparar_variaciones(tabulado, indice, c, vals)
                totales["comparables"] += v["comparables"]
                totales["iguales"] += v["iguales"]
                totales["distintas"].extend((industria, c, indice) + d for d in v["distintas"])
                totales["max_dif"] = max(totales["max_dif"], v["max_dif"])
            if desc:
                publicados.append(c)
            print(f"| {industria} | {c} | {desc or '(no publicado)'} | " + " | ".join(celdas) + " |")
        return publicados

    fila("(todas)", [SECTOR])
    resumen = []
    for n, cods in manufactureras:
        pub = fila(n, cods)
        faltan = [c for c in cods if c not in pub]
        resumen.append(f"{n}: {len(pub)} de {len(cods)} códigos publicados"
                       + (f" (faltan {', '.join(faltan)})" if faltan else ""))
    print("\nResumen por industria:")
    for linea in resumen:
        print(f"  {linea}")
    print(f"\nVariación anual en todas las celdas de la tabla: {totales['comparables']} meses "
          f"comparables, {totales['iguales']} iguales, {len(totales['distintas'])} distintas"
          + (f" (hasta {totales['max_dif']} puntos)" if totales["distintas"] else "") + ".")
    for d in totales["distintas"][:15]:
        print(f"  {d[0]} {d[1]} «{d[2][:40]}» {d[3]}: índice {d[4]} contra {d[5]}, calculada "
              f"{d[6]}, publicada {d[7]}")
    if len(totales["distintas"]) > 15:
        print(f"  … y {len(totales['distintas']) - 15} más.")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")    # consolas de Windows sin UTF-8
    ap = argparse.ArgumentParser(description="Compara el tabulado EMIM en Excel con la copia "
                                             "CSV de los IQY (solo lectura).")
    ap.add_argument("tabulado", help="ruta al libro del tabulado de la EMIM (.xlsx)")
    ap.add_argument("--industria", action="append", default=[],
                    help="industria del catálogo a comparar (se puede repetir)")
    ap.add_argument("--cobertura", action="store_true",
                    help="tabla de cobertura de las industrias manufactureras")
    ap.add_argument("--hoja", help="nombre de la hoja (por omisión, la que tenga los encabezados)")
    args = ap.parse_args()
    if not args.industria and not args.cobertura:
        ap.error("indica --industria NOMBRE, --cobertura o los dos.")
    try:
        tabulado = lector.leer_tabulado(args.tabulado, args.hoja)
    except (OSError, ValueError) as e:
        raise SystemExit(f"ERROR: {e}")
    print(f"Tabulado: {tabulado['archivo']}, hoja {tabulado['hoja']}; consulta del "
          f"{tabulado['descarga']}; {len(tabulado['indices'])} índices; "
          f"{len(tabulado['series'])} series Dato; meses {tabulado['periodos'][0]} a "
          f"{tabulado['periodos'][-1]} (sin publicar: {tabulado['periodos_sin_publicar']})")
    for industria in args.industria:
        comparar_industria(tabulado, catalogo_industrias.ALIASES.get(industria, industria))
    if args.cobertura:
        cobertura(tabulado)


if __name__ == "__main__":
    main()
