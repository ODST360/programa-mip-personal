#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
ejecutar_series.py — PASO 1b: series del INEGI por industria (EQUIPO EXCEL)
==========================================================================
Cinco familias: la mensual (EMIM, INPC e INPP, páginas 5, 76 y 92 a 95 de la maqueta VF de
Calzado; 2 nov 2026), el PIB trimestral (S1 y S2, páginas 4 y 6), el ranking de las ramas
manufactureras (S3, página 7; 30 nov 2026), los puestos de trabajo y la remuneración media
anual (S7 y S8, páginas 75 y 90; 9 dic 2026) y las remuneraciones medias mensuales de la EMIM
(S6, página 91; 9 dic 2026). Se llama
ejecutar_series.py (decisión del 3 nov 2026): no series_inegi.py, que al importar chocaría
con el núcleo motores/series_inegi.py.

Para cada industria que ya tiene resultados del paso 1 (`resultados/<Industria>/
Indicadores_CE/` o, sin Censos, su Excel MIP; ninguna familia lee Censos), corre:
    motores/series_mensuales.py   recorta los archivos comunes de datos/series/comunes/ a la
                                  industria y calcula las cifras de las oraciones
    motores/series_pib.py         lo mismo para el PIB trimestral (S1 y S2)
    motores/series_scnm.py        el ranking de las ramas manufactureras (S3) y los puestos de
                                  trabajo y la remuneración media anual (S7 y S8)
    motores/series_s6.py          las remuneraciones medias mensuales de la EMIM (S6)
    motores/excel_series.py       escribe resultados/<Industria>/Series/
                                  Series_<industria>_Resultados.xlsx (lo lee el Word)
    motores/graficas_series.py    dibuja los PNG en resultados/<Industria>/Series/graficas/
y cierra con un RESUMEN como el de ejecutar.py. El cálculo vive en motores/; este programa
solo elige industrias, llama a esos módulos y muestra en consola lo que devuelven.

DE DÓNDE SALEN LOS DATOS
    Por omisión NO consulta al INEGI: usa los archivos que ya están en datos/series/comunes/
    (el tabulado de la EMIM y la copia CSV más reciente de cada IQY) y no escribe nada ahí.
    Con --actualizar consulta al INEGI cada IQY una sola vez por corrida (con la primera
    industria; las demás usan esa misma descarga) y guarda las copias nuevas en una carpeta
    NUEVA de cada corrida, resultados/series_descargas/<AAAA-MM-DD_HHMMSS>/: nunca en datos/
    (CLAUDE.md) y nunca encima de otra copia. La hoja Validacion de cada libro dice qué
    archivo, qué copia y de qué fecha son los datos de cada hoja.
    Antes de empezar revisa que en datos/series/comunes/ haya un solo archivo por cada
    patrón (issue #88): con dos, series_mensuales elegiría uno por orden alfabético sin
    avisar, así que el programa se detiene y pide dejar solo el vigente.

Uso, desde la raíz del proyecto (en Windows se escribe python):
    python ejecutar_series.py                 con las copias de datos/series/comunes/
    python ejecutar_series.py --actualizar    consulta al INEGI (necesita internet)
"""
import sys
from datetime import datetime
from pathlib import Path

AQUI = Path(__file__).resolve().parent
sys.path.insert(0, str(AQUI / "motores"))
import consola as con  # noqa: E402  (compartido: solo presenta mensajes)
import catalogo_industrias as catalogo  # noqa: E402
import excel_series as es  # noqa: E402
import graficas_series as gs  # noqa: E402
import series_mensuales as sm  # noqa: E402
import series_pib as sp  # noqa: E402
import series_scnm as ss  # noqa: E402
import series_s6 as s6  # noqa: E402

RESULTADOS = AQUI / "resultados"
DESCARGAS = RESULTADOS / "series_descargas"
# Patrones de los archivos comunes que leen las familias (series_mensuales.py, series_pib.py y
# series_scnm.py; todas leen de la misma carpeta, datos/series/comunes/).
PATRONES_COMUNES = (sm.PATRON_EMIM_INDICES, sm.PATRON_INPC, sm.PATRON_INPP,
                    sp.PATRON_PIB_CONSTANTES, sp.PATRON_PIB_CORRIENTES, sp.PATRON_VAB_TOTAL, ss.PATRON_S3,
                    ss.PATRON_S7, ss.PATRON_S8, s6.PATRON_EMIM_DEPENDIENTE)


def familia_mensual(clave, carpeta_copias, solo_copias):
    return sm.series_mensuales(clave, carpeta_copias=carpeta_copias, solo_copias=solo_copias)


def familia_pib(clave, carpeta_copias, solo_copias):
    return sp.series_pib(clave, carpeta_copias=carpeta_copias, solo_copias=solo_copias)


def familia_ranking(clave, carpeta_copias, solo_copias):
    return ss.series_scnm(clave, carpeta_copias=carpeta_copias, solo_copias=solo_copias)


def familia_puestos(clave, carpeta_copias, solo_copias):
    return ss.series_puestos_remuneraciones(clave, carpeta_copias=carpeta_copias, solo_copias=solo_copias)


def familia_s6(clave, carpeta_copias, solo_copias):
    return s6.series_s6(clave, carpeta_copias=carpeta_copias, solo_copias=solo_copias)


# PUNTO DE EXTENSIÓN. Cada familia es (nombre para la consola, módulo, función). La función
# recibe la clave del catálogo, la carpeta de copias y solo_copias, y devuelve un diccionario
# con la forma de series_mensuales.series_mensuales: industria, nombre_editorial,
# codigo_industria, clases, hojas, oraciones, validacion, avisos y archivos_faltantes.
# La familia mensual va primero: juntar() toma de la primera los datos de la industria
# (nombre, código y clases), y series_pib y series_scnm no devuelven clases. S3, ranking de
# las ramas, está en motores/series_scnm.py desde el 30 nov 2026, y S7 y S8 desde el 9 dic 2026
# (series_puestos_remuneraciones). S8 lee la copia del INPC de S9: la familia mensual va antes,
# así con --actualizar S8 usa el INPC que la mensual acaba de bajar. S6 (remuneraciones medias de
# la EMIM, página 91) está en motores/series_s6.py desde el 9 dic 2026 y lee la misma copia del
# INPC; su hoja la escribía vacía la familia mensual, que ya no lo hace (juntar() se queda con la
# primera familia que escribe una hoja).
# juntar() suma sus hojas, oraciones, Validacion y avisos, y excel_series.escribir pone las
# hojas en el orden del contrato (excel_series.ORDEN_HOJAS). Si una familia también necesita
# archivos comunes, sus patrones se agregan a PATRONES_COMUNES.
FAMILIAS = (
    ("familia mensual (EMIM, INPC e INPP)", "motores/series_mensuales.py", familia_mensual),
    ("PIB trimestral (S1 y S2)", "motores/series_pib.py", familia_pib),
    ("ranking de las ramas manufactureras (S3)", "motores/series_scnm.py", familia_ranking),
    ("puestos de trabajo y remuneración media anual (S7 y S8)", "motores/series_scnm.py", familia_puestos),
    ("remuneraciones medias mensuales de la EMIM (S6)", "motores/series_s6.py", familia_s6),
)


# ------------------------------------------------------------------ industrias y archivos
def industrias(raiz=None):
    """[(carpeta de resultados, clave del catálogo)] de las industrias con resultados del
    paso 1, y las carpetas que el catálogo no reconoce.

    Ninguna familia de series lee Censos: todas toman de la industria solo su clave del
    catálogo (códigos SCIAN) y leen datos/series/comunes/. Por eso una industria sin base de
    Censos también entra (14 dic 2026): basta con que tenga resultados del paso 1 en
    cualquiera de estas carpetas, en este orden:
        resultados/<Industria>/Indicadores_CE/      opción 1 o 3 de ejecutar.py
        resultados/<Industria>/MIP/                 opción 3, industria sin Censos
        resultados/MIP_por_industria/<industria>/   opción 2 (solo MIP), con su MIP_*_Resultados.xlsx
    Las series van a <esa carpeta>/Series/, donde el Word las busca junto al Excel MIP
    (word/series.py). Si una industria aparece en más de una, se queda la primera."""
    raiz = Path(raiz) if raiz else RESULTADOS
    pares, sin_clave, vistas = [], [], set()
    if not raiz.is_dir():
        return pares, sin_clave
    hijas = sorted(p for p in raiz.iterdir() if p.is_dir())
    solo_mip = raiz / "MIP_por_industria"
    candidatas = ([p for p in hijas if (p / "Indicadores_CE").is_dir()]
                  + [p for p in hijas if (p / "MIP").is_dir() and not (p / "Indicadores_CE").is_dir()]
                  + (sorted(p for p in solo_mip.iterdir() if p.is_dir() and any(p.glob("MIP_*_Resultados.xlsx")))
                     if solo_mip.is_dir() else []))
    for carpeta in candidatas:
        nombre = catalogo.clave(carpeta.name)   # sin acentos, NFC o NFD (catalogo.clave)
        if catalogo.obtener(nombre) is None:
            sin_clave.append(carpeta.name)
            continue
        clave = catalogo.ALIASES.get(nombre, nombre)
        if clave not in vistas:
            vistas.add(clave)
            pares.append((carpeta, clave))
    return pares, sin_clave


def archivos_repetidos(carpeta=None):
    """{patrón: [archivos]} de los patrones que tienen más de un archivo en la carpeta de
    archivos comunes (issue #88). Vacío si todo está bien."""
    carpeta = Path(carpeta) if carpeta else sm.COMUNES
    repetidos = {}
    for patron in PATRONES_COMUNES:
        hallados = sorted(p.name for p in carpeta.glob(patron))
        if len(hallados) > 1:
            repetidos[patron] = hallados
    return repetidos


def carpeta_descargas(momento, raiz=None):
    """Carpeta nueva de esta corrida para las copias de --actualizar. Si ya existe (dos
    corridas en el mismo segundo), se le agrega un número: nunca se reutiliza una."""
    base = (Path(raiz) if raiz else DESCARGAS) / momento.strftime("%Y-%m-%d_%H%M%S")
    carpeta, k = base, 2
    while carpeta.exists():
        carpeta = base.with_name(f"{base.name}_{k}")
        k += 1
    return carpeta


def juntar(resultados, nombres_modulos):
    """Un solo diccionario con las hojas, oraciones, Validacion, avisos y archivos que faltan
    de todas las familias. Los datos de la industria (nombre, código, clases) son los de la
    primera. Una hoja que dos familias escriben se avisa y se queda la primera."""
    junto = dict(resultados[0], hojas=dict(resultados[0]["hojas"]), oraciones=list(resultados[0]["oraciones"]),
                 validacion=list(resultados[0]["validacion"]), avisos=list(resultados[0]["avisos"]),
                 archivos_faltantes=list(resultados[0].get("archivos_faltantes", [])),
                 familias=list(nombres_modulos))
    for r in resultados[1:]:
        for hoja, datos in r["hojas"].items():
            if hoja in junto["hojas"]:
                junto["avisos"].append(f"{hoja}: dos familias escriben esta hoja; se queda la primera")
            else:
                junto["hojas"][hoja] = datos
        junto["oraciones"] += r["oraciones"]
        junto["validacion"] += r["validacion"]
        junto["avisos"] += r["avisos"]
        junto["archivos_faltantes"] += [a for a in r.get("archivos_faltantes", [])
                                        if a not in junto["archivos_faltantes"]]
    return junto


# ------------------------------------------------------------------ una industria
def _corta(ruta):
    """La ruta desde la raíz del proyecto, si está dentro; si no, completa."""
    try:
        return Path(ruta).relative_to(AQUI)
    except ValueError:
        return Path(ruta)


def procesar(carpeta, clave, carpeta_copias=None, solo_copias=True):
    """Corre las familias, escribe el libro y dibuja los PNG de una industria. Muestra en
    consola lo que pasó y devuelve (estado, texto del RESUMEN, archivos que faltan)."""
    resultados = [funcion(clave, carpeta_copias, solo_copias) for _n, _m, funcion in FAMILIAS]
    r = juntar(resultados, [modulo for _n, modulo, _f in FAMILIAS])
    ruta = es.escribir(r, carpeta / "Series" / es.nombre_archivo(carpeta.name.lower()))
    generados, avisos_png, _datos = gs.generar_graficas_series(ruta)
    con.ok(f"Excel de series: {_corta(ruta)}")
    con.ok(f"Gráficas: {len(generados)} PNG en Series/graficas/")
    for v in r["validacion"]:
        origen = v.get("copia") or v.get("archivo") or "sin archivo"
        con.nota(f"{v['hoja']}: {v.get('estado')}; datos del {v.get('fecha_datos') or 's/f'} ({Path(str(origen)).name})")
    # Un aviso del mismo archivo sale una vez por hoja que lo lee (S4 y S5 leen el mismo
    # tabulado): en consola va una sola vez. La hoja Validacion los guarda todos.
    avisos = list(dict.fromkeys(r["avisos"] + avisos_png))
    for aviso in avisos:
        con.aviso(aviso)
    con_datos = [h for h, d in r["hojas"].items() if d.get("tabla") is not None]
    sin_datos = [(h, d.get("motivo") or "sin motivo") for h, d in r["hojas"].items() if d.get("tabla") is None]
    partes = [f"{len(con_datos)} hojas con datos ({', '.join(con_datos) or 'ninguna'})"]
    partes += [f"Sin datos: {h} ({motivo})" for h, motivo in sin_datos]
    partes.append(f"{len(generados)} PNG")
    n_avisos = len(avisos)
    partes.append(f"{n_avisos} avisos" if n_avisos else "sin avisos")
    estado = "aviso" if (sin_datos or n_avisos or r["archivos_faltantes"]) else "ok"
    return estado, " | ".join(partes), r["archivos_faltantes"]


# ------------------------------------------------------------------ programa
def elegir(pares):
    con.seccion("¿Qué industria quieres procesar?")
    print("  0) TODAS")
    for i, (carpeta, _clave) in enumerate(pares, 1):
        print(f"  {i}) {carpeta.name}")
    resp = con.pregunta("Escribe el número (o Enter para TODAS): ", "")
    if resp in ("", "0"):
        return pares
    if resp.isdigit() and 1 <= int(resp) <= len(pares):
        return [pares[int(resp) - 1]]
    for par in pares:
        if par[0].name.lower() == resp.lower():
            return [par]
    con.aviso(f"Opción '{resp}' no reconocida; se procesarán TODAS.")
    return pares


def main(argv=None):
    argv = sys.argv[1:] if argv is None else argv
    actualizar = "--actualizar" in argv
    con.portada("SERIES DEL INEGI POR INDUSTRIA (PIB, ranking, EMIM, puestos, remuneraciones, INPC e INPP)",
                None, None,
                "paso 1b: python ejecutar_series.py")
    print()
    pares, sin_clave = industrias()
    if not pares:
        con.error("No hay industrias con resultados del paso 1 (resultados/<Industria>/Indicadores_CE/ o MIP/, "
                  "o resultados/MIP_por_industria/<industria>/). Corre primero: python ejecutar.py")
        return 1
    if sin_clave:
        con.aviso("Carpetas de resultados/ que el catálogo de industrias no reconoce (se omiten): "
                  + ", ".join(sin_clave))
    repetidos = archivos_repetidos()
    if repetidos:
        con.error("En datos/series/comunes/ hay más de un archivo para el mismo dato; el programa no "
                  "elige uno a ciegas (issue #88). Deja solo el vigente y vuelve a correr:")
        for patron, archivos in repetidos.items():
            con.nota(f"{patron}: {', '.join(archivos)}")
        return 1
    if actualizar:
        copias = carpeta_descargas(datetime.now())
        con.nota(f"Se consultará al INEGI; las copias nuevas van a {copias} (nunca a datos/).", sangria=3)
    else:
        copias = None
        con.nota("Sin consultar al INEGI: se usan los archivos de datos/series/comunes/ "
                 "(para traer datos nuevos: python ejecutar_series.py --actualizar).", sangria=3)

    elegidas = elegir(pares)
    resumen, faltantes = [], []
    for i, (carpeta, clave) in enumerate(elegidas, 1):
        t0 = con.nivel(i, len(elegidas), carpeta.name)
        # Con --actualizar solo la primera industria consulta al INEGI; las demás leen la
        # copia de esta corrida (misma descarga, sin volver a consultar ni reescribirla).
        solo_copias = not (actualizar and i == 1)
        if not (carpeta / "Indicadores_CE").is_dir():
            con.aviso(f"{carpeta.name}: sin Indicadores_CE/ (no hay base de Censos); las series no la "
                      "necesitan y se generan igual")
        try:
            estado, texto, falta = procesar(carpeta, clave, copias, solo_copias)
            faltantes += [f for f in falta if f not in faltantes]
        except Exception as e:                       # una industria que falla no detiene a las demás
            con.error(f"{carpeta.name}: no se pudo generar el Excel de series: {type(e).__name__}: {e}")
            estado, texto = "error", f"ERROR: {type(e).__name__}: {e}"
        resumen.append((carpeta.name, estado, texto))
        con.fin_nivel(t0)

    for nombre in faltantes:                         # cómo conseguir cada archivo que falta
        con.tarjeta_insumo(nombre, sm.INSTRUCCIONES, sm.COMUNES)
    con.completo(len(elegidas))
    con.resumen(resumen, f"RESUMEN DE LAS SERIES ({len(resumen)} industrias)")
    con.nota(f"Resultados en: {RESULTADOS}", sangria=3)
    if not any(e == "error" for _n, e, _t in resumen):
        con.nota("Siguiente paso: python reporte_mip.py  (genera los Word)", sangria=3)
    return 1 if any(e == "error" for _n, e, _t in resumen) else 0


if __name__ == "__main__":
    sys.exit(main())
