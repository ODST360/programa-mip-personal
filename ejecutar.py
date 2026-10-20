# -*- coding: utf-8 -*-
"""
EJECUTAR — Censos Económicos + Matriz Insumo-Producto (INEGI)
=============================================================
Único punto de entrada del proyecto. Para usarlo:

    python3 ejecutar.py

No hay nada que configurar: los archivos de entrada se detectan solos.
La carpeta del proyecto se organiza así:

  ejecutar.py      <- este archivo (lo único que se corre)
  datos/           <- Excel de entrada (VariablesCE*, MIP18*, Parametros*)
  resultados/      <- todo lo que genera el programa
  motores/         <- código interno (no hace falta tocarlo)

Al correr muestra un menú:
  1) Indicadores CE      12 Excel + validación + ZIP por industria
  2) MIP por industria   pregunta qué industria del Parametros correr (TODAS o una)
  3) Paquete CE + MIP    (recomendado) ambas cosas + ZIP integrado por industria

Si falta la matriz MIP genera solo la parte CE y lo avisa (no truena).
"""

import os
import re
import shutil
import sys
import zipfile
from datetime import datetime
from pathlib import Path

# El programa usa f-strings y pathlib: con Python viejo fallaría con un error
# incomprensible, así que se avisa aquí, antes de tocar nada.
if sys.version_info < (3, 8):
    print("ERROR: este programa necesita Python 3.8 o superior "
          f"(el que estás usando es {sys.version.split()[0]}).")
    print("       Descárgalo de https://www.python.org/downloads/ y vuelve a correr.")
    sys.exit(1)


AQUI = Path(__file__).resolve().parent
DATOS = AQUI / "datos"
RESULTADOS = AQUI / "resultados"

# ---------------------------------------------------------------------
# OPCIONES AVANZADAS (rara vez se tocan; el resto es automático)
# ---------------------------------------------------------------------
# Nivel de la MIP: "AUTO" usa el más desagregado disponible (Clase si hay,
# si no Rama, si no Subsector). También admite "Clase", "Rama" o "Subsector".
NIVEL_MIP = "AUTO"

# Equivalencias entre códigos SCIAN 2023 y los de la MIP 2018. Sirve para
# reasignar un código nuevo a la columna del código anterior, cuando la
# equivalencia esté aprobada. Ejemplo (hoy NO aplicado, ver CLASES_SIN_MIP):
# EQUIVALENCIAS_MIP = {"312144": "312142", "312145": "312142"}
EQUIVALENCIAS_MIP = {}

# Clases SCIAN 2023 que todavía NO tienen columna propia en la MIP 2018.
# Decisión del tutor (ago 2026): de esas industrias se entregan los indicadores
# de Censos Económicos y la MIP queda PENDIENTE; no se calcula con un código
# sustituto ni se genera un Excel MIP vacío. Cuando el INEGI publique la matriz
# con SCIAN 2023 —o se apruebe una equivalencia arriba— basta con quitar el
# código de esta lista para que la MIP se genere sin tocar nada más.
CLASES_SIN_MIP = {
    "312144": "Elaboración de tequila (SCIAN 2023)",
    "312145": "Elaboración de mezcal (SCIAN 2023)",
}
# ---------------------------------------------------------------------

os.chdir(AQUI)
sys.path.insert(0, str(AQUI / "motores"))


def _importar(nombre):
    """Importa un motor distinguiendo 'archivo ausente' de 'error interno'."""
    if not (AQUI / "motores" / f"{nombre}.py").exists():
        print(f"ERROR: no existe motores/{nombre}.py en: {AQUI / 'motores'}")
        sys.exit(1)
    try:
        return __import__(nombre)
    except Exception as e:
        print(f"ERROR al cargar motores/{nombre}.py (el archivo SÍ está; el problema es interno):")
        print(f"   {type(e).__name__}: {e}")
        if isinstance(e, ModuleNotFoundError):
            faltante = str(e).split("'")[1] if "'" in str(e) else "la librería"
            pip_name = "python-docx" if faltante == "docx" else faltante
            print("   Solución: instalar la librería en ESTE Python:")
            print(f"   {sys.executable} -m pip install --user {pip_name}")
        sys.exit(1)


ce = _importar("generar_indicadores_SELECTOR")
mpi = _importar("mip_por_industria")

from openpyxl import load_workbook


# ---------------------------------------------------------------------
# Detección automática de archivos en datos/
# ---------------------------------------------------------------------
def _norm(s):
    return re.sub(r"[\s_\-()]+", "", str(s).lower())


def _buscar(prefijo):
    """Excel de datos/ cuyo nombre normalizado empieza con el prefijo."""
    if not DATOS.exists():
        return []
    return sorted(f for f in DATOS.glob("*.xlsx")
                  if _norm(f.name).startswith(_norm(prefijo)) and not f.name.startswith("~$"))


def _elegir_entre(cands, pregunta):
    """Si hay varios candidatos, pregunta cuál usar (Enter = 1)."""
    if len(cands) == 1:
        return cands[0]
    print(f"\n{pregunta}")
    for i, c in enumerate(cands, 1):
        print(f"  {i}) {c.name}")
    try:
        resp = input("Escribe el número (Enter = 1): ").strip()
    except (EOFError, OSError):
        resp = ""
    idx = int(resp) - 1 if resp.isdigit() and 1 <= int(resp) <= len(cands) else 0
    print(f"[ARCHIVO] Usando: {cands[idx].name}")
    return cands[idx]


def detectar_archivos_ce():
    """Detecta TODOS los VariablesCE*.xlsx de datos/ y los devuelve juntos.

    Pedido de la responsable del proyecto (ago 2026): el usuario ya NO elige entre bases
    (esa pregunta enredaba); las bases se procesan unificadas y el menú
    de industrias muestra la unión de las hojas de todas."""
    cands = _buscar("VariablesCE")
    if not cands:
        print(f"ERROR: no hay ningún Excel de variables CE (VariablesCE*.xlsx) en {DATOS}/")
        print("       Copia ahí tu archivo de variables y vuelve a correr.")
    return cands


def detectar_mip():
    """Matriz MIP unificada: prefiere el nombre con 'completa'."""
    cands = _buscar("MIP")
    if not cands:
        return None
    for c in cands:
        if "completa" in _norm(c.name):
            return c
    return cands[0]


def elegir_parametros():
    """Detecta los Parametros*.xlsx; si hay varios (bases distintas), pregunta cuál usar."""
    cands = _buscar("Parametros")
    if not cands:
        return None
    return _elegir_entre(cands, "¿Qué archivo de parámetros (industrias MIP) quieres usar?")


# ---------------------------------------------------------------------
# Menús
# ---------------------------------------------------------------------
def menu_modo():
    print("\n¿Qué quieres generar?")
    print("  1) Indicadores CE (12 Excel por industria)")
    print("  2) MIP por industria (según el archivo de parámetros)")
    print("  3) Paquete completo CE + MIP")
    try:
        resp = input("Escribe el número (Enter = 3): ").strip()
    except (EOFError, OSError):
        resp = ""
    return resp if resp in ("1", "2", "3") else "3"


def elegir_hojas(hojas):
    print("\n¿Qué industria quieres procesar?")
    print("  0) TODAS")
    for i, h in enumerate(hojas, 1):
        print(f"  {i}) {h}")
    try:
        resp = input("Escribe el número (o Enter para TODAS): ").strip()
    except (EOFError, OSError):
        resp = ""
    if resp in ("", "0"):
        return hojas
    if resp.isdigit() and 1 <= int(resp) <= len(hojas):
        return [hojas[int(resp) - 1]]
    for h in hojas:
        if h.strip().lower() == resp.lower():
            return [h]
    print(f"[AVISO] Opción '{resp}' no reconocida; se procesarán TODAS.")
    return hojas


# ---------------------------------------------------------------------
# Utilidades MIP (nivel SCIAN por códigos presentes en las denominaciones)
# ---------------------------------------------------------------------
NIVEL_DIGITOS = {"Clase": 6, "Rama": 4, "Subsector": 3}


def codigos_por_nivel(blocks):
    """Códigos SCIAN por nivel presentes en las denominaciones de los bloques."""
    out = {n: [] for n in NIVEL_DIGITOS}
    vistos = {n: set() for n in NIVEL_DIGITOS}
    for b in blocks:
        d = b["denom_source"]
        m = re.search(r"\b(\d{3,6})\b", d)
        if not m:
            continue
        cod = m.group(1)
        nivel = {6: "Clase", 4: "Rama", 3: "Subsector"}.get(len(cod))
        if not nivel:
            continue
        if nivel == "Clase":
            eq = EQUIVALENCIAS_MIP.get(cod, cod)
            if eq != cod:
                print(f"[MIP]   equivalencia aplicada: {cod} -> {eq}")
            cod = eq
        if cod in vistos[nivel]:
            continue
        vistos[nivel].add(cod)
        nombre = re.sub(r"^\s*(Clase|Rama|Subsector)\s+\d{3,6}\s*", "", d).strip() or d
        out[nivel].append((cod, nombre))
    return out


def aplicar_equivalencias(registros):
    """Traduce los códigos del archivo de parámetros con EQUIVALENCIAS_MIP y
    elimina duplicados. Con el diccionario vacío (situación actual) no cambia
    nada; existe para que activar una equivalencia funcione igual en el flujo de
    parámetros que en el de Censos Económicos, y para que dos códigos que
    apunten a la misma columna de la MIP no se cuenten dos veces en el agregado
    de la industria."""
    salida, vistos = [], set()
    for cod, *resto in registros:
        eq = EQUIVALENCIAS_MIP.get(cod, cod)
        if eq != cod:
            print(f"    [MIP] equivalencia aplicada: {cod} -> {eq}")
        if eq in vistos:
            print(f"    [MIP] {cod} apunta a la columna {eq}, ya incluida; no se duplica.")
            continue
        vistos.add(eq)
        salida.append((eq, *resto))
    return salida


def separar_pendientes(cods, industria):
    """Aparta los códigos declarados en CLASES_SIN_MIP (aún no publicados en la
    MIP 2018). Devuelve (códigos_utilizables, pendientes) y avisa en pantalla:
    la industria conserva sus indicadores CE y su MIP se reporta como
    PENDIENTE, en vez de fabricar un resultado con un código sustituto."""
    pendientes = [(c, n) for lista in cods.values() for c, n in lista if c in CLASES_SIN_MIP]
    if not pendientes:
        return cods, []
    for c, _ in pendientes:
        print(f"[MIP]   {industria}: la clase {c} ({CLASES_SIN_MIP[c]}) todavía no "
              f"existe en la MIP 2018; queda PENDIENTE (los indicadores CE sí se generan).")
    limpio = {niv: [(c, n) for c, n in lista if c not in CLASES_SIN_MIP]
              for niv, lista in cods.items()}
    return limpio, pendientes


def elegir_nivel(cods):
    """AUTO: el nivel más desagregado con códigos disponibles; fijo: el configurado."""
    if str(NIVEL_MIP).upper() != "AUTO":
        return NIVEL_MIP if cods.get(NIVEL_MIP) else None
    for n in ("Clase", "Rama", "Subsector"):
        if cods.get(n):
            return n
    return None


def zip_paquete(dir_industria, nombre_zip):
    """Empaqueta la carpeta de la industria. Antes de escribir borra cualquier
    PAQUETE_*.zip de una corrida anterior: si el nombre cambió (p. ej. de
    CE_y_MIP a solo_CE porque la MIP quedó pendiente), el paquete viejo se
    quedaría en la carpeta y además entraría DENTRO del nuevo."""
    for viejo in dir_industria.glob("PAQUETE_*.zip"):
        viejo.unlink()
        print(f"[ZIP]   se borró el paquete de una corrida anterior: {viejo.name}")
    ruta = dir_industria / nombre_zip
    with zipfile.ZipFile(ruta, "w", zipfile.ZIP_DEFLATED) as z:
     for f in sorted(dir_industria.rglob("*")):

        if not f.is_file():
            continue

        # 9.38: no incluir CSV de corridas anteriores
        if "CSV" in f.parts:
            continue

        if f.name != nombre_zip:
            z.write(f, f.relative_to(dir_industria))
            return ruta 
    



def _limpiar_mip_obsoleta(dir_ind):
    """Borra dir_ind/MIP/ de una corrida anterior cuando en ESTA la industria no
    genera MIP. Si no, el paquete 'solo_CE' se llevaría adentro los Excel MIP de
    la corrida pasada y se entregarían resultados que ya no corresponden."""
    viejo = dir_ind / "MIP"
    if viejo.exists():
        shutil.rmtree(viejo)
        print(f"[MIP]   {dir_ind.name}: se borró la carpeta MIP/ de una corrida "
              f"anterior (en ésta no se genera MIP para esta industria).")


def _limpiar_mip_plana(salida):
    """Retira los Excel MIP y la carpeta graficas/ que las corridas anteriores
    dejaban SUELTOS en resultados/MIP_por_industria/.

    Hasta el 24 de septiembre de 2026 la opción 2 escribía las 15 industrias en
    esa misma carpeta y todas compartían una sola carpeta graficas/. Como los
    PNG llevan nombre fijo (proveedores.png, origen.png, clientes.png...), cada
    industria borraba los de la anterior y al final solo quedaban los de la
    última procesada: el Word los insertaba en los reportes de TODAS. Ahora cada
    industria tiene su carpeta; lo que quedó suelto se retira para que nadie lo
    entregue por equivocación. Se regenera en esta misma corrida."""
    viejos = sorted(salida.glob("MIP_*_Resultados.xlsx"))
    graficas = salida / "graficas"
    if not viejos and not graficas.exists():
        return
    for f in viejos:
        f.unlink()
    if graficas.exists():
        shutil.rmtree(graficas)
    print(f"[LIMPIEZA] se retiraron {len(viejos)} Excel MIP y la carpeta graficas/ "
          f"que una corrida anterior dejó sueltos en {salida.name}/: ahí todas las "
          f"industrias compartían las mismas imágenes y se sobrescribían entre sí.")
    print("           Desde esta corrida va una carpeta por industria.")


def nombre_paquete(short, estado_mip):
    """El ZIP se llama como lo que de verdad contiene: si la MIP quedó pendiente,
    no se anuncia un contenido que no está."""
    if str(estado_mip).startswith("MIP PENDIENTE"):
        return f"PAQUETE_{short}_solo_CE.zip"
    return f"PAQUETE_{short}_CE_y_MIP.zip"


def generar_mip_industria(dir_ind, blocks):
    """Parte MIP de una industria: (estado_texto). Escribe en dir_ind/MIP/."""
    cods = codigos_por_nivel(blocks)
    cods, pendientes = separar_pendientes(cods, dir_ind.name)
    nivel = elegir_nivel(cods)
    clases = cods.get(nivel, []) if nivel else []
    if not clases:
        _limpiar_mip_obsoleta(dir_ind)
        if pendientes:
            return ("MIP PENDIENTE: la MIP 2018 aún no publica "
                    + ", ".join(c for c, _ in pendientes))
        return f"sin códigos para nivel {NIVEL_MIP} (no aplica)"
    dir_mip = dir_ind / "MIP"
    dir_mip.mkdir(exist_ok=True)
    short = dir_ind.name
    registros = [(cod, nombre, short) for cod, nombre in clases]
    try:
        ruta_mip, unidades, errores = mpi.build_industria(short, registros, str(dir_mip))
        print(f"[MIP]   {short}: nivel {nivel} -> {os.path.basename(ruta_mip)}")
        for e in errores:
            print(f"        [MIP {'AVISO' if str(e).startswith('AVISO:') else 'ERR'}] {e}")
        fallas = mpi.verificar_excel(ruta_mip)
        for f in fallas:
            print(f"        [VERIF] {f}")
        verif = "verificación OK" if not fallas else f"VERIFICACIÓN CON {len(fallas)} FALLAS"
        return f"{os.path.basename(ruta_mip)}: {len(unidades)} unidades, {len(errores)} errores, {verif}"
    except Exception as e:
        print(f"[MIP]   {short}: ERROR {e}")
        return f"ERROR: {e}"


def generar_ce_industria(dir_ind, blocks, industry, short):
    """Parte CE de una industria: corre el motor dentro de dir_ind/Indicadores_CE/.
    Devuelve (output_files, verif); verif = resultado de verificar_ce del motor."""
    dir_ce = dir_ind / "Indicadores_CE"
    dir_ce.mkdir(parents=True, exist_ok=True)
    cwd0 = os.getcwd()
    os.chdir(dir_ce)
    try:
        output_files, _zip, verif = ce.procesar_industria(blocks, industry, short)
    finally:
        os.chdir(cwd0)
    return output_files, verif


def agregado_de_pestana(blocks):
    """Bloque que representa una pestaña COMPLETA, para sumar una industria integrada.
    Un solo bloque: ese. Varios: el bloque 1 (la fila "Suma de..." o la rama), si su
    universo -unidades económicas y personal ocupado de cada estrato- es la suma del de
    los demás bloques; si no, devuelve None: no se adivina cuál bloque es el total.
    Las diferencias en los OTROS campos son anomalías de la base que verificar_ce ya
    reporta en esa pestaña; se publica lo que dice el bloque 1, la misma regla que con
    una sola pestaña (en Cemento, AS "Emisión de títulos de deuda": rama 0, clases 1)."""
    if len(blocks) == 1:
        return blocks[0]
    resto = ce.sumar_bloques(blocks[1:], "resto")
    r1 = {ce.norm(r["estrato"]): r for r in blocks[0]["rows"]}
    rr = {ce.norm(r["estrato"]): r for r in resto["rows"]}
    if set(r1) != set(rr):
        return None
    for e in r1:
        for k in ("ue", "personal"):
            if abs(r1[e][k] - rr[e][k]) > 1e-6:
                return None
    return blocks[0]


def estado_ce(output_files, verif):
    """Texto de la parte CE para el RESUMEN, con el resultado de verificar_ce."""
    n = len(output_files)
    if verif["errores"]:
        return f"{n} Excel, VERIFICACIÓN CON {len(verif['errores'])} ERRORES"
    avisos = [f"{len(verif[k])} {t}" for k, t in (("datos", "avisos de datos"),
                                                    ("redondeo", "avisos de redondeo")) if verif.get(k)]
    return f"{n} Excel, verificación OK" + (f" ({', '.join(avisos)})" if avisos else "")


def retirar_paquete(dir_industria):
    """Con errores en la verificación CE la industria NO se entrega: no se arma su
    PAQUETE y se borra el de una corrida anterior (si quedara, se entregaría una
    versión vieja como si fuera la vigente)."""
    for viejo in dir_industria.glob("PAQUETE_*.zip"):
        viejo.unlink()
        print(f"[ZIP]   se borró el paquete de una corrida anterior: {viejo.name}")
    print(f"[ZIP]   NO se genera el paquete de {dir_industria.name}: la verificación CE "
          f"tiene errores (ver Indicadores_CE/VALIDACION_FORMULAS.docx)")


# ---------------------------------------------------------------------
# Flujos
# ---------------------------------------------------------------------
def correr_mip_lote(archivo_mip, archivo_params):
    """Opción 2: MIP autónoma. Pregunta qué industria del archivo de parámetros
    procesar (TODAS o una en específico) y corre solo esa selección."""
    if archivo_mip is None:
        print(f"ERROR: no hay matriz MIP (MIP18*.xlsx) en {DATOS}/")
        sys.exit(1)
    if archivo_params is None:
        print(f"ERROR: no hay archivo de parámetros (Parametros*.xlsx) en {DATOS}/")
        sys.exit(1)
    salida = RESULTADOS / "MIP_por_industria"
    salida.mkdir(parents=True, exist_ok=True)
    _limpiar_mip_plana(salida)
    print(f"[ARCHIVO] Parámetros: {Path(archivo_params).name}")

    mpi.ARCHIVO_MIP_COMPLETO = str(archivo_mip)
    mpi.ARCHIVO_PARAMETROS = str(archivo_params)

    industrias = mpi.leer_parametros_industrias(str(archivo_params))
    todas = list(industrias.keys())
    elegidas = elegir_hojas(todas)
    if not elegidas:
        return

    generados, pendientes_mip = [], []
    for industria in elegidas:
        registros = industrias[industria]
        print(f"\n[{industria}] códigos: {[r[0] for r in registros]}")
        # Misma regla que en el flujo CE: las clases que la MIP 2018 aún no
        # publica no se sustituyen por otras; la industria se reporta PENDIENTE.
        aparte = [r for r in registros if r[0] in CLASES_SIN_MIP]
        if aparte:
            for cod, *_ in aparte:
                print(f"    [PENDIENTE] la clase {cod} ({CLASES_SIN_MIP[cod]}) todavía "
                      f"no existe en la MIP 2018.")
            registros = [r for r in registros if r[0] not in CLASES_SIN_MIP]
        registros = aplicar_equivalencias(registros)
        if not registros:
            print(f"    -> MIP PENDIENTE: no se genera Excel para '{industria}' "
                  f"(ninguna de sus clases está en la MIP 2018).")
            pendientes_mip.append(industria)
            continue
        # Una carpeta por industria, con su Excel y su carpeta graficas/ adentro
        # (el mismo reparto que ya usa la opción 3). Si todas escriben en la misma
        # carpeta, los PNG de nombre fijo se pisan y el Word pega las gráficas de
        # la última industria en los reportes de todas (ver _limpiar_mip_plana).
        dir_ind = salida / mpi.safe_name(industria)
        dir_ind.mkdir(parents=True, exist_ok=True)
        try:
            ruta, unidades, errores = mpi.build_industria(industria, registros, str(dir_ind))
        except mpi.ErrorEstructural as e:
            print(f"\nERROR estructural: {e}")
            print("Se detiene la corrida; no se generan resultados falsos.")
            sys.exit(1)
        print(f"    -> {Path(ruta).name} ({len(unidades)} unidades, {len(errores)} errores)")
        for e in errores:
            print(f"       [{'AVISO' if str(e).startswith('AVISO:') else 'ERR'}] {e}")
        generados.append(ruta)

    print("\nVerificando los Excel generados...")
    con_problemas = False
    for g in generados:
        problemas = mpi.verificar_excel(g)
        if problemas:
            con_problemas = True
            print(f"    {Path(g).name}: FALLA")
            for p in problemas:
                print(f"       - {p}")
        else:
            print(f"    {Path(g).name}: OK")
    if con_problemas:
        print("\nERROR: la verificación final falló; NO se genera el ZIP (corrige antes de entregar).")
        sys.exit(1)

    # ZIP general solo cuando se corrieron TODAS: preserva la referencia
    # auditable de prompts/04_Auditoria.md (ZIP_FINAL_MIP_TODAS_LAS_INDUSTRIAS.zip).
    if len(elegidas) == len(todas) and not pendientes_mip:
        zip_final = salida / "ZIP_FINAL_MIP_TODAS_LAS_INDUSTRIAS.zip"
        with zipfile.ZipFile(zip_final, "w", zipfile.ZIP_DEFLATED) as z:
            for g in generados:
                z.write(g, Path(g).name)
        print(f"\nZIP general: {zip_final.name} ({len(generados)} Excel)")
    else:
        print(f"\n(ZIP general omitido: se generaron {len(generados)} de {len(todas)} industrias)")

    if pendientes_mip:
        print("\nIndustrias con MIP PENDIENTE (clases no publicadas todavía en la "
              "MIP 2018): " + ", ".join(pendientes_mip))
        print("Sus indicadores de Censos Económicos sí se pueden generar con la opción 1 o 3.")
    print(f"\nListo. Resultados en: {salida}")


def correr_ce(archivos_ce, archivo_mip, con_mip):
    """Opciones 1 y 3: indicadores CE por industria, con MIP opcional.

    Recibe TODAS las bases VariablesCE* y las procesa unificadas: el menú
    de industrias es la unión de las hojas de todas (el usuario ya no
    elige archivo). Los archivos de datos/ no se tocan ni se combinan."""
    if not archivos_ce:
        sys.exit(1)
    if con_mip and archivo_mip is None:
        print(f"\n[AVISO] Sin matriz MIP (MIP18*.xlsx) en {DATOS}/.")
        print("        Se generará SOLO la parte de Censos Económicos.")
        con_mip = False
    if con_mip:
        mpi.ARCHIVO_MIP_COMPLETO = str(archivo_mip)
        # En este flujo las unidades SCIAN salen de las denominaciones del Excel
        # CE, no de un Parametros*.xlsx: se deja constancia exacta en la hoja
        # Validacion para no atribuirle la corrida a un archivo que no se usó.
        nombres_ce = " + ".join(Path(a).name for a in archivos_ce)
        mpi.ARCHIVO_PARAMETROS = (f"(no aplica: unidades tomadas del Excel CE "
                                  f"{nombres_ce})")

    # Catálogo unificado {hoja: (base, worksheet)}. Toda hoja de las bases es una
    # industria: los desgloses por estado ('XxxEdos'), que no lo eran, se
    # quitaron de las bases (ago 2026, pedido de la responsable del proyecto), así que una hoja sin
    # fila de encabezados ya no es lo normal sino una industria con el formato
    # movido: queda fuera del menú y se avisa fuerte. Si la misma hoja está en
    # dos bases, se frena: procesarla dos veces duplicaría la industria y no hay
    # forma segura de adivinar cuál versión es la vigente.
    catalogo = {}
    duplicadas = []
    sin_estructura = []
    for a in archivos_ce:
        print(f"[ARCHIVO] Variables CE: {Path(a).name}")
        wb = load_workbook(a, data_only=True)
        for s in wb.sheetnames:
            if ce.fila_encabezados(wb[s]) is None:
                sin_estructura.append(s)
                continue
            if s in catalogo:
                duplicadas.append((s, catalogo[s][0], Path(a).name))
            else:
                catalogo[s] = (Path(a).name, wb[s])
    if sin_estructura:
        print("\n[ATENCIÓN] Estas hojas no tienen la fila de encabezados")
        print("           (Denominación/Estrato), así que quedan fuera del menú.")
        print("           Si alguna es una industria, su formato cambió y hay que")
        print(f"           revisarla: {', '.join(sin_estructura)}")
    if duplicadas:
        print("\nERROR: la misma hoja (industria) aparece en más de una base VariablesCE:")
        for s, a1, a2 in duplicadas:
            print(f"   - '{s}' está en {a1} y en {a2}")
        print("Deja en datos/ solo la versión vigente y vuelve a correr; no se")
        print("procesa nada para no duplicar industrias ni usar una base vieja.")
        sys.exit(1)

    if not catalogo:
        print("\nERROR: ninguna hoja de las bases VariablesCE tiene la estructura del Excel CE.")
        sys.exit(1)

    hojas = list(catalogo)
    elegidas = elegir_hojas(hojas)
    if not elegidas:
        return

    # Validación de estructura ANTES de calcular: el motor CE lee por posición
    # de columna; si el archivo cambió de formato, mejor detenerse que producir
    # resultados incorrectos en silencio (las hojas sin encabezados ya se
    # apartaron al armar el catálogo; este freno duro es para hojas con la
    # estructura movida, el caso peligroso).
    problemas = []
    for sheetname in elegidas:
        problemas += ce.validar_estructura(catalogo[sheetname][1])
    if problemas:
        print("\nERROR: la estructura del Excel CE no coincide con la que espera el programa.")
        print("Para no generar resultados incorrectos, NO se procesa nada. Diferencias:")
        for p in problemas:
            print(f"   - {p}")
        print("\nSi el formato del archivo cambió a propósito, hay que actualizar el mapa")
        print("de columnas en motores/generar_indicadores_SELECTOR.py (sección 1).")
        sys.exit(1)
    print("[ESTRUCTURA] Encabezados del Excel CE verificados: OK")
    print(f"\nCarpeta de salida: {RESULTADOS}")

    resumen = []
    por_industria = {}
    for sheetname in elegidas:
        base, ws = catalogo[sheetname]
        industry, short, blocks = ce.read_blocks_ws(ws, sheetname, single_sheet=(len(hojas) == 1))
        if not blocks:
            print(f"[AVISO] Hoja '{sheetname}': sin bloques ('Total de la actividad'). Se omite.")
            continue
        por_industria.setdefault(industry, []).append((sheetname, base, blocks))

        dir_ind = RESULTADOS / short
        output_files, verif_ce = generar_ce_industria(dir_ind, blocks, industry, short)
        print(f"\n[CE {'ERR' if verif_ce['errores'] else 'OK'}] {sheetname} (base {base}): "
              f"{len(blocks)} bloques -> {short}/Indicadores_CE/ ({len(output_files)} Excel)")

        estado_mip = generar_mip_industria(dir_ind, blocks) if con_mip else "no solicitada"
        if con_mip:
            if verif_ce["errores"]:
                retirar_paquete(dir_ind)
            else:
                zp = zip_paquete(dir_ind, nombre_paquete(short, estado_mip))
                print(f"[ZIP]   {zp.name}")
        resumen.append((sheetname, estado_ce(output_files, verif_ce), estado_mip))

    # Industrias integradas (misma industria repartida en varias pestañas): suma de partes
    for industry, piezas in por_industria.items():
        if len(piezas) < 2:
            continue
        # Sumar partes solo es correcto entre pestañas de la MISMA base (una
        # industria repartida en varias hojas). Si el mismo título viene de bases
        # distintas lo más probable es que sean dos versiones del mismo dato y
        # sumarlas la contaría dos veces: no se integra y se avisa.
        bases = sorted({b for _, b, _ in piezas})
        if len(bases) > 1:
            print(f"\n[ATENCIÓN] '{industry}' aparece en más de una base "
                  f"({', '.join(bases)}), en las pestañas "
                  f"{', '.join(s for s, _, _ in piezas)}.")
            print("           NO se genera la industria integrada: si son dos versiones")
            print("           del mismo dato, sumarlas la contaría dos veces. Deja en")
            print("           datos/ solo la base vigente y vuelve a correr.")
            continue
        partes = [b for _, _, blocks in piezas for b in blocks]
        # La suma usa UN bloque por pestaña, el que la representa completa. Sumar todos
        # los bloques contaría dos veces una pestaña que trae su total y además sus
        # ramas o clases (CE1, oct 2026).
        agregados = [agregado_de_pestana(blocks) for _, _, blocks in piezas]
        if any(a is None for a in agregados):
            dudosas = [s for (s, _, _), a in zip(piezas, agregados) if a is None]
            print(f"\n[ATENCIÓN] '{industry}': en la(s) pestaña(s) {', '.join(dudosas)} el primer")
            print("           bloque no suma las unidades y el personal de los demás, así que")
            print("           no se sabe cuál es el total de la pestaña.")
            print("           NO se genera la industria integrada:")
            print("           sumar todos sus bloques podría contar dos veces. Revisa la base.")
            continue
        titulo = f"Suma de las partes ({' + '.join(s for s, _, _ in piezas)})"
        blocks_int = [ce.sumar_bloques(agregados, titulo)] + partes
        short = ce.safe_name(industry)
        dir_ind = RESULTADOS / short
        output_files, verif_ce = generar_ce_industria(dir_ind, blocks_int, industry, short)
        print(f"\n[CE {'ERR' if verif_ce['errores'] else 'OK'}] INDUSTRIA INTEGRADA '{industry}' "
              f"({', '.join(s for s, _, _ in piezas)}) -> {len(output_files)} Excel")
        estado_mip = generar_mip_industria(dir_ind, partes) if con_mip else "no solicitada"
        if con_mip:
            if verif_ce["errores"]:
                retirar_paquete(dir_ind)
            else:
                zp = zip_paquete(dir_ind, nombre_paquete(short, estado_mip))
                print(f"[ZIP]   {zp.name}")
        resumen.append((f"(integrada) {industry[:20]}", estado_ce(output_files, verif_ce), estado_mip))

    print("\n===================== RESUMEN =====================")
    for nombre, est_ce, estado_mip in resumen:
        print(f"  {nombre:24s} | CE: {est_ce} | MIP: {estado_mip}")
    print(f"\nIndustrias procesadas: {len(resumen)}")
    print(f"Resultados en: {RESULTADOS}")


class _Tee:
    """Duplica lo impreso en pantalla hacia el registro de corrida."""
    def __init__(self, pantalla, archivo):
        self.pantalla, self.archivo = pantalla, archivo

    def write(self, s):
        self.pantalla.write(s)
        self.archivo.write(s)
        self.archivo.flush()

    def flush(self):
        self.pantalla.flush()


def iniciar_registro():
    """Todo lo que imprime el programa queda también en resultados/registro.txt.

    El registro es de LA corrida actual: se empieza de cero cada vez. Antes se
    acumulaban corridas de semanas y el archivo arrastraba avisos que ya no
    aplicaban (bases en stand-by, bloques que ya estaban implementados), y quien
    lo leía creía que algo fallaba. El registro de la corrida anterior queda en
    registro_anterior.txt por si hace falta comparar."""
    RESULTADOS.mkdir(exist_ok=True)
    actual = RESULTADOS / "registro.txt"
    if actual.exists():
        actual.replace(RESULTADOS / "registro_anterior.txt")
    log = open(actual, "w", encoding="utf-8")
    log.write("\n" + "=" * 62 + "\n")
    log.write(f"Corrida del {datetime.now():%Y-%m-%d %H:%M:%S}\n")
    log.write("=" * 62 + "\n")
    sys.stdout = _Tee(sys.stdout, log)
    sys.stderr = _Tee(sys.stderr, log)


def main():
    iniciar_registro()
    print("=" * 60)
    print("  CENSOS ECONÓMICOS + MIP — INEGI")
    print("=" * 60)
    archivo_mip = detectar_mip()
    print(f"\nMatriz MIP detectada en datos/: "
          f"{archivo_mip.name if archivo_mip else '(no encontrada)'}")

    modo = menu_modo()
    if modo == "2":
        correr_mip_lote(archivo_mip, elegir_parametros())
    else:
        correr_ce(detectar_archivos_ce(), archivo_mip, con_mip=(modo == "3"))


if __name__ == "__main__":
    try:
        main()
    except PermissionError as e:
        # Caso típico en Windows: el Excel que se va a sobrescribir está abierto.
        archivo = getattr(e, "filename", None) or "el archivo de salida"
        print("\n" + "=" * 60)
        print("ERROR: el programa no pudo escribir este archivo:")
        print(f"   {archivo}")
        print("\nCasi siempre es porque está ABIERTO en Excel (o la carpeta es de")
        print("solo lectura). Cierra el archivo y vuelve a correr el programa.")
        print("No se alteró ningún dato de datos/.")
        print("=" * 60)
        sys.exit(1)
    except KeyboardInterrupt:
        print("\n\nCorrida cancelada por el usuario (Ctrl+C). "
              "Los resultados ya escritos se conservan.")
        sys.exit(1)
