# -*- coding: utf-8 -*-
"""
EMPAQUETAR — arma el ZIP entregable del programa
=================================================
Comprime la carpeta del programa en un solo archivo listo para entregar:

    python3 empaquetar.py

No se corre en el flujo normal de trabajo: solo cuando toca entregar. No calcula
nada ni toca datos/; únicamente lee y comprime.

Lo que entra se enumera archivo por archivo más abajo (ARCHIVOS_RAIZ y
CARPETAS). Es una LISTA BLANCA a propósito: lo que no esté en esas listas no
viaja. La alternativa —copiar todo y excluir— es una trampa en este proyecto,
porque .gitignore excluye los *.xlsx, que son justamente los archivos de datos/
que SÍ tienen que ir. Empaquetar con `git archive` o clonando el repositorio
entrega datos/ vacía y el programa no corre en la máquina de quien lo recibe.

Queda FUERA: resultados/ (todo es generado; quien reciba el programa lo produce
corriendo ejecutar.py), datos/en_espera/ (bases suspendidas que no se deben
usar, PLAN_EQUIPO.md 9.13), .git/, .venv/, __pycache__/, .DS_Store y los ZIP de
corridas anteriores.

Antes de escribir nada verifica que estén los Excel de entrada frágiles y, si
falta alguno, termina con error en vez de producir un ZIP roto en silencio:
datos/Parametros_Industrias.xlsx no está versionado y solo existe en la carpeta
local, así que es el primero que se pierde.
"""

import hashlib
import sys
import zipfile
from pathlib import Path

if sys.version_info < (3, 8):
    print("ERROR: este programa necesita Python 3.8 o superior "
          f"(el que estás usando es {sys.version.split()[0]}).")
    sys.exit(1)

AQUI = Path(__file__).resolve().parent

# El ZIP se escribe en la raíz de la carpeta. No se auto-incluye porque la lista
# blanca de abajo nombra los archivos de raíz uno por uno.
NOMBRE_ZIP = "Programa-INEGI.zip"

# Todo cuelga de esta carpeta DENTRO del ZIP: al descomprimir queda una carpeta
# limpia y no se derraman 10 archivos sueltos en el escritorio de quien abre.
RAIZ_INTERNA = "Programa-INEGI"

# ---------------------------------------------------------------------
# QUÉ SE ENTREGA (lista blanca)
# ---------------------------------------------------------------------
# El manual .docx viaja dentro de documentos/ (sep 2026; antes iba en la raíz).
# La carpeta auditorias/ no se entrega: solo viaja el contrato
# prompts/04_Auditoria.md, para que quien reciba el programa audite por su
# cuenta. CLAUDE.md y PLAN_EQUIPO.md son del equipo de desarrollo, no de la
# entrega.
ARCHIVOS_RAIZ = [
    "LEEME.txt",
    "README.md",
    "ejecutar.py",
    # paso 1b (series del INEGI, nov 2026): lee datos/series/, que ya viaja con datos/
    "ejecutar_series.py",
    "reporte_mip.py",
    # opcional: CSV para la maqueta (prompt 06, 15 oct 2026; PLAN_EQUIPO.md 9.39)
    "exportar_csv.py",
    "consola.py",            # mensajes de consola de los dos pasos (compartido)
    # menú de doble clic (17 dic 2026): LEEME.txt manda a abrir Programa_MIP, así que
    # tiene que viajar con su menú. El ZIP conserva el permiso de ejecución del .command.
    "menu.py",
    "Programa_MIP.bat",
    "Programa_MIP.command",
    "requirements.txt",
    # este mismo programa viaja en el ZIP: quien reciba la carpeta puede
    # volver a empaquetarla (p. ej. despues de actualizar un Excel de datos/)
    # sin tener que reconstruir a mano la lista de lo que se entrega
    "empaquetar.py",
]

# word/: módulos del paso 2 (EQUIPO WORD; en la raíz hasta el 1 nov 2026 como word_*.py);
# sin ellos reporte_mip.py se detiene con un aviso.
# herramientas/ (18 dic 2026): trae bajar_datos_abiertos_ce.py y la dirección de descarga
# (datos_abiertos_ce.txt). Sin ellos, quien reciba el paquete no puede bajar los Datos Abiertos
# de los Censos y motores/estados_ce.py no arma las páginas de estados (pp. 8 a 20, 44 a 46 y
# 78 a 81): el Word las deja en [PENDIENTE].
# OJO: de estas carpetas viaja TODO lo que haya dentro, esté o no versionado en git. Conviene
# empaquetar desde una copia limpia de main (más datos/), no desde una carpeta de trabajo con
# archivos personales en documentos/.
CARPETAS = ["datos", "motores", "word", "prompts", "documentos", "herramientas"]

# ---------------------------------------------------------------------
# ENTRADAS QUE NO PUEDEN FALTAR
# ---------------------------------------------------------------------
# (patrón, cuántos como mínimo, para qué sirve). Se buscan dentro de datos/.
REQUERIDOS_DATOS = [
    ("MIP18Completa.xlsx", 1, "matriz insumo-producto; sin ella no hay parte MIP"),
    ("Parametros*.xlsx", 1, "define las industrias y sus códigos SCIAN; NO está "
                            "versionado en git, solo existe en esta carpeta"),
    ("VariablesCE*.xlsx", 2, "las dos bases de Censos Económicos (6 + 6 industrias); "
                             "se procesan unificadas"),
]

# ---------------------------------------------------------------------
# LO QUE NUNCA VIAJA, aunque esté dentro de una carpeta de la lista blanca
# ---------------------------------------------------------------------
BASURA_NOMBRES = {".DS_Store", "Thumbs.db", "desktop.ini"}
BASURA_SUFIJOS = {".pyc", ".pyo", ".zip"}
BASURA_CARPETAS = {"__pycache__", ".git", ".venv", "_charts_tmp", ".ipynb_checkpoints"}

# Bases suspendidas (stand-by de la tutora, 11 sep 2026, PLAN_EQUIPO.md 9.13):
# viven en datos/en_espera/ hasta que llegue la versión corregida. No viajan en
# el ZIP, porque traen errores de captura conocidos, pero cuentan para el mínimo
# de REQUERIDOS_DATOS: si una base falta en datos/ y está aquí, se empaqueta con
# AVISO en lugar de detenerse; si no está en ningún lado, sigue siendo ERROR.
EN_ESPERA = "en_espera"


def es_basura(ruta, base):
    """True si el archivo es residuo del entorno y no parte del programa."""
    if ruta.name in BASURA_NOMBRES or ruta.suffix.lower() in BASURA_SUFIJOS:
        return True
    # Basta con que UNA carpeta del camino sea de las excluidas.
    carpetas = ruta.relative_to(base).parts[:-1]
    if carpetas[:2] == ("datos", EN_ESPERA):
        return True
    return any(parte in BASURA_CARPETAS for parte in carpetas)


def verificar_entradas():
    """Revisa que estén los Excel de entrada. Devuelve la lista de problemas:
    vacía significa que se puede empaquetar."""
    problemas = []
    datos = AQUI / "datos"
    if not datos.is_dir():
        return ["falta la carpeta datos/ completa"]

    for patron, minimo, para_que in REQUERIDOS_DATOS:
        halladas = sorted(f for f in datos.glob(patron) if f.is_file())
        en_espera = sorted(f for f in (datos / EN_ESPERA).glob(patron) if f.is_file())
        if len(halladas) < minimo <= len(halladas) + len(en_espera):
            print(f"[AVISO] datos/{patron}: se esperaban {minimo} y hay "
                  f"{len(halladas)}; el resto está en datos/{EN_ESPERA}/ "
                  f"(stand-by, PLAN_EQUIPO.md 9.13) y NO viaja en el ZIP:")
            for f in en_espera:
                print(f"        - {f.name}")
        elif len(halladas) < minimo:
            problemas.append(
                f"datos/{patron}: se esperaban {minimo} y hay {len(halladas)} "
                f"({para_que})")
        elif patron.startswith("Parametros") and len(halladas) > 1:
            # No es error, pero conviene saberlo: ejecutar.py pregunta cuál usar
            # y un Parametros viejo confunde a quien reciba la entrega.
            print(f"[AVISO] hay {len(halladas)} archivos Parametros* en datos/; "
                  f"todos viajarán en el ZIP y el programa preguntará cuál usar:")
            for f in halladas:
                print(f"        - {f.name}")
    return problemas


def recolectar():
    """Arma la lista de (archivo_en_disco, ruta_dentro_del_zip) según la lista
    blanca. Ordenada, para que dos corridas seguidas den el mismo contenido."""
    seleccion = []
    faltantes = []

    for nombre in ARCHIVOS_RAIZ:
        f = AQUI / nombre
        if f.is_file():
            seleccion.append((f, Path(RAIZ_INTERNA) / nombre))
        else:
            faltantes.append(nombre)

    for carpeta in CARPETAS:
        raiz = AQUI / carpeta
        if not raiz.is_dir():
            faltantes.append(f"{carpeta}/")
            continue
        for f in sorted(raiz.rglob("*")):
            if f.is_file() and not es_basura(f, AQUI):
                seleccion.append((f, Path(RAIZ_INTERNA) / f.relative_to(AQUI)))

    return seleccion, faltantes


def sha256(ruta):
    """Firma del ZIP, para dejar constancia de qué versión exacta se entregó."""
    h = hashlib.sha256()
    with open(ruta, "rb") as fh:
        for bloque in iter(lambda: fh.read(1024 * 1024), b""):
            h.update(bloque)
    return h.hexdigest()


def main():
    print("=" * 60)
    print("EMPAQUETAR — ZIP entregable del programa")
    print("=" * 60)

    problemas = verificar_entradas()
    seleccion, faltantes = recolectar()
    problemas += [f"falta {n}" for n in faltantes]

    if problemas:
        print("\nERROR: la carpeta no está completa; NO se genera el ZIP.")
        for p in problemas:
            print(f"   - {p}")
        print("\nCorrige lo anterior y vuelve a correr. Un ZIP al que le falte "
              "un Excel de datos/\nno corre en la máquina de quien lo reciba.")
        sys.exit(1)

    destino = AQUI / NOMBRE_ZIP
    if destino.exists():
        destino.unlink()
        print(f"\n[ZIP]   se borró el {NOMBRE_ZIP} de una corrida anterior")

    with zipfile.ZipFile(destino, "w", zipfile.ZIP_DEFLATED) as z:
        for origen, adentro in seleccion:
            z.write(origen, adentro)

    # Resumen por carpeta: sirve para revisar de un vistazo que no falte nada.
    print(f"\nContenido ({len(seleccion)} archivos):")
    por_carpeta = {}
    for _origen, adentro in seleccion:
        partes = adentro.parts
        clave = partes[1] + "/" if len(partes) > 2 else "(raíz)"
        por_carpeta.setdefault(clave, 0)
        por_carpeta[clave] += 1
    for clave in sorted(por_carpeta):
        print(f"   {clave:<12} {por_carpeta[clave]:>3} archivo(s)")

    print("\nQueda fuera a propósito: resultados/, auditorias/, "
          f"datos/{EN_ESPERA}/, .git/, __pycache__/, .DS_Store")

    mb = destino.stat().st_size / (1024 * 1024)
    print(f"\nLISTO: {destino.name} ({mb:.1f} MB)")
    print(f"SHA-256: {sha256(destino)}")
    print("\nAl descomprimirlo queda la carpeta "
          f"{RAIZ_INTERNA}/, lista para correr con doble clic en Programa_MIP\n"
          "(o con python3 ejecutar.py)")
    print("=" * 60)


if __name__ == "__main__":
    try:
        main()
    except PermissionError as e:
        archivo = getattr(e, "filename", None) or "el archivo de salida"
        print("\n" + "=" * 60)
        print("ERROR: el programa no pudo leer o escribir este archivo:")
        print(f"   {archivo}")
        print("\nCasi siempre es porque está ABIERTO en Excel o en Word. "
              "Ciérralo y vuelve a correr.")
        print("No se alteró ningún dato de datos/.")
        print("=" * 60)
        sys.exit(1)
    except KeyboardInterrupt:
        print("\n\nEmpaquetado cancelado por el usuario (Ctrl+C).")
        sys.exit(1)
