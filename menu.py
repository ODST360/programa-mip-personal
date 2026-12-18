# -*- coding: utf-8 -*-
"""menu.py — Menú de entrada del programa MIP, para quien no usa la consola.

Lo abren los archivos de doble clic `Programa_MIP.bat` (Windows) y
`Programa_MIP.command` (Mac); también se puede correr con `python3 menu.py`.

Qué hace y qué NO hace:
  - Solo abre los programas de siempre (`ejecutar.py`, `ejecutar_series.py`,
    `reporte_mip.py`) con su menú de siempre. No calcula ni cambia ninguna cifra.
  - Para mostrar cuándo se corrió cada paso lee la FECHA de los archivos que ya
    están en `resultados/` (no los abre). El paso sugerido sale de comparar esas
    fechas: si un Excel es más nuevo que el último Word, sugiere correr el Word.
  - La opción «p» cuenta los marcadores [PENDIENTE] de los Word que ya existen y
    muestra sus motivos tal como los escribió `reporte_mip.py`.
  - Usa los colores y símbolos de `consola.py` (archivo compartido; no lo modifica).
"""
import os
import subprocess
import sys
import textwrap
import time
from datetime import datetime
from pathlib import Path

import consola as c

RAIZ = Path(__file__).resolve().parent
RESULTADOS = RAIZ / "resultados"
CARPETA_WORD = RESULTADOS / "Reportes_Word"
MESES = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"]
SUGERIDO = "»" if not c.UNICODE else "▶"
MARCA = "[PENDIENTE"

# Cada paso: clave del menú, título, programa, qué archivos de resultados/ dicen
# que ya se corrió (patrones relativos a resultados/), y la ayuda (córrelo / sáltalo).
PASOS = [
    {"clave": "1", "titulo": "Paso 1: Excel (matriz y Censos)", "programa": "ejecutar.py",
     "salidas": ["*/MIP/*.xlsx", "*/Indicadores_CE/*.xlsx"],
     "que": "Calcula los indicadores de Censos Económicos y el Excel MIP de cada industria.",
     "corre": "la primera vez, o si cambió algo en datos/ (matriz, base de Censos, Parametros) "
              "o en el catálogo de industrias.",
     "salta": "si solo cambiaron las series o el texto del Word: sus Excel siguen sirviendo."},
    {"clave": "1b", "titulo": "Paso 1b: Series del INEGI", "programa": "ejecutar_series.py",
     "salidas": ["*/Series/*.xlsx"],
     "que": "Lee el PIB trimestral, la EMIM, el INPC y el INPP por IQY (sin token) y arma el "
            "Excel de series de cada industria.",
     "corre": "cuando el INEGI publica dato nuevo: el PIB cada trimestre; EMIM, INPC e INPP "
              "cada mes.",
     "salta": "si no hay publicación nueva desde la última copia CSV."},
    {"clave": "2", "titulo": "Paso 2: Word", "programa": "reporte_mip.py",
     "salidas": ["Reportes_Word/*.docx"],
     "que": "Arma el reporte Word de cada industria con los Excel de los pasos anteriores. "
            "No calcula nada.",
     "corre": "siempre que corras cualquiera de los pasos anteriores o cambie un texto de "
              "la maqueta.",
     "salta": "solo si no necesitas el Word en esta corrida."},
]


# ------------------------------------------------------------ fechas y estado
def ultima_fecha(paso):
    """(fecha de modificación más reciente, número de archivos) de las salidas
    del paso en resultados/; (None, 0) si no hay ninguna."""
    archivos = [f for patron in paso["salidas"] for f in RESULTADOS.glob(patron)
                if f.is_file() and not f.name.startswith(("~$", "."))]
    if not archivos:
        return None, 0
    return max(f.stat().st_mtime for f in archivos), len(archivos)


def fecha_corta(marca):
    d = datetime.fromtimestamp(marca)
    return f"{d.day} {MESES[d.month - 1]} {d:%H:%M}"


def estados():
    """Texto de estado de cada paso y la clave del paso sugerido (o None)."""
    fechas = {p["clave"]: ultima_fecha(p) for p in PASOS}
    excel = [fechas[k][0] for k in ("1", "1b") if fechas[k][0] is not None]
    word = fechas["2"][0]
    sugerido, motivo = None, ""
    if fechas["1"][0] is None:
        sugerido, motivo = "1", "todavía no hay Excel en resultados/"
    elif word is None:
        sugerido, motivo = "2", "ya hay Excel y todavía no hay Word"
    elif excel and max(excel) > word:
        sugerido, motivo = "2", "un Excel es más nuevo que el último Word"
    textos = {}
    for p in PASOS:
        marca, _n = fechas[p["clave"]]
        if p["clave"] == sugerido:
            textos[p["clave"]] = c.pintar(f"{SUGERIDO} sugerido: {motivo}", c.AMARILLO)
        elif marca is None:
            textos[p["clave"]] = c.pintar("sin correr", c.GRIS)
        else:
            textos[p["clave"]] = c.pintar(c.OK, c.VERDE) + " " + c.pintar(fecha_corta(marca), c.GRIS)
    return textos


# ------------------------------------------------------------ pantalla del menú
def mostrar_menu():
    print()
    c.portada("PROGRAMA MIP · reportes por industria")
    textos = estados()
    for p in PASOS:
        print(f"  {c.pintar(p['clave'].ljust(3), c.NEGRITA)} {p['titulo'].ljust(36)} {textos[p['clave']]}")
    print(f"  {c.pintar('3'.ljust(3), c.NEGRITA)} Todo en orden (1, 1b y 2)")
    print("  " + c.pintar(c._CH * (c.ANCHO - 2), c.GRIS))
    print(f"  {c.pintar('p'.ljust(3), c.NEGRITA)} Ver los [PENDIENTE] de los Word")
    print(f"  {c.pintar('w'.ljust(3), c.NEGRITA)} Abrir la carpeta de los Word")
    print(f"  {c.pintar('?'.ljust(3), c.NEGRITA)} Ayuda: qué hace cada paso y cuándo saltarlo")
    print(f"  {c.pintar('0'.ljust(3), c.NEGRITA)} Salir")


# ------------------------------------------------------------ acciones
def correr(paso):
    """Corre el programa del paso con el mismo Python que abrió este menú.
    Devuelve True si terminó sin error."""
    c.seccion(paso["titulo"])
    t0 = time.time()
    try:
        r = subprocess.run([sys.executable, str(RAIZ / paso["programa"])], cwd=str(RAIZ))
        codigo = r.returncode
    except KeyboardInterrupt:
        codigo = 130
    minutos, segundos = divmod(int(time.time() - t0), 60)
    duracion = f"{minutos} min {segundos} s" if minutos else f"{segundos} s"
    print()
    if codigo == 0:
        c.ok(f"{paso['titulo']} terminó en {duracion}.")
    elif codigo == 130:
        c.aviso(f"{paso['titulo']} se interrumpió (Ctrl+C) después de {duracion}.")
    else:
        c.error(f"{paso['titulo']} terminó con error (código {codigo}) después de {duracion}. "
                "Revisa los mensajes de arriba.")
    if c.COLOR:
        print("\a", end="", flush=True)        # aviso sonoro al terminar
    return codigo == 0


def correr_todo():
    for paso in PASOS:
        if not correr(paso):
            c.aviso("No se siguen los pasos que faltan, para no armar el Word con datos a medias.")
            return


def leer_pendientes(ruta):
    """Lista de textos con [PENDIENTE] de un Word, en el orden del documento.
    Solo lee: no cambia el archivo."""
    from docx import Document
    doc = Document(str(ruta))
    textos = [p.text for p in doc.paragraphs if MARCA in p.text]
    for tabla in doc.tables:
        for fila in tabla.rows:
            for celda in fila.cells:
                if MARCA in celda.text:
                    textos.append(celda.text.replace("\n", " "))
    vistos, unicos = set(), []
    for t in textos:
        if t not in vistos:
            vistos.add(t)
            unicos.append(t)
    return unicos


def ver_pendientes():
    c.seccion("[PENDIENTE] de los Word")
    words = sorted(f for f in CARPETA_WORD.glob("*.docx")
                   if not f.name.startswith(("~$", ".", "VISTA_PREVIA")))
    if not words:
        c.aviso("Todavía no hay Word en resultados/Reportes_Word/. Corre el paso 2.")
        return
    try:
        lista = [(f, leer_pendientes(f)) for f in words]
    except ImportError:
        c.error("Falta python-docx; instálalo con: python3 -m pip install -r requirements.txt")
        return
    ancho = max(len(f.stem.split("_")[0]) for f, _ in lista)
    for i, (f, pend) in enumerate(lista, 1):
        nombre = f.stem.split("_")[0].capitalize().ljust(ancho)
        if pend:
            estado = c.pintar(f"{c.AVISO} {len(pend)} pendiente(s)", c.AMARILLO)
        else:
            estado = c.pintar(f"{c.OK} sin pendientes", c.VERDE)
        print(f"  {str(i).rjust(2)}  {nombre}  {estado}  {c.pintar(fecha_corta(f.stat().st_mtime), c.GRIS)}")
    while True:
        resp = c.pregunta("\n  Número de industria para ver el detalle (Enter = volver al menú): ")
        if not resp:
            return
        if not resp.isdigit() or not 1 <= int(resp) <= len(lista):
            c.aviso(f"Escribe un número del 1 al {len(lista)}, o Enter para volver.")
            continue
        f, pend = lista[int(resp) - 1]
        c.seccion(f.stem.split("_")[0].capitalize())
        if not pend:
            c.ok("Este Word no tiene [PENDIENTE].")
        for t in pend:
            c.aviso(t)


def abrir_carpeta():
    if not CARPETA_WORD.is_dir():
        c.aviso("Todavía no existe resultados/Reportes_Word/. Corre el paso 2.")
        return
    try:
        if os.name == "nt":
            os.startfile(str(CARPETA_WORD))
        elif sys.platform == "darwin":
            subprocess.run(["open", str(CARPETA_WORD)], check=False)
        else:
            subprocess.run(["xdg-open", str(CARPETA_WORD)], check=False)
        c.ok("Se abrió la carpeta de los Word.")
    except OSError as e:
        c.error(f"No se pudo abrir la carpeta ({e}). Está en: {CARPETA_WORD}")


def envolver(texto, sangria):
    """Parte el texto en renglones del ancho de la consola, con sangría."""
    return textwrap.fill(texto, width=c.ANCHO + 2, initial_indent=" " * sangria,
                         subsequent_indent=" " * sangria)


def ayuda():
    c.seccion("Ayuda")
    for p in PASOS:
        print(f"\n  {c.pintar(p['titulo'], c.NEGRITA)}  {c.pintar('(' + p['programa'] + ')', c.GRIS)}")
        c.nota(envolver(p["que"], 0), sangria=4)
        print(c.pintar("    Córrelo: ", c.VERDE) + envolver(p["corre"], 13).lstrip())
        print(c.pintar("    Sáltalo: ", c.GRIS) + envolver(p["salta"], 13).lstrip())
    print(f"\n  {c.pintar('Todo en orden', c.NEGRITA)}")
    c.nota("Corre 1, 1b y 2 seguidos; si uno termina con error, se detiene.", sangria=4)
    print()
    c.nota(envolver("Cada programa abre su menú de siempre; con puro Enter se toman las "
                    "opciones recomendadas. Lo demás está en LEEME.txt.", 0), sangria=2)


def pausa():
    c.pregunta(c.pintar("\n  Enter para volver al menú...", c.GRIS))


def main():
    acciones = {p["clave"]: (lambda p=p: correr(p)) for p in PASOS}
    acciones.update({"3": correr_todo, "p": ver_pendientes, "w": abrir_carpeta, "?": ayuda})
    while True:
        mostrar_menu()
        op = c.pregunta("\n  Escribe una opción y presiona Enter: ", "0" if not sys.stdin.isatty() else "").lower()
        if op == "0":
            print()
            return
        if op not in acciones:
            if op:
                c.aviso("Opción no válida: escribe 1, 1b, 2, 3, p, w, ? o 0.")
            continue
        acciones[op]()
        if op != "w":
            pausa()


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print()
