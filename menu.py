# -*- coding: utf-8 -*-
"""menu.py — Menú de entrada del programa MIP, para quien no usa la consola.

Lo abren los archivos de doble clic `Programa_MIP.bat` (Windows) y
`Programa_MIP.command` (Mac); también se puede correr con `python3 menu.py`.

Qué hace y qué NO hace:
  - Solo abre los programas de siempre (`ejecutar.py`, `ejecutar_series.py`,
    `reporte_mip.py`). No calcula ni cambia ninguna cifra.
  - Al correr un paso muestra solo una línea de avance y, al final, el resumen que
    escribe ese programa; el texto completo de la corrida queda en
    `resultados/Registros/`. Así corre con las opciones recomendadas (todas las
    industrias), sin preguntas a media corrida. La opción «d» vuelve al modo de
    antes: el programa con todo su texto y su menú de siempre (18 dic 2026).
  - Para mostrar cuándo se corrió cada paso lee la FECHA de los archivos que ya
    están en `resultados/` (no los abre). El paso sugerido sale de comparar esas
    fechas: si un Excel es más nuevo que el último Word, sugiere correr el Word.
  - La opción «p» cuenta los marcadores [PENDIENTE] de los Word que ya existen y
    muestra sus motivos tal como los escribió `reporte_mip.py`.
  - Usa los colores y símbolos de `consola.py` (archivo compartido; no lo modifica).
"""
import os
import queue
import re
import shutil
import subprocess
import sys
import textwrap
import threading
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
REGISTROS = RESULTADOS / "Registros"      # texto completo de cada corrida en modo resumido
DETALLE = False                           # «d» del menú: ver todo el texto del programa al correrlo
RE_INDUSTRIA = re.compile(r"Industria (\d+) de (\d+): (.+)")   # línea de avance de consola.nivel
ANCHO_RESUMEN = 110                       # las filas del resumen se recortan a este ancho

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
def limpiar():
    """Borra la pantalla para que el menú se vea siempre solo, no debajo del texto de la corrida.
    Solo en una terminal de verdad (consola.py ya activó los códigos ANSI en Windows)."""
    if c.COLOR:
        print("\033[2J\033[H", end="", flush=True)


def mostrar_menu():
    limpiar()
    print()
    c.portada("PROGRAMA MIP · reportes por industria")
    textos = estados()
    for p in PASOS:
        print(f"  {c.pintar(p['clave'].ljust(3), c.NEGRITA)} {p['titulo'].ljust(36)} {textos[p['clave']]}")
    print(f"  {c.pintar('3'.ljust(3), c.NEGRITA)} Todo en orden (1, 1b y 2)")
    print("  " + c.pintar(c._CH * (c.ANCHO - 2), c.GRIS))
    print(f"  {c.pintar('p'.ljust(3), c.NEGRITA)} Ver los [PENDIENTE] de los Word")
    print(f"  {c.pintar('w'.ljust(3), c.NEGRITA)} Abrir la carpeta de los Word")
    print(f"  {c.pintar('d'.ljust(3), c.NEGRITA)} Texto al correr: "
          + ("completo, con el menú de cada programa" if DETALLE else "solo el resumen"))
    print(f"  {c.pintar('?'.ljust(3), c.NEGRITA)} Ayuda: qué hace cada paso y cuándo saltarlo")
    print(f"  {c.pintar('0'.ljust(3), c.NEGRITA)} Salir")
    print()
    c.nota("Letra más grande: Ctrl y la rueda del ratón (Windows) o Cmd y + (Mac).", sangria=2)


# ------------------------------------------------------------ acciones
def duracion_texto(segundos):
    minutos, segundos = divmod(int(segundos), 60)
    return f"{minutos} min {segundos} s" if minutos else f"{segundos} s"


def seguro(texto):
    """El texto con «?» en lugar de los caracteres que esta consola no puede escribir (cp1252)."""
    cod = getattr(sys.stdout, "encoding", None) or "utf-8"
    return texto.encode(cod, errors="replace").decode(cod, errors="replace")


def bloque_resumen(lineas):
    """El resumen que el programa escribe al final (desde su última línea «RESUMEN»), tal cual;
    si no lo escribió, sus últimas líneas con texto. No interpreta ni cambia nada."""
    con_texto = [l for l in lineas if l.strip()]
    ultimos = [i for i, l in enumerate(lineas) if "RESUMEN" in l]
    bloque = lineas[ultimos[-1]:] if ultimos else con_texto[-10:]
    while bloque and not bloque[-1].strip():
        bloque = bloque[:-1]
    return bloque


def pinta_avance(t0, avance):
    """Una sola línea que se reescribe: tiempo y en qué industria va. Solo en una terminal."""
    if not c.COLOR:
        return
    ancho = max(40, shutil.get_terminal_size((c.ANCHO + 16, 24)).columns - 1)
    texto = f"  {c.FLECHA} Trabajando... {duracion_texto(time.time() - t0)}  {avance}"
    print("\r" + seguro(texto[:ancho].ljust(ancho)), end="", flush=True)


def correr(paso):
    """Corre el programa del paso con el mismo Python que abrió este menú.
    Devuelve True si terminó sin error."""
    return correr_detalle(paso) if DETALLE else correr_resumido(paso)


def correr_resumido(paso, popen=None):
    """Corre el paso sin preguntas (el programa toma sus opciones recomendadas al no tener
    teclado), muestra una línea de avance y, al terminar, el resumen del propio programa. El
    texto completo queda en resultados/Registros/. No cambia lo que el programa calcula."""
    c.seccion(paso["titulo"])
    REGISTROS.mkdir(parents=True, exist_ok=True)
    registro = REGISTROS / f"paso{paso['clave']}_{datetime.now():%Y-%m-%d_%H%M%S}.txt"
    entorno = dict(os.environ, NO_COLOR="1", PYTHONIOENCODING="utf-8", PYTHONUNBUFFERED="1")
    t0, lineas, avance = time.time(), [], "empezando"
    proc = (popen or subprocess.Popen)(
        [sys.executable, str(RAIZ / paso["programa"])], cwd=str(RAIZ), stdin=subprocess.DEVNULL,
        stdout=subprocess.PIPE, stderr=subprocess.STDOUT, encoding="utf-8", errors="replace", env=entorno)
    cola = queue.Queue()

    def leer():
        for linea in proc.stdout:
            cola.put(linea.rstrip("\r\n"))
        cola.put(None)

    threading.Thread(target=leer, daemon=True).start()
    try:
        with open(registro, "w", encoding="utf-8") as f:
            while True:
                try:
                    linea = cola.get(timeout=0.5)
                except queue.Empty:
                    pinta_avance(t0, avance)
                    continue
                if linea is None:
                    break
                f.write(linea + "\n")
                lineas.append(linea)
                m = RE_INDUSTRIA.search(linea)
                if m:
                    avance = f"industria {m.group(1)} de {m.group(2)}: {m.group(3).split('  (')[0].strip()}"
                pinta_avance(t0, avance)
        codigo = proc.wait()
    except KeyboardInterrupt:
        proc.terminate()
        codigo = 130
    if c.COLOR:
        print("\r" + " " * max(40, shutil.get_terminal_size((c.ANCHO + 16, 24)).columns - 1) + "\r", end="")
    duracion = duracion_texto(time.time() - t0)
    for linea in bloque_resumen(lineas):
        corta = linea if len(linea) <= ANCHO_RESUMEN else linea[:ANCHO_RESUMEN - 3] + "..."
        print(seguro(corta))
    print()
    if codigo == 0:
        c.ok(f"{paso['titulo']} terminó en {duracion}.")
    elif codigo == 130:
        c.aviso(f"{paso['titulo']} se interrumpió (Ctrl+C) después de {duracion}.")
    else:
        c.error(f"{paso['titulo']} terminó con error (código {codigo}) después de {duracion}.")
    try:
        donde = registro.relative_to(RAIZ)
    except ValueError:
        donde = registro
    c.nota(f"Texto completo de la corrida: {donde}", sangria=2)
    if c.COLOR:
        print("\a", end="", flush=True)        # aviso sonoro al terminar
    return codigo == 0


def correr_detalle(paso):
    """El modo de antes: el programa con todo su texto y su menú de siempre."""
    c.seccion(paso["titulo"])
    t0 = time.time()
    try:
        r = subprocess.run([sys.executable, str(RAIZ / paso["programa"])], cwd=str(RAIZ))
        codigo = r.returncode
    except KeyboardInterrupt:
        codigo = 130
    duracion = duracion_texto(time.time() - t0)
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
    c.nota(envolver("Al correr un paso se ve solo el avance y el resumen; el texto completo queda "
                    "en resultados/Registros/. Con «d» cada programa abre con todo su texto y su "
                    "menú de siempre. Lo demás está en LEEME.txt.", 0), sangria=2)


def cambiar_detalle():
    global DETALLE
    DETALLE = not DETALLE


def pausa():
    c.pregunta(c.pintar("\n  Enter para volver al menú...", c.GRIS))


def main():
    acciones = {p["clave"]: (lambda p=p: correr(p)) for p in PASOS}
    acciones.update({"3": correr_todo, "p": ver_pendientes, "w": abrir_carpeta, "?": ayuda,
                     "d": cambiar_detalle})
    while True:
        mostrar_menu()
        op = c.pregunta("\n  Escribe una opción y presiona Enter: ", "0" if not sys.stdin.isatty() else "").lower()
        if op == "0":
            print()
            return
        if op not in acciones:
            if op:
                c.aviso("Opción no válida: escribe 1, 1b, 2, 3, p, w, d, ? o 0.")
                pausa()
            continue
        acciones[op]()
        if op not in ("w", "d"):
            pausa()


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print()
