# -*- coding: utf-8 -*-
"""consola.py — Mensajes de terminal legibles para quien no programa.

Archivo COMPARTIDO (PLAN_EQUIPO.md, sección 3): lo usan los dos pasos del
programa, `ejecutar.py` (EQUIPO EXCEL) y `reporte_mip.py` (EQUIPO WORD).
Solo cambia la PRESENTACIÓN de los mensajes: colores, símbolos, barra de
avance por industria y resumen final. Los textos de cálculo, verificación y
avisos siguen siendo los mismos que escribe cada programa.

No necesita instalar nada: usa únicamente la biblioteca estándar de Python
(3.8 o superior). Reglas de comportamiento:
  - Los colores se activan solo cuando la salida es una terminal de verdad.
    Si la salida va a un archivo (por ejemplo registro.txt), o si existe la
    variable de entorno NO_COLOR, no se escribe ningún código de color.
  - En Windows 10 o más nuevo se habilitan los colores de la consola; en una
    consola que no pueda escribir los símbolos ✔ ⚠ ✖ █ se usan equivalentes
    ASCII (OK, !!, XX, #).

Vocabulario (todo en español, pensado para la responsable y la tutora):
    portada(titulo, paso, de, subtitulo)   cabecera del programa y qué paso es
    nivel(i, n, nombre)                     empieza la industria i de n; devuelve
                                            el instante de inicio para fin_nivel
    paso(texto)        ▸ lo que el programa está haciendo ahora
    ok(texto)          ✔ algo terminó bien
    aviso(texto)       ⚠ algo que conviene saber, pero NO es error
    error(texto)       ✖ algo que impidió generar un resultado
    nota(texto)          detalle en gris, debajo de la línea anterior
    fin_nivel(t0)        "listo en X s"
    barra(i, n)          barra de avance de i sobre n industrias
    resumen(filas)       marcador final: una línea por industria y veredicto
    caja_alerta(titulo, lineas)   recuadro que explica una situación y qué hacer
    tarjeta_insumo(nombre, instrucciones, carpeta)
                                  recuadro para un archivo de datos que falta:
                                  busca su sección en un archivo de
                                  instrucciones (Markdown con renglón
                                  `Archivo: patrón`) y la muestra tal cual
    pregunta(texto, por_defecto)  input() con valor por defecto si el usuario
                                  da Enter o la entrada no es interactiva
    sin_codigos(texto)   quita los códigos de color (para registro.txt)
"""
import fnmatch
import os
import re
import sys
import textwrap
import time

ANCHO = 64          # ancho de portadas, recuadros y resumen, en caracteres


def _es_terminal():
    """True si stdout es una terminal interactiva y nadie pidió NO_COLOR."""
    if os.environ.get("NO_COLOR") is not None:
        return False
    try:
        return bool(sys.stdout.isatty())
    except Exception:          # stdout sustituido (p. ej. por un registro)
        return False


def _puede_escribir(texto):
    """True si la consola puede codificar estos caracteres (cp1252 no puede)."""
    try:
        texto.encode(getattr(sys.stdout, "encoding", None) or "utf-8")
        return True
    except Exception:
        return False


COLOR = _es_terminal()
if COLOR and os.name == "nt":
    os.system("")              # activa los colores ANSI en la consola de Windows

UNICODE = _puede_escribir("✔⚠✖▸█░╔═╗║╚╝┌─┐│└┘•")
if UNICODE:
    OK, AVISO, ERR, FLECHA, PUNTO = "✔", "⚠", "✖", "▸", "•"
    LLENO, VACIO = "█", "░"
    _ES, _EH, _EV, _EI, _ED, _EBI, _EBD = "╔", "═", "║", "╔", "╗", "╚", "╝"
    _CS, _CH, _CV, _CI, _CD, _CBI, _CBD = "┌", "─", "│", "┌", "┐", "└", "┘"
else:
    OK, AVISO, ERR, FLECHA, PUNTO = "OK", "!!", "XX", ">", "*"
    LLENO, VACIO = "#", "-"
    _ES = _EH = _EV = _EI = _ED = _EBI = _EBD = "="
    _CS = _CH = _CV = _CI = _CD = _CBI = _CBD = "-"

# códigos ANSI
VERDE, AMARILLO, ROJO, AZUL, GRIS, NEGRITA = "32", "33", "31", "36", "90", "1"


_RE_ANSI = re.compile(r"\x1b\[[0-9;]*m")


def sin_codigos(texto):
    """Quita los códigos de color: para escribir en un archivo (registro.txt)
    lo mismo que se ve en pantalla, pero sin basura."""
    return _RE_ANSI.sub("", str(texto))


def pintar(texto, codigo):
    """Devuelve el texto con color si la salida es una terminal; si no, igual."""
    return f"\033[{codigo}m{texto}\033[0m" if COLOR else str(texto)


def _marco(izq, hor, der):
    return izq + hor * ANCHO + der


def _linea_caja(texto, vertical, color):
    """Una fila interior del recuadro, con el texto ajustado al ancho."""
    return pintar(vertical, color) + f"  {texto}".ljust(ANCHO) + pintar(vertical, color)


def _ajustar(texto, ancho):
    """Parte un texto largo en líneas que quepan en el recuadro; conserva las
    líneas vacías y la sangría inicial de cada línea."""
    salida = []
    for linea in str(texto).splitlines() or [""]:
        if not linea.strip():
            salida.append("")
            continue
        sangria = len(linea) - len(linea.lstrip(" "))
        partes = textwrap.wrap(linea.strip(), width=ancho - sangria) or [""]
        salida.extend(" " * sangria + p for p in partes)
    return salida


# ----------------------------------------------------------------- portada
def portada(titulo, paso=None, de=None, subtitulo=""):
    """Cabecera del programa. `paso`/`de` dicen en qué paso del flujo estamos
    (1 de 2 = Excel, 2 de 2 = Word) para que quien corre el programa sepa qué
    sigue después."""
    print(pintar(_marco(_EI, _EH, _ED), AZUL))
    for l in _ajustar(titulo, ANCHO - 2):
        print(pintar(_EV, AZUL) + pintar(f"  {l}".ljust(ANCHO), NEGRITA) + pintar(_EV, AZUL))
    if paso is not None:
        etiqueta = f"PASO {paso} de {de}" + (f": {subtitulo}" if subtitulo else "")
        for l in _ajustar(etiqueta, ANCHO - 2):
            print(pintar(_EV, AZUL) + pintar(f"  {l}".ljust(ANCHO), GRIS) + pintar(_EV, AZUL))
    print(pintar(_marco(_EBI, _EH, _EBD), AZUL))


def seccion(titulo):
    """Título de una parte del programa (p. ej. el menú)."""
    print("\n" + pintar(f"{_CH * 2} {titulo} " + _CH * max(2, ANCHO - 4 - len(titulo)), AZUL))


# ------------------------------------------------------------ avance
def barra(i, n, ancho=20):
    """Barra de avance: i industrias terminadas de n."""
    n = max(int(n), 1)
    k = max(0, min(ancho, round(ancho * i / n)))
    return pintar(LLENO * k, VERDE) + pintar(VACIO * (ancho - k), GRIS) + f" {i}/{n}"


def nivel(i, n, nombre):
    """Anuncia que empieza la industria i de n. Devuelve el instante de inicio
    (para fin_nivel)."""
    print(f"\n{barra(i - 1, n)}  {pintar(f'Industria {i} de {n}:', GRIS)} {pintar(nombre, NEGRITA)}")
    return time.time()


def fin_nivel(t0):
    """Cierra la industria con el tiempo que tardó."""
    print(f"   {pintar('listo en %.1f s' % (time.time() - t0), GRIS)}")


def completo(n, texto="corrida completa"):
    """Barra llena al terminar todas las industrias."""
    print(f"\n{barra(n, n)}  {pintar(texto, NEGRITA)}")


# ------------------------------------------------------------ mensajes
def _mensaje(simbolo, color, texto, sangria=3):
    lineas = str(texto).splitlines() or [""]
    print(" " * sangria + pintar(simbolo, color) + " " + lineas[0])
    for l in lineas[1:]:
        print(" " * (sangria + len(simbolo) + 1) + l)


def paso(texto):
    """▸ lo que el programa está haciendo en este momento."""
    _mensaje(FLECHA, AZUL, texto)


def ok(texto):
    """✔ algo que terminó bien."""
    _mensaje(OK, VERDE, texto)


def aviso(texto):
    """⚠ algo que conviene saber; NO es un error y no detiene nada."""
    _mensaje(AVISO, AMARILLO, texto)


def error(texto):
    """✖ algo que impidió generar un resultado."""
    _mensaje(ERR, ROJO, texto)


def nota(texto, sangria=5):
    """Detalle en gris debajo de la línea anterior (rutas, hojas leídas...)."""
    for l in str(texto).splitlines() or [""]:
        print(" " * sangria + pintar(l, GRIS))


def lista(items, sangria=5):
    """Viñetas en gris, una por elemento."""
    for it in items:
        print(" " * sangria + pintar(f"{PUNTO} {it}", GRIS))


# ------------------------------------------------------------ resumen
def resumen(filas, titulo="RESUMEN DE LA CORRIDA"):
    """Marcador final. `filas`: lista de (industria, estado, detalle) con estado
    'ok', 'aviso' o 'error'. Cierra con un veredicto en una línea."""
    simbolos = {"ok": pintar(OK, VERDE), "aviso": pintar(AVISO, AMARILLO),
                "error": pintar(ERR, ROJO)}
    print("\n" + pintar(f"{_CH * 2} {titulo} " + _CH * max(2, ANCHO - 4 - len(titulo)), AZUL))
    ancho_nombre = max([len(str(f[0])) for f in filas] + [10])
    for industria, estado, detalle in filas:
        s = simbolos.get(estado, simbolos["aviso"])
        print(f"  {s} {str(industria).ljust(ancho_nombre)}  {detalle}")
    n_err = sum(1 for f in filas if f[1] == "error")
    n_av = sum(1 for f in filas if f[1] == "aviso")
    print()
    if not filas:
        print(pintar(f"  {ERR} No se generó nada.", ROJO))
    elif n_err:
        print(pintar(f"  {ERR} {n_err} industria(s) con ERROR: revisa las líneas marcadas "
                     f"con {ERR} más arriba.", ROJO))
    elif n_av:
        print(pintar(f"  {AVISO} Todo generado; {n_av} industria(s) con avisos "
                     "(no son errores; están marcados arriba).", AMARILLO))
    else:
        print(pintar(f"  {OK} Todo generado sin errores ni avisos.", VERDE))


# ------------------------------------------------------------ recuadro y pregunta
def caja_alerta(titulo, lineas, color=AMARILLO, simbolo=None):
    """Recuadro que explica una situación y qué hacer. `lineas` puede ser una
    lista de textos o un solo texto con saltos de línea."""
    if simbolo is None:
        simbolo = AVISO if color == AMARILLO else (ERR if color == ROJO else OK)
    if isinstance(lineas, str):
        lineas = lineas.splitlines()
    print("\n" + pintar(_marco(_CI, _CH, _CD), color))
    for l in _ajustar(f"{simbolo} {titulo}", ANCHO - 2):
        print(pintar(_CV, color) + pintar(f"  {l}".ljust(ANCHO), NEGRITA) + pintar(_CV, color))
    print(_linea_caja("", _CV, color))
    for texto in lineas:
        for l in _ajustar(texto, ANCHO - 2):
            print(_linea_caja(l, _CV, color))
    print(pintar(_marco(_CBI, _CH, _CBD), color))


# ----------------------------------------------------- tarjeta de insumo que falta
def instrucciones_insumo(nombre, ruta_instrucciones):
    """Busca en un archivo de instrucciones (Markdown) la sección que habla del
    archivo `nombre`. Cada sección empieza con `## Título` y trae un renglón
    `Archivo: patrón` (patrón con comodines, como `EMIM_indices_*.xlsx`).
    Devuelve (titulo, lineas) con el texto de la sección sin ese renglón, o
    (None, []) si no hay archivo de instrucciones o ninguna sección coincide.

    Regla de coincidencia, en este orden: el patrón de la sección describe al
    nombre (o al revés, si `nombre` también trae comodines); si ninguno,
    la sección cuyo prefijo antes del primer comodín sea el más largo que
    comparta `nombre`, prefiriendo la misma extensión. Así `S9_inpc_2026.iqy`
    cae en la sección `S9_inpc_*.iqy` y una copia `S9_inpc_2026-10-29.csv`
    en la de las copias CSV (`*_????-??-??.csv`).

    No decide nada sobre datos: solo localiza y devuelve texto escrito por las
    personas, para que una ruta del INEGI se corrija en el .md y no aquí."""
    nombre = str(nombre)
    try:
        texto = open(ruta_instrucciones, encoding="utf-8").read()
    except OSError:
        return None, []
    secciones, titulo, cuerpo = [], None, []
    for linea in texto.splitlines():
        if linea.startswith("## "):
            if titulo is not None:
                secciones.append((titulo, cuerpo))
            titulo, cuerpo = linea[3:].strip(), []
        elif titulo is not None:
            cuerpo.append(linea.rstrip())
    if titulo is not None:
        secciones.append((titulo, cuerpo))

    def _extension(t):
        return t.rsplit(".", 1)[-1].lower() if "." in t else ""

    def _prefijo(patron):
        corte = [i for i in (patron.find("*"), patron.find("?"), patron.find("[")) if i >= 0]
        return patron[:min(corte)] if corte else patron

    mejor, puntaje = None, None
    for tit, lineas in secciones:
        patrones = [l.split(":", 1)[1].split() for l in lineas if l.startswith("Archivo:")]
        patrones = [p for grupo in patrones for p in grupo]
        if not patrones:
            continue
        cuerpo_sin = [l for l in lineas if not l.startswith("Archivo:")]
        for patron in patrones:
            if fnmatch.fnmatch(nombre, patron) or fnmatch.fnmatch(patron, nombre):
                return tit, _recortar_vacias(cuerpo_sin)
            pref = _prefijo(patron)
            misma_ext = _extension(patron) == _extension(nombre)
            if (pref and not nombre.startswith(pref)) or (not pref and not misma_ext):
                continue
            # (misma extensión, largo del prefijo): primero la extensión, luego el prefijo
            actual = (1 if misma_ext else 0, len(pref))
            if puntaje is None or actual > puntaje:
                mejor, puntaje = (tit, _recortar_vacias(cuerpo_sin)), actual
    return mejor if mejor else (None, [])


def _recortar_vacias(lineas):
    """Quita las líneas vacías del principio y del final de una sección y junta
    en un solo párrafo cada renglón con sus continuaciones (las líneas sangradas
    que le siguen), para que el recuadro las reparta a su ancho. Un renglón que
    empieza con número y paréntesis, "1) ...", es un paso y abre párrafo propio
    con sangría de dos espacios."""
    parrafos = []
    for linea in lineas:
        if not linea.strip():
            parrafos.append("")
        elif not linea.startswith(" ") or re.match(r"\s+\d+\)\s", linea) or not parrafos \
                or not parrafos[-1]:
            sangria = "  " if linea.startswith(" ") else ""
            parrafos.append(sangria + linea.strip())
        else:
            parrafos[-1] = parrafos[-1] + " " + linea.strip()
    while parrafos and not parrafos[0]:
        parrafos = parrafos[1:]
    while parrafos and not parrafos[-1]:
        parrafos = parrafos[:-1]
    return parrafos


def tarjeta_insumo(nombre, ruta_instrucciones, carpeta=None, color=AMARILLO):
    """Recuadro para un archivo de datos que falta: dice cuál es, en qué carpeta
    debería estar y muestra la sección de `ruta_instrucciones` que explica de
    qué herramienta del INEGI sale y cómo se descarga. Si no hay sección, lo
    dice y pide agregarla al archivo de instrucciones (no inventa pasos).
    Devuelve True si encontró instrucciones."""
    titulo, lineas = instrucciones_insumo(nombre, ruta_instrucciones)
    donde = f" en {carpeta}" if carpeta else ""
    if titulo is None:
        caja_alerta(f"Falta el archivo {nombre}{donde}",
                    [f"No hay instrucciones para este archivo en {ruta_instrucciones}.",
                     "Agrega ahí una sección '## ...' con un renglón 'Archivo: <patrón>' "
                     "que diga de dónde se descarga y cómo se llama."], color=color)
        return False
    caja_alerta(f"Falta el archivo {nombre}{donde}", [titulo, ""] + lineas, color=color)
    return True


def pregunta(texto, por_defecto=""):
    """input() que devuelve `por_defecto` si el usuario solo da Enter o si no
    hay entrada interactiva (botón de play de un editor, redirección)."""
    try:
        resp = input(texto).strip()
    except (EOFError, OSError):
        print()
        return por_defecto
    return resp or por_defecto
