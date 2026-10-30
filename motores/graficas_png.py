# -*- coding: utf-8 -*-
"""
GRÁFICAS PNG PARA EL WORD  (02_Graficas_Excel.md, "Carpeta graficas/ con PNG";
PLAN_EQUIPO.md 5.3)
===================================================================================
Este archivo NO se ejecuta solo: lo llama motores/mip_por_industria.py al final de
build_industria(), cuando las hojas de datos ya están escritas en el libro.

QUÉ HACE
    Deja junto a cada MIP_[Industria]_Resultados.xlsx, en la carpeta graficas/, los
    siete PNG que el Word inserta tal cual (el octavo, origen_comparativo.png, lo
    genera comparativos.py):

        proveedores.png                 barras horizontales, Top 10 + Resto (último bloque de InsTot, sin Total)
        origen.png                      barras divergentes Nacional / Importada, Total ajustado + Top 10 + Resto
        clientes.png                    barras horizontales, Top + Resto (último bloque de Clientes, sin DI)
        demanda_intermedia_final.png    pastel Demanda intermedia / Demanda final (bloque A de Demandas)
        demanda_final_componentes.png   pastel Consumo privado y de gobierno / Exportaciones (bloque D de Demandas)
        vbp_insumos.png                 columnas "Insumos totales", cinco conceptos (Comparativos B)
        vbp_vab.png                     columnas "Valor agregado bruto", cinco conceptos (Comparativos B)

    Los datos salen de las hojas ya escritas (el ÚLTIMO bloque de cada una, que es el
    agregado de industria cuando hay dos o más unidades SCIAN): aquí no se calcula ni
    se redondea nada. Todo se detecta por contenido (títulos, encabezados, filas
    Total / Resto), nunca por posición fija.

    Aspecto: pasteles naranja y azul con el porcentaje dentro de la rebanada y
    columnas azul claro y durazno, como en la maqueta de la responsable
    (ModeloMaqueta_2.docx). Proveedores, origen y clientes eran tablas en la
    maqueta; por observación de la tutora (sep 2026) se dibujan como barras
    moradas (#7030A0; en origen, #D0ACBB para Importada), la paleta de las
    Chartsheets. Letra Arial, sin título ni fuente dentro de la imagen (los pone
    el Word), fondo blanco, 200 ppp. Pasteles y columnas usan los tamaños con que
    el Word dibuja sus versiones provisionales; las barras calculan su alto según
    el número de categorías y de renglones de sus etiquetas.

    Si a una gráfica le falta su dato, no se genera el PNG y se avisa: el Word usa
    entonces su dibujo provisional y lo marca. Nunca se inventa una cifra.

PALETA (pendiente P-5 del prompt 02: qué paleta manda en los PNG)
    Se cambian las constantes de abajo y nada más.
"""
import re
import textwrap
from math import cos, radians, sin
from pathlib import Path

# ------------------- paleta (maqueta de la responsable) -------------------
ENCABEZADO_INSUMOS = "94DCF8"     # azul: tablas de proveedores y de origen
ENCABEZADO_CLIENTES = "E49EDD"    # rosa: tabla de clientes
PASTEL_AZUL = "1F6E8C"            # demanda intermedia / consumo privado y de gobierno (texto blanco)

# Rótulo del consumo final en la hoja Demandas y en su pastel: es CP + CG (consumo de los
# hogares y del gobierno), por eso no dice solo "privado" (decisión 7 del 3 oct 2026, tarea
# E10; antes "Consumo Privado", PLAN_EQUIPO 9.22 e). Una sola constante: mip_por_industria.py
# escribe con ella el encabezado y aquí se busca el mismo texto, así no pueden desalinearse.
# El Word acepta este rótulo y el anterior (W7).
ROTULO_CONSUMO = "Consumo privado y de gobierno"
PASTEL_NARANJA = "ED7D31"         # demanda final / exportaciones (texto negro)
COLUMNAS_INSUMOS = "BDD7EE"       # mismos colores que las Chartsheets Gvbpinsumos y Gvbpvab
COLUMNAS_VAB = "F8CBAD"           # (comparativos.py: COLOR_INSUMOS y COLOR_VAB)
BORDE_TABLA = "BFBFBF"
FUENTE = ["Arial", "Liberation Sans", "DejaVu Sans"]

CARPETA_PNG = "graficas"
DPI_PNG = 200
# Tamaño del texto en proveedores, origen y clientes (pt en el PNG).
# Word inserta estas imágenes a 17.8 cm de ancho; con bbox "tight" el PNG
# mide ~31-32 cm, así que el texto se imprime a ~0.56 de este valor.
# Medido sep 2026 (Cerveza): 11 pt -> ~6.5 pt impresos; 14 pt -> ~7.8-8.0 pt.
# Subir más rinde poco: las etiquetas ensanchan el PNG y Word lo reduce más.
TAM_TEXTO_BARRAS = 14
ALTO_FILA_BARRAS = 0.52   # pulgadas por fila de barra (valor que ya usaba el código)
ARCHIVOS = {
    "proveedores": "proveedores.png",
    "origen": "origen.png",
    "clientes": "clientes.png",
    "demanda_ab": "demanda_intermedia_final.png",
    "demanda_d": "demanda_final_componentes.png",
    "vbp_insumos": "vbp_insumos.png",
    "vbp_vab": "vbp_vab.png",
}
# Tamaños (pulgadas) iguales a los del dibujo provisional de reporte_mip.py
ANCHO_TABLA = 11.0        # el Word la inserta a 7.0"
TAMANO_PASTEL = (10.4, 5.2)   # a 5.0"
TAMANO_COLUMNAS = (7.4, 4.8)  # a 3.4" cada una

NIVEL_SCIAN = {2: "Sector SCIAN", 3: "Subsector SCIAN", 4: "Rama SCIAN", 6: "Clase SCIAN"}
RE_CODIGO = re.compile(r"^\s*(\d{2,6}(?:-\d{2})?)\s*-\s*(.*?)\s*$")


# ------------------- lectura de las hojas ya escritas -------------------
def _texto(v):
    return v.strip() if isinstance(v, str) else ""


def _es_num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def _f1(v):
    return f"{v:.1f}" if _es_num(v) else "n.d."


def _filas(ws):
    return [tuple(r) for r in ws.iter_rows(values_only=True)]


def _etiqueta(fila):
    """Texto de la fila: la columna A o, si va vacía, la B (filas Total y Resto)."""
    for v in fila[:2]:
        if isinstance(v, str) and v.strip():
            return v.strip()
    return ""


def _es_titulo(fila):
    """Título de bloque: 'código - nombre' o 'Agregado de industria' sin cifras en la fila."""
    t = _texto(fila[0]) if fila else ""
    if not t or any(_es_num(c) for c in fila[1:]):
        return False
    return RE_CODIGO.match(t) is not None or t.lower().startswith("agregado de industria")


def _ultimo_num(fila):
    for v in reversed(fila):
        if _es_num(v):
            return float(v)
    return None


def _nivel(codigos):
    largo = max((len(c.split("-")[0]) for c in codigos if c), default=6)
    return NIVEL_SCIAN.get(largo, "Código SCIAN")


def _ultimo_bloque_ranking(ws):
    """InsTot y Clientes: (titulo, fila_ini, fila_fin, inicial, filas, resto).
    filas = [(codigo, concepto, pct)]; inicial y resto = valor o None."""
    filas = _filas(ws)
    bloques = []
    i = 0
    while i < len(filas):
        if _es_titulo(filas[i]):
            b = {"titulo": _texto(filas[i][0]), "ini": i, "fin": i, "inicial": None,
                 "filas": [], "resto": None}
            i += 1
            while i < len(filas) and any(c is not None for c in filas[i]) and not _es_titulo(filas[i]):
                f = filas[i]
                e = _etiqueta(f)
                el = e.lower()
                v = _ultimo_num(f)
                if el.startswith("total") or el.startswith("di -"):
                    b["inicial"] = v
                elif el.startswith("resto"):
                    b["resto"] = v
                elif RE_CODIGO.match(e) and v is not None:
                    m = RE_CODIGO.match(e)
                    b["filas"].append((m.group(1), m.group(2), v))
                elif re.match(r"^\d{2,6}(?:-\d{2})?$", e) and v is not None:
                    b["filas"].append((e, _texto(f[1]) if len(f) > 1 else "", v))
                b["fin"] = i
                i += 1
            bloques.append(b)
        else:
            i += 1
    return bloques[-1] if bloques else None


def _ultimo_bloque_origen(ws):
    """Origen: (titulo, ini, fin, total=(nac, imp), filas=[(codigo, concepto, nac, imp)])."""
    filas = _filas(ws)
    bloques = []
    i = 0
    while i < len(filas):
        if _es_titulo(filas[i]):
            b = {"titulo": _texto(filas[i][0]), "ini": i, "fin": i, "total": None, "filas": [], "cols": {}}
            i += 1
            if i < len(filas):
                for j, c in enumerate(filas[i]):
                    cl = _texto(c).lower()
                    if cl.startswith("nacional"):
                        b["cols"]["nac"] = j
                    elif cl.startswith("importada"):
                        b["cols"]["imp"] = j
                i += 1
            cn, ci = b["cols"].get("nac", 3), b["cols"].get("imp", 4)
            while i < len(filas) and any(c is not None for c in filas[i]) and not _es_titulo(filas[i]):
                f = list(filas[i]) + [None] * 6
                e = _etiqueta(f)
                nac = float(f[cn]) if _es_num(f[cn]) else None
                imp = float(f[ci]) if _es_num(f[ci]) else None
                if e.lower().startswith("total"):
                    b["total"] = (nac, imp)
                elif e:
                    b["filas"].append((e, _texto(f[1]), nac, imp))
                b["fin"] = i
                i += 1
            bloques.append(b)
        else:
            i += 1
    return bloques[-1] if bloques else None


def _ultima_fila_demandas(ws, patron):
    """Última fila de datos del bloque cuyo título cumple el patrón:
    (numero_fila, {encabezado: valor})."""
    filas = _filas(ws)
    i = next((k for k, f in enumerate(filas) if re.search(patron, _texto(f[0] if f else None), re.I)), None)
    if i is None or i + 1 >= len(filas):
        return None, None
    enc = [_texto(c) for c in filas[i + 1]]
    ultima = None
    for k in range(i + 2, len(filas)):
        f = filas[k]
        if not any(c is not None for c in f) or re.match(r"^[A-D]\.\s", _texto(f[0])):
            break
        ultima = k
    if ultima is None:
        return None, None
    return ultima, {e: (float(v) if _es_num(v) else None) for e, v in zip(enc, filas[ultima]) if e}


def _comparativos_b(ws):
    """[(concepto, insumos, vab)] del bloque B y (fila_ini, fila_fin)."""
    filas = _filas(ws)
    i = next((k for k, f in enumerate(filas) if _texto(f[0] if f else None).startswith("B.")), None)
    if i is None:
        return [], None
    datos, fin = [], i + 2
    for k in range(i + 2, len(filas)):
        f = list(filas[k]) + [None, None, None]
        con = _texto(f[0])
        if not con:
            break
        datos.append((con, float(f[1]) if _es_num(f[1]) else None, float(f[2]) if _es_num(f[2]) else None))
        fin = k
    return datos, (i + 2, fin)


# ------------------- dibujo -------------------
def _plt():
    import matplotlib
    matplotlib.use("Agg")                   # sin ventana: solo genera archivos
    matplotlib.rcParams["font.family"] = "sans-serif"
    matplotlib.rcParams["font.sans-serif"] = FUENTE + list(matplotlib.rcParams["font.sans-serif"])
    import matplotlib.pyplot as plt
    return plt


def _tabla(ruta, encabezados, filas, color_hdr, anchos, alinea, negritas=()):
    """Tabla como imagen, al estilo de las tablas de Excel pegadas en la maqueta.
    encabezados: textos de la fila de encabezado; filas: listas de textos;
    anchos: fracción del ancho por columna (suman 1); alinea: 'l', 'c' o 'r' por
    columna; negritas: índices de filas en negrita (la fila Total)."""
    plt = _plt()
    from matplotlib.patches import Rectangle
    # texto partido según lo que cabe en cada columna (≈ 9 caracteres por pulgada a 12 pt)
    celdas_filas = []
    for fila in filas:
        celdas = []
        for texto, w in zip(fila, anchos):
            cpl = max(6, int(ANCHO_TABLA * w * 9.0) - 2)
            celdas.append(textwrap.wrap(str(texto), cpl, break_long_words=False) or [""])
        celdas_filas.append(celdas)
    h_hdr = 0.50
    alturas = [0.40 + 0.21 * (max(len(c) for c in celdas) - 1) for celdas in celdas_filas]
    alto = h_hdr + sum(alturas) + 0.06
    fig = plt.figure(figsize=(ANCHO_TABLA, alto), dpi=DPI_PNG)
    ax = fig.add_axes([0, 0, 1, 1])
    ax.set_xlim(0, 1)
    ax.set_ylim(0, 1)
    ax.axis("off")
    x0 = [sum(anchos[:k]) for k in range(len(anchos))]
    pad = 0.012

    def y_de(pulgadas_desde_arriba):
        return 1 - (0.03 + pulgadas_desde_arriba) / alto

    def poner(texto, col, yc, negrita=False, tam=12):
        a = alinea[col]
        x = x0[col] + pad if a == "l" else (x0[col] + anchos[col] - pad if a == "r" else x0[col] + anchos[col] / 2)
        ax.text(x, yc, texto, ha={"l": "left", "r": "right", "c": "center"}[a], va="center",
                fontsize=tam, fontweight="bold" if negrita else "normal", linespacing=1.1)

    # encabezado de color, texto en negrita y centrado
    ax.add_patch(Rectangle((0, y_de(h_hdr)), 1, h_hdr / alto, facecolor="#" + color_hdr,
                           edgecolor="#" + BORDE_TABLA, linewidth=0.8))
    for col, e in enumerate(encabezados):
        ax.text(x0[col] + anchos[col] / 2, y_de(h_hdr / 2), e, ha="center", va="center",
                fontsize=12.5, fontweight="bold", linespacing=1.1)
    # cuerpo: cuadrícula gris clara
    y = h_hdr
    for k, (celdas, h) in enumerate(zip(celdas_filas, alturas)):
        for col, w in enumerate(anchos):
            ax.add_patch(Rectangle((x0[col], y_de(y + h)), w, h / alto, facecolor="white",
                                   edgecolor="#" + BORDE_TABLA, linewidth=0.8))
        for col, lineas in enumerate(celdas):
            poner("\n".join(lineas), col, y_de(y + h / 2), negrita=(k in negritas))
        y += h
    fig.savefig(ruta, facecolor="white")
    plt.close(fig)


def _posiciones_filas(etiquetas):
    """Centro vertical de cada barra, en unidades de fila.

    Una etiqueta de 1 o 2 renglones ocupa 1 fila (como antes). Cada renglón
    a partir del tercero agrega el alto de un renglón de texto, para que las
    etiquetas largas no se encimen con sus vecinas (revisión visual sep 2026).
    Devuelve (posiciones, total_de_filas).
    """
    renglon = TAM_TEXTO_BARRAS * 1.2 / 72 / ALTO_FILA_BARRAS
    posiciones, acumulado = [], 0.0
    for e in etiquetas:
        extra = max(0, e.count("\n") - 1) * renglon
        acumulado += extra / 2
        posiciones.append(acumulado)
        acumulado += 1 + extra / 2
    return posiciones, acumulado


def _barras_horizontales(ruta, filas, color):
    """Barras horizontales para proveedores y clientes.
    filas = [(etiqueta, porcentaje)].
    No recalcula valores: solo representa los porcentajes ya escritos en el Excel.
    """
    plt = _plt()

    datos = [(str(etq), float(v)) for etq, v in filas if _es_num(v)]
    if not datos:
        return

    etiquetas = [d[0] for d in datos]
    vals = [d[1] for d in datos]

    partidas = ["\n".join(textwrap.wrap(e, 42, break_long_words=False)) for e in etiquetas]
    y, total_filas = _posiciones_filas(partidas)

    alto = max(4.8, ALTO_FILA_BARRAS * total_filas + 1.0)
    fig, ax = plt.subplots(figsize=(11.0, alto), dpi=DPI_PNG)

    ax.barh(y, vals, color="#" + color, height=0.68)

    ax.set_yticks(y)
    ax.set_yticklabels(partidas, fontsize=TAM_TEXTO_BARRAS)
    ax.invert_yaxis()

    maximo = max(vals) if vals else 100.0
    margen = max(3.0, maximo * 0.18)
    ax.set_xlim(0, maximo + margen)

    for k, v in enumerate(vals):
        ax.text(
            v + maximo * 0.015,
            y[k],
            f"{v:.1f}",
            ha="left",
            va="center",
            fontsize=TAM_TEXTO_BARRAS,
        )

    ax.set_xticks([])
    ax.tick_params(axis="y", length=0)

    for lado in ("top", "right", "bottom", "left"):
        ax.spines[lado].set_visible(False)

    fig.savefig(ruta, bbox_inches="tight", facecolor="white")
    plt.close(fig)


def _barras_divergentes(ruta, filas, color_nacional, color_importada):
    """Barras divergentes Nacional / Importada.
    filas = [(etiqueta, nacional, importada)].
    Nacional se dibuja a la izquierda solo para visualización;
    las etiquetas conservan la magnitud positiva.
    """
    plt = _plt()

    datos = [
        (str(etq), float(nac), float(imp))
        for etq, nac, imp in filas
        if _es_num(nac) and _es_num(imp)
    ]
    if not datos:
        return

    etiquetas = [d[0] for d in datos]
    nac = [d[1] for d in datos]
    imp = [d[2] for d in datos]
    nac_graf = [-v for v in nac]

    partidas = ["\n".join(textwrap.wrap(e, 38, break_long_words=False)) for e in etiquetas]
    y, total_filas = _posiciones_filas(partidas)

    alto = max(5.0, ALTO_FILA_BARRAS * total_filas + 1.4)
    fig, ax = plt.subplots(figsize=(11.0, alto), dpi=DPI_PNG)
    ax.barh(y, nac_graf, color="#" + color_nacional, height=0.68, label="Nacional")
    ax.barh(y, imp, color="#" + color_importada, height=0.68, label="Importada")

    ax.set_yticks(y)
    ax.set_yticklabels(partidas, fontsize=TAM_TEXTO_BARRAS)
    ax.invert_yaxis()

    maximo = max(nac + imp) if (nac or imp) else 100.0
    limite = maximo * 1.20
    ax.set_xlim(-limite, limite)

    for k, (vn, vi) in enumerate(zip(nac, imp)):
        ax.text(
            -vn - limite * 0.015,
            y[k],
            f"{vn:.1f}",
            ha="right",
            va="center",
            fontsize=TAM_TEXTO_BARRAS - 0.5,
        )
        ax.text(
            vi + limite * 0.015,
            y[k],
            f"{vi:.1f}",
            ha="left",
            va="center",
            fontsize=TAM_TEXTO_BARRAS - 0.5,
        )

    ax.axvline(0, color="#BFBFBF", linewidth=0.8)
    ax.set_xticks([])
    ax.tick_params(axis="y", length=0)

    for lado in ("top", "right", "bottom", "left"):
        ax.spines[lado].set_visible(False)

    ax.legend(
        loc="lower center",
        bbox_to_anchor=(0.5, -0.08),
        ncol=2,
        frameon=False,
        fontsize=TAM_TEXTO_BARRAS,
    )

    fig.savefig(ruta, bbox_inches="tight", facecolor="white")
    plt.close(fig)
def _pastel(ruta, items):
    """Pastel de dos rebanadas como el de la maqueta: empieza arriba, gira en el
    sentido del reloj, nombre y porcentaje dentro de la rebanada.
    items: [(etiqueta, valor, color_relleno, color_texto)], valores en porcentaje."""
    plt = _plt()
    vals = [max(v, 0.0) for _e, v, _c, _t in items]
    fig, ax = plt.subplots(figsize=TAMANO_PASTEL, dpi=DPI_PNG)
    rebanadas, _ = ax.pie(vals, colors=["#" + c for _e, _v, c, _t in items], startangle=90,
                          counterclock=False,
                          wedgeprops={"edgecolor": "white", "linewidth": 3 if all(v > 0 for v in vals) else 0})
    ax.set_aspect("equal")
    ax.axis("off")
    for (etq, v, _c, ctexto), reb in zip(items, rebanadas):
        ang = radians((reb.theta1 + reb.theta2) / 2)
        cx, cy = cos(ang), sin(ang)
        texto = "\n".join(textwrap.wrap(etq, 12, break_long_words=False)) + f"\n{v:.1f}%"
        if v >= 20.0:
            radio = 0.0 if (reb.theta2 - reb.theta1) >= 359.9 else 0.55
            ax.text(cx * radio, cy * radio, texto, ha="center", va="center", fontsize=15, color="#" + ctexto,
                    linespacing=1.15)
        else:
            # rebanada delgada (o nula): el texto no cabe dentro; va afuera, en negro,
            # unido a la rebanada por una línea guía que dobla hacia el costado
            lado = 1 if cx >= 0 else -1
            ax.plot([cx * 1.0, cx * 1.15, lado * 1.42], [cy * 1.0, cy * 1.15, cy * 1.15],
                    color="#8C8C8C", lw=1.0, solid_capstyle="round")
            ax.text(lado * 1.46, cy * 1.15, texto, ha="left" if lado > 0 else "right", va="center",
                    fontsize=14, color="black", linespacing=1.15)
    fig.savefig(ruta, bbox_inches="tight", facecolor="white")
    plt.close(fig)


def _columnas(ruta, filas, idx, color):
    """Columnas de un componente del VBP (idx 1 = insumos, 2 = VAB) para los cinco
    conceptos, como la gráfica de la maqueta: valor encima, sin ejes."""
    plt = _plt()
    filas = [f for f in filas if f[idx] is not None]
    filas = sorted(filas, key=lambda f: f[idx], reverse=(idx == 1))

    fig, ax = plt.subplots(figsize=TAMANO_COLUMNAS, dpi=DPI_PNG)
    x = list(range(len(filas)))
    vals = [f[idx] for f in filas]
    ax.bar(x, vals, color="#" + color, width=0.68)
    for k, v in enumerate(vals):
        ax.text(k, v + 1.5, f"{v:.1f}", ha="center", va="bottom", fontsize=15)
    ax.set_xticks(x)
    ax.set_xticklabels(["\n".join(textwrap.wrap(f[0], 13, break_long_words=False)) for f in filas], fontsize=11)
    ax.set_ylim(0, (max(vals) if vals else 100) * 1.18)
    ax.set_yticks([])
    ax.tick_params(axis="x", length=0)
    for lado in ("top", "right", "left"):
        ax.spines[lado].set_visible(False)
    ax.spines["bottom"].set_color("#BFBFBF")
    fig.savefig(ruta, bbox_inches="tight", facecolor="white")
    plt.close(fig)


# ------------------- punto de entrada -------------------
def exportar_graficas(wb, carpeta):
    """Genera los siete PNG en <carpeta>/graficas/ a partir de las hojas del libro.
    Devuelve (descripciones, avisos) para documentarlos en Validacion, con el mismo
    formato que las Chartsheets: 'archivo <- Hoja!rango (qué se graficó)'."""
    descripciones, avisos = [], []
    try:
        _plt()
    except Exception as e:
        return descripciones, [f"PNG para el Word: no se pudo usar matplotlib ({e}); sin imágenes"]
    destino = Path(carpeta) / CARPETA_PNG
    destino.mkdir(parents=True, exist_ok=True)
    hojas = wb.sheetnames

    def bloque_txt(titulo):
        return "agregado de industria" if titulo.lower().startswith("agregado") else "unidad única"

   # 1) proveedores.png: último bloque de InsTot, Total + Top 10 + Resto
    b = _ultimo_bloque_ranking(wb["InsTot"]) if "InsTot" in hojas else None
    if b and b["filas"]:
        filas = [(n, p) for _c, n, p in b["filas"]]

        if b["resto"] is not None:
            filas.append(("Resto de las actividades", b["resto"]))

        _barras_horizontales(
            destino / ARCHIVOS["proveedores"],
            filas,
            "7030A0"
        )

        descripciones.append(
            f"{ARCHIVOS['proveedores']} <- InsTot!A{b['ini'] + 1}:C{b['fin'] + 1} "
            f"(Top 10 + Resto, {bloque_txt(b['titulo'])})"
        )
    else:
        avisos.append(
            f"PNG {ARCHIVOS['proveedores']}: InsTot sin bloque legible; no se generó"
        )

    # 2) origen.png: último bloque de Origen, Total ajustado + Top 10 + Resto
    b = _ultimo_bloque_origen(wb["Origen"]) if "Origen" in hojas else None
    if b and b["filas"] and b["total"]:
        filas = [("Total ajustado", b["total"][0], b["total"][1])]
        for _c, n, nac, imp in b["filas"]:
            filas.append((n, nac, imp))

        _barras_divergentes(
            destino / ARCHIVOS["origen"],
            filas,
            "7030A0",
            "D0ACBB"
        )

        descripciones.append(
            f"{ARCHIVOS['origen']} <- Origen!A{b['ini'] + 1}:E{b['fin'] + 1} "
            f"(Total ajustado + Top 10 + Resto, {bloque_txt(b['titulo'])})"
        )
    else:
        avisos.append(
            f"PNG {ARCHIVOS['origen']}: Origen sin bloque legible; no se generó"
        )

    # 3) clientes.png: último bloque de Clientes, Total + Resto
    b = _ultimo_bloque_ranking(wb["Clientes"]) if "Clientes" in hojas else None
    if b and b["filas"]:
        filas = [(n, p) for _c, n, p in b["filas"]]

        if b["resto"] is not None:
            filas.append(("Resto de las actividades", b["resto"]))

        _barras_horizontales(
            destino / ARCHIVOS["clientes"],
            filas,
            "7030A0"
        )

        descripciones.append(
            f"{ARCHIVOS['clientes']} <- Clientes!A{b['ini'] + 1}:B{b['fin'] + 1} "
            f"(Top + Resto, {bloque_txt(b['titulo'])})"
        )
    else:
        avisos.append(
            f"PNG {ARCHIVOS['clientes']}: Clientes sin bloque legible; no se generó"
        )

    # 4) y 5) pasteles: bloque A (DI / DF) y bloque D (Consumo privado y de gobierno / Exportaciones).
    # El de DI / DF lee las mismas celdas que el texto del Word (parse_demandas): el bloque A,
    # "Sin FBKF ni VarExist", el de la maqueta VF (PLAN 9.47, desde el 23 oct 2026). Si un Excel
    # viejo no lo trae, el B, como hace el Word, y se avisa.
    if "Demandas" in hojas:
        bloque = "A"
        fila, d = _ultima_fila_demandas(wb["Demandas"], r"^A\.\s.*sin\s+FBKF")
        if fila is None:
            bloque = "B"
            fila, d = _ultima_fila_demandas(wb["Demandas"], r"^B\..*FBKF")
            avisos.append(f"PNG {ARCHIVOS['demanda_ab']}: Demandas no trae el bloque A; se usa el B")
        di, df = (d or {}).get("Demanda intermedia"), (d or {}).get("Demanda final")
        if di is not None and df is not None:
            if abs(di + df - 100.0) > 0.05:
                avisos.append(f"PNG {ARCHIVOS['demanda_ab']}: en el bloque {bloque}, DI + DF = "
                              f"{di + df:.1f} % por el redondeo de la hoja; se dibuja tal cual")
            _pastel(destino / ARCHIVOS["demanda_ab"], [("Demanda intermedia", di, PASTEL_AZUL, "FFFFFF"),
                                                        ("Demanda final", df, PASTEL_NARANJA, "000000")])
            descripciones.append(f"{ARCHIVOS['demanda_ab']} <- Demandas!B{fila + 1}:C{fila + 1} "
                                 f"(bloque {bloque}, última fila)")
        else:
            avisos.append(f"PNG {ARCHIVOS['demanda_ab']}: bloque {bloque} de Demandas sin DI y DF; no se generó")
        fila, d = _ultima_fila_demandas(wb["Demandas"], r"^D\..*simplificada")
        cp, ex = (d or {}).get(ROTULO_CONSUMO), (d or {}).get("Exportaciones")
        if cp is not None and ex is not None:
            _pastel(destino / ARCHIVOS["demanda_d"], [(ROTULO_CONSUMO, cp, PASTEL_AZUL, "FFFFFF"),
                                                       ("Exportaciones", ex, PASTEL_NARANJA, "000000")])
            descripciones.append(f"{ARCHIVOS['demanda_d']} <- Demandas!B{fila + 1}:C{fila + 1} (bloque D, última fila)")
        else:
            avisos.append(f"PNG {ARCHIVOS['demanda_d']}: bloque D de Demandas sin Consumo y Exportaciones; no se generó")
    else:
        avisos.append("PNG de Demandas: falta la hoja; no se generaron")

    # 6) y 7) columnas del VBP: bloque B de Comparativos
    filas_b, rango = _comparativos_b(wb["Comparativos"]) if "Comparativos" in hojas else ([], None)
    if filas_b and any(v is not None for _c, v, _w in filas_b):
        _columnas(destino / ARCHIVOS["vbp_insumos"], filas_b, 1, COLUMNAS_INSUMOS)
        _columnas(destino / ARCHIVOS["vbp_vab"], filas_b, 2, COLUMNAS_VAB)
        descripciones.append(f"{ARCHIVOS['vbp_insumos']} <- Comparativos!A{rango[0] + 1}:B{rango[1] + 1} (bloque B, insumos)")
        descripciones.append(f"{ARCHIVOS['vbp_vab']} <- Comparativos!A{rango[0] + 1}:C{rango[1] + 1} (bloque B, VAB)")
    else:
        avisos.append("PNG vbp_insumos.png y vbp_vab.png: Comparativos sin bloque B; no se generaron")
    return descripciones, avisos
