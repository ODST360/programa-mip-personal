# -*- coding: utf-8 -*-
"""
GRÁFICAS DE LOS ESTADOS E HISTÓRICOS DE LOS CENSOS (etapa 2; pendiente 9.67)
===========================================================================
Lee el libro CE_Estados_<industria>_Resultados.xlsx que escribe motores/estados_ce.py y dibuja
los PNG que inserta el Word (word/estados.py), en la carpeta graficas/ junto al libro. No
calcula ni redondea: dibuja las cifras tal como están en las hojas. Solo ordena las barras de la
p. 78 como la maqueta (de mayor a menor participación de mujeres; en un empate, la industria
primero).

    e44_<unidad>.png  Hist_UE            barras, unidades económicas por año (VF pp. 44 a 46)
    e78.png           Mujeres_Sectores   barras horizontales Mujeres/Hombres por grupo (VF p. 78)
    e79_<unidad>.png  Hist_Mujeres       barras Hombres/Mujeres por año (VF pp. 79 a 81)

<unidad> es el código de la unidad (o «Industria» cuando la industria es la suma de sus
unidades). Aspecto de la maqueta VF de Calzado: barras azules (#156082) con su cifra encima;
mujeres en naranja (#E97132), como las gráficas de series (motores/graficas_series.py). Las
pp. 8 a 20 son tablas: las escribe el Word.

El año 2025 (DENUE) de las pp. 44 a 46 no está en esta fuente: la gráfica llega a 2023 y el Word
lo dice (pregunta T-8 del diseño). Un año sin cifra no se dibuja ni se pone en 0.
"""
from pathlib import Path

from openpyxl import load_workbook

import graficas_series as gs

AZUL, NARANJA = gs.COLORES[0], gs.COLORES[1]
ANCHO, ALTO, DPI = 6.5, 3.2, gs.DPI


def nombre_png(tipo, unidad=None):
    return f"{tipo}_{unidad}.png" if unidad else f"{tipo}.png"


def _filas(ws):
    filas = [list(f) for f in ws.iter_rows(values_only=True)]
    enc = [str(x).strip() if x is not None else "" for x in filas[0]]
    return enc, [f for f in filas[1:] if any(v is not None for v in f)]


def _limpiar(ax):
    for lado in ("top", "right", "left"):
        ax.spines[lado].set_visible(False)
    ax.tick_params(axis="y", left=False, labelleft=False)
    ax.tick_params(axis="x", labelsize=8, length=0)


def _miles(v):
    return f"{v:,.0f}"


def dibujar_ue(ruta, anios, valores):
    plt = gs._plt()
    fig, ax = plt.subplots(figsize=(ANCHO * 0.7, ALTO), dpi=DPI)
    x = [i for i, v in enumerate(valores) if v is not None]
    ax.bar(x, [valores[i] for i in x], width=0.7, color=AZUL)
    for i in x:
        ax.text(i, valores[i], _miles(valores[i]), ha="center", va="bottom", fontsize=7)
    ax.set_xticks(range(len(anios)))
    ax.set_xticklabels([str(a) for a in anios])
    _limpiar(ax)
    fig.tight_layout()
    fig.savefig(ruta, dpi=DPI, facecolor="white")
    plt.close(fig)


def dibujar_sexo_anios(ruta, anios, hombres, mujeres):
    plt = gs._plt()
    fig, ax = plt.subplots(figsize=(ANCHO * 0.7, ALTO), dpi=DPI)
    w = 0.38
    for desp, serie, color, nombre in ((-w / 2, hombres, AZUL, "Hombres"), (w / 2, mujeres, NARANJA, "Mujeres")):
        x = [i + desp for i, v in enumerate(serie) if v is not None]
        vals = [v for v in serie if v is not None]
        ax.bar(x, vals, width=w, color=color, label=nombre)
        for xi, v in zip(x, vals):
            ax.text(xi, v, f"{v:.1f}", ha="center", va="bottom", fontsize=6)
    ax.set_xticks(range(len(anios)))
    ax.set_xticklabels([str(a) for a in anios])
    _limpiar(ax)
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.1), ncol=2, frameon=False, fontsize=7)
    fig.tight_layout()
    fig.savefig(ruta, dpi=DPI, facecolor="white")
    plt.close(fig)


def dibujar_sectores(ruta, grupos):
    """grupos: [(rótulo, % mujeres, % hombres)] en el orden en que se dibujan, de arriba abajo."""
    plt = gs._plt()
    fig, ax = plt.subplots(figsize=(ANCHO * 0.85, ALTO * 1.1), dpi=DPI)
    h = 0.36
    for k, (g, m, hh) in enumerate(grupos):
        y = len(grupos) - 1 - k
        for desp, v, color in ((h / 2, m, NARANJA), (-h / 2, hh, AZUL)):
            if v is None:
                continue
            ax.barh(y + desp, v, height=h, color=color)
            ax.text(v + 0.5, y + desp, f"{v:.1f}", va="center", fontsize=7)
    ax.set_yticks(range(len(grupos)))
    ax.set_yticklabels([g for g, _m, _h in reversed(grupos)], fontsize=8)
    for lado in ("top", "right", "bottom"):
        ax.spines[lado].set_visible(False)
    ax.tick_params(axis="x", bottom=False, labelbottom=False)
    ax.tick_params(axis="y", length=0)
    from matplotlib.patches import Patch
    ax.legend(handles=[Patch(color=NARANJA, label="Mujeres"), Patch(color=AZUL, label="Hombres")],
              loc="upper center", bbox_to_anchor=(0.5, -0.02), ncol=2, frameon=False, fontsize=8)
    fig.tight_layout()
    fig.savefig(ruta, dpi=DPI, facecolor="white")
    plt.close(fig)


def generar_graficas_estados(ruta_excel, carpeta=None):
    """Dibuja los PNG del libro. Devuelve (generados, avisos). Borra antes los PNG de otra corrida."""
    ruta_excel = Path(ruta_excel)
    destino = Path(carpeta) if carpeta else ruta_excel.parent / "graficas"
    destino.mkdir(parents=True, exist_ok=True)
    for viejo in list(destino.glob("e44_*.png")) + list(destino.glob("e79_*.png")) + [destino / "e78.png"]:
        viejo.unlink(missing_ok=True)
    wb = load_workbook(ruta_excel, data_only=True)
    generados, avisos = [], []

    enc, filas = _filas(wb["Hist_UE"])
    anios = [int(e) for e in enc if e.isdigit()]
    j_anios = [enc.index(str(a)) for a in anios]
    for f in filas:
        unidad, valores = f[enc.index("Código")], [f[j] for j in j_anios]
        if all(v is None for v in valores):
            avisos.append(f"{nombre_png('e44', unidad)} no se generó: la unidad {unidad} no tiene cifras")
            continue
        dibujar_ue(destino / nombre_png("e44", unidad), anios, valores)
        generados.append(nombre_png("e44", unidad))

    enc, filas = _filas(wb["Hist_Mujeres"])
    j = {n: enc.index(n) for n in ("Código", "Año", "% Mujeres", "% Hombres")}
    por_unidad = {}
    for f in filas:
        por_unidad.setdefault(f[j["Código"]], []).append((f[j["Año"]], f[j["% Hombres"]], f[j["% Mujeres"]]))
    for unidad, datos in por_unidad.items():
        datos.sort()
        if all(m is None for _a, _h, m in datos):
            avisos.append(f"{nombre_png('e79', unidad)} no se generó: la unidad {unidad} no tiene cifras")
            continue
        dibujar_sexo_anios(destino / nombre_png("e79", unidad), [a for a, _h, _m in datos],
                           [h for _a, h, _m in datos], [m for _a, _h, m in datos])
        generados.append(nombre_png("e79", unidad))

    enc, filas = _filas(wb["Mujeres_Sectores"])
    j = {n: enc.index(n) for n in ("Grupo", "% Mujeres", "% Hombres")}
    grupos = [(f[j["Grupo"]], f[j["% Mujeres"]], f[j["% Hombres"]]) for f in filas
              if f[j["% Mujeres"]] is not None]
    # Orden de la maqueta (p. 78): de mayor a menor participación de mujeres; en un empate, la
    # industria (último renglón de la hoja) antes que el grupo de la economía.
    industria = grupos[-1][0] if grupos else None
    grupos.sort(key=lambda g: (-g[1], g[0] != industria))
    if grupos:
        dibujar_sectores(destino / nombre_png("e78"), [(g[0][:1].upper() + g[0][1:], g[1], g[2]) for g in grupos])
        generados.append(nombre_png("e78"))
    wb.close()
    return generados, avisos
