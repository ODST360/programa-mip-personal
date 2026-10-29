# -*- coding: utf-8 -*-
"""Genera S4/S5 de EMIM para Calzado desde un tabulado XLSX publicado por INEGI."""

import argparse
from pathlib import Path
import sys

from motores.graficas_series import generar_graficas_emim
from motores.series_inegi import NOMBRE_ARCHIVO, generar_excel_emim


RAIZ = Path(__file__).resolve().parent
CARPETA_SERIES = RAIZ / "resultados" / "Calzado" / "Series"


def main(argv=None):
    parser = argparse.ArgumentParser(
        description=(
            "Genera S4 y S5 EMIM de Calzado (SCIAN 3162) desde un tabulado XLSX."
        )
    )
    parser.add_argument(
        "tabulado",
        help="ruta al XLSX publicado por INEGI; no se copia al repositorio",
    )
    args = parser.parse_args(argv)

    try:
        ruta_excel = CARPETA_SERIES / NOMBRE_ARCHIVO
        ruta_excel, avisos = generar_excel_emim(args.tabulado, ruta_excel)
        graficas = generar_graficas_emim(
            ruta_excel, CARPETA_SERIES / "graficas"
        )
    except (OSError, ValueError) as error:
        print(f"ERROR: {error}", file=sys.stderr)
        return 1

    print(f"Excel generado: {ruta_excel}")
    for ruta in graficas:
        print(f"Gráfica generada: {ruta}")
    for aviso in avisos:
        print(f"AVISO: {aviso}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
