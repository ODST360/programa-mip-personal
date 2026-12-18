#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
generar_libro_ce.py — libro de Censos Económicos 2024 de una industria (EQUIPO EXCEL)
=====================================================================================
Hace, para cualquier industria del catálogo, el paso que se hizo a mano para Gráfica (diseño del
#141, documentos/arquitectura/Diseno_generar_libro_ce_2026-11-30.md, 9.60 a): lee los seis cuadros
de los tabulados de los Censos 2024 y escribe el libro con las hojas Fuente, Valores y la hoja
Plantilla_<código> que lee generar_base_limpia.py. Este programa solo lee las opciones y presenta
mensajes; todo lo demás está en motores/tabulados_ce.py (lectura) y motores/libro_ce.py (hojas).

Uso, desde la raíz del proyecto (en Windows se escribe python):
    python generar_libro_ce.py --industria grafica --tabulados "C:\\INEGI\\Industria_Grafica\\archivos_censos"
Escribe resultados/libros_ce/Libro_CE_<clave>_<AAAA-MM-DD>.xlsx e imprime su SHA-256. Siguiente
paso: python generar_base_limpia.py <ese libro> --industria <Clave>.

De dónde sale cada cifra: de los renglones nacionales («00 EUM») de los cuadros GENNCE24_02 (37),
FORINCE24_01 (31), DISCNCE24_01 (22), TICSNCE24_01 (80), ECOMNCE24_02 (25) y CREDNCE24_01 (18),
copiados sin cambios en las hojas Fuente_*; las hojas Valores_* los suman con fórmulas visibles y
la Plantilla lleva los mismos valores calculados en Python (ver la hoja Notas del libro).

Se detiene sin escribir nada (código de salida 1) si la industria no está en el catálogo, si falta
o se repite un cuadro, si una unidad no tiene Total, si dos cuadros no cuadran, y en todo caso que
el contrato no decide (por ejemplo, una industria sin rector con una sola unidad, o un sector con
guion como 31-33). Nunca escribe en datos/ (la hoja Calzado de la referencia se abre solo para
leer sus encabezados).
"""
import argparse
import hashlib
import os
import sys
from datetime import date
from pathlib import Path

from openpyxl import load_workbook

AQUI = Path(__file__).resolve().parent
sys.path.insert(0, str(AQUI))
sys.path.insert(0, str(AQUI / "motores"))
import consola as con  # noqa: E402  (compartido: solo presenta mensajes)
import catalogo_industrias as catalogo  # noqa: E402
import libro_ce as lce  # noqa: E402
import tabulados_ce as tce  # noqa: E402

REFERENCIA = AQUI / "datos" / "VariablesCE Requeridas_02NOV25.xlsx"   # la de generar_base_limpia.py
HOJA_REFERENCIA = "Calzado"
SALIDA = AQUI / "resultados" / "libros_ce"
def armar(clave, carpeta, ruta_referencia=REFERENCIA, salida=SALIDA, fecha=None):
    """Escribe el libro y devuelve {"ruta", "sha256", "hojas", "avisos", "plantilla"}; si algo
    falla, levanta tce.ErrorTabulados sin dejar ningún archivo."""
    entrada = catalogo.obtener(clave)
    if entrada is None:
        raise tce.ErrorTabulados([f"La industria «{clave}» no está en motores/catalogo_industrias.py."])
    codigos = entrada["codigos"]
    lce.nombre_plantilla(clave, codigos)                  # se detiene antes de leer si no se decide
    lce.titulo_plantilla(entrada, clave)
    if not Path(ruta_referencia).is_file():
        raise tce.ErrorTabulados([f"No se encontró la referencia de encabezados: {ruta_referencia}"])
    wb_ref = load_workbook(ruta_referencia)
    if HOJA_REFERENCIA not in wb_ref.sheetnames:
        raise tce.ErrorTabulados([f"{Path(ruta_referencia).name} no tiene la hoja {HOJA_REFERENCIA}."])

    cuadros, avisos = lce.leer_cuadros_industria(carpeta, codigos,
                                                 lambda texto: con.paso(f"Leyendo {texto} ..."))
    libro, resultados, plantilla = lce.construir_libro(clave, codigos, cuadros, wb_ref[HOJA_REFERENCIA])

    salida = Path(salida)
    salida.mkdir(parents=True, exist_ok=True)
    destino = salida / f"Libro_CE_{clave}_{(fecha or date.today()):%Y-%m-%d}.xlsx"
    temporal = salida / f"_temporal_{destino.name}"
    try:
        libro.save(temporal)
        releido = load_workbook(temporal)
        hoja_p = releido[plantilla["hoja"].title]
        formulas = [c.coordinate for fila in hoja_p.iter_rows() for c in fila
                    if isinstance(c.value, str) and c.value.startswith("=")]
        if releido.sheetnames != libro.sheetnames or formulas:
            raise tce.ErrorTabulados([f"El libro escrito no pasó la comprobación (hojas {releido.sheetnames}; "
                                      f"fórmulas en la Plantilla: {formulas[:5]}). No se guardó."])
        os.replace(temporal, destino)
    finally:
        if temporal.exists():
            temporal.unlink()
    avisos += [f"{hoja}: {a}" for hoja, r in resultados.items() for a in r["avisos"]]
    avisos += [f"{plantilla['hoja'].title}: {a}" for a in plantilla["avisos"]]
    return {"ruta": destino, "sha256": hashlib.sha256(destino.read_bytes()).hexdigest(),
            "hojas": libro.sheetnames, "avisos": avisos, "plantilla": plantilla["hoja"].title}


def main(argv=None):
    p = argparse.ArgumentParser(description="Arma el libro de Censos 2024 de una industria del catálogo.")
    p.add_argument("--industria", required=True, help="clave del catálogo (p. ej. grafica, quimica)")
    p.add_argument("--tabulados", required=True, help="carpeta con los tabulados de los Censos 2024")
    a = p.parse_args(argv)
    con.portada("Libro de Censos Económicos 2024")
    try:
        res = armar(a.industria, a.tabulados)
    except tce.ErrorTabulados as e:
        con.caja_alerta("NO se escribió el libro.", e.problemas, color=con.ROJO)
        return 1
    except PermissionError as e:
        con.error(f"No se pudo escribir o leer un archivo: {e.filename}. Si está abierto en Excel, "
                  "ciérralo y vuelve a correr.")
        return 1
    con.ok(f"Libro escrito: {res['ruta']}")
    con.nota(f"Hojas: {', '.join(res['hojas'])}")
    if res["avisos"]:
        con.aviso(f"{len(res['avisos'])} aviso(s); también están en la hoja Notas:")
        con.lista(res["avisos"])
    con.resumen([(a.industria, "aviso" if res["avisos"] else "ok",
                  f"{res['ruta'].name} (hoja {res['plantilla']}). SHA-256: {res['sha256']}")],
                titulo="RESUMEN")
    print(f"SHA-256: {res['sha256']}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
