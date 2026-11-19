"""Foto celda por celda de las salidas del motor, y comparación antes/después.

Tomar la foto (antes de tocar read_blocks_ws):
    python herramientas/foto_celdas.py tomar resultados ../fotos_cero_falso/antes.json
Después del cambio, regenerar TODAS las industrias (ejecutar.py, opción 3, Enter) y:
    python herramientas/foto_celdas.py tomar resultados ../fotos_cero_falso/despues.json
    python herramientas/foto_celdas.py comparar ../fotos_cero_falso/antes.json ../fotos_cero_falso/despues.json reporte.csv

Guarda lo que el motor ESCRIBIÓ (valor o fórmula), no valores recalculados por Excel.
Clasifica cada diferencia:
  ESPERADO     0 -> vacío o marca          (el cero falso que queremos quitar)
  FÓRMULA      fórmula -> vacío o marca, y al menos una celda que la fórmula lee pasó de
               0 a vacío o marca, directamente o por una cadena de fórmulas que pasaron
               a vacío o marca (hasta 3 niveles; p. ej. un % que lee una suma "Hasta 5")
                                           (el indicador quedó bloqueado por su faltante)
  INFORMATIVO  la celda de la izquierda dice exactamente "Fecha de generación" en las dos
               fotos y los dos valores son fecha/hora (la hora de la corrida; no es cifra)
  REVISAR      número != 0 -> vacío/marca  (indicador bloqueado por un faltante: confirmar que su insumo falta)
  REVISAR      fórmula -> vacío/marca sin ninguna entrada 0 -> vacío/marca
  REVISAR      cualquier otro cambio       (no debería pasar con este arreglo)
Sale con código 1 si hay algo en REVISAR o si faltan archivos u hojas. ESPERADO, FÓRMULA e
INFORMATIVO no cuentan como problema, pero el resumen muestra cuántos hubo de cada uno.
"""
import csv
import json
import math
import re
import sys
from datetime import datetime
from pathlib import Path

import openpyxl
from openpyxl.utils import column_index_from_string, get_column_letter

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "motores"))
from generar_indicadores_SELECTOR import MARCAS_ESTATUS  # noqa: E402

# Textos que cuentan como "marca" de un dato sin cifra: los del motor (única definición,
# MARCAS_ESTATUS) más la celda con texto vacío. El faltante (None) es la celda vacía.
MARCAS = {v for v in MARCAS_ESTATUS.values() if isinstance(v, str)} | {""}

# Etiqueta (celda de la izquierda) de la hora de la corrida en la hoja Validacion del Excel MIP.
ETIQUETA_FECHA = "Fecha de generación"

# Referencias de una fórmula: A1, $A$1, A1:B3, Hoja!A1 o 'Mi hoja'!A1:B3. Los lookarounds
# evitan confundir nombres de función con celdas (p. ej. LOG10( o ROUND().
PATRON_REF = re.compile(
    r"(?<![\w.$])(?:(?:'((?:[^']|'')+)'|([A-Za-z_][\w.]*))!)?"
    r"\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?(?![\w(])")
MAX_CELDAS_RANGO = 10000


def tomar(carpeta: str, salida: str) -> None:
    base = Path(carpeta)
    foto = {}
    libros = sorted(p for p in base.rglob("*.xlsx") if not p.name.startswith("~$"))
    for p in libros:
        wb = openpyxl.load_workbook(p, data_only=False)
        rel = p.relative_to(base).as_posix()
        for ws in wb.worksheets:
            hoja = {}
            for fila in ws.iter_rows():
                for c in fila:
                    if c.value is not None:
                        v = c.value
                        if not isinstance(v, (int, float, str, bool)):
                            v = str(v)  # fechas, etc.
                        hoja[c.coordinate] = v
            foto.setdefault(rel, {})[ws.title] = hoja
    Path(salida).parent.mkdir(parents=True, exist_ok=True)
    with open(salida, "w", encoding="utf-8") as f:
        json.dump(foto, f, ensure_ascii=False, indent=0, sort_keys=True)
    n = sum(len(h) for l in foto.values() for h in l.values())
    print(f"{len(libros)} libros, {n} celdas con contenido -> {salida}")


def es_num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def es_vacio_o_marca(v):
    return v is None or (isinstance(v, str) and v.strip().lower() in MARCAS)


def es_formula(v):
    return isinstance(v, str) and v.startswith("=")


def es_fecha_hora(v):
    """True si el valor es una fecha/hora: texto como '2026-11-15 19:31' o una fecha que
    la foto guardó como texto (str(datetime))."""
    if not isinstance(v, str):
        return False
    try:
        datetime.fromisoformat(v.strip())
    except ValueError:
        return False
    return True


def iguales(a, b):
    if es_num(a) and es_num(b):
        return math.isclose(a, b, rel_tol=1e-12, abs_tol=1e-12)
    return a == b and type(a) is type(b)


def celda_izquierda(celda):
    """'B5' -> 'A5'; None si la celda está en la columna A."""
    m = re.fullmatch(r"([A-Z]{1,3})(\d+)", celda)
    col = column_index_from_string(m.group(1))
    return f"{get_column_letter(col - 1)}{m.group(2)}" if col > 1 else None


def referencias(formula, hoja_propia):
    """Lista de (hoja, celda) que lee la fórmula, con los rangos expandidos."""
    refs = []
    for m in PATRON_REF.finditer(formula):
        hoja = (m.group(1).replace("''", "'") if m.group(1) else m.group(2)) or hoja_propia
        c1, f1 = column_index_from_string(m.group(3)), int(m.group(4))
        c2 = column_index_from_string(m.group(5)) if m.group(5) else c1
        f2 = int(m.group(6)) if m.group(6) else f1
        (c1, c2), (f1, f2) = sorted((c1, c2)), sorted((f1, f2))
        if (c2 - c1 + 1) * (f2 - f1 + 1) > MAX_CELDAS_RANGO:
            continue
        refs += [(hoja, f"{get_column_letter(c)}{f}")
                 for c in range(c1, c2 + 1) for f in range(f1, f2 + 1)]
    return refs


MAX_NIVELES_CADENA = 3


def entradas_cero_a_vacio(formula, hoja, libro_antes, libro_despues, prof=0):
    """Celdas que lee la fórmula y que pasaron de 0 a vacío o marca, o que son a su vez una
    fórmula que pasó a vacío o marca por una entrada así (cadena, hasta MAX_NIVELES_CADENA
    niveles; p. ej. =ROUND(E6/D6*100,1) lee E6 = =SUM(E4:E5), y E4 y E5 eran 0)."""
    vistas = []
    for h, c in referencias(formula, hoja):
        a = libro_antes.get(h, {}).get(c)
        d = libro_despues.get(h, {}).get(c)
        nombre = c if h == hoja else f"{h}!{c}"
        if es_num(a) and a == 0 and es_vacio_o_marca(d):
            vistas.append(nombre)
        elif prof + 1 < MAX_NIVELES_CADENA and es_formula(a) and es_vacio_o_marca(d):
            sub = entradas_cero_a_vacio(a, h, libro_antes, libro_despues, prof + 1)
            if sub:
                vistas.append(f"{nombre} [{a} <- {', '.join(sub)}]")
    return vistas


def clasificar(a, d, celda, hoja, libro_antes, libro_despues):
    """Devuelve (tipo, motivo, detalle) de una celda que cambió."""
    izq = celda_izquierda(celda)
    if (izq and libro_antes[hoja].get(izq) == ETIQUETA_FECHA
            and libro_despues[hoja].get(izq) == ETIQUETA_FECHA
            and es_fecha_hora(a) and es_fecha_hora(d)):
        return "INFORMATIVO", "fecha de la corrida", ""
    if es_num(a) and a == 0 and es_vacio_o_marca(d):
        return "ESPERADO", "cero -> vacío/marca", ""
    if es_num(a) and es_vacio_o_marca(d):
        return "REVISAR", "número -> vacío/marca (¿falta su insumo?)", ""
    if es_formula(a) and es_vacio_o_marca(d):
        vistas = entradas_cero_a_vacio(a, hoja, libro_antes, libro_despues)
        if vistas:
            return "FÓRMULA", "fórmula -> vacío/marca, entrada 0 -> vacío", "entradas: " + ", ".join(vistas)
        return "REVISAR", "fórmula -> vacío/marca SIN entrada 0 -> vacío", ""
    if es_formula(a) or es_formula(d):
        return "REVISAR", "fórmula cambió", ""
    return "REVISAR", "otro cambio", ""


def comparar(antes_p, despues_p, reporte=None):
    antes = json.load(open(antes_p, encoding="utf-8"))
    despues = json.load(open(despues_p, encoding="utf-8"))
    filas, problemas = [], 0

    for libro in sorted(set(antes) | set(despues)):
        if libro not in despues or libro not in antes:
            donde = "solo en ANTES" if libro in antes else "solo en DESPUÉS"
            print(f"FALTA LIBRO  {libro}  ({donde})")
            problemas += 1
            continue
        for hoja in sorted(set(antes[libro]) | set(despues[libro])):
            if hoja not in antes[libro] or hoja not in despues[libro]:
                print(f"FALTA HOJA   {libro} / {hoja}")
                problemas += 1
                continue
            A, D = antes[libro][hoja], despues[libro][hoja]
            for celda in sorted(set(A) | set(D)):
                a, d = A.get(celda), D.get(celda)
                if iguales(a, d):
                    continue
                tipo, motivo, detalle = clasificar(a, d, celda, hoja, antes[libro], despues[libro])
                filas.append([tipo, motivo, libro, hoja, celda, a, d, detalle])

    resumen = {}
    for tipo, motivo, libro, *_ in filas:
        resumen[(libro, tipo, motivo)] = resumen.get((libro, tipo, motivo), 0) + 1
    for (libro, tipo, motivo), n in sorted(resumen.items()):
        print(f"{tipo:<12} {n:>6}  {motivo:<44} {libro}")
    cuenta = {t: sum(1 for f in filas if f[0] == t)
              for t in ("ESPERADO", "FÓRMULA", "INFORMATIVO", "REVISAR")}
    print(f"\nTotal: {cuenta['ESPERADO']} esperadas, {cuenta['FÓRMULA']} fórmulas -> vacío/marca, "
          f"{cuenta['INFORMATIVO']} informativas, {cuenta['REVISAR']} por revisar, "
          f"{problemas} libros/hojas faltantes")
    if not filas and not problemas:
        print("Sin diferencias.")

    if reporte:
        with open(reporte, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f)
            w.writerow(["tipo", "motivo", "libro", "hoja", "celda", "antes", "despues", "detalle"])
            w.writerows(filas)
        print(f"Detalle -> {reporte}")
    return 1 if (cuenta["REVISAR"] or problemas) else 0


if __name__ == "__main__":
    if len(sys.argv) >= 4 and sys.argv[1] == "tomar":
        tomar(sys.argv[2], sys.argv[3])
    elif len(sys.argv) >= 4 and sys.argv[1] == "comparar":
        sys.exit(comparar(sys.argv[2], sys.argv[3], sys.argv[4] if len(sys.argv) > 4 else None))
    else:
        print(__doc__)
        sys.exit(2)
