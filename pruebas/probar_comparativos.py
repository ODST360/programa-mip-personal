# -*- coding: utf-8 -*-
"""
probar_comparativos.py — SCRIPT DE PRUEBA. NO forma parte del motor.
=====================================================================
Calcula las cinco filas del bloque Comparativos (Insumos y VAB sobre VBP)
y las compara contra las cifras del archivo de referencia.

NO modifica ningún archivo: solo imprime en pantalla.
NO se debe incluir en el commit hasta que las agrupaciones estén confirmadas.

Uso, desde la raíz del proyecto:
    python3 pruebas/probar_comparativos.py

ADVERTENCIA IMPORTANTE
----------------------
Las agrupaciones SCIAN de abajo son PROVISIONALES: las propuso el asistente,
NO están confirmadas por la responsable del proyecto. Este script existe
precisamente para averiguar si son correctas comparándolas contra las cifras
de referencia. Mientras no haya confirmación, sus resultados no son un
entregable válido.
"""

import sys
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent   # el script vive en pruebas/
sys.path.insert(0, str(RAIZ / "motores"))

import mip_por_industria as motor


# ============================================================
# CONFIGURACIÓN
# ============================================================

motor.ARCHIVO_MIP_COMPLETO = str(RAIZ / "datos" / "MIP18Completa.xlsx")

# ---- AGRUPACIONES PROVISIONALES (pendientes de confirmación) ----
# Sectores SCIAN de servicios. El sector 93 (actividades legislativas,
# gubernamentales y de justicia) se maneja aparte con el interruptor de abajo,
# porque es justo la duda que está pendiente de resolver.
SECTORES_SERVICIOS = ["22","48", "51", "52", "53", "54", "55",
                      "56", "61", "62", "71", "72", "81"]

INCLUIR_GOBIERNO_EN_SERVICIOS = False   # <-- cambiar a True para probar la otra opción
CODIGO_GOBIERNO = "93"

SECTORES_MANUFACTURERAS = ["31"]
SECTORES_COMERCIOS = ["43", "46"]

# La industria que se compara. Se toma a nivel Clase, igual que el motor.
INDUSTRIA_COD = "312120"
INDUSTRIA_NOMBRE = "Elaboración de cerveza"

# ---- Cifras del archivo de referencia (Componentes_VBP_Cerv.xlsx) ----
# Sirven como examen: si el cálculo coincide, la agrupación es la correcta.
REFERENCIA = {
    "Industrias manufactureras": (69.7, 30.3),
    "Economía nacional":         (45.1, 54.9),
    "Elaboración de cerveza":    (44.8, 55.2),
    "Servicios":                 (28.1, 71.9),
    "Comercios":                 (21.6, 78.4),
}


# ============================================================
# CÁLCULO
# ============================================================

def insumos_y_vab(codigo, nivel):
    """Insumos totales y VAB de una columna de la MIP.

    Usa exactamente las mismas funciones que la hoja VAB del motor:
    denominador() para los insumos y filas_va() para el valor agregado.
    Valores ORIGINALES, sin ajuste de comercio (igual que la hoja VAB).
    """
    total = motor.matrices(nivel)[0]
    insumos = total.denominador(codigo)
    vab = motor.filas_va(total, codigo)["VAB"]
    return insumos, vab


def sumar_grupo(codigos, nivel="Sector"):
    """Suma los ABSOLUTOS de varios códigos. Nunca promedia porcentajes.

    Devuelve (insumos, vab, encontrados, faltantes).
    """
    insumos_total = 0.0
    vab_total = 0.0
    encontrados, faltantes = [], []
    for cod in codigos:
        try:
            ins, vab = insumos_y_vab(cod, nivel)
            if ins is None or vab is None:
                faltantes.append(cod)
                continue
            insumos_total += ins
            vab_total += vab
            encontrados.append(cod)
        except Exception:
            faltantes.append(cod)
    return insumos_total, vab_total, encontrados, faltantes


def porcentajes(insumos, vab):
    """Insumos% y VAB% sobre VBP = Insumos + VAB (convención de la hoja VAB)."""
    vbp = insumos + vab
    if not vbp:
        return None, None
    return round(insumos / vbp * 100, 1), round(vab / vbp * 100, 1)


def sectores_disponibles():
    """Códigos de sector que la MIP publica realmente, leídos del archivo."""
    total = motor.matrices("Sector")[0]
    codigos = getattr(total, "col_by_code", None)
    if not codigos:
        return []
    return sorted(codigos.keys())


# ============================================================
# SALIDA
# ============================================================

def main():
    print("=" * 70)
    print("  PRUEBA DE AGRUPACIONES — hoja Comparativos")
    print("  Las agrupaciones son PROVISIONALES y no están confirmadas.")
    print("=" * 70)

    # --- 1. Qué sectores trae realmente la MIP -----------------------
    print("\n[1] Sectores publicados en la MIP:")
    disponibles = sectores_disponibles()
    if disponibles:
        print("    " + ", ".join(disponibles))
    else:
        print("    (no se pudo leer la lista; se continúa de todas formas)")

    servicios = list(SECTORES_SERVICIOS)
    if INCLUIR_GOBIERNO_EN_SERVICIOS:
        servicios.append(CODIGO_GOBIERNO)
    print(f"\n    Gobierno ({CODIGO_GOBIERNO}) en Servicios: "
          f"{'SÍ' if INCLUIR_GOBIERNO_EN_SERVICIOS else 'NO'}")

    # --- 2. Cálculo de los cinco conceptos ---------------------------
    print("\n[2] Cálculo de los cinco conceptos:")
    filas = []
    avisos = []

    grupos = [
        ("Industrias manufactureras", SECTORES_MANUFACTURERAS),
        ("Economía nacional",         disponibles),
        ("Servicios",                 servicios),
        ("Comercios",                 SECTORES_COMERCIOS),
    ]

    for nombre, codigos in grupos:
        if not codigos:
            avisos.append(f"{nombre}: sin códigos que sumar")
            continue
        ins, vab, hallados, faltantes = sumar_grupo(codigos)
        p_ins, p_vab = porcentajes(ins, vab)
        filas.append((nombre, p_ins, p_vab, len(hallados)))
        if faltantes:
            avisos.append(f"{nombre}: no se encontraron {', '.join(faltantes)}")

    # La industria va a nivel Clase, como en el motor
    try:
        ins, vab = insumos_y_vab(INDUSTRIA_COD, "Clase")
        p_ins, p_vab = porcentajes(ins, vab)
        filas.append((INDUSTRIA_NOMBRE, p_ins, p_vab, 1))
    except Exception as e:
        avisos.append(f"{INDUSTRIA_NOMBRE}: {e}")

    # --- 3. Comparación contra la referencia -------------------------
    print()
    print(f"    {'Concepto':<28} {'Insumos':>8} {'VAB':>8}   "
          f"{'Ref.Ins':>8} {'Ref.VAB':>8}   {'Coincide':>9}")
    print("    " + "-" * 76)

    aciertos = 0
    for nombre, p_ins, p_vab, n in filas:
        ref = REFERENCIA.get(nombre)
        if ref and p_ins is not None:
            # Tolerancia de 0.1 por redondeo, igual que verificar_excel
            ok = abs(p_ins - ref[0]) <= 0.1 and abs(p_vab - ref[1]) <= 0.1
            marca = "SI" if ok else "NO"
            if ok:
                aciertos += 1
            ref_txt = f"{ref[0]:>8.1f} {ref[1]:>8.1f}"
        else:
            marca, ref_txt = "?", f"{'-':>8} {'-':>8}"
        ins_txt = f"{p_ins:>8.1f}" if p_ins is not None else f"{'-':>8}"
        vab_txt = f"{p_vab:>8.1f}" if p_vab is not None else f"{'-':>8}"
        print(f"    {nombre:<28} {ins_txt} {vab_txt}   {ref_txt}   {marca:>9}")

    # --- 4. Veredicto ------------------------------------------------
    print()
    if avisos:
        print("[3] Avisos:")
        for a in avisos:
            print(f"    - {a}")
        print()

    print(f"[4] Resultado: {aciertos} de {len(REFERENCIA)} filas coinciden "
          f"con la referencia.")
    if aciertos == len(REFERENCIA):
        print("    Las agrupaciones propuestas reproducen el archivo de")
        print("    referencia. Aun así deben confirmarse antes de entregarse.")
    else:
        print("    Alguna agrupación no coincide. Revisar las filas marcadas")
        print("    con NO antes de escribir nada en el motor.")


if __name__ == "__main__":
    main()