#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
prueba_ce_tablas_por_clase_vf.py — Las tablas de Censos por unidad
(graficas_ce.TABLAS_POR_UNIDAD) contra la maqueta VF de Calzado (2 nov 2026, EQUIPO EXCEL):
06, tipo de tecnología, p. 54 a 58; 07, fuentes de financiamiento, p. 69 a 73.

No hay cifras transcritas a mano: la prueba lee cada página del PDF de la VF
(prompts/referencias/MaquetaCalzado26_VF.pdf) con `pdftotext -raw`, que viene con Git for
Windows (mingw64/bin) y entrega cada renglón de la tabla con sus cifras en orden. De cada
página toma el código de la unidad (primer número de seis cifras), los estratos del
encabezado (una unidad sin unidades grandes no trae "De 251 y más") y los renglones: el
nombre (a veces partido en dos líneas antes de las cifras) y sus cifras.

Compara contra lo que dibuja la MISMA función del paso 1 (motores/graficas_ce.
generar_graficas_ce), en una carpeta temporal del sistema: no escribe en resultados/ ni en
datos/. Necesita los 12 Excel CE de Calzado ya generados por ejecutar.py.

Cuenta como DIFERENCIA: otra columna, otro renglón, otro orden o otra cifra. Se lista
aparte, sin contar como diferencia:
  - aspecto: el PNG escribe "0.0" o "32.0" donde la VF pone "0" o "32" (misma cifra), o el
    rótulo difiere solo en acentos, mayúsculas o espacios;
  - VF 0 / Excel vacío: la VF pone 0 donde la hoja Tablas está vacía (denominador 0) y el
    PNG deja la celda en blanco, con la nota al pie (06, 316214, Hasta 2, p. 57); se
    reporta para decidir en equipo.

Uso, desde la raíz del repositorio (cmd de Windows):
    python pruebas\\prueba_ce_tablas_por_clase_vf.py
    python pruebas\\prueba_ce_tablas_por_clase_vf.py resultados\\Calzado\\Indicadores_CE
Termina con código 1 si hay alguna diferencia o si falta pdftotext.
"""
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
import unicodedata

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ / "motores"))
import graficas_ce  # noqa: E402  (EQUIPO EXCEL)

PDF_VF = RAIZ / "prompts" / "referencias" / "MaquetaCalzado26_VF.pdf"
PAGINAS = {"06": range(54, 59), "07": range(69, 74)}
NUMERO = re.compile(r"^\d+(?:\.\d+)?$")
# Palabras del encabezado de tamaños y estratos, incluidos los cortes de palabra de la VF
# ("Pequeñ" / "as", "Mediana" / "s"): una línea hecha solo de ellas no es parte de un nombre.
CABECERA = set(" ".join(graficas_ce.STRATA + ["Micros Pequeñas Medianas Grandes",
                                              "Pequeñ as Mediana s"]).split())


def buscar_pdftotext():
    """Ruta de pdftotext: en el PATH o en la carpeta mingw64/bin de Git for Windows."""
    exe = shutil.which("pdftotext")
    if exe:
        return exe
    git = shutil.which("git")
    candidatos = [Path(git).resolve().parent.parent / "mingw64" / "bin" / "pdftotext.exe"] if git else []
    candidatos.append(Path(r"C:\Program Files\Git\mingw64\bin\pdftotext.exe"))
    return next((str(c) for c in candidatos if c.is_file()), None)


def clave(texto):
    """Rótulo sin acentos, mayúsculas ni espacios de más, para comparar nombres."""
    sin_acentos = unicodedata.normalize("NFKD", texto).encode("ascii", "ignore").decode()
    return " ".join(sin_acentos.casefold().split())


def leer_pagina(exe, pagina):
    """(código, columnas, [(nombre, [cifras como texto])]) de una página de la VF."""
    salida = subprocess.run([exe, "-q", "-raw", "-enc", "UTF-8", "-f", str(pagina), "-l",
                             str(pagina), str(PDF_VF), "-"], capture_output=True, check=True)
    lineas = [" ".join(l.split()) for l in salida.stdout.decode("utf-8").splitlines() if l.strip()]
    texto = " ".join(lineas)
    m = re.search(r"\b(\d{6})\b", texto)
    codigo = m.group(1) if m else None
    columnas = ["Total de la actividad"] + [e for e in graficas_ce.STRATA if e in texto]
    renglones, pendiente = [], []
    for linea in lineas:
        toks = linea.split()
        k = 0
        while k < len(toks) and NUMERO.match(toks[len(toks) - 1 - k]):
            k += 1
        if k >= 5:                                   # renglón de la tabla: nombre + cifras
            nombre = " ".join(pendiente + toks[:len(toks) - k])
            renglones.append((nombre, toks[len(toks) - k:]))
            pendiente = []
        elif re.search(r"\d", linea) or set(toks) <= CABECERA:
            pendiente = []                           # número de página, título, encabezado
        else:
            pendiente.append(linea)                  # primera parte de un nombre largo
    return codigo, columnas, renglones


def main():
    carpeta = Path(sys.argv[1]) if len(sys.argv) > 1 else RAIZ / "resultados" / "Calzado" / "Indicadores_CE"
    exe = buscar_pdftotext()
    if exe is None:
        print("ERROR: la prueba requiere pdftotext (viene con Git for Windows, en mingw64\\bin).")
        return 1
    if not PDF_VF.is_file():
        print(f"ERROR: no se encontró la maqueta VF en {PDF_VF}.")
        return 1
    archivos = sorted(str(x) for x in carpeta.glob("[01][0-9]_*.xlsx"))
    if not archivos:
        print(f"ERROR: no hay Excel 01_… a 12_… en {carpeta}. Corre primero ejecutar.py (Calzado).")
        return 1
    with tempfile.TemporaryDirectory() as tmp:
        generados, avisos, datos = graficas_ce.generar_graficas_ce(archivos, Path(tmp) / "graficas")
    for a in avisos:
        print(f"AVISO PNG: {a}")
    total = fallas = 0
    aspecto, vacios, enteras = [], [], {}             # enteras: (página, código) -> cifras
    for num in graficas_ce.TABLAS_POR_UNIDAD:
        print(f"\nIndicador {num} ({graficas_ce.NOMBRES[num]} por unidad)")
        for pagina in PAGINAS[num]:
            try:
                codigo, columnas, renglones = leer_pagina(exe, pagina)
            except (OSError, subprocess.CalledProcessError) as e:
                print(f"ERROR: pdftotext no pudo leer la p. {pagina} de la VF: {e}")
                return 1
            png = graficas_ce.NOMBRES[num].replace(".png", f"_{codigo}.png")
            d = datos.get(f"{num}_{codigo}")
            if d is None or png not in generados:
                print(f"  p. {pagina} {codigo} {png:42} NO SE DIBUJÓ")
                fallas += 1
                continue
            problemas = []
            if d["columnas"] != columnas:
                problemas.append(f"columnas: VF {columnas} / PNG {d['columnas']}")
            if len(d["filas"]) != len(renglones):
                problemas.append(f"renglones: VF {len(renglones)} / PNG {len(d['filas'])}")
            for i, ((n_vf, cifras), (n_png, vals)) in enumerate(zip(renglones, d["filas"]), 1):
                if clave(n_vf) != clave(n_png):
                    problemas.append(f"renglón {i}: VF '{n_vf}' / PNG '{n_png}'")
                    continue
                if n_vf != n_png:
                    aspecto.append(f"p. {pagina} {codigo}, renglón {i}: rótulo VF '{n_vf}' / "
                                   f"Excel '{n_png}'")
                if len(cifras) != len(vals):
                    problemas.append(f"renglón {i} ({n_vf}): VF {len(cifras)} cifras / "
                                     f"PNG {len(vals)}")
                    continue
                for col, txt, prog in zip(columnas, cifras, vals):
                    total += 1
                    vf = float(txt)
                    if prog is None and vf == 0:
                        vacios.append(f"p. {pagina} {codigo}, {n_vf}, {col}: VF {txt} / "
                                      "Excel vacío (PNG celda en blanco)")
                    elif prog is None or round(vf, 1) != round(prog, 1):
                        problemas.append(f"{n_vf}, {col}: VF {txt} / PNG {prog}")
                    elif "." not in txt:
                        enteras[(pagina, codigo)] = enteras.get((pagina, codigo), 0) + 1
            fallas += len(problemas)
            print(f"  p. {pagina} {codigo} {png:42} {len(renglones)} renglones x "
                  f"{len(columnas)} columnas  {'coincide' if not problemas else 'NO COINCIDE'}")
            for p in problemas:
                print(f"         {p}")
    aspecto += [f"p. {p} {c}: {n} cifra(s) que la VF escribe sin decimal ('0', '32') y el PNG "
                f"con uno ('0.0', '32.0')" for (p, c), n in sorted(enteras.items())]
    if aspecto:
        print("\nAspecto (misma cifra o mismo rótulo, no se cambia):")
        for a in aspecto:
            print(f"  {a}")
    if vacios:
        print(f"\nVF 0 / Excel vacío ({len(vacios)}; por decidir en equipo, no se cambia):")
        for v in vacios:
            print(f"  {v}")
    print(f"\n{total} cifras comparadas contra la VF; {fallas} diferencias; "
          f"{sum(enteras.values())} cifras y {len(aspecto) - len(enteras)} rótulos de aspecto; "
          f"{len(vacios)} VF 0 / Excel vacío.")
    return 1 if fallas else 0


if __name__ == "__main__":
    sys.exit(main())
