#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
prueba_word_maqueta_mip.py — el capítulo de cadenas de valor del Word de la cerveza contra la
maqueta de la sección de la matriz que envió la tutora el 24 nov 2026 (`prompts/referencias/ModeloMaqueta_MIP_2026-11-24.docx`) (EQUIPO WORD).

Regla de la tutora: «hay que seguir los textos» y «no dejen que la IA invente los textos». La
prueba compara en los DOS sentidos, oración por oración:
  1. cada oración de la maqueta tiene que estar en el Word (texto que falta);
  2. cada oración del capítulo en el Word tiene que estar en la maqueta (texto de más, es
     decir, inventado).

pruebas/maqueta_mip_cerveza.csv trae la maqueta transcrita del .docx de la tutora, no del
Word, para que la prueba no se compare contra sí misma: una fila por oración, título o celda
de tabla. Columnas: orden, seccion, texto_maqueta, estado ("igual" o "conocida") y motivo.
Una diferencia "conocida" está esperando una respuesta de la tutora
(documentos/Preguntas_tutora_2026-11-24.md) y no hace fallar la prueba; se lista con su motivo.

Antes de comparar se normaliza solo lo que no es texto: mayúsculas, espacios (también
alrededor de «+» y «=» en las fórmulas) y la forma del
nombre de la industria (la maqueta alterna «la industria de la cerveza», «la Industria
cervecera» y «la Industria de la cervecera»; el Word usa siempre el nombre editorial del
catálogo, pregunta D-6). Las cifras se comparan tal cual: la maqueta y el Excel MIP de la
cerveza dicen lo mismo.

Uso, desde la raíz del repositorio, después de python3 ejecutar.py y python3 reporte_mip.py:
    python3 pruebas/prueba_word_maqueta_mip.py
    python3 pruebas/prueba_word_maqueta_mip.py resultados/Reportes_Word/cerveza_….docx
Termina con código 1 si falta una oración de la maqueta o sobra una que no está en ella.
"""
import csv
from pathlib import Path
import re
import sys

from docx import Document
from docx.oxml.ns import qn

RAIZ = Path(__file__).resolve().parent.parent
CSV_MAQUETA = Path(__file__).resolve().parent / "maqueta_mip_cerveza.csv"
# Desde el #174 (16 dic 2026, decisión de la tutora) el capítulo se titula solo «Cadenas de valor»,
# sin el subtítulo «Encadenamientos productivos y generación de valor» de la maqueta del 24 nov.
INICIO = "cadenas de valor"
FIN = "características de las unidades económicas"   # primer título del capítulo de Censos
# Formas del nombre de la industria en la maqueta y en el Word (de la más larga a la más corta)
NOMBRES = ("la industria de la cervecera", "la industria de la cerveza", "la industria cervecera",
           "industria de la cervecera", "industria de la cerveza", "industria cervecera")
PARTIR = re.compile(r"(?<=[.:])\s+(?=[A-ZÁÉÍÓÚÑ¿*])")


def normalizar(texto):
    t = re.sub(r"\s*([+=])\s*", r" \1 ", texto.replace(" ", " "))   # «+Valor» = «+ Valor»
    t = re.sub(r"\s+", " ", t).strip().lower()
    for nombre in NOMBRES:
        t = t.replace(nombre, "<industria>")
    # Línea de unidades de una gráfica: desde el 10 dic 2026 va entre paréntesis, «(Porcentaje)», como
    # la VF de 2026 (prompt 03 v2.22); la maqueta de la matriz del 24 nov la trae sin ellos. Es formato.
    t = re.sub(r"^\((porcentaje[^()]*)\)$", r"\1", t)
    return t


def oraciones_word(ruta):
    """Oraciones, títulos y celdas del capítulo de cadenas de valor, en el orden del Word:
    desde su título hasta el primer título del capítulo de Censos."""
    cuerpo = Document(ruta).element.body
    piezas, dentro = [], False
    for el in cuerpo.iterchildren():
        if el.tag == qn("w:p"):
            textos = ["".join(t.text or "" for t in el.iter(qn("w:t")))]
        elif el.tag == qn("w:tbl"):
            textos = ["".join(t.text or "" for t in p.iter(qn("w:t")))
                      for p in el.iter(qn("w:p"))]
        else:
            continue
        for texto in textos:
            texto = texto.strip()
            if not texto:
                continue
            if normalizar(texto) == INICIO:
                dentro = True
            elif normalizar(texto) == FIN:
                dentro = False
            if dentro:
                piezas += [s.strip() for s in PARTIR.split(texto) if s.strip()]
    return piezas


def main():
    if len(sys.argv) > 1:
        ruta = Path(sys.argv[1])
    else:
        ruta = next(iter(sorted((RAIZ / "resultados" / "Reportes_Word").glob("cerveza_*.docx"))), None)
    if ruta is None or not ruta.is_file():
        print("ERROR: no encuentro el Word de la cerveza. Corre primero python3 ejecutar.py y "
              "python3 reporte_mip.py, o pasa la ruta del .docx.")
        return 1
    with open(CSV_MAQUETA, encoding="utf-8", newline="") as f:
        maqueta = list(csv.DictReader(f))
    word = oraciones_word(ruta)
    en_word = {normalizar(s) for s in word}
    en_maqueta = {normalizar(r["texto_maqueta"]): r for r in maqueta}

    faltan = [r for r in maqueta if normalizar(r["texto_maqueta"]) not in en_word]
    # el título vigente del capítulo («Cadenas de valor», #174) no es texto de más: sustituye al de la fila 1
    sobran = [s for s in word if normalizar(s) not in en_maqueta and normalizar(s) != INICIO]
    errores = [r for r in faltan if r["estado"] != "conocida"]
    conocidas = [r for r in faltan if r["estado"] == "conocida"]
    # Una oración del Word que sustituye a una diferencia conocida no cuenta como inventada:
    # es la redacción vigente mientras la tutora responde (se lista para revisarla a mano).
    secciones_conocidas = {r["seccion"] for r in conocidas}
    sobran_conocidas, sobran_error = [], []
    seccion = None
    for s in word:
        n = normalizar(s)
        if n in en_maqueta:
            seccion = en_maqueta[n]["seccion"]
        elif s in sobran:
            (sobran_conocidas if seccion in secciones_conocidas else sobran_error).append((seccion, s))

    print(f"Word: {ruta.name}")
    print(f"Maqueta: {len(maqueta)} oraciones; en el Word {len(maqueta) - len(faltan)} iguales.")
    for r in conocidas:
        print(f"  CONOCIDA [{r['seccion']}] «{r['texto_maqueta']}»\n           {r['motivo']}")
    for sec, s in sobran_conocidas:
        print(f"  EN SU LUGAR [{sec}] «{s}»")
    for r in errores:
        print(f"  FALTA EN EL WORD [{r['seccion']}] «{r['texto_maqueta']}»")
    for sec, s in sobran_error:
        print(f"  DE MÁS EN EL WORD (no está en la maqueta) [{sec}] «{s}»")
    if errores or sobran_error:
        print(f"NO COINCIDE: {len(errores)} oración(es) de la maqueta faltan y "
              f"{len(sobran_error)} sobran.")
        return 1
    print("COINCIDE con la maqueta (salvo las diferencias conocidas listadas arriba).")
    return 0


if __name__ == "__main__":
    sys.exit(main())
