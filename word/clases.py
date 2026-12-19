#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
word/clases.py — Módulo del Word (EQUIPO WORD, PLAN_EQUIPO.md sección 3):
páginas y oraciones POR CLASE del capítulo de cadenas de valor, según la
maqueta final de Calzado (prompts/referencias/MaquetaCalzado26_VF.pdf,
páginas 22 a 43; tarea W-D de la sección 6.3, 22 oct 2026; decisión 3 del
3 oct 2026: páginas por unidad SCIAN).

Qué hace. Cuando la industria tiene dos o más unidades SCIAN (clases, o ramas
en Automotriz), el Excel MIP ya trae un bloque por unidad en InsTot, Origen y
Clientes y una fila por unidad en cada bloque de Demandas (prompt 01). Este
módulo los LEE y los presenta con los tres patrones de la maqueta:

  A. Página por unidad (proveedores, origen, clientes): después de la página
     de la industria, una página por clase con su oración, el título, una
     tabla y la fuente. La tabla se dibuja como tabla del Word con los mismos
     valores del bloque (la maqueta también las trae como tablas, no como
     imágenes) y con la paleta de la responsable: encabezado azul 94DCF8 en
     proveedores y origen, rosa E49EDD en clientes (prompt 02, P-5).
  B. Oraciones juntas (demandas y demanda final): una oración por clase
     debajo de la de la industria, en la misma página, con la gráfica de la
     industria.

Qué NO hace. No calcula, no ordena ni compara (contrato del 28 sep 2026,
PLAN_EQUIPO.md 5.4): el "proveedor principal" y el "cliente principal" son la
PRIMERA fila del bloque, en el orden en que la etapa 1 ya lo escribió (de mayor
a menor), y todos los porcentajes se copian tal cual. Si una clase no trae su
bloque o le falta una cifra, esa página u oración se omite y se avisa; nunca se
inventa. Con una sola unidad (Cerveza) no escribe nada: el Word sale igual que
antes.

Origen de cada cifra (sección 11 del plan): InsTot, bloque de la unidad, col A
código, col B concepto, col C % (Total, Top 10, Resto); Origen, bloque de la
unidad, fila "Total ajustado (sin comercio)" y Top 10 + Resto, col D Nacional %
y col E Importada %; Demandas, fila de la unidad en el bloque "B. Con FBKF y
VarExist" (Demanda intermedia, Demanda final, % de la producción) y en el
bloque "D. Composición simplificada" (consumo privado y de gobierno y
exportaciones, % de la demanda final), los mismos bloques que usa la industria;
Clientes, bloque de la unidad, col A "código - denominación", col B % de la
demanda intermedia ajustada.
"""

import re

from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT

from word.lectores import *                      # noqa: F401,F403
from word.lectores import _celda_txt, _buscar_bloque
from word.formato import *                       # noqa: F401,F403
from word.formato import _borde_celda, _sombrear_celda, _margenes_celda

# Paleta de la maqueta (la misma de motores/graficas_png.py y del prompt 02, P-5).
ENCABEZADO_INSUMOS = "94DCF8"     # azul: proveedores y origen
ENCABEZADO_CLIENTES = "E49EDD"    # rosa: clientes
BORDE_TABLA = "BFBFBF"
PT_TABLA = 10                     # tamaño del texto de las tablas por clase

# Título de bloque de unidad: "316211 - Fabricación de calzado con corte de piel".
_RE_TITULO = re.compile(r"^\s*(\d{2,6})\s*[-–—]\s*(.+?)\s*$")


def _es_titulo_unidad(r):
    """Fila-título de un bloque de unidad: col A con "código - nombre", sin
    texto en col B ni número en col C (InsTot, Origen) o en col B (Clientes)."""
    a = _celda_txt(r, 0)
    if not _RE_TITULO.match(a):
        return False
    if _celda_txt(r, 1) and not _RE_TITULO.match(a):
        return False
    return not any(es_num(r[j]) for j in (1, 2) if len(r) > j)


def _titulos(filas):
    """[(índice, código, nombre)] de los bloques de unidad, en el orden de la hoja."""
    out = []
    for i, r in enumerate(filas):
        if _es_titulo_unidad(r) and not _celda_txt(r, 1):
            m = _RE_TITULO.match(_celda_txt(r, 0))
            out.append((i, scian_str(m.group(1)), m.group(2).strip()))
    return out


def _fin_bloque(filas, i_ini):
    """Índice de la siguiente fila-título (o el final de la hoja)."""
    for j in range(i_ini + 1, len(filas)):
        if _es_titulo_unidad(filas[j]) and not _celda_txt(filas[j], 1) \
                or _celda_txt(filas[j], 0).lower().startswith("agregado de industria"):
            return j
    return len(filas)


def nivel_unidad(codigo):
    """"clase", "rama", "subsector"… según los dígitos del código."""
    return NIVEL_SCIAN.get(len(codigo), "unidad").lower()


def articulo_nivel(nivel):
    """«el» para sector y subsector; «la» para rama, subrama y clase (concordancia; 18 dic 2026:
    Textil y Construcción salían con «la subsector»)."""
    return "el" if (nivel or "").strip().lower() in ("sector", "subsector") else "la"


PLURALES_NIVEL = {"clase": "clases", "rama": "ramas", "subrama": "subramas",
                  "subsector": "subsectores", "sector": "sectores", "unidad": "unidades"}


def plural_nivel(nivel):
    nivel = (nivel or "").strip().lower()
    return PLURALES_NIVEL.get(nivel, nivel + "s")


def bloques_instot(ws):
    """[{codigo, nombre, filas:[(cod, concepto, pct)], resto}] de cada bloque de
    unidad de InsTot (sin el agregado). Mismo anclaje que parse_instot: fila
    con col B = "Total" y la siguiente que empieza con "Resto de las
    actividades"; entre ellas col A código, col B concepto, col C %."""
    filas = hoja_a_filas(ws)
    out = []
    for i, cod, nombre in _titulos(filas):
        fin = _fin_bloque(filas, i)
        i_total = i_resto = None
        for j in range(i, fin):
            b = _celda_txt(filas[j], 1)
            if b == "Total" and i_total is None:
                i_total = j
            elif b.startswith("Resto de las") and i_total is not None:
                i_resto = j                 # "Resto de las actividades" o "… clases"
                break
        if i_total is None or i_resto is None:
            continue
        datos = [(scian_str(r[0]), _celda_txt(r, 1), float(r[2]))
                 for r in filas[i_total + 1:i_resto]
                 if _celda_txt(r, 1) and es_num(r[2] if len(r) > 2 else None)]
        v = filas[i_resto][2] if len(filas[i_resto]) > 2 else None
        out.append({"codigo": cod, "nombre": nombre, "filas": datos,
                    "resto": float(v) if es_num(v) else None,
                    "resto_rotulo": _celda_txt(filas[i_resto], 1)})
    return out


def bloques_origen(ws):
    """[{codigo, nombre, total:(nac, imp), filas:[(cod, concepto, nac, imp)],
    resto:(nac, imp) | None}] de cada bloque de unidad de Origen. Mismo anclaje
    que parse_origen: desde la fila cuya col B empieza con "Total ajustado"
    hasta la primera col B vacía; col D Nacional %, col E Importada %. Un
    proveedor sin desglose queda con None (la tabla dice n.d.)."""
    filas = hoja_a_filas(ws)
    out = []
    for i, cod, nombre in _titulos(filas):
        fin = _fin_bloque(filas, i)
        i_ta = next((j for j in range(i, fin)
                     if _celda_txt(filas[j], 1).startswith("Total ajustado")), None)
        if i_ta is None:
            continue
        tot = filas[i_ta]
        nac_t = tot[3] if len(tot) > 3 else None
        imp_t = tot[4] if len(tot) > 4 else None
        datos, resto, resto_rotulo = [], None, ""
        for r in filas[i_ta + 1:fin]:
            con = _celda_txt(r, 1)
            if not con:
                break
            nac = r[3] if len(r) > 3 else None
            imp = r[4] if len(r) > 4 else None
            par = (float(nac) if es_num(nac) else None, float(imp) if es_num(imp) else None)
            if con.startswith("Resto de las"):
                resto, resto_rotulo = par, con
            else:
                datos.append((scian_str(r[0]), con) + par)
        out.append({"codigo": cod, "nombre": nombre,
                    "total": (float(nac_t) if es_num(nac_t) else None,
                              float(imp_t) if es_num(imp_t) else None),
                    "filas": datos, "resto": resto,
                    "resto_rotulo": resto_rotulo if resto is not None else ""})
    return out


def bloques_clientes(ws):
    """[{codigo, nombre, filas:[(denominacion, pct)], resto}] de cada bloque de
    unidad de Clientes. Mismo anclaje que parse_clientes: fila col A "DI -
    Demanda intermedia…" y la siguiente "Resto de las actividades"; entre ellas
    col A "código - denominación" y col B %."""
    filas = hoja_a_filas(ws)
    out = []
    for i, cod, nombre in _titulos(filas):
        fin = _fin_bloque(filas, i)
        i_di = i_resto = None
        for j in range(i + 1, fin):
            a = _celda_txt(filas[j], 0)
            if a.startswith("DI - Demanda intermedia") and i_di is None:
                i_di = j
            elif a.startswith("Resto de las") and i_di is not None:
                i_resto = j                 # "Resto de las actividades" o "… clases"
                break
        if i_di is None or i_resto is None:
            continue
        datos = [(_celda_txt(r, 0), float(r[1]))
                 for r in filas[i_di + 1:i_resto]
                 if _celda_txt(r, 0) and es_num(r[1] if len(r) > 1 else None)]
        v = filas[i_resto][1] if len(filas[i_resto]) > 1 else None
        out.append({"codigo": cod, "nombre": nombre, "filas": datos,
                    "resto": float(v) if es_num(v) else None,
                    "resto_rotulo": _celda_txt(filas[i_resto], 0)})
    return out


def _filas_unidades(filas, i_titulo, columnas):
    """[(código, nombre, {col: valor})] de las filas de unidad de un bloque de
    Demandas (todas menos "Agregado de industria"), por encabezado de columna."""
    if i_titulo is None or i_titulo + 1 >= len(filas):
        return []
    header = [_celda_txt(filas[i_titulo + 1], j) for j in range(len(filas[i_titulo + 1]))]
    idx = {}
    for nombre in columnas:
        for j, h in enumerate(header):
            if h.lower() == nombre.lower():
                idx[nombre] = j
                break
    out = []
    for r in filas[i_titulo + 2:]:
        a = _celda_txt(r, 0)
        if not a:
            break
        m = _RE_TITULO.match(a)
        if not m:
            continue                       # "Agregado de industria" y similares
        vals = {}
        for nombre, j in idx.items():
            v = r[j] if j < len(r) else None
            vals[nombre] = float(v) if es_num(v) else None
        out.append((scian_str(m.group(1)), m.group(2).strip(), vals))
    return out


def demandas_unidades(ws):
    """[{codigo, nombre, di, df, consumo, exportaciones}] por unidad: di y df del
    bloque "A. Sin FBKF ni VarExist" (% del universo DI + consumo + exportaciones,
    el que usa la sección 6 para la industria desde el 23 oct 2026); consumo y exportaciones del bloque "D. Composición
    simplificada" (% de la demanda final, el de la sección 7). None en lo que
    falte; el consumo acepta los rótulos de ROTULOS_CONSUMO."""
    filas = hoja_a_filas(ws)
    # Bloque A de la hoja (sin FBKF ni VarExist), el mismo que la industria desde el
    # 23 oct 2026 (maqueta VF p. 36: 89.2 / 82.5 / 60.4 / 74.4 / 80.8); el bloque B
    # queda de respaldo para Excel viejos.
    i_b = _buscar_bloque(filas, r"sin\s+FBKF")
    if i_b is None:
        i_b = _buscar_bloque(filas, r"con\s+FBKF.*utilizaci[oó]n")
    b = _filas_unidades(filas, i_b, ["Demanda intermedia", "Demanda final"])
    d = _filas_unidades(filas, _buscar_bloque(filas, r"composici[oó]n\s+simplificada"),
                        list(ROTULOS_CONSUMO) + ["Exportaciones"])
    por_cod = {}
    orden = []
    for cod, nombre, v in b:
        por_cod.setdefault(cod, {"codigo": cod, "nombre": nombre, "di": None, "df": None,
                                 "consumo": None, "exportaciones": None})
        por_cod[cod]["di"], por_cod[cod]["df"] = v.get("Demanda intermedia"), v.get("Demanda final")
        orden.append(cod)
    for cod, nombre, v in d:
        por_cod.setdefault(cod, {"codigo": cod, "nombre": nombre, "di": None, "df": None,
                                 "consumo": None, "exportaciones": None})
        por_cod[cod]["consumo"] = next((v[k] for k in ROTULOS_CONSUMO if v.get(k) is not None), None)
        por_cod[cod]["exportaciones"] = v.get("Exportaciones")
        if cod not in orden:
            orden.append(cod)
    return [por_cod[c] for c in orden]


def unidades_clases(wb):
    """Los bloques por unidad de las cuatro hojas, o {} si la industria tiene
    una sola unidad (entonces el Word no escribe nada por clase)."""
    hojas = set(wb.sheetnames)
    u = {
        "instot": bloques_instot(wb["InsTot"]) if "InsTot" in hojas else [],
        "origen": bloques_origen(wb["Origen"]) if "Origen" in hojas else [],
        "clientes": bloques_clientes(wb["Clientes"]) if "Clientes" in hojas else [],
        "demandas": demandas_unidades(wb["Demandas"]) if "Demandas" in hojas else [],
    }
    n = max(len(v) for v in u.values())
    return u if n >= 2 else {}


# ----------------------------------------------------------------------
# Tablas del Word
# ----------------------------------------------------------------------
def tabla_word(doc, encabezados, filas, anchos, alinea, color_hdr, negritas=()):
    """Tabla al estilo de las de la maqueta: encabezado de color con texto en
    negrita y centrado, cuadrícula gris clara, Arial PT_TABLA. anchos en
    pulgadas (suman como mucho 7.0, el ancho de las gráficas); alinea: "l",
    "c" o "r" por columna; negritas: índices de filas en negrita (Total,
    Resto). Todas las filas llevan "conservar con el siguiente" para que la
    tabla no se parta de su fuente."""
    t = doc.add_table(rows=len(filas) + 1, cols=len(encabezados))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    for j, ancho in enumerate(anchos):
        t.columns[j].width = Inches(ancho)
    alin = {"l": WD_ALIGN_PARAGRAPH.LEFT, "c": WD_ALIGN_PARAGRAPH.CENTER,
            "r": WD_ALIGN_PARAGRAPH.RIGHT}
    for k, fila in enumerate([encabezados] + [list(f) for f in filas]):
        for j, texto in enumerate(fila):
            celda = t.rows[k].cells[j]
            celda.width = Inches(anchos[j])
            _borde_celda(celda, BORDE_TABLA)
            _margenes_celda(celda, arriba=40, lados=100)
            if k == 0:
                _sombrear_celda(celda, color_hdr)
            p = celda.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if k == 0 else alin[alinea[j]]
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.keep_with_next = True
            r = p.add_run(str(texto))
            r.font.name = "Arial"
            r.font.size = Pt(PT_TABLA)
            r.bold = (k == 0) or ((k - 1) in negritas)
    sep = doc.add_paragraph()
    sep.paragraph_format.space_after = Pt(0)
    sep.paragraph_format.line_spacing = Pt(6)
    sep.paragraph_format.keep_with_next = True
    return t


def _nd(v):
    return f1(v) if es_num(v) else "n.d."


def _etiqueta(nivel, cod, nombre):
    """«la clase 316211 …», «el subsector 313 …». Tras «de» o «a», `parrafo` hace la contracción."""
    return f"{articulo_nivel(nivel)} {nivel} {cod} {nombre}"


def _propia(nivel):
    return f"el propio {nivel}" if articulo_nivel(nivel) == "el" else f"la propia {nivel}"


# ----------------------------------------------------------------------
# Patrón A: una página por unidad
# ----------------------------------------------------------------------
def paginas_proveedores_clases(doc, bloques):
    """Páginas 23 a 27 de la maqueta. Oración: la PRIMERA fila del bloque (la
    etapa 1 lo escribe de mayor a menor) con su %; "la propia clase" si el
    proveedor principal es la misma unidad. Tabla: Total, Top 10 y Resto tal
    como vienen. Devuelve (páginas escritas, avisos)."""
    paginas, avisos = 0, []
    for b in bloques:
        cod, nombre, filas = b["codigo"], b["nombre"], b["filas"]
        if not filas:
            avisos.append(f"InsTot: el bloque de {cod} no trae proveedores; sin página")
            continue
        nivel = nivel_unidad(cod)
        c1, con1, p1 = filas[0]
        quien = (f"{_propia(nivel)}, {con1} ({c1})" if c1 == cod
                 else f"{con1} ({c1})")
        parrafo(doc, f"La actividad principal que provee insumos a "
                f"{_etiqueta(nivel, cod, nombre)} fue {quien}, con {f1(p1)}% del total.")
        titulo_grafica(doc, f"Principales proveedores de insumos de "
                       f"{_etiqueta(nivel, cod, nombre)}")
        cuerpo = [("", "Total", "100.0")]
        cuerpo += [(c, con, f1(p)) for c, con, p in filas]
        negritas = [0]
        if b["resto"] is not None:
            cuerpo.append(("", b.get("resto_rotulo") or "Resto de las actividades", f1(b["resto"])))
            negritas.append(len(cuerpo) - 1)
        tabla_word(doc, ("Código SCIAN", "Concepto", "%"), cuerpo,
                   (1.2, 5.0, 0.8), "clr", ENCABEZADO_INSUMOS, negritas)
        fuente(doc)
        salto_pagina(doc)
        paginas += 1
    return paginas, avisos


def paginas_origen_clases(doc, bloques):
    """Páginas 29 a 33 de la maqueta. Oración con la fila "Total ajustado";
    tabla con Total ajustado, Top 10 y Resto (Nacional % e Importada %; n.d.
    donde la fuente no desglosa)."""
    paginas, avisos = 0, []
    for b in bloques:
        cod, nombre = b["codigo"], b["nombre"]
        nac, imp = b["total"]
        if not es_num(nac) or not es_num(imp):
            avisos.append(f"Origen: el bloque de {cod} no trae el Total ajustado; sin página")
            continue
        nivel = nivel_unidad(cod)
        parrafo(doc, f"Del total de insumos utilizados por {_etiqueta(nivel, cod, nombre)}, "
                f"{f1(nac)}% fueron de origen nacional y {f1(imp)}% importados.")
        titulo_grafica(doc, f"Principales proveedores de insumos de "
                       f"{_etiqueta(nivel, cod, nombre)}: nacionales e importados")
        cuerpo = [("Total ajustado (sin comercio)", f1(nac), f1(imp))]
        cuerpo += [(f"{c} - {con}" if c else con, _nd(n), _nd(i)) for c, con, n, i in b["filas"]]
        negritas = [0]
        if b["resto"] is not None:
            cuerpo.append((b.get("resto_rotulo") or "Resto de las actividades", _nd(b["resto"][0]), _nd(b["resto"][1])))
            negritas.append(len(cuerpo) - 1)
        tabla_word(doc, ("Concepto", "Nacional %", "Importada %"), cuerpo,
                   (4.8, 1.1, 1.1), "lrr", ENCABEZADO_INSUMOS, negritas)
        if any(not es_num(n) or not es_num(i) for _c, _con, n, i in b["filas"]):
            nota_pie(doc, "n.d.: la fuente no reporta desglose nacional/importado "
                     "para esa actividad.")
        fuente(doc)
        salto_pagina(doc)
        paginas += 1
    return paginas, avisos


def paginas_clientes_clases(doc, bloques):
    """Páginas 39 a 43 de la maqueta. Oración: la PRIMERA fila del bloque;
    tabla con la demanda intermedia ajustada (100), el Top y el Resto."""
    paginas, avisos = 0, []
    for b in bloques:
        cod, nombre, filas = b["codigo"], b["nombre"], b["filas"]
        if not filas:
            avisos.append(f"Clientes: el bloque de {cod} no trae clientes; sin página")
            continue
        nivel = nivel_unidad(cod)
        den1, p1 = filas[0]
        m = _RE_TITULO.match(den1)
        c1 = scian_str(m.group(1)) if m else ""
        quien = (f"{_propia(nivel)}, {sin_codigo(den1)} ({c1})" if c1 == cod
                 else f"{sin_codigo(den1)}" + (f" ({c1})" if c1 else ""))
        parrafo(doc, f"En {_etiqueta(nivel, cod, nombre)}, la actividad que sobresale "
                f"como la más importante como cliente fue {quien}, con {f1(p1)}% de la "
                "demanda intermedia.")
        titulo_grafica(doc, f"Principales clientes de {_etiqueta(nivel, cod, nombre)}",
                       "Porcentajes respecto al total de la demanda intermedia")
        cuerpo = [("Total de la demanda intermedia", "100.0")]
        cuerpo += [(den, f1(p)) for den, p in filas]
        negritas = [0]
        if b["resto"] is not None:
            cuerpo.append((b.get("resto_rotulo") or "Resto de las actividades", f1(b["resto"])))
            negritas.append(len(cuerpo) - 1)
        tabla_word(doc, ("Denominación", "%"), cuerpo, (6.0, 1.0), "lr",
                   ENCABEZADO_CLIENTES, negritas)
        fuente(doc)
        salto_pagina(doc)
        paginas += 1
    return paginas, avisos


# ----------------------------------------------------------------------
# Patrón B: oraciones por unidad en la página de la industria
# ----------------------------------------------------------------------
def oraciones_demandas_clases(doc, unidades):
    """Página 36 de la maqueta: una oración por clase con su demanda final e
    intermedia (% de la producción, bloque B). Devuelve (oraciones, avisos)."""
    n, avisos = 0, []
    for u in unidades:
        if not es_num(u["di"]) or not es_num(u["df"]):
            avisos.append(f"Demandas: la fila de {u['codigo']} no trae DI y DF en el bloque B")
            continue
        nivel = nivel_unidad(u["codigo"])
        etiqueta = _etiqueta(nivel, u["codigo"], u["nombre"])
        # Palabra por palabra de las maquetas revisadas del 9 dic 2026 (Calzado, Farmacéutica y
        # Textil; 6 de 9 veces con esta forma, las otras 3 con «se constituyó como insumo de»):
        # la intermedia va como «el resto», sin su porcentaje. Antes: «…y el 17.5% se vendió como
        # insumo a otras actividades, es decir, fue a la demanda intermedia».
        if u["df"] == 0.0:
            # Maqueta de Cemento (clase 327320): sin demanda final. La comparación con 0.0 es la
            # del valor tal como viene del Excel, como en la demanda final (PLAN 5.4).
            parrafo(doc, f"En {etiqueta} la producción se destinó a la demanda intermedia por lo que "
                    "no envió producción a la demanda final.")
        else:
            parrafo(doc, f"En {etiqueta}, el {f1(u['df'])}% de la producción se destinó a la demanda "
                    "final y el resto se destinó como insumo a otras actividades, es decir, se envió "
                    "a la demanda intermedia.")
        n += 1
    return n, avisos


def oraciones_demanda_final_clases(doc, unidades):
    """Página 37 de la maqueta: una oración por clase con el reparto de su
    demanda final (bloque D). Misma regla de redacción que la industria
    (PLAN_EQUIPO.md 5.4): "en su totalidad" cuando el otro componente vale 0.0
    tal como viene del Excel."""
    n, avisos = 0, []
    for u in unidades:
        cp, exp = u["consumo"], u["exportaciones"]
        if not es_num(cp) or not es_num(exp):
            avisos.append(f"Demandas: la fila de {u['codigo']} no trae el bloque D completo")
            continue
        nivel = nivel_unidad(u["codigo"])
        if exp == 0.0:
            reparto = "correspondió en su totalidad al consumo privado y de gobierno"
        elif cp == 0.0:
            reparto = "correspondió en su totalidad a las exportaciones"
        else:
            # Orden de las maquetas revisadas del 9 dic 2026: «se distribuyó en el consumo privado
            # en 82.4% y las exportaciones 17.6 por ciento». Se conserva «y de gobierno» porque el
            # Excel junta los dos consumos (pregunta D-3). Antes: «…en 82.4% al consumo privado y
            # de gobierno y 17.6% a las exportaciones».
            reparto = (f"se distribuyó en el consumo privado y de gobierno en {f1(cp)}% y las "
                       f"exportaciones {f1(exp)} por ciento")
        parrafo(doc, f"En {_etiqueta(nivel, u['codigo'], u['nombre'])}, la demanda final "
                f"{reparto}.")
        n += 1
    return n, avisos
