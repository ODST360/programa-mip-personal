# -*- coding: utf-8 -*-
"""
word/estados.py — Páginas de los estados y de la evolución histórica de los Censos
===================================================================================
Módulo del EQUIPO WORD (9 dic 2026; diseño documentos/Diseno_estados_e_historicos_CE_2026-12-07.md,
pendiente 9.67). Lo importa `reporte_mip.py`. Lee el libro
resultados/<Industria>/CE_Estados/CE_Estados_<industria>_Resultados.xlsx (motores/estados_ce.py)
y sus PNG (motores/graficas_estados.py) y escribe estas páginas de la maqueta VF de Calzado:

    8 a 13   producción bruta por entidad: oración y tabla, de la industria y de cada unidad
    14 a 19  personal ocupado por entidad: lo mismo
    20       unidades económicas por entidad (texto de MaquetaCerveza25; solo la industria)
    44 a 46  número de unidades económicas 2003 a 2023 (dentro del capítulo de Censos)
    78       mujeres en la economía total y otros sectores (dentro del capítulo de Censos)
    79 a 81  evolución de la participación de mujeres 2003 a 2023 (dentro del capítulo de Censos)

TEXTOS (regla del 24 nov 2026): copiados palabra por palabra de la maqueta; solo cambian el nombre
de la industria o de la unidad, las cifras y las entidades. Erratas de la maqueta: las pp. 15 y
18 se escriben como las pp. 16, 17 y 19 («el Personal ocupado de la clase…», «Estas entidades
fueron…») y la p. 79 como su oración de la clase 316213 («…en el personal ocupado de la clase…»)
(pregunta T-7). Texto que NO viene de la maqueta: la leyenda de «n.d.» bajo las tablas con
entidades confidenciales (marcas aprobadas por la tutora el 13 nov 2026, cada una con su leyenda).
Las confidenciales van al final de cada tabla con «n.d.», como su maqueta (que trae todas las
entidades) y lo que indicó la tutora el 10 dic: distinguir cero, ausencia y confidencial (revisión de
Alejandro al #157, 14 dic 2026; sustituye la decisión del 11 dic de dejarlas solo en el Excel).

REGLA (CLAUDE.md): el Word no calcula ni ordena. Las cifras de las oraciones salen de la hoja
Oraciones por su rótulo exacto; las tablas, de las hojas Estados_* en su orden; las gráficas
son los PNG. Si un rótulo no trae valor, la oración va [PENDIENTE] con el motivo de la columna
Origen (regla de certeza de las entidades principales, DENUE, empate o grupo sin cifra en la
p. 78). Si no hay
libro, cada tramo lleva su encabezado y un [PENDIENTE] que pide correr el motor.
Formato de los porcentajes de las tablas: un decimal; los menores de 0.1, con su primera cifra
significativa (0.06, 0.003), como la maqueta, que usa más decimales para los muy chicos
(pregunta T-4; es solo cómo se escribe la cifra del Excel).
"""
import math
import sys
from pathlib import Path

from docx.enum.text import WD_ALIGN_PARAGRAPH
from openpyxl import load_workbook

from word.clases import tabla_word, nivel_unidad, articulo_nivel, ENCABEZADO_INSUMOS
from word.formato import parrafo, encabezado, titulo_grafica, foto, pendiente, salto_pagina, nota_pie
from word.inicio import _termino
from word.lectores import f1, es_num
from word.series import subtitulo, mayuscula, miles

FUENTE_ESTADOS_PB = "Fuente: INEGI. Censos económicos 2024"          # tal cual pp. 8 a 13
FUENTE_CE_2024 = "Fuente: INEGI. Censos Económicos (CE), 2024."
FUENTE_HISTORICO = "Fuente: INEGI. Censos Económicos (CE), 2004, 2009, 2014, 2019 y 2024."
LEYENDA_ND = "n.d. (no disponible por confidencialidad)"          # leyenda aprobada por la tutora el 13 nov 2026
ANCHO_GRAFICA = 5.0
ANCHOS_TABLA = (3.4, 0.9)
ESTADO_ND = "n.d."
# Número de entidades con palabra, como la maqueta («se concentró en seis entidades federativas»):
# solo da formato al número que escribió la etapa 1 (el número de entidades principales).
NUMEROS = {2: "dos", 3: "tres", 4: "cuatro", 5: "cinco", 6: "seis", 7: "siete", 8: "ocho", 9: "nueve",
           10: "diez", 11: "once", 12: "doce", 13: "trece", 14: "catorce", 15: "quince", 16: "dieciséis",
           17: "diecisiete", 18: "dieciocho", 19: "diecinueve", 20: "veinte", 21: "veintiuna",
           22: "veintidós", 23: "veintitrés", 24: "veinticuatro", 25: "veinticinco", 26: "veintiséis",
           27: "veintisiete", 28: "veintiocho", 29: "veintinueve", 30: "treinta", 31: "treinta y una",
           32: "treinta y dos"}         # en femenino: «veintiuna entidades»
NINGUNO = "ninguno"     # lista vacía en la hoja Oraciones (motores/estados_ce.py, NINGUNO)


def carpeta_estados(xls):
    """resultados/<Industria>/CE_Estados/, hermana de la carpeta MIP/ del Excel MIP."""
    c = Path(xls).parent.parent / "CE_Estados"
    return c if c.is_dir() else None


def clave_catalogo(carpeta_industria):
    """Clave del catálogo de la industria de resultados/<Industria>/, con la misma regla con que
    motores/estados_ce.py nombra el libro (catalogo.clave y sus ALIASES: «Chocolate» →
    «chocolate_y_confiteria»)."""
    motores = str(Path(__file__).resolve().parent.parent / "motores")
    if motores not in sys.path:
        sys.path.insert(0, motores)
    import catalogo_industrias as catalogo
    k = catalogo.clave(Path(carpeta_industria).name)
    return catalogo.ALIASES.get(k, k)


def excel_estados(carpeta):
    """(libro de la industria o None, motivo). Se toma el que lleva la clave de la industria de esa
    carpeta, nunca «el más reciente»: un libro de otra industria copiado ahí no se usa."""
    if carpeta is None:
        return None, None
    esperado = Path(carpeta) / f"CE_Estados_{clave_catalogo(Path(carpeta).parent)}_Resultados.xlsx"
    if esperado.is_file():
        return esperado, None
    otros = sorted(p.name for p in Path(carpeta).glob("CE_Estados_*_Resultados.xlsx"))
    if otros:
        return None, (f"en {carpeta} no está {esperado.name}; hay {', '.join(otros)}, que no es de esta "
                      "industria y no se usa")
    return None, None


def pct_tabla(v):
    """Cómo se escribe un porcentaje de la tabla (ver docstring del módulo). Un porcentaje vacío
    (sin denominador, decisión 5) se deja en blanco: «n.d.» es solo para la cifra que el INEGI no
    publica, y eso lo dice la columna Estado, no este valor."""
    if v is None or v == "":
        return ""
    if not es_num(v):
        return ESTADO_ND
    if v >= 0.1 or v == 0:
        return f1(v)
    d = -int(math.floor(math.log10(v)))
    r = round(v, d)
    if r >= 0.1:                        # 0.0957 → 0.1, no «0.10»: al redondear ya es ≥ 0.1
        return f1(v)
    if r >= 10 ** (1 - d):              # 0.00996 → 0.01, no «0.010»: el redondeo subió una cifra
        d -= 1
    return f"{v:.{d}f}"


def lista_y(nombres):
    return nombres[0] if len(nombres) == 1 else ", ".join(nombres[:-1]) + " y " + nombres[-1]


def articulo_y_termino(nombre):
    """«la industria del calzado» → «la Industria del calzado», como la oración de la p. 78 de la
    maqueta: el artículo se queda y el resto se escribe como término (word/inicio.py, _termino)."""
    for articulo in ("la ", "el ", "los ", "las "):
        if nombre.lower().startswith(articulo):
            return nombre[:len(articulo)].lower() + _termino(nombre)
    return _termino(nombre)


def _filas(ws):
    filas = [list(f) for f in ws.iter_rows(values_only=True)]
    enc = [str(x).strip() if x is not None else "" for x in filas[0]] if filas else []
    return enc, [f for f in filas[1:] if any(v is not None for v in f)]


class Estados:
    """Lee el libro una sola vez y escribe las páginas. `info` va al resumen de la consola."""

    def __init__(self, xls, IND):
        # «la Industria del calzado», con mayúscula, como la maqueta en todas estas páginas (oraciones,
        # títulos y encabezados; revisión a mano de Alejandro, 15 dic 2026). Solo cambia el texto.
        self.IND = articulo_y_termino(IND)
        self.info = {"excel": None, "incluidas": [], "pendientes": [], "faltan_png": []}
        self.carpeta = carpeta_estados(xls)
        ruta, motivo = excel_estados(self.carpeta)
        self.ok = ruta is not None
        self.motivo = motivo or ("no hay libro de estados en resultados/<Industria>/CE_Estados/; falta "
                                 "correr python3 motores/estados_ce.py --datos <carpeta de los Datos Abiertos>")
        if not self.ok:
            return
        self.info["excel"] = ruta
        wb = load_workbook(ruta, data_only=True)
        enc, filas = _filas(wb["Oraciones"])
        j_r, j_v, j_o = enc.index("Rótulo"), enc.index("Valor"), enc.index("Origen")
        self.oraciones = {f[j_r]: (f[j_v], f[j_o]) for f in filas}
        enc, filas = _filas(wb["Hist_UE"])
        self.anios = [int(e) for e in enc if e.isdigit()]
        self.unidades = [(str(f[enc.index("Código")]), f[enc.index("Unidad")]) for f in filas]
        self.tablas = {}
        for hoja in ("Estados_PB", "Estados_PO", "Estados_UE"):
            enc, filas = _filas(wb[hoja])
            j = {n: enc.index(n) for n in ("Unidad", "Entidad federativa", "%", "Estado")}
            # «En el Word» (preguntas 7 y 10, 16 dic 2026): la etapa 1 marca qué renglones van a la
            # tabla (total, entidades de 1 % o más y «Resto de las entidades federativas»). Un libro
            # anterior sin esa columna se lee completo, como antes.
            j_w = enc.index("En el Word") if "En el Word" in enc else None
            por = self.tablas.setdefault(hoja, {})
            for f in filas:
                if j_w is not None and f[j_w] != "Sí":
                    continue
                por.setdefault(str(f[j["Unidad"]]), []).append((f[j["Entidad federativa"]], f[j["%"]], f[j["Estado"]]))
        wb.close()

    # ---------------------------------------------------------------- ayudantes
    def marcar(self, motivo):
        self.info["pendientes"].append(motivo)
        pendiente(self.doc, motivo)

    def valor(self, rotulo):
        """(valor, origen) del rótulo; sin valor, (None, motivo). El motivo es lo que la etapa 1
        escribió después de «sin valor:» en la columna Origen (lo demás es el origen técnico, que
        se queda en el Excel)."""
        v, origen = self.oraciones.get(rotulo, (None, f"la hoja Oraciones no trae «{rotulo}»"))
        if v not in (None, ""):
            return v, origen
        origen = str(origen or f"sin valor en «{rotulo}»")
        return None, origen.split("sin valor: ", 1)[1] if "sin valor: " in origen else origen

    def entidades(self, corto, codigo):
        """(porcentaje, entidades, número con palabra, motivo) de la oración de las entidades
        principales (etapa 1, preguntas 7 y 10). La maqueta solo tiene la oración en plural: con una
        sola entidad, o con más de las que tiene NUMEROS, va [PENDIENTE] con el motivo."""
        x, motivo = self.valor(f"Porcentaje de las entidades principales, {corto} ({codigo})")
        ent, _ = self.valor(f"Entidades principales, {corto} ({codigo})")
        if x is None or ent is None:
            return None, None, None, motivo
        ent = str(ent).split("; ")
        if len(ent) not in NUMEROS:
            return None, None, None, (f"{len(ent)} entidad(es) llegan a 1 %; la maqueta solo tiene la oración "
                                      "en plural, de dos o más")
        return x, ent, NUMEROS[len(ent)], ""

    def nombre(self, codigo, nombre, clase_mayuscula=False):
        """La industria por su nombre editorial; una unidad como «la clase 316211 Fabricación…»."""
        if codigo == self.unidades[0][0]:
            return self.IND
        nivel = nivel_unidad(codigo)
        # «el» para sector y subsector; tras «de», `parrafo` hace la contracción («del subsector»)
        return f"{articulo_nivel(nivel)} {nivel.capitalize() if clase_mayuscula else nivel} {codigo} {nombre}"

    def grafica(self, png, titulo, unidades, fuente_texto):
        titulo_grafica(self.doc, titulo, unidades)
        ruta = self.carpeta / "graficas" / png if self.carpeta else None
        if ruta is None or not ruta.is_file():
            self.info["faltan_png"].append(png)
            self.marcar(f"falta CE_Estados/graficas/{png} (la dibuja motores/graficas_estados.py)")
            return
        foto(self.doc.add_paragraph(), ruta, ANCHO_GRAFICA)
        parrafo(self.doc, fuente_texto, 10, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=8)

    def tabla(self, hoja, codigo, titulo, fuente_texto):
        filas = self.tablas.get(hoja, {}).get(codigo)
        titulo_grafica(self.doc, titulo, "Porcentaje")
        if not filas:
            self.marcar(f"{hoja}: la unidad {codigo} no tiene tabla en el libro de estados")
            return
        cuerpo = [(e, pct_tabla(p) if est != ESTADO_ND else ESTADO_ND) for e, p, est in filas]
        tabla_word(self.doc, ("Entidad federativa", "%"), cuerpo, ANCHOS_TABLA, "lr", ENCABEZADO_INSUMOS)
        if any(est == ESTADO_ND for _e, _p, est in filas):
            nota_pie(self.doc, LEYENDA_ND)
        parrafo(self.doc, fuente_texto, 10, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=8)

    def _sin_libro(self, doc, titulo, paginas):
        self.doc = doc
        encabezado(doc, titulo)
        self.marcar(f"{titulo} (maqueta {paginas}): {self.motivo}")
        salto_pagina(doc)

    # ---------------------------------------------------------------- pp. 8 a 20
    def paginas_estados(self, doc):
        self.doc = doc
        titulo = f"{mayuscula(self.IND)} en los estados"
        if not self.ok:
            return self._sin_libro(doc, titulo, "pp. 8 a 20")
        anio = self.anios[-1]
        encabezado(doc, titulo)
        # «seis» de la maqueta = número de entidades de 1 % o más (preguntas 7 y 10, 16 dic 2026).
        secciones = (
            ("Estados_PB", "producción bruta", "Producción bruta en los estados", FUENTE_ESTADOS_PB,
             lambda u, x, ent, n: (f"En {anio}, la Producción bruta de {u} se concentró en {n} entidades "
                                   f"federativas, las cuales representaron el {f1(x)}% de la producción nacional. "
                                   f"Estas entidades fueron {ent}."),
             lambda u: f"Producción bruta de {u} según estado, {anio}"),
            ("Estados_PO", "personal ocupado", "Personal ocupado en los estados", FUENTE_CE_2024,
             lambda u, x, ent, n: (f"En {anio}, el Personal ocupado de {u} se concentró en {n} entidades "
                                   f"federativas, las cuales representaron el {f1(x)} por ciento. "
                                   f"Estas entidades fueron {ent}."),
             lambda u: f"Personal ocupado de {u} según estado, {anio}"),
        )
        for hoja, corto, sub, fuente_texto, oracion, titulo_tabla in secciones:
            for k, (codigo, nombre) in enumerate(self.unidades):
                if k == 0:
                    subtitulo(doc, sub)
                u = self.nombre(codigo, nombre)
                x, ent, n, motivo = self.entidades(corto, codigo)
                if x is None:
                    self.marcar(f"oración de las entidades principales, {corto}, {codigo}: {motivo}")
                else:
                    parrafo(doc, oracion(u, x, lista_y(ent), n))
                self.tabla(hoja, codigo, titulo_tabla(u), fuente_texto)
                salto_pagina(doc)
            self.info["incluidas"].append(sub)
        # p. 20: solo la industria, como MaquetaCerveza25 (la única maqueta que trae texto aquí).
        codigo = self.unidades[0][0]
        subtitulo(doc, "Unidades económicas en los estados")
        x, ent, n, motivo = self.entidades("unidades económicas", codigo)
        if x is None:
            self.marcar(f"oración de las entidades principales, unidades económicas: {motivo}")
        else:
            parrafo(doc, f"En {anio}, las Unidades económicas de {self.IND} de las {n} entidades federativas "
                         f"más relevantes representaron el {f1(x)} % del total nacional. Estas entidades "
                         f"fueron {lista_y(ent)}.")
        self.tabla("Estados_UE", codigo, f"Unidades económicas en {self.IND} según estado, {anio}", FUENTE_CE_2024)
        self.info["incluidas"].append("Unidades económicas en los estados")
        salto_pagina(doc)

    # ---------------------------------------------------------------- pp. 44 a 46
    def pagina_numero_ue(self, doc):
        """Va dentro del capítulo de Censos, después de su título y antes de «Tamaño…»."""
        self.doc = doc
        if not self.ok:
            subtitulo(doc, "Número de unidades económicas")
            self.marcar(f"Número de unidades económicas (maqueta pp. 44 a 46): {self.motivo}")
            salto_pagina(doc)
            return
        subtitulo(doc, "Número de unidades económicas")
        a0, a1 = self.anios[0], self.anios[-1]
        for k, (codigo, nombre) in enumerate(self.unidades):
            u = self.nombre(codigo, nombre, clase_mayuscula=True)
            # Oración de la maqueta: «El número de unidades económicas de … creció de X en 2003, a
            # Y en 2025.» Sin el dato de 2025 del DENUE (T-8) llega a 2023, el último censo; el
            # verbo («creció» o «disminuyó») lo escribe la etapa 1 (propuesta de Alejandro, 15 dic).
            x0, m0 = self.valor(f"Unidades económicas {a0} ({codigo})")
            x25, _m = self.valor(f"Unidades económicas 2025 ({codigo})")
            x1, m1 = (x25, None) if x25 is not None else self.valor(f"Unidades económicas {a1} ({codigo})")
            anio1 = 2025 if x25 is not None else a1
            verbo, mv = self.valor(f"Verbo unidades económicas ({codigo})")
            if x0 is None or x1 is None or verbo is None:
                self.marcar(f"oración del número de unidades económicas de {codigo}: {m0 or m1 or mv}")
            else:
                parrafo(doc, f"El número de unidades económicas de {u} {verbo} de {miles(x0)} en {a0}, "
                             f"a {miles(x1)} en {anio1}.", 12)
            self.grafica(f"e44_{codigo}.png", f"Evolución de las unidades económicas de {u}",
                         "Número de unidades económicas", FUENTE_HISTORICO)
            if k == 0 or k % 2 == 0 or k == len(self.unidades) - 1:
                salto_pagina(doc)
        self.info["incluidas"].append("Número de unidades económicas")

    # ---------------------------------------------------------------- pp. 78 a 81
    def oracion_p78(self):
        """Oración de la p. 78, plantilla de las maquetas de Calzado y Cemento:
          «El porcentaje de mujeres empleadas en la Industria del calzado (39.5%) fue mayor a la de
          las Industrias manufactureras y menor a los comercios, los servicios, la economía total.»
          «El porcentaje de mujeres empleadas en la Industria del cemento (12.3%) fue menor a la de
          los comercios, los servicios, la economía total y las Industrias manufactureras.»
        Con grupos de los dos lados, las dos partes, como Calzado (la segunda lista va sin «y», como
        la maqueta); si todos están de un lado, una sola, como Cemento. Qué grupos van en cada parte
        y en qué orden lo decide la etapa 1 (hoja Oraciones); aquí solo se escribe. Sin valor, el
        [PENDIENTE] con el motivo y devuelve None."""
        codigo = self.unidades[0][0]
        x, motivo_x = self.valor(f"Mujeres % de la industria, economía total y otros sectores ({codigo})")
        menores, motivo = self.valor(f"Grupos con menor % de mujeres que la industria ({codigo})")
        mayores, _ = self.valor(f"Grupos con mayor % de mujeres que la industria ({codigo})")
        if None in (x, menores, mayores):
            self.marcar(f"oración de la comparación con la economía total y otros sectores: "
                        f"{motivo_x if x is None else motivo}")
            return None
        menores = [] if menores == NINGUNO else str(menores).split("; ")
        mayores = [] if mayores == NINGUNO else str(mayores).split("; ")
        inicio = f"El porcentaje de mujeres empleadas en {articulo_y_termino(self.IND)} ({f1(x)}%) fue "
        if menores and mayores:
            return inicio + f"mayor a la de {lista_y(menores)} y menor a {', '.join(mayores)}."
        if menores:
            return inicio + f"mayor a la de {lista_y(menores)}."
        return inicio + f"menor a la de {lista_y(mayores)}."

    def paginas_mujeres(self, doc):
        """Van dentro del capítulo de Censos, después de «Personal ocupado según sexo» (p. 77)."""
        self.doc = doc
        titulo78 = "Personal ocupado en la economía total y otros sectores económicos según sexo"
        if not self.ok:
            return self._sin_libro(doc, titulo78, "pp. 78 a 81")
        encabezado(doc, titulo78)
        oracion = self.oracion_p78()
        if oracion:
            parrafo(doc, oracion)
        self.grafica("e78.png", titulo78, "Porcentaje", FUENTE_CE_2024)
        self.info["incluidas"].append("Personal ocupado en la economía total y otros sectores")
        salto_pagina(doc)

        a0, a1 = self.anios[0], self.anios[-1]
        encabezado(doc, f"Evolución del personal ocupado de {self.IND} según sexo")
        for codigo, nombre in self.unidades:
            u = self.nombre(codigo, nombre)
            m0, motivo = self.valor(f"Mujeres % {a0} ({codigo})")
            m1, _ = self.valor(f"Mujeres % {a1} ({codigo})")
            verbo, motivo_v = self.valor(f"Verbo mujeres ({codigo})")
            if None in (m0, m1, verbo):
                self.marcar(f"oración de la participación de las mujeres, {codigo}: {motivo_v if verbo is None else motivo}")
            else:
                parrafo(doc, f"De {a0} a {a1}, la participación de las mujeres en el personal ocupado de {u} "
                             f"{verbo} de {f1(m0)}% a {f1(m1)} por ciento.")
        for k, (codigo, nombre) in enumerate(self.unidades):
            u = self.nombre(codigo, nombre)
            self.grafica(f"e79_{codigo}.png", f"Evolución del personal ocupado de {u} según sexo",
                         "Porcentajes respecto al total del personal ocupado", FUENTE_HISTORICO)
            # Como la maqueta: la p. 79 lleva las oraciones y dos gráficas; después, dos por página.
            if k % 2 == 1 or k == len(self.unidades) - 1:
                salto_pagina(doc)
        self.info["incluidas"].append("Evolución del personal ocupado según sexo")
