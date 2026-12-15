# -*- coding: utf-8 -*-
"""Catálogo versionado de metadatos por industria.

E8: concentra códigos SCIAN, código rector cuando está documentado,
nombre editorial, correspondencias aprobadas con la MIP 2018 y el índice
de precios al consumidor que representa a cada industria (campo "inpc").

Este módulo solo declara metadatos. No modifica datos de entrada ni activa
el uso de códigos rectores o equivalencias en los cálculos.
"""
import re
import unicodedata

# Campo "inpc" (DECISIÓN DEL 30 OCT 2026, PLAN_EQUIPO.md 6.3; tarea 9.48 j). Índice de
# precios al consumidor que representa lo que produce la industria, para las páginas 92 y
# 93 del Word; lo lee motores/series_mensuales.py. Forma:
#   {"nombre": "<número y nombre tal como los escribe el INEGI en la herramienta de índices
#    de precios>", "tipo": "agrupación" | "genérico"}; una lista de esos diccionarios si la
#   industria necesita más de uno (cada uno va en su renglón; no se promedian índices); o
#   None cuando el consumidor no compra lo que la industria produce: la página 92 va con el
#   INPC general y una nota, nunca se inventa.
# Solo el nombre, no la clave: la clave viaja en el IQY común
# datos/series/comunes/S9_inpc_*.iqy y el lector empareja por el nombre que devuelve el INEGI.
# Regla propuesta en la sección 8 de documentos/Exploracion_fuentes_series_2026-10-28.md:
# una agrupación cuando cubre a la industria; un genérico cuando la agrupación mezcla
# productos ajenos; nada cuando el INPC no mide ese producto.
# PROPUESTA PENDIENTE DE LA TUTORA (prompt 03, P-21): los nombres salen de esa sección 8
# (árbol del INPC, base segunda quincena de julio 2018, canasta 2024). Al 1 nov 2026 solo
# "38 Calzado" está comprobado contra el IQY común; los demás se comprueban cuando se vuelva
# a bajar ese IQY con sus series.

# Campo "nombre" de un código (15 dic 2026), opcional: cómo se llama esa unidad en el
# documento cuando la tutora la nombra distinto de la MIP. Hoy solo el rector de Cemento. La
# etapa 1 lo escribe en la fila "Nombre rector" de Validacion en lugar del nombre de la MIP y lo
# avisa en la sección 4; no cambia ninguna cifra ni el nombre con que se buscan los datos.

# Campo "planeacion" (30 nov 2026; diseño 9.60 a, punto 9, documentos/arquitectura/
# Diseno_generar_libro_ce_2026-11-30.md). Liga cada industria con su renglón de la Planeación
# de la tutora (prompts/referencias/Planeacion_17_Industrias_2026-10-05.xlsx, hoja
# CatalogoPython), que define el alcance de cada industria:
#   {"id": <industria_id de la Planeación>, "tipo": "suma" | "individual" (tipo_delimitacion)}
# Hace falta porque los nombres de la Planeación no coinciden con las claves («Lavanderías y
# Tintorerías» es `lavanderias`). pruebas/test_catalogo_planeacion.py compara códigos, orden,
# roles y tipo contra la Planeación y falla si difieren fuera de sus diferencias aprobadas.
# Ningún programa lo usa para calcular.

CATALOGO = {
    "automotriz": {
        "nombre_editorial": "la industria automotriz",
        "planeacion": {"id": 1, "tipo": "suma"},
        "codigos": [
            {"codigo": "3361"},
            {"codigo": "3362"},
            {"codigo": "3363"},
        ],
        "inpc": {"nombre": "206 Automóviles", "tipo": "genérico"},
    },
    "calzado": {
        "nombre_editorial": "la industria del calzado",
        "planeacion": {"id": 6, "tipo": "individual"},
        "codigos": [
            {"codigo": "3162", "rol": "rector"},
            {"codigo": "316211", "rol": "desglose"},
            {"codigo": "316212", "rol": "desglose"},
            {"codigo": "316213", "rol": "desglose"},
            {"codigo": "316214", "rol": "desglose"},
            {"codigo": "316219", "rol": "desglose"},
        ],
        "inpc": {"nombre": "38 Calzado", "tipo": "agrupación"},
    },
    # Nombre editorial y nombre del rector como los escribe la maqueta revisada de la tutora
    # (Maqueta_Cemento26.docx, 9 dic 2026: «Conociendo la industria del cemento», «Rama 3273
    # Fabricación de cemento, concreto y sus productos»; pedido de Alejandro, 15 dic 2026). La MIP
    # 2018 y el SCNM (SCIAN 2018), la base de los Censos 2024 (SCIAN 2023) y la Planeación de las
    # 17 industrias dicen «Fabricación de cemento y productos de concreto»: el nombre de la rama
    # no sale de ninguna de esas fuentes, sino de la maqueta.
    "cemento": {
        "nombre_editorial": "la industria del cemento",
        "planeacion": {"id": 7, "tipo": "individual"},
        "codigos": [
            {"codigo": "3273", "rol": "rector",
             "nombre": "Fabricación de cemento, concreto y sus productos"},
            {"codigo": "327310", "rol": "desglose"},
            {"codigo": "327320", "rol": "desglose"},
            {"codigo": "327330", "rol": "desglose"},
            {"codigo": "327391", "rol": "desglose"},
            {"codigo": "327399", "rol": "desglose"},
        ],
        # DECISIÓN DEL 30 OCT: el consumidor no compra lo que la industria produce; página 92
        # con el INPC general y nota.
        "inpc": None,
    },
    "cerveza": {
        "nombre_editorial": "la industria de la cerveza",
        "planeacion": {"id": 2, "tipo": "individual"},
        "codigos": [
            {"codigo": "312120"},
        ],
        "inpc": {"nombre": "108 Cerveza", "tipo": "genérico"},
    },
    "chocolate_y_confiteria": {
        "nombre_editorial": "la industria del chocolate y la confitería",
        "planeacion": {"id": 3, "tipo": "suma"},
        "codigos": [
            {"codigo": "311350"},
            {"codigo": "311340"},
        ],
        "inpc": {"nombre": "24 Chocolates y golosinas", "tipo": "agrupación"},
    },
    "construccion": {
        "nombre_editorial": "la industria de la construcción",
        "planeacion": {"id": 4, "tipo": "individual"},
        "codigos": [
            {"codigo": "23", "rol": "rector"},
            {"codigo": "236", "rol": "desglose"},
            {"codigo": "237", "rol": "desglose"},
            {"codigo": "238", "rol": "desglose"},
        ],
        # DECISIÓN DEL 30 OCT: el consumidor no compra lo que la industria produce; página 92
        # con el INPC general y nota.
        "inpc": None,
    },
    "farmaceutica": {
        "nombre_editorial": "la industria farmacéutica",
        "planeacion": {"id": 8, "tipo": "individual"},
        "codigos": [
            {"codigo": "3254", "rol": "rector"},
            {"codigo": "325411", "rol": "desglose"},
            {"codigo": "325412", "rol": "desglose"},
        ],
        "inpc": {"nombre": "55 Medicamentos", "tipo": "agrupación"},
    },
    # Industria gráfica (PLAN_EQUIPO.md 6.4 y 9.52 g, 12 nov 2026). La clave es la pestaña
    # `Grafica` de la base limpia de Censos (generar_base_limpia.py --industria Grafica). El
    # rector 3231 y las tres clases están en la MIP 2018 (hojas *Rama y *Clase de
    # MIP18Completa.xlsx, comprobado el 12 nov 2026).
    "grafica": {
        "nombre_editorial": "la industria gráfica",
        "planeacion": {"id": 17, "tipo": "individual"},
        "codigos": [
            {"codigo": "3231", "rol": "rector"},
            {"codigo": "323111", "rol": "desglose"},
            {"codigo": "323119", "rol": "desglose"},
            {"codigo": "323120", "rol": "desglose"},
        ],
        # Sin campo "inpc" por ahora: no se ha revisado en el árbol del INPC qué índice
        # representa a la impresión (decisión de la tutora, P-21); series_mensuales.py avisa.
    },
    "hule": {
        "nombre_editorial": "la industria del hule",
        "planeacion": {"id": 9, "tipo": "individual"},
        "codigos": [
            {"codigo": "3262", "rol": "rector"},
            {"codigo": "326211", "rol": "desglose"},
            {"codigo": "326212", "rol": "desglose"},
            {"codigo": "326220", "rol": "desglose"},
            {"codigo": "326290", "rol": "desglose"},
        ],
        "inpc": {"nombre": "210 Neumáticos", "tipo": "genérico"},
    },
    "juguetes": {
        "nombre_editorial": "la industria del juguete",
        "planeacion": {"id": 10, "tipo": "suma"},
        "codigos": [
            {"codigo": "339930"},
            {"codigo": "336992"},
        ],
        "inpc": {"nombre": "240 Juguetes y juegos de mesa", "tipo": "genérico"},
    },
    "lavanderias": {
        "nombre_editorial": "los servicios de lavandería y tintorería",
        "planeacion": {"id": 11, "tipo": "individual"},
        "codigos": [
            {"codigo": "8122"},
        ],
        "inpc": {"nombre": "39 Limpieza de vestido y mantenimiento", "tipo": "agrupación"},
    },
    "quimica": {
        "nombre_editorial": "la industria química",
        "planeacion": {"id": 12, "tipo": "suma"},
        # Las 15 clases de la Planeación de las 17 (datos/Planeacion_17_Industrias_para
        # Python.xlsx, hoja CatalogoPython; copia en prompts/referencias/Planeacion_17_
        # Industrias_2026-10-05.xlsx): tipo «suma», rol «componente», sin rector. En este
        # catálogo un componente de suma va sin "rol", como en Automotriz o Textil (5.5).
        "codigos": [
            {"codigo": "325110"},
            {"codigo": "325120"},
            {"codigo": "325130"},
            {"codigo": "325180"},
            {"codigo": "325190"},
            {"codigo": "325211"},
            {"codigo": "325212"},
            {"codigo": "325220"},
            {"codigo": "325310"},
            {"codigo": "325320"},
            # 9.22 (l): 325411 también pertenece intencionalmente a Farmacéutica,
            # por decisión de la responsable. Cada industria se calcula por separado;
            # no se debe quitar ni deduplicar este traslape.
            {"codigo": "325411"},
            {"codigo": "325520"},
            {"codigo": "325920"},
            {"codigo": "325993"},
            {"codigo": "325999"},
        ],
        # Sin campo "inpc" por ahora: la sección 8 del documento de exploración propone
        # "54 Detergentes y productos similares" (limpieza) o "59 Artículos para el cuidado
        # personal" (cosméticos); la decisión (54, 59 o las dos) es de la tutora (P-21).
        # series_mensuales.py avisa que falta.
    },
    "restaurantes": {
        "nombre_editorial": "los servicios de preparación de alimentos y bebidas",
        "planeacion": {"id": 13, "tipo": "individual"},
        "codigos": [
            {"codigo": "722", "rol": "rector"},
            {"codigo": "7223", "rol": "desglose"},
            {"codigo": "7224", "rol": "desglose"},
            {"codigo": "7225", "rol": "desglose"},
        ],
        "inpc": {"nombre": "74 Restaurantes, bares y similares", "tipo": "agrupación"},
    },
    "textil_y_confeccion": {
        "nombre_editorial": "la industria textil y de la confección",
        "planeacion": {"id": 5, "tipo": "suma"},
        "codigos": [
            {"codigo": "313"},
            {"codigo": "314"},
            {"codigo": "315"},
        ],
        # Sin campo "inpc" por ahora: la sección 8 del documento de exploración propone las
        # agrupaciones 29 a 37 de ropa (genéricos 110 a 129), pero todavía no se tienen sus
        # nombres exactos del INEGI; series_mensuales.py avisa que falta.
    },
    "mensajeria": {
        "nombre_editorial": "los servicios de mensajería y paquetería",
        "planeacion": {"id": 15, "tipo": "individual"},
        "codigos": [
            {"codigo": "492", "rol": "rector"},
            {"codigo": "4921", "rol": "desglose"},
            {"codigo": "4922", "rol": "desglose"},
        ],
        # DECISIÓN DEL 30 OCT: el consumidor no compra lo que la industria produce; página 92
        # con el INPC general y nota.
        "inpc": None,
    },
    "autotransporte_de_carga": {
        "nombre_editorial": "el autotransporte de carga",
        "planeacion": {"id": 16, "tipo": "individual"},
        # Planeación de las 17 (hoja CatalogoPython): el subsector 484 es el total y las
        # ramas 4841 (general) y 4842 (especializado) son su desglose. Con 484 la industria
        # tiene serie en el PIB trimestral, que en los servicios llega a subsector (9.49).
        "codigos": [
            {"codigo": "484", "rol": "rector"},
            {"codigo": "4841", "rol": "desglose"},
            {"codigo": "4842", "rol": "desglose"},
        ],
        # DECISIÓN DEL 30 OCT: el consumidor no compra lo que la industria produce; página 92
        # con el INPC general y nota. Sección 8 del documento de exploración: en el árbol del
        # INPC solo hay transporte de pasajeros (61, 62).
        "inpc": None,
    },
    "tequila": {
        "nombre_editorial": None,
        # La Planeación (n.º 14) trata Tequila y Mezcal como UNA industria, con la clase 312142
        # (SCIAN 2018); aquí son dos entradas con el mismo id mientras se decide 9.63.
        "planeacion": {"id": 14, "tipo": "individual"},
        "codigos": [
            {"codigo": "312144"},
        ],
        "codigo_mip": "312142",
        "inpc": {"nombre": "105 Tequila", "tipo": "genérico"},
    },
    "mezcal": {
        "nombre_editorial": None,
        # La Planeación (n.º 14) trata Tequila y Mezcal como UNA industria, con la clase 312142
        # (SCIAN 2018); aquí son dos entradas con el mismo id mientras se decide 9.63.
        "planeacion": {"id": 14, "tipo": "individual"},
        "codigos": [
            {"codigo": "312145"},
        ],
        "codigo_mip": "312142",
        # DECISIÓN DEL 30 OCT: el consumidor no compra lo que la industria produce; página 92
        # con el INPC general y nota. Sección 8 del documento de exploración: sin genérico
        # propio, "probablemente dentro de 106 Otros licores (no verificado)" (P-21).
        "inpc": None,
    },
}

ALIASES = {
    "textilconfecc": "textil_y_confeccion",
    "chocolate": "chocolate_y_confiteria",
    # 9.53 (10 nov 2026): la pestaña de la base de 6 industrias se llama `Juguete`.
    "juguete": "juguetes",
}


def clave(nombre):
    """Clave del catálogo para un nombre de industria tal como llega (pestaña de la base,
    carpeta de resultados/, nombre de archivo): sin acentos, en minúsculas y con "_" en
    lugar de todo lo que no sea letra o número ("Lavanderías" → "lavanderias").

    Es la misma regla que motores/mip_por_industria.py, safe_name, con la que la etapa 1
    ya reconoce a la industria. Por qué (24 nov 2026): ejecutar_series.py buscaba la
    carpeta `Lavanderías` con su acento y el catálogo no la reconocía, así que la industria
    se quedaba sin series. Se resuelve por rasgo, para cualquier nombre con acento, y no con
    una condición por industria. Además, una misma letra acentuada puede venir compuesta
    (NFC, una sola letra «í») o descompuesta (NFD, «i» más la marca del acento), según el
    sistema que haya creado el nombre: se descompone y se quitan las marcas, así las dos
    formas dan la misma clave."""
    sin_marcas = "".join(ch for ch in unicodedata.normalize("NFD", "" if nombre is None else str(nombre))
                         if not unicodedata.combining(ch))
    return re.sub(r"[^a-z0-9]+", "_", sin_marcas.casefold()).strip("_")


def obtener(nombre):
    """Devuelve los metadatos de una industria a partir de su clave, de uno de sus aliases o
    de su nombre con acentos, mayúsculas o espacios (se normaliza con clave() antes de
    buscar). None si la industria no está en el catálogo."""
    k = clave(nombre)
    return CATALOGO.get(ALIASES.get(k, k))
