# -*- coding: utf-8 -*-
"""
word/textos_industria.py — frases propias de cada industria (EQUIPO WORD)
=========================================================================
Regla de la tutora (24 nov 2026): «no dejen que la IA invente los textos». El capítulo de
cadenas de valor copia palabra por palabra las oraciones de su maqueta de la sección de la
matriz (la que envió el 24 nov 2026, con el ejemplo de la cerveza); el programa solo pone el
nombre de la industria, las cifras y las actividades que lee del Excel MIP.

Su maqueta trae, además, frases que solo valen para su industria (por ejemplo, «canales de
venta de botella cerrada»). Esas frases NO se generan: se guardan aquí, copiadas tal cual de
lo que escribe la tutora, y el Word las inserta solo en la industria a la que pertenecen. Si
una industria no trae una frase, la oración se omite; nunca se redacta otra en su lugar, ni
por una persona del equipo ni por una IA. Lo que falta se le pide a la tutora
(`documentos/Preguntas_tutora_2026-11-24.md`, sección D).

Llave: el nombre editorial de la industria, tal como lo escribe la etapa 1 en la hoja
Validacion desde el catálogo (`motores/catalogo_industrias.py`). Es un dato declarado por
industria, como el catálogo, no una condición en el código (reglas por rasgo, 3 nov 2026).

Campos:
    producto              lo que se produce, para «insumos requeridos para la producción de …»
    destino_intermedia    oración que cierra el párrafo de destino de la producción
    consumo_hogares       cierre de la definición del consumo privado (se usa cuando se
                          resuelva la pregunta D-3: el Excel junta consumo privado y de gobierno)
    clientes_intermedia   oración del párrafo de clientes estratégicos
    acordada_entre        con quién se acordó la delimitación (p. 2), copiado de la maqueta
                          de cada industria entre «se acordó entre» y «con base en el
                          Sistema…»: «el INEGI y la Cámara Nacional de la Industria del
                          calzado (CANAICAL)» (pendiente P-16 del prompt 03)
    introduccion          primer párrafo de la Introducción (p. 1), copiado de la maqueta de
                          cada industria: «La industria del calzado abarca un conjunto de
                          actividades…» (15 dic 2026)

Si una industria no trae su entrada, el Word nunca falla: sale lo automático (si lo hay) y, si
no lo hay, un [PENDIENTE] con el motivo (el organismo). Cómo dar de alta una
industria nueva: documentos/Como_agregar_una_industria_nueva.md.
"""

# Origen: maqueta de la tutora del 24 nov 2026 (sección de la matriz, industria de la
# cerveza), páginas «Proveedores estratégicos», «Encadenamientos hacia adelante», «Componentes
# de la demanda final» y «Clientes estratégicos de la demanda intermedia». Copiado sin cambios.
TEXTOS_PROPIOS = {
    "la industria de la cerveza": {
        "producto": "cerveza",
        "destino_intermedia": ("En este último caso, la cerveza se utiliza en actividades como "
                               "el de bares y restaurantes, donde forma parte del proceso "
                               "productivo, como se detallará más adelante."),
        "consumo_hogares": ("y para el caso de la cerveza, este consumo corresponde a la compra "
                            "de cerveza a través de los canales de venta de botella cerrada, "
                            "como tiendas de abarrotes y de conveniencia"),
        "clientes_intermedia": ("Este porcentaje corresponde principalmente al consumo de "
                                "cerveza en servicios como bares y restaurantes, donde se "
                                "incorpora como parte de la oferta al consumidor."),
    },
}

# Origen de «acordada_entre»: párrafo de la Delimitación de las maquetas REVISADAS que la
# tutora entregó el 9 dic 2026 (prompts/referencias/maquetas_2026-12-09/revisados/), copiado
# sin cambios, también las mayúsculas y minúsculas de cada maqueta. Las de Hule y Juguete
# (sin_revisar/) no se usan: Hule nombra a la CANAICAL, que es la cámara del calzado, y
# Juguete a la Cámara Nacional de la Industria Hulera; se preguntó a la tutora.
ACORDADA_ENTRE = {
    "la industria automotriz":           # MaquetaAutomotriz25.docx
        "el INEGI y la Asociación Mexicana de la Industria automotriz (AMIA)",
    "la industria del calzado":          # MaquetaCalzado26_B.docx
        "el INEGI y la Cámara Nacional de la Industria del calzado (CANAICAL)",
    "la industria del cemento":          # Maqueta_Cemento26.docx
        "el INEGI y la Cámara Nacional del Cemento (CANACEM)",
    "la industria de la cerveza":        # MaquetaCerveza25.docx
        "el INEGI y la Cámara Nacional de la Industria de la Cerveza y de la Malta (Cerveceros de México)",
    "la industria del chocolate y la confitería":         # MaquetaChocolate25.docx
        ("el INEGI y la Asociación Nacional de Fabricantes de Chocolates, Dulces y Similares, A.C. "
         "(ASCHOCO-CONFIMEX)"),
    "la industria de la construcción":   # MaquetaConstrucción25.docx
        "el INEGI y la Cámara Mexicana de la Industria de la Construcción (CMIC)",
    "la industria farmacéutica":         # MaquetaFarmaceutica26.docx
        "el INEGI y la Cámara Nacional de la Industria farmacéutica (CANIFARMA)",
    "la industria textil y de la confección":             # MaquetaTextil_y_Confecc26.docx
        ("el INEGI, la Cámara Nacional de la Industria textil (CANAINTEX) y la Cámara Nacional de "
         "la Industria del Vestido (CANAIVE)"),
}
for _nombre, _texto in ACORDADA_ENTRE.items():
    TEXTOS_PROPIOS.setdefault(_nombre, {})["acordada_entre"] = _texto

# Origen de «introduccion»: primer párrafo bajo «Introducción» de las maquetas REVISADAS del
# 9 dic 2026 (prompts/referencias/maquetas_2026-12-09/revisados/), copiado sin cambios, con sus
# mayúsculas y su puntuación (la de Cemento no trae punto final en la maqueta). En Automotriz se
# copia el párrafo que sigue a la nota «Industria automotriz Felipe este es nuevo texto», que es
# una indicación al equipo y no va. La maqueta de la cerveza no trae este párrafo (empieza con
# «Con el objetivo de fomentar…»): una industria de una sola unidad no lleva párrafo 1, por rasgo
# (word/inicio.py). Sin entrada aquí, el párrafo 1 es la lista de las clases de la industria, que
# es texto completo como en las maquetas, sin [PENDIENTE] (15 dic 2026).
INTRODUCCION = {
    "la industria automotriz":           # MaquetaAutomotriz25.docx
        ("La Industria automotriz abarca un conjunto de actividades económicas que van desde la "
         "producción de componentes y piezas hasta la fabricación de automóviles y camiones. Esta "
         "industria desempeña un papel fundamental en México, ya que genera un impacto positivo en la "
         "producción y el empleo dentro del sector automotriz, además en otras industrias con las que "
         "mantiene intercambios de insumos y productos."),
    "la industria del calzado":          # MaquetaCalzado26_B.docx
        ("La industria del calzado abarca un conjunto de actividades que incluyen la fabricación de "
         "calzado con corte de piel, cuero, plástico, tela, hule, y calzado de otro tipo de materiales."),
    "la industria del cemento":          # Maqueta_Cemento26.docx
        ("La industria del cemento abarca un conjunto de actividades que incluyen la fabricación de "
         "cemento, concreto, tubos, bloques y otros productos de cemento y concreto. También incluye la "
         "fabricación de productos preesforzados de concreto integrada con la instalación en el lugar "
         "de la construcción"),
    "la industria del chocolate y la confitería":         # MaquetaChocolate25.docx
        ("La industria del Chocolate y la Confitería incluye la elaboración de chocolate y productos de "
         "chocolate y la elaboración de dulces, chicles y productos de confitería que no sean de "
         "chocolate."),
    "la industria de la construcción":   # MaquetaConstrucción25.docx
        ("La Industria de la construcción incluye la Edificación, la Construcción de obras de "
         "ingeniería civil y los Trabajos especializados para la construcción."),
    "la industria farmacéutica":         # MaquetaFarmaceutica26.docx
        ("La Industria farmacéutica incluye a la fabricación de materias primas para la industria "
         "farmacéutica que produce farmoquímicos tales como alcaloides, antibióticos, hormonas y otros "
         "compuestos y principios activos a granel, preparaciones farmacéuticas, medicamentos "
         "farmacéuticos y botánicos, productos antisépticos de uso farmacéutico, sustancias para "
         "diagnóstico, complementos alimenticios, plasmas y otros derivados de la sangre, y productos "
         "médicos veterinarios."),
    "la industria textil y de la confección":             # MaquetaTextil_y_Confecc26.docx
        ("La Industria textil y de la confección incluye la fabricación de insumos textiles y acabado "
         "de textiles y la fabricación de productos textiles."),
}
for _nombre, _texto in INTRODUCCION.items():
    TEXTOS_PROPIOS.setdefault(_nombre, {})["introduccion"] = _texto


def texto_propio(nombre_editorial, campo):
    """La frase propia `campo` de la industria, tal como la escribió la tutora, o None si no
    la ha dado (entonces la oración se omite)."""
    if not nombre_editorial:
        return None
    return TEXTOS_PROPIOS.get(nombre_editorial.strip().lower(), {}).get(campo)
