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


def texto_propio(nombre_editorial, campo):
    """La frase propia `campo` de la industria, tal como la escribió la tutora, o None si no
    la ha dado (entonces la oración se omite)."""
    if not nombre_editorial:
        return None
    return TEXTOS_PROPIOS.get(nombre_editorial.strip().lower(), {}).get(campo)
