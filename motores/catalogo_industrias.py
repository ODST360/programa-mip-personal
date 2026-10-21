# -*- coding: utf-8 -*-
"""Catálogo versionado de metadatos por industria.

E8: concentra códigos SCIAN, código rector cuando está documentado,
nombre editorial y correspondencias aprobadas con la MIP 2018.

Este módulo solo declara metadatos. No modifica datos de entrada ni activa
el uso de códigos rectores o equivalencias en los cálculos.
"""

CATALOGO = {
    "automotriz": {
        "nombre_editorial": "la industria automotriz",
        "codigos": [
            {"codigo": "3361"},
            {"codigo": "3362"},
            {"codigo": "3363"},
        ],
    },
    "calzado": {
        "nombre_editorial": "la industria del calzado",
        "codigos": [
            {"codigo": "3162", "rol": "rector"},
            {"codigo": "316211", "rol": "desglose"},
            {"codigo": "316212", "rol": "desglose"},
            {"codigo": "316213", "rol": "desglose"},
            {"codigo": "316214", "rol": "desglose"},
            {"codigo": "316219", "rol": "desglose"},
        ],
    },
    "cemento": {
        "nombre_editorial": "la industria del cemento y productos de concreto",
        "codigos": [
            {"codigo": "3273", "rol": "rector"},
            {"codigo": "327310", "rol": "desglose"},
            {"codigo": "327320", "rol": "desglose"},
            {"codigo": "327330", "rol": "desglose"},
            {"codigo": "327391", "rol": "desglose"},
            {"codigo": "327399", "rol": "desglose"},
        ],
    },
    "cerveza": {
        "nombre_editorial": "la industria de la cerveza",
        "codigos": [
            {"codigo": "312120"},
        ],
    },
    "chocolate_y_confiteria": {
        "nombre_editorial": "la industria del chocolate y la confitería",
        "codigos": [
            {"codigo": "311350"},
            {"codigo": "311340"},
        ],
    },
    "construccion": {
        "nombre_editorial": "la industria de la construcción",
        "codigos": [
            {"codigo": "23", "rol": "rector"},
            {"codigo": "236", "rol": "desglose"},
            {"codigo": "237", "rol": "desglose"},
            {"codigo": "238", "rol": "desglose"},
        ],
    },
    "farmaceutica": {
        "nombre_editorial": "la industria farmacéutica",
        "codigos": [
            {"codigo": "3254", "rol": "rector"},
            {"codigo": "325411", "rol": "desglose"},
            {"codigo": "325412", "rol": "desglose"},
        ],
    },
    "hule": {
        "nombre_editorial": "la industria del hule",
        "codigos": [
            {"codigo": "3262", "rol": "rector"},
            {"codigo": "326211", "rol": "desglose"},
            {"codigo": "326212", "rol": "desglose"},
            {"codigo": "326220", "rol": "desglose"},
            {"codigo": "326290", "rol": "desglose"},
        ],
    },
    "juguetes": {
        "nombre_editorial": "la industria del juguete",
        "codigos": [
            {"codigo": "339930"},
            {"codigo": "336992"},
        ],
    },
    "lavanderias": {
        "nombre_editorial": "los servicios de lavandería y tintorería",
        "codigos": [
            {"codigo": "8122"},
        ],
    },
    "quimica": {
        "nombre_editorial": "la industria química",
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
    },
    "restaurantes": {
        "nombre_editorial": "los servicios de preparación de alimentos y bebidas",
        "codigos": [
            {"codigo": "722", "rol": "rector"},
            {"codigo": "7223", "rol": "desglose"},
            {"codigo": "7224", "rol": "desglose"},
            {"codigo": "7225", "rol": "desglose"},
        ],
    },
    "textil_y_confeccion": {
        "nombre_editorial": "la industria textil y de la confección",
        "codigos": [
            {"codigo": "313"},
            {"codigo": "314"},
            {"codigo": "315"},
        ],
    },
    "mensajeria": {
        "nombre_editorial": "los servicios de mensajería y paquetería",
        "codigos": [
            {"codigo": "492", "rol": "rector"},
            {"codigo": "4921", "rol": "desglose"},
            {"codigo": "4922", "rol": "desglose"},
        ],
    },
    "autotransporte_de_carga": {
        "nombre_editorial": "el autotransporte de carga general",
        "codigos": [
            {"codigo": "4841"},
        ],
    },
    "tequila": {
        "nombre_editorial": None,
        "codigos": [
            {"codigo": "312144"},
        ],
        "codigo_mip": "312142",
    },
    "mezcal": {
        "nombre_editorial": None,
        "codigos": [
            {"codigo": "312145"},
        ],
        "codigo_mip": "312142",
    },
}

ALIASES = {
    "textilconfecc": "textil_y_confeccion",
    "chocolate": "chocolate_y_confiteria",
}


def obtener(clave):
    """Devuelve los metadatos de una clave normalizada o de uno de sus aliases."""
    canonica = ALIASES.get(clave, clave)
    return CATALOGO.get(canonica)
