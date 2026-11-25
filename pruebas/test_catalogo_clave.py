# -*- coding: utf-8 -*-
"""Pruebas de la clave normalizada del catálogo (motores/catalogo_industrias.py).

Por qué existen (24 nov 2026): ejecutar_series.py no reconocía la carpeta `Lavanderías`
por su acento y la industria se quedaba sin series. catalogo.clave() quita los acentos
en cualquiera de sus dos formas Unicode (NFC, la letra acentuada en un solo carácter, o
NFD, la letra más la marca del acento), y obtener() la aplica antes de buscar.

Solo lee el catálogo en memoria; no escribe archivos ni toca datos/.

Desde la raíz del proyecto:
    python -m unittest pruebas.test_catalogo_clave
"""
import sys
import unicodedata
import unittest
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ / "motores"))
import catalogo_industrias as catalogo  # noqa: E402


class PruebaClaveCatalogo(unittest.TestCase):
    def test_lavanderias_en_nfc_nfd_y_mayusculas(self):
        nfc = unicodedata.normalize("NFC", "Lavanderías")
        nfd = unicodedata.normalize("NFD", "Lavanderías")
        self.assertNotEqual(nfc, nfd)          # de verdad son dos cadenas distintas
        esperada = catalogo.CATALOGO["lavanderias"]
        for nombre in (nfc, nfd, "LAVANDERÍAS"):
            with self.subTest(nombre=ascii(nombre)):
                self.assertEqual(catalogo.clave(nombre), "lavanderias")
                self.assertIs(catalogo.obtener(nombre), esperada)

    def test_claves_ya_normalizadas_no_cambian(self):
        for k in catalogo.CATALOGO:
            with self.subTest(clave=k):
                self.assertEqual(catalogo.clave(k), k)
                self.assertIs(catalogo.obtener(k), catalogo.CATALOGO[k])

    def test_alias_siguen_funcionando(self):
        for alias, canonica in catalogo.ALIASES.items():
            with self.subTest(alias=alias):
                self.assertIs(catalogo.obtener(alias), catalogo.CATALOGO[canonica])
        # como llegan desde las pestañas y las carpetas
        for nombre, canonica in (("TextilConfecc", "textil_y_confeccion"),
                                 ("Chocolate", "chocolate_y_confiteria"),
                                 ("Juguete", "juguetes")):
            with self.subTest(nombre=nombre):
                self.assertIs(catalogo.obtener(nombre), catalogo.CATALOGO[canonica])

    def test_nombre_que_no_existe_devuelve_none(self):
        for nombre in ("Industria que no existe", "no_existe", "", None):
            with self.subTest(nombre=nombre):
                self.assertIsNone(catalogo.obtener(nombre))


if __name__ == "__main__":
    unittest.main()
