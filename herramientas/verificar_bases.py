"""Verifica que las bases en datos/ sean exactamente las que mandó Lázaro.

Huella = primeros 12 caracteres hex del SHA-256 del archivo.
Uso:  python herramientas/verificar_bases.py datos/
Sale con código 1 si falta alguna base o hay archivos que no reconoce.
"""
import hashlib
import sys
from pathlib import Path

ESPERADAS = {
    "55b553fd4996": "VALORES",
    "22f5ee2dca0d": "VariablesCE Requeridas 02NOV25",
    "a3785951e097": "Parametros",
    "692d0186f842": "MIP18",
    "a56b7c3343e0": "Planeación",
    "ec117696da6a": "VariablesCE Grafica 2026-11-13",
}


def huella(ruta: Path) -> str:
    h = hashlib.sha256()
    with open(ruta, "rb") as f:
        for bloque in iter(lambda: f.read(1 << 20), b""):
            h.update(bloque)
    return h.hexdigest()[:12]


def main(carpeta: str) -> int:
    # Solo el primer nivel de datos/: no entra a subcarpetas (.venv, series, etc.)
    archivos = sorted(p for p in Path(carpeta).glob("*")
                      if p.is_file() and not p.name.startswith(("~$", ".")))
    encontradas = {}
    desconocidos = []
    for p in archivos:
        hu = huella(p)
        if hu in ESPERADAS:
            encontradas.setdefault(hu, []).append(p)
        else:
            desconocidos.append((p, hu))

    ok = True
    for hu, nombre in ESPERADAS.items():
        rutas = encontradas.get(hu)
        if rutas:
            extra = f"  (¡{len(rutas)} copias!)" if len(rutas) > 1 else ""
            print(f"OK     {nombre:<32} {hu}  {rutas[0]}{extra}")
        else:
            print(f"FALTA  {nombre:<32} {hu}")
            ok = False
    for p, hu in desconocidos:
        print(f"OTRO   {p}  {hu}  <- no es ninguna de las bases esperadas")
        ok = False
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main(sys.argv[1] if len(sys.argv) > 1 else "datos"))
