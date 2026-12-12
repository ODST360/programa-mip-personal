# -*- coding: utf-8 -*-
"""Baja los Datos Abiertos de los Censos Económicos del INEGI (descarga pública).

Qué baja y de dónde
    El INEGI publica los Censos Económicos como «Conjunto de Datos Abiertos»: un ZIP por
    entidad federativa (y uno nacional) para cada censo, con las cifras por sector, subsector,
    rama, subrama y clase de actividad del SCIAN 2023. Los censos 2019, 2014, 2009 y 2004
    vienen homologados al SCIAN 2023, para que se puedan comparar con el de 2024.
    La dirección de descarga NO está en el código (regla del CLAUDE.md, como los IQY): se lee
    de `herramientas/datos_abiertos_ce.txt`, que trae también la página del INEGI donde se
    publican. Cada archivo es <base>/conjunto_de_datos_ce_<entidad>_<censo>_csv.zip.
    Este programa arma esas direcciones y baja los archivos uno por uno, igual que un clic
    en el navegador. No usa la API del INEGI, no pide registro ni token y no instala nada.

Para qué sirven (maqueta de Calzado de la tutora)
    - Censo 2024, las 32 entidades y el nacional: «La industria en los estados»
      (producción bruta y personal ocupado por entidad, pp. 8 a 19).
    - Censos 2004 a 2019, nacional: la evolución 2003-2023 de las unidades económicas
      (pp. 44 a 46) y de la participación de las mujeres (pp. 78 a 81).
    Eso es lo que baja por omisión (37 archivos, unos 100 MB). Con --todo baja además las
    32 entidades de los censos 2004 a 2019 (165 archivos en total).

Dónde los deja
    En la carpeta que se le indique, con una subcarpeta por censo (2024/, 2019/, ...), y un
    registro `registro_descargas.csv` con la dirección, la fecha de descarga, el tamaño y la
    huella SHA-256 de cada archivo, para rastrear de qué descarga sale cada cifra.
    La carpeta va FUERA del repositorio (acuerdo A-2 del diseño): el programa rechaza cualquier
    carpeta dentro de él, y con eso nunca escribe en datos/ (CLAUDE.md). El candado está en
    bajar(), así que vale también si se llama sin pasar por el menú.

Comprobaciones
    - Un archivo que ya está y es un ZIP válido no se vuelve a bajar.
    - Cada descarga se guarda primero como .part y solo se da por buena si es un ZIP que
      trae su tabla de datos (conjunto_de_datos/tr_ce_<entidad>_<censo>.csv). Si el INEGI
      responde con una página de error, se avisa y no queda ningún archivo a medias.
    - Válido quiere decir: trae su tabla y todos sus archivos pasan la prueba CRC del ZIP
      (una descarga cortada o un archivo dañado no pasa).
    - Si un archivo que ya estaba no tiene la huella SHA-256 del registro (alguien lo sustituyó
      a mano), se avisa y el registro pasa a describir el archivo actual.
    - Sin internet se detiene en cuanto fallan seguidos los primeros intentos de conexión, con
      el mensaje «Sin conexión con el INEGI: revisa internet y vuelve a correr», en lugar de
      intentar los 37 archivos tres veces cada uno. Lo ya bajado se conserva.
    - Termina con código 1 si algún archivo no se pudo bajar.

Uso, desde la raíz del proyecto:
    python herramientas/bajar_datos_abiertos_ce.py                    (pregunta la carpeta)
    python herramientas/bajar_datos_abiertos_ce.py --destino CARPETA
    python herramientas/bajar_datos_abiertos_ce.py --destino CARPETA --todo
"""
import argparse
import csv
import hashlib
import socket
import sys
import time
import urllib.error
import urllib.request
import zipfile
from datetime import datetime
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ))
import consola as con  # noqa: E402  (compartido: solo presenta mensajes)

INSTRUCCIONES = Path(__file__).resolve().with_name("datos_abiertos_ce.txt")

# Claves de entidad tal como las usa el INEGI en los nombres de archivo (orden de la clave
# INEGI de entidad, 01 a 32), más el archivo nacional.
ENTIDADES = [
    ("nac", "Nacional"), ("ags", "Aguascalientes"), ("bc", "Baja California"),
    ("bcs", "Baja California Sur"), ("camp", "Campeche"), ("coah", "Coahuila de Zaragoza"),
    ("col", "Colima"), ("chis", "Chiapas"), ("chih", "Chihuahua"), ("cdmx", "Ciudad de México"),
    ("dgo", "Durango"), ("gto", "Guanajuato"), ("gro", "Guerrero"), ("hgo", "Hidalgo"),
    ("jal", "Jalisco"), ("mex", "México"), ("mich", "Michoacán de Ocampo"), ("mor", "Morelos"),
    ("nay", "Nayarit"), ("nl", "Nuevo León"), ("oax", "Oaxaca"), ("pue", "Puebla"),
    ("qro", "Querétaro"), ("qroo", "Quintana Roo"), ("slp", "San Luis Potosí"),
    ("sin", "Sinaloa"), ("son", "Sonora"), ("tab", "Tabasco"), ("tamps", "Tamaulipas"),
    ("tlax", "Tlaxcala"), ("ver", "Veracruz de Ignacio de la Llave"), ("yuc", "Yucatán"),
    ("zac", "Zacatecas"),
]
CENSO_ACTUAL = "2024"
CENSOS_HISTORICOS = ["2019", "2014", "2009", "2004"]
REGISTRO = "registro_descargas.csv"
COLUMNAS_REGISTRO = ["archivo", "censo", "entidad", "url", "fecha_descarga", "bytes", "sha256"]
INTENTOS = 3
ESPERA_ENTRE_INTENTOS = 5     # segundos
TIEMPO_LIMITE = 120           # segundos por archivo


class ErrorInstrucciones(Exception):
    """Falta el archivo de instrucciones o no trae la dirección de descarga."""


class SinConexion(Exception):
    """No hay conexión con el INEGI: se detiene la descarga en lugar de seguir intentando."""

    def __init__(self, bajados, ya_estaban):
        super().__init__("Sin conexión con el INEGI: revisa internet y vuelve a correr.")
        self.bajados, self.ya_estaban = bajados, ya_estaban


# Fallas de conexión (no hay red, el nombre del servidor no se resuelve, se agotó el tiempo).
# Un error HTTP (urllib.error.HTTPError, subclase de URLError) NO es falta de red: el INEGI sí
# contestó, y se trata aparte. En Python 3.8 y 3.9 socket.timeout no es TimeoutError.
FALLAS_DE_RED = (urllib.error.URLError, ConnectionError, TimeoutError, socket.timeout)


def leer_direccion(ruta=INSTRUCCIONES):
    """Dirección base de descarga, leída de la línea «base = ...» del archivo de instrucciones."""
    ruta = Path(ruta)
    if not ruta.exists():
        raise ErrorInstrucciones(f"No encuentro el archivo de instrucciones {ruta}. Trae la "
                                 "dirección de descarga del INEGI; recupéralo del repositorio.")
    for linea in ruta.read_text(encoding="utf-8").splitlines():
        linea = linea.strip()
        if linea.startswith("#") or "=" not in linea:
            continue
        clave, valor = (x.strip() for x in linea.split("=", 1))
        if clave.lower() == "base" and valor:
            return valor.rstrip("/")
    raise ErrorInstrucciones(f"El archivo {ruta} no trae la línea «base = <dirección>».")


def nombre_archivo(clave, censo):
    return f"conjunto_de_datos_ce_{clave}_{censo}_csv.zip"


def lista_archivos(todo=False, base=None):
    """Archivos por bajar: (clave, entidad, censo, nombre, url). Por omisión, el censo 2024
    completo y el nacional de los históricos; con todo=True, también las entidades de los
    históricos. `base` es la dirección de descarga; si no se da, se lee de las instrucciones."""
    base = base or leer_direccion()
    salida = []
    for censo in [CENSO_ACTUAL] + CENSOS_HISTORICOS:
        for clave, entidad in ENTIDADES:
            if censo != CENSO_ACTUAL and clave != "nac" and not todo:
                continue
            nombre = nombre_archivo(clave, censo)
            salida.append((clave, entidad, censo, nombre, f"{base}/{nombre}"))
    return salida


class ErrorDestino(Exception):
    """La carpeta de destino está dentro del repositorio (y por tanto también si es datos/)."""


def zip_valido(ruta, clave, censo):
    """True si `ruta` es un ZIP íntegro que trae la tabla de datos que le corresponde: el nombre
    de la tabla está y todos sus archivos pasan la prueba CRC del propio ZIP (`testzip`), así
    que una descarga cortada o un archivo dañado no pasa aunque el índice del ZIP se lea."""
    esperado = f"conjunto_de_datos/tr_ce_{clave}_{censo}.csv"
    try:
        with zipfile.ZipFile(ruta) as z:
            return esperado in z.namelist() and z.testzip() is None
    except (zipfile.BadZipFile, OSError, EOFError, ValueError):
        return False


def huella(ruta):
    h = hashlib.sha256()
    with open(ruta, "rb") as f:
        for bloque in iter(lambda: f.read(1 << 20), b""):
            h.update(bloque)
    return h.hexdigest()


def descargar_url(url, ruta):
    """Baja `url` a `ruta`, como lo haría el navegador. Lanza OSError si falla."""
    pedido = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    with urllib.request.urlopen(pedido, timeout=TIEMPO_LIMITE) as resp, open(ruta, "wb") as f:
        while True:
            bloque = resp.read(1 << 20)
            if not bloque:
                break
            f.write(bloque)


def dentro_de(ruta, carpeta):
    """True si `ruta` queda dentro de `carpeta`, ya resueltos los enlaces y `..`. En Windows,
    dos unidades distintas (C: y D:) nunca están una dentro de la otra: relative_to lanza
    ValueError y la respuesta es False, que es lo correcto."""
    try:
        Path(ruta).resolve().relative_to(Path(carpeta).resolve())
        return True
    except ValueError:
        return False


def revisar_destino(destino):
    """Lanza ErrorDestino si `destino` está dentro del repositorio. Así los ZIP quedan fuera
    del repo (acuerdo A-2 del diseño: no se versionan ni viajan en el paquete) y nunca se
    escribe en datos/ (CLAUDE.md), aunque se llame a bajar() sin pasar por main()."""
    if dentro_de(destino, RAIZ):
        motivo = ("es datos/, donde ningún programa escribe (CLAUDE.md)"
                  if dentro_de(destino, RAIZ / "datos") else "está dentro del repositorio")
        raise ErrorDestino(f"La carpeta {destino} {motivo}. Los ZIP van fuera del repositorio, "
                           f"por ejemplo en {Path.home() / 'Datos_INEGI' / 'CE_datos_abiertos'}.")


def leer_registro(destino):
    ruta = destino / REGISTRO
    if not ruta.exists():
        return {}
    with open(ruta, encoding="utf-8", newline="") as f:
        return {fila["archivo"]: fila for fila in csv.DictReader(f)}


def escribir_registro(destino, filas):
    with open(destino / REGISTRO, "w", encoding="utf-8", newline="") as f:
        w = csv.DictWriter(f, fieldnames=COLUMNAS_REGISTRO)
        w.writeheader()
        for nombre in sorted(filas):
            w.writerow(filas[nombre])


def bajar(destino, archivos, descargar=None, espera=None):
    """Baja `archivos` a `destino`. Devuelve (bajados, ya_estaban, fallas) y deja al día el
    registro. `descargar` se puede sustituir en las pruebas. Si fallan seguidos INTENTOS
    intentos por falta de conexión, guarda el registro de lo bajado y lanza SinConexion."""
    descargar = descargar or descargar_url
    espera = ESPERA_ENTRE_INTENTOS if espera is None else espera
    destino = Path(destino)
    revisar_destino(destino)
    registro = leer_registro(destino)
    bajados, ya_estaban, fallas = [], [], []
    sin_red_seguidas = 0
    total = len(archivos)
    for i, (clave, entidad, censo, nombre, url) in enumerate(archivos, 1):
        carpeta = destino / censo
        carpeta.mkdir(parents=True, exist_ok=True)
        ruta = carpeta / nombre
        etiqueta = f"{con.barra(i, total)}  {entidad}, censo {censo}"
        if ruta.exists() and zip_valido(ruta, clave, censo):
            ya_estaban.append(nombre)
            # La huella del registro debe ser la del archivo que está hoy en la carpeta: si
            # alguien lo sustituyó a mano, se avisa y el registro pasa a describir el actual
            # (con la fecha en que se notó), en lugar de quedarse con la del original.
            actual = huella(ruta)
            previa = registro.get(nombre, {}).get("sha256")
            if previa is None:
                fecha = "anterior, sin registro"
            elif previa != actual:
                fecha = f"sustituido a mano; visto el {datetime.now().strftime('%Y-%m-%d %H:%M')}"
                con.aviso(f"{nombre}: el archivo no es el que se bajó (su huella SHA-256 cambió). "
                          "El ZIP es válido y se conserva; el registro ahora describe el actual.")
            else:
                continue
            registro[nombre] = {"archivo": nombre, "censo": censo, "entidad": entidad,
                                "url": url, "fecha_descarga": fecha,
                                "bytes": ruta.stat().st_size, "sha256": actual}
            continue
        parcial = carpeta / (nombre + ".part")
        motivo = ""
        for intento in range(1, INTENTOS + 1):
            try:
                descargar(url, parcial)
                sin_red_seguidas = 0
                if zip_valido(parcial, clave, censo):
                    motivo = ""
                    break
                motivo = "el INEGI no devolvió un ZIP con la tabla de datos esperada"
            except urllib.error.HTTPError as e:
                sin_red_seguidas = 0
                motivo = f"el INEGI respondió con el error {e.code}"
            except FALLAS_DE_RED:
                sin_red_seguidas += 1
                motivo = "sin conexión con el INEGI"
                if sin_red_seguidas >= INTENTOS:
                    if parcial.exists():
                        parcial.unlink()
                    escribir_registro(destino, registro)
                    raise SinConexion(bajados, ya_estaban)
            except OSError:
                motivo = "no se pudo guardar el archivo en la carpeta de destino"
            if intento < INTENTOS:
                time.sleep(espera)
        if motivo:
            if parcial.exists():
                parcial.unlink()
            fallas.append((nombre, motivo))
            print(etiqueta)
            con.error(f"{nombre}: {motivo}.")
            continue
        parcial.replace(ruta)
        registro[nombre] = {"archivo": nombre, "censo": censo, "entidad": entidad, "url": url,
                            "fecha_descarga": datetime.now().strftime("%Y-%m-%d %H:%M"),
                            "bytes": ruta.stat().st_size, "sha256": huella(ruta)}
        bajados.append(nombre)
        print(etiqueta)
    escribir_registro(destino, registro)
    return bajados, ya_estaban, fallas


def main(argv=None):
    ap = argparse.ArgumentParser(
        description="Baja los Datos Abiertos de los Censos Económicos del INEGI.")
    ap.add_argument("--destino", help="carpeta donde se guardan (fuera del repositorio)")
    ap.add_argument("--todo", action="store_true",
                    help="también las 32 entidades de los censos 2004 a 2019 (165 archivos)")
    args = ap.parse_args(argv)

    con.portada("Datos Abiertos de los Censos Económicos (INEGI)")
    con.nota("Descarga pública, archivo por archivo; sin API, registro ni token.")
    por_omision = Path.home() / "Datos_INEGI" / "CE_datos_abiertos"
    destino = args.destino or con.pregunta(
        f"   ¿En qué carpeta los guardo? [Enter = {por_omision}]: ", str(por_omision))
    destino = Path(destino).expanduser()
    try:
        revisar_destino(destino)
    except ErrorDestino as e:
        con.error(str(e))
        return 1

    try:
        archivos = lista_archivos(args.todo)
    except ErrorInstrucciones as e:
        con.error(str(e))
        return 1
    con.paso(f"{len(archivos)} archivos: censo {CENSO_ACTUAL} (nacional y 32 entidades) y "
             + ("los censos 2004 a 2019 completos." if args.todo
                else "el nacional de los censos 2004 a 2019."))
    con.nota(f"Carpeta: {destino}")
    try:
        bajados, ya_estaban, fallas = bajar(destino, archivos)
    except SinConexion as e:
        print()
        con.error(str(e))
        con.nota(f"Bajados antes de perder la conexión: {len(e.bajados)}. Ya estaban: "
                 f"{len(e.ya_estaban)}. Al volver a correr solo intentará los que faltan.")
        return 1

    print()
    con.ok(f"Bajados ahora: {len(bajados)}.  Ya estaban: {len(ya_estaban)}.")
    con.nota(f"Registro con dirección, fecha y huella SHA-256: {destino / REGISTRO}")
    if fallas:
        con.caja_alerta("Archivos que no se pudieron bajar",
                        [f"{n}: {m}" for n, m in fallas]
                        + ["", "Vuelve a correr el programa: solo intentará los que faltan."])
        return 1
    con.ok("Todos los archivos están completos.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
