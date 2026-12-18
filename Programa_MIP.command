#!/bin/bash
# Programa MIP: doble clic para Mac. Abre el menú de menu.py en esta carpeta.
# No calcula nada por su cuenta: el menú solo abre los programas de siempre.
cd "$(dirname "$0")" || exit 1
if ! command -v python3 >/dev/null 2>&1; then
  echo "No se encontró Python 3. Instálalo desde https://www.python.org/downloads/ y vuelve a intentar."
  read -n 1 -s -r -p "Presiona una tecla para cerrar esta ventana..."
  exit 1
fi
python3 menu.py || read -n 1 -s -r -p "Presiona una tecla para cerrar esta ventana..."
