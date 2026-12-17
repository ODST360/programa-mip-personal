#!/bin/bash
# Paso 1: indicadores de Censos y Excel MIP. Doble clic para correr ejecutar.py con el menú de siempre.
# No calcula nada por su cuenta: solo abre el programa en esta carpeta.
cd "$(dirname "$0")" || exit 1
if command -v python3 >/dev/null 2>&1; then
  python3 ejecutar.py
else
  echo "No se encontró Python 3. Instálalo desde https://www.python.org/downloads/ y vuelve a intentar."
fi
echo
read -n 1 -s -r -p "Presiona una tecla para cerrar esta ventana..."
echo
