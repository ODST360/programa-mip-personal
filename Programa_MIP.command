#!/bin/bash
# Programa MIP: menú de doble clic para Mac.
# Solo abre los programas de siempre en esta carpeta; no calcula nada por su cuenta.
cd "$(dirname "$0")" || exit 1
if ! command -v python3 >/dev/null 2>&1; then
  echo "No se encontró Python 3. Instálalo desde https://www.python.org/downloads/ y vuelve a intentar."
  read -n 1 -s -r -p "Presiona una tecla para cerrar esta ventana..."
  exit 1
fi

pausa() { echo; read -n 1 -s -r -p "Presiona una tecla para volver al menú..."; echo; }

while true; do
  echo
  echo "==========================================="
  echo "  Programa MIP · reportes por industria"
  echo "==========================================="
  echo "  1   Paso 1: Excel (matriz y Censos)"
  echo "  1b  Paso 1b: Series del INEGI"
  echo "  2   Paso 2: Word"
  echo "  3   Todo en orden (1, 1b y 2)"
  echo "  0   Salir"
  echo
  read -r -p "Escribe una opción y presiona Enter: " op
  case "$op" in
    1)  python3 ejecutar.py; pausa ;;
    1b|1B) python3 ejecutar_series.py; pausa ;;
    2)  python3 reporte_mip.py; pausa ;;
    3)
      echo; echo "--- Paso 1: Excel ---"
      if ! python3 ejecutar.py; then echo "El paso 1 terminó con error; no se siguen los demás."; pausa; continue; fi
      echo; echo "--- Paso 1b: Series del INEGI ---"
      if ! python3 ejecutar_series.py; then echo "El paso 1b terminó con error; no se sigue con el Word."; pausa; continue; fi
      echo; echo "--- Paso 2: Word ---"
      python3 reporte_mip.py
      pausa ;;
    0)  exit 0 ;;
    *)  echo "Opción no válida: escribe 1, 1b, 2, 3 o 0." ;;
  esac
done
