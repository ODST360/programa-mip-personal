@echo off
rem Paso 1: indicadores de Censos y Excel MIP. Doble clic para correr ejecutar.py con el menu de siempre.
rem No calcula nada por su cuenta: solo abre el programa en esta carpeta.
chcp 65001 >nul
cd /d "%~dp0"
set "PY="
where py >nul 2>nul
if not errorlevel 1 set "PY=py -3"
if not defined PY (
  where python >nul 2>nul
  if not errorlevel 1 set "PY=python"
)
if not defined PY (
  echo No se encontro Python. Instalalo desde https://www.python.org/downloads/ y vuelve a intentar.
  pause
  exit /b 1
)
%PY% ejecutar.py
echo.
pause
