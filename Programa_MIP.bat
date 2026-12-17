@echo off
rem Programa MIP: doble clic para Windows. Abre el menu de menu.py en esta carpeta.
rem No calcula nada por su cuenta: el menu solo abre los programas de siempre.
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
%PY% menu.py
if errorlevel 1 pause
