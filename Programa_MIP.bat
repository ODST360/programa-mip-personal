@echo off
rem Programa MIP: menu de doble clic para Windows.
rem Solo abre los programas de siempre en esta carpeta; no calcula nada por su cuenta.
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

:menu
echo.
echo ===========================================
echo   Programa MIP - reportes por industria
echo ===========================================
echo   1   Paso 1: Excel (matriz y Censos)
echo   1b  Paso 1b: Series del INEGI
echo   2   Paso 2: Word
echo   3   Todo en orden (1, 1b y 2)
echo   0   Salir
echo.
set "OP="
set /p "OP=Escribe una opcion y presiona Enter: "
if /i "%OP%"=="1"  ( %PY% ejecutar.py & goto fin_paso )
if /i "%OP%"=="1b" ( %PY% ejecutar_series.py & goto fin_paso )
if /i "%OP%"=="2"  ( %PY% reporte_mip.py & goto fin_paso )
if /i "%OP%"=="3"  goto todo
if "%OP%"=="0" exit /b 0
echo Opcion no valida: escribe 1, 1b, 2, 3 o 0.
goto menu

:todo
echo.
echo --- Paso 1: Excel ---
%PY% ejecutar.py
if errorlevel 1 ( echo El paso 1 termino con error; no se siguen los demas. & goto fin_paso )
echo.
echo --- Paso 1b: Series del INEGI ---
%PY% ejecutar_series.py
if errorlevel 1 ( echo El paso 1b termino con error; no se sigue con el Word. & goto fin_paso )
echo.
echo --- Paso 2: Word ---
%PY% reporte_mip.py

:fin_paso
echo.
pause
goto menu
