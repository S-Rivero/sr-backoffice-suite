@echo off
REM ====================================================
REM   SR BackOffice Suite - Inicializacion de Entorno
REM ====================================================

set "DIR_SCRIPTS=%~dp0"
if "%DIR_SCRIPTS:~-1%"=="\" set "DIR_SCRIPTS=%DIR_SCRIPTS:~0,-1%"
for %%I in ("%DIR_SCRIPTS%\..") do set "DIR_APP=%%~fI"
for %%I in ("%DIR_APP%\..") do set "DIR_SUITE=%%~fI"
for %%I in ("%DIR_SUITE%\..") do set "DIR_PARENT=%%~fI"

set "DIR_SRC=%DIR_APP%\src"
set "PORTABLE_PATH=%DIR_PARENT%\000_Python_Portable\python.exe"
if defined PYTHONPATH (
    set "PYTHONPATH=%DIR_SRC%;%PYTHONPATH%"
) else (
    set "PYTHONPATH=%DIR_SRC%"
)

REM 1. Python del sistema
python --version >nul 2>&1
if not errorlevel 1 (
    set "PYTHON_EXE=python"
    exit /b 0
)

REM 2. Python Portable junto al directorio raiz de la suite
if exist "%PORTABLE_PATH%" (
    set "PYTHON_EXE=%PORTABLE_PATH%"
    exit /b 0
)

echo.
echo [ERROR CRITICO] No se encontro Python en el sistema ni en "%PORTABLE_PATH%".
pause
exit /b 1
