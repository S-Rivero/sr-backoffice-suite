@echo off
REM ====================================================
REM   SR BackOffice Suite - Inicializacion de Entorno
REM ====================================================

set "DIR_SCRIPTS=%~dp0"
if "%DIR_SCRIPTS:~-1%"=="\" set "DIR_SCRIPTS=%DIR_SCRIPTS:~0,-1%"
for %%I in ("%DIR_SCRIPTS%\..") do set "DIR_APP=%%~fI"
for %%I in ("%DIR_APP%\..") do set "DIR_SUITE=%%~fI"

set "DIR_SRC=%DIR_APP%\src"
set "VENV_LOCAL_PATH=%LOCALAPPDATA%\sr-backoffice-suite\.venv\Scripts\python.exe"
set "VENV_PROJ_PATH=%DIR_SUITE%\.venv\Scripts\python.exe"
set "PYTHON_EXE="

if defined PYTHONPATH (
    set "PYTHONPATH=%DIR_SRC%;%PYTHONPATH%"
) else (
    set "PYTHONPATH=%DIR_SRC%"
)

REM 1. Entorno virtual en disco local (%LOCALAPPDATA%\sr-backoffice-suite\.venv)
if exist "%VENV_LOCAL_PATH%" (
    set "PYTHON_EXE=%VENV_LOCAL_PATH%"
    exit /b 0
)

REM 2. Entorno virtual dentro de la carpeta del proyecto (%DIR_SUITE%\.venv)
if exist "%VENV_PROJ_PATH%" (
    set "PYTHON_EXE=%VENV_PROJ_PATH%"
    exit /b 0
)

echo [AVISO] No se encontro entorno virtual (.venv).
exit /b 1
