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
set "VENV_LOCAL_PATH=%LOCALAPPDATA%\sr-backoffice-suite\.venv\Scripts\python.exe"
set "VENV_PROJ_PATH=%DIR_SUITE%\.venv\Scripts\python.exe"
set "PORTABLE_PATH=%DIR_PARENT%\000_Python_Portable\python.exe"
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

REM 3. Python del sistema (python en PATH o py -3)
python --version >nul 2>&1
if not errorlevel 1 (
    set "PYTHON_EXE=python"
    exit /b 0
)

py -3 --version >nul 2>&1
if not errorlevel 1 (
    for /f "delims=" %%P in ('py -3 -c "import sys; print(sys.executable)" 2^>nul') do set "PYTHON_EXE=%%P"
    if defined PYTHON_EXE exit /b 0
)

REM 4. Python Portable junto al directorio raiz de la suite
if exist "%PORTABLE_PATH%" (
    set "PYTHON_EXE=%PORTABLE_PATH%"
    exit /b 0
)

echo.
echo [ERROR CRITICO] No se encontro un entorno Python valido.
echo Rutas verificadas:
echo   1. "%VENV_LOCAL_PATH%"
echo   2. "%VENV_PROJ_PATH%"
echo   3. Python del sistema (python / py -3)
echo   4. "%PORTABLE_PATH%"
echo.
echo Ejecute Instalar_Entorno.bat para crear el entorno aislado.
pause
exit /b 1
