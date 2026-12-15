@echo off
setlocal EnableExtensions
title SR BackOffice Suite - Instalador de Entorno Aislado

set "NO_PAUSE=0"
if /i "%~1"=="--no-pause" set "NO_PAUSE=1"
if "%SR_NO_PAUSE%"=="1" set "NO_PAUSE=1"

set "DIR_SUITE=%~dp0"
if "%DIR_SUITE:~-1%"=="\" set "DIR_SUITE=%DIR_SUITE:~0,-1%"
set "DIR_APP=%DIR_SUITE%\app"
set "LOCAL_BASE=%LOCALAPPDATA%\sr-backoffice-suite"
set "VENV_LOCAL=%LOCAL_BASE%\.venv"
set "VENV_PROJ=%DIR_SUITE%\.venv"

echo.
echo ============================================================
echo   SR BACKOFFICE SUITE - INSTALADOR DE ENTORNO AISLADO
echo ============================================================
echo.

REM --- Seleccion automatica de destino: %LOCALAPPDATA% con fallback a %DIR_SUITE%\.venv ---
set "USE_LOCAL=0"
if not defined LOCALAPPDATA goto :SET_FALLBACK_DEST
if not exist "%LOCAL_BASE%" mkdir "%LOCAL_BASE%" >nul 2>&1
if not exist "%LOCAL_BASE%" goto :SET_FALLBACK_DEST
echo ok>"%LOCAL_BASE%\_write_test.tmp" 2>nul
if not exist "%LOCAL_BASE%\_write_test.tmp" goto :SET_FALLBACK_DEST
del /f /q "%LOCAL_BASE%\_write_test.tmp" >nul 2>&1
set "USE_LOCAL=1"

:SET_DEST
if "%USE_LOCAL%"=="1" goto :SET_LOCAL_DEST

:SET_FALLBACK_DEST
set "TARGET_VENV=%VENV_PROJ%"
set "UV_TOOLS_DIR=%DIR_SUITE%\.uv_tools"
echo [AVISO] No se pudo escribir en "%LOCAL_BASE%". Usando fallback en proyecto: "%TARGET_VENV%"
goto :AFTER_DEST

:SET_LOCAL_DEST
set "TARGET_VENV=%VENV_LOCAL%"
set "UV_TOOLS_DIR=%LOCAL_BASE%\tools"
echo [INFO] Destino principal en disco local: "%TARGET_VENV%"

:AFTER_DEST
set "UV_LOCAL_EXE=%UV_TOOLS_DIR%\uv.exe"
echo.

REM --- Deteccion o descarga automatica de uv portable sin admin (Camino A) ---
set "UV_EXE="
uv --version >nul 2>&1
if not errorlevel 1 set "UV_EXE=uv"
if not defined UV_EXE if exist "%UV_LOCAL_EXE%" set "UV_EXE=%UV_LOCAL_EXE%"
if defined UV_EXE goto :CAMINO_UV

echo [INFO] Descargando 'uv' portable sin permisos de administrador en "%UV_TOOLS_DIR%"...
if not exist "%UV_TOOLS_DIR%" mkdir "%UV_TOOLS_DIR%" >nul 2>&1
powershell -NoProfile -ExecutionPolicy Bypass -Command "$env:UV_INSTALL_DIR='%UV_TOOLS_DIR%'; $env:UV_NO_MODIFY_PATH='1'; irm https://astral.sh/uv/install.ps1 | iex"
if exist "%UV_LOCAL_EXE%" (
    set "UV_EXE=%UV_LOCAL_EXE%"
    echo [OK] 'uv' descargado correctamente en "%UV_LOCAL_EXE%".
    goto :CAMINO_UV
)
echo [AVISO] No se pudo descargar 'uv'. Se intentara usar Python del sistema - venv.
goto :CAMINO_VENV

:CAMINO_UV
echo.
echo [INFO] Creando entorno virtual con uv - Python 3.12 en "%TARGET_VENV%"...
"%UV_EXE%" venv --python 3.12 "%TARGET_VENV%"
if not errorlevel 1 goto :UV_PIP_INSTALL
if /i not "%TARGET_VENV%"=="%VENV_LOCAL%" (
    echo [ERROR] Fallo la creacion del entorno con uv.
    goto :FAIL
)
echo [AVISO] Fallo la creacion en "%VENV_LOCAL%". Reintentando fallback en "%VENV_PROJ%"...
set "TARGET_VENV=%VENV_PROJ%"
"%UV_EXE%" venv --python 3.12 "%VENV_PROJ%"
if errorlevel 1 (
    echo [ERROR] Fallo la creacion del entorno con uv.
    goto :FAIL
)

:UV_PIP_INSTALL
echo [INFO] Instalando dependencias del proyecto en modo editable...
"%UV_EXE%" pip install --python "%TARGET_VENV%\Scripts\python.exe" -e "%DIR_APP%"
if errorlevel 1 (
    echo [ERROR] Fallo la instalacion de dependencias con uv pip.
    goto :FAIL
)
goto :VERIFY

:CAMINO_VENV
echo.
echo [INFO] Usando metodo estandar venv + pip...
set "SYS_PYTHON="
python --version >nul 2>&1
if not errorlevel 1 set "SYS_PYTHON=python"
if defined SYS_PYTHON goto :VENV_CREATE

py -3 --version >nul 2>&1
if not errorlevel 1 (
    for /f "delims=" %%P in ('py -3 -c "import sys; print(sys.executable)" 2^>nul') do set "SYS_PYTHON=%%P"
)

if not defined SYS_PYTHON (
    echo.
    echo [ERROR CRITICO] No se pudo descargar 'uv' ni se encontro Python 3 en el sistema.
    echo Verifique su conexion a Internet o instale Python 3.11+ y reintente.
    goto :FAIL
)

:VENV_CREATE
echo [INFO] Creando entorno virtual con "%SYS_PYTHON%" -m venv en "%TARGET_VENV%"...
"%SYS_PYTHON%" -m venv "%TARGET_VENV%"
if not errorlevel 1 goto :VENV_PIP_INSTALL
if /i not "%TARGET_VENV%"=="%VENV_LOCAL%" (
    echo [ERROR] Fallo la creacion del entorno virtual con venv.
    goto :FAIL
)
echo [AVISO] Fallo la creacion en "%VENV_LOCAL%". Reintentando fallback en "%VENV_PROJ%"...
set "TARGET_VENV=%VENV_PROJ%"
"%SYS_PYTHON%" -m venv "%VENV_PROJ%"
if errorlevel 1 (
    echo [ERROR] Fallo la creacion del entorno virtual con venv.
    goto :FAIL
)

:VENV_PIP_INSTALL
echo [INFO] Instalando dependencias del proyecto en modo editable...
"%TARGET_VENV%\Scripts\python.exe" -m pip install --upgrade pip
"%TARGET_VENV%\Scripts\python.exe" -m pip install -e "%DIR_APP%"
if errorlevel 1 (
    echo [ERROR] Fallo la instalacion de dependencias con pip.
    goto :FAIL
)

:VERIFY
echo.
echo [INFO] Verificando instalacion sr_backoffice gui --check...
"%TARGET_VENV%\Scripts\python.exe" -m sr_backoffice gui --check
if errorlevel 1 (
    echo.
    echo [ERROR] La verificacion de la instalacion reporto errores.
    goto :FAIL
)

echo.
echo ============================================================
echo   INSTALACION COMPLETADA CORRECTAMENTE
echo   Entorno: %TARGET_VENV%
echo ============================================================
echo.
if not "%NO_PAUSE%"=="1" pause
exit /b 0

:FAIL
echo.
if not "%NO_PAUSE%"=="1" pause
exit /b 1
