@echo off
setlocal EnableExtensions
title SR BackOffice Suite - Instalador de Entorno Aislado

set "DIR_SUITE=%~dp0"
if "%DIR_SUITE:~-1%"=="\" set "DIR_SUITE=%DIR_SUITE:~0,-1%"
set "DIR_APP=%DIR_SUITE%\app"
set "VENV_LOCAL=%LOCALAPPDATA%\sr-backoffice-suite\.venv"
set "VENV_PROJ=%DIR_SUITE%\.venv"
set "UV_TOOLS_DIR=%LOCALAPPDATA%\sr-backoffice-suite\tools"
set "UV_LOCAL_EXE=%UV_TOOLS_DIR%\uv.exe"

echo.
echo ============================================================
echo   SR BACKOFFICE SUITE - INSTALADOR DE ENTORNO AISLADO
echo ============================================================
echo.
echo Seleccione donde instalar el entorno virtual (.venv) sin permisos de admin:
echo.
echo   [1] En esta PC (disco local C:\):
echo       %VENV_LOCAL%
echo       (Recomendado si el repositorio esta en una unidad de red; mas rapido y sin colisiones entre PCs)
echo.
echo   [2] Dentro de la carpeta del proyecto:
echo       %VENV_PROJ%
echo       (Autocontenido si el repositorio vive en disco local)
echo.
set /p "OPCION=Ingrese opcion [1/2] (Enter = 1): "
if "%OPCION%"=="" set "OPCION=1"

if "%OPCION%"=="1" (
    set "TARGET_VENV=%VENV_LOCAL%"
) else if "%OPCION%"=="2" (
    set "TARGET_VENV=%VENV_PROJ%"
) else (
    echo.
    echo [ERROR] Opcion invalida: "%OPCION%". Debe ingresar 1 o 2.
    pause
    exit /b 1
)

echo.
echo [INFO] Destino seleccionado: "%TARGET_VENV%"
echo.

REM --- Deteccion de uv (Camino A) ---
set "UV_EXE="
uv --version >nul 2>&1
if not errorlevel 1 (
    set "UV_EXE=uv"
) else if exist "%UV_LOCAL_EXE%" (
    set "UV_EXE=%UV_LOCAL_EXE%"
)

if not defined UV_EXE (
    echo [INFO] No se detecto 'uv' en el sistema ni en "%UV_LOCAL_EXE%".
    echo [INFO] 'uv' permite instalar Python 3.12 y todas las dependencias sin permisos de admin.
    set /p "DL_UV=Desea descargar 'uv' portable ahora? [S/N] (Enter = S): "
    if "%DL_UV%"=="" set "DL_UV=S"
    if /i "%DL_UV%"=="S" (
        echo [INFO] Descargando 'uv' portable en "%UV_TOOLS_DIR%"...
        if not exist "%UV_TOOLS_DIR%" mkdir "%UV_TOOLS_DIR%"
        powershell -NoProfile -ExecutionPolicy Bypass -Command "$env:UV_INSTALL_DIR='%UV_TOOLS_DIR%'; $env:UV_NO_MODIFY_PATH='1'; irm https://astral.sh/uv/install.ps1 | iex"
        if exist "%UV_LOCAL_EXE%" (
            set "UV_EXE=%UV_LOCAL_EXE%"
            echo [OK] 'uv' descargado correctamente en "%UV_LOCAL_EXE%".
        ) else (
            echo [AVISO] No se pudo descargar 'uv'. Se intentara usar Python del sistema (venv).
        )
    )
)

REM --- Camino A: Creacion e instalacion con uv ---
if defined UV_EXE (
    echo.
    echo [INFO] Creando entorno virtual con uv (Python 3.12)...
    "%UV_EXE%" venv --python 3.12 "%TARGET_VENV%"
    if errorlevel 1 (
        echo [ERROR] Fallo la creacion del entorno con uv.
        pause
        exit /b 1
    )
    echo [INFO] Instalando dependencias del proyecto en modo editable...
    "%UV_EXE%" pip install --python "%TARGET_VENV%\Scripts\python.exe" -e "%DIR_APP%"
    if errorlevel 1 (
        echo [ERROR] Fallo la instalacion de dependencias con uv pip.
        pause
        exit /b 1
    )
    goto :VERIFY
)

REM --- Camino B: Fallback estandar con python -m venv / py -3 -m venv ---
echo.
echo [INFO] Usando metodo estandar (venv + pip)...
set "SYS_PYTHON="
python --version >nul 2>&1
if not errorlevel 1 (
    set "SYS_PYTHON=python"
) else (
    py -3 --version >nul 2>&1
    if not errorlevel 1 (
        for /f "delims=" %%P in ('py -3 -c "import sys; print(sys.executable)" 2^>nul') do set "SYS_PYTHON=%%P"
    )
)

if not defined SYS_PYTHON (
    echo.
    echo [ERROR CRITICO] No se encontro 'uv' ni Python 3 en el sistema.
    echo Vuelva a ejecutar Instalar_Entorno.bat y acepte descargar 'uv' portable, o instale Python 3.11+.
    pause
    exit /b 1
)

echo [INFO] Creando entorno virtual con "%SYS_PYTHON%" -m venv...
"%SYS_PYTHON%" -m venv "%TARGET_VENV%"
if errorlevel 1 (
    echo [ERROR] Fallo la creacion del entorno virtual con venv.
    pause
    exit /b 1
)

echo [INFO] Instalando dependencias del proyecto en modo editable...
"%TARGET_VENV%\Scripts\python.exe" -m pip install --upgrade pip
"%TARGET_VENV%\Scripts\python.exe" -m pip install -e "%DIR_APP%"
if errorlevel 1 (
    echo [ERROR] Fallo la instalacion de dependencias con pip.
    pause
    exit /b 1
)

:VERIFY
echo.
echo [INFO] Verificando instalacion (sr_backoffice gui --check)...
"%TARGET_VENV%\Scripts\python.exe" -m sr_backoffice gui --check
if errorlevel 1 (
    echo.
    echo [ERROR] La verificacion de la instalacion reporto errores.
    pause
    exit /b 1
)

echo.
echo ============================================================
echo   INSTALACION COMPLETADA CORRECTAMENTE
echo   Entorno: %TARGET_VENV%
echo   Ahora puede ejecutar Iniciar_App.bat
echo ============================================================
echo.
pause
exit /b 0
