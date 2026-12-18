@echo off
setlocal
title SR BackOffice Suite

set "DIR_SUITE=%~dp0"
if "%DIR_SUITE:~-1%"=="\" set "DIR_SUITE=%DIR_SUITE:~0,-1%"

REM Evitar CWD en C:\Windows al ejecutar desde ruta UNC (colision C:\Windows\System vs pythonnet)
set "DID_PUSHD=0"
pushd "%DIR_SUITE%" >nul 2>&1
if not errorlevel 1 (
    set "DID_PUSHD=1"
) else (
    cd /d "%TEMP%" >nul 2>&1
)

call "%DIR_SUITE%\app\scripts\_init_env.bat"
if errorlevel 1 (
    echo.
    echo [INFO] Entorno virtual no encontrado. Iniciando instalacion automatica...
    call "%DIR_SUITE%\Instalar_Entorno.bat" --no-pause
    if errorlevel 1 (
        echo.
        echo [ERROR] No se pudo completar la instalacion automatica del entorno.
        pause
        exit /b 1
    )
    call "%DIR_SUITE%\app\scripts\_init_env.bat"
    if errorlevel 1 (
        echo.
        echo [ERROR] No se pudo inicializar el entorno virtual tras la instalacion.
        pause
        exit /b 1
    )
)

echo.
echo ====================================================
echo   SR BACKOFFICE SUITE
echo ====================================================
echo.
echo [INFO] Verificando estructura de datos y rutas...
"%PYTHON_EXE%" -m sr_backoffice sync --asegurar
if errorlevel 1 (
    echo [ERROR] Fallo la verificacion de estructura de datos.
    pause
    exit /b 1
)

echo [INFO] Iniciando interfaz grafica...
"%PYTHON_EXE%" -m sr_backoffice gui
set "APP_RC=%errorlevel%"
if "%DID_PUSHD%"=="1" popd >nul 2>&1
if not "%APP_RC%"=="0" (
    echo.
    echo [AVISO] La aplicacion finalizo con observaciones.
    pause
)
