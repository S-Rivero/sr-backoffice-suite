@echo off
setlocal
title SR BackOffice Suite

call "%~dp0app\scripts\_init_env.bat"
if errorlevel 1 exit /b 1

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
if errorlevel 1 (
    echo.
    echo [AVISO] La aplicacion finalizo con observaciones.
    pause
)
