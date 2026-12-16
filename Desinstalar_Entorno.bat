@echo off
setlocal EnableExtensions
title SR BackOffice Suite - Desinstalador Incremental

set "DIR_SUITE=%~dp0"
if "%DIR_SUITE:~-1%"=="\" set "DIR_SUITE=%DIR_SUITE:~0,-1%"
for %%I in ("%DIR_SUITE%\..") do set "DIR_PARENT=%%~fI"
set "LOCAL_BASE=%LOCALAPPDATA%\sr-backoffice-suite"

echo.
echo ============================================================
echo   SR BACKOFFICE SUITE - DESINSTALADOR INCREMENTAL SEGURO
echo ============================================================
echo.
echo Seleccione el nivel de limpieza / desinstalacion:
echo.
echo   [1] Borrar entorno local (.venv, tools y user_prefs.json) en esta maquina
echo       Elimina: %LOCAL_BASE% (.venv, tools y user_prefs.json)
echo       Conserva: repositorio, app\config\*.local.json y datos operativos
echo.
echo   [2] Limpiar proyecto como recien clonado (incluye [1])
echo       Elimina: [1] + .venv/.uv_tools del proyecto, cache tecnica y __pycache__
echo       Conserva: datos operativos 01..07, .env, *.local.json y codigo fuente
echo.
echo   [3] Desinstalar completamente con backup .zip previo (incluye [1] + [2])
echo       Respalda datos operativos 01..07, .env y *.local.json fuera del repo,
echo       genera guia de reinstalacion y elimina la carpeta del proyecto
echo.
echo   [0] Cancelar y salir
echo.
set "OPCION="
set /p "OPCION=Ingrese opcion [0/1/2/3] (Enter = 0): "
if "%OPCION%"=="" goto :CANCEL
if "%OPCION%"=="0" goto :CANCEL
if "%OPCION%"=="1" goto :OPT1
if "%OPCION%"=="2" goto :OPT2
if "%OPCION%"=="3" goto :OPT3

echo.
echo [ERROR] Opcion invalida: "%OPCION%".
pause
exit /b 1

:OPT1
echo.
echo [ESCENARIO 1] Se eliminara unicamente:
echo   %LOCAL_BASE%
echo.
set "CONF1="
set /p "CONF1=Confirma continuar? [S/N] (Enter = N): "
if /i not "%CONF1%"=="S" goto :CANCEL
call :CLEAN_LOCAL
goto :DONE

:OPT2
echo.
echo [ESCENARIO 2] Se limpiara el entorno local y artefactos temporales del proyecto.
echo   Se CONSERVARAN intactos: datos\01..07, .env, app\config\*.local.json y codigo fuente.
echo.
set "CONF2="
set /p "CONF2=Confirma continuar? [S/N] (Enter = N): "
if /i not "%CONF2%"=="S" goto :CANCEL
call :CLEAN_LOCAL
call :CLEAN_PROJECT
goto :DONE

:OPT3
echo.
echo ============================================================
echo   ATENCION - DESINSTALACION COMPLETA CON BACKUP PREVIO
echo ============================================================
echo Se creara primero un archivo .zip fuera del repositorio con:
echo   - datos\01_* .. datos\07_*
echo   - .env
echo   - app\config\*.local.json
echo Luego se eliminaran el entorno local y toda la carpeta:
echo   %DIR_SUITE%
echo.
set "CONF3="
set /p "CONF3=Para confirmar, escriba exactamente ELIMINAR (o Enter para cancelar): "
if not "%CONF3%"=="ELIMINAR" goto :CANCEL

set "BACKUP_DIR=%DIR_PARENT%"
if exist "%USERPROFILE%\Desktop" set "BACKUP_DIR=%USERPROFILE%\Desktop"

set "TS="
for /f "delims=" %%T in ('powershell -NoProfile -Command "Get-Date -Format yyyyMMdd_HHmmss"') do set "TS=%%T"
if not defined TS set "TS=backup"

set "BACKUP_ZIP=%BACKUP_DIR%\SR_BackOffice_Backup_%TS%.zip"
set "GUIA_TXT=%BACKUP_DIR%\SR_BackOffice_Reinstalacion_%TS%.txt"

echo.
echo [INFO] Generando backup verificado en:
echo   %BACKUP_ZIP%

set "SR_BKP_SUITE=%DIR_SUITE%"
set "SR_BKP_ZIP=%BACKUP_ZIP%"
set "SR_BKP_TS=%TS%"

powershell -NoProfile -ExecutionPolicy Bypass -Command ^
  "$ErrorActionPreference = 'Stop';" ^
  "$suite = $env:SR_BKP_SUITE;" ^
  "$zip = $env:SR_BKP_ZIP;" ^
  "$stage = Join-Path $env:TEMP ('sr_backoffice_bkp_' + $env:SR_BKP_TS);" ^
  "if (Test-Path $stage) { Remove-Item -Recurse -Force $stage };" ^
  "New-Item -ItemType Directory -Path $stage | Out-Null;" ^
  "$count = 0;" ^
  "$datos = Join-Path $suite 'datos';" ^
  "if (Test-Path $datos) {" ^
  "  Get-ChildItem -Path $datos -Directory | Where-Object { $_.Name -match '^0[1-7]_' } | ForEach-Object {" ^
  "    $dest = Join-Path $stage (Join-Path 'datos' $_.Name);" ^
  "    New-Item -ItemType Directory -Path (Split-Path $dest -Parent) -Force | Out-Null;" ^
  "    Copy-Item -Path $_.FullName -Destination $dest -Recurse -Force;" ^
  "    $count++;" ^
  "  };" ^
  "};" ^
  "$envFile = Join-Path $suite '.env';" ^
  "if (Test-Path $envFile) { Copy-Item -Path $envFile -Destination (Join-Path $stage '.env') -Force; $count++; };" ^
  "$cfgDir = Join-Path $suite 'app\config';" ^
  "if (Test-Path $cfgDir) {" ^
  "  Get-ChildItem -Path $cfgDir -File -Filter '*.local.json' | ForEach-Object {" ^
  "    $destCfg = Join-Path $stage 'app\config';" ^
  "    New-Item -ItemType Directory -Path $destCfg -Force | Out-Null;" ^
  "    Copy-Item -Path $_.FullName -Destination (Join-Path $destCfg $_.Name) -Force;" ^
  "    $count++;" ^
  "  };" ^
  "};" ^
  "if ($count -eq 0) { 'Sin datos operativos ni archivos locales al momento del backup.' | Set-Content -Path (Join-Path $stage 'SIN_DATOS_LOCALES.txt') -Encoding UTF8 };" ^
  "Compress-Archive -Path (Join-Path $stage '*') -DestinationPath $zip -Force;" ^
  "Remove-Item -Recurse -Force $stage;"

if errorlevel 1 goto :BACKUP_FAIL
if not exist "%BACKUP_ZIP%" goto :BACKUP_FAIL

echo [OK] Backup verificado correctamente: "%BACKUP_ZIP%"

> "%GUIA_TXT%" (
    echo ============================================================
    echo   SR BACKOFFICE SUITE - GUIA DE REINSTALACION
    echo ============================================================
    echo.
    echo Backup generado: %BACKUP_ZIP%
    echo.
    echo Pasos para reinstalar y restaurar tus datos:
    echo   1. Clonar el repositorio:
    echo      git clone https://github.com/S-Rivero/sr-backoffice-suite.git
    echo.
    echo   2. Descomprimir el archivo .zip de backup sobre la raiz clonada:
    echo      - Restaura datos/, .env y app/config/*.local.json
    echo.
    echo   3. Ejecutar Iniciar_App.bat para auto-instalar .venv e iniciar la app
    echo      o ejecutar Instalar_Entorno.bat directamente.
    echo.
)

echo.
type "%GUIA_TXT%"
echo [INFO] Guia guardada en: "%GUIA_TXT%"
echo.

call :CLEAN_LOCAL
call :CLEAN_PROJECT

echo [INFO] Programando eliminacion final de "%DIR_SUITE%" en segundo plano...
cd /d "%TEMP%"
start "" /b cmd /c "ping -n 3 127.0.0.1 >nul & rmdir /s /q "%DIR_SUITE%""
exit /b 0

:BACKUP_FAIL
echo.
echo [ERROR CRITICO] No se pudo crear o verificar el backup .zip.
echo Abortando desinstalacion completa: NO se elimino ningun archivo del proyecto.
pause
exit /b 1

:CLEAN_LOCAL
echo.
echo [INFO] Limpiando entorno local en "%LOCAL_BASE%"...
if not exist "%LOCAL_BASE%" goto :CLEAN_LOCAL_NONE
rmdir /s /q "%LOCAL_BASE%"
echo [OK] Eliminado "%LOCAL_BASE%".
exit /b 0

:CLEAN_LOCAL_NONE
echo [INFO] No existia "%LOCAL_BASE%".
exit /b 0

:CLEAN_PROJECT
echo.
echo [INFO] Limpiando artefactos temporales del proyecto...
if exist "%DIR_SUITE%\.venv" rmdir /s /q "%DIR_SUITE%\.venv"
if exist "%DIR_SUITE%\.uv_tools" rmdir /s /q "%DIR_SUITE%\.uv_tools"
if exist "%DIR_SUITE%\datos\99_Sistema_No_Tocar\_cache" rmdir /s /q "%DIR_SUITE%\datos\99_Sistema_No_Tocar\_cache"
if exist "%DIR_SUITE%\.pytest_cache" rmdir /s /q "%DIR_SUITE%\.pytest_cache"
if exist "%DIR_SUITE%\app\.pytest_cache" rmdir /s /q "%DIR_SUITE%\app\.pytest_cache"
if exist "%DIR_SUITE%\build" rmdir /s /q "%DIR_SUITE%\build"
if exist "%DIR_SUITE%\dist" rmdir /s /q "%DIR_SUITE%\dist"
if exist "%DIR_SUITE%\app\build" rmdir /s /q "%DIR_SUITE%\app\build"
if exist "%DIR_SUITE%\app\dist" rmdir /s /q "%DIR_SUITE%\app\dist"
for /d %%D in ("%DIR_SUITE%\app\src\*.egg-info") do rmdir /s /q "%%~fD"
for /d /r "%DIR_SUITE%\app" %%D in (__pycache__) do if exist "%%~fD" rmdir /s /q "%%~fD"
echo [OK] Limpieza de proyecto finalizada.
exit /b 0

:CANCEL
echo.
echo [INFO] Operacion cancelada por el usuario. No se realizaron cambios.
pause
exit /b 0

:DONE
echo.
echo ============================================================
echo   OPERACION COMPLETADA CORRECTAMENTE
echo ============================================================
echo.
pause
exit /b 0
