r"""
Tests de verificación del entorno aislado 100% `.venv` (`app/tests/test_entorno_bat.py`).

Valida sin crear entornos `.venv/` reales en el repositorio:
1. Codificación ASCII puro + CRLF en los 3 scripts batch Windows.
2. Orden estricto de 2 niveles en `app/scripts/_init_env.bat` (sin Python del sistema,
   sin `000_Python_Portable` y sin `pause`).
3. Instalación directa en `%LOCALAPPDATA%` con fallback automático a `%DIR_SUITE%\.venv`,
   soporte `--no-pause` / `SR_NO_PAUSE`, camino `uv` y fallback `venv` en `Instalar_Entorno.bat`.
4. Auto-instalación transparente en `Iniciar_App.bat` ante fallo de `_init_env.bat`.
5. Regla `.venv/` en `.gitignore` y correspondencia entre `app/pyproject.toml` y los imports reales
   de `app/src/sr_backoffice/`.
"""

from __future__ import annotations

import ast
import re
import sys
import tomllib
from pathlib import Path

import pytest

from sr_backoffice.core.paths import DIR_APP, DIR_SRC, DIR_SUITE

BAT_SCRIPTS = [
    DIR_SUITE / "Iniciar_App.bat",
    DIR_SUITE / "Instalar_Entorno.bat",
    DIR_SUITE / "Desinstalar_Entorno.bat",
    DIR_APP / "scripts" / "_init_env.bat",
]

# Mapa nombre de import Python -> nombre de distribución en pyproject.toml (lowercase)
IMPORT_A_PAQUETE = {
    "PIL": "pillow",
    "pil": "pillow",
    "webview": "pywebview",
    "calamine": "python-calamine",
}


def _normalizar_dep(spec: str) -> str:
    """Extrae el nombre base normalizado (lowercase) de un requirement PEP 508."""
    nombre = re.split(r"[<>=!~;\[\s]", spec.strip(), maxsplit=1)[0]
    return nombre.lower().replace("_", "-")


@pytest.mark.parametrize("bat_path", BAT_SCRIPTS, ids=lambda p: p.name)
def test_scripts_bat_existen_ascii_puro_y_crlf(bat_path: Path) -> None:
    """Los 3 scripts `.bat` deben existir, ser ASCII puro y usar CRLF sin LF sueltos."""
    assert bat_path.exists(), f"Falta script batch obligatorio: {bat_path}"
    raw = bat_path.read_bytes()
    assert len(raw) > 0, f"{bat_path.name} está vacío."

    non_ascii = [b for b in raw if b > 127]
    assert not non_ascii, f"{bat_path.name} contiene {len(non_ascii)} byte(s) no-ASCII."
    assert b"\r\n" in raw, f"{bat_path.name} debe usar saltos de línea CRLF."
    assert b"\n" not in raw.replace(b"\r\n", b""), (
        f"{bat_path.name} contiene saltos LF sueltos sin CR."
    )


def test_init_env_bat_solo_dos_niveles_sin_sistema_ni_pause() -> None:
    """Verifica solo 2 niveles `.venv`, ausencia de Python del sistema/portable y sin `pause`."""
    bat = DIR_APP / "scripts" / "_init_env.bat"
    texto = bat.read_text(encoding="ascii")
    texto_lower = texto.lower()

    # Solo 2 rutas de entorno virtual soportadas
    assert r"%LOCALAPPDATA%\sr-backoffice-suite\.venv\Scripts\python.exe" in texto
    assert r"%DIR_SUITE%\.venv\Scripts\python.exe" in texto

    # Orden estricto: 1) %LOCALAPPDATA%\sr-backoffice-suite\.venv -> 2) %DIR_SUITE%\.venv
    pos_1_local = texto.find('if exist "%VENV_LOCAL_PATH%"')
    pos_2_proj = texto.find('if exist "%VENV_PROJ_PATH%"')
    assert pos_1_local != -1, "Falta verificación del nivel 1 (%VENV_LOCAL_PATH%)."
    assert pos_2_proj != -1, "Falta verificación del nivel 2 (%VENV_PROJ_PATH%)."
    assert pos_1_local < pos_2_proj, (
        "El orden de búsqueda en _init_env.bat debe priorizar %LOCALAPPDATA% sobre %DIR_SUITE%."
    )

    # Prohibido buscar Python del sistema o 000_Python_Portable
    assert "python --version" not in texto_lower
    assert "py -3" not in texto_lower
    assert "000_python_portable" not in texto_lower

    # Debe salir con exit /b 1 sin pause (para permitir auto-instalación en Iniciar_App.bat)
    assert "exit /b 1" in texto_lower
    assert re.search(r"^\s*pause\b", texto, re.IGNORECASE | re.MULTILINE) is None, (
        "_init_env.bat no debe contener 'pause'."
    )


def test_instalar_entorno_bat_directo_fallback_no_pause_y_uv() -> None:
    """Verifica instalación directa en `%LOCALAPPDATA%`, fallback automático, `--no-pause` y `uv`/venv."""
    bat = DIR_SUITE / "Instalar_Entorno.bat"
    texto = bat.read_text(encoding="ascii")

    # Sin menú interactivo [1]/[2]
    assert "set /p" not in texto.lower(), "Instalar_Entorno.bat no debe tener menú interactivo."
    assert "[1]" not in texto and "[2]" not in texto

    # Destino principal %LOCALAPPDATA% + fallback automático a %DIR_SUITE%\.venv
    assert r"%LOCALAPPDATA%\sr-backoffice-suite" in texto
    assert r"%LOCAL_BASE%\.venv" in texto
    assert r"%DIR_SUITE%\.venv" in texto
    assert r"%DIR_SUITE%\.uv_tools" in texto

    # Soporte modo no-interactivo (--no-pause y SR_NO_PAUSE)
    assert "--no-pause" in texto
    assert "SR_NO_PAUSE" in texto

    # Camino A: uv portable sin admin + venv 3.12 + uv pip install -e
    assert "uv.exe" in texto
    assert "uv --version" in texto
    assert "UV_NO_MODIFY_PATH" in texto
    assert "venv --python 3.12" in texto
    assert "pip install --python" in texto
    assert "powershell -NoProfile -ExecutionPolicy Bypass" in texto

    # Camino B: fallback estándar python -m venv / py -3 + pip install -e
    assert "-m venv" in texto
    assert "py -3 --version" in texto
    assert "-m pip install -e" in texto

    # Verificación final de instalación
    assert "-m sr_backoffice gui --check" in texto


def test_iniciar_app_bat_autoinstalacion_si_falta_venv() -> None:
    """Verifica que `Iniciar_App.bat` invoca `Instalar_Entorno.bat --no-pause` y reintenta `_init_env.bat`."""
    bat = DIR_SUITE / "Iniciar_App.bat"
    texto = bat.read_text(encoding="ascii")

    call_init = 'call "%DIR_SUITE%\\app\\scripts\\_init_env.bat"'
    call_instalar = 'call "%DIR_SUITE%\\Instalar_Entorno.bat" --no-pause'

    pos_init_1 = texto.find(call_init)
    pos_instalar = texto.find(call_instalar)
    pos_init_2 = texto.find(call_init, pos_instalar + 1) if pos_instalar != -1 else -1
    pos_gui = texto.find('"%PYTHON_EXE%" -m sr_backoffice gui')

    assert pos_init_1 != -1, "Iniciar_App.bat debe invocar _init_env.bat al inicio."
    assert pos_instalar != -1, "Iniciar_App.bat debe invocar Instalar_Entorno.bat --no-pause."
    assert pos_init_2 != -1, "Iniciar_App.bat debe reintentar _init_env.bat tras instalar."
    assert pos_gui != -1, "Iniciar_App.bat debe lanzar la GUI con sr_backoffice gui."
    assert pos_init_1 < pos_instalar < pos_init_2 < pos_gui, (
        "Flujo incorrecto en Iniciar_App.bat: _init_env -> Instalar_Entorno --no-pause -> _init_env -> gui."
    )
    assert 'pushd "%DIR_SUITE%"' in texto, "Iniciar_App.bat debe usar pushd sobre %DIR_SUITE% para rutas UNC."
    assert 'cd /d "%TEMP%"' in texto, "Iniciar_App.bat debe tener fallback a %TEMP% si falla pushd."
    assert "popd" in texto, "Iniciar_App.bat debe liberar pushd con popd al finalizar."


def test_desinstalar_entorno_bat_tres_escenarios_backup_y_autolimpieza() -> None:
    """Verifica escenarios `[1]`, `[2]`, `[3]`, confirmación `ELIMINAR`, backup `.zip`, guía y `rmdir` desacoplado."""
    bat = DIR_SUITE / "Desinstalar_Entorno.bat"
    texto = bat.read_text(encoding="ascii")

    # Menú incremental [1], [2], [3] + [0] Cancelar
    assert "[1]" in texto
    assert "[2]" in texto
    assert "[3]" in texto
    assert "[0]" in texto

    # Escenario [1]: %LOCALAPPDATA%\sr-backoffice-suite
    assert r"%LOCALAPPDATA%\sr-backoffice-suite" in texto
    assert "call :CLEAN_LOCAL" in texto

    # Escenario [2]: limpieza de proyecto conservando datos 01..07, .env y *.local.json
    assert "call :CLEAN_PROJECT" in texto
    assert r"%DIR_SUITE%\.venv" in texto
    assert r"%DIR_SUITE%\.uv_tools" in texto
    assert r"99_Sistema_No_Tocar\_cache" in texto
    assert "__pycache__" in texto
    assert ".pytest_cache" in texto
    assert ".egg-info" in texto

    # Escenario [3]: doble confirmación ELIMINAR + Compress-Archive + verificación obligatoria .zip
    assert 'if not "%CONF3%"=="ELIMINAR"' in texto
    assert "Compress-Archive" in texto
    assert 'if not exist "%BACKUP_ZIP%" goto :BACKUP_FAIL' in texto

    # Guía de reinstalación con URL del repositorio
    assert "git clone https://github.com/S-Rivero/sr-backoffice-suite.git" in texto

    # Borrado desacoplado desde %TEMP%
    assert 'cd /d "%TEMP%"' in texto
    assert "ping -n 3 127.0.0.1" in texto
    assert "rmdir /s /q" in texto


def test_gitignore_ignora_venv() -> None:
    """Confirma que `.gitignore` ignora `.venv/`."""
    gitignore = DIR_SUITE / ".gitignore"
    assert gitignore.exists(), "Falta .gitignore en la raíz del repositorio."
    lineas = [ln.strip() for ln in gitignore.read_text(encoding="utf-8").splitlines()]
    assert ".venv/" in lineas, ".gitignore debe ignorar explícitamente '.venv/'."


def test_pyproject_declara_dependencias_reales_y_version() -> None:
    """Valida que `app/pyproject.toml` declara las dependencias reales importadas en `sr_backoffice`."""
    pyproject_path = DIR_APP / "pyproject.toml"
    data = tomllib.loads(pyproject_path.read_text(encoding="utf-8"))

    project = data["project"]
    assert project["version"] == "0.2.5"

    deps_declaradas = {_normalizar_dep(d) for d in project.get("dependencies", [])}

    # Dependencias obligatorias esperadas (runtime + engines + GUI + imágenes ZPL)
    esperadas = {
        "pillow",
        "nicegui",
        "numpy",
        "pandas",
        "openpyxl",
        "xlrd",
        "python-calamine",
        "pypdf",
        "pdfplumber",
        "pywebview",
    }
    faltantes_esperadas = sorted(esperadas - deps_declaradas)
    assert not faltantes_esperadas, (
        f"Faltan dependencias requeridas en app/pyproject.toml: {faltantes_esperadas}"
    )

    # Auditoría AST sobre todo app/src/sr_backoffice/ para detectar imports de terceros no declarados
    stdlib = set(sys.stdlib_module_names)
    pkg_root = DIR_SRC / "sr_backoffice"
    terceros_importados: set[str] = set()

    for py_file in pkg_root.rglob("*.py"):
        tree = ast.parse(py_file.read_text(encoding="utf-8-sig"), filename=str(py_file))
        for node in ast.walk(tree):
            if isinstance(node, ast.Import):
                for alias in node.names:
                    top = alias.name.split(".")[0]
                    if top not in stdlib and top != "sr_backoffice":
                        terceros_importados.add(top)
            elif isinstance(node, ast.ImportFrom):
                if node.level == 0 and node.module:
                    top = node.module.split(".")[0]
                    if top not in stdlib and top != "sr_backoffice":
                        terceros_importados.add(top)

    no_declarados = []
    for mod in sorted(terceros_importados):
        pkg_norm = IMPORT_A_PAQUETE.get(mod, mod.lower().replace("_", "-"))
        if pkg_norm not in deps_declaradas:
            no_declarados.append(f"{mod} (esperado: {pkg_norm})")

    assert not no_declarados, (
        f"Imports de terceros en app/src/sr_backoffice/ ausentes en pyproject.toml: {no_declarados}"
    )
