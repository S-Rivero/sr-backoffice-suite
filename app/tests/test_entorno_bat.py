"""
Tests de verificación del entorno aislado portable (`app/tests/test_entorno_bat.py`).

Valida sin crear entornos `.venv/` reales en el repositorio:
1. Codificación ASCII puro + CRLF en los 3 scripts batch Windows.
2. Orden estricto de 4 niveles en `app/scripts/_init_env.bat` y mensaje de error.
3. Menú de 2 opciones (`LOCALAPPDATA` vs proyecto), camino `uv` y fallback `venv` en `Instalar_Entorno.bat`.
4. Regla `.venv/` en `.gitignore` y correspondencia entre `app/pyproject.toml` y los imports reales de `app/src/sr_backoffice/`.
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


def test_init_env_bat_orden_estricto_cuatro_niveles() -> None:
    """Verifica el orden estricto de 4 niveles y el mensaje de error en `_init_env.bat`."""
    bat = DIR_APP / "scripts" / "_init_env.bat"
    texto = bat.read_text(encoding="ascii")

    # Definiciones de rutas esperadas
    assert r"%LOCALAPPDATA%\sr-backoffice-suite\.venv\Scripts\python.exe" in texto
    assert r"%DIR_SUITE%\.venv\Scripts\python.exe" in texto
    assert r"%DIR_PARENT%\000_Python_Portable\python.exe" in texto

    # Orden estricto de comprobación: 1) LOCALAPPDATA -> 2) proyecto -> 3) sistema (python / py -3) -> 4) portable
    pos_1_local = texto.find('if exist "%VENV_LOCAL_PATH%"')
    pos_2_proj = texto.find('if exist "%VENV_PROJ_PATH%"')
    pos_3_sys_py = texto.find("python --version")
    pos_3_sys_launcher = texto.find("py -3 --version")
    pos_4_portable = texto.find('if exist "%PORTABLE_PATH%"')

    posiciones = {
        "nivel_1_localappdata": pos_1_local,
        "nivel_2_proyecto": pos_2_proj,
        "nivel_3_python_path": pos_3_sys_py,
        "nivel_3_py_launcher": pos_3_sys_launcher,
        "nivel_4_portable": pos_4_portable,
    }
    for nombre, pos in posiciones.items():
        assert pos != -1, f"Falta el bloque {nombre} en _init_env.bat"

    assert pos_1_local < pos_2_proj < pos_3_sys_py < pos_3_sys_launcher < pos_4_portable, (
        f"El orden de búsqueda en _init_env.bat no respeta los 4 niveles: {posiciones}"
    )

    # Mensaje de error claro indicando ejecutar Instalar_Entorno.bat
    assert "Instalar_Entorno.bat" in texto
    assert "exit /b 1" in texto


def test_instalar_entorno_bat_menu_dos_opciones_uv_y_fallback() -> None:
    """Verifica menú de 2 opciones, camino `uv` portable y fallback `venv` en `Instalar_Entorno.bat`."""
    bat = DIR_SUITE / "Instalar_Entorno.bat"
    texto = bat.read_text(encoding="ascii")

    # Menú de 2 opciones sin permisos de admin
    assert "[1]" in texto
    assert "[2]" in texto
    assert r"%LOCALAPPDATA%\sr-backoffice-suite\.venv" in texto
    assert r"%DIR_SUITE%\.venv" in texto

    # Camino A: uv en PATH o tools local + descarga portable opcional + venv 3.12 + uv pip install -e
    assert r"%LOCALAPPDATA%\sr-backoffice-suite\tools" in texto
    assert "uv.exe" in texto
    assert "uv --version" in texto
    assert "venv --python 3.12" in texto
    assert "pip install --python" in texto
    assert "powershell -NoProfile -ExecutionPolicy Bypass" in texto

    # Camino B: fallback estándar python -m venv / py -3 + pip install -e
    assert "-m venv" in texto
    assert "py -3 --version" in texto
    assert "-m pip install -e" in texto

    # Verificación final de instalación
    assert "-m sr_backoffice gui --check" in texto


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
    assert project["version"] == "0.2.1"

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
