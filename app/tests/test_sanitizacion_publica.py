"""
Blindaje permanente de sanitización pública (`app/tests/test_sanitizacion_publica.py`).

Audita el `ALCANCE_SANITIZADO` completo del repositorio — cobertura **7/7 módulos**
(documentación, plantillas de configuración, scripts, núcleo `core/`, los 7 módulos
`etiquetas_zpl`, `subdiarios_iva`, `facturas_proveedores`, `conciliacion_bancaria`,
`nivelacion_precios`, `conciliaciones_mp` y `analytics_ecommerce`, sus datasets DEMO,
todas sus tabs GUI y `app/tests/*.py`) — para garantizar cero fugas de rutas
locales, nombres personales o datos privados de producción.

Las reglas universales genéricas viven en `PATRONES_GENERICOS`. Los patrones
específicos de cada organización se cargan opcionalmente desde
`app/config/sanitizacion.local.json` (ignorado por Git) o desde la variable de
entorno `SR_SANITIZACION_PATTERNS_FILE` (usar `""` para simular un clon público).
"""

from __future__ import annotations

import json
import os
import re
from pathlib import Path
from typing import List, Tuple

import pytest

from sr_backoffice.core.paths import DIR_APP, DIR_CONFIG, DIR_EXAMPLES, DIR_SRC, DIR_SUITE

ENV_SANITIZACION_PATTERNS_FILE = "SR_SANITIZACION_PATTERNS_FILE"

PATRONES_GENERICOS: List[Tuple[str, re.Pattern[str]]] = [
    ("ruta_unidad_z", re.compile(r"[Z]:\x5c", re.IGNORECASE)),
    ("ruta_users_win", re.compile(r"[C]:\x5cUsers\x5c", re.IGNORECASE)),
    ("ruta_unc_lan", re.compile(r"\x5c\x5c192\.168\.")),
    (
        "email_real",
        re.compile(
            r"\b[a-zA-Z0-9._%+-]+@(?!example\.(?:com|org|net)\b|demo\.local\b|test\.local\b|localhost\b)[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}\b",
            re.IGNORECASE,
        ),
    ),
    (
        "cuit_real_argentino",
        re.compile(
            r"\b(?!(?:20|30)-000000\d{2}-\d\b|30-11111111-1\b|30-22222222-2\b|30-71234567-9\b)(?:20|23|24|27|30|33|34)-\d{8}-\d\b"
        ),
    ),
]

EXTENSIONES_TEXTO = {".py", ".json", ".md", ".bat", ".toml", ".example", ".txt", ".zpl"}

# Archivos excluidos explícitamente del alcance sanitizado actual
EXCLUIDOS_RELATIVOS: set[str] = set()


def _compilar_patrones_desde_json(ruta: Path) -> List[Tuple[str, re.Pattern[str]]]:
    """Lee y compila los patrones declarados en un archivo JSON de sanitización."""
    data = json.loads(ruta.read_text(encoding="utf-8"))
    compilados: List[Tuple[str, re.Pattern[str]]] = []
    for item in data.get("patrones", []):
        nombre = str(item["nombre"])
        regex_str = str(item["regex"])
        if "ignore_case" in item:
            ignore_case = bool(item["ignore_case"])
        elif "case_sensitive" in item:
            ignore_case = not bool(item["case_sensitive"])
        else:
            ignore_case = True
        flags = re.IGNORECASE if ignore_case else 0
        compilados.append((nombre, re.compile(regex_str, flags)))
    return compilados


def _cargar_patrones_privados_locales() -> List[Tuple[str, re.Pattern[str]]]:
    """
    Carga patrones privados adicionales si existen en entorno local:
    - Si `SR_SANITIZACION_PATTERNS_FILE` está definida como `""`, retorna `[]` (modo clon público).
    - Si `SR_SANITIZACION_PATTERNS_FILE` apunta a un archivo existente, lo carga.
    - Si no está definida, busca `app/config/sanitizacion.local.json`; si no existe, retorna `[]`.
    """
    env_path = os.environ.get(ENV_SANITIZACION_PATTERNS_FILE)
    if env_path is not None:
        env_clean = env_path.strip()
        if not env_clean:
            return []
        ruta = Path(env_clean)
        if not ruta.exists():
            raise FileNotFoundError(
                f"{ENV_SANITIZACION_PATTERNS_FILE} apunta a un archivo inexistente: {ruta}"
            )
        return _compilar_patrones_desde_json(ruta)

    ruta_local = DIR_CONFIG / "sanitizacion.local.json"
    if ruta_local.exists():
        return _compilar_patrones_desde_json(ruta_local)
    return []


def _obtener_patrones_activos() -> List[Tuple[str, re.Pattern[str]]]:
    """Combina reglas genéricas públicas + patrones privados locales (si aplica)."""
    return [*PATRONES_GENERICOS, *_cargar_patrones_privados_locales()]


def _recolectar_alcance_sanitizado() -> List[Path]:
    """Devuelve la lista deduplicada de archivos dentro del alcance público."""
    candidatos: List[Path] = []

    # 1. Archivos raíz versionables (*.md, .gitignore, .env.example, Iniciar_App.bat, pyproject, requirements)
    for md in sorted(DIR_SUITE.glob("*.md")):
        candidatos.append(md)
    for ruta in (
        DIR_SUITE / ".gitignore",
        DIR_SUITE / ".env.example",
        DIR_SUITE / "Iniciar_App.bat",
        DIR_APP / "pyproject.toml",
        DIR_APP / "requirements.txt",
    ):
        if ruta.exists():
            candidatos.append(ruta)

    # 2. docs/ completo
    docs_dir = DIR_SUITE / "docs"
    if docs_dir.exists():
        candidatos.extend(p for p in docs_dir.rglob("*") if p.is_file())

    # 3. Configs versionables en app/config/ (nunca *.local.json)
    for nombre in (
        "modulos.json",
        "entorno.json",
        "entorno.example.json",
        "negocio.json",
        "negocio.example.json",
        "sanitizacion.example.json",
    ):
        ruta = DIR_CONFIG / nombre
        if ruta.exists():
            candidatos.append(ruta)

    # 4. app/scripts/
    scripts_dir = DIR_APP / "scripts"
    if scripts_dir.exists():
        candidatos.extend(p for p in scripts_dir.rglob("*") if p.is_file())

    # 5. Entrypoints raíz del paquete + core/ + 7 módulos + examples/ + services/
    pkg_root = DIR_SRC / "sr_backoffice"
    for nombre in ("__init__.py", "__main__.py"):
        ruta = pkg_root / nombre
        if ruta.exists():
            candidatos.append(ruta)

    for carpeta in (
        pkg_root / "core",
        pkg_root / "etiquetas_zpl",
        DIR_EXAMPLES / "etiquetas_zpl",
        pkg_root / "subdiarios_iva",
        DIR_EXAMPLES / "subdiarios_iva",
        pkg_root / "facturas_proveedores",
        DIR_EXAMPLES / "facturas_proveedores",
        pkg_root / "conciliacion_bancaria",
        DIR_EXAMPLES / "conciliacion_bancaria",
        pkg_root / "nivelacion_precios",
        DIR_EXAMPLES / "nivelacion_precios",
        pkg_root / "conciliaciones_mp",
        DIR_EXAMPLES / "conciliaciones_mp",
        pkg_root / "analytics_ecommerce",
        DIR_EXAMPLES / "analytics_ecommerce",
        pkg_root / "services",
    ):
        if carpeta.exists():
            candidatos.extend(p for p in carpeta.rglob("*") if p.is_file())

    # 6. GUI base (archivos raíz + components/ + tabs base)
    gui_dir = pkg_root / "gui"
    if gui_dir.exists():
        candidatos.extend(p for p in gui_dir.iterdir() if p.is_file())
        comp_dir = gui_dir / "components"
        if comp_dir.exists():
            candidatos.extend(p for p in comp_dir.rglob("*") if p.is_file())
        for tab_name in (
            "__init__.py",
            "tab_bancos.py",
            "tab_mp.py",
            "tab_etiquetas_zpl.py",
            "tab_precios_web.py",
            "tab_subdiarios.py",
            "tab_proveedores.py",
            "tab_analytics.py",
            "tab_config.py",
        ):
            tab_path = gui_dir / "tabs" / tab_name
            if tab_path.exists():
                candidatos.append(tab_path)

    # 7. Todos los tests públicos en app/tests/*.py (incluyendo este archivo)
    tests_dir = DIR_APP / "tests"
    if tests_dir.exists():
        candidatos.extend(p for p in tests_dir.glob("*.py") if p.is_file())

    unicos: List[Path] = []
    vistos: set[Path] = set()
    for p in candidatos:
        res = p.resolve()
        if res in vistos:
            continue
        if "__pycache__" in res.parts or res.name.endswith(".local.json"):
            continue
        if res.suffix.lower() not in EXTENSIONES_TEXTO and res.name not in {".env.example", ".gitignore"}:
            continue
        rel = res.relative_to(DIR_SUITE.resolve()).as_posix()
        if rel in EXCLUIDOS_RELATIVOS:
            continue
        vistos.add(res)
        unicos.append(res)

    return sorted(unicos)


def _auditar_archivo(ruta: Path, patrones: List[Tuple[str, re.Pattern[str]]]) -> List[str]:
    """Audita un archivo línea por línea contra la lista de patrones compilados."""
    rel = ruta.relative_to(DIR_SUITE.resolve()).as_posix()
    contenido = ruta.read_text(encoding="utf-8", errors="replace")
    hallazgos: List[str] = []
    for nro_linea, linea in enumerate(contenido.splitlines(), start=1):
        for nombre_patron, regex in patrones:
            if regex.search(linea):
                hallazgos.append(f"{rel}:{nro_linea} [{nombre_patron}] -> {linea.strip()}")
    return hallazgos


def test_alcance_sanitizado_sin_fugas_privadas() -> None:
    """Falla si algún archivo dentro de `ALCANCE_SANITIZADO` contiene datos privados."""
    archivos = _recolectar_alcance_sanitizado()
    assert len(archivos) >= 15, "El alcance sanitizado debería auditar al menos 15 archivos."

    patrones = _obtener_patrones_activos()
    hallazgos: List[str] = []
    for ruta in archivos:
        hallazgos.extend(_auditar_archivo(ruta, patrones))

    assert not hallazgos, (
        "Se detectaron fugas en el alcance sanitizado público:\n" + "\n".join(hallazgos)
    )


def test_sanitizacion_carga_patrones_locales_desde_env(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Verifica carga y aplicación de patrones externos vía `SR_SANITIZACION_PATTERNS_FILE`."""
    cfg = tmp_path / "patrones_custom.json"
    cfg.write_text(
        json.dumps(
            {
                "version": "1.0",
                "patrones": [
                    {"nombre": "token_prohibido_test", "regex": "SECRETO_INTERNO_XYZ", "ignore_case": True},
                    {"nombre": "id_con_guion_bajo", "regex": "in_sistema_privado", "ignore_case": False},
                ],
            }
        ),
        encoding="utf-8",
    )
    monkeypatch.setenv(ENV_SANITIZACION_PATTERNS_FILE, str(cfg))

    patrones = _cargar_patrones_privados_locales()
    assert [nombre for nombre, _ in patrones] == ["token_prohibido_test", "id_con_guion_bajo"]

    fuga = [n for n, rx in patrones if rx.search("modulo_in_sistema_privado_v2")]
    assert fuga == ["id_con_guion_bajo"]

    fuga_ci = [n for n, rx in patrones if rx.search("contiene secreto_interno_xyz aqui")]
    assert fuga_ci == ["token_prohibido_test"]

    monkeypatch.setenv(ENV_SANITIZACION_PATTERNS_FILE, "")
    assert _cargar_patrones_privados_locales() == []


def test_init_env_bat_ascii_puro_y_crlf() -> None:
    """Garantiza que `app/scripts/_init_env.bat` esté en ASCII puro + CRLF."""
    bat = DIR_APP / "scripts" / "_init_env.bat"
    assert bat.exists(), "Falta app/scripts/_init_env.bat"
    raw = bat.read_bytes()
    non_ascii = [b for b in raw if b > 127]
    assert not non_ascii, f"_init_env.bat contiene {len(non_ascii)} bytes no-ASCII."
    assert b"\r\n" in raw, "_init_env.bat debe usar saltos de línea CRLF."
    assert b"\n" not in raw.replace(b"\r\n", b""), "_init_env.bat contiene saltos LF sin CR."
