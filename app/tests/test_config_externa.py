"""
Tests de S4 — Configuración externa portable (.env / entorno.example.json),
dry-run de `core.sync_carpetas` y controles de concurrencia de `tab_config.py`.
"""

from __future__ import annotations

import json
import shutil
import threading
from pathlib import Path

import pytest

from sr_backoffice.core import paths
from sr_backoffice.core.sync_carpetas import (
    asegurar_estructura,
    mover_modulo,
    mover_orden_gui,
    previsualizar_mover_modulo,
    previsualizar_renombrar_modulo,
    renombrar_modulo,
)
from sr_backoffice.gui.tabs.tab_config import esta_ocupado_runner
from sr_backoffice.services.runner import TaskRunner

CLAVES_ESPERADAS = ("SR_DATA_DIR", "PROV_ARCHIVE_DIR", "GOLDEN_MASTER_DIR", "SR_DEMO_MODE")


def _preparar_sandbox_config(tmp_path: Path) -> tuple[Path, Path]:
    """Crea un sandbox aislado con copia de `modulos.json` y `entorno.json`."""
    cfg_dir = tmp_path / "app" / "config"
    cfg_dir.mkdir(parents=True)
    shutil.copy2(paths.DIR_CONFIG / "modulos.json", cfg_dir / "modulos.json")
    shutil.copy2(paths.DIR_CONFIG / "entorno.json", cfg_dir / "entorno.json")
    return cfg_dir / "modulos.json", cfg_dir


# ==============================================================================
# 1. PRECEDENCIA DE ENTORNO Y PARSER .env
# ==============================================================================


def test_precedencia_estricta_entorno_y_origen(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    for clave in CLAVES_ESPERADAS:
        monkeypatch.delenv(clave, raising=False)

    cfg_dir = tmp_path / "app" / "config"
    cfg_dir.mkdir(parents=True)

    # Capa 4: entorno.json
    (cfg_dir / "entorno.json").write_text(
        json.dumps(
            {
                "comentario": "base",
                "SR_DATA_DIR": "../datos_base",
                "PROV_ARCHIVE_DIR": "../prov_base",
                "GOLDEN_MASTER_DIR": "../golden_base",
                "SR_DEMO_MODE": "0",
            }
        ),
        encoding="utf-8",
    )

    # Capa 3: entorno.local.json (pisa PROV_ARCHIVE_DIR, GOLDEN_MASTER_DIR, SR_DATA_DIR)
    (cfg_dir / "entorno.local.json").write_text(
        json.dumps(
            {
                "SR_DATA_DIR": "../datos_local",
                "PROV_ARCHIVE_DIR": "../prov_local",
                "GOLDEN_MASTER_DIR": "../golden_local",
            }
        ),
        encoding="utf-8",
    )

    # Capa 2: .env (pisa SR_DATA_DIR y PROV_ARCHIVE_DIR con comillas y export)
    env_file = tmp_path / ".env"
    env_file.write_text(
        "\n".join(
            [
                "# Comentario de prueba",
                "",
                "export SR_DATA_DIR='../datos_dotenv'",
                'PROV_ARCHIVE_DIR="../prov_dotenv"',
                "# Linea ignorada sin valor:",
                "GOLDEN_MASTER_DIR=",
                "SR_DEMO_MODE=1 # comentario inline",
            ]
        )
        + "\n",
        encoding="utf-8",
    )

    # Capa 1: os.environ (pisa SR_DATA_DIR)
    monkeypatch.setenv("SR_DATA_DIR", "../datos_os_env")

    con_origen = paths.cargar_entorno_con_origen(config_dir=cfg_dir, env_path=env_file)
    assert con_origen["SR_DATA_DIR"] == ("../datos_os_env", "os.environ")
    assert con_origen["PROV_ARCHIVE_DIR"] == ("../prov_dotenv", ".env")
    assert con_origen["GOLDEN_MASTER_DIR"] == ("../golden_local", "entorno.local.json")
    assert con_origen["SR_DEMO_MODE"] == ("1", ".env")

    plano = paths.cargar_entorno(config_dir=cfg_dir, env_path=env_file)
    assert plano["SR_DATA_DIR"] == "../datos_os_env"
    assert plano["PROV_ARCHIVE_DIR"] == "../prov_dotenv"
    assert plano["GOLDEN_MASTER_DIR"] == "../golden_local"
    assert plano["SR_DEMO_MODE"] == "1"


def test_origen_entorno_json_y_default(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    for clave in CLAVES_ESPERADAS:
        monkeypatch.delenv(clave, raising=False)

    cfg_dir = tmp_path / "app" / "config"
    cfg_dir.mkdir(parents=True)
    (cfg_dir / "entorno.json").write_text(
        json.dumps({"PROV_ARCHIVE_DIR": "../prov_solo_base"}),
        encoding="utf-8",
    )
    env_inexistente = tmp_path / ".env"

    con_origen = paths.cargar_entorno_con_origen(config_dir=cfg_dir, env_path=env_inexistente)
    assert con_origen["PROV_ARCHIVE_DIR"] == ("../prov_solo_base", "entorno.json")
    assert con_origen["SR_DATA_DIR"] == ("", "default")
    assert con_origen["GOLDEN_MASTER_DIR"] == ("", "default")
    assert con_origen["SR_DEMO_MODE"] == ("0", "default")


# ==============================================================================
# 2. VALIDEZ DE ARCHIVOS .example (SIN RUTAS LOCALES)
# ==============================================================================


def test_archivos_example_validos_y_sin_rutas_locales() -> None:
    entorno_example = paths.DIR_CONFIG / "entorno.example.json"
    dotenv_example = paths.DIR_SUITE / ".env.example"

    assert entorno_example.exists(), "Falta app/config/entorno.example.json"
    assert dotenv_example.exists(), "Falta .env.example en raíz de la suite"

    txt_json = entorno_example.read_text(encoding="utf-8")
    txt_env = dotenv_example.read_text(encoding="utf-8")
    prefijo_unidad_local = "Z" + ":\\"
    assert prefijo_unidad_local not in txt_json
    assert prefijo_unidad_local not in txt_env

    data_json = json.loads(txt_json)
    for clave in CLAVES_ESPERADAS:
        assert clave in data_json, f"Falta clave '{clave}' en entorno.example.json"

    data_env = paths._leer_dotenv(dotenv_example)
    for clave in CLAVES_ESPERADAS:
        assert clave in data_env, f"Falta clave '{clave}' en .env.example"
    assert data_env["SR_DEMO_MODE"] == "0"


# ==============================================================================
# 3. DRY-RUN EN sync_carpetas.py (CERO ESCRITURAS)
# ==============================================================================


def test_previsualizar_mover_modulo_no_modifica_json_ni_disco(tmp_path: Path) -> None:
    cfg_path, cfg_dir = _preparar_sandbox_config(tmp_path)
    asegurar_estructura(
        config_path=cfg_path,
        entorno_dir=cfg_dir,
        crear_gitkeep=False,
        crear_accesos=False,
    )
    datos_root = paths.get_datos_root(config_path=cfg_path, entorno_dir=cfg_dir)
    json_antes = cfg_path.read_text(encoding="utf-8")
    carpetas_antes = sorted(p.name for p in datos_root.iterdir() if p.is_dir())

    prev = previsualizar_mover_modulo(
        slug="subdiarios_iva",
        nueva_posicion=2,
        sincronizar_gui=True,
        config_path=cfg_path,
        entorno_dir=cfg_dir,
    )

    assert prev["cambia"] is True
    assert prev["posicion_actual"] == 4
    assert prev["nueva_posicion"] == 2
    assert prev["renombres_previstos"] == [
        ("subdiarios_iva", "04_Conciliacion_Subdiarios_IVA", "02_Conciliacion_Subdiarios_IVA"),
        ("conciliaciones_mp", "02_Conciliaciones_MP", "03_Conciliaciones_MP"),
        ("facturas_proveedores", "03_Facturas_Proveedores", "04_Facturas_Proveedores"),
    ]
    assert dict(prev["nuevo_orden_gui"])["subdiarios_iva"] == 2

    # Verificar que NO se tocó modulos.json ni carpetas en disco
    assert cfg_path.read_text(encoding="utf-8") == json_antes
    assert sorted(p.name for p in datos_root.iterdir() if p.is_dir()) == carpetas_antes


def test_previsualizar_renombrar_modulo_y_rechazo_caracteres_invalidos(tmp_path: Path) -> None:
    cfg_path, _ = _preparar_sandbox_config(tmp_path)
    json_antes = cfg_path.read_text(encoding="utf-8")

    prev = previsualizar_renombrar_modulo(
        slug="subdiarios_iva",
        nuevo_nombre="Subdiarios_ARCA_ERP",
        config_path=cfg_path,
    )
    assert prev["cambia"] is True
    assert prev["carpeta_actual"] == "04_Conciliacion_Subdiarios_IVA"
    assert prev["carpeta_nueva"] == "04_Subdiarios_ARCA_ERP"
    assert cfg_path.read_text(encoding="utf-8") == json_antes

    for invalido in ("", "   ", "a/b", "a\\b", "a:b", "a*b", "a?b", 'a"b', "a<b", "a>b", "a|b", "a..b"):
        with pytest.raises(ValueError):
            previsualizar_renombrar_modulo("subdiarios_iva", invalido, config_path=cfg_path)


# ==============================================================================
# 4. ROUND-TRIP COMPLETO EN SANDBOX TEMPORAL (4->2, 2->4, GUI Y RENOMBRE)
# ==============================================================================


def test_roundtrip_mover_gui_renombrar_y_recargar_paths(tmp_path: Path) -> None:
    cfg_path, cfg_dir = _preparar_sandbox_config(tmp_path)
    asegurar_estructura(
        config_path=cfg_path,
        entorno_dir=cfg_dir,
        crear_gitkeep=False,
        crear_accesos=False,
    )
    datos_root = paths.get_datos_root(config_path=cfg_path, entorno_dir=cfg_dir)
    testigo = datos_root / "04_Conciliacion_Subdiarios_IVA" / "testigo.txt"
    testigo.write_text("ok_subdiarios", encoding="utf-8")

    # 1. Mover 4 -> 2
    mover_modulo(
        "subdiarios_iva",
        nueva_posicion=2,
        sincronizar_gui=True,
        aplicar_en_disco=True,
        config_path=cfg_path,
        entorno_dir=cfg_dir,
    )
    assert (datos_root / "02_Conciliacion_Subdiarios_IVA" / "testigo.txt").read_text(encoding="utf-8") == "ok_subdiarios"
    assert paths.get_module_dir("subdiarios_iva", config_path=cfg_path, entorno_dir=cfg_dir).name == "02_Conciliacion_Subdiarios_IVA"

    # 2. Vuelta 2 -> 4
    mover_modulo(
        "subdiarios_iva",
        nueva_posicion=4,
        sincronizar_gui=True,
        aplicar_en_disco=True,
        config_path=cfg_path,
        entorno_dir=cfg_dir,
    )
    assert (datos_root / "04_Conciliacion_Subdiarios_IVA" / "testigo.txt").read_text(encoding="utf-8") == "ok_subdiarios"
    assert paths.get_module_dir("subdiarios_iva", config_path=cfg_path, entorno_dir=cfg_dir).name == "04_Conciliacion_Subdiarios_IVA"

    # 3. Mover solo orden_gui (sin tocar carpetas físicas)
    orden_gui = mover_orden_gui("conciliacion_bancaria", 6, config_path=cfg_path)
    assert dict(orden_gui)["conciliacion_bancaria"] == 6
    assert paths.get_module_dir("conciliacion_bancaria", config_path=cfg_path, entorno_dir=cfg_dir).name == "01_Conciliacion_Bancaria"

    # 4. Renombrar carpeta visible y validar propagación en cascada
    renombrar_modulo(
        "subdiarios_iva",
        nuevo_nombre="Subdiarios_IVA_Renombrado",
        aplicar_en_disco=True,
        config_path=cfg_path,
        entorno_dir=cfg_dir,
    )
    assert (datos_root / "04_Subdiarios_IVA_Renombrado" / "testigo.txt").read_text(encoding="utf-8") == "ok_subdiarios"
    deps = paths.get_dependencias_modulo("facturas_proveedores", config_path=cfg_path, entorno_dir=cfg_dir)
    assert deps[0]["ruta"] == datos_root / "04_Subdiarios_IVA_Renombrado" / "1_Entrada" / "erp"
    assert (datos_root / "99_Sistema_No_Tocar" / "_cache" / "subdiarios_iva").exists()

    # 5. Recarga limpia de caché global de paths
    paths.recargar_paths()
    assert paths.get_module_dir("subdiarios_iva").name == "04_Conciliacion_Subdiarios_IVA"


# ==============================================================================
# 5. BLOQUEO POR CONCURRENCIA EN tab_config.esta_ocupado_runner
# ==============================================================================


def test_esta_ocupado_runner_libre_y_ocupado() -> None:
    runner = TaskRunner(echo_stdout=False)
    state = {"ejecutando": False}
    log_ref = {"runner": runner}

    # Caso 1: libre
    assert esta_ocupado_runner(state, log_ref) == (False, "")

    # Caso 2: state["ejecutando"] = True
    state["ejecutando"] = True
    ocupado, motivo = esta_ocupado_runner(state, log_ref)
    assert ocupado is True
    assert motivo != ""
    state["ejecutando"] = False

    # Caso 3: TaskRunner ejecutando en hilo real
    iniciado = threading.Event()
    liberar = threading.Event()

    def _tarea_larga() -> bool:
        iniciado.set()
        liberar.wait(timeout=5.0)
        return True

    hilo = threading.Thread(
        target=runner.run_sync,
        args=("Conciliación Bancaria", _tarea_larga),
        daemon=True,
    )
    hilo.start()
    try:
        assert iniciado.wait(timeout=3.0)
        ocupado_run, titulo_run = esta_ocupado_runner(state, log_ref)
        assert ocupado_run is True
        assert titulo_run == "Conciliación Bancaria"
    finally:
        liberar.set()
        hilo.join(timeout=5.0)

    # Caso 4: vuelve a quedar libre
    assert esta_ocupado_runner(state, log_ref) == (False, "")
