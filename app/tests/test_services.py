"""
Tests de la capa de servicios (`sr_backoffice.services`), consola `TaskRunner`
y CLI unificada (`python -m sr_backoffice`).
"""

from __future__ import annotations

import asyncio
import logging
import os
import subprocess
import sys
import threading
from pathlib import Path
from typing import List

import pytest

from sr_backoffice.core.paths import DIR_SRC, listar_modulos
from sr_backoffice.services import (
    ServiceResult,
    TaskRunner,
    cargar_modulo_servicio,
    listar_servicios,
    listar_servicios_disponibles,
    modulo_disponible,
    obtener_servicio,
    resolver_callable,
)
from sr_backoffice.services import registry as services_registry


def _env_cli_limpio(extra: dict[str, str] | None = None) -> dict[str, str]:
    env = {k: v for k, v in os.environ.items() if not k.startswith("PYTEST_")}
    env["PYTHONPATH"] = str(DIR_SRC)
    if extra:
        env.update(extra)
    return env


# ==============================================================================
# 1. TESTS DE TaskRunner Y ServiceResult
# ==============================================================================


def test_task_runner_ok_captura_stdout_y_logging(tmp_path: Path) -> None:
    runner = TaskRunner(echo_stdout=False)
    logs: List[str] = []
    salida = tmp_path / "reporte_demo.xlsx"
    salida.write_text("ok", encoding="utf-8")

    root_logger = logging.getLogger()
    handlers_antes = list(root_logger.handlers)
    level_antes = root_logger.level

    def tarea_ok() -> Path:
        print("Mensaje por stdout normal")
        print("[OK] Paso completado")
        logging.info("Mensaje informativo via logging")
        logging.warning("Advertencia via logging")
        return salida

    res = runner.run_sync("Tarea Demo OK", tarea_ok, on_log=logs.append)

    assert isinstance(res, ServiceResult)
    assert res.ok is True
    assert res.error is None
    assert res.duracion_seg >= 0.0
    assert res.archivos_salida == [salida]
    assert res.data == salida
    assert runner.is_running is False

    # Verificar captura unificada de stdout + logging
    texto_logs = "\n".join(logs)
    assert "Mensaje por stdout normal" in texto_logs
    assert "[OK]" in texto_logs
    assert "Mensaje informativo via logging" in texto_logs
    assert "[WARN] Advertencia via logging" in texto_logs

    # Verificar limpieza exacta de handlers y nivel del logger raíz
    assert list(root_logger.handlers) == handlers_antes
    assert root_logger.level == level_antes


def test_task_runner_retorno_false() -> None:
    runner = TaskRunner(echo_stdout=False)
    logs: List[str] = []

    res = runner.run_sync("Sin Insumos", lambda: False, on_log=logs.append)

    assert res.ok is False
    assert res.error is None
    assert res.data is False
    assert res.archivos_salida == []
    assert "sin insumos" in res.resumen.lower() or "sin resultados" in res.resumen.lower()
    assert runner.is_running is False


def test_task_runner_excepcion_controlada_y_limpieza_handlers() -> None:
    runner = TaskRunner(echo_stdout=False)
    logs: List[str] = []
    root_logger = logging.getLogger()
    handlers_antes = list(root_logger.handlers)
    level_antes = root_logger.level

    def tarea_boom() -> None:
        logging.info("Antes del fallo")
        raise ValueError("Fallo controlado de prueba")

    res = runner.run_sync("Tarea Fallida", tarea_boom, on_log=logs.append)

    assert res.ok is False
    assert res.error == "Fallo controlado de prueba"
    assert any("[ERROR]" in line and "Fallo controlado de prueba" in line for line in logs)
    assert runner.is_running is False
    assert list(root_logger.handlers) == handlers_antes
    assert root_logger.level == level_antes


def test_task_runner_bloqueo_concurrencia_thread_safe() -> None:
    runner = TaskRunner(echo_stdout=False)
    iniciado = threading.Event()
    liberar = threading.Event()
    resultados: List[ServiceResult] = []

    def tarea_lenta() -> bool:
        iniciado.set()
        liberar.wait(timeout=5.0)
        return True

    hilo = threading.Thread(
        target=lambda: resultados.append(runner.run_sync("Tarea Lenta", tarea_lenta))
    )
    hilo.start()
    assert iniciado.wait(timeout=3.0), "La tarea lenta no llegó a iniciar"
    assert runner.is_running is True

    # Segunda ejecución simultánea debe ser rechazada limpiamente
    res_rechazada = runner.run_sync("Tarea Concurrente", lambda: True)
    assert res_rechazada.ok is False
    assert res_rechazada.error == "CONCURRENT_TASK_REJECTED"

    liberar.set()
    hilo.join(timeout=5.0)
    assert runner.is_running is False
    assert len(resultados) == 1
    assert resultados[0].ok is True


def test_task_runner_run_async() -> None:
    runner = TaskRunner(echo_stdout=False)
    logs: List[str] = []

    async def _run() -> ServiceResult:
        return await runner.run_async("Tarea Async", lambda x: x * 2, 21, on_log=logs.append)

    res = asyncio.run(_run())
    assert res.ok is True
    assert res.data == 42
    assert runner.is_running is False


# ==============================================================================
# 2. TESTS DE services.registry Y DESACOPLE DE gui/tabs/
# ==============================================================================


def test_registry_cubre_7_modulos_y_resuelve_callables() -> None:
    slugs_negocio = {m["slug"] for m in listar_modulos(orden="id")}
    assert len(slugs_negocio) == 7

    specs_catalogo = listar_servicios()
    modulos_en_catalogo = {s.modulo for s in specs_catalogo}
    assert slugs_negocio.issubset(modulos_en_catalogo)
    assert "core" in modulos_en_catalogo

    slugs_instalados = {s for s in slugs_negocio if modulo_disponible(f"sr_backoffice.{s}")}
    specs_disp = listar_servicios_disponibles()
    modulos_disp = {s.modulo for s in specs_disp}
    assert slugs_instalados.issubset(modulos_disp)
    assert "core" in modulos_disp

    for spec in specs_disp:
        fn = resolver_callable(spec.id)
        assert callable(fn), f"Servicio {spec.id} no resolvió a callable"

    with pytest.raises(KeyError):
        obtener_servicio("modulo.inexistente")

    with pytest.raises(ValueError):
        cargar_modulo_servicio("os.path")


def test_registry_filtrado_dinamico_clon_limpio(monkeypatch: pytest.MonkeyPatch) -> None:
    """Simula un clon público inicial con solo `core` y `etiquetas_zpl` presentes en disco."""
    monkeypatch.setattr(
        services_registry,
        "modulo_disponible",
        lambda path: path.startswith(("sr_backoffice.core.", "sr_backoffice.etiquetas_zpl.")),
    )

    disp = listar_servicios_disponibles()
    ids = {s.id for s in disp}
    assert ids == {"core.sync_asegurar", "core.sync_disco", "etiquetas.formatear"}
    assert listar_servicios_disponibles(modulo="conciliacion_bancaria") == []


def test_gui_tabs_sin_importlib_import_module() -> None:
    tabs_dir = DIR_SRC / "sr_backoffice" / "gui" / "tabs"
    hallazgos: List[str] = []
    for py_file in sorted(tabs_dir.glob("*.py")):
        contenido = py_file.read_text(encoding="utf-8")
        if "import_module" in contenido or "import importlib" in contenido:
            hallazgos.append(py_file.name)
    assert not hallazgos, f"Quedan imports dinámicos ad-hoc en gui/tabs: {hallazgos}"


# ==============================================================================
# 3. TESTS DE CLI UNIFICADA (`python -m sr_backoffice`)
# ==============================================================================


def test_cli_list_ok() -> None:
    proc = subprocess.run(
        [sys.executable, "-m", "sr_backoffice", "list"],
        env=_env_cli_limpio(),
        capture_output=True,
        text=True,
        timeout=20,
    )
    assert proc.returncode == 0, f"STDERR:\n{proc.stderr}"
    for slug in (
        "conciliacion_bancaria",
        "conciliaciones_mp",
        "facturas_proveedores",
        "subdiarios_iva",
        "analytics_ecommerce",
        "nivelacion_precios",
        "etiquetas_zpl",
    ):
        assert slug in proc.stdout
    assert "Total servicios registrados:" in proc.stdout


def test_cli_gui_check_ok() -> None:
    proc = subprocess.run(
        [sys.executable, "-m", "sr_backoffice", "gui", "--check"],
        env=_env_cli_limpio(),
        capture_output=True,
        text=True,
        timeout=30,
    )
    assert proc.returncode == 0, f"STDOUT:\n{proc.stdout}\nSTDERR:\n{proc.stderr}"


def test_cli_sync_asegurar_aislado(tmp_path: Path) -> None:
    datos_tmp = tmp_path / "datos_cli"
    prov_tmp = tmp_path / "prov_cli"
    golden_tmp = tmp_path / "golden_cli"

    proc = subprocess.run(
        [sys.executable, "-m", "sr_backoffice", "sync", "--asegurar", "--no-accesos"],
        env=_env_cli_limpio(
            {
                "SR_DATA_DIR": str(datos_tmp),
                "PROV_ARCHIVE_DIR": str(prov_tmp),
                "GOLDEN_MASTER_DIR": str(golden_tmp),
            }
        ),
        capture_output=True,
        text=True,
        timeout=20,
    )
    assert proc.returncode == 0, f"STDOUT:\n{proc.stdout}\nSTDERR:\n{proc.stderr}"
    assert "[OK]" in proc.stdout
    assert datos_tmp.exists()
    # Deben haberse creado las 7 carpetas de módulos con .module_meta.json
    metas = list(datos_tmp.glob("*/.module_meta.json"))
    assert len(metas) == 7


def test_cli_run_servicio_inexistente_exit_nonzero() -> None:
    proc = subprocess.run(
        [sys.executable, "-m", "sr_backoffice", "run", "servicio_inexistente"],
        env=_env_cli_limpio(),
        capture_output=True,
        text=True,
        timeout=20,
    )
    assert proc.returncode != 0
    salida_total = proc.stdout + proc.stderr
    assert "servicio_inexistente" in salida_total
    assert "etiquetas.formatear" in salida_total
