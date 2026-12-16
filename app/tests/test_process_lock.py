"""
Tests aislados en `tmp_path` para el Lock Distribuido Multi-PC por Módulo
(`sr_backoffice.core.process_lock`) y su integración con `TaskRunner` y `console.py`.
"""

from __future__ import annotations

import asyncio
import json
import os
import time
from pathlib import Path
from typing import List

import pytest

from sr_backoffice.core.process_lock import (
    ModuleFileLock,
    ModuleLockError,
    get_locks_dir,
    listar_locks_activos,
)
from sr_backoffice.gui.components.console import _derivar_lock_modulo
from sr_backoffice.services.runner import TaskRunner


def test_get_locks_dir_default_y_override(tmp_path: Path) -> None:
    default_dir = get_locks_dir()
    assert default_dir.name == "_locks"
    assert default_dir.parent.name == "99_Sistema_No_Tocar"

    custom = tmp_path / "mis_locks"
    assert get_locks_dir(custom) == custom
    assert not custom.exists()


def test_adquisicion_liberacion_y_payload_json(tmp_path: Path) -> None:
    locks_dir = tmp_path / "_locks"
    lock = ModuleFileLock(
        modulo="conciliacion_bancaria",
        tarea="Conciliar Galicia",
        locks_dir=locks_dir,
        heartbeat_interval=0.2,
    )

    with lock:
        assert lock.acquired is True
        assert lock.lock_path.exists()
        payload = json.loads(lock.lock_path.read_text(encoding="utf-8"))
        assert payload["modulo"] == "conciliacion_bancaria"
        assert payload["tarea"] == "Conciliar Galicia"
        assert payload["pid"] == os.getpid()
        assert payload["usuario"]
        assert payload["equipo"]
        assert payload["inicio"]
        assert isinstance(payload["heartbeat"], float)

        activos = listar_locks_activos(locks_dir=locks_dir)
        assert len(activos) == 1
        assert activos[0]["modulo"] == "conciliacion_bancaria"

    assert lock.acquired is False
    assert not lock.lock_path.exists()
    assert listar_locks_activos(locks_dir=locks_dir) == []


def test_colision_mismo_modulo_lanza_module_lock_error(tmp_path: Path) -> None:
    locks_dir = tmp_path / "_locks"
    lock_a = ModuleFileLock(
        modulo="conciliacion_bancaria",
        tarea="Conciliar Galicia",
        locks_dir=locks_dir,
    )
    lock_b = ModuleFileLock(
        modulo="conciliacion_bancaria",
        tarea="Conciliar Macro",
        locks_dir=locks_dir,
    )

    with lock_a:
        with pytest.raises(ModuleLockError) as exc_info:
            lock_b.acquire()
        err = exc_info.value
        assert err.info["modulo"] == "conciliacion_bancaria"
        assert err.info["tarea"] == "Conciliar Galicia"
        assert "Bloqueado por" in err.resumen
        assert "Conciliar Galicia" in err.resumen
        assert lock_b.acquired is False

    # Tras liberar A, B puede adquirir sin problemas
    with lock_b:
        assert lock_b.acquired is True
    assert not lock_b.lock_path.exists()


def test_paralelismo_permitido_en_modulos_distintos(tmp_path: Path) -> None:
    locks_dir = tmp_path / "_locks"
    lock_bancos = ModuleFileLock(
        modulo="conciliacion_bancaria",
        tarea="Conciliar Bancos",
        locks_dir=locks_dir,
    )
    lock_prov = ModuleFileLock(
        modulo="facturas_proveedores",
        tarea="Procesar Proveedores",
        locks_dir=locks_dir,
    )

    with lock_bancos, lock_prov:
        activos = listar_locks_activos(locks_dir=locks_dir)
        modulos = [item["modulo"] for item in activos]
        assert modulos == ["conciliacion_bancaria", "facturas_proveedores"]

    assert listar_locks_activos(locks_dir=locks_dir) == []


def test_heartbeat_actualiza_timestamp_en_vivo(tmp_path: Path) -> None:
    locks_dir = tmp_path / "_locks"
    lock = ModuleFileLock(
        modulo="subdiarios_iva",
        tarea="Subdiario Compras",
        locks_dir=locks_dir,
        heartbeat_interval=0.05,
    )

    with lock:
        hb_inicial = json.loads(lock.lock_path.read_text(encoding="utf-8"))["heartbeat"]
        time.sleep(0.18)
        hb_actualizado = json.loads(lock.lock_path.read_text(encoding="utf-8"))["heartbeat"]
        assert hb_actualizado > hb_inicial


def test_recuperacion_automatica_lock_stale_y_filtrado_listado(tmp_path: Path) -> None:
    locks_dir = tmp_path / "_locks"
    locks_dir.mkdir(parents=True, exist_ok=True)
    stale_path = locks_dir / "conciliacion_bancaria.lock"

    payload_stale = {
        "modulo": "conciliacion_bancaria",
        "tarea": "Proceso Caído",
        "usuario": "pc_caida",
        "equipo": "NOTEBOOK-OFFLINE",
        "pid": 999999,
        "inicio": "2026-12-16T10:00:00",
        "heartbeat": time.time() - 120.0,
    }
    stale_path.write_text(json.dumps(payload_stale), encoding="utf-8")

    # listar_locks_activos ignora locks stale (> 30s)
    assert listar_locks_activos(locks_dir=locks_dir, stale_seconds=30.0) == []

    # Nuevo lock sobre el mismo módulo recupera automáticamente el stale
    lock_nuevo = ModuleFileLock(
        modulo="conciliacion_bancaria",
        tarea="Nueva Corrida",
        locks_dir=locks_dir,
        stale_seconds=30.0,
    )
    with lock_nuevo:
        assert lock_nuevo.acquired is True
        actual = json.loads(stale_path.read_text(encoding="utf-8"))
        assert actual["tarea"] == "Nueva Corrida"
        assert actual["pid"] == os.getpid()

    assert not stale_path.exists()


def test_task_runner_sync_y_async_con_lock_modulo_y_colision_remota(tmp_path: Path) -> None:
    locks_dir = tmp_path / "_locks"
    locks_dir.mkdir(parents=True, exist_ok=True)

    # Simular lock activo de otra PC sobre `facturas_proveedores`
    remote_lock = locks_dir / "facturas_proveedores.lock"
    remote_lock.write_text(
        json.dumps(
            {
                "modulo": "facturas_proveedores",
                "tarea": "Facturas Proveedores (Todos)",
                "usuario": "maria",
                "equipo": "PC-CONTABLE-02",
                "pid": 424242,
                "inicio": "2026-12-16T11:30:00",
                "heartbeat": time.time(),
            }
        ),
        encoding="utf-8",
    )

    runner = TaskRunner(echo_stdout=False, locks_dir=locks_dir)
    ejecutado = {"flag": False}
    logs: List[str] = []

    def tarea_bloqueada() -> str:
        ejecutado["flag"] = True
        return "no debería correr"

    res_sync = runner.run_sync(
        "Proveedores Local",
        tarea_bloqueada,
        on_log=logs.append,
        lock_modulo="facturas_proveedores",
    )
    assert res_sync.ok is False
    assert res_sync.error == "REMOTE_LOCK_ACTIVE"
    assert res_sync.resumen == "Bloqueado por maria en PC-CONTABLE-02 (Facturas Proveedores (Todos))"
    assert ejecutado["flag"] is False
    assert runner.is_running is False

    # También vía run_async
    res_async = asyncio.run(
        runner.run_async(
            "Proveedores Async",
            tarea_bloqueada,
            lock_modulo="facturas_proveedores",
        )
    )
    assert res_async.ok is False
    assert res_async.error == "REMOTE_LOCK_ACTIVE"
    assert ejecutado["flag"] is False
    assert runner.is_running is False

    # Pero otro módulo distinto sí puede ejecutarse en paralelo y libera su lock al terminar
    res_otro = runner.run_sync(
        "Conciliar Bancos",
        lambda: "ok_bancos",
        lock_modulo="conciliacion_bancaria",
    )
    assert res_otro.ok is True
    assert res_otro.data == "ok_bancos"
    assert not (locks_dir / "conciliacion_bancaria.lock").exists()
    assert remote_lock.exists()


def test_task_runner_retrocompatibilidad_sin_lock_modulo_y_derivacion_console(
    tmp_path: Path,
) -> None:
    locks_dir = tmp_path / "_locks"
    runner = TaskRunner(echo_stdout=False, locks_dir=locks_dir)

    # Sin `lock_modulo` no crea carpeta ni archivo de lock
    res = runner.run_sync("Sin Lock", lambda: "ok")
    assert res.ok is True
    assert not locks_dir.exists()

    # Derivación de módulo desde `state["vista_activa"]` y fallback por `__module__`
    assert _derivar_lock_modulo({"vista_activa": "conciliacion_bancaria"}, lambda: None) == "conciliacion_bancaria"
    assert _derivar_lock_modulo({"vista_activa": "_config"}, lambda: None) == "sistema"
    assert _derivar_lock_modulo({"vista_activa": None}, lambda: None) is None
