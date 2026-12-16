"""
SR BackOffice Suite — Capa de Servicios (runner.py)
===================================================
Ejecutor unificado de tareas de negocio con:
- Control de concurrencia thread-safe (`is_running` + `threading.Lock`).
- Ejecución síncrona (`run_sync`) y asíncrona (`run_async` vía `asyncio.to_thread`).
- Captura unificada y thread-safe de `stdout`, `stderr` y `logging.getLogger()`,
  garantizando limpieza de handlers en `finally`.
- Contrato estándar `ServiceResult` para GUI (NiceGUI) y CLI (`python -m sr_backoffice`).
"""

from __future__ import annotations

import asyncio
import contextlib
import io
import logging
import sys
import threading
import time
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any, Callable, List, Optional


from sr_backoffice.core.process_lock import ModuleFileLock, ModuleLockError

LogCallback = Callable[[str], None]


@dataclass
class ServiceResult:
    """Resultado estandarizado de la ejecución de un servicio de negocio."""

    ok: bool
    titulo: str
    duracion_seg: float
    archivos_salida: List[Path] = field(default_factory=list)
    resumen: str = ""
    error: Optional[str] = None
    data: Any = None


def _inferir_nivel(texto: str, nivel_default: str = "INFO") -> str:
    """Infiere el nivel de severidad a partir de los prefijos estándar de los módulos."""
    up = texto.lstrip().upper()
    if up.startswith(("[ERROR", "ERROR:", "TRACEBACK", "EXCEP")):
        return "ERROR"
    if up.startswith(("[WARN", "[AVISO", "WARN:", "AVISO:", "⚠")):
        return "WARN"
    if up.startswith(("[OK]", "[FIN", "✔", "✓")):
        return "OK"
    return nivel_default


def _formatear_linea(nivel: str, mensaje: str) -> str:
    ts = datetime.now().strftime("%H:%M:%S")
    return f"[{ts}] [{nivel}] {mensaje}"


def _extraer_archivos_salida(raw_res: Any) -> List[Path]:
    """Extrae rutas `Path` de un resultado heterogéneo para poblar `ServiceResult.archivos_salida`."""
    if isinstance(raw_res, Path):
        return [raw_res]
    if isinstance(raw_res, (list, tuple)):
        return [item for item in raw_res if isinstance(item, Path)]
    if isinstance(raw_res, dict):
        rutas: List[Path] = []
        for val in raw_res.values():
            if isinstance(val, Path):
                rutas.append(val)
            elif isinstance(val, (list, tuple)):
                rutas.extend(item for item in val if isinstance(item, Path))
        return rutas
    return []


class _CapturedTextStream(io.TextIOBase):
    """Stream thread-safe que captura stdout/stderr línea a línea hacia un emisor."""

    def __init__(
        self,
        emit_fn: Callable[[str, str], None],
        nivel_default: str = "INFO",
    ) -> None:
        super().__init__()
        self._emit_fn = emit_fn
        self._nivel_default = nivel_default
        self._buffer = ""
        self._lock = threading.Lock()

    def writable(self) -> bool:
        return True

    def write(self, s: str) -> int:
        if not s:
            return 0
        texto = str(s)
        with self._lock:
            self._buffer += texto.replace("\r\n", "\n").replace("\r", "\n")
            while "\n" in self._buffer:
                linea, self._buffer = self._buffer.split("\n", 1)
                self._despachar_linea(linea)
        return len(texto)

    def flush(self) -> None:
        with self._lock:
            if self._buffer:
                linea = self._buffer
                self._buffer = ""
                self._despachar_linea(linea)

    def _despachar_linea(self, linea: str) -> None:
        limpia = linea.rstrip()
        if not limpia:
            return
        nivel = _inferir_nivel(limpia, self._nivel_default)
        self._emit_fn(nivel, limpia)


class _RunnerLogHandler(logging.Handler):
    """Handler temporal del logger raíz que reenvía registros al emisor de `TaskRunner`."""

    def __init__(self, emit_fn: Callable[[str, str], None]) -> None:
        super().__init__(level=logging.INFO)
        self._emit_fn = emit_fn

    def emit(self, record: logging.LogRecord) -> None:
        try:
            msg = record.getMessage()
            if record.exc_info:
                formatter = self.formatter or logging.Formatter()
                msg = f"{msg}\n{formatter.formatException(record.exc_info)}"
            if record.levelno >= logging.ERROR:
                nivel = "ERROR"
            elif record.levelno >= logging.WARNING:
                nivel = "WARN"
            else:
                nivel = _inferir_nivel(msg, "INFO")
            for sublinea in str(msg).splitlines():
                limpia = sublinea.rstrip()
                if limpia:
                    self._emit_fn(nivel, limpia)
        except Exception:
            self.handleError(record)


class TaskRunner:
    """
    Orquestador thread-safe de ejecución de servicios con streaming unificado de logs.

    Expone `is_running` para coordinar exclusión mutua en GUI (ej. impedir tareas
    simultáneas o reordenamientos físicos de carpetas en `tab_config.py` durante S4).
    """

    def __init__(
        self,
        echo_stdout: bool = True,
        locks_dir: Optional[Path] = None,
    ) -> None:
        self._lock = threading.Lock()
        self._emit_lock = threading.Lock()
        self._running: bool = False
        self._current_title: Optional[str] = None
        self._echo_stdout = echo_stdout
        self._locks_dir = locks_dir

    @property
    def is_running(self) -> bool:
        """Indica de forma thread-safe si hay una tarea actualmente en ejecución."""
        with self._lock:
            return self._running

    @property
    def current_title(self) -> Optional[str]:
        """Título de la tarea en ejecución, o `None` si el runner está libre."""
        with self._lock:
            return self._current_title

    def _emit(
        self,
        nivel: str,
        mensaje: str,
        on_log: Optional[LogCallback],
    ) -> None:
        linea = _formatear_linea(nivel, mensaje)
        with self._emit_lock:
            if self._echo_stdout and sys.__stdout__ is not None:
                try:
                    sys.__stdout__.write(linea + "\n")
                    sys.__stdout__.flush()
                except Exception:
                    pass
            if on_log is not None:
                try:
                    on_log(linea)
                except Exception:
                    pass

    def run_sync(
        self,
        titulo: str,
        func: Callable[..., Any],
        *args: Any,
        on_log: Optional[LogCallback] = None,
        lock_modulo: Optional[str] = None,
        **kwargs: Any,
    ) -> ServiceResult:
        """Ejecuta `func(*args, **kwargs)` capturando stdout, stderr y logging."""
        with self._lock:
            if self._running:
                en_curso = self._current_title or "otra tarea"
                msg = f"Ya hay una tarea en ejecución ({en_curso}). Por favor espere."
                self._emit("WARN", msg, on_log)
                return ServiceResult(
                    ok=False,
                    titulo=titulo,
                    duracion_seg=0.0,
                    archivos_salida=[],
                    resumen=msg,
                    error="CONCURRENT_TASK_REJECTED",
                )
            self._running = True
            self._current_title = titulo

        file_lock: Optional[ModuleFileLock] = None
        if lock_modulo:
            file_lock = ModuleFileLock(
                modulo=lock_modulo,
                tarea=titulo,
                locks_dir=self._locks_dir,
            )
            try:
                file_lock.acquire()
            except ModuleLockError as lock_exc:
                self._emit("WARN", lock_exc.resumen, on_log)
                with self._lock:
                    self._running = False
                    self._current_title = None
                return ServiceResult(
                    ok=False,
                    titulo=titulo,
                    duracion_seg=0.0,
                    archivos_salida=[],
                    resumen=lock_exc.resumen,
                    error="REMOTE_LOCK_ACTIVE",
                    data=lock_exc.info,
                )

        emit_fn = lambda nivel, msg: self._emit(nivel, msg, on_log)
        out_stream = _CapturedTextStream(emit_fn, nivel_default="INFO")
        err_stream = _CapturedTextStream(emit_fn, nivel_default="ERROR")
        log_handler = _RunnerLogHandler(emit_fn)

        root_logger = logging.getLogger()
        prev_level = root_logger.level
        root_logger.addHandler(log_handler)
        if prev_level == logging.NOTSET or prev_level > logging.INFO:
            root_logger.setLevel(logging.INFO)

        t0 = time.monotonic()
        self._emit("INFO", f"Iniciando tarea: {titulo}", on_log)

        try:
            with contextlib.redirect_stdout(out_stream), contextlib.redirect_stderr(err_stream):
                raw_res = func(*args, **kwargs)

            out_stream.flush()
            err_stream.flush()
            duracion = round(time.monotonic() - t0, 3)

            if isinstance(raw_res, ServiceResult):
                res = raw_res
                if not res.duracion_seg:
                    res.duracion_seg = duracion
                if not res.titulo:
                    res.titulo = titulo
            elif raw_res is False:
                res = ServiceResult(
                    ok=False,
                    titulo=titulo,
                    duracion_seg=duracion,
                    archivos_salida=[],
                    resumen=f"{titulo} finalizó sin resultados o sin insumos para el período.",
                    error=None,
                    data=False,
                )
            else:
                archivos = _extraer_archivos_salida(raw_res)
                extra = f" ({len(archivos)} archivo(s) de salida)" if archivos else ""
                res = ServiceResult(
                    ok=True,
                    titulo=titulo,
                    duracion_seg=duracion,
                    archivos_salida=archivos,
                    resumen=f"{titulo} finalizado con éxito en {duracion:.2f}s{extra}.",
                    error=None,
                    data=raw_res,
                )

            nivel_fin = "OK" if res.ok else "WARN"
            self._emit(nivel_fin, f"{res.resumen} (duración: {res.duracion_seg:.2f}s)", on_log)
            return res

        except Exception as exc:
            out_stream.flush()
            err_stream.flush()
            duracion = round(time.monotonic() - t0, 3)
            self._emit("ERROR", f"Error en {titulo}: {exc}", on_log)
            return ServiceResult(
                ok=False,
                titulo=titulo,
                duracion_seg=duracion,
                archivos_salida=[],
                resumen=f"Error en {titulo}: {exc}",
                error=str(exc),
                data=None,
            )
        finally:
            if file_lock is not None:
                file_lock.release()
            root_logger.removeHandler(log_handler)
            root_logger.setLevel(prev_level)
            with self._lock:
                self._running = False
                self._current_title = None

    async def run_async(
        self,
        titulo: str,
        func: Callable[..., Any],
        *args: Any,
        on_log: Optional[LogCallback] = None,
        lock_modulo: Optional[str] = None,
        **kwargs: Any,
    ) -> ServiceResult:
        """Ejecuta `run_sync` en un hilo de trabajo sin bloquear el event loop de NiceGUI."""
        return await asyncio.to_thread(
            self.run_sync,
            titulo,
            func,
            *args,
            on_log=on_log,
            lock_modulo=lock_modulo,
            **kwargs,
        )
