"""
SR BackOffice Suite — Lock Distribuido Multi-PC por Módulo (core/process_lock.py)
=================================================================================
Exclusión mutua cooperativa basada en archivos atómicos (`os.O_CREAT | os.O_EXCL`)
sobre la carpeta compartida `datos/99_Sistema_No_Tocar/_locks/`.

Características clave:
- Lock granular por módulo (`<modulo>.lock`): permite que PC A ejecute
  `conciliacion_bancaria` en paralelo con PC B ejecutando `facturas_proveedores`,
  bloqueando únicamente colisiones sobre el mismo módulo.
- Heartbeat automático en hilo daemon cada `5s` (`heartbeat_interval`).
- Recuperación automática de locks huérfanos (*stale*) con antigüedad `> 30s`
  (`stale_seconds`), evitando deadlocks ante cierres forzados o cortes de luz.
- 100% parametrizable vía `locks_dir` para aislamiento total en `tmp_path`.
"""

from __future__ import annotations

import getpass
import json
import os
import re
import socket
import threading
import time
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional

from sr_backoffice.core.paths import get_sistema_dir

DEFAULT_STALE_SECONDS: float = 30.0
DEFAULT_HEARTBEAT_INTERVAL: float = 5.0


def _usuario_actual() -> str:
    try:
        usr = getpass.getuser()
        if usr:
            return usr
    except Exception:
        pass
    return os.environ.get("USERNAME") or os.environ.get("USER") or "desconocido"


def _equipo_actual() -> str:
    try:
        host = socket.gethostname()
        if host:
            return host
    except Exception:
        pass
    return os.environ.get("COMPUTERNAME") or "equipo"


def _sanitizar_modulo(modulo: str) -> str:
    limpio = re.sub(r"[^a-zA-Z0-9._-]+", "_", str(modulo or "").strip()).strip("._-")
    return limpio or "global"


def get_locks_dir(locks_dir: Optional[Path] = None) -> Path:
    """
    Resuelve el directorio de locks distribuidos.

    Por defecto apunta a `datos/99_Sistema_No_Tocar/_locks` (vía `get_sistema_dir()`).
    Acepta `locks_dir` explícito para aislamiento determinista en tests (`tmp_path`).
    """
    if locks_dir is not None:
        return Path(locks_dir)
    return get_sistema_dir() / "_locks"


def _leer_lock_file(lock_path: Path) -> Optional[Dict[str, Any]]:
    """Lee y parsea el JSON de un archivo `.lock`. Retorna `None` si no es legible."""
    try:
        raw = lock_path.read_text(encoding="utf-8")
        if not raw.strip():
            return None
        data = json.loads(raw)
        return data if isinstance(data, dict) else None
    except Exception:
        return None


def _extraer_heartbeat_ts(info: Optional[Dict[str, Any]], lock_path: Path) -> Optional[float]:
    """Obtiene el timestamp epoch del último heartbeat (o `mtime` como fallback)."""
    if isinstance(info, dict):
        hb = info.get("heartbeat")
        if isinstance(hb, (int, float)):
            return float(hb)
        if isinstance(hb, str) and hb.strip():
            try:
                return datetime.fromisoformat(hb.strip()).timestamp()
            except Exception:
                pass
    try:
        return float(lock_path.stat().st_mtime)
    except OSError:
        return None


def _es_lock_stale(
    info: Optional[Dict[str, Any]],
    lock_path: Path,
    stale_seconds: float,
    ahora: Optional[float] = None,
) -> bool:
    """Determina si un archivo de lock está vencido (*stale*) respecto de `stale_seconds`."""
    now = time.time() if ahora is None else float(ahora)
    hb_ts = _extraer_heartbeat_ts(info, lock_path)
    if hb_ts is None:
        return True
    return (now - hb_ts) > float(stale_seconds)


class ModuleLockError(RuntimeError):
    """Error lanzado cuando otro proceso activo ya posee el lock del mismo módulo."""

    def __init__(self, info: Dict[str, Any], message: Optional[str] = None) -> None:
        self.info: Dict[str, Any] = dict(info)
        usuario = str(self.info.get("usuario") or "otro usuario")
        equipo = str(self.info.get("equipo") or "otra PC")
        tarea = str(self.info.get("tarea") or self.info.get("modulo") or "proceso en curso")
        self.resumen: str = f"Bloqueado por {usuario} en {equipo} ({tarea})"
        super().__init__(message or self.resumen)


class ModuleFileLock:
    """
    Lock distribuido por módulo basado en creación atómica de archivo (`O_CREAT | O_EXCL`),
    con hilo daemon de heartbeat y recuperación automática de locks *stale*.
    """

    def __init__(
        self,
        modulo: str,
        tarea: str = "",
        locks_dir: Optional[Path] = None,
        stale_seconds: float = DEFAULT_STALE_SECONDS,
        heartbeat_interval: float = DEFAULT_HEARTBEAT_INTERVAL,
    ) -> None:
        self.modulo: str = _sanitizar_modulo(modulo)
        self.tarea: str = str(tarea or self.modulo)
        self.locks_dir: Path = get_locks_dir(locks_dir)
        self.stale_seconds: float = float(stale_seconds)
        self.heartbeat_interval: float = max(0.05, float(heartbeat_interval))
        self.lock_path: Path = self.locks_dir / f"{self.modulo}.lock"

        self._acquired: bool = False
        self._stop_event = threading.Event()
        self._hb_thread: Optional[threading.Thread] = None
        self._write_lock = threading.Lock()
        self._info: Dict[str, Any] = {}

    @property
    def acquired(self) -> bool:
        return self._acquired

    @property
    def info(self) -> Dict[str, Any]:
        return dict(self._info)

    def _construir_payload(self, inicio_iso: str, hb_ts: float) -> Dict[str, Any]:
        return {
            "modulo": self.modulo,
            "tarea": self.tarea,
            "usuario": _usuario_actual(),
            "equipo": _equipo_actual(),
            "pid": os.getpid(),
            "inicio": inicio_iso,
            "heartbeat": hb_ts,
        }

    def acquire(self) -> "ModuleFileLock":
        """Adquiere el lock atómicamente; reemplaza locks *stale* o lanza `ModuleLockError`."""
        if self._acquired:
            return self

        self.locks_dir.mkdir(parents=True, exist_ok=True)
        flags = os.O_CREAT | os.O_EXCL | os.O_WRONLY

        for _ in range(4):
            now = time.time()
            inicio_iso = datetime.fromtimestamp(now).isoformat(timespec="seconds")
            payload = self._construir_payload(inicio_iso=inicio_iso, hb_ts=now)
            raw_bytes = json.dumps(payload, ensure_ascii=False, indent=2).encode("utf-8")

            try:
                fd = os.open(str(self.lock_path), flags)
                try:
                    os.write(fd, raw_bytes)
                finally:
                    os.close(fd)
                self._info = payload
                self._acquired = True
                self._iniciar_heartbeat()
                return self
            except FileExistsError:
                existente = _leer_lock_file(self.lock_path)
                # Si el archivo recién se creó y está vacío momentáneamente, reintentar lectura breve
                if existente is None:
                    time.sleep(0.02)
                    existente = _leer_lock_file(self.lock_path)

                if _es_lock_stale(existente, self.lock_path, self.stale_seconds):
                    try:
                        self.lock_path.unlink(missing_ok=True)
                    except OSError:
                        pass
                    continue

                info_activo = existente or {
                    "modulo": self.modulo,
                    "tarea": "proceso en curso",
                    "usuario": "otro usuario",
                    "equipo": "otra PC",
                    "pid": None,
                    "inicio": "",
                    "heartbeat": time.time(),
                }
                raise ModuleLockError(info_activo)

        # Si tras los reintentos sigue tomado por otro proceso vivo, informar bloqueo
        existente_final = _leer_lock_file(self.lock_path) or {
            "modulo": self.modulo,
            "tarea": "proceso en curso",
            "usuario": "otro usuario",
            "equipo": "otra PC",
            "pid": None,
            "inicio": "",
            "heartbeat": time.time(),
        }
        raise ModuleLockError(existente_final)

    def _iniciar_heartbeat(self) -> None:
        self._stop_event.clear()

        def _loop() -> None:
            while not self._stop_event.wait(self.heartbeat_interval):
                if not self._acquired or self._stop_event.is_set():
                    break
                self._actualizar_heartbeat()

        self._hb_thread = threading.Thread(
            target=_loop,
            name=f"sr-lock-hb-{self.modulo}",
            daemon=True,
        )
        self._hb_thread.start()

    def _actualizar_heartbeat(self) -> None:
        with self._write_lock:
            if not self._acquired or self._stop_event.is_set():
                return
            self._info["heartbeat"] = time.time()
            raw_text = json.dumps(self._info, ensure_ascii=False, indent=2)
            tmp_path = self.lock_path.with_name(
                f".{self.lock_path.name}.{os.getpid()}.tmp"
            )
            try:
                tmp_path.write_text(raw_text, encoding="utf-8")
                os.replace(str(tmp_path), str(self.lock_path))
            except OSError:
                try:
                    tmp_path.unlink(missing_ok=True)
                except OSError:
                    pass

    def release(self) -> None:
        """Detiene el heartbeat y elimina el archivo de lock si pertenece a esta instancia."""
        if not self._acquired:
            return

        self._stop_event.set()
        if self._hb_thread is not None and self._hb_thread.is_alive():
            self._hb_thread.join(timeout=1.5)
        self._hb_thread = None

        with self._write_lock:
            self._acquired = False
            try:
                actual = _leer_lock_file(self.lock_path)
                # Borrar solo si el lock sigue siendo nuestro (o está corrupto/vacío)
                if actual is None or (
                    actual.get("pid") == self._info.get("pid")
                    and actual.get("inicio") == self._info.get("inicio")
                ):
                    self.lock_path.unlink(missing_ok=True)
            except OSError:
                pass

    def __enter__(self) -> "ModuleFileLock":
        return self.acquire()

    def __exit__(self, exc_type: Any, exc_val: Any, exc_tb: Any) -> None:
        self.release()


def listar_locks_activos(
    locks_dir: Optional[Path] = None,
    stale_seconds: float = DEFAULT_STALE_SECONDS,
) -> List[Dict[str, Any]]:
    """
    Lista todos los locks activos (no *stale*) presentes en `locks_dir`.

    Nunca crea carpetas ni modifica archivos en disco.
    """
    base = get_locks_dir(locks_dir)
    if not base.exists() or not base.is_dir():
        return []

    ahora = time.time()
    activos: List[Dict[str, Any]] = []
    for lock_file in sorted(base.glob("*.lock")):
        info = _leer_lock_file(lock_file)
        if info is None:
            continue
        if _es_lock_stale(info, lock_file, stale_seconds=stale_seconds, ahora=ahora):
            continue
        activos.append(
            {
                "modulo": str(info.get("modulo") or lock_file.stem),
                "tarea": str(info.get("tarea") or info.get("modulo") or lock_file.stem),
                "usuario": str(info.get("usuario") or "desconocido"),
                "equipo": str(info.get("equipo") or "desconocido"),
                "pid": info.get("pid"),
                "inicio": str(info.get("inicio") or ""),
                "heartbeat": info.get("heartbeat"),
            }
        )
    return activos
