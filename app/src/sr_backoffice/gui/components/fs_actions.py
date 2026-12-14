"""
SR BackOffice Suite — Acciones sobre el Sistema de Archivos del SO.
"""

from __future__ import annotations

import os
import subprocess
import sys
from pathlib import Path
from typing import Any, Callable, Optional


def _habilitar_foreground_windows() -> None:
    """Permite que el proceso hijo del Explorador pase a primer plano en Windows."""
    if sys.platform != "win32":
        return
    try:
        import ctypes

        # ASFW_ANY = -1 (permite a cualquier proceso subsecuente tomar foco)
        ctypes.windll.user32.AllowSetForegroundWindow(-1)
    except Exception:
        pass


def abrir_path_so(
    ruta: Path,
    es_dir: bool = True,
    notify_fn: Optional[Callable[..., Any]] = None,
) -> None:
    """Abre un archivo o carpeta en el Explorador del SO (en primer plano en Windows)."""
    if es_dir:
        ruta.mkdir(parents=True, exist_ok=True)
    elif not ruta.exists():
        if notify_fn:
            notify_fn(f"Aún no existe el archivo: {ruta.name}", type="warning")
        return

    if sys.platform == "win32":
        _habilitar_foreground_windows()
        if es_dir:
            try:
                subprocess.Popen(["explorer", str(ruta)])
                return
            except Exception:
                pass

    if hasattr(os, "startfile"):
        os.startfile(str(ruta))
    elif notify_fn:
        notify_fn(f"Ruta: {ruta}", type="info")
