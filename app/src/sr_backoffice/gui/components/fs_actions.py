"""
SR BackOffice Suite — Acciones sobre el Sistema de Archivos del SO.
"""

from __future__ import annotations

import os
from pathlib import Path
from typing import Any, Callable, Optional


def abrir_path_so(
    ruta: Path,
    es_dir: bool = True,
    notify_fn: Optional[Callable[..., Any]] = None,
) -> None:
    """Abre un archivo o carpeta en el Explorador del SO con creación segura si es directorio."""
    if es_dir:
        ruta.mkdir(parents=True, exist_ok=True)
    elif not ruta.exists():
        if notify_fn:
            notify_fn(f"Aún no existe el archivo: {ruta.name}", type="warning")
        return

    if hasattr(os, "startfile"):
        os.startfile(str(ruta))
    elif notify_fn:
        notify_fn(f"Ruta: {ruta}", type="info")
