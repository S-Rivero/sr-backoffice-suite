"""
SR BackOffice Suite — Shim de retrocompatibilidad para `sr_backoffice.gui.gui_app`.

Delegado íntegramente a `sr_backoffice.gui.app` (arquitectura modular S2).
"""

from __future__ import annotations

import sys

from sr_backoffice.gui.app import (
    APP_SUBTITLE,
    APP_TITLE,
    MODULOS_DESTINO_GUI,
    construir_interfaz,
    ejecutar_diagnostico,
    main,
)

__all__ = [
    "APP_SUBTITLE",
    "APP_TITLE",
    "MODULOS_DESTINO_GUI",
    "construir_interfaz",
    "ejecutar_diagnostico",
    "main",
]

if __name__ in {"__main__", "__mp_main__"}:
    rc = main()
    if rc:
        sys.exit(rc)
