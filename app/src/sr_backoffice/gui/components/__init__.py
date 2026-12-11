"""SR BackOffice Suite — Componentes reutilizables de la interfaz NiceGUI."""

from __future__ import annotations

from sr_backoffice.gui.components.config_dialogs import (
    abrir_dialogo_mover_modulo,
    abrir_dialogo_renombrar_modulo,
)
from sr_backoffice.gui.components.console import (
    construir_panel_consola,
    crear_ejecutor_tareas,
)
from sr_backoffice.gui.components.fs_actions import abrir_path_so
from sr_backoffice.gui.components.header import construir_cabecera

__all__ = [
    "abrir_dialogo_mover_modulo",
    "abrir_dialogo_renombrar_modulo",
    "abrir_path_so",
    "construir_cabecera",
    "construir_panel_consola",
    "crear_ejecutor_tareas",
]
