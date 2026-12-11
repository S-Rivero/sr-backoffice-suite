"""
SR BackOffice Suite — Entrypoint Principal de la Interfaz Gráfica (NiceGUI 3.16+).

Uso CLI:
  - Arranque estándar (escritorio nativo con fallback navegador):
      python -m sr_backoffice.gui.app
  - Diagnóstico determinista (sin levantar servidor):
      python -m sr_backoffice.gui.app --check
  - Arranque web headless en puerto específico:
      python -m sr_backoffice.gui.app --port 8099 --no-browser
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

_DIR_SRC = Path(__file__).resolve().parents[2]
if str(_DIR_SRC) not in sys.path:
    sys.path.insert(0, str(_DIR_SRC))

from sr_backoffice.core.paths import listar_modulos  # noqa: E402
from sr_backoffice.gui.components import (  # noqa: E402
    construir_cabecera,
    construir_panel_consola,
    crear_ejecutor_tareas,
)
from sr_backoffice.gui.scanners import (  # noqa: E402
    MODULOS_DESTINO_GUI,
    ejecutar_diagnostico,
)
from sr_backoffice.gui.state import (  # noqa: E402
    APP_SUBTITLE,
    APP_TITLE,
    crear_estado_inicial,
)
from sr_backoffice.gui.tabs import TAB_BUILDERS, construir_tab_config  # noqa: E402

__all__ = [
    "APP_SUBTITLE",
    "APP_TITLE",
    "MODULOS_DESTINO_GUI",
    "TAB_BUILDERS",
    "construir_interfaz",
    "ejecutar_diagnostico",
    "main",
]


def construir_interfaz() -> None:
    """Construye el árbol completo de widgets NiceGUI dentro del contexto root."""
    from nicegui import ui

    ui.colors(
        primary="#7c3aed",
        secondary="#0d9488",
        accent="#f59e0b",
        dark="#0f172a",
        positive="#10b981",
        negative="#ef4444",
    )
    ui.query("body").style(
        "background-color: #0f172a; color: #f8fafc; font-family: Inter, Roboto, sans-serif;"
    )

    state = crear_estado_inicial()
    log_console_ref: Dict[str, Any] = {"log": None, "spinner": None}
    ejecutar_tarea = crear_ejecutor_tareas(state, log_console_ref)

    construir_cabecera(state)

    modulos_gui = listar_modulos(orden="gui", solo_habilitados=True)

    with ui.column().classes("w-full p-6 max-w-[1600px] mx-auto gap-6"):
        tabs_registrados: List[Tuple[Dict[str, Any], Any]] = []
        with ui.tabs().classes("w-full border-b border-slate-800 text-slate-300") as tabs:
            for mod_info in modulos_gui:
                slug = mod_info["slug"]
                if slug not in TAB_BUILDERS:
                    continue
                tab_widget = ui.tab(mod_info["tab_gui"], icon=mod_info["icono_gui"])
                tabs_registrados.append((mod_info, tab_widget))
            tab_cfg = ui.tab("Configuración & Rutas", icon="settings")

        primer_tab = tabs_registrados[0][1] if tabs_registrados else tab_cfg

        with ui.row().classes("w-full gap-6 items-start"):
            with ui.column().classes("w-full lg:w-[55%] gap-4"):
                with ui.tab_panels(tabs, value=primer_tab).classes("w-full bg-transparent p-0"):
                    for mod_info, tab_widget in tabs_registrados:
                        builder = TAB_BUILDERS[mod_info["slug"]]
                        with ui.tab_panel(tab_widget).classes("p-0 gap-4"):
                            builder(state, ejecutar_tarea, log_console_ref)

                    with ui.tab_panel(tab_cfg).classes("p-0 gap-4"):
                        construir_tab_config(state, ejecutar_tarea, log_console_ref)

            construir_panel_consola(log_console_ref)


def _parse_args(argv: Optional[List[str]] = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=f"{APP_TITLE} — Lanzador GUI")
    parser.add_argument(
        "--check",
        action="store_true",
        help="Ejecuta validación determinista de imports de módulos instalados, rutas y escaneadores sin levantar servidor.",
    )
    parser.add_argument(
        "--port",
        type=int,
        default=None,
        help="Puerto HTTP para ejecutar en modo servidor web (ej. 8099).",
    )
    parser.add_argument(
        "--no-browser",
        action="store_true",
        help="Inicia servidor web en segundo plano sin abrir ventana nativa ni navegador.",
    )
    parser.add_argument(
        "--host",
        type=str,
        default="127.0.0.1",
        help="Host de enlace en modo web (default: 127.0.0.1).",
    )
    return parser.parse_args(argv)


def main(argv: Optional[List[str]] = None) -> int:
    args = _parse_args(argv)

    if args.check:
        return ejecutar_diagnostico()

    from nicegui import ui

    if args.no_browser or args.port is not None:
        port_eff = args.port or 8080
        ui.run(
            root=construir_interfaz,
            native=False,
            host=args.host,
            port=port_eff,
            show=not args.no_browser,
            title=APP_TITLE,
            reload=False,
        )
        return 0

    try:
        ui.run(
            root=construir_interfaz,
            native=True,
            window_size=(1440, 900),
            title=APP_TITLE,
            reload=False,
        )
    except Exception as exc:
        print(f"[AVISO] Falló inicio nativo, iniciando en modo navegador local: {exc}")
        ui.run(
            root=construir_interfaz,
            native=False,
            port=8080,
            title=APP_TITLE,
            reload=False,
        )
    return 0


if __name__ in {"__main__", "__mp_main__"}:
    rc = main()
    if rc:
        sys.exit(rc)
