"""
SR BackOffice Suite — Pestaña 07: Conversor de Etiquetas ZPL (ML Full 3 Columnas).
"""

from __future__ import annotations

import base64
from typing import Any, Callable, Dict

from sr_backoffice.core.paths import get_path
from sr_backoffice.gui.components.fs_actions import abrir_path_so
from sr_backoffice.services import cargar_modulo_servicio, ejecutar_servicio


def construir_tab_etiquetas_zpl(
    state: Dict[str, Any],
    ejecutar_tarea: Callable[..., Any],
    log_console_ref: Dict[str, Any],
) -> None:
    """Construye el panel del Conversor de Etiquetas ZPL (2 → 3 columnas 29x20mm)."""
    from nicegui import ui

    _ = log_console_ref

    ui.label("Formateador de Etiquetas ML Full (3 Columnas 29x20mm):").classes(
        "text-sm font-bold text-violet-300 mt-1"
    )

    with ui.card().classes(
        "bg-slate-900 border border-slate-800 p-5 rounded-2xl flex flex-col gap-4 hover:border-violet-600 transition-all shadow-md"
    ):
        with ui.column().classes("gap-1"):
            ui.label("🏷️ Formatear ZPL a 3 Columnas").classes("font-bold text-slate-100 text-base")
            ui.label(
                "Convierte el archivo ZPL descargado de Mercado Libre a formato térmico 29x20mm con 3 líneas de título y código universal"
            ).classes("text-xs text-slate-400")

        mod_etiq = cargar_modulo_servicio("sr_backoffice.etiquetas_zpl.formateador_zpl")
        files_etiq = mod_etiq.buscar_archivos_etiquetas_entrada()
        opc_etiq = {str(f): f.name for f in files_etiq} if files_etiq else {}
        if files_etiq and not state.get("etiqueta_sel"):
            state["etiqueta_sel"] = str(files_etiq[0])

        with ui.row().classes("w-full items-center gap-3"):
            ui.label("Archivo ZPL Origen:").classes("text-xs font-semibold text-slate-300")
            sel_etiq = ui.select(
                options=opc_etiq,
                value=state.get("etiqueta_sel"),
                on_change=lambda e: state.update({"etiqueta_sel": e.value}),
            ).props("dense options-dense dark Outlined").classes("flex-1 text-xs")

            def refrescar_etiquetas() -> None:
                nuevos = mod_etiq.buscar_archivos_etiquetas_entrada()
                opc_n = {str(f): f.name for f in nuevos} if nuevos else {}
                sel_etiq.options = opc_n
                if state.get("etiqueta_sel") not in opc_n:
                    sel_etiq.value = str(nuevos[0]) if nuevos else None
                    state["etiqueta_sel"] = sel_etiq.value
                sel_etiq.update()

            ui.button(icon="refresh", on_click=refrescar_etiquetas).props(
                "outline dark color=teal dense"
            ).tooltip("Refrescar archivos ZPL de entrada")

        preview_img_box = ui.column().classes(
            "w-full items-center justify-center p-3 bg-slate-950 rounded-xl border border-slate-800 min-h-[120px]"
        )
        with preview_img_box:
            ui.label("Vista Previa de la Etiqueta Formateada").classes(
                "text-xs text-slate-500 italic"
            )

        def run_formatear_etiquetas() -> bool:
            res = ejecutar_servicio("etiquetas.formatear", state.get("etiqueta_sel"))
            if res and res.get("zpl_content"):
                img_bytes = mod_etiq.renderizar_etiquetas_png(res["zpl_content"])
                if img_bytes:
                    b64_str = base64.b64encode(img_bytes).decode("utf-8")
                    preview_img_box.clear()
                    with preview_img_box:
                        ui.image(f"data:image/png;base64,{b64_str}").classes(
                            "max-w-full rounded-lg shadow-lg border border-slate-700"
                        )
                        ui.label(
                            f"✔ Generado: {res['fecha_tag']} - Etiquetas ML Formateadas.txt ({res['total_etiquetas']} etiquetas)"
                        ).classes("text-xs text-teal-400 font-bold mt-2")
                return True
            return False

        ui.button(
            "Formatear Etiquetas a 3 Columnas",
            icon="play_arrow",
            on_click=lambda: ejecutar_tarea("Formatear Etiquetas ML", run_formatear_etiquetas),
        ).props("dark color=primary").classes("w-full mt-2 text-sm font-bold")

        with ui.row().classes("w-full gap-2"):
            ui.button(
                "Abrir Entrada ZPL",
                icon="folder",
                on_click=lambda: abrir_path_so(
                    get_path("etiquetas_zpl", "1_Entrada"), True, ui.notify
                ),
            ).props("outline dark color=teal dense").classes("text-xs")
            ui.button(
                "Abrir Resultados ZPL",
                icon="folder_special",
                on_click=lambda: abrir_path_so(
                    get_path("etiquetas_zpl", "2_Resultados"), True, ui.notify
                ),
            ).props("outline dark color=amber dense").classes("text-xs")
