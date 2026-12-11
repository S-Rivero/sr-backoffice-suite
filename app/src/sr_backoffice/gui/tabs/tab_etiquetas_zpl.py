"""
SR BackOffice Suite — Pestaña 07: Conversor de Etiquetas ZPL (ML Full 3 Columnas).
"""

from __future__ import annotations

import base64
from typing import Any, Callable, Dict

from sr_backoffice.core.paths import get_path
from sr_backoffice.gui.components.fs_actions import abrir_path_so
from sr_backoffice.gui.components.ui_kit import empty_state, page_header, section_card
from sr_backoffice.services import cargar_modulo_servicio, ejecutar_servicio


def construir_tab_etiquetas_zpl(
    state: Dict[str, Any],
    ejecutar_tarea: Callable[..., Any],
    log_console_ref: Dict[str, Any],
) -> None:
    """Construye el panel del Conversor de Etiquetas ZPL (2 → 3 columnas 29x20mm)."""
    from nicegui import ui

    _ = log_console_ref

    page_header(
        emoji="📦",
        titulo="Conversor de Etiquetas ZPL",
        subtitulo=(
            "Convierte archivos ZPL descargados de Mercado Libre Full a formato térmico "
            "29x20mm en 3 columnas con 3 líneas de título y código universal."
        ),
        periodo_badge=("Sin período", "muted"),
        folder_buttons=[
            (
                "Entrada ZPL",
                "folder_open",
                lambda: abrir_path_so(
                    get_path("etiquetas_zpl", "1_Entrada"), True, ui.notify
                ),
            ),
            (
                "Resultados ZPL",
                "folder_special",
                lambda: abrir_path_so(
                    get_path("etiquetas_zpl", "2_Resultados"), True, ui.notify
                ),
            ),
        ],
    )

    with section_card():
        with ui.column().classes("gap-0.5"):
            ui.label("🏷️ Formatear ZPL a 3 Columnas (29x20mm)").classes(
                "font-bold sr-heading text-sm"
            )
            ui.label(
                "Seleccioná un archivo ZPL de la carpeta de entrada para formatear y previsualizar."
            ).classes("text-xs sr-muted")

        mod_etiq = cargar_modulo_servicio("sr_backoffice.etiquetas_zpl.formateador_zpl")
        files_etiq = mod_etiq.buscar_archivos_etiquetas_entrada()
        opc_etiq = {str(f): f.name for f in files_etiq} if files_etiq else {}
        if files_etiq and not state.get("etiqueta_sel"):
            state["etiqueta_sel"] = str(files_etiq[0])

        with ui.row().classes("w-full items-center gap-3"):
            ui.label("Archivo ZPL Origen:").classes("text-xs font-semibold sr-muted")
            sel_etiq = ui.select(
                options=opc_etiq,
                value=state.get("etiqueta_sel"),
                on_change=lambda e: state.update({"etiqueta_sel": e.value}),
            ).props("dense options-dense outlined").classes("flex-1 text-xs")

            def refrescar_etiquetas() -> None:
                nuevos = mod_etiq.buscar_archivos_etiquetas_entrada()
                opc_n = {str(f): f.name for f in nuevos} if nuevos else {}
                sel_etiq.options = opc_n
                if state.get("etiqueta_sel") not in opc_n:
                    sel_etiq.value = str(nuevos[0]) if nuevos else None
                    state["etiqueta_sel"] = sel_etiq.value
                sel_etiq.update()

            ui.button(icon="refresh", on_click=refrescar_etiquetas).props(
                "outline dense"
            ).classes("sr-border sr-text").tooltip("Refrescar archivos ZPL de entrada")

        preview_img_box = ui.column().classes("w-full items-center justify-center")
        with preview_img_box:
            empty_state(
                icono="qr_code_2",
                titulo="Vista Previa de la Etiqueta Formateada",
                descripcion=(
                    "Cargá un archivo .txt/.zpl en 1_Entrada y ejecutá el formateo para "
                    "previsualizar la etiqueta térmica renderizada aquí."
                ),
            )

        def run_formatear_etiquetas() -> bool:
            res = ejecutar_servicio("etiquetas.formatear", state.get("etiqueta_sel"))
            if res and res.get("zpl_content"):
                img_bytes = mod_etiq.renderizar_etiquetas_png(res["zpl_content"])
                if img_bytes:
                    b64_str = base64.b64encode(img_bytes).decode("utf-8")
                    preview_img_box.clear()
                    with preview_img_box:
                        with ui.column().classes(
                            "w-full items-center justify-center p-4 sr-card-alt gap-2"
                        ):
                            ui.image(f"data:image/png;base64,{b64_str}").classes(
                                "max-w-full rounded-lg shadow-md border sr-border"
                            )
                            ui.label(
                                f"✔ Generado: {res['fecha_tag']} - Etiquetas ML Formateadas.txt ({res['total_etiquetas']} etiquetas)"
                            ).classes("text-xs sr-primary-text font-bold")
                return True
            return False

        ui.button(
            "Formatear Etiquetas a 3 Columnas",
            icon="play_arrow",
            on_click=lambda: ejecutar_tarea("Formatear Etiquetas ML", run_formatear_etiquetas),
        ).props("color=primary no-caps").classes("w-full mt-1 text-sm font-bold")
