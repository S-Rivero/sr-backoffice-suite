"""
SR BackOffice Suite — Cabecera Principal y Selector Global de Período.
"""

from __future__ import annotations

from typing import Any, Dict

from sr_backoffice.gui.state import (
    APP_SUBTITLE,
    APP_TITLE,
    OPCIONES_ANIO,
    OPCIONES_MES,
)


def construir_cabecera(state: Dict[str, Any]) -> None:
    """Construye la cabecera superior con branding base y selector global de período."""
    from nicegui import ui

    with ui.header().classes(
        "bg-slate-900 border-b border-slate-800 px-6 py-3 items-center justify-between shadow-md"
    ):
        with ui.row().classes("items-center gap-3"):
            ui.icon("space_dashboard", size="32px", color="primary")
            with ui.column().classes("gap-0"):
                ui.label(APP_TITLE).classes(
                    "text-xl font-extrabold tracking-wider text-violet-400"
                )
                ui.label(APP_SUBTITLE).classes("text-xs text-slate-400")

        with ui.row().classes(
            "items-center gap-4 bg-slate-800/80 px-4 py-2 rounded-xl border border-slate-700"
        ):
            ui.icon("calendar_month", size="20px", color="teal")
            ui.label("Período:").classes("text-sm font-semibold text-slate-300")

            ui.select(
                options=OPCIONES_MES,
                value=state["mes"],
                on_change=lambda e: state.update({"mes": e.value}),
            ).props("dense options-dense dark Outlined").classes("w-24 text-sm")

            ui.select(
                options=OPCIONES_ANIO,
                value=state["anio"],
                on_change=lambda e: state.update({"anio": e.value}),
            ).props("dense options-dense dark Outlined").classes("w-28 text-sm")
