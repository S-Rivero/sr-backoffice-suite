"""
SR BackOffice Suite — Pestaña 02: Conciliaciones MP, Tiendas y Envíos.
"""

from __future__ import annotations

from typing import Any, Callable, Dict

from sr_backoffice.core.paths import get_path
from sr_backoffice.gui.components.fs_actions import abrir_path_so
from sr_backoffice.services import ejecutar_servicio


def construir_tab_mp(
    state: Dict[str, Any],
    ejecutar_tarea: Callable[..., Any],
    log_console_ref: Dict[str, Any],
) -> None:
    """Construye el panel de Conciliaciones MP (Tiendas, Billetera MP, Envíos, Visa Varios y Preparadores)."""
    from nicegui import ui

    _ = log_console_ref

    with ui.row().classes(
        "w-full items-center gap-6 bg-slate-900/60 p-4 rounded-2xl border border-slate-800"
    ):
        ui.checkbox(
            "Omitir facturas canceladas",
            value=state["ignorar_facturas"],
            on_change=lambda e: state.update({"ignorar_facturas": e.value}),
        ).props("dark dense")
        ui.checkbox(
            "Omitir movimientos MP cancelados",
            value=state["ignorar_movs"],
            on_change=lambda e: state.update({"ignorar_movs": e.value}),
        ).props("dark dense")

    ui.label("Orquestadores Principales:").classes("text-sm font-bold text-violet-300 mt-1")
    with ui.grid().classes("w-full grid-cols-1 md:grid-cols-2 gap-3"):

        # 1. Conciliar Tiendas
        with ui.card().classes(
            "bg-slate-900 border border-slate-800 p-4 rounded-2xl flex flex-col justify-between hover:border-violet-600 transition-all shadow-md"
        ):
            with ui.column().classes("gap-1"):
                ui.label("🛒 Conciliar Tiendas E-Commerce").classes(
                    "font-bold text-slate-100 text-sm"
                )
                ui.label("Matcheo contable Tiendas (Facturas Externas, Facturas A, Pago Nube) vs MP").classes(
                    "text-xs text-slate-400"
                )

            def run_tiendas() -> Any:
                ign_f = "1" if state["ignorar_facturas"] else "0"
                ign_m = "1" if state["ignorar_movs"] else "0"
                return ejecutar_servicio("mp.tiendas", state["mes"], state["anio"], ign_f, ign_m)

            ui.button(
                "Ejecutar Tiendas",
                icon="play_arrow",
                on_click=lambda: ejecutar_tarea("Conciliación Tiendas", run_tiendas),
            ).props("dark color=primary dense").classes("w-full mt-3 text-xs font-semibold")

        # 2. Conciliar Billetera MP
        with ui.card().classes(
            "bg-slate-900 border border-slate-800 p-4 rounded-2xl flex flex-col justify-between hover:border-violet-600 transition-all shadow-md"
        ):
            with ui.column().classes("gap-1"):
                ui.label("🏬 Conciliar Billetera MP / Carteras").classes("font-bold text-slate-100 text-sm")
                ui.label("Matcheo de carteras bancarias contra MP").classes(
                    "text-xs text-slate-400"
                )

            def run_billetera() -> Any:
                return ejecutar_servicio("mp.billetera", state["mes"], state["anio"])

            ui.button(
                "Ejecutar Billetera MP",
                icon="play_arrow",
                on_click=lambda: ejecutar_tarea("Conciliación Billetera MP", run_billetera),
            ).props("dark color=primary dense").classes("w-full mt-3 text-xs font-semibold")

        # 3. Conciliar Envíos
        with ui.card().classes(
            "bg-slate-900 border border-slate-800 p-4 rounded-2xl flex flex-col justify-between hover:border-violet-600 transition-all shadow-md"
        ):
            with ui.column().classes("gap-1"):
                ui.label("🚚 Conciliar Envíos Andreani").classes("font-bold text-slate-100 text-sm")
                ui.label("Fletes Andreani con extractos Visa y Mercado Pago").classes(
                    "text-xs text-slate-400"
                )

            def run_envios() -> Any:
                return ejecutar_servicio("mp.envios", state["mes"], state["anio"])

            ui.button(
                "Ejecutar Envíos",
                icon="play_arrow",
                on_click=lambda: ejecutar_tarea("Conciliación Envíos", run_envios),
            ).props("dark color=primary dense").classes("w-full mt-3 text-xs font-semibold")

        # 4. Visa Varios
        with ui.card().classes(
            "bg-slate-900 border border-slate-800 p-4 rounded-2xl flex flex-col justify-between hover:border-violet-600 transition-all shadow-md"
        ):
            with ui.column().classes("gap-1"):
                ui.label("💳 Conciliar Visa Varios").classes("font-bold text-slate-100 text-sm")
                ui.label("Transferencias contra extractos Visa").classes("text-xs text-slate-400")

            def run_visa_varios() -> Any:
                return ejecutar_servicio("mp.visa_varios", state["mes"], state["anio"])

            ui.button(
                "Ejecutar Visa Varios",
                icon="play_arrow",
                on_click=lambda: ejecutar_tarea("Conciliación Visa Varios", run_visa_varios),
            ).props("dark color=primary dense").classes("w-full mt-3 text-xs font-semibold")

        # 5. Mapeo CFinal (deshabilitado — destino en revisión F3/F4)
        with ui.card().classes(
            "bg-slate-900/60 border border-slate-800 p-4 rounded-2xl flex flex-col justify-between shadow-md col-span-1 md:col-span-2 opacity-75"
        ):
            with ui.row().classes("w-full items-center justify-between"):
                with ui.column().classes("gap-1"):
                    ui.label("📄 Mapear CFinal (En revisión F3/F4)").classes(
                        "font-bold text-slate-300 text-sm"
                    )
                    ui.label(
                        "Flujo histórico deshabilitado temporalmente; su destino definitivo se define en F3/F4."
                    ).classes("text-xs text-slate-500")
                ui.badge("DESHABILITADO", color="grey").classes("text-[10px]")
            ui.button("Mapear CFinal (No disponible)", icon="block").props(
                "outline dark color=grey dense disable"
            ).classes("w-full mt-3 text-xs font-semibold")

    # Preparadores Individuales
    ui.label("Preparadores e Insumos Individuales:").classes(
        "text-sm font-bold text-teal-300 mt-3"
    )
    with ui.grid().classes("w-full grid-cols-2 gap-2"):

        def run_prep_comp() -> Any:
            return ejecutar_servicio(
                "mp.prep_comprobantes", state["mes"], state["anio"], state["ignorar_facturas"]
            )

        ui.button(
            "1. Preparar Pendientes",
            icon="inventory",
            on_click=lambda: ejecutar_tarea("Preparar Pendientes", run_prep_comp),
        ).props("outline dark color=teal dense").classes("text-xs p-2")

        def run_prep_mp() -> Any:
            return ejecutar_servicio(
                "mp.prep_movimientos", state["mes"], state["anio"], state["ignorar_movs"]
            )

        ui.button(
            "2. Preparar Mercado Pago",
            icon="receipt_long",
            on_click=lambda: ejecutar_tarea("Preparar Mercado Pago", run_prep_mp),
        ).props("outline dark color=teal dense").classes("text-xs p-2")

        def run_prep_cart() -> Any:
            return ejecutar_servicio("mp.prep_carteras", state["mes"], state["anio"])

        ui.button(
            "3. Preparar Carteras",
            icon="account_balance",
            on_click=lambda: ejecutar_tarea("Preparar Carteras", run_prep_cart),
        ).props("outline dark color=teal dense").classes("text-xs p-2")

        def run_prep_visa() -> Any:
            return ejecutar_servicio("mp.prep_visa", state["mes"], state["anio"])

        ui.button(
            "4. Preparar Extractos Visa",
            icon="credit_card",
            on_click=lambda: ejecutar_tarea("Preparar Extractos Visa", run_prep_visa),
        ).props("outline dark color=teal dense").classes("text-xs p-2")

        def run_prep_canc() -> Any:
            return ejecutar_servicio("mp.prep_cancelados", state["mes"], state["anio"])

        ui.button(
            "5. Preparar Cancelados",
            icon="cancel",
            on_click=lambda: ejecutar_tarea("Preparar Cancelados", run_prep_canc),
        ).props("outline dark color=teal dense").classes("text-xs p-2 col-span-2")

    # Accesos rápidos del módulo MP
    with ui.row().classes("w-full gap-2 mt-1"):
        ui.button(
            "Abrir Entrada MP",
            icon="folder",
            on_click=lambda: abrir_path_so(
                get_path("conciliaciones_mp", "1_Entrada"), True, ui.notify
            ),
        ).props("outline dark color=teal dense").classes("text-xs")
        ui.button(
            "Abrir Resultados MP",
            icon="folder_special",
            on_click=lambda: abrir_path_so(
                get_path("conciliaciones_mp", "2_Resultados"), True, ui.notify
            ),
        ).props("outline dark color=amber dense").classes("text-xs")
