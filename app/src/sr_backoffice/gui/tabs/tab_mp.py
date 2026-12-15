"""
SR BackOffice Suite — Pestaña 02: Conciliaciones MP, Tiendas y Envíos.
"""

from __future__ import annotations

from typing import Any, Callable, Dict

from sr_backoffice.core.paths import get_path
from sr_backoffice.gui.components.fs_actions import abrir_path_so
from sr_backoffice.gui.components.ui_kit import page_header, section_card, status_badge
from sr_backoffice.gui.components.upload_modal import abrir_modal_carga
from sr_backoffice.services import ejecutar_servicio


def construir_tab_mp(
    state: Dict[str, Any],
    ejecutar_tarea: Callable[..., Any],
    log_console_ref: Dict[str, Any],
) -> None:
    """Construye el panel de Conciliaciones MP (Tiendas, Billetera MP, Envíos, Visa Varios y Preparadores)."""
    from nicegui import ui

    def _abrir_carga_rapida_mp() -> None:
        subcarpetas_mp = {
            "Reportes Mercado Pago (reportes_mp)": get_path("conciliaciones_mp", "1_Entrada/reportes_mp"),
            "Pago Nube (pago_nube)": get_path("conciliaciones_mp", "1_Entrada/pago_nube"),
            "PDFs Visa (pdfs_visa)": get_path("conciliaciones_mp", "1_Entrada/pdfs_visa"),
            "Movimientos Carteras (movs_carteras)": get_path("conciliaciones_mp", "1_Entrada/movs_carteras"),
            "Comprobantes Pendientes (comprobantes_pendientes)": get_path("conciliaciones_mp", "1_Entrada/comprobantes_pendientes"),
            "Cancelados (cancelados)": get_path("conciliaciones_mp", "1_Entrada/cancelados"),
            "Facturas A Tiendas (facturas_a_tiendas)": get_path("conciliaciones_mp", "1_Entrada/facturas_a_tiendas"),
            "Facturas Externas (facturas_externas)": get_path("conciliaciones_mp", "1_Entrada/facturas_externas"),
        }
        abrir_modal_carga(
            titulo="Cargar Insumos — Conciliaciones MP",
            destino_dir=get_path("conciliaciones_mp", "1_Entrada/reportes_mp"),
            prefijo_fijo=None,
            extensiones=[".xlsx", ".xls", ".csv", ".pdf"],
            multiple=True,
            descripcion="Elegí la subcarpeta de 1_Entrada/ y arrastrá uno o más archivos.",
            log_console_ref=log_console_ref,
            selector_destino=subcarpetas_mp,
        )

    hdr_refs = page_header(
        emoji="💳",
        titulo="Conciliaciones MP, Tiendas y Envíos",
        subtitulo=(
            "Orquestadores contables para Tiendas E-Commerce, Billetera MP/Carteras, "
            "Envíos Andreani, Visa Varios y preparadores individuales."
        ),
        periodo_badge=(f"Período Global: {state['mes']}/{state['anio']}", "primary"),
        folder_buttons=[
            ("+ Cargar insumos", "upload_file", _abrir_carga_rapida_mp),
            (
                "Entrada",
                "folder_open",
                lambda: abrir_path_so(
                    get_path("conciliaciones_mp", "1_Entrada"), True, ui.notify
                ),
            ),
            (
                "Resultados",
                "folder_special",
                lambda: abrir_path_so(
                    get_path("conciliaciones_mp", "2_Resultados"), True, ui.notify
                ),
            ),
        ],
    )
    badge_per = hdr_refs.get("periodo_badge")
    if badge_per is not None:
        log_console_ref.setdefault("on_periodo_change", []).append(
            lambda m, a, b=badge_per: setattr(b, "text", f"Período Global: {m}/{a}")
        )

    # Opciones de exclusión de cancelados
    with ui.row().classes("w-full items-center gap-6 sr-card-alt px-4 py-3 flex-wrap"):
        ui.checkbox(
            "Omitir facturas canceladas",
            value=state["ignorar_facturas"],
            on_change=lambda e: state.update({"ignorar_facturas": e.value}),
        ).props("dense").classes("text-xs sr-text")
        ui.checkbox(
            "Omitir movimientos MP cancelados",
            value=state["ignorar_movs"],
            on_change=lambda e: state.update({"ignorar_movs": e.value}),
        ).props("dense").classes("text-xs sr-text")

    ui.label("Orquestadores Principales").classes("text-xs font-bold uppercase tracking-wider sr-muted mt-1")
    with ui.grid().classes("w-full grid-cols-1 md:grid-cols-2 gap-3"):

        # 1. Conciliar Tiendas
        with section_card("p-4 justify-between"):
            with ui.column().classes("gap-1"):
                ui.label("🛒 Conciliar Tiendas E-Commerce").classes(
                    "font-bold sr-heading text-sm"
                )
                ui.label(
                    "Matcheo contable Tiendas (Facturas Externas, Facturas A, Pago Nube) vs MP"
                ).classes("text-xs sr-muted")

            def run_tiendas() -> Any:
                ign_f = "1" if state["ignorar_facturas"] else "0"
                ign_m = "1" if state["ignorar_movs"] else "0"
                return ejecutar_servicio("mp.tiendas", state["mes"], state["anio"], ign_f, ign_m)

            ui.button(
                "Ejecutar Tiendas",
                icon="play_arrow",
                on_click=lambda: ejecutar_tarea("Conciliación Tiendas", run_tiendas),
            ).props("color=primary dense no-caps").classes("w-full mt-2 text-xs font-semibold")

        # 2. Conciliar Billetera MP
        with section_card("p-4 justify-between"):
            with ui.column().classes("gap-1"):
                ui.label("🏬 Conciliar Billetera MP / Carteras").classes(
                    "font-bold sr-heading text-sm"
                )
                ui.label("Matcheo de carteras bancarias contra Mercado Pago").classes(
                    "text-xs sr-muted"
                )

            def run_billetera() -> Any:
                return ejecutar_servicio("mp.billetera", state["mes"], state["anio"])

            ui.button(
                "Ejecutar Billetera MP",
                icon="play_arrow",
                on_click=lambda: ejecutar_tarea("Conciliación Billetera MP", run_billetera),
            ).props("color=primary dense no-caps").classes("w-full mt-2 text-xs font-semibold")

        # 3. Conciliar Envíos
        with section_card("p-4 justify-between"):
            with ui.column().classes("gap-1"):
                ui.label("🚚 Conciliar Envíos Andreani").classes("font-bold sr-heading text-sm")
                ui.label("Fletes Andreani con extractos Visa y Mercado Pago").classes(
                    "text-xs sr-muted"
                )

            def run_envios() -> Any:
                return ejecutar_servicio("mp.envios", state["mes"], state["anio"])

            ui.button(
                "Ejecutar Envíos",
                icon="play_arrow",
                on_click=lambda: ejecutar_tarea("Conciliación Envíos", run_envios),
            ).props("color=primary dense no-caps").classes("w-full mt-2 text-xs font-semibold")

        # 4. Visa Varios
        with section_card("p-4 justify-between"):
            with ui.column().classes("gap-1"):
                ui.label("💳 Conciliar Visa Varios").classes("font-bold sr-heading text-sm")
                ui.label("Transferencias contra extractos Visa").classes("text-xs sr-muted")

            def run_visa_varios() -> Any:
                return ejecutar_servicio("mp.visa_varios", state["mes"], state["anio"])

            ui.button(
                "Ejecutar Visa Varios",
                icon="play_arrow",
                on_click=lambda: ejecutar_tarea("Conciliación Visa Varios", run_visa_varios),
            ).props("color=primary dense no-caps").classes("w-full mt-2 text-xs font-semibold")

        # 5. Mapeo CFinal (deshabilitado — destino en revisión F3/F4)
        with section_card("p-4 justify-between col-span-1 md:col-span-2 opacity-75"):
            with ui.row().classes("w-full items-center justify-between gap-2"):
                with ui.column().classes("gap-0.5"):
                    ui.label("📄 Mapear CFinal (En revisión F3/F4)").classes(
                        "font-bold sr-heading text-sm"
                    )
                    ui.label(
                        "Flujo histórico deshabilitado temporalmente; su destino definitivo se define en F3/F4."
                    ).classes("text-xs sr-muted")
                status_badge("DESHABILITADO", tone="muted")
            ui.button("Mapear CFinal (No disponible)", icon="block").props(
                "outline dense disable no-caps"
            ).classes("w-full mt-2 text-xs font-semibold sr-border")

    # Preparadores Individuales
    with section_card("p-4"):
        ui.label("Preparadores e Insumos Individuales").classes(
            "text-xs font-bold uppercase tracking-wider sr-muted"
        )
        with ui.grid().classes("w-full grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-2"):

            def run_prep_comp() -> Any:
                return ejecutar_servicio(
                    "mp.prep_comprobantes", state["mes"], state["anio"], state["ignorar_facturas"]
                )

            def run_prep_mp() -> Any:
                return ejecutar_servicio(
                    "mp.prep_movimientos", state["mes"], state["anio"], state["ignorar_movs"]
                )

            def run_prep_cart() -> Any:
                return ejecutar_servicio("mp.prep_carteras", state["mes"], state["anio"])

            def run_prep_visa() -> Any:
                return ejecutar_servicio("mp.prep_visa", state["mes"], state["anio"])

            def run_prep_canc() -> Any:
                return ejecutar_servicio("mp.prep_cancelados", state["mes"], state["anio"])

            for lbl_b, ico_b, tit_b, fn_b in (
                ("1. Preparar Pendientes", "inventory", "Preparar Pendientes", run_prep_comp),
                ("2. Preparar Mercado Pago", "receipt_long", "Preparar Mercado Pago", run_prep_mp),
                ("3. Preparar Carteras", "account_balance", "Preparar Carteras", run_prep_cart),
                ("4. Preparar Extractos Visa", "credit_card", "Preparar Extractos Visa", run_prep_visa),
                ("5. Preparar Cancelados", "cancel", "Preparar Cancelados", run_prep_canc),
            ):
                ui.button(
                    lbl_b,
                    icon=ico_b,
                    on_click=lambda n=tit_b, f=fn_b: ejecutar_tarea(n, f),
                ).props("outline color=secondary dense no-caps").classes("text-xs p-2")
