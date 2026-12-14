"""
SR BackOffice Suite — Pestaña 04: Subdiarios IVA (Mix por tarea: ARCA vs ERP + Correlatividad).
"""

from __future__ import annotations

from typing import Any, Callable, Dict

from sr_backoffice.core.config_negocio import get_erp_config
from sr_backoffice.core.paths import get_path
from sr_backoffice.gui.components.fs_actions import abrir_path_so
from sr_backoffice.gui.components.ui_kit import page_header, section_card, status_badge
from sr_backoffice.gui.state import OPCIONES_ANIO, OPCIONES_MES
from sr_backoffice.services import ejecutar_servicio


def construir_tab_subdiarios(
    state: Dict[str, Any],
    ejecutar_tarea: Callable[..., Any],
    log_console_ref: Dict[str, Any],
) -> None:
    """
    Construye la pestaña unificada de Subdiarios IVA con 2 sub-tabs internos:
      1. ⚖️ Conciliar ARCA vs ERP (toggle Compras ↔ Ventas)
      2. 📈 Correlatividad de Ventas
    """
    from nicegui import ui

    erp_nombre = str(get_erp_config().get("nombre") or "ERP").strip() or "ERP"

    hdr_refs = page_header(
        emoji="⚖️",
        titulo=f"Subdiarios IVA (ARCA vs {erp_nombre})",
        subtitulo=(
            f"Conciliación fiscal de Compras y Ventas entre ARCA y {erp_nombre}, "
            "más auditoría de correlatividad numérica de comprobantes."
        ),
        periodo_badge=(f"Período Global: {state['mes']}/{state['anio']}", "primary"),
        folder_buttons=[
            (
                "Entrada",
                "folder_open",
                lambda: abrir_path_so(
                    get_path("subdiarios_iva", "1_Entrada"), True, ui.notify
                ),
            ),
            (
                "Resultados",
                "folder_special",
                lambda: abrir_path_so(
                    get_path("subdiarios_iva", "2_Resultados"), True, ui.notify
                ),
            ),
        ],
    )
    badge_per = hdr_refs.get("periodo_badge")
    if badge_per is not None:
        log_console_ref.setdefault("on_periodo_change", []).append(
            lambda m, a, b=badge_per: setattr(b, "text", f"Período Global: {m}/{a}")
        )

    with ui.tabs().props("dense align=left no-caps").classes(
        "w-full border-b sr-border sr-text"
    ) as sub_tabs:
        sub_arca = ui.tab(f"⚖️ Conciliar ARCA vs {erp_nombre}")
        sub_corr = ui.tab("📈 Correlatividad de Ventas")

    with ui.tab_panels(sub_tabs, value=sub_arca).props("animated=false").classes(
        "w-full bg-transparent p-0 mt-2"
    ):

        # ----------------------------------------------------
        # SUB-TAB 1: CONCILIAR ARCA vs ERP (TOGGLE COMPRAS / VENTAS)
        # ----------------------------------------------------
        with ui.tab_panel(sub_arca).classes("p-0 gap-4"):
            with section_card():
                with ui.row().classes("w-full items-center justify-between flex-wrap gap-2"):
                    with ui.column().classes("gap-0.5"):
                        ui.label(f"⚖️ Conciliación Fiscal ARCA vs. {erp_nombre}").classes(
                            "font-bold sr-heading text-sm"
                        )
                        ui.label().bind_text_from(
                            state,
                            "sub_arca_tipo",
                            backward=lambda t: (
                                f"Matcheo contable entre Mis Comprobantes Recibidos (ARCA) y Libro IVA Compras ({erp_nombre})"
                                if t == "compras"
                                else f"Cruza Libro IVA Ventas ({erp_nombre}) vs. Mis Comprobantes Emitidos (ARCA) por Comprador (CUIT/DNI), punto de venta y monto"
                            ),
                        ).classes("text-xs sr-muted")
                    ui.icon("balance", size="26px", color="primary")

                # Toggle Compras ↔ Ventas (contenedor con alto contraste Dark/Light)
                with ui.row().classes("w-full items-center gap-3 flex-wrap"):
                    ui.label("Tipo de Subdiario:").classes("text-xs font-semibold sr-muted")
                    with ui.row().classes("sr-toggle-wrap items-center gap-0"):
                        ui.toggle(
                            {"compras": "🛍️ Compras", "ventas": "📈 Ventas"},
                            value=state["sub_arca_tipo"],
                            on_change=lambda e: state.update({"sub_arca_tipo": e.value}),
                        ).props(
                            "no-caps dense unelevated toggle-color=primary toggle-text-color=white"
                        ).classes("text-xs font-bold")

                # --- BLOQUE MODALIDAD COMPRAS ---
                box_compras = ui.column().classes("w-full gap-3")
                with box_compras:
                    ui.label("Modalidad de Conciliación (Compras):").classes(
                        "text-xs font-semibold sr-muted"
                    )
                    with ui.column().classes("w-full gap-2 pl-1"):
                        ui.radio(
                            {"individual": "Mes Individual Seleccionado (Período Global)"},
                            value="individual",
                        ).props("dense").classes("text-xs sr-text")
                        with ui.row().classes("items-center gap-2 opacity-60"):
                            ui.radio(
                                {"rango": "Rango de Períodos (Consolidado mensual)"},
                                value=None,
                            ).props("dense disable").classes("text-xs sr-muted")
                            status_badge("Próximamente en F2", tone="warn")

                    with ui.row().classes("w-full items-center gap-3 sr-card-alt p-3"):
                        ui.label("Período activo:").classes("text-xs font-semibold sr-muted")
                        lbl_per_comp = ui.label(
                            f"Mes: {state['mes']} / Año: {state['anio']}"
                        ).classes("text-xs sr-primary-text font-bold font-mono")
                        log_console_ref.setdefault("on_periodo_change", []).append(
                            lambda m, a, lbl=lbl_per_comp: setattr(
                                lbl, "text", f"Mes: {m} / Año: {a}"
                            )
                        )

                    def run_subdiario_compras() -> Any:
                        return ejecutar_servicio(
                            "subdiarios.compras", state["mes"], state["anio"]
                        )

                    ui.button(
                        "Ejecutar Conciliación Compras",
                        icon="play_arrow",
                        on_click=lambda: ejecutar_tarea(
                            "Conciliación Subdiario Compras", run_subdiario_compras
                        ),
                    ).props("color=primary no-caps").classes("w-full mt-1 text-sm font-bold")

                box_compras.bind_visibility_from(
                    state, "sub_arca_tipo", backward=lambda t: t == "compras"
                )

                # --- BLOQUE MODALIDAD VENTAS ---
                box_ventas = ui.column().classes("w-full gap-3")
                with box_ventas:
                    ui.label("Modalidad de Conciliación (Ventas):").classes(
                        "text-xs font-semibold sr-muted"
                    )
                    ui.radio(
                        {
                            "individual": "Mes Individual Seleccionado (6 solapas)",
                            "rango": "Rango de Períodos (Consolidado + Opción B por mes)",
                        },
                        value=state["modo_arca_ventas"],
                        on_change=lambda e: state.update({"modo_arca_ventas": e.value}),
                    ).props("dense").classes("text-xs sr-text")

                    row_arca_indiv = ui.row().classes("w-full items-center gap-3 sr-card-alt p-3")
                    with row_arca_indiv:
                        ui.label("Período:").classes("text-xs font-semibold sr-muted")
                        lbl_per_vta = ui.label(
                            f"Mes: {state['mes']} / Año: {state['anio']}"
                        ).classes("text-xs sr-primary-text font-bold font-mono")
                        log_console_ref.setdefault("on_periodo_change", []).append(
                            lambda m, a, lbl=lbl_per_vta: setattr(
                                lbl, "text", f"Mes: {m} / Año: {a}"
                            )
                        )
                    row_arca_indiv.bind_visibility_from(
                        state, "modo_arca_ventas", backward=lambda m: m == "individual"
                    )

                    row_arca_rango = ui.row().classes(
                        "w-full items-center gap-3 sr-card-alt p-3 flex-wrap"
                    )
                    with row_arca_rango:
                        ui.label("Desde:").classes("text-xs sr-muted")
                        ui.select(
                            options=OPCIONES_MES,
                            value=state["arca_mes_desde"],
                            on_change=lambda e: state.update({"arca_mes_desde": e.value}),
                        ).props("dense options-dense outlined").classes("w-20 text-xs")
                        ui.select(
                            options=OPCIONES_ANIO,
                            value=state["arca_anio_desde"],
                            on_change=lambda e: state.update({"arca_anio_desde": e.value}),
                        ).props("dense options-dense outlined").classes("w-24 text-xs")
                        ui.label("Hasta:").classes("text-xs sr-muted ml-2")
                        ui.select(
                            options=OPCIONES_MES,
                            value=state["arca_mes_hasta"],
                            on_change=lambda e: state.update({"arca_mes_hasta": e.value}),
                        ).props("dense options-dense outlined").classes("w-20 text-xs")
                        ui.select(
                            options=OPCIONES_ANIO,
                            value=state["arca_anio_hasta"],
                            on_change=lambda e: state.update({"arca_anio_hasta": e.value}),
                        ).props("dense options-dense outlined").classes("w-24 text-xs")
                    row_arca_rango.bind_visibility_from(
                        state, "modo_arca_ventas", backward=lambda m: m == "rango"
                    )

                    def run_ventas_arca() -> Any:
                        if state.get("modo_arca_ventas") == "rango":
                            return ejecutar_servicio(
                                "subdiarios.ventas_arca_rango",
                                mes_desde=state["arca_mes_desde"],
                                anio_desde=state["arca_anio_desde"],
                                mes_hasta=state["arca_mes_hasta"],
                                anio_hasta=state["arca_anio_hasta"],
                            )
                        return ejecutar_servicio(
                            "subdiarios.ventas_arca", mes=state["mes"], anio=state["anio"]
                        )

                    ui.button(
                        "Ejecutar Conciliación Ventas ARCA",
                        icon="play_arrow",
                        on_click=lambda: ejecutar_tarea(
                            "Conciliación Ventas ARCA", run_ventas_arca
                        ),
                    ).props("color=primary no-caps").classes("w-full mt-1 text-sm font-bold")

                box_ventas.bind_visibility_from(
                    state, "sub_arca_tipo", backward=lambda t: t == "ventas"
                )

                # --- ACCESOS ESPECÍFICOS DE SUBCARPETAS ---
                with ui.row().classes("w-full gap-2 mt-1 flex-wrap"):
                    ui.button(
                        f"Entrada {erp_nombre}",
                        icon="folder",
                        on_click=lambda: abrir_path_so(
                            get_path("subdiarios_iva", "1_Entrada/erp"), True, ui.notify
                        ),
                    ).props("outline dense no-caps").classes("text-xs sr-border sr-text")
                    ui.button(
                        "Entrada ARCA",
                        icon="folder",
                        on_click=lambda: abrir_path_so(
                            get_path("subdiarios_iva", "1_Entrada/arca"), True, ui.notify
                        ),
                    ).props("outline dense no-caps").classes("text-xs sr-border sr-text")

                    btn_res_compras = ui.button(
                        "Resultados Compras",
                        icon="folder_special",
                        on_click=lambda: abrir_path_so(
                            get_path("subdiarios_iva", "2_Resultados/compras"), True, ui.notify
                        ),
                    ).props("outline color=secondary dense no-caps").classes("text-xs")
                    btn_res_compras.bind_visibility_from(
                        state, "sub_arca_tipo", backward=lambda t: t == "compras"
                    )

                    btn_res_ventas = ui.button(
                        "Resultados Ventas",
                        icon="folder_special",
                        on_click=lambda: abrir_path_so(
                            get_path("subdiarios_iva", "2_Resultados/ventas"), True, ui.notify
                        ),
                    ).props("outline color=secondary dense no-caps").classes("text-xs")
                    btn_res_ventas.bind_visibility_from(
                        state, "sub_arca_tipo", backward=lambda t: t == "ventas"
                    )

        # ----------------------------------------------------
        # SUB-TAB 2: CORRELATIVIDAD DE VENTAS
        # ----------------------------------------------------
        with ui.tab_panel(sub_corr).classes("p-0 gap-4"):
            with section_card():
                with ui.column().classes("gap-0.5"):
                    ui.label("📈 Correlatividad Numérica de Comprobantes").classes(
                        "font-bold sr-heading text-sm"
                    )
                    ui.label(
                        "Analiza saltos, duplicados e inconsistencias cronológicas sobre los Excels mensuales individuales."
                    ).classes("text-xs sr-muted")

                ui.label("Modalidad de Análisis:").classes("text-xs font-semibold sr-muted")
                ui.radio(
                    {
                        "individual": "Mes Actual Seleccionado",
                        "prev_1": "Incluir 1 Mes Anterior (Histórico 2 meses)",
                        "prev_2": "Incluir 2 Meses Anteriores (Histórico 3 meses)",
                        "rango": "Rango Personalizado de Meses",
                    },
                    value=state["modo_ventas"],
                    on_change=lambda e: state.update({"modo_ventas": e.value}),
                ).props("dense").classes("text-xs sr-text")

                rango_container = ui.row().classes(
                    "w-full items-center gap-3 sr-card-alt p-3 flex-wrap"
                )
                with rango_container:
                    ui.label("Desde:").classes("text-xs sr-muted")
                    ui.select(
                        options=OPCIONES_MES,
                        value=state["mes_desde"],
                        on_change=lambda e: state.update({"mes_desde": e.value}),
                    ).props("dense options-dense outlined").classes("w-20 text-xs")
                    ui.select(
                        options=OPCIONES_ANIO,
                        value=state["anio_desde"],
                        on_change=lambda e: state.update({"anio_desde": e.value}),
                    ).props("dense options-dense outlined").classes("w-24 text-xs")
                    ui.label("Hasta:").classes("text-xs sr-muted ml-2")
                    ui.select(
                        options=OPCIONES_MES,
                        value=state["mes_hasta"],
                        on_change=lambda e: state.update({"mes_hasta": e.value}),
                    ).props("dense options-dense outlined").classes("w-20 text-xs")
                    ui.select(
                        options=OPCIONES_ANIO,
                        value=state["anio_hasta"],
                        on_change=lambda e: state.update({"anio_hasta": e.value}),
                    ).props("dense options-dense outlined").classes("w-24 text-xs")
                rango_container.bind_visibility_from(
                    state, "modo_ventas", backward=lambda m: m == "rango"
                )

                def run_ventas() -> Any:
                    return ejecutar_servicio(
                        "subdiarios.correlatividad_ventas",
                        mes=state["mes"],
                        anio=state["anio"],
                        modo=state["modo_ventas"],
                        mes_desde=state["mes_desde"],
                        anio_desde=state["anio_desde"],
                        mes_hasta=state["mes_hasta"],
                        anio_hasta=state["anio_hasta"],
                    )

                ui.button(
                    "Ejecutar Verificación de Ventas",
                    icon="play_arrow",
                    on_click=lambda: ejecutar_tarea("Verificación Subdiario Ventas", run_ventas),
                ).props("color=primary no-caps").classes("w-full mt-1 text-sm font-bold")

                with ui.row().classes("w-full gap-2 mt-1"):
                    ui.button(
                        f"Entrada {erp_nombre}",
                        icon="folder",
                        on_click=lambda: abrir_path_so(
                            get_path("subdiarios_iva", "1_Entrada/erp"), True, ui.notify
                        ),
                    ).props("outline dense no-caps").classes("text-xs sr-border sr-text")
                    ui.button(
                        "Resultados Ventas",
                        icon="folder_special",
                        on_click=lambda: abrir_path_so(
                            get_path("subdiarios_iva", "2_Resultados/ventas"), True, ui.notify
                        ),
                    ).props("outline color=secondary dense no-caps").classes("text-xs")
