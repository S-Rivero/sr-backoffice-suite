"""
SR BackOffice Suite — Pestaña 04: Subdiarios IVA (Mix por tarea: ARCA vs ERP + Correlatividad).
"""

from __future__ import annotations

from typing import Any, Callable, Dict

from sr_backoffice.core.config_negocio import get_erp_config
from sr_backoffice.core.paths import get_path
from sr_backoffice.gui.components.fs_actions import abrir_path_so
from sr_backoffice.gui.state import OPCIONES_ANIO, OPCIONES_MES
from sr_backoffice.services import ejecutar_servicio


def construir_tab_subdiarios(
    state: Dict[str, Any],
    ejecutar_tarea: Callable[..., Any],
    log_console_ref: Dict[str, Any],
) -> None:
    """
    Construye la pestaña unificada de Subdiarios IVA con 2 sub-tabs internos:
      1. ⚖️ Conciliar ARCA vs ERP (toggle Compras ↔ Ventas; Rango deshabilitado c/ badge F2 en Compras)
      2. 📈 Correlatividad de Ventas
    """
    from nicegui import ui

    _ = log_console_ref
    erp_nombre = str(get_erp_config().get("nombre") or "ERP").strip() or "ERP"

    with ui.tabs().classes("w-full border-b border-slate-800 text-slate-300") as sub_tabs:
        sub_arca = ui.tab(f"⚖️ Conciliar ARCA vs {erp_nombre}")
        sub_corr = ui.tab("📈 Correlatividad de Ventas")

    with ui.tab_panels(sub_tabs, value=sub_arca).classes("w-full bg-transparent p-0 mt-3"):

        # ----------------------------------------------------
        # SUB-TAB 1: CONCILIAR ARCA vs ERP (TOGGLE COMPRAS / VENTAS)
        # ----------------------------------------------------
        with ui.tab_panel(sub_arca).classes("p-0 gap-4"):
            with ui.card().classes(
                "bg-slate-900 border border-slate-800 p-5 rounded-2xl flex flex-col gap-4 hover:border-violet-600 transition-all shadow-md"
            ):
                with ui.row().classes("w-full items-center justify-between flex-wrap gap-2"):
                    with ui.column().classes("gap-1"):
                        ui.label(f"⚖️ Conciliación Fiscal ARCA vs. {erp_nombre}").classes(
                            "font-bold text-slate-100 text-base"
                        )
                        ui.label().bind_text_from(
                            state,
                            "sub_arca_tipo",
                            backward=lambda t: (
                                f"Matcheo contable entre Mis Comprobantes Recibidos (ARCA) y Libro IVA Compras ({erp_nombre})"
                                if t == "compras"
                                else f"Cruza Libro IVA Ventas ({erp_nombre}) vs. Mis Comprobantes Emitidos (ARCA) por Comprador (CUIT/DNI), punto de venta y monto"
                            ),
                        ).classes("text-xs text-slate-400")
                    ui.icon("balance", size="32px", color="teal")

                # Toggle Compras ↔ Ventas
                with ui.row().classes("w-full items-center gap-3"):
                    ui.label("Tipo de Subdiario:").classes("text-xs font-semibold text-slate-300")
                    ui.toggle(
                        {"compras": "🛍️ Compras", "ventas": "📈 Ventas"},
                        value=state["sub_arca_tipo"],
                        on_change=lambda e: state.update({"sub_arca_tipo": e.value}),
                    ).props("dark no-caps dense toggle-color=primary").classes("text-xs font-bold")

                # --- BLOQUE MODALIDAD COMPRAS ---
                box_compras = ui.column().classes("w-full gap-3")
                with box_compras:
                    ui.label("Modalidad de Conciliación (Compras):").classes(
                        "text-xs font-semibold text-slate-300"
                    )
                    with ui.column().classes("w-full gap-2 pl-1"):
                        ui.radio(
                            {"individual": "Mes Individual Seleccionado (Período Global)"},
                            value="individual",
                        ).props("dark dense").classes("text-xs")
                        with ui.row().classes("items-center gap-2 opacity-60"):
                            ui.radio(
                                {"rango": "Rango de Períodos (Consolidado mensual)"},
                                value=None,
                            ).props("dark dense disable").classes("text-xs")
                            ui.badge("Próximamente en F2", color="amber").classes(
                                "text-[10px] font-bold"
                            )

                    with ui.row().classes(
                        "w-full items-center gap-4 bg-slate-800/60 p-3 rounded-xl border border-slate-700"
                    ):
                        ui.label("Período activo:").classes("text-xs font-semibold text-slate-300")
                        ui.label().bind_text_from(
                            state,
                            "mes",
                            backward=lambda m: f"Mes: {m} / Año: {state['anio']}",
                        ).classes("text-xs text-violet-300 font-bold")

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
                    ).props("dark color=primary").classes("w-full mt-1 text-sm font-bold")

                box_compras.bind_visibility_from(
                    state, "sub_arca_tipo", backward=lambda t: t == "compras"
                )

                # --- BLOQUE MODALIDAD VENTAS ---
                box_ventas = ui.column().classes("w-full gap-3")
                with box_ventas:
                    ui.label("Modalidad de Conciliación (Ventas):").classes(
                        "text-xs font-semibold text-slate-300"
                    )
                    ui.radio(
                        {
                            "individual": "Mes Individual Seleccionado (6 solapas)",
                            "rango": "Rango de Períodos (Consolidado + Opción B por mes)",
                        },
                        value=state["modo_arca_ventas"],
                        on_change=lambda e: state.update({"modo_arca_ventas": e.value}),
                    ).props("dark dense").classes("text-xs")

                    row_arca_indiv = ui.row().classes(
                        "w-full items-center gap-4 bg-slate-800/60 p-3 rounded-xl border border-slate-700"
                    )
                    with row_arca_indiv:
                        ui.label("Período:").classes("text-xs font-semibold text-slate-300")
                        ui.label().bind_text_from(
                            state,
                            "mes",
                            backward=lambda m: f"Mes: {m} / Año: {state['anio']}",
                        ).classes("text-xs text-violet-300 font-bold")
                    row_arca_indiv.bind_visibility_from(
                        state, "modo_arca_ventas", backward=lambda m: m == "individual"
                    )

                    row_arca_rango = ui.row().classes(
                        "w-full items-center gap-3 bg-slate-800/60 p-3 rounded-xl border border-slate-700 flex-wrap"
                    )
                    with row_arca_rango:
                        ui.label("Desde:").classes("text-xs text-slate-300")
                        ui.select(
                            options=OPCIONES_MES,
                            value=state["arca_mes_desde"],
                            on_change=lambda e: state.update({"arca_mes_desde": e.value}),
                        ).props("dense options-dense dark Outlined").classes("w-20 text-xs")
                        ui.select(
                            options=OPCIONES_ANIO,
                            value=state["arca_anio_desde"],
                            on_change=lambda e: state.update({"arca_anio_desde": e.value}),
                        ).props("dense options-dense dark Outlined").classes("w-24 text-xs")
                        ui.label("Hasta:").classes("text-xs text-slate-300 ml-2")
                        ui.select(
                            options=OPCIONES_MES,
                            value=state["arca_mes_hasta"],
                            on_change=lambda e: state.update({"arca_mes_hasta": e.value}),
                        ).props("dense options-dense dark Outlined").classes("w-20 text-xs")
                        ui.select(
                            options=OPCIONES_ANIO,
                            value=state["arca_anio_hasta"],
                            on_change=lambda e: state.update({"arca_anio_hasta": e.value}),
                        ).props("dense options-dense dark Outlined").classes("w-24 text-xs")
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
                    ).props("dark color=primary").classes("w-full mt-1 text-sm font-bold")

                box_ventas.bind_visibility_from(
                    state, "sub_arca_tipo", backward=lambda t: t == "ventas"
                )

                # --- ACCESOS COMPARTIDOS DE ENTRADA + RESULTADO DINÁMICO ---
                with ui.row().classes("w-full gap-2 mt-1 flex-wrap"):
                    ui.button(
                        f"Entrada {erp_nombre}",
                        icon="folder",
                        on_click=lambda: abrir_path_so(
                            get_path("subdiarios_iva", "1_Entrada/erp"), True, ui.notify
                        ),
                    ).props("outline dark color=teal dense").classes("text-xs")
                    ui.button(
                        "Entrada ARCA",
                        icon="folder",
                        on_click=lambda: abrir_path_so(
                            get_path("subdiarios_iva", "1_Entrada/arca"), True, ui.notify
                        ),
                    ).props("outline dark color=teal dense").classes("text-xs")

                    btn_res_compras = ui.button(
                        "Resultados Compras",
                        icon="folder_special",
                        on_click=lambda: abrir_path_so(
                            get_path("subdiarios_iva", "2_Resultados/compras"), True, ui.notify
                        ),
                    ).props("outline dark color=amber dense").classes("text-xs")
                    btn_res_compras.bind_visibility_from(
                        state, "sub_arca_tipo", backward=lambda t: t == "compras"
                    )

                    btn_res_ventas = ui.button(
                        "Resultados Ventas",
                        icon="folder_special",
                        on_click=lambda: abrir_path_so(
                            get_path("subdiarios_iva", "2_Resultados/ventas"), True, ui.notify
                        ),
                    ).props("outline dark color=amber dense").classes("text-xs")
                    btn_res_ventas.bind_visibility_from(
                        state, "sub_arca_tipo", backward=lambda t: t == "ventas"
                    )

        # ----------------------------------------------------
        # SUB-TAB 2: CORRELATIVIDAD DE VENTAS
        # ----------------------------------------------------
        with ui.tab_panel(sub_corr).classes("p-0 gap-4"):
            with ui.card().classes(
                "bg-slate-900 border border-slate-800 p-5 rounded-2xl flex flex-col gap-4 hover:border-violet-600 transition-all shadow-md"
            ):
                with ui.column().classes("gap-1"):
                    ui.label("📈 Correlatividad Numérica de Comprobantes").classes(
                        "font-bold text-slate-100 text-base"
                    )
                    ui.label(
                        "Analiza saltos, duplicados e inconsistencias cronológicas sobre los Excels mensuales individuales"
                    ).classes("text-xs text-slate-400")

                ui.label("Modalidad de Análisis:").classes("text-xs font-semibold text-slate-300")
                ui.radio(
                    {
                        "individual": "Mes Actual Seleccionado",
                        "prev_1": "Incluir 1 Mes Anterior (Histórico 2 meses)",
                        "prev_2": "Incluir 2 Meses Anteriores (Histórico 3 meses)",
                        "rango": "Rango Personalizado de Meses",
                    },
                    value=state["modo_ventas"],
                    on_change=lambda e: state.update({"modo_ventas": e.value}),
                ).props("dark dense").classes("text-xs")

                rango_container = ui.row().classes(
                    "w-full items-center gap-3 bg-slate-800/60 p-3 rounded-xl border border-slate-700 flex-wrap"
                )
                with rango_container:
                    ui.label("Desde:").classes("text-xs text-slate-300")
                    ui.select(
                        options=OPCIONES_MES,
                        value=state["mes_desde"],
                        on_change=lambda e: state.update({"mes_desde": e.value}),
                    ).props("dense options-dense dark Outlined").classes("w-20 text-xs")
                    ui.select(
                        options=OPCIONES_ANIO,
                        value=state["anio_desde"],
                        on_change=lambda e: state.update({"anio_desde": e.value}),
                    ).props("dense options-dense dark Outlined").classes("w-24 text-xs")
                    ui.label("Hasta:").classes("text-xs text-slate-300 ml-2")
                    ui.select(
                        options=OPCIONES_MES,
                        value=state["mes_hasta"],
                        on_change=lambda e: state.update({"mes_hasta": e.value}),
                    ).props("dense options-dense dark Outlined").classes("w-20 text-xs")
                    ui.select(
                        options=OPCIONES_ANIO,
                        value=state["anio_hasta"],
                        on_change=lambda e: state.update({"anio_hasta": e.value}),
                    ).props("dense options-dense dark Outlined").classes("w-24 text-xs")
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
                ).props("dark color=primary").classes("w-full mt-2 text-sm font-bold")

                with ui.row().classes("w-full gap-2 mt-1"):
                    ui.button(
                        f"Entrada {erp_nombre}",
                        icon="folder",
                        on_click=lambda: abrir_path_so(
                            get_path("subdiarios_iva", "1_Entrada/erp"), True, ui.notify
                        ),
                    ).props("outline dark color=teal dense").classes("text-xs")
                    ui.button(
                        "Resultados Ventas",
                        icon="folder_special",
                        on_click=lambda: abrir_path_so(
                            get_path("subdiarios_iva", "2_Resultados/ventas"), True, ui.notify
                        ),
                    ).props("outline dark color=amber dense").classes("text-xs")
