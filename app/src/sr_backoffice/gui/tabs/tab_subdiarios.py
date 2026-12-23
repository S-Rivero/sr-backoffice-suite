"""
SR BackOffice Suite — Pestaña 04: Subdiarios IVA (Mix por tarea: ARCA vs ERP + Correlatividad).
"""

from __future__ import annotations

from pathlib import Path
from typing import Any, Callable, Dict, Literal, Optional

from sr_backoffice.core.config_negocio import get_erp_config
from sr_backoffice.core.paths import get_path
from sr_backoffice.gui.components.fs_actions import abrir_path_so
from sr_backoffice.gui.components.module_flow import (
    render_bloque_entradas,
    render_bloque_resultados,
)
from sr_backoffice.gui.components.ui_kit import page_header, section_card
from sr_backoffice.gui.components.upload_modal import abrir_modal_carga_inteligente
from sr_backoffice.gui.state import OPCIONES_ANIO, OPCIONES_MES
from sr_backoffice.services import ejecutar_servicio
from sr_backoffice.subdiarios_iva.in_insumos import buscar_archivo_individual


def _buscar_insumo_subdiario(
    carpeta: Path,
    mes: str,
    anio: str,
    tipo: Literal["compras", "ventas"],
    fuente: Literal["erp", "arca"],
) -> Optional[Path]:
    """Detecta recursivamente en `carpeta` el insumo del período usando `in_insumos.py`."""
    return buscar_archivo_individual(carpeta, tipo=tipo, fuente=fuente, mes=mes, anio=anio)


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
    dir_erp = get_path("subdiarios_iva", "1_Entrada/erp")
    dir_arca = get_path("subdiarios_iva", "1_Entrada/arca")
    dir_res_compras = get_path("subdiarios_iva", "2_Resultados/compras")
    dir_res_ventas = get_path("subdiarios_iva", "2_Resultados/ventas")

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
            # BLOQUE 1: CHECKLIST VIVO DE ENTRADAS
            @ui.refreshable
            def checklist_subdiarios() -> None:
                mes = str(state["mes"]).zfill(2)
                anio = str(state["anio"])
                per_slug = f"{anio}_{mes}"
                es_compras = state.get("sub_arca_tipo", "compras") == "compras"

                slots = [
                    {
                        "label": f"Subdiario Compras ({erp_nombre})",
                        "destino_dir": dir_erp / anio,
                        "detectado": _buscar_insumo_subdiario(
                            dir_erp, mes, anio, "compras", "erp"
                        ),
                        "requerido": es_compras,
                        "prefijo_fijo": f"{erp_nombre}_Subdiario_Compras_{per_slug}",
                        "extensiones": [".xls", ".xlsx", ".csv"],
                        "descripcion": f"Libro IVA Compras exportado desde {erp_nombre} para {mes}/{anio} (se guarda en 1_Entrada/erp/{anio}/).",
                    },
                    {
                        "label": "Comprobantes Recibidos (ARCA)",
                        "destino_dir": dir_arca / anio,
                        "detectado": _buscar_insumo_subdiario(
                            dir_arca, mes, anio, "compras", "arca"
                        ),
                        "requerido": es_compras,
                        "prefijo_fijo": f"ARCA_Subdiario_Compras_{per_slug}",
                        "extensiones": [".csv", ".xlsx", ".xls"],
                        "descripcion": f"Mis Comprobantes Recibidos de ARCA para {mes}/{anio} (se guarda en 1_Entrada/arca/{anio}/).",
                    },
                    {
                        "label": f"Subdiario Ventas ({erp_nombre})",
                        "destino_dir": dir_erp / anio,
                        "detectado": _buscar_insumo_subdiario(
                            dir_erp, mes, anio, "ventas", "erp"
                        ),
                        "requerido": not es_compras,
                        "prefijo_fijo": f"{erp_nombre}_Subdiario_Ventas_{per_slug}",
                        "extensiones": [".xls", ".xlsx", ".csv"],
                        "descripcion": f"Libro IVA Ventas exportado desde {erp_nombre} para {mes}/{anio} (se guarda en 1_Entrada/erp/{anio}/).",
                    },
                    {
                        "label": "Comprobantes Emitidos (ARCA)",
                        "destino_dir": dir_arca / anio,
                        "detectado": _buscar_insumo_subdiario(
                            dir_arca, mes, anio, "ventas", "arca"
                        ),
                        "requerido": not es_compras,
                        "prefijo_fijo": f"ARCA_Subdiario_Ventas_{per_slug}",
                        "extensiones": [".csv", ".xlsx", ".xls"],
                        "descripcion": f"Mis Comprobantes Emitidos de ARCA para {mes}/{anio} (se guarda en 1_Entrada/arca/{anio}/).",
                    },
                ]
                def _abrir_carga_masiva() -> None:
                    abrir_modal_carga_inteligente(
                        titulo=f"Cargar Masivamente con Auto-Detección — Subdiarios IVA (ARCA / {erp_nombre})",
                        modulo_default="subdiarios_iva",
                        extensiones=[".xlsx", ".xls", ".csv"],
                        descripcion=(
                            f"Arrastrá uno o varios archivos de Compras o Ventas (ARCA o {erp_nombre}). "
                            "El sistema identifica estructura y período automáticamente, avisa si un archivo "
                            "corresponde a otro módulo y permite reasignar destinos manualmente."
                        ),
                        on_uploaded=lambda _rutas: checklist_subdiarios.refresh(),
                        log_console_ref=log_console_ref,
                        anio_default=anio,
                        mes_default=mes,
                    )

                render_bloque_entradas(
                    titulo="Archivos de Entrada",
                    slots=slots,
                    on_refresh=checklist_subdiarios.refresh,
                    badge_contexto=f"Período {mes}/{anio}",
                    log_console_ref=log_console_ref,
                    subtitulo=(
                        f"Cargá los subdiarios de {erp_nombre} y ARCA con prefijo protegido "
                        f"para el período {mes}/{anio}."
                    ),
                    accion_extra=(
                        "Cargar Muchos Automáticamente",
                        "drive_folder_upload",
                        _abrir_carga_masiva,
                    ),
                )

            checklist_subdiarios()
            log_console_ref.setdefault("on_periodo_change", []).append(
                lambda _m, _a: checklist_subdiarios.refresh()
            )

            # BLOQUE 2: EJECUTAR CONCILIACIÓN
            with section_card():
                with ui.row().classes("w-full items-center justify-between flex-wrap gap-2"):
                    with ui.column().classes("gap-0.5"):
                        ui.label(f"2. Ejecutar Conciliación ARCA vs. {erp_nombre}").classes(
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
                def _on_tipo_change(e: Any) -> None:
                    state.update({"sub_arca_tipo": e.value})
                    checklist_subdiarios.refresh()

                with ui.row().classes("w-full items-center gap-3 flex-wrap"):
                    ui.label("Tipo de Subdiario:").classes("text-xs font-semibold sr-muted")
                    with ui.row().classes("sr-toggle-wrap items-center gap-0"):
                        ui.toggle(
                            {"compras": "🛍️ Compras", "ventas": "📈 Ventas"},
                            value=state["sub_arca_tipo"],
                            on_change=_on_tipo_change,
                        ).props(
                            "no-caps dense unelevated toggle-color=primary toggle-text-color=white"
                        ).classes("text-xs font-bold")

                # --- BLOQUE MODALIDAD COMPRAS ---
                box_compras = ui.column().classes("w-full gap-3")
                with box_compras:
                    ui.label("Modalidad de Conciliación (Compras):").classes(
                        "text-xs font-semibold sr-muted"
                    )
                    ui.radio(
                        {
                            "individual": "Mes Individual Seleccionado (3 solapas: Resumen / Revisar / Exactos)",
                            "rango": "Rango de Períodos (Consolidado + Alertas Inter-Período + Meses)",
                        },
                        value=state.get("modo_arca_compras", "individual"),
                        on_change=lambda e: state.update({"modo_arca_compras": e.value}),
                    ).props("dense").classes("text-xs sr-text")

                    row_comp_indiv = ui.row().classes("w-full items-center gap-3 sr-card-alt p-3")
                    with row_comp_indiv:
                        ui.label("Período activo:").classes("text-xs font-semibold sr-muted")
                        lbl_per_comp = ui.label(
                            f"Mes: {state['mes']} / Año: {state['anio']}"
                        ).classes("text-xs sr-primary-text font-bold font-mono")
                        log_console_ref.setdefault("on_periodo_change", []).append(
                            lambda m, a, lbl=lbl_per_comp: setattr(
                                lbl, "text", f"Mes: {m} / Año: {a}"
                            )
                        )
                    row_comp_indiv.bind_visibility_from(
                        state, "modo_arca_compras", backward=lambda m: m == "individual"
                    )

                    row_comp_rango = ui.row().classes(
                        "w-full items-center gap-3 sr-card-alt p-3 flex-wrap"
                    )
                    with row_comp_rango:
                        ui.label("Desde:").classes("text-xs sr-muted")
                        ui.select(
                            options=OPCIONES_MES,
                            value=state.get("compras_mes_desde", "01"),
                            on_change=lambda e: state.update({"compras_mes_desde": e.value}),
                        ).props("dense options-dense outlined").classes("w-20 text-xs")
                        ui.select(
                            options=OPCIONES_ANIO,
                            value=state.get("compras_anio_desde", "2026"),
                            on_change=lambda e: state.update({"compras_anio_desde": e.value}),
                        ).props("dense options-dense outlined").classes("w-24 text-xs")
                        ui.label("Hasta:").classes("text-xs sr-muted ml-2")
                        ui.select(
                            options=OPCIONES_MES,
                            value=state.get("compras_mes_hasta", "07"),
                            on_change=lambda e: state.update({"compras_mes_hasta": e.value}),
                        ).props("dense options-dense outlined").classes("w-20 text-xs")
                        ui.select(
                            options=OPCIONES_ANIO,
                            value=state.get("compras_anio_hasta", "2026"),
                            on_change=lambda e: state.update({"compras_anio_hasta": e.value}),
                        ).props("dense options-dense outlined").classes("w-24 text-xs")
                    row_comp_rango.bind_visibility_from(
                        state, "modo_arca_compras", backward=lambda m: m == "rango"
                    )

                    def run_subdiario_compras() -> Any:
                        if state.get("modo_arca_compras") == "rango":
                            return ejecutar_servicio(
                                "subdiarios.compras_rango",
                                mes_desde=state["compras_mes_desde"],
                                anio_desde=state["compras_anio_desde"],
                                mes_hasta=state["compras_mes_hasta"],
                                anio_hasta=state["compras_anio_hasta"],
                            )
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
                            "individual": "Mes Individual Seleccionado (3 solapas: Resumen / Revisar / Exactos)",
                            "rango": "Rango de Períodos (Consolidado + Alertas Inter-Período + Meses)",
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

            # BLOQUE 3: RESULTADOS RECIENTES
            render_bloque_resultados(
                carpetas=[dir_res_compras, dir_res_ventas],
                limite=5,
                titulo="Resultados Recientes",
                subtitulo="Últimos reportes generados en Compras y Ventas.",
                log_console_ref=log_console_ref,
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
                        on_click=lambda: abrir_path_so(dir_erp, True, ui.notify),
                    ).props("outline dense no-caps").classes("text-xs sr-border sr-text")
                    ui.button(
                        "Resultados Ventas",
                        icon="folder_special",
                        on_click=lambda: abrir_path_so(dir_res_ventas, True, ui.notify),
                    ).props("outline color=secondary dense no-caps").classes("text-xs")
