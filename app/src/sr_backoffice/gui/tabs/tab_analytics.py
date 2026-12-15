"""
SR BackOffice Suite — Pestaña 05: Analytics E-Commerce (Contribución Marginal + Análisis de Ingresos).
"""

from __future__ import annotations

from pathlib import Path
from typing import Any, Callable, Dict, Optional

from sr_backoffice.core.config_negocio import get_tiendas
from sr_backoffice.core.paths import get_path
from sr_backoffice.gui.components.fs_actions import abrir_path_so
from sr_backoffice.gui.components.module_flow import (
    render_bloque_entradas,
    render_bloque_resultados,
)
from sr_backoffice.gui.components.ui_kit import page_header, section_card
from sr_backoffice.gui.state import OPCIONES_ANIO, OPCIONES_MES
from sr_backoffice.services import cargar_modulo_servicio, ejecutar_servicio


def _archivo_mas_reciente(carpeta: Path) -> Optional[Path]:
    if not carpeta.exists() or not carpeta.is_dir():
        return None
    candidatos = []
    for f in carpeta.iterdir():
        if not f.is_file() or f.name.startswith("~$") or f.name.startswith("."):
            continue
        try:
            candidatos.append((f.stat().st_mtime, f))
        except Exception:
            candidatos.append((0.0, f))
    if not candidatos:
        return None
    candidatos.sort(key=lambda item: item[0], reverse=True)
    return candidatos[0][1]


def _construir_opciones_cm_tiendas() -> Dict[str, str]:
    """Construye dinámicamente el selector de tiendas de CM desde `core/config_negocio.py`."""
    tiendas = get_tiendas(solo_habilitadas=True)
    opciones: Dict[str, str] = {"TODAS": "Todas las Tiendas"}
    principales = [
        t for t in tiendas if str(t.get("plataforma", "")).strip().lower() != "custom_pdf"
    ]
    if len(principales) >= 2 and len(principales) < len(tiendas):
        cods_low = ",".join(str(t["codigo"]).strip().lower() for t in principales if t.get("codigo"))
        cods_lbl = " + ".join(str(t["codigo"]).strip().upper() for t in principales if t.get("codigo"))
        if cods_low:
            opciones[cods_low] = cods_lbl
    for t in tiendas:
        cod = str(t.get("codigo", "")).strip()
        if not cod:
            continue
        nom = str(t.get("nombre", cod)).strip()
        opciones[cod.lower()] = f"Solo {nom} ({cod.upper()})"
    return opciones


def construir_tab_analytics(
    state: Dict[str, Any],
    ejecutar_tarea: Callable[..., Any],
    log_console_ref: Dict[str, Any],
) -> None:
    """
    Construye la pestaña de Analytics E-Commerce con 2 sub-tabs internos:
      1. 💰 Contribución Marginal (por defecto)
      2. 📊 Análisis de Ingresos
    """
    from nicegui import ui

    dir_est_erp = get_path("analytics_ecommerce", "1_Entrada/estadisticas_erp")
    dir_est_cf = get_path("analytics_ecommerce", "1_Entrada/estad_prod_cf")
    dir_mayor_gastos = get_path("analytics_ecommerce", "1_Entrada/mayor_gastos")
    dir_listas_costos = get_path("analytics_ecommerce", "3_Maestros/listas_de_costos")
    dir_res_cm = get_path("analytics_ecommerce", "2_Resultados/contribucion_marginal")
    dir_res_ing = get_path("analytics_ecommerce", "2_Resultados/ingresos")

    page_header(
        emoji="📊",
        titulo="Analytics E-Commerce",
        subtitulo=(
            "Contribución Marginal por tienda y producto (costos, comisiones y gastos) "
            "y Análisis de Ingresos Consolidados."
        ),
        periodo_badge=("Usa rango propio", "info"),
        folder_buttons=[
            (
                "Maestros/Costos",
                "folder",
                lambda: abrir_path_so(dir_listas_costos, True, ui.notify),
            ),
            (
                "Resultados",
                "folder_special",
                lambda: abrir_path_so(
                    get_path("analytics_ecommerce", "2_Resultados"),
                    True,
                    ui.notify,
                ),
            ),
        ],
    )

    # ----------------------------------------------------
    # BLOQUE 1: CHECKLIST DE INSUMOS CLAVE
    # ----------------------------------------------------
    @ui.refreshable
    def checklist_analytics() -> None:
        slots = [
            {
                "label": "Estadísticas ERP",
                "destino_dir": dir_est_erp,
                "detectado": _archivo_mas_reciente(dir_est_erp),
                "requerido": True,
                "prefijo_fijo": None,
                "extensiones": [".xls", ".xlsx", ".csv"],
                "multiple": True,
                "descripcion": "Reportes de estadísticas de ventas exportados del ERP.",
            },
            {
                "label": "Estadísticas Prod CF",
                "destino_dir": dir_est_cf,
                "detectado": _archivo_mas_reciente(dir_est_cf),
                "requerido": True,
                "prefijo_fijo": None,
                "extensiones": [".xls", ".xlsx", ".csv"],
                "multiple": True,
                "descripcion": "Estadísticas de productos Consumidor Final.",
            },
            {
                "label": "Mayor de Gastos",
                "destino_dir": dir_mayor_gastos,
                "detectado": _archivo_mas_reciente(dir_mayor_gastos),
                "requerido": False,
                "prefijo_fijo": None,
                "extensiones": [".xls", ".xlsx", ".csv"],
                "multiple": True,
                "descripcion": "Mayor contable de gastos y servicios operativos.",
            },
            {
                "label": "Listas de Costos",
                "destino_dir": dir_listas_costos,
                "detectado": _archivo_mas_reciente(dir_listas_costos),
                "requerido": True,
                "prefijo_fijo": None,
                "extensiones": [".xlsx", ".xls"],
                "multiple": True,
                "descripcion": "Listas de costos maestras de proveedores / fábrica.",
            },
        ]
        render_bloque_entradas(
            titulo="Archivos de Entrada y Maestros",
            slots=slots,
            on_refresh=checklist_analytics.refresh,
            badge_contexto="Insumos Analytics",
            log_console_ref=log_console_ref,
            subtitulo="Muestra el archivo más reciente en cada carpeta de entrada.",
        )

    checklist_analytics()

    # ----------------------------------------------------
    # BLOQUE 2: EJECUCIÓN (CONTRIBUCIÓN MARGINAL / INGRESOS)
    # ----------------------------------------------------
    with ui.tabs().props("dense align=left no-caps").classes(
        "w-full border-b sr-border sr-text"
    ) as sub_tabs:
        sub_cm = ui.tab("💰 Contribución Marginal")
        sub_ai = ui.tab("📈 Análisis de Ingresos")

    with ui.tab_panels(sub_tabs, value=sub_cm).props("animated=false").classes(
        "w-full bg-transparent p-0 mt-2"
    ):

        # ----------------------------------------------------
        # SUB-TAB 1 (POR DEFECTO): CONTRIBUCIÓN MARGINAL
        # ----------------------------------------------------
        with ui.tab_panel(sub_cm).classes("p-0 gap-4"):
            with ui.grid().classes("w-full grid-cols-1 md:grid-cols-2 gap-3"):

                # 1. Lista Costos
                with section_card("p-4 justify-between"):
                    with ui.column().classes("gap-0.5"):
                        ui.label("💰 Procesar Lista de Costos").classes(
                            "font-bold sr-heading text-sm"
                        )
                        ui.label("Actualiza la base maestra de lista de costos").classes(
                            "text-xs sr-muted"
                        )

                    def run_lista_costos() -> Any:
                        return ejecutar_servicio("analytics.lista_costos")

                    ui.button(
                        "Ejecutar Lista Costos",
                        icon="play_arrow",
                        on_click=lambda: ejecutar_tarea("Lista de Costos", run_lista_costos),
                    ).props("color=primary dense no-caps").classes("w-full mt-2 text-xs font-semibold")

                # 2. Gastos y Servicios
                with section_card("p-4 justify-between"):
                    with ui.column().classes("gap-0.5"):
                        ui.label("🧾 Procesar Gastos y Servicios").classes(
                            "font-bold sr-heading text-sm"
                        )
                        ui.label("Clasifica gastos operativos y servicios de tiendas").classes(
                            "text-xs sr-muted"
                        )

                    def run_gastos() -> Any:
                        return ejecutar_servicio("analytics.gastos_servicios")

                    ui.button(
                        "Ejecutar Gastos/Servicios",
                        icon="play_arrow",
                        on_click=lambda: ejecutar_tarea("Gastos y Servicios", run_gastos),
                    ).props("color=primary dense no-caps").classes("w-full mt-2 text-xs font-semibold")

                # 3. Resumen Estadísticas
                with section_card("col-span-1 md:col-span-2"):
                    with ui.column().classes("gap-0.5"):
                        ui.label("2. Generar Resumen Estadísticas (Contribución Marginal)").classes(
                            "font-bold sr-heading text-sm"
                        )
                        ui.label(
                            "Informe consolidado mensualizado y ejecutivo con lista de costos y gastos."
                        ).classes("text-xs sr-muted")

                    with ui.row().classes("w-full items-center gap-3 sr-card-alt p-3 flex-wrap"):
                        ui.label("Desde:").classes("text-xs font-semibold sr-muted")
                        ui.select(
                            options=OPCIONES_MES,
                            value=state["cm_mes_desde"],
                            on_change=lambda e: state.update({"cm_mes_desde": e.value}),
                        ).props("dense options-dense outlined").classes("w-20 text-xs")
                        ui.select(
                            options=OPCIONES_ANIO,
                            value=state["cm_anio_desde"],
                            on_change=lambda e: state.update({"cm_anio_desde": e.value}),
                        ).props("dense options-dense outlined").classes("w-24 text-xs")

                        ui.label("Hasta:").classes("text-xs font-semibold sr-muted ml-2")
                        ui.select(
                            options=OPCIONES_MES,
                            value=state["cm_mes_hasta"],
                            on_change=lambda e: state.update({"cm_mes_hasta": e.value}),
                        ).props("dense options-dense outlined").classes("w-20 text-xs")
                        ui.select(
                            options=OPCIONES_ANIO,
                            value=state["cm_anio_hasta"],
                            on_change=lambda e: state.update({"cm_anio_hasta": e.value}),
                        ).props("dense options-dense outlined").classes("w-24 text-xs")

                        ui.label("Tiendas:").classes("text-xs font-semibold sr-muted ml-2")
                        opciones_cm_tiendas = _construir_opciones_cm_tiendas()
                        valor_cm_tiendas = (
                            state["cm_tiendas"]
                            if state.get("cm_tiendas") in opciones_cm_tiendas
                            else "TODAS"
                        )
                        ui.select(
                            options=opciones_cm_tiendas,
                            value=valor_cm_tiendas,
                            on_change=lambda e: state.update({"cm_tiendas": e.value}),
                        ).props("dense options-dense outlined").classes("w-48 text-xs")

                        ui.checkbox(
                            "Incluir Gastos de Tienda (Comisiones y Envíos)",
                            value=state["cm_incluir_gastos"],
                            on_change=lambda e: state.update({"cm_incluir_gastos": e.value}),
                        ).props("dense").classes("text-xs sr-text ml-2").tooltip(
                            "Marcado: Contribución Marginal de la Tienda (con comisiones y fletes). "
                            "Desmarcado: Contribución Marginal de Productos (solo costo directo)."
                        )

                    preview_cm_box = ui.column().classes("w-full gap-2")

                    def run_estadisticas() -> Any:
                        return ejecutar_servicio(
                            "analytics.contribucion_marginal",
                            mes_desde=state["cm_mes_desde"],
                            anio_desde=state["cm_anio_desde"],
                            mes_hasta=state["cm_mes_hasta"],
                            anio_hasta=state["cm_anio_hasta"],
                            tiendas=state["cm_tiendas"],
                            incluir_gastos=state.get("cm_incluir_gastos", True),
                        )

                    async def on_click_cm() -> None:
                        await ejecutar_tarea("Resumen Estadísticas", run_estadisticas)
                        mod = cargar_modulo_servicio(
                            "sr_backoffice.analytics_ecommerce.run_contribucion_marginal"
                        )
                        kpis = getattr(mod, "ULTIMO_RESUMEN_EJECUTADO", {})
                        if kpis and "cm_total" in kpis:
                            preview_cm_box.clear()
                            with preview_cm_box:
                                with ui.row().classes(
                                    "w-full grid grid-cols-2 md:grid-cols-4 gap-2"
                                ):
                                    for lbl_k, val_k, cls_k in (
                                        ("Facturación Total", f"${kpis['imp_total']:,.2f}", "sr-heading"),
                                        ("Gastos y Costos", f"${kpis['gastos_total']:,.2f}", "text-red-500"),
                                        ("Cont. Marginal", f"${kpis['cm_total']:,.2f}", "sr-primary-text"),
                                        ("Margen %", f"{kpis['cm_pct'] * 100:.1f}%", "sr-accent-text"),
                                    ):
                                        with ui.card().classes("sr-card-alt p-3"):
                                            ui.label(lbl_k).classes("text-[10px] sr-muted")
                                            ui.label(val_k).classes(f"text-sm font-bold {cls_k}")

                    ui.button(
                        "Ejecutar Resumen Estadísticas", icon="play_arrow", on_click=on_click_cm
                    ).props("color=primary no-caps").classes("w-full mt-1 text-sm font-bold")

                    with ui.row().classes("w-full gap-2 mt-1 flex-wrap"):
                        ui.button(
                            "Abrir Resultados CM",
                            icon="folder_special",
                            on_click=lambda: abrir_path_so(dir_res_cm, True, ui.notify),
                        ).props("outline color=secondary dense no-caps").classes("text-xs")

        # ----------------------------------------------------
        # SUB-TAB 2: ANÁLISIS DE INGRESOS
        # ----------------------------------------------------
        with ui.tab_panel(sub_ai).classes("p-0 gap-4"):
            with section_card():
                with ui.row().classes("w-full items-center justify-between"):
                    with ui.column().classes("gap-0.5"):
                        ui.label("2. Pipeline Completo: Ingresos Consolidados").classes(
                            "font-bold sr-heading text-sm"
                        )
                        ui.label(
                            "Prepara automáticamente los archivos intermedios (Subdiario Segmentado + Ecommerce) y genera el Reporte Consolidado Final."
                        ).classes("text-xs sr-muted")
                    ui.icon("query_stats", size="26px", color="primary")

                with ui.row().classes("w-full items-center gap-3 sr-card-alt p-3 flex-wrap"):
                    ui.label("Período Desde:").classes("text-xs font-semibold sr-muted")
                    ui.select(
                        options=OPCIONES_MES,
                        value=state["ai_mes_desde"],
                        on_change=lambda e: state.update({"ai_mes_desde": e.value}),
                    ).props("dense options-dense outlined").classes("w-20 text-xs")
                    ui.select(
                        options=OPCIONES_ANIO,
                        value=state["ai_anio_desde"],
                        on_change=lambda e: state.update({"ai_anio_desde": e.value}),
                    ).props("dense options-dense outlined").classes("w-24 text-xs")

                    ui.label("Hasta:").classes("text-xs font-semibold sr-muted ml-3")
                    ui.select(
                        options=OPCIONES_MES,
                        value=state["ai_mes_hasta"],
                        on_change=lambda e: state.update({"ai_mes_hasta": e.value}),
                    ).props("dense options-dense outlined").classes("w-20 text-xs")
                    ui.select(
                        options=OPCIONES_ANIO,
                        value=state["ai_anio_hasta"],
                        on_change=lambda e: state.update({"ai_anio_hasta": e.value}),
                    ).props("dense options-dense outlined").classes("w-24 text-xs")

                def _rango_ai_iso() -> tuple[str, str]:
                    return (
                        f"{state['ai_anio_desde']}-{state['ai_mes_desde']}",
                        f"{state['ai_anio_hasta']}-{state['ai_mes_hasta']}",
                    )

                def run_pipeline_completo() -> bool:
                    p_d, p_h = _rango_ai_iso()
                    ejecutar_servicio(
                        "analytics.ingresos_pipeline", periodo_desde=p_d, periodo_hasta=p_h
                    )
                    return True

                def run_solo_reporte_consolidado() -> Any:
                    p_d, p_h = _rango_ai_iso()
                    return ejecutar_servicio(
                        "analytics.ingresos_reporte", periodo_desde=p_d, periodo_hasta=p_h
                    )

                with ui.column().classes("w-full gap-2 mt-1"):
                    ui.button(
                        "🚀 Preparar Archivos Intermedios y Generar Reporte Final",
                        icon="auto_awesome",
                        on_click=lambda: ejecutar_tarea(
                            "Pipeline Completo Ingresos", run_pipeline_completo
                        ),
                    ).props("color=primary no-caps").classes("w-full text-sm font-bold py-1.5")

                    with ui.row().classes("w-full gap-2 flex-wrap"):
                        ui.button(
                            "📊 Solo Generar Reporte Consolidado (Usar Intermedios)",
                            icon="play_arrow",
                            on_click=lambda: ejecutar_tarea(
                                "Generar Reporte Consolidado", run_solo_reporte_consolidado
                            ),
                        ).props("outline color=primary dense no-caps").classes(
                            "flex-1 text-xs font-semibold"
                        )
                        ui.button(
                            "Resultados Ingresos",
                            icon="folder_open",
                            on_click=lambda: abrir_path_so(dir_res_ing, True, ui.notify),
                        ).props("outline dense no-caps").classes("text-xs px-3 sr-border sr-text")
                        ui.button(
                            "Intermedios",
                            icon="folder",
                            on_click=lambda: abrir_path_so(
                                get_path("analytics_ecommerce", "_cache/ecommerce"),
                                True,
                                ui.notify,
                            ),
                        ).props("outline dense no-caps").classes("text-xs px-3 sr-border sr-text")

            with ui.expansion(
                "⚙️ Pasos Individuales del Pipeline (Ejecución Granular)", icon="tune"
            ).classes("w-full sr-card text-xs sr-text"):
                with ui.column().classes("p-3 gap-3 w-full"):
                    ui.label(
                        "Permite re-ejecutar individualmente cualquiera de los procesos intermedios:"
                    ).classes("text-xs sr-muted")

                    with ui.grid().classes("w-full grid-cols-1 md:grid-cols-2 gap-2"):

                        def run_step1_sub() -> Any:
                            p_d, p_h = _rango_ai_iso()
                            return ejecutar_servicio(
                                "analytics.segmentar_ventas",
                                periodo_desde=p_d,
                                periodo_hasta=p_h,
                            )

                        def run_step2_prod() -> Any:
                            p_d = f"{state['ai_mes_desde']}/{state['ai_anio_desde']}"
                            p_h = f"{state['ai_mes_hasta']}/{state['ai_anio_hasta']}"
                            return ejecutar_servicio(
                                "analytics.productos_ecommerce",
                                periodo_desde=p_d,
                                periodo_hasta=p_h,
                            )

                        def run_step3_comp() -> Any:
                            p_d, p_h = _rango_ai_iso()
                            return ejecutar_servicio(
                                "analytics.unificar_comprobantes",
                                periodo_desde=p_d,
                                periodo_hasta=p_h,
                            )

                        for lbl_s, ico_s, fn_s in (
                            ("1. Segmentar Subdiario Ventas", "view_column", run_step1_sub),
                            ("2. Extraer Productos & PDFs Externos", "description", run_step2_prod),
                            ("3. Unificar Comprobantes Ecom", "merge_type", run_step3_comp),
                            ("4. Unificar Subdiario vs Ecom", "analytics", run_solo_reporte_consolidado),
                        ):
                            ui.button(
                                lbl_s,
                                icon=ico_s,
                                on_click=lambda n=lbl_s, f=fn_s: ejecutar_tarea(n, f),
                            ).props("outline color=secondary dense no-caps").classes("text-xs p-2")

    # ----------------------------------------------------
    # BLOQUE 3: RESULTADOS RECIENTES
    # ----------------------------------------------------
    render_bloque_resultados(
        carpetas=[dir_res_cm, dir_res_ing],
        limite=5,
        titulo="Resultados Recientes",
        subtitulo="Últimos reportes generados en Contribución Marginal e Ingresos.",
        log_console_ref=log_console_ref,
    )
