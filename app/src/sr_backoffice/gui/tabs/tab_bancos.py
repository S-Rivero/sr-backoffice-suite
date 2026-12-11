"""
SR BackOffice Suite — Pestaña 01: Conciliación Bancaria (Multientidad).
"""

from __future__ import annotations

from decimal import Decimal
from pathlib import Path
from typing import Any, Callable, Dict, Optional

from sr_backoffice.core.config_negocio import get_bancos_config, get_erp_config
from sr_backoffice.core.paths import get_module_dir, get_path
from sr_backoffice.gui.components.fs_actions import abrir_path_so
from sr_backoffice.gui.scanners import escanear_disponibilidad_bancos
from sr_backoffice.gui.state import BANCOS_BASE
from sr_backoffice.services import cargar_modulo_servicio, ejecutar_servicio

_PERIODOS_CB = ["Auto (Detectar)", "2026-07", "2026-08", "2026-09", "2026-10"]


def _erp_label() -> str:
    try:
        nom = str(get_erp_config().get("nombre", "ERP")).strip()
        return nom or "ERP"
    except Exception:
        return "ERP"


def _erp_prefijo_ejemplo() -> str:
    try:
        prefs = get_erp_config().get("prefijos_archivo", [])
        if prefs and str(prefs[0]).strip():
            return str(prefs[0]).strip().lower()
    except Exception:
        pass
    return "erp"


def _bancos_opciones() -> list[str]:
    try:
        ent = get_bancos_config().get("entidades_habilitadas", [])
        opts = [str(b).strip().capitalize() for b in ent if str(b).strip()]
        if opts:
            return opts
    except Exception:
        pass
    return list(BANCOS_BASE)


def construir_tab_bancos(
    state: Dict[str, Any],
    ejecutar_tarea: Callable[..., Any],
    log_console_ref: Dict[str, Any],
) -> None:
    """Construye el panel de Conciliación Bancaria Unificada (Pipeline 4 Etapas)."""
    from nicegui import ui

    _ = log_console_ref  # Consola gestionada por ejecutar_tarea
    erp_nom = _erp_label()
    erp_upper = erp_nom.upper()
    erp_pref = _erp_prefijo_ejemplo()
    bancos_opts = _bancos_opciones()

    ui.label("Módulo Conciliaciones Bancarias Unificadas (Pipeline 4 Etapas):").classes(
        "text-sm font-bold text-violet-300 mt-1"
    )

    def run_conciliacion_bancaria(
        banco_target: Optional[str] = None,
        periodo_target: Optional[str] = None,
    ) -> bool:
        banco_proc = banco_target or state["banco_sel"]
        if periodo_target:
            per_proc = periodo_target
        elif state["cb_periodo_sel"] == "Auto (Detectar)":
            per_proc = None
        else:
            per_proc = state["cb_periodo_sel"]

        res_path = ejecutar_servicio(
            "bancos.conciliar",
            banco=banco_proc,
            periodo=per_proc,
            tolerancia_pesos=Decimal(str(state["cb_tolerancia"])),
            ventana_dias=int(state["cb_ventana"]),
            verbose=True,
        )
        matriz_disponibilidad.refresh()
        return res_path is not None

    def run_conciliar_todos() -> bool:
        filas_disp = escanear_disponibilidad_bancos()
        listos = [f for f in filas_disp if f["estado"] == "LISTO"]
        if not listos:
            print("[AVISO] No hay bancos con insumos listos para conciliar.")
            return False
        print("=" * 65)
        print(f"  EJECUTANDO CONCILIACIÓN EN LOTE ({len(listos)} PERÍODOS LISTOS)")
        print("=" * 65)
        exitos = 0
        for item in listos:
            print(f"\n>>> Procesando: {item['banco']} ({item['periodo']}) <<<")
            try:
                ejecutar_servicio(
                    "bancos.conciliar",
                    banco=item["banco"],
                    periodo=item["periodo"],
                    tolerancia_pesos=Decimal(str(state["cb_tolerancia"])),
                    ventana_dias=int(state["cb_ventana"]),
                    verbose=True,
                )
                exitos += 1
            except Exception as err:
                print(f"[ERROR] Falló {item['banco']} ({item['periodo']}): {err}")
        matriz_disponibilidad.refresh()
        print(f"\n[FIN BATCH] Completados {exitos} de {len(listos)} períodos.")
        return exitos > 0

    def run_auditar_pdf_comafi() -> bool:
        mod_aud = cargar_modulo_servicio("sr_backoffice.conciliacion_bancaria.tool_auditor_pdf")
        mod_bus = cargar_modulo_servicio("sr_backoffice.conciliacion_bancaria.tool_buscador")
        dir_comafi = get_path("conciliacion_bancaria", "1_Entrada/comafi")
        periodo_obj = (
            None if state["cb_periodo_sel"] == "Auto (Detectar)" else state["cb_periodo_sel"]
        )
        pdf_p = mod_bus.buscar_pdf_resumen("Comafi", periodo_obj)
        if not pdf_p:
            pdf_p = dir_comafi / "2026_09-ResumenCuenta-Comafi.pdf"
        try:
            _, ext_p, per_det = mod_bus.buscar_archivos_conciliacion("Comafi", periodo_obj)
        except Exception:
            ext_p = dir_comafi / "2026_09-Movimientos-Comafi.xlsx"
            per_det = periodo_obj or "2026-09"

        if pdf_p and pdf_p.exists() and ext_p.exists():
            audit = ejecutar_servicio(
                "bancos.auditar_pdf",
                ext_p,
                pdf_p,
                banco="Comafi",
                periodo=per_det,
            )
            mod_aud.imprimir_informe_auditoria(audit)
            return True
        print(f"[ERROR] Archivos no encontrados para auditoría PDF: {pdf_p} / {ext_p}")
        return False

    # --- TARJETA 1: SELECTORES Y EJECUCIÓN MANUAL ---
    with ui.card().classes(
        "bg-slate-900 border border-slate-800 p-5 rounded-2xl flex flex-col gap-4 hover:border-violet-600 transition-all shadow-md"
    ):
        with ui.row().classes("w-full items-center justify-between"):
            with ui.column().classes("gap-1"):
                ui.label("🏛️ Conciliación Bancaria Automática (Multientidad)").classes(
                    "font-bold text-slate-100 text-base"
                )
                ui.label(
                    f"Cruza {erp_nom} (.xls/.xlsx) vs Extractos (.csv/.xlsx) para Galicia, Comafi, Macro y Nación con Leave-k-Out y auditoría PDF."
                ).classes("text-xs text-slate-400")
            ui.icon("account_balance", size="32px", color="teal")

        with ui.row().classes(
            "w-full items-center gap-3 bg-slate-800/60 p-3 rounded-xl border border-slate-700 flex-wrap"
        ):
            ui.label("Banco:").classes("text-xs font-semibold text-slate-300")
            ui.select(
                options=bancos_opts,
                value=state["banco_sel"],
                on_change=lambda e: state.update({"banco_sel": e.value}),
            ).props("dense options-dense dark Outlined").classes("w-32 text-xs")

            ui.label("Período:").classes("text-xs font-semibold text-slate-300 ml-2")
            ui.select(
                options=_PERIODOS_CB,
                value=state["cb_periodo_sel"],
                on_change=lambda e: state.update({"cb_periodo_sel": e.value}),
            ).props("dense options-dense dark Outlined").classes("w-36 text-xs")

            ui.label("Tolerancia ($):").classes("text-xs font-semibold text-slate-300 ml-2")
            ui.number(
                value=state["cb_tolerancia"],
                on_change=lambda e: state.update({"cb_tolerancia": e.value}),
            ).props("dense dark outlined min=0 max=1000 step=1").classes("w-24 text-xs")

            ui.label("Ventana (Días):").classes("text-xs font-semibold text-slate-300 ml-2")
            ui.number(
                value=state["cb_ventana"],
                on_change=lambda e: state.update({"cb_ventana": int(e.value or 10)}),
            ).props("dense dark outlined min=1 max=60 step=1").classes("w-20 text-xs")

        with ui.row().classes("w-full gap-2 mt-1"):
            ui.button(
                "Conciliar Selección Actual",
                icon="play_arrow",
                on_click=lambda: ejecutar_tarea(
                    f"Conciliación {state['banco_sel']}", run_conciliacion_bancaria
                ),
            ).props("dark color=primary").classes("flex-1 text-xs font-bold")

            ui.button(
                "Conciliar Todos los Listos (Batch)",
                icon="done_all",
                on_click=lambda: ejecutar_tarea(
                    "Conciliación Lote Multibanco", run_conciliar_todos
                ),
            ).props("dark color=teal").classes("flex-1 text-xs font-bold")

            ui.button(
                "Auditar Resumen PDF (Comafi)",
                icon="verified",
                on_click=lambda: ejecutar_tarea("Auditoría PDF Oficial", run_auditar_pdf_comafi),
            ).props("outline dark color=teal").classes("text-xs font-bold")

        with ui.row().classes("w-full items-center gap-2 mt-2"):
            ui.button(
                "Abrir Entrada del Banco",
                icon="folder",
                on_click=lambda: abrir_path_so(
                    get_path("conciliacion_bancaria", f"1_Entrada/{state['banco_sel'].lower()}"),
                    True,
                    ui.notify,
                ),
            ).props("outline dark color=teal dense").classes("text-xs")
            ui.button(
                "Abrir Entrada General CB",
                icon="folder_open",
                on_click=lambda: abrir_path_so(
                    get_path("conciliacion_bancaria", "1_Entrada"), True, ui.notify
                ),
            ).props("outline dark color=slate-300 dense").classes("text-xs")
            ui.button(
                "Abrir Resultados CB",
                icon="folder_special",
                on_click=lambda: abrir_path_so(
                    get_path("conciliacion_bancaria", "2_Resultados"), True, ui.notify
                ),
            ).props("outline dark color=amber dense").classes("text-xs")

    # --- TARJETA 2: MATRIZ DINÁMICA DE DISPONIBILIDAD ---
    with ui.card().classes(
        "bg-slate-900 border border-slate-800 p-5 rounded-2xl flex flex-col gap-3 hover:border-violet-600 transition-all shadow-md"
    ):
        with ui.row().classes("w-full items-center justify-between"):
            with ui.row().classes("items-center gap-2"):
                ui.icon("grid_view", size="22px", color="primary")
                ui.label("📊 Matriz de Disponibilidad de Insumos y Estados:").classes(
                    "font-bold text-slate-100 text-sm"
                )
            ui.button(
                "Actualizar Disponibilidad",
                icon="refresh",
                on_click=lambda: matriz_disponibilidad.refresh(),
            ).props("outline dark color=slate-400 dense").classes("text-xs")

        @ui.refreshable
        def matriz_disponibilidad() -> None:
            filas_disp = escanear_disponibilidad_bancos()
            cnt_listos = sum(1 for f in filas_disp if f["estado"] == "LISTO")
            cnt_incompletos = sum(1 for f in filas_disp if f["estado"] != "LISTO")
            cnt_conciliados = sum(1 for f in filas_disp if f["conciliado"])

            with ui.row().classes("w-full gap-2 mb-2"):
                ui.badge("🏦 4 Entidades Integradas", color="purple").classes("text-xs px-2 py-1")
                ui.badge(f"✅ {cnt_listos} Períodos Listos", color="emerald").classes(
                    "text-xs px-2 py-1"
                )
                ui.badge(f"📊 {cnt_conciliados} Reportes Generados", color="teal").classes(
                    "text-xs px-2 py-1"
                )
                ui.badge(f"⚠️ {cnt_incompletos} Pendientes de Carga", color="amber").classes(
                    "text-xs px-2 py-1"
                )

            with ui.column().classes("w-full gap-2"):
                for f in filas_disp:
                    bg_border = {
                        "LISTO": "border-emerald-900/60 bg-slate-950/60",
                        "FALTA_BANCO": "border-amber-900/40 bg-slate-950/40",
                        "FALTA_ERP": "border-orange-900/40 bg-slate-950/40",
                    }.get(f["estado"], "border-slate-800")

                    with ui.row().classes(
                        f"w-full items-center justify-between p-3 rounded-xl border {bg_border} gap-2"
                    ):
                        with ui.column().classes("gap-0 min-w-[130px]"):
                            ui.label(f"{f['banco']}").classes("font-bold text-slate-100 text-sm")
                            ui.label(f"Período: {f['periodo']}").classes(
                                "text-xs text-slate-400 font-mono"
                            )

                        with ui.column().classes("gap-1 flex-1"):
                            for ok_flag, pref, nombre_f in (
                                (f["tiene_erp"], erp_nom, f["erp_nombre"][:30]),
                                (f["tiene_banco"], "Banco", f["banco_nombre"][:30]),
                            ):
                                with ui.row().classes("items-center gap-1"):
                                    ui.icon(
                                        "check_circle" if ok_flag else "cancel", size="16px"
                                    ).classes("text-emerald-400" if ok_flag else "text-red-400")
                                    ui.label(f"{pref}: {nombre_f}").classes(
                                        "text-xs text-slate-300 truncate"
                                    )
                            if f["tiene_pdf"]:
                                with ui.row().classes("items-center gap-1"):
                                    ui.icon("verified", size="16px").classes("text-teal-400")
                                    ui.label(f"PDF Oficial: {f['pdf_nombre'][:28]}").classes(
                                        "text-xs text-teal-300 font-semibold truncate"
                                    )

                        with ui.column().classes("gap-1 items-end min-w-[150px]"):
                            badge_map = {
                                "LISTO": ("LISTO PARA CONCILIAR", "emerald"),
                                "FALTA_BANCO": ("FALTA EXTRACTO BANCO", "amber"),
                                "FALTA_ERP": (f"FALTA REPORTE {erp_upper}", "orange"),
                            }
                            if f["estado"] in badge_map:
                                b_txt, b_col = badge_map[f["estado"]]
                                ui.badge(b_txt, color=b_col).classes("text-xs font-bold")
                            if f["conciliado"]:
                                ui.label("✓ Excel Generado").classes(
                                    "text-xs text-emerald-400 font-semibold"
                                )
                            else:
                                ui.label("Pendiente de Ejecución").classes("text-xs text-slate-500")

                        with ui.row().classes("items-center gap-1"):
                            if f["estado"] == "LISTO":
                                b_nom, p_nom = f["banco"], f["periodo"]
                                ui.button(
                                    "Conciliar",
                                    icon="play_arrow",
                                    on_click=lambda b=b_nom, p=p_nom: ejecutar_tarea(
                                        f"Conciliación {b} ({p})",
                                        run_conciliacion_bancaria,
                                        b,
                                        p,
                                    ),
                                ).props("dark color=primary dense").classes("text-xs px-2")

                            if f["conciliado"]:
                                r_path = f["resultado_path"]
                                ui.button(
                                    "Abrir Excel",
                                    icon="table_view",
                                    on_click=lambda rp=r_path: abrir_path_so(
                                        Path(rp), False, ui.notify
                                    )
                                    if rp
                                    else ui.notify("No existe el archivo", type="warning"),
                                ).props("outline dark color=teal dense").classes("text-xs px-2")

        matriz_disponibilidad()

    # --- TARJETA 3: GUÍA PRÁCTICA DE CARGA ---
    dir_cb_rel = get_module_dir("conciliacion_bancaria").name
    with ui.card().classes(
        "bg-slate-900 border border-slate-800 p-4 rounded-2xl flex flex-col gap-2 shadow-md"
    ):
        with ui.row().classes("items-center gap-2"):
            ui.icon("assignment_late", color="amber", size="20px")
            ui.label("📋 Convención de Carpetas de Entrada:").classes(
                "font-bold text-amber-300 text-xs"
            )
        with ui.column().classes("gap-1 pl-4 text-xs text-slate-300"):
            ui.label(
                f"• Banco Galicia: {dir_cb_rel}/1_Entrada/galicia/ (ej. 2026_10-{erp_pref}-galicia.xls + 2026_10-Movimientos-Galicia.csv)."
            ).classes("text-slate-400")
            ui.label(
                f"• Banco Comafi: {dir_cb_rel}/1_Entrada/comafi/ (extracto .xlsx + {erp_nom} .xls + Resumen PDF opcional)."
            ).classes("text-slate-400")
            ui.label(
                f"• Banco Macro / Nación: {dir_cb_rel}/1_Entrada/macro/ y {dir_cb_rel}/1_Entrada/nacion/."
            ).classes("text-slate-400")
