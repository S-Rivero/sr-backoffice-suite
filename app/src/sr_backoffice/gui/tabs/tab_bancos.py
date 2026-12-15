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
from sr_backoffice.gui.components.module_flow import render_bloque_resultados
from sr_backoffice.gui.components.ui_kit import (
    empty_state,
    page_header,
    section_card,
    status_badge,
)
from sr_backoffice.gui.components.upload_modal import abrir_modal_carga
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

    erp_nom = _erp_label()
    erp_upper = erp_nom.upper()
    erp_pref = _erp_prefijo_ejemplo()
    bancos_opts = _bancos_opciones()
    bancos_lista_txt = ", ".join(bancos_opts)
    dir_resultados = get_path("conciliacion_bancaria", "2_Resultados")

    if state.get("banco_sel") not in bancos_opts and bancos_opts:
        state["banco_sel"] = bancos_opts[0]

    def _periodo_prefijo_banco() -> str:
        per_sel = str(state.get("cb_periodo_sel") or "")
        if per_sel and per_sel != "Auto (Detectar)" and "-" in per_sel:
            return per_sel.replace("-", "_")
        return f"{state['anio']}_{str(state['mes']).zfill(2)}"

    def _abrir_carga_banco() -> None:
        banco = str(state.get("banco_sel") or "Galicia")
        banco_slug = banco.lower()
        dest_dir = get_path("conciliacion_bancaria", f"1_Entrada/{banco_slug}")
        per_tag = _periodo_prefijo_banco()

        with ui.dialog() as dlg_tipo, ui.card().classes(
            "sr-dialog-card p-5 w-[440px] max-w-[95vw] gap-3"
        ):
            with ui.row().classes("w-full items-center justify-between"):
                with ui.row().classes("items-center gap-2"):
                    ui.icon("cloud_upload", size="20px", color="primary")
                    ui.label(f"Cargar insumo — {banco}").classes(
                        "font-bold sr-heading text-sm"
                    )
                ui.button(icon="close", on_click=dlg_tipo.close).props(
                    "flat round dense"
                ).classes("sr-muted")

            ui.label(
                f"Elegí qué archivo querés subir para {banco} (período {per_tag.replace('_', '-')}):"
            ).classes("text-xs sr-muted")

            opciones_insumo = (
                (
                    f"Reporte {erp_nom} (.xls / .xlsx)",
                    f"{per_tag}-{erp_pref}-{banco_slug}",
                    [".xls", ".xlsx"],
                    f"Mayor / reporte {erp_nom} de cuenta bancaria {banco}.",
                ),
                (
                    f"Extracto Bancario {banco} (.csv / .xlsx)",
                    f"{per_tag}-Movimientos-{banco}",
                    [".csv", ".xlsx", ".xls"],
                    f"Extracto de movimientos descargado del homebanking {banco}.",
                ),
                (
                    f"Resumen Oficial PDF {banco} (.pdf)",
                    f"{per_tag}-ResumenCuenta-{banco}",
                    [".pdf"],
                    f"Resumen mensual PDF oficial de {banco} para auditoría.",
                ),
            )

            for lbl_opt, pref_opt, exts_opt, desc_opt in opciones_insumo:

                def _lanzar(
                    t: str = lbl_opt,
                    pf: str = pref_opt,
                    ex: list[str] = exts_opt,
                    ds: str = desc_opt,
                ) -> None:
                    dlg_tipo.close()
                    abrir_modal_carga(
                        titulo=f"{banco} — {t}",
                        destino_dir=dest_dir,
                        prefijo_fijo=pf,
                        extensiones=ex,
                        multiple=False,
                        descripcion=ds,
                        on_uploaded=lambda _r: matriz_disponibilidad.refresh(),
                        log_console_ref=log_console_ref,
                    )

                ui.button(lbl_opt, icon="upload_file", on_click=_lanzar).props(
                    "outline color=primary dense no-caps align=left"
                ).classes("w-full text-xs font-semibold px-3 py-1.5")

        dlg_tipo.open()

    page_header(
        emoji="🏛️",
        titulo="Conciliación Bancaria Unificada",
        subtitulo=(
            f"Cruza {erp_nom} (.xls/.xlsx) vs Extractos (.csv/.xlsx) para "
            f"{bancos_lista_txt} con Leave-k-Out y auditoría PDF."
        ),
        periodo_badge=("Auto / Selector propio", "info"),
        folder_buttons=[
            ("+ Cargar insumos", "upload_file", _abrir_carga_banco),
            (
                "Entrada",
                "folder_open",
                lambda: abrir_path_so(
                    get_path("conciliacion_bancaria", "1_Entrada"), True, ui.notify
                ),
            ),
            (
                "Resultados",
                "folder_special",
                lambda: abrir_path_so(dir_resultados, True, ui.notify),
            ),
        ],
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
    with section_card():
        with ui.row().classes("w-full items-center justify-between"):
            with ui.column().classes("gap-0.5"):
                ui.label("⚙️ Parámetros y Ejecución (Pipeline 4 Etapas)").classes(
                    "font-bold sr-heading text-sm"
                )
                ui.label(
                    "Seleccioná entidad, período y parámetros de tolerancia para conciliación individual o por lote."
                ).classes("text-xs sr-muted")
            ui.icon("account_balance", size="26px", color="primary")

        with ui.row().classes("w-full items-center gap-3 sr-card-alt p-3 flex-wrap"):
            ui.label("Banco:").classes("text-xs font-semibold sr-muted")
            ui.select(
                options=bancos_opts,
                value=state["banco_sel"],
                on_change=lambda e: state.update({"banco_sel": e.value}),
            ).props("dense options-dense outlined").classes("w-36 text-xs")

            ui.label("Período:").classes("text-xs font-semibold sr-muted ml-2")
            ui.select(
                options=_PERIODOS_CB,
                value=state["cb_periodo_sel"],
                on_change=lambda e: state.update({"cb_periodo_sel": e.value}),
            ).props("dense options-dense outlined").classes("w-36 text-xs")

            ui.label("Tolerancia ($):").classes("text-xs font-semibold sr-muted ml-2")
            ui.number(
                value=state["cb_tolerancia"],
                on_change=lambda e: state.update({"cb_tolerancia": e.value}),
            ).props("dense outlined min=0 max=1000 step=1").classes("w-24 text-xs")

            ui.label("Ventana (Días):").classes("text-xs font-semibold sr-muted ml-2")
            ui.number(
                value=state["cb_ventana"],
                on_change=lambda e: state.update({"cb_ventana": int(e.value or 10)}),
            ).props("dense outlined min=1 max=60 step=1").classes("w-20 text-xs")

        with ui.row().classes("w-full gap-2 flex-wrap"):
            ui.button(
                "Conciliar Selección Actual",
                icon="play_arrow",
                on_click=lambda: ejecutar_tarea(
                    f"Conciliación {state['banco_sel']}", run_conciliacion_bancaria
                ),
            ).props("color=primary no-caps").classes("flex-1 text-xs font-bold")

            ui.button(
                "Conciliar Todos los Listos (Batch)",
                icon="done_all",
                on_click=lambda: ejecutar_tarea(
                    "Conciliación Lote Multibanco", run_conciliar_todos
                ),
            ).props("color=secondary no-caps").classes("flex-1 text-xs font-bold")

            ui.button(
                "+ Cargar insumos",
                icon="upload_file",
                on_click=_abrir_carga_banco,
            ).props("outline color=primary dense no-caps").classes("text-xs font-semibold px-3")

            ui.button(
                "Auditar Resumen PDF (Comafi)",
                icon="verified",
                on_click=lambda: ejecutar_tarea("Auditoría PDF Oficial", run_auditar_pdf_comafi),
            ).props("outline color=secondary no-caps").classes("text-xs font-semibold")

            ui.button(
                "Entrada del Banco",
                icon="folder",
                on_click=lambda: abrir_path_so(
                    get_path("conciliacion_bancaria", f"1_Entrada/{state['banco_sel'].lower()}"),
                    True,
                    ui.notify,
                ),
            ).props("outline dense no-caps").classes("text-xs sr-border sr-text")

    # --- TARJETA 2: MATRIZ DINÁMICA DE DISPONIBILIDAD ---
    with section_card():
        with ui.row().classes("w-full items-center justify-between"):
            with ui.row().classes("items-center gap-2"):
                ui.icon("grid_view", size="20px", color="primary")
                ui.label("📊 Matriz de Disponibilidad de Insumos y Estados").classes(
                    "font-bold sr-heading text-sm"
                )
            ui.button(
                "Actualizar",
                icon="refresh",
                on_click=lambda: matriz_disponibilidad.refresh(),
            ).props("outline dense no-caps").classes("text-xs sr-border sr-text")

        @ui.refreshable
        def matriz_disponibilidad() -> None:
            filas_disp = escanear_disponibilidad_bancos()
            cnt_listos = sum(1 for f in filas_disp if f["estado"] == "LISTO")
            cnt_incompletos = sum(1 for f in filas_disp if f["estado"] != "LISTO")
            cnt_conciliados = sum(1 for f in filas_disp if f["conciliado"])

            with ui.row().classes("w-full gap-2 mb-2 flex-wrap"):
                status_badge(f"🏦 {len(bancos_opts)} Entidades Habilitadas", tone="primary")
                status_badge(f"✅ {cnt_listos} Listos", tone="ok")
                status_badge(f"📊 {cnt_conciliados} Reportes Generados", tone="info")
                status_badge(f"⚠️ {cnt_incompletos} Pendientes", tone="warn")

            if not filas_disp:
                empty_state(
                    icono="account_balance",
                    titulo="Sin insumos bancarios detectados",
                    descripcion=(
                        f"Cargá los extractos bancarios y reportes {erp_nom} con '+ Cargar insumos' "
                        "o en 1_Entrada/<banco>/ y presioná Actualizar."
                    ),
                )
                return

            with ui.column().classes("w-full gap-2"):
                for f in filas_disp:
                    with ui.row().classes(
                        "w-full items-center justify-between p-3 sr-card-alt gap-3 flex-wrap"
                    ):
                        with ui.column().classes("gap-0 min-w-[130px]"):
                            ui.label(f"{f['banco']}").classes("font-bold sr-heading text-sm")
                            ui.label(f"Período: {f['periodo']}").classes(
                                "text-xs sr-muted font-mono"
                            )

                        with ui.column().classes("gap-1 flex-1 min-w-[200px] overflow-hidden"):
                            for ok_flag, pref, nombre_f in (
                                (f["tiene_erp"], erp_nom, f["erp_nombre"]),
                                (f["tiene_banco"], "Banco", f["banco_nombre"]),
                            ):
                                with ui.row().classes("items-center gap-1.5 w-full min-w-0 flex-nowrap"):
                                    ui.icon(
                                        "check_circle" if ok_flag else "cancel",
                                        size="15px",
                                        color="positive" if ok_flag else "negative",
                                    ).classes("shrink-0")
                                    ui.label(f"{pref}: {nombre_f}").classes(
                                        "text-xs sr-text truncate min-w-0"
                                    ).tooltip(f"{pref}: {nombre_f}")
                            if f["tiene_pdf"]:
                                with ui.row().classes("items-center gap-1.5 w-full min-w-0 flex-nowrap"):
                                    ui.icon("verified", size="15px", color="secondary").classes("shrink-0")
                                    ui.label(f"PDF Oficial: {f['pdf_nombre']}").classes(
                                        "text-xs sr-primary-text font-semibold truncate min-w-0"
                                    ).tooltip(f"PDF Oficial: {f['pdf_nombre']}")

                        with ui.column().classes("gap-1 items-end min-w-[155px]"):
                            badge_map = {
                                "LISTO": ("LISTO PARA CONCILIAR", "ok"),
                                "FALTA_BANCO": ("FALTA EXTRACTO BANCO", "warn"),
                                "FALTA_ERP": (f"FALTA REPORTE {erp_upper}", "warn"),
                                "INCOMPLETO": ("INCOMPLETO", "error"),
                            }
                            b_txt, b_tone = badge_map.get(
                                f["estado"], (f["estado"], "muted")
                            )
                            status_badge(b_txt, tone=b_tone)
                            if f["conciliado"]:
                                ui.label("✓ Excel Generado").classes(
                                    "text-xs sr-primary-text font-semibold"
                                )
                            else:
                                ui.label("Pendiente de ejecución").classes("text-xs sr-muted")

                        with ui.row().classes("items-center gap-1.5"):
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
                                ).props("color=primary dense no-caps").classes("text-xs px-2.5")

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
                                ).props("outline color=secondary dense no-caps").classes(
                                    "text-xs px-2.5"
                                )

        matriz_disponibilidad()

    # --- BLOQUE 3: RESULTADOS RECIENTES ---
    render_bloque_resultados(
        carpetas=dir_resultados,
        limite=5,
        titulo="Resultados Recientes",
        subtitulo="Últimos reportes de conciliación bancaria generados en 2_Resultados/.",
        log_console_ref=log_console_ref,
    )

    # --- TARJETA GUÍA PRÁCTICA DE CARGA ---
    dir_cb_rel = get_module_dir("conciliacion_bancaria").name
    with section_card("p-4"):
        with ui.row().classes("items-center gap-2"):
            ui.icon("info", color="warning", size="18px")
            ui.label("📋 Convención de Carpetas de Entrada").classes(
                "font-bold sr-heading text-xs"
            )
        with ui.column().classes("gap-1 pl-4 text-xs sr-muted"):
            ui.label(
                f"• Galicia: {dir_cb_rel}/1_Entrada/galicia/ (ej. 2026_10-{erp_pref}-galicia.xls + 2026_10-Movimientos-Galicia.csv)."
            )
            ui.label(
                f"• Comafi: {dir_cb_rel}/1_Entrada/comafi/ (extracto .xlsx + {erp_nom} .xls + Resumen PDF opcional)."
            )
            ui.label(
                f"• Entidades habilitadas: {bancos_lista_txt} en {dir_cb_rel}/1_Entrada/<entidad>/."
            )
