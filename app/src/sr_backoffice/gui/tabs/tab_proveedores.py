"""
SR BackOffice Suite — Pestaña 03: Facturas de Proveedores (PDFs, Índice y Pendientes ERP).
"""

from __future__ import annotations

import re
from pathlib import Path
from typing import Any, Callable, Dict

from sr_backoffice.core.config_negocio import get_erp_config
from sr_backoffice.core.paths import get_path
from sr_backoffice.gui.components.fs_actions import abrir_path_so
from sr_backoffice.gui.components.module_flow import (
    render_bloque_entradas,
    render_bloque_resultados,
)
from sr_backoffice.gui.components.ui_kit import page_header, section_card, status_badge
from sr_backoffice.gui.scanners import resolver_ruta_prov
from sr_backoffice.services import cargar_modulo_servicio, ejecutar_servicio


def _nombre_erp() -> str:
    try:
        nombre = str(get_erp_config().get("nombre", "ERP") or "").strip()
        return nombre or "ERP"
    except Exception:
        return "ERP"


def _obtener_comprobante_registro(reg: Dict[str, Any], erp_nombre: str) -> str:
    for clave in (f"Comprobante {erp_nombre}", "Comprobante ERP", "Comprobante"):
        val = reg.get(clave)
        if val:
            return str(val)
    for k, v in reg.items():
        if v and str(k).strip().lower().startswith("comprobante "):
            return str(v)
    return ""


def _contar_pdfs(carpeta: Path) -> int:
    if not carpeta.exists() or not carpeta.is_dir():
        return 0
    return sum(
        1
        for f in carpeta.iterdir()
        if f.is_file() and f.suffix.lower() == ".pdf" and not f.name.startswith("~$")
    )


def construir_tab_proveedores(
    state: Dict[str, Any],
    ejecutar_tarea: Callable[..., Any],
    log_console_ref: Dict[str, Any],
) -> None:
    """Construye el panel de Facturas de Proveedores y marcado de pendientes ERP."""
    from nicegui import ui

    _ = state
    erp_nombre = _nombre_erp()
    dir_resultados = get_path("facturas_proveedores", "2_Resultados")

    cols_tabla_pend = [
        {"name": "proveedor", "label": "Proveedor", "field": "proveedor", "sortable": True, "align": "left"},
        {"name": "comprobante", "label": f"Comprobante {erp_nombre}", "field": "comprobante", "sortable": True, "align": "center"},
        {"name": "fecha", "label": "Fecha", "field": "fecha", "sortable": True, "align": "center"},
        {"name": "total", "label": "Total", "field": "total", "sortable": True, "align": "right"},
    ]

    def abrir_ruta_prov(clave: str) -> None:
        ruta, es_dir = resolver_ruta_prov(clave)
        abrir_path_so(ruta, es_dir, ui.notify)

    page_header(
        emoji="🧾",
        titulo="Facturas de Proveedores",
        subtitulo=(
            "Procesa en un solo paso las bandejas de entrada (Andreani, LinkedStore, dLocal, "
            "Mercado Libre), archiva, deduplica y genera el Lote Actual, el Índice y Pendientes ERP."
        ),
        periodo_badge=("Sin período (por bandejas)", "muted"),
        folder_buttons=[
            ("Bandejas", "folder_open", lambda: abrir_ruta_prov("raiz")),
            (
                "Resultados",
                "folder_special",
                lambda: abrir_path_so(dir_resultados, True, ui.notify),
            ),
            ("Archivo Prov.", "archive", lambda: abrir_ruta_prov("archivo_cronologico")),
        ],
    )

    # ----------------------------------------------------
    # BLOQUE 1: CHECKLIST DE BANDEJAS DE ENTRADA (PDFs)
    # ----------------------------------------------------
    @ui.refreshable
    def checklist_proveedores() -> None:
        bandejas = (
            ("Andreani", "andreani"),
            ("dLocal", "dlocal"),
            ("LinkedStore", "linkedstore"),
            ("Mercado Libre", "mercadolibre"),
        )
        slots = []
        for lbl_p, slug_p in bandejas:
            carpeta_p = get_path("facturas_proveedores", f"1_Entrada/{slug_p}")
            n_pdfs = _contar_pdfs(carpeta_p)
            slots.append(
                {
                    "label": f"Bandeja {lbl_p}",
                    "destino_dir": carpeta_p,
                    "detectado": f"{n_pdfs} PDF(s) en bandeja" if n_pdfs > 0 else "Sin PDFs pendientes",
                    "cargado": n_pdfs > 0,
                    "requerido": False,
                    "prefijo_fijo": None,
                    "extensiones": [".pdf"],
                    "multiple": True,
                    "btn_label": "+ Cargar PDFs",
                    "descripcion": f"Arrastrá una o más facturas PDF de {lbl_p}. Se conserva el nombre original.",
                }
            )

        render_bloque_entradas(
            titulo="Bandejas de Entrada (PDFs)",
            slots=slots,
            on_refresh=checklist_proveedores.refresh,
            badge_contexto="Carga múltiple .pdf",
            log_console_ref=log_console_ref,
            subtitulo="Cargá facturas PDF por proveedor directamente desde el navegador.",
        )

    checklist_proveedores()
    log_console_ref.setdefault("on_task_complete", []).append(
        lambda _res=None: checklist_proveedores.refresh()
    )

    # ----------------------------------------------------
    # BLOQUE 2: EJECUTAR PROCESAMIENTO Y PENDIENTES ERP
    # ----------------------------------------------------
    with section_card():
        with ui.row().classes("w-full items-center justify-between"):
            with ui.column().classes("gap-0.5"):
                ui.label("2. Ejecutar Procesamiento y Control de Pendientes").classes(
                    "font-bold sr-heading text-sm"
                )
                ui.label(
                    f"Ejecutá el pipeline completo o gestioná los comprobantes pendientes de carga en {erp_nombre}."
                ).classes("text-xs sr-muted")
            ui.icon("receipt_long", size="26px", color="primary")

        def run_facturas_todos_prov() -> bool:
            return ejecutar_servicio("proveedores.pipeline") == 0

        def _fecha_erp_txt() -> str:
            try:
                mod_pend = cargar_modulo_servicio(
                    "sr_backoffice.facturas_proveedores.proc_pendientes_erp"
                )
                f = mod_pend.fecha_subdiario_mas_reciente()
                if f:
                    return f.strftime("%d/%m/%Y %H:%M")
                dir_erp = get_path("subdiarios_iva", "1_Entrada/erp")
                return f"sin subdiarios en {dir_erp}"
            except Exception:
                return "desconocida"

        async def _procesar_igual_prov() -> None:
            dlg_erp.close()
            await ejecutar_tarea("Facturas Proveedores (Todos)", run_facturas_todos_prov)

        with ui.dialog() as dlg_erp, ui.card().classes("sr-dialog-card p-5 gap-3 max-w-md"):
            with ui.row().classes("items-center gap-2"):
                ui.icon("warning_amber", color="warning", size="22px")
                ui.label(f"Recordatorio: actualizar Subdiario de Compras {erp_nombre}").classes(
                    "font-bold sr-heading text-sm"
                )
            lbl_fecha_erp = ui.label("").classes("text-xs font-semibold sr-primary-text")
            ui.label(
                f"El cruce de pendientes usa el subdiario exportado de {erp_nombre}. Si no está actualizado, aparecerán como pendientes facturas ya cargadas."
            ).classes("text-xs sr-muted")
            with ui.row().classes("w-full justify-end gap-2 mt-1"):
                ui.button("Cancelar", on_click=dlg_erp.close).props("flat dense no-caps").classes(
                    "text-xs sr-muted"
                )
                ui.button(
                    "Procesar igual", icon="play_arrow", on_click=_procesar_igual_prov
                ).props("color=primary dense no-caps").classes("text-xs font-bold px-3")

        def confirmar_procesar_prov() -> None:
            lbl_fecha_erp.set_text(f"Subdiario más reciente modificado: {_fecha_erp_txt()}")
            dlg_erp.open()

        def run_actualizar_pendientes_erp() -> bool:
            mod_out = cargar_modulo_servicio(
                "sr_backoffice.facturas_proveedores.out_excel_facturas"
            )
            pend = ejecutar_servicio("proveedores.pendientes", verbose=True)
            ruta_out, _ = resolver_ruta_prov("pendientes_erp")
            res = mod_out.generar_excel_pendientes_erp(pend, ruta_out)
            if res is None:
                raise RuntimeError(f"No se pudo guardar {ruta_out.name}")
            print(f"  [OK] {res.name} actualizado ({len(pend)} pendientes).")
            return True

        def marcar_lote_cargado_prov() -> None:
            try:
                mod_pend = cargar_modulo_servicio(
                    "sr_backoffice.facturas_proveedores.proc_pendientes_erp"
                )
                n = mod_pend.marcar_lote_actual()
                pend = ejecutar_servicio("proveedores.pendientes", verbose=False)
                mod_out = cargar_modulo_servicio(
                    "sr_backoffice.facturas_proveedores.out_excel_facturas"
                )
                ruta_out, _ = resolver_ruta_prov("pendientes_erp")
                mod_out.generar_excel_pendientes_erp(pend, ruta_out)
                ui.notify(
                    f"Lote marcado como cargado en {erp_nombre} ({n} nuevos). Pendientes: {len(pend)}",
                    type="positive",
                )
            except Exception as ex:
                ui.notify(f"No se pudo marcar el lote: {ex}", type="negative")

        with ui.dialog() as dlg_marcar, ui.card().classes(
            "sr-dialog-card p-6 w-[920px] max-w-[95vw] flex flex-col gap-3"
        ):
            with ui.row().classes("w-full items-center justify-between"):
                with ui.row().classes("items-center gap-2"):
                    ui.icon("checklist", size="22px", color="warning")
                    ui.label(f"Marcar Comprobantes como Cargados en {erp_nombre}").classes(
                        "font-bold text-base sr-heading"
                    )
                ui.button(icon="close", on_click=dlg_marcar.close).props("flat round dense").classes(
                    "sr-muted"
                )

            ui.label(
                "Seleccioná uno o varios comprobantes de la lista de pendientes, o pegá números de comprobante para asentarlos manualmente como ya cargados en el ERP."
            ).classes("text-xs sr-muted")

            with ui.expansion(
                "Pegar números de comprobante manualmente", icon="content_paste"
            ).classes("w-full text-xs sr-card-alt"):
                txt_pegar_numeros = ui.textarea(
                    placeholder="Pegar números (ej: 00448413, 0011-02271090), separados por coma, espacio o enter"
                ).props("dense outlined rows=2").classes("w-full text-xs")

            with ui.row().classes("w-full items-center gap-2 mt-1"):
                input_buscar_pend = ui.input(
                    placeholder="Buscar por proveedor, comprobante, número..."
                ).props("dense outlined clearable").classes("flex-1 text-xs")
                lbl_total_pend = status_badge("0 pendientes", tone="warn")

            tabla_pend = ui.table(
                columns=cols_tabla_pend,
                rows=[],
                selection="multiple",
                row_key="id",
                pagination={"rowsPerPage": 7},
            ).props("dense flat bordered").classes("w-full text-xs sr-table")
            tabla_pend.bind_filter_from(input_buscar_pend, "value")

            with ui.row().classes("w-full items-center justify-between mt-2 flex-wrap gap-2"):
                with ui.row().classes("gap-2"):
                    ui.button(
                        "Seleccionar todos",
                        on_click=lambda: tabla_pend.selected.extend(
                            [r for r in tabla_pend.rows if r not in tabla_pend.selected]
                        ),
                    ).props("outline dense no-caps").classes("text-xs sr-border sr-text")
                    ui.button(
                        "Limpiar selección", on_click=lambda: tabla_pend.selected.clear()
                    ).props("outline dense no-caps").classes("text-xs sr-border sr-text")

                with ui.row().classes("gap-2"):
                    ui.button("Cancelar", on_click=dlg_marcar.close).props(
                        "flat dense no-caps"
                    ).classes("text-xs sr-muted")
                    ui.button(
                        "Marcar seleccionados",
                        icon="task_alt",
                        on_click=lambda: _ejecutar_marcado_individual(),
                    ).props("color=positive dense no-caps").classes("font-bold text-xs px-3")

        def abrir_dialogo_marcar_individuales() -> None:
            try:
                mod_pend = cargar_modulo_servicio(
                    "sr_backoffice.facturas_proveedores.proc_pendientes_erp"
                )
                pend = ejecutar_servicio("proveedores.pendientes", verbose=False)
                filas = []
                for r in pend:
                    c = r.get("clave")
                    comp_txt = _obtener_comprobante_registro(r, erp_nombre)
                    k_str = mod_pend.clave_a_str(c) if c else comp_txt
                    tot = float(
                        r.get("Total Factura")
                        if r.get("Total Factura") is not None
                        else (r.get("Total") or 0.0)
                    )
                    tot_str = f"${tot:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
                    filas.append({
                        "id": k_str,
                        "clave": c,
                        "proveedor": str(r.get("Proveedor") or ""),
                        "comprobante": comp_txt,
                        "fecha": str(r.get("Fecha Emisión") or r.get("Fecha") or ""),
                        "total": tot_str,
                    })
                tabla_pend.rows = filas
                tabla_pend.selected.clear()
                txt_pegar_numeros.value = ""
                input_buscar_pend.value = ""
                lbl_total_pend.set_text(f"{len(filas)} comprobantes pendientes")
                dlg_marcar.open()
            except Exception as ex:
                ui.notify(f"Error al abrir pendientes: {ex}", type="negative")

        def _ejecutar_marcado_individual() -> None:
            try:
                mod_pend = cargar_modulo_servicio(
                    "sr_backoffice.facturas_proveedores.proc_pendientes_erp"
                )
                mod_out = cargar_modulo_servicio(
                    "sr_backoffice.facturas_proveedores.out_excel_facturas"
                )
                claves_a_marcar = [r["clave"] for r in tabla_pend.selected if r.get("clave")]
                texto_pegado = (txt_pegar_numeros.value or "").strip()
                encontradas_txt = []
                if texto_pegado:
                    tokens = [t.strip() for t in re.split(r"[\n,;\s]+", texto_pegado) if t.strip()]
                    _, encontradas_txt = mod_pend.marcar_comprobantes_por_terminos(tokens)

                if not claves_a_marcar and not encontradas_txt:
                    ui.notify(
                        "No se seleccionó ningún comprobante ni se ingresaron números válidos.",
                        type="warning",
                    )
                    return

                nuevos_check = (
                    mod_pend.marcar_como_cargado(claves_a_marcar) if claves_a_marcar else 0
                )
                total_nuevos = nuevos_check + len(encontradas_txt)
                pend_restantes = mod_pend.calcular_pendientes(verbose=False)
                ruta_out, _ = resolver_ruta_prov("pendientes_erp")
                mod_out.generar_excel_pendientes_erp(pend_restantes, ruta_out)
                dlg_marcar.close()
                ui.notify(
                    f"Marcado completado: {total_nuevos} comprobante(s) asentados. Pendientes restantes: {len(pend_restantes)}",
                    type="positive",
                )
            except Exception as ex:
                ui.notify(f"Error al marcar comprobantes: {ex}", type="negative")

        ui.button(
            "Procesar Todos los Proveedores",
            icon="play_arrow",
            on_click=confirmar_procesar_prov,
        ).props("color=primary no-caps").classes("w-full text-sm font-bold")

        ui.label("Reportes y Revisión").classes(
            "text-[11px] font-bold uppercase tracking-wider sr-muted mt-1"
        )
        with ui.row().classes("w-full gap-2 flex-wrap"):
            ui.button(
                "Duplicados", icon="content_copy", on_click=lambda: abrir_ruta_prov("_duplicados")
            ).props("outline dense no-caps").classes("flex-1 text-xs sr-border sr-text")
            ui.button(
                "Errores / Revisión",
                icon="error_outline",
                on_click=lambda: abrir_ruta_prov("_error_revision"),
            ).props("outline color=negative dense no-caps").classes("flex-1 text-xs")
            ui.button(
                "Histórico / Índice",
                icon="menu_book",
                on_click=lambda: abrir_ruta_prov("indice"),
            ).props("outline dense no-caps").classes("flex-1 text-xs sr-border sr-text")
            ui.button(
                "Abrir Lote Actual",
                icon="table_view",
                on_click=lambda: abrir_ruta_prov("lote_actual"),
            ).props("outline color=secondary dense no-caps").classes("flex-1 text-xs font-semibold")
            ui.button(
                f"Abrir Pendientes {erp_nombre}",
                icon="pending_actions",
                on_click=lambda: abrir_ruta_prov("pendientes_erp"),
            ).props("outline color=warning dense no-caps").classes("flex-1 text-xs font-semibold")

        ui.label(f"Gestión de Pendientes en {erp_nombre}").classes(
            "text-[11px] font-bold uppercase tracking-wider sr-muted mt-1"
        )
        with ui.row().classes("w-full gap-2 flex-wrap"):
            ui.button(
                "Actualizar Pendientes vs Subdiario",
                icon="sync",
                on_click=lambda: ejecutar_tarea(
                    f"Actualizar Pendientes {erp_nombre}", run_actualizar_pendientes_erp
                ),
            ).props("outline color=secondary dense no-caps").classes("flex-1 text-xs font-semibold")
            ui.button(
                "Marcar comprobantes particulares...",
                icon="checklist",
                on_click=abrir_dialogo_marcar_individuales,
            ).props("outline color=warning dense no-caps").classes("flex-1 text-xs font-semibold")
            ui.button(
                "Marcar todo el lote actual como cargado",
                icon="task_alt",
                on_click=marcar_lote_cargado_prov,
            ).props("outline color=positive dense no-caps").classes("flex-1 text-xs font-semibold")

    # ----------------------------------------------------
    # BLOQUE 3: RESULTADOS RECIENTES
    # ----------------------------------------------------
    render_bloque_resultados(
        carpetas=dir_resultados,
        limite=5,
        titulo="Resultados Recientes",
        subtitulo="Últimos reportes generados (Lote Actual, Índice y Pendientes ERP).",
        log_console_ref=log_console_ref,
    )
