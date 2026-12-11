"""
SR BackOffice Suite — Pestaña 03: Facturas de Proveedores (PDFs, Índice y Pendientes ERP).
"""

from __future__ import annotations

import re
from typing import Any, Callable, Dict

from sr_backoffice.core.config_negocio import get_erp_config
from sr_backoffice.core.paths import get_path
from sr_backoffice.gui.components.fs_actions import abrir_path_so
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


def construir_tab_proveedores(
    state: Dict[str, Any],
    ejecutar_tarea: Callable[..., Any],
    log_console_ref: Dict[str, Any],
) -> None:
    """Construye el panel de Facturas de Proveedores y marcado de pendientes ERP."""
    from nicegui import ui

    _ = (state, log_console_ref)
    erp_nombre = _nombre_erp()
    cols_tabla_pend = [
        {"name": "proveedor", "label": "Proveedor", "field": "proveedor", "sortable": True, "align": "left"},
        {"name": "comprobante", "label": f"Comprobante {erp_nombre}", "field": "comprobante", "sortable": True, "align": "center"},
        {"name": "fecha", "label": "Fecha", "field": "fecha", "sortable": True, "align": "center"},
        {"name": "total", "label": "Total", "field": "total", "sortable": True, "align": "right"},
    ]

    ui.label("Módulo Facturas de Proveedores (todos los PDFs):").classes(
        "text-sm font-bold text-violet-300 mt-1"
    )

    with ui.card().classes(
        "bg-slate-900 border border-slate-800 p-5 rounded-2xl flex flex-col gap-4 hover:border-violet-600 transition-all shadow-md"
    ):
        with ui.row().classes("w-full items-center justify-between"):
            with ui.column().classes("gap-1"):
                ui.label("🧾 Procesar todos los PDFs de proveedores").classes(
                    "font-bold text-slate-100 text-base"
                )
                ui.label(
                    "Procesa en un solo paso las bandejas de entrada (Andreani, LinkedStore, DLocal, Mercado Libre), archiva, deduplica y genera el Lote Actual y el Índice"
                ).classes("text-xs text-slate-400")
            ui.icon("receipt_long", size="32px", color="teal")

        def run_facturas_todos_prov() -> bool:
            return ejecutar_servicio("proveedores.pipeline") == 0

        def abrir_ruta_prov(clave: str) -> None:
            ruta, es_dir = resolver_ruta_prov(clave)
            abrir_path_so(ruta, es_dir, ui.notify)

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

        with ui.dialog() as dlg_erp, ui.card().classes("bg-slate-900 border border-amber-600"):
            ui.label(f"Recordatorio: actualizar Subdiario de Compras {erp_nombre}").classes(
                "font-bold text-amber-300"
            )
            lbl_fecha_erp = ui.label("").classes("text-sm text-slate-300")
            ui.label(
                f"El cruce de pendientes usa el subdiario exportado de {erp_nombre}. Si no está actualizado, aparecerán como pendientes facturas ya cargadas."
            ).classes("text-xs text-slate-400 max-w-md")
            with ui.row().classes("w-full justify-end gap-2"):
                ui.button("Cancelar", on_click=dlg_erp.close).props("flat dark")
                ui.button(
                    "Procesar igual", icon="play_arrow", on_click=_procesar_igual_prov
                ).props("color=primary")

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
            "bg-slate-900 border border-slate-700 p-6 rounded-2xl w-[920px] max-w-[95vw] flex flex-col gap-3"
        ):
            with ui.row().classes("w-full items-center justify-between"):
                with ui.row().classes("items-center gap-2"):
                    ui.icon("checklist", size="24px", color="amber")
                    ui.label(f"Marcar Comprobantes como Cargados en {erp_nombre}").classes(
                        "font-bold text-base text-slate-100"
                    )
                ui.button(icon="close", on_click=dlg_marcar.close).props("flat round dense")

            ui.label(
                "Seleccioná uno o varios comprobantes de la lista de pendientes, o pegá números de comprobante para asentarlos manualmente como ya cargados en el ERP."
            ).classes("text-xs text-slate-400")

            with ui.expansion(
                "Pegar números de comprobante manualmente", icon="content_paste"
            ).classes("w-full text-xs text-slate-300 border border-slate-800 rounded-lg"):
                txt_pegar_numeros = ui.textarea(
                    placeholder="Pegar números (ej: 00448413, 0011-02271090), separados por coma, espacio o enter"
                ).props("dense dark rows=2").classes("w-full text-xs")

            with ui.row().classes("w-full items-center gap-2 mt-1"):
                input_buscar_pend = ui.input(
                    placeholder="Buscar por proveedor, comprobante, número..."
                ).props("dense dark clearable").classes("flex-1 text-xs")
                lbl_total_pend = ui.label("").classes("text-xs font-bold text-amber-400")

            tabla_pend = ui.table(
                columns=cols_tabla_pend,
                rows=[],
                selection="multiple",
                row_key="id",
                pagination={"rowsPerPage": 7},
            ).props("dense dark").classes("w-full text-xs")
            tabla_pend.bind_filter_from(input_buscar_pend, "value")

            with ui.row().classes("w-full items-center justify-between mt-2"):
                with ui.row().classes("gap-2"):
                    ui.button(
                        "Seleccionar todos",
                        on_click=lambda: tabla_pend.selected.extend(
                            [r for r in tabla_pend.rows if r not in tabla_pend.selected]
                        ),
                    ).props("outline dark dense").classes("text-xs")
                    ui.button(
                        "Limpiar selección", on_click=lambda: tabla_pend.selected.clear()
                    ).props("outline dark dense").classes("text-xs")

                with ui.row().classes("gap-2"):
                    ui.button("Cancelar", on_click=dlg_marcar.close).props("flat dark")
                    ui.button(
                        "Marcar seleccionados",
                        icon="task_alt",
                        on_click=lambda: _ejecutar_marcado_individual(),
                    ).props("color=positive dark").classes("font-bold text-xs")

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

        with ui.row().classes("w-full gap-2 mt-2"):
            ui.button(
                "Procesar Todos los Proveedores",
                icon="play_arrow",
                on_click=confirmar_procesar_prov,
            ).props("dark color=primary").classes("flex-1 text-sm font-bold")

        with ui.row().classes("w-full gap-2"):
            for lbl_p, clave_p in (
                ("Andreani", "andreani"),
                ("LinkedStore", "linkedstore"),
                ("DLocal", "dlocal"),
                ("Mercado Libre", "mercadolibre"),
            ):
                ui.button(
                    lbl_p,
                    icon="folder_open",
                    on_click=lambda c=clave_p: abrir_ruta_prov(c),
                ).props("outline dark color=amber").classes("flex-1 text-xs")

        with ui.row().classes("w-full gap-2"):
            ui.button(
                "Duplicados", icon="content_copy", on_click=lambda: abrir_ruta_prov("_duplicados")
            ).props("outline dark color=slate-300").classes("flex-1 text-xs")
            ui.button(
                "Errores / Revisión",
                icon="error_outline",
                on_click=lambda: abrir_ruta_prov("_error_revision"),
            ).props("outline dark color=red").classes("flex-1 text-xs")
            ui.button(
                "Histórico / Índice",
                icon="menu_book",
                on_click=lambda: abrir_ruta_prov("indice"),
            ).props("outline dark color=slate-300").classes("flex-1 text-xs")
            ui.button(
                "Abrir Lote Actual",
                icon="table_view",
                on_click=lambda: abrir_ruta_prov("lote_actual"),
            ).props("outline dark color=teal").classes("flex-1 text-xs font-semibold")
            ui.button(
                f"Abrir Pendientes {erp_nombre}",
                icon="pending_actions",
                on_click=lambda: abrir_ruta_prov("pendientes_erp"),
            ).props("outline dark color=amber").classes("flex-1 text-xs font-semibold")

        with ui.row().classes("w-full gap-2"):
            ui.button(
                "Actualizar Pendientes vs Subdiario",
                icon="sync",
                on_click=lambda: ejecutar_tarea(
                    f"Actualizar Pendientes {erp_nombre}", run_actualizar_pendientes_erp
                ),
            ).props("outline dark color=teal").classes("flex-1 text-xs font-semibold")
            ui.button(
                "Marcar comprobantes particulares...",
                icon="checklist",
                on_click=abrir_dialogo_marcar_individuales,
            ).props("outline dark color=amber").classes("flex-1 text-xs font-semibold")
            ui.button(
                "Marcar todo el lote actual como cargado",
                icon="task_alt",
                on_click=marcar_lote_cargado_prov,
            ).props("outline dark color=positive").classes("flex-1 text-xs font-semibold")
