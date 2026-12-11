"""
SR BackOffice Suite — Pestaña 06: Nivelación de Precios Web (Data-Driven por plataforma).
"""

from __future__ import annotations

import shutil
from typing import Any, Callable, Dict, List, Optional

from sr_backoffice.core.config_negocio import get_erp_config, get_tiendas
from sr_backoffice.gui.components.fs_actions import abrir_path_so
from sr_backoffice.gui.scanners import (
    listar_lotes_nivelacion,
    obtener_ultimo_lote_nivelacion,
)
from sr_backoffice.services import cargar_modulo_servicio, ejecutar_servicio


def _tiendas_web_habilitadas() -> List[Dict[str, Any]]:
    try:
        return [
            t
            for t in get_tiendas(solo_habilitadas=True)
            if bool((t.get("precios_web") or {}).get("habilitado", False))
        ]
    except Exception:
        return []


def construir_tab_precios_web(
    state: Dict[str, Any],
    ejecutar_tarea: Callable[..., Any],
    log_console_ref: Dict[str, Any],
) -> None:
    """Construye el panel de Nivelación de Precios Web (Gestión de Lotes y Exportables)."""
    from nicegui import ui

    tiendas_web = _tiendas_web_habilitadas()
    nombres_tiendas = ", ".join(
        str(t.get("nombre") or t.get("codigo", "")).strip() for t in tiendas_web
    ) or "Tiendas Web"
    codigos_tiendas = [
        str(t.get("codigo", "")).strip().upper() for t in tiendas_web if str(t.get("codigo", "")).strip()
    ]
    erp_nombre = str(get_erp_config().get("nombre", "ERP")).strip() or "ERP"

    ui.label(
        f"Actualización Unificada de Listas de Precios Web ({nombres_tiendas}):"
    ).classes("text-sm font-bold text-violet-300 mt-1")

    def _lp_listar_lotes() -> List[str]:
        try:
            return listar_lotes_nivelacion()
        except Exception:
            return []

    lotes_init = _lp_listar_lotes()
    if lotes_init and not state.get("lp_lote_sel"):
        try:
            state["lp_lote_sel"] = obtener_ultimo_lote_nivelacion() or lotes_init[-1]
        except Exception:
            state["lp_lote_sel"] = lotes_init[-1]

    # Card 1: Gestión de Lotes & Maestro
    with ui.card().classes(
        "bg-slate-900 border border-slate-800 p-4 rounded-2xl flex flex-col gap-3 shadow-md"
    ):
        ui.label("📁 1. Crear Nuevo Lote / Maestro de Configuración").classes(
            "font-bold text-slate-100 text-sm"
        )
        with ui.row().classes("w-full items-center gap-3"):
            ui.input(
                label="Nombre del Nuevo Lote (ej. L76_2026-11)",
                value=state["lp_nuevo_lote"],
                on_change=lambda e: state.update({"lp_nuevo_lote": e.value}),
            ).props("dense dark outlined").classes("flex-1 text-xs")
            ui.checkbox(
                "Copiar Plantilla Lista Nueva",
                value=state["lp_copiar_plantilla"],
                on_change=lambda e: state.update({"lp_copiar_plantilla": e.value}),
            ).props("dark dense").classes("text-xs")

        with ui.row().classes("w-full gap-2 flex-wrap"):

            def crear_lote_web() -> None:
                nombre = (state.get("lp_nuevo_lote") or "").strip()
                if not nombre:
                    ui.notify("Ingrese un nombre de lote válido (ej. L76_2026-11).", type="warning")
                    return
                try:
                    mod_cfg = cargar_modulo_servicio("sr_backoffice.nivelacion_precios.cfg_maestro")
                    mod_cfg.generar_maestro_equivalencias(sobrescribir=False)
                    pl_path = mod_cfg.generar_plantilla_lista_nueva(sobrescribir=False)
                    rutas = ejecutar_servicio("precios.crear_lote", nombre)
                    if state.get("lp_copiar_plantilla"):
                        dest_pl = rutas["entrada"] / f"Lista_{nombre}.xlsx"
                        if not dest_pl.exists():
                            shutil.copy2(pl_path, dest_pl)
                    refrescar_lotes_lp(seleccionar=nombre)
                    ui.notify(
                        f"Lote '{nombre}' creado correctamente.",
                        type="positive",
                        icon="check_circle",
                    )
                    if log_console_ref.get("log") is not None:
                        log_console_ref["log"].push(f"[LP] Lote creado: {rutas['entrada']}")
                except Exception as ex:
                    ui.notify(f"Error al crear lote: {ex}", type="negative")

            def abrir_maestro_dir() -> None:
                mod_cfg = cargar_modulo_servicio("sr_backoffice.nivelacion_precios.cfg_maestro")
                mod_cfg.asegurar_directorios()
                abrir_path_so(mod_cfg.dir_maestro(), True, ui.notify)

            def abrir_maestro_excel() -> None:
                mod_cfg = cargar_modulo_servicio("sr_backoffice.nivelacion_precios.cfg_maestro")
                p = mod_cfg.generar_maestro_equivalencias(sobrescribir=False)
                abrir_path_so(p, False, ui.notify)

            def abrir_plantilla_excel() -> None:
                mod_cfg = cargar_modulo_servicio("sr_backoffice.nivelacion_precios.cfg_maestro")
                p = mod_cfg.generar_plantilla_lista_nueva(sobrescribir=False)
                abrir_path_so(p, False, ui.notify)

            ui.button("+ Crear Lote", icon="create_new_folder", on_click=crear_lote_web).props(
                "dark color=teal dense"
            ).classes("text-xs font-semibold px-3")
            ui.button("📂 Carpeta 3_Maestro", on_click=abrir_maestro_dir).props(
                "outline dark color=violet dense"
            ).classes("text-xs px-2")
            ui.button("📊 Maestro Excel", on_click=abrir_maestro_excel).props(
                "outline dark color=amber dense"
            ).classes("text-xs px-2")
            ui.button("📄 Plantilla Lista", on_click=abrir_plantilla_excel).props(
                "outline dark color=teal dense"
            ).classes("text-xs px-2")

    # Card 2: Ejecución de Nivelación y Exportables
    with ui.card().classes(
        "bg-slate-900 border border-slate-800 p-4 rounded-2xl flex flex-col gap-3 hover:border-violet-600 transition-all shadow-md"
    ):
        ui.label("🚀 2. Ejecutar Nivelación Unificada y Generar Importables").classes(
            "font-bold text-slate-100 text-sm"
        )
        ui.label(
            "Grupo 1: Lista c/IVA + Tiendas Base (aislado de ML) → Grupo 2: ML vs (Base + recargo) + bultos TN + comparativa 7 solapas + importables."
        ).classes("text-xs text-slate-400")

        with ui.row().classes("w-full items-center gap-2"):
            sel_lote_lp = ui.select(
                label="Lote a procesar",
                options=lotes_init,
                value=state.get("lp_lote_sel"),
                on_change=lambda e: state.update({"lp_lote_sel": e.value}),
            ).props("dense options-dense dark outlined").classes("flex-1 text-xs")

            def refrescar_lotes_lp(seleccionar: Optional[str] = None) -> None:
                nuevos = _lp_listar_lotes()
                sel_lote_lp.options = nuevos
                if seleccionar and seleccionar in nuevos:
                    sel_lote_lp.value = seleccionar
                    state["lp_lote_sel"] = seleccionar
                elif state.get("lp_lote_sel") not in nuevos:
                    sel_lote_lp.value = nuevos[-1] if nuevos else None
                    state["lp_lote_sel"] = sel_lote_lp.value
                sel_lote_lp.update()

            ui.button(icon="refresh", on_click=lambda: refrescar_lotes_lp()).props(
                "outline dark color=teal dense"
            ).tooltip("Refrescar lista de lotes")

        lp_status_box = ui.column().classes(
            "w-full bg-slate-950/70 p-3 rounded-xl border border-slate-800 gap-1"
        )
        with lp_status_box:
            ui.label(
                'Presioná "Verificar Insumos" para auditar los 4 archivos detectados en el lote.'
            ).classes("text-xs text-slate-500 italic")

        def verificar_insumos_lp() -> None:
            lote = state.get("lp_lote_sel")
            lp_status_box.clear()
            if not lote:
                with lp_status_box:
                    ui.label("No hay ningún lote seleccionado. Creá uno arriba primero.").classes(
                        "text-xs text-amber-400"
                    )
                return
            try:
                mod_cfg = cargar_modulo_servicio("sr_backoffice.nivelacion_precios.cfg_maestro")
                mod_in = cargar_modulo_servicio("sr_backoffice.nivelacion_precios.in_tiendas")
                rutas = mod_cfg.obtener_rutas_lote(lote)
                det = mod_in.detectar_archivos_lote(
                    rutas["entrada"],
                    usar_mas_reciente=state["lp_usar_mas_reciente"],
                    permitir_parcial=True,
                )
                with lp_status_box:
                    ui.label(f"Insumos detectados en '{lote}':").classes(
                        "text-xs font-bold text-teal-300"
                    )
                    roles_mostrar = ["LISTA_NUEVA"] + (
                        list(det.plataformas.keys()) if det.plataformas else codigos_tiendas
                    )
                    for rol in roles_mostrar:
                        p = det.archivos.get(rol)
                        if p:
                            ui.label(f"✔ {rol:11s}: {p.name}").classes(
                                "text-xs text-emerald-400 font-mono"
                            )
                        else:
                            ui.label(f"✖ {rol:11s}: (no encontrado)").classes(
                                "text-xs text-amber-400 font-mono"
                            )
                    for adv in det.advertencias:
                        ui.label(f"⚠ {adv}").classes("text-xs text-amber-300")
            except Exception as ex:
                with lp_status_box:
                    ui.label(f"⚠ {ex}").classes("text-xs text-rose-400")

        with ui.row().classes("w-full items-center gap-4 flex-wrap"):
            ui.checkbox(
                "Simulación (--dry-run)",
                value=state["lp_dry_run"],
                on_change=lambda e: state.update({"lp_dry_run": e.value}),
            ).props("dark dense").classes("text-xs")
            ui.checkbox(
                "Permitir parcial",
                value=state["lp_permitir_parcial"],
                on_change=lambda e: state.update({"lp_permitir_parcial": e.value}),
            ).props("dark dense").classes("text-xs")
            ui.checkbox(
                "Usar más reciente si hay colisión",
                value=state["lp_usar_mas_reciente"],
                on_change=lambda e: state.update({"lp_usar_mas_reciente": e.value}),
            ).props("dark dense").classes("text-xs")

        with ui.row().classes(
            "w-full items-center justify-between bg-slate-950/60 px-3 py-2 rounded-xl border border-amber-500/30"
        ):
            ui.switch(
                "Incorporar Ajustes Manuales (Combos / Alertas)",
                value=state["lp_aplicar_ajustes"],
                on_change=lambda e: state.update({"lp_aplicar_ajustes": e.value}),
            ).props("dark dense color=amber").classes("text-xs font-semibold text-amber-300")
            ui.label("OFF = ignora Ajustes_Manuales.xlsx").classes("text-[11px] text-slate-400")

        def run_actualizar_precios_web() -> bool:
            lote = state.get("lp_lote_sel")
            if not lote:
                raise ValueError("Seleccione o cree un lote primero.")
            ejecutar_servicio(
                "precios.actualizar_lote",
                lote=lote,
                dry_run=state["lp_dry_run"],
                permitir_parcial=state["lp_permitir_parcial"],
                usar_mas_reciente=state["lp_usar_mas_reciente"],
                aplicar_ajustes=state["lp_aplicar_ajustes"],
            )
            return True

        with ui.row().classes("w-full gap-2"):
            ui.button("🔍 Verificar Insumos", on_click=verificar_insumos_lp).props(
                "outline dark color=teal dense"
            ).classes("text-xs px-3")
            ui.button(
                "Ejecutar Actualización Precios Web",
                icon="play_arrow",
                on_click=lambda: ejecutar_tarea(
                    f"Precios Web ({state.get('lp_lote_sel') or '-'})",
                    run_actualizar_precios_web,
                ),
            ).props("dark color=primary dense").classes("flex-1 text-xs font-bold")

        with ui.row().classes("w-full gap-2 flex-wrap mt-1"):

            def abrir_entrada_lote_lp() -> None:
                mod_cfg = cargar_modulo_servicio("sr_backoffice.nivelacion_precios.cfg_maestro")
                lote = state.get("lp_lote_sel")
                if not lote:
                    mod_cfg.asegurar_directorios()
                    abrir_path_so(mod_cfg.dir_lotes(), True, ui.notify)
                    return
                abrir_path_so(mod_cfg.obtener_rutas_lote(lote)["entrada"], True, ui.notify)

            def abrir_resultados_lote_lp() -> None:
                mod_cfg = cargar_modulo_servicio("sr_backoffice.nivelacion_precios.cfg_maestro")
                lote = state.get("lp_lote_sel")
                if not lote:
                    mod_cfg.asegurar_directorios()
                    abrir_path_so(mod_cfg.dir_resultados(), True, ui.notify)
                    return
                abrir_path_so(mod_cfg.obtener_rutas_lote(lote)["resultados"], True, ui.notify)

            def _abrir_archivo_lote_lp(clave_archivo: str) -> None:
                lote = state.get("lp_lote_sel")
                if not lote:
                    ui.notify("Seleccione un lote primero.", type="warning")
                    return
                mod_cfg = cargar_modulo_servicio("sr_backoffice.nivelacion_precios.cfg_maestro")
                abrir_path_so(mod_cfg.obtener_rutas_lote(lote)[clave_archivo], False, ui.notify)

            def abrir_ajustes_manuales_lp() -> None:
                lote = state.get("lp_lote_sel")
                if not lote:
                    ui.notify("Seleccione un lote primero.", type="warning")
                    return
                mod_cfg = cargar_modulo_servicio("sr_backoffice.nivelacion_precios.cfg_maestro")
                mod_imp = cargar_modulo_servicio("sr_backoffice.nivelacion_precios.out_importables")
                r = mod_cfg.obtener_rutas_lote(lote)
                ultimo = mod_imp.resolver_ultimo_ajustes_manuales(r["ajustes_manuales"])
                if ultimo and ultimo.exists():
                    abrir_path_so(ultimo, False, ui.notify)
                else:
                    ui.notify(
                        f"Ejecutá el lote una vez para generar '{r['ajustes_manuales'].name}'.",
                        type="warning",
                    )

            ui.button("📥 Abrir Entrada Lote", on_click=abrir_entrada_lote_lp).props(
                "outline dark color=teal dense"
            ).classes("text-xs px-2")
            ui.button("📤 Abrir Resultados Lote", on_click=abrir_resultados_lote_lp).props(
                "outline dark color=teal dense"
            ).classes("text-xs px-2")
            ui.button(
                "📊 Abrir Comparativa Excel",
                on_click=lambda: _abrir_archivo_lote_lp("comparativa"),
            ).props("outline dark color=amber dense").classes("text-xs px-2")
            ui.button(
                "🗂️ Tabla Conciliadora",
                on_click=lambda: _abrir_archivo_lote_lp("tabla_conciliadora"),
            ).props("outline dark color=violet dense").classes("text-xs px-2")
            ui.button(
                f"📄 Lista {erp_nombre} Sin IVA",
                on_click=lambda: _abrir_archivo_lote_lp("lista_web_sin_iva"),
            ).props("outline dark color=violet dense").classes("text-xs px-2")
            ui.button("✏️ Ajustes Manuales", on_click=abrir_ajustes_manuales_lp).props(
                "outline dark color=amber dense"
            ).classes("text-xs px-2")
