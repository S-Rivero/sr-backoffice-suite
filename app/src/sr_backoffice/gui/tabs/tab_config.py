"""
SR BackOffice Suite — Pestaña Final: Configuración, Entorno Externo y Gestión de Módulos.
"""

from __future__ import annotations

from pathlib import Path
from typing import Any, Callable, Dict, Optional, Tuple

from sr_backoffice.core.paths import (
    DIR_CONFIG,
    DIR_SUITE,
    cargar_entorno_con_origen,
    get_datos_root,
    get_dependencias_modulo,
    get_external_path,
    listar_modulos,
    recargar_paths,
)
from sr_backoffice.core.sync_carpetas import mover_orden_gui
from sr_backoffice.gui.components.config_dialogs import (
    abrir_dialogo_editar_entorno_local,
    abrir_dialogo_mover_modulo,
    abrir_dialogo_renombrar_modulo,
)
from sr_backoffice.gui.components.fs_actions import abrir_path_so
from sr_backoffice.gui.components.ui_kit import page_header, section_card, status_badge
from sr_backoffice.gui.theme import guardar_preferencia_local
from sr_backoffice.services import ejecutar_servicio

_TONO_ORIGEN: Dict[str, str] = {
    "os.environ": "primary",
    ".env": "info",
    "entorno.local.json": "warn",
    "entorno.json": "info",
    "default": "muted",
}


def esta_ocupado_runner(
    state: Dict[str, Any],
    log_console_ref: Dict[str, Any],
) -> Tuple[bool, str]:
    """
    Helper testeable de bloqueo por concurrencia.
    Devuelve `(True, titulo_tarea)` si `TaskRunner` o `state['ejecutando']` están activos.
    """
    runner = log_console_ref.get("runner") if isinstance(log_console_ref, dict) else None
    runner_activo = bool(getattr(runner, "is_running", False))
    state_activo = bool(state.get("ejecutando")) if isinstance(state, dict) else False

    if runner_activo or state_activo:
        titulo = getattr(runner, "current_title", None) or "otra tarea en curso"
        return True, str(titulo)
    return False, ""


def _resolver_externa_segura(clave: str) -> Optional[Path]:
    try:
        return get_external_path(clave)
    except KeyError:
        return None


def construir_tab_config(
    state: Dict[str, Any],
    ejecutar_tarea: Callable[..., Any],
    log_console_ref: Dict[str, Any],
) -> None:
    """Construye el panel de Configuración, Entorno Activo y Gestión de Módulos."""
    from nicegui import ui

    def verificar_disponible() -> Tuple[bool, str]:
        return esta_ocupado_runner(state, log_console_ref)

    def _on_cambio_aplicado(requiere_f5: bool) -> None:
        recargar_paths()
        panel_rutas_core.refresh()
        if requiere_f5:
            ui.notify(
                "Cambio aplicado. Recargá la ventana (F5) para reflejar el nuevo orden de pestañas.",
                type="info",
                icon="refresh",
                duration=6000,
            )

    def run_sync_carpetas() -> bool:
        creadas = ejecutar_servicio("core.sync_asegurar")
        renombres = ejecutar_servicio("core.sync_disco")
        recargar_paths()
        print(
            f"[OK] Estructura asegurada ({len(creadas)} nuevas) "
            f"| Renombres sincronizados: {len(renombres)}"
        )
        panel_rutas_core.refresh()
        return True

    def disparar_sync_carpetas() -> Any:
        ocupado, tarea = verificar_disponible()
        if ocupado:
            ui.notify(
                f"Operación bloqueada: hay una tarea en ejecución ({tarea}). Esperá a que finalice.",
                type="warning",
                icon="lock",
            )
            return None
        return ejecutar_tarea("Asegurar Estructura y Accesos Directos", run_sync_carpetas)

    def recargar_vista_rutas() -> None:
        recargar_paths()
        panel_rutas_core.refresh()
        ui.notify(
            "Configuración de rutas y entorno recargada.",
            type="info",
            icon="refresh",
        )

    def cambiar_orden_gui_modulo(slug: str, nuevo_orden: int, actual: int) -> None:
        if nuevo_orden == actual:
            return
        ocupado, tarea = verificar_disponible()
        if ocupado:
            ui.notify(
                f"Operación bloqueada: hay una tarea en ejecución ({tarea}). Esperá a que finalice.",
                type="warning",
                icon="lock",
            )
            panel_rutas_core.refresh()
            return
        try:
            mover_orden_gui(slug, nuevo_orden)
            recargar_paths()
            panel_rutas_core.refresh()
            ui.notify(
                f"Orden de pestaña actualizado ({slug} → GUI #{nuevo_orden}). "
                "Recargá la UI (F5) para reflejarlo en la navegación.",
                type="positive",
                icon="tab",
                duration=5000,
            )
        except Exception as exc:
            ui.notify(f"No se pudo cambiar orden GUI: {exc}", type="negative")
            panel_rutas_core.refresh()

    page_header(
        emoji="⚙️",
        titulo="Configuración, Rutas Dinámicas y Módulos",
        subtitulo="Precedencia de entorno: os.environ > .env > entorno.local.json > entorno.json",
        periodo_badge=("Sin período", "muted"),
        folder_buttons=[
            ("Recargar Rutas", "refresh", recargar_vista_rutas),
            ("Abrir config/", "folder_open", lambda: abrir_path_so(DIR_CONFIG, True, ui.notify)),
        ],
    )

    with ui.row().classes("w-full justify-end"):
        ui.button(
            "Asegurar estructura y accesos directos",
            icon="sync",
            on_click=disparar_sync_carpetas,
        ).props("color=primary dense no-caps").classes("text-xs px-3 font-bold")

    @ui.refreshable
    def panel_rutas_core() -> None:
        ent_origen = cargar_entorno_con_origen()
        datos_root = get_datos_root()
        prov_arch = _resolver_externa_segura("PROV_ARCHIVE_DIR")
        golden_dir = _resolver_externa_segura("GOLDEN_MASTER_DIR")
        mod_json = DIR_CONFIG / "modulos.json"
        ent_json = DIR_CONFIG / "entorno.json"

        val_datos, origen_datos = ent_origen.get("SR_DATA_DIR", ("", "default"))
        val_prov, origen_prov = ent_origen.get("PROV_ARCHIVE_DIR", ("", "default"))
        val_golden, origen_golden = ent_origen.get("GOLDEN_MASTER_DIR", ("", "default"))
        demo_val, origen_demo = ent_origen.get("SR_DEMO_MODE", ("0", "default"))

        # 1. Tarjeta de Entorno Activo con origen y edición segura
        with section_card("p-4"):
            with ui.row().classes("w-full items-center justify-between flex-wrap gap-2"):
                ui.label("🧭 Entorno Activo").classes("text-sm font-bold sr-heading")
                with ui.row().classes("items-center gap-1.5"):
                    status_badge(
                        f"SR_DEMO_MODE={demo_val} ({origen_demo})",
                        tone=_TONO_ORIGEN.get(origen_demo, "muted"),
                    )
                    ui.button(
                        "Editar",
                        icon="edit",
                        on_click=lambda v=demo_val, o=origen_demo: abrir_dialogo_editar_entorno_local(
                            clave="SR_DEMO_MODE",
                            etiqueta="Modo DEMO (SR_DEMO_MODE)",
                            valor_actual=v,
                            origen_actual=o,
                            verificar_disponible=verificar_disponible,
                            on_guardado=panel_rutas_core.refresh,
                        ),
                    ).props("outline dense no-caps").classes(
                        "text-[11px] px-2 sr-border sr-text"
                    ).tooltip("Editar SR_DEMO_MODE en entorno.local.json")

            filas_entorno = (
                ("Raíz Suite", DIR_SUITE, True, "default", None, ""),
                ("Raíz Datos (datos/)", datos_root, True, origen_datos, "SR_DATA_DIR", val_datos or str(datos_root)),
                ("Archivo Proveedores (PROV_ARCHIVE_DIR)", prov_arch, True, origen_prov, "PROV_ARCHIVE_DIR", val_prov or (str(prov_arch) if prov_arch else "")),
                ("Golden Master (GOLDEN_MASTER_DIR)", golden_dir, True, origen_golden, "GOLDEN_MASTER_DIR", val_golden or (str(golden_dir) if golden_dir else "")),
                ("Config Módulos (modulos.json)", mod_json, False, "default", None, ""),
                ("Config Entorno (entorno.json)", ent_json, False, "entorno.json", None, ""),
            )
            for etiqueta, ruta_item, es_dir_item, origen, clave_env, val_raw in filas_entorno:
                with ui.row().classes(
                    "w-full items-center justify-between sr-card-alt px-3 py-2 gap-2"
                ):
                    with ui.column().classes("gap-0.5 flex-1 min-w-0 overflow-hidden"):
                        with ui.row().classes("items-center gap-2 flex-wrap"):
                            ui.label(etiqueta).classes("text-xs font-semibold sr-heading")
                            status_badge(
                                origen,
                                tone=_TONO_ORIGEN.get(origen, "muted"),
                                extra_classes="text-[10px] py-0.5 px-2 font-mono",
                            )
                        ui.label(str(ruta_item) if ruta_item else "(no configurado)").classes(
                            "text-[11px] font-mono sr-primary-text truncate"
                        )
                    with ui.row().classes("items-center gap-1 flex-nowrap"):
                        if clave_env is not None:
                            ui.button(
                                "Editar",
                                icon="edit",
                                on_click=lambda k=clave_env, et=etiqueta, v=val_raw, o=origen: abrir_dialogo_editar_entorno_local(
                                    clave=k,
                                    etiqueta=et,
                                    valor_actual=v,
                                    origen_actual=o,
                                    verificar_disponible=verificar_disponible,
                                    on_guardado=panel_rutas_core.refresh,
                                ),
                            ).props("outline dense no-caps").classes(
                                "text-[11px] px-2 sr-border sr-text"
                            ).tooltip(f"Editar {clave_env} en entorno.local.json")
                        if ruta_item is not None:
                            ui.button(
                                icon="folder_open" if es_dir_item else "description",
                                on_click=lambda p=ruta_item, d=es_dir_item: abrir_path_so(
                                    p, d, ui.notify
                                ),
                            ).props("flat dense").classes("sr-primary-text").tooltip(
                                f"Abrir {etiqueta}"
                            )

        # 1.5 Tarjeta compacta: Preferencias de Interfaz (Local)
        with section_card("p-4"):
            with ui.row().classes("w-full items-center justify-between flex-wrap gap-2"):
                with ui.column().classes("gap-0.5"):
                    ui.label("🎨 Preferencias de Interfaz (Local)").classes(
                        "text-sm font-bold sr-heading"
                    )
                    ui.label(
                        "Preferencias visuales guardadas localmente en app/config/entorno.local.json."
                    ).classes("text-[11px] sr-muted")

                def _on_toggle_sidebar_ids(e: Any) -> None:
                    mostrar = bool(e.value)
                    state["sidebar_show_ids"] = mostrar
                    guardar_preferencia_local("GUI_SIDEBAR_SHOW_IDS", mostrar)
                    cb_ids = log_console_ref.get("set_sidebar_show_ids")
                    if callable(cb_ids):
                        cb_ids(mostrar)

                ui.switch(
                    "Mostrar IDs numéricos (01..07) en barra lateral",
                    value=bool(state.get("sidebar_show_ids", False)),
                    on_change=_on_toggle_sidebar_ids,
                ).props("dense color=primary").classes("text-xs sr-text")

        # 2. Panel vivo de Módulos Registrados
        mods = listar_modulos(orden="id")
        total_mods = len(mods)
        opciones_gui = {i: f"GUI #{i}" for i in range(1, total_mods + 1)}

        with section_card("p-4"):
            with ui.row().classes("w-full items-center justify-between flex-wrap gap-2"):
                ui.label(f"📦 Módulos Registrados ({total_mods})").classes(
                    "text-sm font-bold sr-heading"
                )
                ui.label("Mover (id) · Orden pestaña (orden_gui) · Renombrar carpeta").classes(
                    "text-[11px] sr-muted"
                )

            for m in mods:
                existe = m["ruta"].exists()
                deps = get_dependencias_modulo(m["slug"])
                orden_gui_actual = int(m["orden_gui"])

                with ui.row().classes(
                    "w-full items-center justify-between sr-card-alt px-3 py-2.5 gap-2 flex-wrap"
                ):
                    with ui.column().classes("gap-0.5 flex-1 min-w-[220px] overflow-hidden"):
                        with ui.row().classes("items-center gap-2 flex-wrap"):
                            status_badge(
                                m["id"],
                                tone="primary",
                                extra_classes="text-[10px] py-0.5 px-2 font-mono",
                            )
                            ui.label(m["titulo_gui"]).classes("text-xs font-bold sr-heading")
                            ui.label(f"({m['slug']})").classes(
                                "text-[11px] font-mono sr-muted"
                            )
                            status_badge(
                                "OK" if existe else "PENDIENTE",
                                tone="ok" if existe else "warn",
                                extra_classes="text-[10px] py-0.5 px-2",
                            )
                        ui.label(m["carpeta"]).classes(
                            "text-[11px] font-mono sr-primary-text truncate"
                        )
                        if deps:
                            deps_txt = ", ".join(
                                f"{d['modulo']}/{d['subcarpeta']}" for d in deps
                            )
                            ui.label(f"↳ lee: {deps_txt}").classes(
                                "text-[10px] sr-muted font-mono"
                            )

                    with ui.row().classes("items-center gap-1.5 flex-wrap"):
                        sel_gui = ui.select(
                            options=opciones_gui,
                            value=orden_gui_actual,
                        ).props("outlined dense options-dense").classes(
                            "w-24 text-[11px]"
                        )
                        sel_gui.tooltip("Cambiar orden de pestaña (sin mover carpetas)")
                        sel_gui.on_value_change(
                            lambda e, s=m["slug"], act=orden_gui_actual: cambiar_orden_gui_modulo(
                                s, int(e.value), act
                            )
                        )

                        ui.button(
                            "Mover",
                            icon="swap_vert",
                            on_click=lambda mod=m: abrir_dialogo_mover_modulo(
                                modulo=mod,
                                total_modulos=total_mods,
                                verificar_disponible=verificar_disponible,
                                ejecutar_tarea=ejecutar_tarea,
                                on_cambio_aplicado=_on_cambio_aplicado,
                            ),
                        ).props("outline dense no-caps").classes(
                            "text-[11px] px-2 sr-border sr-text"
                        ).tooltip("Cambiar posición física (id) con vista previa")

                        ui.button(
                            "Renombrar",
                            icon="drive_file_rename_outline",
                            on_click=lambda mod=m: abrir_dialogo_renombrar_modulo(
                                modulo=mod,
                                verificar_disponible=verificar_disponible,
                                ejecutar_tarea=ejecutar_tarea,
                                on_cambio_aplicado=_on_cambio_aplicado,
                            ),
                        ).props("outline color=secondary dense no-caps").classes(
                            "text-[11px] px-2"
                        ).tooltip("Renombrar carpeta visible (sin alterar slug)")

                        ui.button(
                            icon="folder_open",
                            on_click=lambda p=m["ruta"]: abrir_path_so(p, True, ui.notify),
                        ).props("flat dense").classes("sr-primary-text").tooltip(
                            f"Abrir {m['carpeta']}"
                        )

    panel_rutas_core()
