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
    abrir_dialogo_mover_modulo,
    abrir_dialogo_renombrar_modulo,
)
from sr_backoffice.gui.components.fs_actions import abrir_path_so
from sr_backoffice.services import ejecutar_servicio

_COLOR_ORIGEN: Dict[str, str] = {
    "os.environ": "purple",
    ".env": "teal",
    "entorno.local.json": "amber",
    "entorno.json": "blue",
    "default": "grey",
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
                "Recargá la UI (F5) para reflejarlo en las pestañas superiores.",
                type="positive",
                icon="tab",
                duration=5000,
            )
        except Exception as exc:
            ui.notify(f"No se pudo cambiar orden GUI: {exc}", type="negative")
            panel_rutas_core.refresh()

    # Cabecera del panel
    with ui.row().classes(
        "w-full items-center justify-between bg-slate-900 border border-slate-800 p-4 rounded-2xl shadow-md flex-wrap gap-2"
    ):
        with ui.column().classes("gap-0"):
            ui.label("⚙️ Rutas Dinámicas, Entorno y Gestión de Módulos").classes(
                "font-bold text-sm text-violet-300"
            )
            ui.label(
                "Precedencia: os.environ > .env > entorno.local.json > entorno.json"
            ).classes("text-xs text-slate-400")
        with ui.row().classes("gap-2"):
            ui.button("Recargar Rutas", icon="refresh", on_click=recargar_vista_rutas).props(
                "outline dark color=teal dense"
            ).classes("text-xs px-2")
            ui.button(
                "Asegurar estructura y accesos directos",
                icon="sync",
                on_click=disparar_sync_carpetas,
            ).props("dark color=primary dense").classes("text-xs px-3 font-bold")

    @ui.refreshable
    def panel_rutas_core() -> None:
        ent_origen = cargar_entorno_con_origen()
        datos_root = get_datos_root()
        prov_arch = _resolver_externa_segura("PROV_ARCHIVE_DIR")
        golden_dir = _resolver_externa_segura("GOLDEN_MASTER_DIR")
        mod_json = DIR_CONFIG / "modulos.json"
        ent_json = DIR_CONFIG / "entorno.json"

        _, origen_datos = ent_origen.get("SR_DATA_DIR", ("", "default"))
        _, origen_prov = ent_origen.get("PROV_ARCHIVE_DIR", ("", "default"))
        _, origen_golden = ent_origen.get("GOLDEN_MASTER_DIR", ("", "default"))
        demo_val, origen_demo = ent_origen.get("SR_DEMO_MODE", ("0", "default"))

        # 1. Tarjeta de Entorno Activo con origen
        with ui.card().classes(
            "w-full bg-slate-900/80 border border-slate-800 p-4 rounded-2xl gap-2 shadow-md"
        ):
            with ui.row().classes("w-full items-center justify-between"):
                ui.label("🧭 Entorno Activo").classes("text-xs font-bold text-teal-300")
                ui.badge(
                    f"SR_DEMO_MODE={demo_val} ({origen_demo})",
                    color=_COLOR_ORIGEN.get(origen_demo, "grey"),
                ).classes("text-[10px] font-mono")

            filas_entorno = (
                ("Raíz Suite", DIR_SUITE, True, "default"),
                ("Raíz Datos (datos/)", datos_root, True, origen_datos),
                ("Archivo Proveedores (PROV_ARCHIVE_DIR)", prov_arch, True, origen_prov),
                ("Golden Master (GOLDEN_MASTER_DIR)", golden_dir, True, origen_golden),
                ("Config Módulos (modulos.json)", mod_json, False, "default"),
                ("Config Entorno (entorno.json)", ent_json, False, "entorno.json"),
            )
            for etiqueta, ruta_item, es_dir_item, origen in filas_entorno:
                with ui.row().classes(
                    "w-full items-center justify-between bg-slate-950/70 px-3 py-2 rounded-xl border border-slate-800 gap-2"
                ):
                    with ui.column().classes("gap-0 flex-1 overflow-hidden"):
                        with ui.row().classes("items-center gap-2"):
                            ui.label(etiqueta).classes("text-[11px] font-semibold text-slate-300")
                            ui.badge(
                                origen,
                                color=_COLOR_ORIGEN.get(origen, "grey"),
                            ).classes("text-[9px] font-mono")
                        ui.label(str(ruta_item) if ruta_item else "(no configurado)").classes(
                            "text-[11px] font-mono text-emerald-300 truncate"
                        )
                    if ruta_item is not None:
                        ui.button(
                            icon="folder_open" if es_dir_item else "description",
                            on_click=lambda p=ruta_item, d=es_dir_item: abrir_path_so(
                                p, d, ui.notify
                            ),
                        ).props("flat dark color=teal dense").tooltip(f"Abrir {etiqueta}")

        # 2. Panel vivo de Módulos Registrados
        mods = listar_modulos(orden="id")
        total_mods = len(mods)
        opciones_gui = {i: f"GUI #{i}" for i in range(1, total_mods + 1)}

        with ui.card().classes(
            "w-full bg-slate-900/80 border border-slate-800 p-4 rounded-2xl gap-2 shadow-md"
        ):
            with ui.row().classes("w-full items-center justify-between"):
                ui.label(f"📦 Módulos Registrados ({total_mods})").classes(
                    "text-xs font-bold text-teal-300"
                )
                ui.label("Mover (id) · Orden pestaña (orden_gui) · Renombrar carpeta").classes(
                    "text-[11px] text-slate-400"
                )

            for m in mods:
                existe = m["ruta"].exists()
                deps = get_dependencias_modulo(m["slug"])
                orden_gui_actual = int(m["orden_gui"])

                with ui.row().classes(
                    "w-full items-center justify-between bg-slate-950/70 px-3 py-2 rounded-xl border border-slate-800 gap-2 flex-wrap"
                ):
                    with ui.column().classes("gap-0 flex-1 min-w-[220px] overflow-hidden"):
                        with ui.row().classes("items-center gap-2 flex-wrap"):
                            ui.badge(m["id"], color="purple").classes("text-[10px] font-mono")
                            ui.label(m["titulo_gui"]).classes("text-xs font-bold text-slate-100")
                            ui.label(f"({m['slug']})").classes(
                                "text-[11px] font-mono text-slate-400"
                            )
                            ui.badge(
                                "OK" if existe else "PENDIENTE",
                                color="emerald" if existe else "amber",
                            ).classes("text-[10px]")
                        ui.label(m["carpeta"]).classes(
                            "text-[11px] font-mono text-emerald-300 truncate"
                        )
                        if deps:
                            deps_txt = ", ".join(
                                f"{d['modulo']}/{d['subcarpeta']}" for d in deps
                            )
                            ui.label(f"↳ lee: {deps_txt}").classes(
                                "text-[10px] text-slate-400 font-mono"
                            )

                    with ui.row().classes("items-center gap-1.5 flex-wrap"):
                        sel_gui = ui.select(
                            options=opciones_gui,
                            value=orden_gui_actual,
                        ).props("dark outlined dense options-dense").classes(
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
                        ).props("outline dark color=violet dense").classes(
                            "text-[11px] px-2"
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
                        ).props("outline dark color=teal dense").classes(
                            "text-[11px] px-2"
                        ).tooltip("Renombrar carpeta visible (sin alterar slug)")

                        ui.button(
                            icon="folder_open",
                            on_click=lambda p=m["ruta"]: abrir_path_so(p, True, ui.notify),
                        ).props("flat dark color=amber dense").tooltip(f"Abrir {m['carpeta']}")

    panel_rutas_core()
