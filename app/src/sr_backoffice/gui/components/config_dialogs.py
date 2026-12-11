"""
SR BackOffice Suite — Diálogos Modales de Gestión de Módulos (config_dialogs.py).

Separados de `tab_config.py` para mantener los módulos de GUI limpios y acotados.
Incluyen vista previa en tiempo real (dry-run) antes de confirmar cambios en disco.
"""

from __future__ import annotations

from typing import Any, Callable, Dict, Tuple

from sr_backoffice.core.paths import recargar_paths
from sr_backoffice.core.sync_carpetas import (
    mover_modulo,
    previsualizar_mover_modulo,
    previsualizar_renombrar_modulo,
    renombrar_modulo,
)


def abrir_dialogo_mover_modulo(
    modulo: Dict[str, Any],
    total_modulos: int,
    verificar_disponible: Callable[[], Tuple[bool, str]],
    ejecutar_tarea: Callable[..., Any],
    on_cambio_aplicado: Callable[[bool], None],
) -> None:
    """Abre el diálogo modal para mover la posición física (`id`) con vista previa del shift."""
    from nicegui import ui

    ocupado, tarea = verificar_disponible()
    if ocupado:
        ui.notify(
            f"Operación bloqueada: hay una tarea en ejecución ({tarea}). Esperá a que finalice.",
            type="warning",
            icon="lock",
        )
        return

    slug = str(modulo["slug"])
    pos_actual = int(modulo["id_num"])
    opciones_pos = {i: f"Posición {str(i).zfill(2)}" for i in range(1, total_modulos + 1)}
    seleccion = {"pos": pos_actual, "sync_gui": True}

    with ui.dialog() as dlg, ui.card().classes(
        "w-full max-w-xl bg-slate-900 border border-slate-700 rounded-2xl p-5 gap-3 text-slate-100"
    ):
        with ui.row().classes("w-full items-center justify-between"):
            ui.label(f"Mover posición física — {modulo['titulo_gui']}").classes(
                "text-sm font-bold text-violet-300"
            )
            ui.badge(f"slug: {slug}", color="grey").classes("text-[10px] font-mono")

        ui.label(
            f"Posición actual: {modulo['id']} ({modulo['carpeta']}). "
            "El desplazamiento insert & shift renumera en cascada de forma segura en 2 fases."
        ).classes("text-xs text-slate-400")

        with ui.row().classes("w-full items-center gap-4 flex-wrap"):
            sel_pos = ui.select(
                options=opciones_pos,
                value=pos_actual,
                label="Posición destino",
            ).props("dark outlined dense").classes("w-44")

            chk_gui = ui.checkbox(
                "Sincronizar orden de pestañas GUI",
                value=True,
            ).props("dark dense").classes("text-xs text-slate-200")

        @ui.refreshable
        def vista_previa_shift() -> None:
            nueva_pos = int(seleccion["pos"])
            sync_gui = bool(seleccion["sync_gui"])
            prev = previsualizar_mover_modulo(
                slug=slug,
                nueva_posicion=nueva_pos,
                sincronizar_gui=sync_gui,
            )
            renombres = prev["renombres_previstos"]
            with ui.column().classes(
                "w-full bg-slate-950/80 border border-slate-800 rounded-xl p-3 gap-1.5"
            ):
                if not prev["cambia"]:
                    ui.label(
                        "Sin cambios previstos: elegí una posición distinta a la actual."
                    ).classes("text-xs text-slate-400")
                    return

                flecha = f"{prev['posicion_actual']} → {prev['nueva_posicion']}"
                ui.label(
                    f"Vista previa de desplazamiento ({flecha}) — "
                    f"{len(renombres)} carpeta(s) a renombrar en disco:"
                ).classes("text-xs font-semibold text-teal-300")
                for mod_slug, actual, nueva in renombres:
                    ui.label(f"• {actual}  →  {nueva}  ({mod_slug})").classes(
                        "text-[11px] font-mono text-emerald-300"
                    )
                if sync_gui:
                    ui.label(
                        "↳ También se actualizará orden_gui en modulos.json (recargá con F5 para verlo en las pestañas)."
                    ).classes("text-[11px] text-amber-300 mt-1")

        vista_previa_shift()

        async def confirmar() -> None:
            ocupado_now, tarea_now = verificar_disponible()
            if ocupado_now:
                ui.notify(
                    f"Operación bloqueada: hay una tarea en ejecución ({tarea_now}).",
                    type="warning",
                    icon="lock",
                )
                return

            nueva_pos = int(seleccion["pos"])
            sync_gui = bool(seleccion["sync_gui"])
            if nueva_pos == pos_actual:
                ui.notify("Elegí una posición distinta a la actual.", type="info")
                return

            dlg.close()

            def _job_mover() -> bool:
                res = mover_modulo(
                    slug=slug,
                    nueva_posicion=nueva_pos,
                    sincronizar_gui=sync_gui,
                    aplicar_en_disco=True,
                )
                recargar_paths()
                print(
                    f"[OK] Módulo '{slug}' desplazado ({pos_actual} -> {nueva_pos}). "
                    f"Renombres en disco: {len(res['renombres_disco'])}."
                )
                return True

            res_task = await ejecutar_tarea(
                f"Mover Módulo {slug} ({pos_actual}→{nueva_pos})",
                _job_mover,
            )
            if getattr(res_task, "ok", False):
                on_cambio_aplicado(sync_gui)

        with ui.row().classes("w-full justify-end gap-2 mt-2"):
            ui.button("Cancelar", on_click=dlg.close).props(
                "flat dark color=slate-400 dense"
            ).classes("text-xs")
            btn_confirmar = ui.button(
                "Confirmar Movimiento",
                icon="swap_vert",
                on_click=confirmar,
            ).props("dark color=primary dense").classes("text-xs px-3 font-bold")
            btn_confirmar.disable()

        def _on_change(_: Any = None) -> None:
            seleccion["pos"] = int(sel_pos.value or pos_actual)
            seleccion["sync_gui"] = bool(chk_gui.value)
            vista_previa_shift.refresh()
            if seleccion["pos"] != pos_actual:
                btn_confirmar.enable()
            else:
                btn_confirmar.disable()

        sel_pos.on_value_change(_on_change)
        chk_gui.on_value_change(_on_change)

    dlg.open()


def abrir_dialogo_renombrar_modulo(
    modulo: Dict[str, Any],
    verificar_disponible: Callable[[], Tuple[bool, str]],
    ejecutar_tarea: Callable[..., Any],
    on_cambio_aplicado: Callable[[bool], None],
) -> None:
    """Abre el diálogo modal para renombrar la carpeta visible (`nombre`) sin alterar `slug`."""
    from nicegui import ui

    ocupado, tarea = verificar_disponible()
    if ocupado:
        ui.notify(
            f"Operación bloqueada: hay una tarea en ejecución ({tarea}). Esperá a que finalice.",
            type="warning",
            icon="lock",
        )
        return

    slug = str(modulo["slug"])
    nombre_actual = str(modulo["nombre"])
    estado_form = {"valor": nombre_actual, "valido": False}

    with ui.dialog() as dlg, ui.card().classes(
        "w-full max-w-lg bg-slate-900 border border-slate-700 rounded-2xl p-5 gap-3 text-slate-100"
    ):
        with ui.row().classes("w-full items-center justify-between"):
            ui.label(f"Renombrar carpeta — {modulo['titulo_gui']}").classes(
                "text-sm font-bold text-violet-300"
            )
            ui.badge(f"slug inmutable: {slug}", color="grey").classes("text-[10px] font-mono")

        ui.label(
            "Cambia el nombre físico de la carpeta propagando en cascada en modulos.json "
            "sin alterar el slug interno."
        ).classes("text-xs text-slate-400")

        inp_nombre = ui.input(
            label="Nuevo nombre de carpeta (sin prefijo numérico)",
            value=nombre_actual,
        ).props("dark outlined dense").classes("w-full")

        @ui.refreshable
        def vista_previa_renombre() -> None:
            with ui.column().classes(
                "w-full bg-slate-950/80 border border-slate-800 rounded-xl p-3 gap-1"
            ):
                try:
                    prev = previsualizar_renombrar_modulo(slug, estado_form["valor"])
                except ValueError as exc:
                    estado_form["valido"] = False
                    ui.label(f"Nombre inválido: {exc}").classes("text-xs text-rose-400")
                    return

                if not prev["cambia"]:
                    estado_form["valido"] = False
                    ui.label(
                        f"Sin cambios: la carpeta seguirá llamándose {prev['carpeta_actual']}."
                    ).classes("text-xs text-slate-400")
                    return

                estado_form["valido"] = True
                ui.label("Vista previa del renombre en disco:").classes(
                    "text-xs font-semibold text-teal-300"
                )
                ui.label(f"{prev['carpeta_actual']}  →  {prev['carpeta_nueva']}").classes(
                    "text-[11px] font-mono text-emerald-300"
                )

        vista_previa_renombre()

        async def confirmar() -> None:
            ocupado_now, tarea_now = verificar_disponible()
            if ocupado_now:
                ui.notify(
                    f"Operación bloqueada: hay una tarea en ejecución ({tarea_now}).",
                    type="warning",
                    icon="lock",
                )
                return

            try:
                prev = previsualizar_renombrar_modulo(slug, estado_form["valor"])
            except ValueError as exc:
                ui.notify(str(exc), type="negative")
                return

            if not prev["cambia"]:
                ui.notify("No hay cambios para aplicar.", type="info")
                return

            nuevo_nombre = prev["nuevo_nombre"]
            dlg.close()

            def _job_renombrar() -> bool:
                plan = renombrar_modulo(
                    slug=slug,
                    nuevo_nombre=nuevo_nombre,
                    aplicar_en_disco=True,
                )
                recargar_paths()
                print(
                    f"[OK] Módulo '{slug}' renombrado a '{nuevo_nombre}' "
                    f"({len(plan)} cambio(s) en disco)."
                )
                return True

            res_task = await ejecutar_tarea(
                f"Renombrar Módulo {slug}",
                _job_renombrar,
            )
            if getattr(res_task, "ok", False):
                on_cambio_aplicado(False)

        with ui.row().classes("w-full justify-end gap-2 mt-2"):
            ui.button("Cancelar", on_click=dlg.close).props(
                "flat dark color=slate-400 dense"
            ).classes("text-xs")
            btn_confirmar = ui.button(
                "Confirmar Renombre",
                icon="drive_file_rename_outline",
                on_click=confirmar,
            ).props("dark color=primary dense").classes("text-xs px-3 font-bold")
            btn_confirmar.disable()

        def _on_input_change(_: Any = None) -> None:
            estado_form["valor"] = str(inp_nombre.value or "")
            vista_previa_renombre.refresh()
            if estado_form["valido"]:
                btn_confirmar.enable()
            else:
                btn_confirmar.disable()

        inp_nombre.on_value_change(_on_input_change)

    dlg.open()
