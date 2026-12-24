"""
SR BackOffice Suite — Diálogos Modales de Gestión de Módulos (config_dialogs.py).

Separados de `tab_config.py` para mantener los módulos de GUI limpios y acotados.
Incluyen vista previa en tiempo real (dry-run) antes de confirmar cambios en disco.
"""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any, Callable, Dict, Optional, Tuple

from sr_backoffice.core.paths import DIR_CONFIG, recargar_paths
from sr_backoffice.core.sync_carpetas import (
    mover_modulo,
    previsualizar_mover_modulo,
    previsualizar_renombrar_modulo,
    renombrar_modulo,
)
from sr_backoffice.gui.components.ui_kit import status_badge

CLAVES_ENTORNO_EDITABLES: Tuple[str, ...] = (
    "SR_DATA_DIR",
    "SR_INGESTA_DIR",
    "PROV_ARCHIVE_DIR",
    "GOLDEN_MASTER_DIR",
    "SR_DEMO_MODE",
)


def guardar_override_entorno_local(
    clave: str,
    valor: str,
    config_dir: Optional[Path] = None,
) -> Path:
    """Guarda un override de clave editable en `entorno.local.json` preservando el resto."""
    if clave not in CLAVES_ENTORNO_EDITABLES:
        raise ValueError(f"Clave de entorno no editable: {clave}")
    valor_limpio = str(valor).strip()
    if not valor_limpio:
        raise ValueError(f"El valor para {clave} no puede estar vacío.")

    base_cfg = Path(config_dir) if config_dir is not None else DIR_CONFIG
    ruta = base_cfg / "entorno.local.json"
    ruta.parent.mkdir(parents=True, exist_ok=True)

    data: Dict[str, Any] = {}
    if ruta.exists():
        try:
            raw = json.loads(ruta.read_text(encoding="utf-8"))
            if isinstance(raw, dict):
                data = raw
        except Exception:
            data = {}

    data[clave] = valor_limpio
    ruta.write_text(
        json.dumps(data, indent=2, ensure_ascii=False) + "\n",
        encoding="utf-8",
    )
    return ruta


def restaurar_override_entorno_local(
    clave: str,
    config_dir: Optional[Path] = None,
) -> bool:
    """Elimina un override de `entorno.local.json` para volver al valor default/heredado."""
    if clave not in CLAVES_ENTORNO_EDITABLES:
        raise ValueError(f"Clave de entorno no editable: {clave}")

    base_cfg = Path(config_dir) if config_dir is not None else DIR_CONFIG
    ruta = base_cfg / "entorno.local.json"
    if not ruta.exists():
        return False

    try:
        raw = json.loads(ruta.read_text(encoding="utf-8"))
        if not isinstance(raw, dict) or clave not in raw:
            return False
    except Exception:
        return False

    raw.pop(clave, None)
    ruta.write_text(
        json.dumps(raw, indent=2, ensure_ascii=False) + "\n",
        encoding="utf-8",
    )
    return True


def abrir_dialogo_editar_entorno_local(
    clave: str,
    etiqueta: str,
    valor_actual: str,
    origen_actual: str,
    verificar_disponible: Callable[[], Tuple[bool, str]],
    on_guardado: Callable[[], None],
) -> None:
    """Abre un diálogo seguro para editar o restaurar una clave en `entorno.local.json`."""
    from nicegui import ui

    ocupado, tarea = verificar_disponible()
    if ocupado:
        ui.notify(
            f"Operación bloqueada: hay una tarea en ejecución ({tarea}). Esperá a que finalice.",
            type="warning",
            icon="lock",
        )
        return

    with ui.dialog() as dlg, ui.card().classes("w-full max-w-lg sr-dialog-card p-5 gap-3"):
        with ui.row().classes("w-full items-center justify-between gap-2"):
            ui.label(f"Editar {etiqueta}").classes("text-sm font-bold sr-heading")
            status_badge(clave, tone="muted", extra_classes="text-[10px] font-mono")

        ui.label(
            "Guarda un override local en app/config/entorno.local.json (ignorado por Git) "
            "sin modificar entorno.json."
        ).classes("text-xs sr-muted")

        with ui.row().classes("items-center gap-2"):
            ui.label("Origen activo:").classes("text-xs sr-muted")
            status_badge(origen_actual, tone="info", extra_classes="text-[10px] font-mono")

        if origen_actual in ("os.environ", ".env"):
            ui.label(
                f"Aviso: {origen_actual} tiene mayor precedencia que entorno.local.json; "
                "el override local se aplicará cuando esa capa superior no esté definida."
            ).classes("text-[11px] text-amber-500")

        if clave == "SR_DEMO_MODE":
            val_sel = valor_actual if valor_actual in ("0", "1") else "0"
            campo_valor = ui.select(
                options={
                    "0": "0 — Modo Operativo Local",
                    "1": "1 — Modo DEMO (Datasets sintéticos)",
                },
                value=val_sel,
                label="Valor de SR_DEMO_MODE",
            ).props("outlined dense").classes("w-full")
        else:
            campo_valor = ui.input(
                label=f"Ruta local para {clave}",
                value=valor_actual,
                placeholder="Ruta absoluta o relativa a la raíz de la suite",
            ).props("outlined dense").classes("w-full font-mono text-xs")

        def _guardar() -> None:
            ocupado_now, tarea_now = verificar_disponible()
            if ocupado_now:
                ui.notify(
                    f"Operación bloqueada: hay una tarea en ejecución ({tarea_now}).",
                    type="warning",
                    icon="lock",
                )
                return
            nuevo_val = str(campo_valor.value or "").strip()
            if not nuevo_val:
                ui.notify("Ingresá un valor válido o usá 'Restaurar default'.", type="warning")
                return
            try:
                guardar_override_entorno_local(clave, nuevo_val)
                recargar_paths()
                on_guardado()
                ui.notify(
                    f"{clave} guardado en entorno.local.json y rutas recargadas.",
                    type="positive",
                    icon="check_circle",
                )
                dlg.close()
            except Exception as exc:
                ui.notify(f"No se pudo guardar {clave}: {exc}", type="negative")

        def _restaurar() -> None:
            ocupado_now, tarea_now = verificar_disponible()
            if ocupado_now:
                ui.notify(
                    f"Operación bloqueada: hay una tarea en ejecución ({tarea_now}).",
                    type="warning",
                    icon="lock",
                )
                return
            try:
                eliminado = restaurar_override_entorno_local(clave)
                recargar_paths()
                on_guardado()
                msg = (
                    f"Override local de {clave} eliminado (restaurado a default)."
                    if eliminado
                    else f"{clave} no tenía override local; rutas recargadas."
                )
                ui.notify(msg, type="info", icon="restore")
                dlg.close()
            except Exception as exc:
                ui.notify(f"No se pudo restaurar {clave}: {exc}", type="negative")

        with ui.row().classes("w-full items-center justify-between gap-2 mt-2 flex-wrap"):
            ui.button(
                "Restaurar default",
                icon="restore",
                on_click=_restaurar,
            ).props("outline dense no-caps").classes("text-xs sr-border sr-muted")

            with ui.row().classes("items-center gap-2"):
                ui.button("Cancelar", on_click=dlg.close).props("flat dense no-caps").classes(
                    "text-xs sr-muted"
                )
                ui.button(
                    "Guardar",
                    icon="save",
                    on_click=_guardar,
                ).props("color=primary dense no-caps").classes("text-xs px-3 font-bold")

    dlg.open()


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

    with ui.dialog() as dlg, ui.card().classes("w-full max-w-xl sr-dialog-card p-5 gap-3"):
        with ui.row().classes("w-full items-center justify-between gap-2"):
            ui.label(f"Mover posición física — {modulo['titulo_gui']}").classes(
                "text-sm font-bold sr-heading"
            )
            status_badge(f"slug: {slug}", tone="muted", extra_classes="text-[10px] font-mono")

        ui.label(
            f"Posición actual: {modulo['id']} ({modulo['carpeta']}). "
            "El desplazamiento insert & shift renumera en cascada de forma segura en 2 fases."
        ).classes("text-xs sr-muted")

        with ui.row().classes("w-full items-center gap-4 flex-wrap"):
            sel_pos = ui.select(
                options=opciones_pos,
                value=pos_actual,
                label="Posición destino",
            ).props("outlined dense").classes("w-44")

            chk_gui = ui.checkbox(
                "Sincronizar orden de pestañas GUI",
                value=True,
            ).props("dense").classes("text-xs sr-text")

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
            with ui.column().classes("w-full sr-card-alt p-3 gap-1.5"):
                if not prev["cambia"]:
                    ui.label(
                        "Sin cambios previstos: elegí una posición distinta a la actual."
                    ).classes("text-xs sr-muted")
                    return

                flecha = f"{prev['posicion_actual']} → {prev['nueva_posicion']}"
                ui.label(
                    f"Vista previa de desplazamiento ({flecha}) — "
                    f"{len(renombres)} carpeta(s) a renombrar en disco:"
                ).classes("text-xs font-semibold sr-heading")
                for mod_slug, actual, nueva in renombres:
                    ui.label(f"• {actual}  →  {nueva}  ({mod_slug})").classes(
                        "text-[11px] font-mono sr-primary-text"
                    )
                if sync_gui:
                    ui.label(
                        "↳ También se actualizará orden_gui en modulos.json (recargá con F5 para verlo en la navegación)."
                    ).classes("text-[11px] sr-muted mt-1")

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
            ui.button("Cancelar", on_click=dlg.close).props("flat dense no-caps").classes(
                "text-xs sr-muted"
            )
            btn_confirmar = ui.button(
                "Confirmar Movimiento",
                icon="swap_vert",
                on_click=confirmar,
            ).props("color=primary dense no-caps").classes("text-xs px-3 font-bold")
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

    with ui.dialog() as dlg, ui.card().classes("w-full max-w-lg sr-dialog-card p-5 gap-3"):
        with ui.row().classes("w-full items-center justify-between gap-2"):
            ui.label(f"Renombrar carpeta — {modulo['titulo_gui']}").classes(
                "text-sm font-bold sr-heading"
            )
            status_badge(f"slug inmutable: {slug}", tone="muted", extra_classes="text-[10px] font-mono")

        ui.label(
            "Cambia el nombre físico de la carpeta propagando en cascada en modulos.json "
            "sin alterar el slug interno."
        ).classes("text-xs sr-muted")

        inp_nombre = ui.input(
            label="Nuevo nombre de carpeta (sin prefijo numérico)",
            value=nombre_actual,
        ).props("outlined dense").classes("w-full")

        @ui.refreshable
        def vista_previa_renombre() -> None:
            with ui.column().classes("w-full sr-card-alt p-3 gap-1"):
                try:
                    prev = previsualizar_renombrar_modulo(slug, estado_form["valor"])
                except ValueError as exc:
                    estado_form["valido"] = False
                    ui.label(f"Nombre inválido: {exc}").classes("text-xs text-red-500")
                    return

                if not prev["cambia"]:
                    estado_form["valido"] = False
                    ui.label(
                        f"Sin cambios: la carpeta seguirá llamándose {prev['carpeta_actual']}."
                    ).classes("text-xs sr-muted")
                    return

                estado_form["valido"] = True
                ui.label("Vista previa del renombre en disco:").classes(
                    "text-xs font-semibold sr-heading"
                )
                ui.label(f"{prev['carpeta_actual']}  →  {prev['carpeta_nueva']}").classes(
                    "text-[11px] font-mono sr-primary-text"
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
            ui.button("Cancelar", on_click=dlg.close).props("flat dense no-caps").classes(
                "text-xs sr-muted"
            )
            btn_confirmar = ui.button(
                "Confirmar Renombre",
                icon="drive_file_rename_outline",
                on_click=confirmar,
            ).props("color=primary dense no-caps").classes("text-xs px-3 font-bold")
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
