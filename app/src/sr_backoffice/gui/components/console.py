"""
SR BackOffice Suite — Consola de Ejecución en Vivo (Drawer Inferior Plegable)
y Orquestador de Tareas Async sobre `TaskRunner`.
"""

from __future__ import annotations

from typing import Any, Callable, Coroutine, Dict, Optional

from sr_backoffice.gui.components.ui_kit import actualizar_status_badge
from sr_backoffice.services.runner import ServiceResult, TaskRunner


def _derivar_lock_modulo(
    state: Dict[str, Any],
    funcion: Callable[..., Any],
) -> Optional[str]:
    """Deriva el slug de módulo para el lock distribuido a partir de la vista activa o función."""
    vista = str(state.get("vista_activa") or "").strip()
    if vista:
        return "sistema" if vista == "_config" else vista

    mod_name = str(getattr(funcion, "__module__", "") or "")
    if mod_name.startswith("sr_backoffice."):
        partes = mod_name.split(".")
        if len(partes) >= 2 and partes[1] not in ("gui", "services", "core"):
            return partes[1]
    return None


def crear_ejecutor_tareas(
    state: Dict[str, Any],
    log_console_ref: Dict[str, Any],
) -> Callable[..., Coroutine[Any, Any, ServiceResult]]:
    """
    Crea el helper asíncrono `ejecutar_tarea(nombre, funcion, *args, **kwargs)`
    respaldado por `TaskRunner` (guardado en `log_console_ref['runner']`).
    """
    from nicegui import ui

    runner = log_console_ref.get("runner")
    if not isinstance(runner, TaskRunner):
        runner = TaskRunner(echo_stdout=True)
        log_console_ref["runner"] = runner

    async def ejecutar_tarea(
        nombre: str,
        funcion: Callable[..., Any],
        *args: Any,
        lock_modulo: Optional[str] = None,
        **kwargs: Any,
    ) -> ServiceResult:
        if runner.is_running or state["ejecutando"]:
            msg = "Ya hay una tarea en ejecución. Por favor espere."
            ui.notify(msg, type="warning")
            return ServiceResult(
                ok=False,
                titulo=nombre,
                duracion_seg=0.0,
                archivos_salida=[],
                resumen=msg,
                error="CONCURRENT_TASK_REJECTED",
            )

        state["ejecutando"] = True
        periodo_str = f"{state['mes']}/{state['anio']}"

        spinner_w = log_console_ref.get("spinner")
        progress_w = log_console_ref.get("progress")
        log_w = log_console_ref.get("log")
        status_pill = log_console_ref.get("status_pill")
        mini_status = log_console_ref.get("mini_status")
        set_colapsada = log_console_ref.get("set_colapsada")

        # Auto-expandir consola al iniciar una tarea
        if callable(set_colapsada):
            try:
                set_colapsada(False)
            except Exception:
                pass

        if spinner_w is not None:
            spinner_w.classes(remove="hidden")
        if progress_w is not None:
            progress_w.classes(remove="hidden")

        actualizar_status_badge(
            status_pill,
            f"Ejecutando: {nombre}",
            tone="primary",
        )
        if mini_status is not None:
            mini_status.text = f"Ejecutando: {nombre}..."

        if log_w is not None:
            log_w.push("\n====================================================")
            log_w.push(f"  INICIANDO TAREA: {nombre} ({periodo_str})")
            log_w.push("====================================================")

        def _push_log(linea: str) -> None:
            if log_w is not None:
                try:
                    log_w.push(linea)
                except Exception:
                    pass
            limpia = linea.strip()
            if limpia and mini_status is not None:
                try:
                    mini_status.text = limpia[:100] + ("…" if len(limpia) > 100 else "")
                except Exception:
                    pass

        modulo_lock = (
            lock_modulo
            if lock_modulo is not None
            else _derivar_lock_modulo(state, funcion)
        )

        try:
            res = await runner.run_async(
                nombre,
                funcion,
                *args,
                on_log=_push_log,
                lock_modulo=modulo_lock,
                **kwargs,
            )
            if res.error == "REMOTE_LOCK_ACTIVE":
                estado_txt = "BLOQUEADO"
                tone_final = "warn"
            else:
                estado_txt = "OK" if res.ok else ("ERROR" if res.error else "AVISO")
                tone_final = "ok" if res.ok else ("error" if res.error else "warn")

            if log_w is not None:
                log_w.push(
                    f"--- [{estado_txt}] {res.titulo} | {res.duracion_seg:.2f}s ---"
                )

            resumen_pill = (
                f"🔒 {res.resumen}"
                if res.error == "REMOTE_LOCK_ACTIVE"
                else f"Última: {nombre} · {estado_txt} · {res.duracion_seg:.1f}s"
            )
            state["ultima_tarea"] = {
                "nombre": nombre,
                "periodo": periodo_str,
                "estado": estado_txt,
                "duracion_seg": res.duracion_seg,
            }
            actualizar_status_badge(status_pill, resumen_pill, tone=tone_final)
            if mini_status is not None:
                mini_status.text = f"[{estado_txt}] {nombre} ({res.duracion_seg:.2f}s)"

            if res.error == "CONCURRENT_TASK_REJECTED":
                ui.notify(res.resumen, type="warning")
            elif res.error == "REMOTE_LOCK_ACTIVE":
                ui.notify(
                    f"🔒 {res.resumen}",
                    type="warning",
                    icon="lock",
                    duration=6000,
                )
            elif res.error:
                ui.notify(f"Error en {nombre}: {res.error}", type="negative")
            elif not res.ok:
                ui.notify(
                    f"No se encontraron insumos para el período {periodo_str}. Verifique el selector de Período.",
                    type="warning",
                    icon="warning",
                    duration=5000,
                )
            else:
                ui.notify(
                    f"¡{nombre} finalizado con éxito ({res.duracion_seg:.2f}s)!",
                    type="positive",
                    icon="check_circle",
                )
            return res
        finally:
            state["ejecutando"] = False
            if spinner_w is not None:
                spinner_w.classes(add="hidden")
            if progress_w is not None:
                progress_w.classes(add="hidden")
            for cb in list(log_console_ref.setdefault("on_task_complete", [])):
                try:
                    cb(res if "res" in locals() else None)
                except Exception:
                    pass

    return ejecutar_tarea


def construir_panel_consola(
    log_console_ref: Dict[str, Any],
    state: Optional[Dict[str, Any]] = None,
) -> None:
    """Construye la consola plegable al pie del workspace (sin bloquear la sidebar)."""
    from nicegui import ui

    colapsada_inicial = bool(state.get("consola_colapsada", True)) if state else True
    estado_drawer = {"colapsada": colapsada_inicial}

    with ui.column().classes("w-full sr-footer sticky bottom-0 z-20 shrink-0 p-0 gap-0"):
        with ui.column().classes("w-full gap-0"):
            # Barra de progreso indeterminada (visible solo mientras corre una tarea)
            progress_bar = ui.linear_progress(show_value=False).props(
                "indeterminate color=primary size=3px"
            ).classes("w-full hidden")

            # Cabecera de la consola (clickeable para colapsar / expandir)
            with ui.row().classes(
                "w-full items-center justify-between px-4 py-2 gap-3"
            ):
                with ui.row().classes("items-center gap-2 flex-1 min-w-0 cursor-pointer") as hdr_left:
                    chevron_ico = ui.icon(
                        "expand_less" if estado_drawer["colapsada"] else "expand_more",
                        size="20px",
                    ).classes("sr-muted")
                    ui.icon("terminal", color="primary", size="18px")
                    ui.label("Consola de Ejecución en Vivo").classes(
                        "font-bold sr-heading text-xs whitespace-nowrap"
                    )
                    spinner_run = ui.spinner("dots", size="sm", color="primary").classes(
                        "hidden"
                    )
                    mini_status = ui.label("Listo para ejecutar procesos.").classes(
                        "text-xs sr-muted truncate ml-2"
                    )

                with ui.row().classes("items-center gap-1.5 flex-nowrap"):
                    btn_limpiar = ui.button(
                        "Limpiar",
                        icon="cleaning_services",
                    ).props("flat dense no-caps").classes("text-xs sr-muted")

                    btn_toggle = ui.button(
                        "Expandir" if estado_drawer["colapsada"] else "Colapsar",
                        icon="keyboard_arrow_up"
                        if estado_drawer["colapsada"]
                        else "keyboard_arrow_down",
                    ).props("outline dense no-caps").classes("text-xs px-2.5 sr-border sr-text")

            # Cuerpo colapsable del log
            log_wrapper = ui.column().classes("w-full px-4 pb-3 pt-0 gap-0")
            if estado_drawer["colapsada"]:
                log_wrapper.classes(add="hidden")

            with log_wrapper:
                log_console = ui.log(max_lines=1000).classes(
                    "w-full h-[185px] sr-log text-xs p-3"
                )

            def _set_colapsada(colapsar: bool) -> None:
                estado_drawer["colapsada"] = bool(colapsar)
                if state is not None:
                    state["consola_colapsada"] = estado_drawer["colapsada"]
                if estado_drawer["colapsada"]:
                    log_wrapper.classes(add="hidden")
                    chevron_ico.name = "expand_less"
                    btn_toggle.text = "Expandir"
                    btn_toggle.props("icon=keyboard_arrow_up")
                else:
                    log_wrapper.classes(remove="hidden")
                    chevron_ico.name = "expand_more"
                    btn_toggle.text = "Colapsar"
                    btn_toggle.props("icon=keyboard_arrow_down")

            def _toggle() -> None:
                _set_colapsada(not estado_drawer["colapsada"])

            def _limpiar() -> None:
                log_console.clear()
                mini_status.text = "Consola limpia."

            hdr_left.on("click", lambda _: _toggle())
            btn_toggle.on_click(_toggle)
            btn_limpiar.on_click(_limpiar)

            log_console_ref["log"] = log_console
            log_console_ref["spinner"] = spinner_run
            log_console_ref["progress"] = progress_bar
            log_console_ref["mini_status"] = mini_status
            log_console_ref["set_colapsada"] = _set_colapsada
