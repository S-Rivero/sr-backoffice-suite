"""
SR BackOffice Suite — Consola de Ejecución en Vivo y Orquestador de Tareas Async.
"""

from __future__ import annotations

from typing import Any, Callable, Coroutine, Dict

from sr_backoffice.core.paths import (
    get_datos_root,
    get_external_path,
    get_module_dir,
    get_path,
)
from sr_backoffice.gui.components.fs_actions import abrir_path_so
from sr_backoffice.services.runner import ServiceResult, TaskRunner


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
        spinner_w = log_console_ref.get("spinner")
        log_w = log_console_ref.get("log")
        if spinner_w is not None:
            spinner_w.classes(remove="hidden")
        if log_w is not None:
            log_w.push("\n====================================================")
            log_w.push(f"  INICIANDO TAREA: {nombre} ({state['mes']}/{state['anio']})")
            log_w.push("====================================================")

        def _push_log(linea: str) -> None:
            if log_w is not None:
                try:
                    log_w.push(linea)
                except Exception:
                    pass

        try:
            res = await runner.run_async(
                nombre,
                funcion,
                *args,
                on_log=_push_log,
                **kwargs,
            )
            if log_w is not None:
                estado_txt = "OK" if res.ok else ("ERROR" if res.error else "AVISO")
                log_w.push(
                    f"--- [{estado_txt}] {res.titulo} | {res.duracion_seg:.2f}s ---"
                )

            if res.error == "CONCURRENT_TASK_REJECTED":
                ui.notify(res.resumen, type="warning")
            elif res.error:
                ui.notify(f"Error en {nombre}: {res.error}", type="negative")
            elif not res.ok:
                ui.notify(
                    f"No se encontraron insumos para el período {state['mes']}/{state['anio']}. Verifique el selector de Período.",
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

    return ejecutar_tarea


def construir_panel_consola(log_console_ref: Dict[str, Any]) -> None:
    """Construye la columna derecha con la consola de logs en vivo y accesos rápidos a carpetas."""
    from nicegui import ui

    with ui.column().classes("w-full lg:w-[42%] gap-4 sticky top-4"):
        with ui.card().classes(
            "w-full bg-slate-900 border border-slate-800 rounded-2xl p-4 shadow-xl flex flex-col"
        ):
            with ui.row().classes("w-full items-center justify-between mb-2"):
                with ui.row().classes("items-center gap-2"):
                    ui.icon("terminal", color="teal", size="22px")
                    ui.label("Consola de Ejecución en Vivo").classes(
                        "font-bold text-slate-200 text-sm"
                    )
                    spinner_run = ui.spinner("dots", size="md", color="primary").classes(
                        "hidden"
                    )
                with ui.row().classes("gap-1"):
                    ui.button(
                        "Limpiar Logs",
                        icon="cleaning_services",
                        on_click=lambda: log_console.clear(),
                    ).props("flat dense dark text-color=slate-400").classes("text-xs")

            log_console = ui.log(max_lines=1000).classes(
                "w-full h-[540px] bg-slate-950 text-emerald-400 font-mono text-xs p-3 rounded-xl border border-slate-800"
            )
            log_console_ref["log"] = log_console
            log_console_ref["spinner"] = spinner_run

            # Accesos rápidos a carpetas al pie de la consola
            with ui.row().classes(
                "w-full items-center justify-between bg-slate-800/60 p-3 rounded-xl border border-slate-700 mt-3 flex-wrap gap-2"
            ):
                ui.label("Accesos a Carpetas:").classes(
                    "text-xs font-semibold text-slate-300"
                )
                with ui.row().classes("gap-2 flex-wrap"):
                    ui.button(
                        "Datos (Raíz)",
                        icon="folder_open",
                        on_click=lambda: abrir_path_so(get_datos_root(), True, ui.notify),
                    ).props("outline dark color=teal dense").classes("text-xs px-2 py-1")

                    ui.button(
                        "Bancos (Res.)",
                        icon="account_balance",
                        on_click=lambda: abrir_path_so(
                            get_path("conciliacion_bancaria", "resultados"),
                            True,
                            ui.notify,
                        ),
                    ).props("outline dark color=teal dense").classes("text-xs px-2 py-1")

                    ui.button(
                        "MP (Res.)",
                        icon="account_balance_wallet",
                        on_click=lambda: abrir_path_so(
                            get_path("conciliaciones_mp", "2_Resultados"), True, ui.notify
                        ),
                    ).props("outline dark color=teal dense").classes("text-xs px-2 py-1")

                    ui.button(
                        "Proveedores",
                        icon="receipt_long",
                        on_click=lambda: abrir_path_so(
                            get_module_dir("facturas_proveedores"), True, ui.notify
                        ),
                    ).props("outline dark color=violet dense").classes("text-xs px-2 py-1")

                    ui.button(
                        "Archivo Prov.",
                        icon="folder_special",
                        on_click=lambda: abrir_path_so(
                            get_external_path("PROV_ARCHIVE_DIR"), True, ui.notify
                        ),
                    ).props("outline dark color=violet dense").classes("text-xs px-2 py-1")

                    ui.button(
                        "Precios Web",
                        icon="sell",
                        on_click=lambda: abrir_path_so(
                            get_path("nivelacion_precios", "resultados"), True, ui.notify
                        ),
                    ).props("outline dark color=violet dense").classes("text-xs px-2 py-1")

                    ui.button(
                        "Backups",
                        icon="inventory_2",
                        on_click=lambda: abrir_path_so(
                            get_datos_root() / "99_Backups", True, ui.notify
                        ),
                    ).props("outline dark color=amber dense").classes("text-xs px-2 py-1")
