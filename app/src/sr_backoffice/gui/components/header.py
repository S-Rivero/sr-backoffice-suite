"""
SR BackOffice Suite — Cabecera Principal, Selector de Período, Estado y Selector de Temas.
"""

from __future__ import annotations

import os
import socket
from typing import Any, Callable, Dict, List, Optional

from sr_backoffice.core.config_negocio import get_erp_config
from sr_backoffice.core.process_lock import listar_locks_activos
from sr_backoffice.gui.components.ui_kit import actualizar_status_badge, status_badge
from sr_backoffice.gui.state import (
    APP_SUBTITLE,
    APP_TITLE,
    APP_VERSION,
    OPCIONES_ANIO,
    OPCIONES_MES,
    desplazar_periodo,
)
from sr_backoffice.gui.theme import (
    DEFAULT_THEME_KEY,
    THEME_ORDER,
    THEMES,
    aplicar_tema,
    guardar_preferencia_local,
)


def _notificar_cambio_periodo(
    state: Dict[str, Any],
    log_console_ref: Optional[Dict[str, Any]],
) -> None:
    if not log_console_ref:
        return
    callbacks: List[Callable[[str, str], Any]] = log_console_ref.get("on_periodo_change", [])
    mes = str(state["mes"])
    anio = str(state["anio"])
    for cb in callbacks:
        try:
            cb(mes, anio)
        except Exception:
            pass


def construir_cabecera(
    state: Dict[str, Any],
    log_console_ref: Optional[Dict[str, Any]] = None,
    drawer: Any = None,
    dark_mode_ctrl: Any = None,
) -> None:
    """Construye la cabecera superior con menú sidebar, branding, pill de estado, período y temas."""
    from nicegui import ui

    try:
        erp_nombre = str(get_erp_config().get("nombre") or "ERP").strip()
    except Exception:
        erp_nombre = "ERP"

    opciones_anio_eff = list(OPCIONES_ANIO)
    if str(state["anio"]) not in opciones_anio_eff:
        opciones_anio_eff.append(str(state["anio"]))
        opciones_anio_eff.sort()

    with ui.header(elevated=False).classes("sr-header px-4 py-2"):
        with ui.element("div").classes(
            "w-full grid grid-cols-1 lg:grid-cols-[1fr_auto_1fr] items-center gap-2"
        ):
            # Zona Izquierda: botón hamburguesa + branding + 2 badges separados (v0.2.1 y ERP)
            with ui.row().classes("items-center gap-2.5 justify-start min-w-0"):
                if drawer is not None:
                    ui.button(
                        icon="menu",
                        on_click=drawer.toggle,
                    ).props("flat round dense").classes("sr-text").tooltip(
                        "Colapsar / expandir navegación"
                    )

                ui.icon("space_dashboard", size="28px", color="primary")
                with ui.column().classes("gap-0 leading-tight min-w-0"):
                    with ui.row().classes("items-center gap-1.5 flex-wrap"):
                        ui.label(APP_TITLE).classes(
                            "text-base font-extrabold tracking-wide sr-heading"
                        )
                        status_badge(
                            APP_VERSION,
                            tone="muted",
                            extra_classes="text-[11px] font-mono",
                        )
                        status_badge(
                            f"ERP: {erp_nombre}",
                            tone="primary",
                            extra_classes="text-[11px]",
                        )
                    ui.label(APP_SUBTITLE).classes("text-[11px] sr-muted")

            # Zona Centro: Selector de Período compacto con flechas ◀ / ▶
            with ui.row().classes("items-center justify-center"):
                with ui.row().classes(
                    "items-center gap-1.5 sr-card-alt px-2.5 py-1 flex-nowrap"
                ):
                    ui.icon("calendar_month", size="18px", color="primary")
                    ui.label("Período:").classes("text-xs font-semibold sr-muted mr-0.5")

                    btn_prev = ui.button(icon="chevron_left").props(
                        "flat round dense size=sm"
                    ).classes("sr-text")
                    btn_prev.tooltip("Mes anterior")

                    sel_mes = ui.select(
                        options=OPCIONES_MES,
                        value=state["mes"],
                    ).props("dense options-dense outlined").classes("w-[70px] text-xs")

                    sel_anio = ui.select(
                        options=opciones_anio_eff,
                        value=state["anio"],
                    ).props("dense options-dense outlined").classes("w-[88px] text-xs")

                    btn_next = ui.button(icon="chevron_right").props(
                        "flat round dense size=sm"
                    ).classes("sr-text")
                    btn_next.tooltip("Mes siguiente")

                    def _on_mes_change(e: Any) -> None:
                        if e.value and e.value != state["mes"]:
                            state["mes"] = str(e.value)
                            _notificar_cambio_periodo(state, log_console_ref)

                    def _on_anio_change(e: Any) -> None:
                        if e.value and e.value != state["anio"]:
                            state["anio"] = str(e.value)
                            _notificar_cambio_periodo(state, log_console_ref)

                    def _mover_periodo(delta: int) -> None:
                        nuevo_mes, nuevo_anio = desplazar_periodo(state, delta)
                        if nuevo_anio not in opciones_anio_eff:
                            opciones_anio_eff.append(nuevo_anio)
                            opciones_anio_eff.sort()
                            sel_anio.options = list(opciones_anio_eff)
                        sel_mes.value = nuevo_mes
                        sel_anio.value = nuevo_anio
                        _notificar_cambio_periodo(state, log_console_ref)

                    sel_mes.on_value_change(_on_mes_change)
                    sel_anio.on_value_change(_on_anio_change)
                    btn_prev.on_click(lambda: _mover_periodo(-1))
                    btn_next.on_click(lambda: _mover_periodo(1))

            # Zona Derecha: Pill de estado + Menú selector de temas 🎨 Tema
            with ui.row().classes("items-center justify-end gap-2.5 flex-wrap"):
                pill_estado = status_badge("Sin tareas en curso", tone="muted")
                if log_console_ref is not None:
                    log_console_ref["status_pill"] = pill_estado

                pid_local = os.getpid()
                try:
                    equipo_local = socket.gethostname()
                except Exception:
                    equipo_local = os.environ.get("COMPUTERNAME") or ""
                estado_remoto = {"habia_remoto": False}

                def _poll_locks_remotos() -> None:
                    try:
                        locks = listar_locks_activos()
                        remotos = [
                            lk
                            for lk in locks
                            if not (
                                lk.get("pid") == pid_local
                                and (
                                    not equipo_local
                                    or lk.get("equipo") == equipo_local
                                )
                            )
                        ]
                    except Exception:
                        remotos = []

                    if remotos:
                        estado_remoto["habia_remoto"] = True
                        if not state.get("ejecutando"):
                            lk = remotos[0]
                            eq = str(lk.get("equipo") or "Otra PC")
                            usr = str(lk.get("usuario") or "usuario")
                            tar = str(lk.get("tarea") or lk.get("modulo") or "proceso")
                            extra = f" (+{len(remotos) - 1})" if len(remotos) > 1 else ""
                            actualizar_status_badge(
                                pill_estado,
                                f"🔒 {eq} ({usr}): {tar}{extra}",
                                tone="warn",
                            )
                    elif estado_remoto["habia_remoto"]:
                        estado_remoto["habia_remoto"] = False
                        if not state.get("ejecutando"):
                            ultima = state.get("ultima_tarea")
                            if isinstance(ultima, dict) and ultima.get("nombre"):
                                est_u = str(ultima.get("estado") or "OK")
                                tone_u = (
                                    "ok"
                                    if est_u == "OK"
                                    else ("error" if est_u == "ERROR" else "warn")
                                )
                                dur_u = float(ultima.get("duracion_seg") or 0.0)
                                actualizar_status_badge(
                                    pill_estado,
                                    f"Última: {ultima['nombre']} · {est_u} · {dur_u:.1f}s",
                                    tone=tone_u,
                                )
                            else:
                                actualizar_status_badge(
                                    pill_estado,
                                    "Sin tareas en curso",
                                    tone="muted",
                                )
                        if log_console_ref is not None:
                            for cb in list(log_console_ref.get("on_task_complete", [])):
                                try:
                                    cb(None)
                                except Exception:
                                    pass

                    if log_console_ref is not None:
                        cb_bandeja = log_console_ref.get("refresh_bandeja_badge")
                        if callable(cb_bandeja):
                            try:
                                cb_bandeja(solo_si_cambia=True)
                            except Exception:
                                pass

                ui.timer(3.0, _poll_locks_remotos)

                tema_inicial = state.get("tema_activo", DEFAULT_THEME_KEY)
                if tema_inicial not in THEMES:
                    tema_inicial = DEFAULT_THEME_KEY

                check_icons: Dict[str, Any] = {}

                def _aplicar_y_sincronizar_tema(k: str) -> None:
                    if k not in THEMES:
                        k = DEFAULT_THEME_KEY
                    state["tema_activo"] = k
                    aplicar_tema(k, dark_mode_ctrl)
                    guardar_preferencia_local("GUI_THEME", k)
                    for ck_key, ck_icon in check_icons.items():
                        if ck_key == k:
                            ck_icon.classes(remove="opacity-0")
                        else:
                            ck_icon.classes(add="opacity-0")
                    if log_console_ref is not None:
                        for cb in log_console_ref.get("on_tema_change", []):
                            try:
                                cb(k)
                            except Exception:
                                pass

                if log_console_ref is not None:
                    log_console_ref["set_tema"] = _aplicar_y_sincronizar_tema
                    log_console_ref.setdefault("on_tema_change", [])

                with ui.button("🎨 Tema").props("outline dense no-caps").classes(
                    "text-xs px-3 py-1.5 sr-border sr-text"
                ) as btn_tema:
                    btn_tema.tooltip("Cambiar paleta de color (Dark / Light)")
                    with ui.menu().classes("p-2 min-w-[230px]"):
                        ui.label("Paleta de Interfaz").classes(
                            "text-[11px] font-bold uppercase tracking-wider sr-muted px-2 py-1"
                        )
                        for t_key in THEME_ORDER:
                            spec = THEMES[t_key]

                            def _seleccionar_tema(k: str = t_key) -> None:
                                _aplicar_y_sincronizar_tema(k)

                            with ui.menu_item(on_click=_seleccionar_tema).classes(
                                "rounded-lg px-2 py-1.5"
                            ):
                                with ui.row().classes(
                                    "w-full items-center justify-between gap-3"
                                ):
                                    with ui.row().classes("items-center gap-2"):
                                        ui.element("span").style(
                                            f"width:14px;height:14px;border-radius:9999px;"
                                            f"background:{spec['swatch']};"
                                            f"border:2px solid {spec['bg_swatch']};"
                                            f"box-shadow:0 0 0 1px var(--sr-border);"
                                            f"display:inline-block;"
                                        )
                                        ui.label(spec["label"]).classes(
                                            "text-xs font-medium sr-text"
                                        )
                                    with ui.row().classes("items-center gap-1.5"):
                                        ui.label(spec["mode_label"]).classes(
                                            "text-[10px] sr-muted uppercase"
                                        )
                                        ico_cls = (
                                            "" if t_key == tema_inicial else "opacity-0"
                                        )
                                        check_icons[t_key] = ui.icon(
                                            "check", size="14px", color="primary"
                                        ).classes(ico_cls)
