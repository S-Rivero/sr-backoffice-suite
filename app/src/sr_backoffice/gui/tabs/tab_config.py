"""
SR BackOffice Suite — Pestaña Final: Configuración, Rutas y Personalización.

Patrón Master–Detail compacto con transición suave y scroll interno exclusivo:
- Panel derecho CERRADO por defecto al ingresar.
- 5 secciones en orden fijo:
  1. 🎨 Preferencias de Interfaz
  2. 🧭 Menú Lateral y Categorías
  3. 🧩 Módulos y Carpetas
  4. 📁 Rutas y Entorno Local
  5. 🗂️ Mapeos y Maestros de Equivalencias
"""

from __future__ import annotations

from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple

from sr_backoffice.core.paths import (
    DIR_CONFIG,
    DIR_SUITE,
    cargar_entorno_con_origen,
    get_datos_root,
    get_dependencias_modulo,
    get_external_path,
    get_ingesta_global_dir,
    listar_modulos,
    recargar_paths,
)
from sr_backoffice.gui.components.config_dialogs import (
    abrir_dialogo_editar_entorno_local,
    abrir_dialogo_mover_modulo,
    abrir_dialogo_renombrar_modulo,
)
from sr_backoffice.gui.components.fs_actions import abrir_path_so
from sr_backoffice.gui.components.maestros_panel import render_editor_maestros
from sr_backoffice.gui.components.ui_kit import page_header, section_card, status_badge
from sr_backoffice.gui.theme import (
    DEFAULT_DENSITY,
    DEFAULT_SIDEBAR_ASIGNACION,
    DEFAULT_SIDEBAR_CATEGORIAS_ORDEN,
    DEFAULT_SIDEBAR_MODE,
    DEFAULT_THEME_KEY,
    THEME_ORDER,
    THEMES,
    aplicar_densidad,
    aplicar_tema,
    calcular_nuevo_orden_modulos_usuario,
    cargar_config_sidebar,
    get_user_prefs_path,
    guardar_config_sidebar,
    guardar_densidad_usuario,
    guardar_preferencia_local,
    obtener_tema,
    restaurar_categorias_sidebar,
    restaurar_orden_modulos_usuario,
)
from sr_backoffice.services import ejecutar_servicio

_TONO_ORIGEN: Dict[str, str] = {
    "os.environ": "primary",
    ".env": "info",
    "entorno.local.json": "warn",
    "entorno.json": "info",
    "default": "muted",
}

_SECCIONES_CONFIG: List[Tuple[str, str, str, str]] = [
    (
        "preferencias",
        "🎨",
        "Preferencias de Interfaz",
        "Modo del menú lateral, IDs numéricos, densidad UI y paleta visual",
    ),
    (
        "sidebar",
        "🧭",
        "Menú Lateral y Categorías",
        "Crear, renombrar, reordenar y asignar módulos a categorías",
    ),
    (
        "modulos",
        "🧩",
        "Módulos y Carpetas",
        "Orden visual personal (GUI #1..#7) y carpetas físicas del proyecto (id / nombre)",
    ),
    (
        "rutas",
        "📁",
        "Rutas y Entorno Local",
        "Overrides del proyecto en app/config/entorno.local.json y sincronización de carpetas",
    ),
    (
        "maestros",
        "🗂️",
        "Mapeos y Maestros de Equivalencias",
        "Tablas de equivalencias y mapeos por módulo (Subdiarios IVA y futuros maestros)",
    ),
]

_ALCANCE_SECCION: Dict[str, Tuple[str, str]] = {
    "preferencias": ("Usuario (Local)", "info"),
    "sidebar": ("Usuario (Local)", "info"),
    "modulos": ("Usuario + Proyecto", "primary"),
    "rutas": ("Proyecto (app/config/)", "warn"),
    "maestros": ("Proyecto (negocio.local.json)", "warn"),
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
    """Construye el panel Master–Detail compacto de Configuración, Rutas y Personalización."""
    from nicegui import ui

    seccion_activa: Dict[str, Optional[str]] = {"key": None}
    split_ancho: Dict[str, float] = {"pct": 34.0}

    def verificar_disponible() -> Tuple[bool, str]:
        return esta_ocupado_runner(state, log_console_ref)

    def _refrescar_sidebar_en_vivo() -> None:
        cb_refresh = log_console_ref.get("refresh_sidebar")
        if callable(cb_refresh):
            cb_refresh()

    def _refrescar_vistas() -> None:
        panel_lista_secciones.refresh()
        if seccion_activa["key"] is not None:
            panel_inspector_contenido.refresh()

    def _obtener_categorias_estado() -> Tuple[List[str], Dict[str, str]]:
        cats = state.get("sidebar_categorias")
        if not isinstance(cats, dict):
            cfg = cargar_config_sidebar()
            cats = {
                "orden": list(cfg["orden"]),
                "asignacion": dict(cfg["asignacion"]),
            }
            state["sidebar_categorias"] = cats
        orden = list(cats.get("orden") or DEFAULT_SIDEBAR_CATEGORIAS_ORDEN)
        asignacion = dict(cats.get("asignacion") or DEFAULT_SIDEBAR_ASIGNACION)
        return orden, asignacion

    def _guardar_y_aplicar_categorias(
        nuevo_orden: List[str],
        nueva_asig: Dict[str, str],
    ) -> None:
        state["sidebar_categorias"] = {
            "orden": list(nuevo_orden),
            "asignacion": dict(nueva_asig),
        }
        guardar_config_sidebar(orden=nuevo_orden, asignacion=nueva_asig)
        _refrescar_sidebar_en_vivo()
        _refrescar_vistas()

    def _on_cambio_aplicado(requiere_sidebar_refresh: bool) -> None:
        recargar_paths()
        if requiere_sidebar_refresh:
            _refrescar_sidebar_en_vivo()
        _refrescar_vistas()
        ui.notify(
            "Cambio aplicado y sincronizado en vivo.",
            type="positive",
            icon="check_circle",
            duration=4000,
        )

    def run_sync_carpetas() -> bool:
        creadas = ejecutar_servicio("core.sync_asegurar")
        renombres = ejecutar_servicio("core.sync_disco")
        recargar_paths()
        print(
            f"[OK] Estructura asegurada ({len(creadas)} nuevas) "
            f"| Renombres sincronizados: {len(renombres)}"
        )
        _refrescar_sidebar_en_vivo()
        _refrescar_vistas()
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
        _refrescar_sidebar_en_vivo()
        _refrescar_vistas()
        ui.notify(
            "Configuración de rutas y entorno recargada.",
            type="info",
            icon="refresh",
        )

    def cambiar_orden_gui_modulo(
        slug: str,
        nuevo_orden: int,
        actual: int,
        mods_base: List[Dict[str, Any]],
    ) -> None:
        if nuevo_orden == actual:
            return
        try:
            nuevo_mapa = calcular_nuevo_orden_modulos_usuario(
                modulos_base=mods_base,
                slug_mover=slug,
                nuevo_orden=nuevo_orden,
                orden_actual=state.get("sidebar_modulos_orden"),
            )
            state["sidebar_modulos_orden"] = nuevo_mapa
            guardar_config_sidebar(modulos_orden=nuevo_mapa)
            _refrescar_sidebar_en_vivo()
            _refrescar_vistas()
            ui.notify(
                f"Orden visual personal actualizado ({slug} → GUI #{nuevo_orden}) en user_prefs.json.",
                type="positive",
                icon="tab",
                duration=3500,
            )
        except Exception as exc:
            ui.notify(f"No se pudo cambiar orden visual: {exc}", type="negative")
            _refrescar_vistas()

    def _toggle_seccion(key: str) -> None:
        estaba_abierto = seccion_activa["key"] is not None
        if seccion_activa["key"] == key:
            _cerrar_inspector()
            return
        seccion_activa["key"] = key
        if estaba_abierto:
            panel_lista_secciones.refresh()
            panel_inspector_contenido.refresh()
        else:
            panel_master_detail.refresh()

    def _cerrar_inspector() -> None:
        if seccion_activa["key"] is None:
            return
        seccion_activa["key"] = None
        panel_master_detail.refresh()

    def _abrir_dialogo_renombrar_categoria(nombre_actual: str) -> None:
        with ui.dialog() as dlg, ui.card().classes("w-full max-w-md sr-dialog-card p-5 gap-3"):
            ui.label(f"Renombrar categoría — {nombre_actual}").classes(
                "text-sm font-bold sr-heading"
            )
            inp = ui.input(
                label="Nuevo nombre de categoría",
                value=nombre_actual,
            ).props("outlined dense autofocus").classes("w-full")

            def _confirmar() -> None:
                nuevo = str(inp.value or "").strip()
                if not nuevo:
                    ui.notify("El nombre de la categoría no puede estar vacío.", type="warning")
                    return
                if nuevo == nombre_actual:
                    dlg.close()
                    return
                orden, asignacion = _obtener_categorias_estado()
                existentes = {c.casefold() for c in orden if c != nombre_actual}
                if nuevo.casefold() in existentes:
                    ui.notify(f"Ya existe una categoría llamada '{nuevo}'.", type="warning")
                    return
                nuevo_orden = [nuevo if c == nombre_actual else c for c in orden]
                nueva_asig = {
                    s: (nuevo if c == nombre_actual else c)
                    for s, c in asignacion.items()
                }
                dlg.close()
                _guardar_y_aplicar_categorias(nuevo_orden, nueva_asig)
                ui.notify(
                    f"Categoría renombrada: '{nombre_actual}' → '{nuevo}'.",
                    type="positive",
                    icon="check_circle",
                )

            with ui.row().classes("w-full justify-end gap-2 mt-1"):
                ui.button("Cancelar", on_click=dlg.close).props("flat dense no-caps").classes(
                    "text-xs sr-muted"
                )
                ui.button("Guardar", icon="save", on_click=_confirmar).props(
                    "color=primary dense no-caps"
                ).classes("text-xs px-3 font-bold")

        dlg.open()

    def _render_editor_preferencias() -> None:
        modo_actual = str(state.get("sidebar_mode", DEFAULT_SIDEBAR_MODE))
        show_ids_actual = bool(state.get("sidebar_show_ids", False))
        densidad_actual = str(state.get("densidad_ui", DEFAULT_DENSITY))
        tema_actual = str(state.get("tema_activo", DEFAULT_THEME_KEY))

        # 1. Modo de organización del menú lateral
        with ui.column().classes("w-full sr-card-alt p-3.5 gap-2"):
            ui.label("Modo de organización del menú lateral").classes(
                "text-xs font-bold sr-heading"
            )
            ui.label(
                "Elegí si los módulos se agrupan por categorías o se listan según su orden personalizado (GUI #1..#7)."
            ).classes("text-[11px] sr-muted")

            def _on_mode_change(e: Any) -> None:
                nuevo_modo = str(e.value or DEFAULT_SIDEBAR_MODE)
                if nuevo_modo == state.get("sidebar_mode"):
                    return
                state["sidebar_mode"] = nuevo_modo
                guardar_config_sidebar(mode=nuevo_modo)
                _refrescar_sidebar_en_vivo()
                _refrescar_vistas()

            with ui.row().classes("sr-toggle-wrap"):
                ui.toggle(
                    {
                        "categorias": "Por categorías",
                        "personalizado": "Orden personalizado",
                    },
                    value=modo_actual,
                    on_change=_on_mode_change,
                ).props("dense no-caps unelevated toggle-color=primary").classes("text-xs")

        # 2. Switch IDs numéricos
        with ui.row().classes(
            "w-full items-center justify-between sr-card-alt p-3.5 gap-3 flex-wrap"
        ):
            with ui.column().classes("gap-0.5 flex-1 min-w-[200px]"):
                ui.label("IDs numéricos en barra lateral (01..07)").classes(
                    "text-xs font-bold sr-heading"
                )
                ui.label(
                    "Muestra u oculta el número de carpeta junto a cada módulo en el menú izquierdo."
                ).classes("text-[11px] sr-muted")

            def _on_toggle_ids(e: Any) -> None:
                mostrar = bool(e.value)
                state["sidebar_show_ids"] = mostrar
                guardar_config_sidebar(show_ids=mostrar)
                cb_ids = log_console_ref.get("set_sidebar_show_ids")
                if callable(cb_ids):
                    cb_ids(mostrar)
                else:
                    _refrescar_sidebar_en_vivo()
                _refrescar_vistas()

            ui.switch(
                value=show_ids_actual,
                on_change=_on_toggle_ids,
            ).props("dense color=primary")

        # 2.5. Selector de Densidad de Interfaz (Normal / Compacta)
        with ui.column().classes("w-full sr-card-alt p-3.5 gap-2"):
            ui.label("Densidad de Interfaz").classes("text-xs font-bold sr-heading")
            ui.label(
                f"Ajusta tamaño base, paddings y ancho de sidebar para pantallas 1366×768 o preferencia personal ({get_user_prefs_path().name} · GUI_DENSITY)."
            ).classes("text-[11px] sr-muted")

            def _on_density_change(e: Any) -> None:
                nueva_densidad = str(e.value or DEFAULT_DENSITY)
                if nueva_densidad == state.get("densidad_ui"):
                    return
                densidad_eff = aplicar_densidad(nueva_densidad)
                state["densidad_ui"] = densidad_eff
                guardar_densidad_usuario(densidad_eff)
                _refrescar_vistas()

            with ui.row().classes("sr-toggle-wrap"):
                ui.toggle(
                    {
                        "normal": "Normal",
                        "compact": "Compacta",
                    },
                    value=densidad_actual,
                    on_change=_on_density_change,
                ).props("dense no-caps unelevated toggle-color=primary").classes("text-xs")

        # 3. Selector rápido de Tema visual (sincronizado con cabecera)
        with ui.column().classes("w-full sr-card-alt p-3.5 gap-2.5"):
            ui.label("Tema visual (sincronizado con cabecera)").classes(
                "text-xs font-bold sr-heading"
            )
            ui.label(
                f"Persistido en preferencias de usuario ({get_user_prefs_path().name}) bajo GUI_THEME."
            ).classes("text-[11px] sr-muted")

            def _aplicar_tema_desde_config(t_key: str) -> None:
                cb_tema = log_console_ref.get("set_tema")
                if callable(cb_tema):
                    cb_tema(t_key)
                else:
                    state["tema_activo"] = t_key
                    aplicar_tema(t_key)
                    guardar_preferencia_local("GUI_THEME", t_key)
                    _refrescar_vistas()

            with ui.element("div").classes("w-full grid grid-cols-1 sm:grid-cols-2 gap-2"):
                for t_key in THEME_ORDER:
                    spec = THEMES[t_key]
                    es_activo = t_key == tema_actual
                    extra_cls = " sr-config-row-active" if es_activo else ""
                    with ui.row().classes(
                        f"sr-config-row items-center justify-between px-3 py-2 gap-2{extra_cls}"
                    ) as card_t:
                        with ui.row().classes("items-center gap-2 min-w-0"):
                            ui.element("span").style(
                                f"width:14px;height:14px;border-radius:9999px;"
                                f"background:{spec['swatch']};"
                                f"border:2px solid {spec['bg_swatch']};"
                                f"box-shadow:0 0 0 1px var(--sr-border);"
                                f"display:inline-block;flex-shrink:0;"
                            )
                            with ui.column().classes("gap-0 leading-tight min-w-0"):
                                ui.label(spec["label"]).classes(
                                    "text-xs font-semibold sr-heading truncate"
                                )
                                ui.label(spec["mode_label"]).classes(
                                    "text-[10px] sr-muted uppercase"
                                )
                        if es_activo:
                            ui.icon("check_circle", size="16px", color="primary")
                    card_t.on("click", lambda _, k=t_key: _aplicar_tema_desde_config(k))

    def _render_editor_sidebar() -> None:
        modo_actual = str(state.get("sidebar_mode", DEFAULT_SIDEBAR_MODE))
        orden, asignacion = _obtener_categorias_estado()
        mods_habilitados = listar_modulos(orden="gui", solo_habilitados=True)

        if modo_actual != "categorias":
            with ui.row().classes(
                "w-full items-center justify-between sr-card-alt px-3 py-2 gap-2 flex-wrap"
            ):
                ui.label(
                    "Modo actual: Orden personalizado. Las categorías se aplicarán al volver a 'Por categorías'."
                ).classes("text-[11px] sr-muted flex-1")

                def _activar_categorias() -> None:
                    state["sidebar_mode"] = "categorias"
                    guardar_config_sidebar(mode="categorias")
                    _refrescar_sidebar_en_vivo()
                    _refrescar_vistas()

                ui.button(
                    "Activar Por categorías",
                    on_click=_activar_categorias,
                ).props("outline dense no-caps color=primary").classes("text-[11px] px-2")

        # Crear nueva categoría
        with ui.column().classes("w-full sr-card-alt p-3.5 gap-2"):
            ui.label("Categorías del menú lateral").classes("text-xs font-bold sr-heading")
            with ui.row().classes("w-full items-center gap-2"):
                inp_nueva = ui.input(
                    placeholder="Nueva categoría (ej. Impuestos, Logística...)"
                ).props("outlined dense").classes("flex-1 text-xs")

                def _crear_categoria() -> None:
                    nombre = str(inp_nueva.value or "").strip()
                    if not nombre:
                        ui.notify("Ingresá un nombre para la nueva categoría.", type="warning")
                        return
                    ord_cur, asig_cur = _obtener_categorias_estado()
                    if any(c.casefold() == nombre.casefold() for c in ord_cur):
                        ui.notify(f"La categoría '{nombre}' ya existe.", type="warning")
                        return
                    ord_cur.append(nombre)
                    _guardar_y_aplicar_categorias(ord_cur, asig_cur)
                    ui.notify(f"Categoría '{nombre}' creada.", type="positive", icon="add_circle")

                ui.button(
                    "Crear",
                    icon="add",
                    on_click=_crear_categoria,
                ).props("color=primary dense no-caps").classes("text-xs px-3 font-bold")

            # Lista ordenada de categorías con reordenar, renombrar y eliminar
            for idx, cat in enumerate(orden):
                cant_mods = sum(
                    1 for m in mods_habilitados if asignacion.get(m["slug"]) == cat
                )
                with ui.row().classes(
                    "w-full items-center justify-between sr-surface rounded-lg px-3 py-1.5 gap-2"
                ):
                    with ui.row().classes("items-center gap-2 min-w-0 flex-1"):
                        ui.label(cat).classes("text-xs font-semibold sr-heading truncate")
                        status_badge(
                            f"{cant_mods} mód.",
                            tone="muted",
                            extra_classes="text-[10px] py-0.5 px-2",
                        )

                    with ui.row().classes("items-center gap-0.5 flex-nowrap"):

                        def _mover_cat(i: int = idx, delta: int = -1) -> None:
                            ord_cur, asig_cur = _obtener_categorias_estado()
                            j = i + delta
                            if 0 <= j < len(ord_cur):
                                ord_cur[i], ord_cur[j] = ord_cur[j], ord_cur[i]
                                _guardar_y_aplicar_categorias(ord_cur, asig_cur)

                        def _eliminar_cat(nombre_cat: str = cat) -> None:
                            ord_cur, asig_cur = _obtener_categorias_estado()
                            if len(ord_cur) <= 1:
                                ui.notify(
                                    "Debe existir al menos una categoría activa.",
                                    type="warning",
                                )
                                return
                            ord_nuevo = [c for c in ord_cur if c != nombre_cat]
                            fallback_cat = ord_nuevo[0] if ord_nuevo else "Otros"
                            asig_nueva = {
                                s: (fallback_cat if c == nombre_cat else c)
                                for s, c in asig_cur.items()
                            }
                            _guardar_y_aplicar_categorias(ord_nuevo, asig_nueva)
                            ui.notify(
                                f"Categoría '{nombre_cat}' eliminada (módulos reasignados a '{fallback_cat}').",
                                type="info",
                                icon="delete",
                            )

                        btn_up = ui.button(
                            icon="arrow_upward",
                            on_click=lambda i=idx: _mover_cat(i, -1),
                        ).props("flat round dense size=sm").classes("sr-text")
                        btn_up.tooltip("Subir categoría")
                        if idx == 0:
                            btn_up.disable()

                        btn_down = ui.button(
                            icon="arrow_downward",
                            on_click=lambda i=idx: _mover_cat(i, 1),
                        ).props("flat round dense size=sm").classes("sr-text")
                        btn_down.tooltip("Bajar categoría")
                        if idx == len(orden) - 1:
                            btn_down.disable()

                        ui.button(
                            icon="edit",
                            on_click=lambda c=cat: _abrir_dialogo_renombrar_categoria(c),
                        ).props("flat round dense size=sm").classes("sr-primary-text").tooltip(
                            "Renombrar categoría"
                        )

                        btn_del = ui.button(
                            icon="delete_outline",
                            on_click=lambda c=cat: _eliminar_cat(c),
                        ).props("flat round dense size=sm").classes("text-red-400")
                        btn_del.tooltip("Eliminar categoría")
                        if len(orden) <= 1:
                            btn_del.disable()

        # Asignación de cada módulo a su categoría
        with ui.column().classes("w-full sr-card-alt p-3.5 gap-2"):
            ui.label("Asignación de módulos").classes("text-xs font-bold sr-heading")
            ui.label(
                "Cada cambio actualiza la barra lateral izquierda en vivo."
            ).classes("text-[11px] sr-muted")

            for mod in mods_habilitados:
                slug = mod["slug"]
                cat_actual = asignacion.get(slug, "Otros")
                opciones_cat = list(orden)
                if cat_actual not in opciones_cat:
                    opciones_cat.append(cat_actual)

                with ui.row().classes(
                    "w-full items-center justify-between sr-surface rounded-lg px-3 py-1.5 gap-2 flex-wrap"
                ):
                    with ui.column().classes("gap-0 min-w-[160px] flex-1"):
                        ui.label(mod["tab_gui"]).classes("text-xs font-semibold sr-heading")
                        ui.label(f"{mod['id']} · {slug}").classes(
                            "text-[10px] font-mono sr-muted"
                        )

                    def _on_asignar(e: Any, s: str = slug) -> None:
                        nueva_cat = str(e.value or "").strip()
                        if not nueva_cat:
                            return
                        ord_cur, asig_cur = _obtener_categorias_estado()
                        if asig_cur.get(s) == nueva_cat:
                            return
                        asig_cur[s] = nueva_cat
                        _guardar_y_aplicar_categorias(ord_cur, asig_cur)

                    ui.select(
                        options=opciones_cat,
                        value=cat_actual,
                        on_change=_on_asignar,
                    ).props("outlined dense options-dense").classes("w-48 text-xs")

        # Restaurar defaults
        with ui.row().classes("w-full justify-end pt-1"):

            def _restaurar_defaults() -> None:
                restaurar_categorias_sidebar()
                cfg_fresh = cargar_config_sidebar()
                state["sidebar_categorias"] = {
                    "orden": list(cfg_fresh["orden"]),
                    "asignacion": dict(cfg_fresh["asignacion"]),
                }
                _refrescar_sidebar_en_vivo()
                _refrescar_vistas()
                ui.notify(
                    "Categorías de la barra lateral restauradas a valores por defecto.",
                    type="info",
                    icon="restore",
                )

            ui.button(
                "Restaurar categorías por defecto",
                icon="restore",
                on_click=_restaurar_defaults,
            ).props("outline dense no-caps").classes("text-xs px-3 sr-border sr-muted")

    def _render_editor_modulos(mods: List[Dict[str, Any]]) -> None:
        total_mods = len(mods)
        opciones_gui = {i: f"GUI #{i}" for i in range(1, total_mods + 1)}
        orden_usuario = state.get("sidebar_modulos_orden")
        orden_usuario_map: Dict[str, int] = (
            dict(orden_usuario) if isinstance(orden_usuario, dict) else {}
        )

        # Calcular posición visual efectiva 1..N (respetando GUI_MODULOS_ORDEN si existe)
        mods_por_visual = sorted(
            mods,
            key=lambda item: (
                orden_usuario_map.get(item["slug"], int(item["orden_gui"])),
                int(item["orden_gui"]),
                int(item["id_num"]),
            ),
        )
        pos_visual_por_slug = {
            item["slug"]: idx for idx, item in enumerate(mods_por_visual, start=1)
        }

        with ui.column().classes("w-full sr-card-alt p-3 gap-1.5"):
            with ui.row().classes("w-full items-center justify-between gap-2 flex-wrap"):
                with ui.row().classes("items-center gap-1.5 flex-wrap"):
                    status_badge(
                        "GUI #1..#7 → Usuario (Local)",
                        tone="info",
                        extra_classes="text-[10px] py-0.5 px-2",
                    )
                    status_badge(
                        "Mover / Renombrar → Proyecto (app/config/)",
                        tone="warn",
                        extra_classes="text-[10px] py-0.5 px-2",
                    )
                if orden_usuario_map:
                    def _restaurar_orden_visual() -> None:
                        restaurar_orden_modulos_usuario()
                        state["sidebar_modulos_orden"] = {}
                        _refrescar_sidebar_en_vivo()
                        _refrescar_vistas()
                        ui.notify(
                            "Orden visual restaurado al orden por defecto de modulos.json.",
                            type="info",
                            icon="restore",
                        )

                    ui.button(
                        "Restaurar orden visual",
                        icon="restore",
                        on_click=_restaurar_orden_visual,
                    ).props("outline dense no-caps").classes("text-[11px] px-2 sr-border sr-muted")

            ui.label(
                "El selector GUI #1..#7 guarda tu orden visual personal en user_prefs.json (sin modificar modulos.json). "
                "Mover ID y Renombrar modifican las carpetas físicas compartidas del proyecto."
            ).classes("text-[11px] sr-muted")

        for m in mods:
            existe = m["ruta"].exists()
            deps = get_dependencias_modulo(m["slug"])
            orden_gui_actual = int(pos_visual_por_slug.get(m["slug"], int(m["orden_gui"])))

            with ui.row().classes(
                "w-full items-center justify-between sr-card-alt px-3 py-2.5 gap-2 flex-wrap"
            ):
                with ui.column().classes("gap-0.5 flex-1 min-w-[200px] overflow-hidden"):
                    with ui.row().classes("items-center gap-2 flex-wrap"):
                        status_badge(
                            m["id"],
                            tone="primary",
                            extra_classes="text-[10px] py-0.5 px-2 font-mono",
                        )
                        ui.label(m["titulo_gui"]).classes("text-xs font-bold sr-heading")
                        ui.label(f"({m['slug']})").classes("text-[11px] font-mono sr-muted")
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
                    ).props("outlined dense options-dense").classes("w-24 text-[11px]")
                    sel_gui.tooltip(
                        "Cambiar orden visual personal en user_prefs.json (no modifica modulos.json)"
                    )
                    sel_gui.on_value_change(
                        lambda e, s=m["slug"], act=orden_gui_actual, mb=mods: cambiar_orden_gui_modulo(
                            s, int(e.value), act, mb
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

    def _render_editor_rutas(ent_origen: Dict[str, Tuple[str, str]]) -> None:
        datos_root = get_datos_root()
        prov_arch = _resolver_externa_segura("PROV_ARCHIVE_DIR")
        golden_dir = _resolver_externa_segura("GOLDEN_MASTER_DIR")
        mod_json = DIR_CONFIG / "modulos.json"
        ent_json = DIR_CONFIG / "entorno.json"

        val_datos, origen_datos = ent_origen.get("SR_DATA_DIR", ("", "default"))
        val_ingesta, origen_ingesta = ent_origen.get("SR_INGESTA_DIR", ("", "default"))
        val_prov, origen_prov = ent_origen.get("PROV_ARCHIVE_DIR", ("", "default"))
        val_golden, origen_golden = ent_origen.get("GOLDEN_MASTER_DIR", ("", "default"))
        demo_val, origen_demo = ent_origen.get("SR_DEMO_MODE", ("0", "default"))
        ingesta_dir = get_ingesta_global_dir(crear=False)

        with ui.row().classes("w-full items-center justify-between flex-wrap gap-2"):
            with ui.row().classes("items-center gap-1.5 flex-wrap"):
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
                        on_guardado=_refrescar_vistas,
                    ),
                ).props("outline dense no-caps").classes(
                    "text-[11px] px-2 sr-border sr-text"
                ).tooltip("Editar SR_DEMO_MODE en entorno.local.json")

            ui.button(
                "Asegurar estructura y accesos directos",
                icon="sync",
                on_click=disparar_sync_carpetas,
            ).props("color=primary dense no-caps").classes("text-xs px-3 font-bold")

        filas_entorno = (
            ("Raíz Suite", DIR_SUITE, True, "default", None, ""),
            ("Raíz Datos (datos/)", datos_root, True, origen_datos, "SR_DATA_DIR", val_datos or str(datos_root)),
            ("Bandeja Global de Ingesta (SR_INGESTA_DIR)", ingesta_dir, True, origen_ingesta, "SR_INGESTA_DIR", val_ingesta or str(ingesta_dir)),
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
                                on_guardado=_refrescar_vistas,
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

    page_header(
        emoji="⚙️",
        titulo="Configuración, Rutas y Personalización",
        subtitulo="Precedencia de entorno: os.environ > .env > entorno.local.json > entorno.json",
        periodo_badge=("Sin período", "muted"),
        folder_buttons=[
            ("Recargar Rutas", "refresh", recargar_vista_rutas),
            ("Abrir config/", "folder_open", lambda: abrir_path_so(DIR_CONFIG, True, ui.notify)),
        ],
    )

    @ui.refreshable
    def panel_lista_secciones() -> None:
        ent_origen = cargar_entorno_con_origen()
        mods = listar_modulos(orden="id")
        total_mods = len(mods)
        ok_mods = sum(1 for m in mods if m["ruta"].exists())

        tema_spec = obtener_tema(str(state.get("tema_activo", DEFAULT_THEME_KEY)))
        modo_sidebar = str(state.get("sidebar_mode", DEFAULT_SIDEBAR_MODE))
        show_ids = bool(state.get("sidebar_show_ids", False))
        orden_cats, _ = _obtener_categorias_estado()
        _, origen_datos = ent_origen.get("SR_DATA_DIR", ("", "default"))
        demo_val, _ = ent_origen.get("SR_DEMO_MODE", ("0", "default"))

        resumen_por_key: Dict[str, Optional[Tuple[str, str]]] = {
            "preferencias": (
                f"{tema_spec['label']} · {'Categorías' if modo_sidebar == 'categorias' else 'Personalizado'} · IDs {'ON' if show_ids else 'OFF'}",
                "primary",
            ),
            "sidebar": (
                f"{len(orden_cats)} categorías · {total_mods} módulos",
                "info",
            ),
            "modulos": (
                f"{ok_mods}/{total_mods} carpetas OK",
                "ok" if ok_mods == total_mods else "warn",
            ),
            "rutas": (
                f"DEMO={'ON' if demo_val == '1' else 'OFF'} · {origen_datos}",
                _TONO_ORIGEN.get(origen_datos, "muted"),
            ),
            "maestros": None,
        }

        with ui.column().classes("w-full gap-2.5"):
            for idx_sec, (key, emoji, titulo, desc) in enumerate(_SECCIONES_CONFIG, start=1):
                es_activa = seccion_activa["key"] == key
                extra_cls = " sr-config-row-active" if es_activa else ""
                resumen = resumen_por_key.get(key)

                with ui.row().classes(
                    f"sr-config-row items-center justify-between px-3.5 py-3 gap-2.5 flex-nowrap{extra_cls}"
                ) as fila:
                    ui.label(emoji).classes("text-lg leading-none shrink-0 self-start mt-0.5")
                    with ui.column().classes("gap-1 min-w-0 flex-1"):
                        ui.label(f"{idx_sec}. {titulo}").classes(
                            "text-sm font-bold sr-heading leading-snug"
                        )
                        ui.label(desc).classes("text-[11px] sr-muted leading-snug")
                        with ui.row().classes("items-center flex-wrap gap-1.5 pt-0.5"):
                            alcance_txt, alcance_tone = _ALCANCE_SECCION[key]
                            status_badge(
                                alcance_txt,
                                tone=alcance_tone,
                                extra_classes="text-[10px] py-0.5 px-2",
                            )
                            if resumen is not None:
                                badge_txt, badge_tone = resumen
                                status_badge(
                                    badge_txt,
                                    tone=badge_tone,
                                    extra_classes="text-[10px] py-0.5 px-2 max-w-full whitespace-normal",
                                )
                    ui.icon(
                        "chevron_right" if not es_activa else "keyboard_double_arrow_right",
                        size="18px",
                    ).classes("sr-muted shrink-0")

                fila.on("click", lambda _, k=key: _toggle_seccion(k))

            if seccion_activa["key"] is None:
                ui.label(
                    "Seleccioná una sección para abrir su editor lateral con scroll interno (sin tapar la barra de navegación)."
                ).classes("text-[11px] sr-muted px-1 pt-1")

    @ui.refreshable
    def panel_inspector_contenido() -> None:
        key_render = seccion_activa["key"]
        if not key_render:
            return
        meta = next((s for s in _SECCIONES_CONFIG if s[0] == key_render), None)
        if meta is None:
            return
        _, emoji, titulo, desc = meta

        # Cabecera fija del panel inspector
        alcance_txt, alcance_tone = _ALCANCE_SECCION[key_render]
        with ui.row().classes(
            "w-full items-start justify-between gap-2 px-4 pt-4 pb-3 border-b sr-border shrink-0"
        ):
            with ui.column().classes("gap-0.5 min-w-0 flex-1"):
                with ui.row().classes("items-center gap-2 flex-wrap"):
                    ui.label(f"{emoji} {titulo}").classes("text-sm font-bold sr-heading")
                    status_badge(
                        alcance_txt,
                        tone=alcance_tone,
                        extra_classes="text-[10px] py-0.5 px-2",
                    )
                ui.label(desc).classes("text-[11px] sr-muted")
            ui.button(
                "Cerrar",
                icon="close",
                on_click=_cerrar_inspector,
            ).props("outline dense no-caps").classes("text-xs px-2.5 sr-border sr-muted shrink-0")

        # Cuerpo scrolleable exclusivo del panel derecho
        with ui.column().classes(
            "w-full flex-1 min-h-0 overflow-y-auto sr-inspector-scroll p-4 gap-3"
        ):
            if key_render == "preferencias":
                _render_editor_preferencias()
            elif key_render == "sidebar":
                _render_editor_sidebar()
            elif key_render == "modulos":
                _render_editor_modulos(listar_modulos(orden="id"))
            elif key_render == "rutas":
                _render_editor_rutas(cargar_entorno_con_origen())
            elif key_render == "maestros":
                render_editor_maestros(
                    verificar_disponible=verificar_disponible,
                    on_saved=_refrescar_vistas,
                )

    @ui.refreshable
    def panel_master_detail() -> None:
        if seccion_activa["key"] is None:
            with ui.column().classes("w-full gap-0"):
                panel_lista_secciones()
            return

        def _on_split_change(e: Any) -> None:
            if e.value is not None:
                split_ancho["pct"] = float(e.value)

        with ui.splitter(
            value=split_ancho["pct"],
            limits=(22, 55),
            on_change=_on_split_change,
        ).classes("w-full sr-splitter h-[calc(100vh-235px)]") as splitter:
            with splitter.before:
                with ui.column().classes(
                    "w-full h-full overflow-y-auto sr-inspector-scroll pr-3 gap-0"
                ):
                    panel_lista_secciones()

            with splitter.after:
                with ui.column().classes("w-full h-full pl-3 gap-0"):
                    with section_card("p-0 gap-0 h-full w-full flex flex-col overflow-hidden"):
                        panel_inspector_contenido()

    panel_master_detail()

    if isinstance(log_console_ref, dict):
        log_console_ref.setdefault("on_tema_change", []).append(
            lambda _k: _refrescar_vistas()
        )
