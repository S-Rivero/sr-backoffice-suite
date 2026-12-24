"""
SR BackOffice Suite — Entrypoint Principal de la Interfaz Gráfica (NiceGUI 3.16+).

Uso CLI:
  - Arranque estándar (escritorio nativo con fallback navegador):
      python -m sr_backoffice.gui.app
  - Diagnóstico determinista (sin levantar servidor):
      python -m sr_backoffice.gui.app --check
  - Arranque web headless en puerto específico:
      python -m sr_backoffice.gui.app --port 8099 --no-browser
"""

from __future__ import annotations

import argparse
import os
import sys
import tempfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

_DIR_SRC = Path(__file__).resolve().parents[2]
if str(_DIR_SRC) not in sys.path:
    sys.path.insert(0, str(_DIR_SRC))

from sr_backoffice.core.paths import (  # noqa: E402
    get_datos_root,
    get_ingesta_global_dir,
    listar_modulos,
)
from sr_backoffice.gui.components import (  # noqa: E402
    abrir_modal_carga_inteligente,
    abrir_path_so,
    aplicar_estilo_ventana_win32,
    calcular_geometria_inicial,
    construir_cabecera,
    construir_panel_consola,
    contar_pendientes_bandeja_global,
    crear_ejecutor_tareas,
    obtener_resolucion_pantalla_win32,
    obtener_ruta_icono_app,
    status_badge,
)
from sr_backoffice.gui.scanners import (  # noqa: E402
    MODULOS_DESTINO_GUI,
    ejecutar_diagnostico,
)
from sr_backoffice.gui.state import (  # noqa: E402
    APP_SUBTITLE,
    APP_TITLE,
    crear_estado_inicial,
)
from sr_backoffice.gui.tabs import TAB_BUILDERS, construir_tab_config  # noqa: E402
from sr_backoffice.gui.theme import (  # noqa: E402
    DEFAULT_DENSITY,
    DEFAULT_SIDEBAR_ASIGNACION,
    DEFAULT_SIDEBAR_CATEGORIAS_ORDEN,
    DEFAULT_SIDEBAR_MODE,
    DEFAULT_THEME_KEY,
    aplicar_densidad,
    aplicar_tema,
    inyectar_estilos_base,
    obtener_tema,
    obtener_tema_inicial,
)

__all__ = [
    "APP_SUBTITLE",
    "APP_TITLE",
    "MODULOS_DESTINO_GUI",
    "TAB_BUILDERS",
    "construir_interfaz",
    "ejecutar_diagnostico",
    "main",
]

# Agrupación de módulos por dominio en la sidebar izquierda (D1)
_GRUPOS_SIDEBAR: List[Tuple[str, List[str]]] = [
    ("Finanzas & Fiscal", ["conciliacion_bancaria", "subdiarios_iva", "facturas_proveedores"]),
    ("E-Commerce", ["analytics_ecommerce", "conciliaciones_mp", "nivelacion_precios"]),
    ("Operaciones", ["etiquetas_zpl"]),
]

_EMOJIS_MODULO: Dict[str, str] = {
    "conciliacion_bancaria": "🏛️",
    "conciliaciones_mp": "💳",
    "facturas_proveedores": "🧾",
    "subdiarios_iva": "⚖️",
    "analytics_ecommerce": "📊",
    "nivelacion_precios": "🏷️",
    "etiquetas_zpl": "📦",
}


def _agrupar_modulos_sidebar(
    modulos_gui: List[Dict[str, Any]],
    sidebar_mode: str = DEFAULT_SIDEBAR_MODE,
    sidebar_categorias: Optional[Dict[str, Any]] = None,
    modulos_orden: Optional[Dict[str, int]] = None,
) -> List[Tuple[str, List[Dict[str, Any]]]]:
    """
    Agrupa los módulos habilitados disponibles en `TAB_BUILDERS` para la sidebar:
    - Aplica `modulos_orden` (`GUI_MODULOS_ORDEN` personal del usuario) sobre `orden_gui`
      default de `modulos.json` cuando está definido.
    - En modo `"personalizado"`: una única sección `"Módulos"` ordenada visualmente.
    - En modo `"categorias"`: agrupa según `orden` + `asignacion` (con fallback `"Otros"`),
      respetando el orden visual dentro de cada categoría.
    """
    disponibles_list = [m for m in modulos_gui if m["slug"] in TAB_BUILDERS]
    if not disponibles_list:
        return []

    if isinstance(modulos_orden, dict) and modulos_orden:
        disponibles_list = sorted(
            disponibles_list,
            key=lambda m: (
                modulos_orden.get(m["slug"], int(m.get("orden_gui", 999))),
                int(m.get("orden_gui", 999)),
                int(m.get("id_num", 999)),
            ),
        )

    if sidebar_mode == "personalizado":
        return [("Módulos", disponibles_list)]

    cfg_cats = sidebar_categorias if isinstance(sidebar_categorias, dict) else {}
    orden = cfg_cats.get("orden") or list(DEFAULT_SIDEBAR_CATEGORIAS_ORDEN)
    asignacion = cfg_cats.get("asignacion")
    if not isinstance(asignacion, dict):
        asignacion = dict(DEFAULT_SIDEBAR_ASIGNACION)

    usados: set[str] = set()
    grupos: List[Tuple[str, List[Dict[str, Any]]]] = []

    for nombre_grupo in orden:
        items = [
            m
            for m in disponibles_list
            if asignacion.get(m["slug"]) == nombre_grupo and m["slug"] not in usados
        ]
        if items:
            grupos.append((nombre_grupo, items))
            usados.update(m["slug"] for m in items)

    restantes = [m for m in disponibles_list if m["slug"] not in usados]
    if restantes:
        grupos.append(("Otros", restantes))

    return grupos


def construir_interfaz() -> None:
    """Construye el árbol completo de widgets NiceGUI dentro del contexto root."""
    from nicegui import ui

    state = crear_estado_inicial()
    inyectar_estilos_base()
    tema_inicial = state.get("tema_activo", DEFAULT_THEME_KEY)
    spec_inicial = obtener_tema(tema_inicial)
    dark_mode_ctrl = ui.dark_mode(value=bool(spec_inicial["is_dark"]))
    aplicar_tema(tema_inicial, dark_mode_ctrl)
    aplicar_densidad(str(state.get("densidad_ui", DEFAULT_DENSITY)))

    log_console_ref: Dict[str, Any] = {
        "log": None,
        "spinner": None,
        "progress": None,
        "status_pill": None,
        "mini_status": None,
        "on_periodo_change": [],
        "on_tema_change": [],
    }
    ejecutar_tarea = crear_ejecutor_tareas(state, log_console_ref)

    modulos_gui = listar_modulos(orden="gui", solo_habilitados=True)
    grupos_iniciales = _agrupar_modulos_sidebar(
        modulos_gui,
        sidebar_mode=str(state.get("sidebar_mode", DEFAULT_SIDEBAR_MODE)),
        sidebar_categorias=state.get("sidebar_categorias"),
        modulos_orden=state.get("sidebar_modulos_orden"),
    )
    modulos_ordenados = [m for _, items in grupos_iniciales for m in items]

    primer_slug = modulos_ordenados[0]["slug"] if modulos_ordenados else "_config"
    state["vista_activa"] = primer_slug

    # Sidebar izquierda dinámica (@ui.refreshable)
    nav_items: Dict[str, Any] = {}
    panels_ref: Dict[str, Any] = {"widget": None}

    def _seleccionar_vista(slug_destino: str) -> None:
        state["vista_activa"] = slug_destino
        if panels_ref["widget"] is not None:
            panels_ref["widget"].set_value(slug_destino)
        for k, btn_nav in nav_items.items():
            if k == slug_destino:
                btn_nav.classes(add="sr-nav-item-active")
            else:
                btn_nav.classes(remove="sr-nav-item-active")

    drawer = ui.left_drawer(value=True, bordered=False).props(
        "width=265 breakpoint=960"
    ).classes("sr-drawer p-3 flex flex-col justify-between")

    construir_cabecera(
        state,
        log_console_ref=log_console_ref,
        drawer=drawer,
        dark_mode_ctrl=dark_mode_ctrl,
    )

    @ui.refreshable
    def render_sidebar_nav() -> None:
        cfg_widget = nav_items.get("_config")
        nav_items.clear()
        if cfg_widget is not None:
            nav_items["_config"] = cfg_widget

        mods_actuales = listar_modulos(orden="gui", solo_habilitados=True)
        grupos_actuales = _agrupar_modulos_sidebar(
            mods_actuales,
            sidebar_mode=str(state.get("sidebar_mode", DEFAULT_SIDEBAR_MODE)),
            sidebar_categorias=state.get("sidebar_categorias"),
            modulos_orden=state.get("sidebar_modulos_orden"),
        )
        mostrar_ids = bool(state.get("sidebar_show_ids", False))
        vista_actual = state.get("vista_activa")

        with ui.column().classes("w-full gap-3"):
            for nombre_grupo, items in grupos_actuales:
                with ui.column().classes("w-full gap-1"):
                    ui.label(nombre_grupo).classes("sr-nav-group-label")
                    for mod_info in items:
                        slug = mod_info["slug"]
                        emoji = _EMOJIS_MODULO.get(slug, "📁")
                        mod_id = str(mod_info.get("id", "")).zfill(2)
                        activo_cls = " sr-nav-item-active" if slug == vista_actual else ""

                        with ui.row().classes(
                            f"sr-nav-item items-center justify-between gap-2{activo_cls}"
                        ) as item_row:
                            with ui.row().classes("items-center gap-2 min-w-0"):
                                ui.label(emoji).classes("text-base leading-none")
                                ui.label(mod_info["tab_gui"]).classes(
                                    "text-xs truncate"
                                )
                            if mostrar_ids:
                                ui.label(mod_id).classes("sr-nav-id")

                        item_row.on("click", lambda _, s=slug: _seleccionar_vista(s))
                        nav_items[slug] = item_row

    def _actualizar_sidebar_ids(mostrar: bool) -> None:
        state["sidebar_show_ids"] = bool(mostrar)
        render_sidebar_nav.refresh()

    log_console_ref["refresh_sidebar"] = render_sidebar_nav.refresh
    log_console_ref["set_sidebar_show_ids"] = _actualizar_sidebar_ids

    with drawer:
        render_sidebar_nav()

        # Bloque inferior fijo: Sistema
        bandeja_cache = {"count": contar_pendientes_bandeja_global()}

        def _abrir_bandeja_global() -> None:
            abrir_modal_carga_inteligente(
                titulo="Bandeja Global de Ingesta (Todos los módulos)",
                modulo_default=None,
                descripcion=(
                    "Archivos detectados en 00_Ingesta_Global/. Todos los insumos reconocidos "
                    "de cualquier módulo se muestran listos para mover a su carpeta destino."
                ),
                log_console_ref=log_console_ref,
                anio_default=str(state["anio"]),
                mes_default=str(state["mes"]).zfill(2),
                precargar_bandeja=True,
                mostrar_banner_bandeja=False,
            )

        @ui.refreshable
        def render_bandeja_global_btn() -> None:
            n_pend = bandeja_cache["count"]
            with ui.row().classes("w-full items-center gap-1 flex-nowrap"):
                with ui.button(on_click=_abrir_bandeja_global).props(
                    "outline color=primary dense no-caps"
                    if n_pend > 0
                    else "outline dense no-caps"
                ).classes("flex-1 text-xs sr-border px-2"):
                    with ui.row().classes("w-full items-center justify-between gap-1 flex-nowrap"):
                        ui.label("📥 Bandeja Global").classes("text-xs font-semibold truncate")
                        status_badge(
                            str(n_pend),
                            tone="primary" if n_pend > 0 else "muted",
                            extra_classes="text-[10px] py-0 px-1.5 font-mono",
                        )
                ui.button(
                    icon="folder_open",
                    on_click=lambda: abrir_path_so(
                        get_ingesta_global_dir(crear=True), True, ui.notify
                    ),
                ).props("outline dense size=sm").classes("sr-border sr-muted").tooltip(
                    "Abrir carpeta 00_Ingesta_Global/"
                )

        def _refresh_bandeja_badge(solo_si_cambia: bool = False) -> None:
            try:
                nuevo = contar_pendientes_bandeja_global()
            except Exception:
                return
            if solo_si_cambia and nuevo == bandeja_cache["count"]:
                return
            bandeja_cache["count"] = nuevo
            render_bandeja_global_btn.refresh()

        log_console_ref["refresh_bandeja_badge"] = _refresh_bandeja_badge

        with ui.column().classes("w-full gap-1.5 pt-3 border-t sr-border"):
            ui.label("Sistema").classes("sr-nav-group-label")
            render_bandeja_global_btn()

            cfg_activo_cls = " sr-nav-item-active" if primer_slug == "_config" else ""
            with ui.row().classes(
                f"sr-nav-item items-center justify-between gap-2{cfg_activo_cls}"
            ) as cfg_row:
                with ui.row().classes("items-center gap-2"):
                    ui.label("⚙️").classes("text-base leading-none")
                    ui.label("Configuración & Rutas").classes("text-xs")
            cfg_row.on("click", lambda _: _seleccionar_vista("_config"))
            nav_items["_config"] = cfg_row

            ui.button(
                "📂 Abrir datos/",
                on_click=lambda: abrir_path_so(get_datos_root(), True, ui.notify),
            ).props("outline dense no-caps").classes(
                "w-full text-xs mt-1 sr-border sr-text"
            )

    # Workspace central (flex-1 + consola plegable anclada al pie del área principal)
    with ui.column().classes("sr-workspace w-full flex-1 p-5 gap-4"):
        with ui.tab_panels(value=primer_slug).props("animated=false").classes(
            "w-full bg-transparent p-0"
        ) as tab_panels:
            panels_ref["widget"] = tab_panels

            for mod_info in modulos_ordenados:
                slug = mod_info["slug"]
                builder = TAB_BUILDERS[slug]
                with ui.tab_panel(slug).classes("p-0 gap-4"):
                    builder(state, ejecutar_tarea, log_console_ref)

            with ui.tab_panel("_config").classes("p-0 gap-4"):
                construir_tab_config(state, ejecutar_tarea, log_console_ref)

    # Consola plegable al pie del workspace (sidebar ocupa 100% hasta el borde inferior)
    construir_panel_consola(log_console_ref, state=state)


def _parse_args(argv: Optional[List[str]] = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=f"{APP_TITLE} — Lanzador GUI")
    parser.add_argument(
        "--check",
        action="store_true",
        help="Ejecuta validación determinista de imports de módulos instalados, rutas y escaneadores sin levantar servidor.",
    )
    parser.add_argument(
        "--port",
        type=int,
        default=None,
        help="Puerto HTTP para ejecutar en modo servidor web (ej. 8099).",
    )
    parser.add_argument(
        "--no-browser",
        action="store_true",
        help="Inicia servidor web en segundo plano sin abrir ventana nativa ni navegador.",
    )
    parser.add_argument(
        "--host",
        type=str,
        default="127.0.0.1",
        help="Host de enlace en modo web (default: 127.0.0.1).",
    )
    return parser.parse_args(argv)


def asegurar_cwd_seguro_para_pywebview(
    fallback_dir: Optional[Path] = None,
) -> bool:
    """
    Evita la colisión de `pythonnet` (`from System import Array`) cuando Windows
    abre un `.bat` desde una ruta UNC y CMD cambia el CWD a `C:\\Windows`
    (donde existe la carpeta `C:\\Windows\\System` que sombrea al namespace .NET `System`).

    Retorna `True` si detectó colisión y reubicó el CWD / limpió `sys.path`.
    """
    try:
        cwd_actual = Path.cwd()
    except OSError:
        return False

    if not (cwd_actual / "System").is_dir():
        return False

    cwd_norm = str(cwd_actual.resolve()).lower()
    destino = Path(fallback_dir) if fallback_dir is not None else Path(tempfile.gettempdir())
    destino.mkdir(parents=True, exist_ok=True)
    os.chdir(destino)

    sys.path[:] = [
        p
        for p in sys.path
        if p != "" and str(Path(p).resolve()).lower() != cwd_norm
    ]
    if "System" in sys.modules:
        mod_sys = sys.modules["System"]
        if getattr(mod_sys, "__file__", None) is None and hasattr(mod_sys, "__path__"):
            del sys.modules["System"]
    return True


def main(argv: Optional[List[str]] = None) -> int:
    args = _parse_args(argv)

    if args.check:
        return ejecutar_diagnostico()

    from nicegui import app, ui

    icon_path = obtener_ruta_icono_app()
    favicon_arg: Optional[str] = str(icon_path) if icon_path.exists() else None

    if args.no_browser or args.port is not None:
        port_eff = args.port or 8080
        ui.run(
            root=construir_interfaz,
            native=False,
            host=args.host,
            port=port_eff,
            show=not args.no_browser,
            title=APP_TITLE,
            favicon=favicon_arg,
            reload=False,
        )
        return 0

    ancho_scr, alto_scr = obtener_resolucion_pantalla_win32()
    geometria = calcular_geometria_inicial(ancho_scr, alto_scr)
    if geometria["maximized"]:
        app.native.window_args["maximized"] = True

    spec_ini = obtener_tema(obtener_tema_inicial())
    caption_hex_ini = str(spec_ini["tokens"].get("--sr-surface", spec_ini["bg_swatch"]))
    aplicar_estilo_ventana_win32(
        titulo_ventana=APP_TITLE,
        es_dark=bool(spec_ini["is_dark"]),
        caption_hex=caption_hex_ini,
        icon_path=icon_path if icon_path.exists() else None,
    )

    asegurar_cwd_seguro_para_pywebview()

    try:
        ui.run(
            root=construir_interfaz,
            native=True,
            window_size=geometria["window_size"],
            title=APP_TITLE,
            favicon=favicon_arg,
            reload=False,
        )
    except Exception as exc:
        print(f"[AVISO] Falló inicio nativo, iniciando en modo navegador local: {exc}")
        ui.run(
            root=construir_interfaz,
            native=False,
            port=8080,
            title=APP_TITLE,
            favicon=favicon_arg,
            reload=False,
        )
    return 0


if __name__ in {"__main__", "__mp_main__"}:
    rc = main()
    if rc:
        sys.exit(rc)
