"""
SR BackOffice Suite — Editor de Mapeos y Maestros de Equivalencias (maestros_panel.py).

Panel modular reutilizable dentro de Configuración & Rutas:
- Subpestañas extensibles por módulo (inicia con Subdiarios IVA / Comprobantes).
- Modo Lectura limpio por defecto (solo valor vigente, texto seleccionable/copiable).
- Edición protegida por verificación de disponibilidad del TaskRunner + diálogo de confirmación.
- Persistencia de diff mínimo en `app/config/negocio.local.json` preservando el resto intacto.
"""

from __future__ import annotations

import copy
from typing import Any, Callable, Dict, List, Optional, Tuple

from sr_backoffice.core.comprobantes import (
    calcular_overrides_desde_borrador,
    obtener_tabla_mapeos_vigente,
    obtener_tipos_canonicos_disponibles,
)
from sr_backoffice.core.config_negocio import guardar_erp_mapeos_locales

# Registro declarativo extensible de subpestañas por módulo
_MODULOS_MAESTROS: List[Tuple[str, str, str]] = [
    ("subdiarios_iva", "⚖️", "Subdiarios IVA (Comprobantes)"),
]

_TABLAS_SUBDIARIOS: Dict[str, str] = {
    "erp_a_canonico": "Siglas ERP → Canónico",
    "arca_a_canonico": "Códigos ARCA → Canónico",
    "equivalencias_cruce": "Equivalencias de Cruce",
}

_ETIQUETAS_COLUMNAS: Dict[str, Tuple[str, str]] = {
    "erp_a_canonico": ("Sigla / Descripción ERP", "Tipo Canónico Vigente"),
    "arca_a_canonico": ("Código / Descripción ARCA", "Tipo Canónico Vigente"),
    "equivalencias_cruce": ("Tipo Canónico Origen", "Tipos Compatibles en Cruce"),
}


def _formatear_valor_tabla(tabla_key: str, valor: Any) -> str:
    if tabla_key == "equivalencias_cruce":
        if isinstance(valor, (list, set, tuple)):
            return ", ".join(str(v) for v in valor)
        return str(valor or "")
    return str(valor or "")


def _coincide_busqueda(fila: Dict[str, Any], tabla_key: str, termino: str) -> bool:
    if not termino:
        return True
    q = termino.strip().upper()
    if not q:
        return True
    clave_txt = str(fila.get("clave", "")).upper()
    val_txt = _formatear_valor_tabla(tabla_key, fila.get("valor_vigente")).upper()
    return q in clave_txt or q in val_txt


def render_editor_maestros(
    verificar_disponible: Callable[[], Tuple[bool, str]],
    on_saved: Optional[Callable[[], None]] = None,
) -> None:
    """
    Renderiza el editor de Mapeos y Maestros de Equivalencias con subpestañas por módulo,
    modo lectura por defecto y modo edición protegido por confirmación explícita.
    """
    from nicegui import ui

    estado: Dict[str, Any] = {
        "modulo_activo": _MODULOS_MAESTROS[0][0],
        "tabla_activa": "erp_a_canonico",
        "busqueda": "",
        "modo_edicion": False,
        "borrador": {},
    }

    def _cargar_borrador_desde_vigente() -> None:
        estado["borrador"] = copy.deepcopy(obtener_tabla_mapeos_vigente())

    def _solicitar_edicion() -> None:
        ocupado, tarea = verificar_disponible()
        if ocupado:
            ui.notify(
                f"Operación bloqueada: hay una tarea en ejecución ({tarea}). Esperá a que finalice.",
                type="warning",
                icon="lock",
            )
            return

        with ui.dialog() as dlg, ui.card().classes("w-full max-w-md sr-dialog-card p-5 gap-3"):
            ui.label("¿Habilitar modo edición sobre los mapeos locales?").classes(
                "text-sm font-bold sr-heading"
            )
            ui.label(
                "Los cambios se guardarán únicamente como overrides en "
                "app/config/negocio.local.json, sin modificar los defaults de fábrica."
            ).classes("text-xs sr-muted leading-relaxed")

            def _confirmar_edicion() -> None:
                ocupado_now, tarea_now = verificar_disponible()
                if ocupado_now:
                    ui.notify(
                        f"Operación bloqueada: hay una tarea en ejecución ({tarea_now}).",
                        type="warning",
                        icon="lock",
                    )
                    dlg.close()
                    return
                _cargar_borrador_desde_vigente()
                estado["modo_edicion"] = True
                dlg.close()
                panel_contenido_modulo.refresh()

            with ui.row().classes("w-full justify-end gap-2 mt-1"):
                ui.button("Cancelar", on_click=dlg.close).props("flat dense no-caps").classes(
                    "text-xs sr-muted"
                )
                ui.button(
                    "Sí, editar",
                    icon="edit",
                    on_click=_confirmar_edicion,
                ).props("color=primary dense no-caps").classes("text-xs px-3 font-bold")

        dlg.open()

    def _cancelar_edicion() -> None:
        estado["modo_edicion"] = False
        estado["borrador"] = {}
        panel_contenido_modulo.refresh()

    def _guardar_cambios() -> None:
        ocupado, tarea = verificar_disponible()
        if ocupado:
            ui.notify(
                f"Operación bloqueada: hay una tarea en ejecución ({tarea}). Esperá a que finalice.",
                type="warning",
                icon="lock",
            )
            return

        borrador = estado.get("borrador") or {}
        try:
            ovr_erp = calcular_overrides_desde_borrador(
                "erp_a_canonico", borrador.get("erp_a_canonico", [])
            )
            ovr_arca = calcular_overrides_desde_borrador(
                "arca_a_canonico", borrador.get("arca_a_canonico", [])
            )
            ovr_eq = calcular_overrides_desde_borrador(
                "equivalencias_cruce", borrador.get("equivalencias_cruce", [])
            )
            guardar_erp_mapeos_locales(
                mapeo_tipos_erp=ovr_erp,
                mapeo_tipos_arca=ovr_arca,
                equivalencias_tipos=ovr_eq,
            )
            estado["modo_edicion"] = False
            estado["borrador"] = {}
            panel_contenido_modulo.refresh()
            if callable(on_saved):
                on_saved()
            ui.notify(
                "Mapeos guardados en negocio.local.json y recargados en vivo.",
                type="positive",
                icon="check_circle",
                duration=4000,
            )
        except Exception as exc:
            ui.notify(f"No se pudieron guardar los mapeos: {exc}", type="negative")

    # Barra superior extensible de subpestañas por módulo
    with ui.row().classes("w-full items-center border-b sr-border pb-1"):
        with ui.tabs(value=estado["modulo_activo"]).props(
            "dense no-caps align=left inline-label active-color=primary indicator-color=primary"
        ).classes("w-full") as tabs_mod:
            for mod_key, mod_emoji, mod_label in _MODULOS_MAESTROS:
                ui.tab(mod_key, label=f"{mod_emoji} {mod_label}").classes("text-xs font-semibold")

        def _on_tab_change(e: Any) -> None:
            nuevo_mod = str(e.value or _MODULOS_MAESTROS[0][0])
            if nuevo_mod != estado["modulo_activo"]:
                estado["modulo_activo"] = nuevo_mod
                panel_contenido_modulo.refresh()

        tabs_mod.on_value_change(_on_tab_change)

    @ui.refreshable
    def panel_filas_tabla() -> None:
        tabla_key = str(estado["tabla_activa"])
        en_edicion = bool(estado["modo_edicion"])
        col_izq, col_der = _ETIQUETAS_COLUMNAS[tabla_key]

        if en_edicion:
            filas_todas: List[Dict[str, Any]] = estado["borrador"].get(tabla_key, [])
        else:
            filas_todas = obtener_tabla_mapeos_vigente().get(tabla_key, [])

        filas_visibles = [
            f for f in filas_todas if _coincide_busqueda(f, tabla_key, str(estado["busqueda"]))
        ]

        # Contenedor scrolleable limpio
        with ui.column().classes(
            "w-full sr-surface rounded-lg border sr-border overflow-hidden gap-0"
        ):
            # Cabecera de tabla
            with ui.row().classes(
                "w-full items-center justify-between px-3 py-2 border-b sr-border sr-card-alt gap-2 flex-nowrap"
            ):
                ui.label(col_izq).classes(
                    "text-[11px] font-bold sr-muted uppercase tracking-wide flex-1 min-w-0"
                )
                ui.label(col_der).classes(
                    "text-[11px] font-bold sr-muted uppercase tracking-wide flex-1 min-w-0"
                )
                if en_edicion:
                    ui.label("").classes("w-14 shrink-0")

            with ui.column().classes(
                "w-full max-h-[42vh] overflow-y-auto divide-y sr-border gap-0"
            ):
                if not filas_visibles:
                    ui.label("No hay reglas que coincidan con el filtro.").classes(
                        "text-xs sr-muted px-3 py-4 text-center w-full"
                    )
                    return

                if not en_edicion:
                    # MODO LECTURA: limpio, sin badges ni ruido visual, texto seleccionable/copiable
                    for fila in filas_visibles:
                        clave_str = str(fila["clave"])
                        val_str = _formatear_valor_tabla(tabla_key, fila["valor_vigente"])
                        with ui.row().classes(
                            "w-full items-center justify-between px-3 py-1.5 gap-2 flex-nowrap hover:bg-black/5"
                        ):
                            ui.label(clave_str).classes(
                                "text-xs font-mono sr-heading flex-1 min-w-0 break-words select-text"
                            )
                            ui.label(val_str).classes(
                                "text-xs font-mono sr-text flex-1 min-w-0 break-words select-text"
                            )
                    return

                # MODO EDICIÓN
                tipos_canonicos = obtener_tipos_canonicos_disponibles()
                es_eq = tabla_key == "equivalencias_cruce"

                for fila in filas_visibles:
                    clave_str = str(fila["clave"])
                    val_def = fila.get("valor_default")
                    es_solo_local = bool(fila.get("es_solo_local"))
                    val_vig = fila.get("valor_vigente")

                    with ui.row().classes(
                        "w-full items-center justify-between px-3 py-1.5 gap-2 flex-wrap"
                    ):
                        ui.label(clave_str).classes(
                            "text-xs font-mono sr-heading flex-1 min-w-[160px] break-words select-text"
                        )

                        if not es_eq:
                            val_actual = str(val_vig or "")
                            opciones = list(tipos_canonicos)
                            if val_actual and val_actual not in opciones:
                                opciones = sorted(set(opciones) | {val_actual})

                            def _on_edit_str(e: Any, row_ref: Dict[str, Any] = fila) -> None:
                                nuevo = str(e.value or "").strip().upper()
                                if not nuevo:
                                    return
                                row_ref["valor_vigente"] = nuevo
                                row_ref["es_personalizado"] = (
                                    row_ref.get("valor_default") is None
                                    or nuevo != row_ref.get("valor_default")
                                )
                                panel_filas_tabla.refresh()

                            ui.select(
                                options=opciones,
                                value=val_actual,
                                with_input=True,
                                new_value_mode="add-unique",
                                on_change=_on_edit_str,
                            ).props("outlined dense options-dense").classes(
                                "flex-1 min-w-[180px] text-xs font-mono"
                            )
                        else:
                            vals_actuales = (
                                list(val_vig) if isinstance(val_vig, list) else []
                            )
                            opciones_eq = sorted(set(tipos_canonicos) | set(vals_actuales))

                            def _on_edit_eq(e: Any, row_ref: Dict[str, Any] = fila) -> None:
                                raw_sel = e.value or []
                                limpios = sorted(
                                    {str(v).strip().upper() for v in raw_sel if str(v).strip()}
                                )
                                row_ref["valor_vigente"] = limpios
                                row_ref["es_personalizado"] = (
                                    row_ref.get("valor_default") is None
                                    or limpios != row_ref.get("valor_default")
                                )
                                panel_filas_tabla.refresh()

                            ui.select(
                                options=opciones_eq,
                                value=vals_actuales,
                                multiple=True,
                                with_input=True,
                                new_value_mode="add-unique",
                                on_change=_on_edit_eq,
                            ).props("outlined dense options-dense use-chips").classes(
                                "flex-1 min-w-[200px] text-xs font-mono"
                            )

                        # Acciones discretas por fila
                        with ui.row().classes("items-center justify-end gap-0.5 w-14 shrink-0"):
                            piso_default = (
                                val_def is not None and val_vig != val_def
                            )
                            if piso_default:
                                def _restaurar_fila(row_ref: Dict[str, Any] = fila) -> None:
                                    row_ref["valor_vigente"] = copy.deepcopy(
                                        row_ref["valor_default"]
                                    )
                                    row_ref["es_personalizado"] = False
                                    panel_filas_tabla.refresh()

                                default_txt = _formatear_valor_tabla(tabla_key, val_def)
                                ui.button(
                                    icon="undo",
                                    on_click=_restaurar_fila,
                                ).props("flat round dense size=sm").classes(
                                    "sr-muted"
                                ).tooltip(f"Default: {default_txt}")

                            if es_solo_local:
                                def _eliminar_fila(
                                    clave_del: str = clave_str,
                                    t_key: str = tabla_key,
                                ) -> None:
                                    estado["borrador"][t_key] = [
                                        r
                                        for r in estado["borrador"].get(t_key, [])
                                        if r.get("clave") != clave_del
                                    ]
                                    panel_filas_tabla.refresh()

                                ui.button(
                                    icon="delete_outline",
                                    on_click=_eliminar_fila,
                                ).props("flat round dense size=sm").classes(
                                    "text-red-400"
                                ).tooltip("Eliminar regla local")

    @ui.refreshable
    def panel_contenido_modulo() -> None:
        if estado["modulo_activo"] != "subdiarios_iva":
            return

        en_edicion = bool(estado["modo_edicion"])
        tabla_key = str(estado["tabla_activa"])
        es_eq = tabla_key == "equivalencias_cruce"

        # Barra de selección de tabla + buscador en vivo + botón Editar
        with ui.column().classes("w-full gap-2.5"):
            with ui.row().classes("w-full items-center justify-between gap-2 flex-wrap"):
                def _on_tabla_change(e: Any) -> None:
                    nueva = str(e.value or "erp_a_canonico")
                    if nueva != estado["tabla_activa"]:
                        estado["tabla_activa"] = nueva
                        panel_contenido_modulo.refresh()

                with ui.row().classes("sr-toggle-wrap"):
                    ui.toggle(
                        _TABLAS_SUBDIARIOS,
                        value=tabla_key,
                        on_change=_on_tabla_change,
                    ).props("dense no-caps unelevated toggle-color=primary").classes("text-xs")

                if not en_edicion:
                    ui.button(
                        "Editar",
                        icon="edit",
                        on_click=_solicitar_edicion,
                    ).props("outline dense no-caps color=primary").classes(
                        "text-xs px-3 font-semibold"
                    )

            # Buscador en vivo
            with ui.row().classes("w-full items-center gap-2 flex-wrap"):
                def _on_busqueda(e: Any) -> None:
                    estado["busqueda"] = str(e.value or "")
                    panel_filas_tabla.refresh()

                inp_buscar = ui.input(
                    value=estado["busqueda"],
                    placeholder="Buscar por clave o tipo canónico...",
                    on_change=_on_busqueda,
                ).props("outlined dense clearable").classes("flex-1 min-w-[200px] text-xs")
                with inp_buscar.add_slot("prepend"):
                    ui.icon("search", size="16px").classes("sr-muted")

            # Formulario compacto para agregar nueva regla (solo en Modo Edición)
            if en_edicion:
                tipos_canonicos = obtener_tipos_canonicos_disponibles()
                with ui.column().classes("w-full sr-card-alt p-3 gap-2"):
                    ui.label("Agregar nueva regla local").classes(
                        "text-[11px] font-bold sr-heading"
                    )
                    with ui.row().classes("w-full items-center gap-2 flex-wrap"):
                        placeholder_clave = (
                            "Ej. FACPX"
                            if tabla_key == "erp_a_canonico"
                            else (
                                "Ej. 99 - COMPROBANTE X"
                                if tabla_key == "arca_a_canonico"
                                else "Ej. TIPO_ORIGEN"
                            )
                        )
                        inp_nueva_clave = ui.input(
                            placeholder=placeholder_clave,
                            label="Clave",
                        ).props("outlined dense").classes(
                            "flex-1 min-w-[160px] text-xs font-mono"
                        )

                        if not es_eq:
                            sel_nuevo_val = ui.select(
                                options=tipos_canonicos,
                                value=None,
                                label="Tipo canónico destino",
                                with_input=True,
                                new_value_mode="add-unique",
                            ).props("outlined dense options-dense").classes(
                                "flex-1 min-w-[180px] text-xs font-mono"
                            )
                        else:
                            sel_nuevo_val = ui.select(
                                options=tipos_canonicos,
                                value=[],
                                multiple=True,
                                label="Tipos compatibles",
                                with_input=True,
                                new_value_mode="add-unique",
                            ).props("outlined dense options-dense use-chips").classes(
                                "flex-1 min-w-[200px] text-xs font-mono"
                            )

                        def _agregar_regla() -> None:
                            clave_nueva = str(inp_nueva_clave.value or "").strip().upper()
                            if not clave_nueva:
                                ui.notify(
                                    "Ingresá una clave para la nueva regla.",
                                    type="warning",
                                )
                                return

                            filas_actuales = estado["borrador"].get(tabla_key, [])
                            if any(r.get("clave") == clave_nueva for r in filas_actuales):
                                ui.notify(
                                    f"La clave '{clave_nueva}' ya existe en esta tabla.",
                                    type="warning",
                                )
                                return

                            if not es_eq:
                                val_nuevo: Any = str(sel_nuevo_val.value or "").strip().upper()
                                if not val_nuevo:
                                    ui.notify(
                                        "Seleccioná o ingresá un tipo canónico destino.",
                                        type="warning",
                                    )
                                    return
                            else:
                                raw_vals = sel_nuevo_val.value or []
                                val_nuevo = sorted(
                                    {str(v).strip().upper() for v in raw_vals if str(v).strip()}
                                )
                                if not val_nuevo:
                                    ui.notify(
                                        "Seleccioná al menos un tipo compatible.",
                                        type="warning",
                                    )
                                    return

                            filas_actuales.append(
                                {
                                    "clave": clave_nueva,
                                    "valor_vigente": val_nuevo,
                                    "valor_default": None,
                                    "es_personalizado": True,
                                    "es_solo_local": True,
                                }
                            )
                            filas_actuales.sort(key=lambda r: str(r.get("clave", "")))
                            inp_nueva_clave.value = ""
                            sel_nuevo_val.value = [] if es_eq else None
                            panel_filas_tabla.refresh()
                            ui.notify(
                                f"Regla '{clave_nueva}' agregada al borrador.",
                                type="info",
                                icon="add_circle",
                            )

                        ui.button(
                            "Agregar regla",
                            icon="add",
                            on_click=_agregar_regla,
                        ).props("color=primary dense no-caps").classes(
                            "text-xs px-3 font-semibold"
                        )

            # Tabla principal (lectura o edición)
            panel_filas_tabla()

            # Barra inferior fija de acciones en Modo Edición
            if en_edicion:
                with ui.row().classes(
                    "w-full items-center justify-between pt-2 border-t sr-border gap-2 flex-wrap"
                ):
                    ui.label(
                        "Solo se persistirán los cambios respecto a los defaults de fábrica."
                    ).classes("text-[11px] sr-muted")

                    with ui.row().classes("items-center gap-2"):
                        ui.button(
                            "Cancelar",
                            on_click=_cancelar_edicion,
                        ).props("flat dense no-caps").classes("text-xs sr-muted")
                        ui.button(
                            "Guardar cambios",
                            icon="save",
                            on_click=_guardar_cambios,
                        ).props("color=primary dense no-caps").classes(
                            "text-xs px-3 font-bold"
                        )

    panel_contenido_modulo()
