"""SR BackOffice Suite — Componentes reutilizables de la interfaz NiceGUI."""

from __future__ import annotations

from sr_backoffice.gui.components.config_dialogs import (
    abrir_dialogo_mover_modulo,
    abrir_dialogo_renombrar_modulo,
)
from sr_backoffice.gui.components.console import (
    construir_panel_consola,
    crear_ejecutor_tareas,
)
from sr_backoffice.gui.components.fs_actions import abrir_path_so
from sr_backoffice.gui.components.header import construir_cabecera
from sr_backoffice.gui.components.ingesta_bandeja import (
    contar_pendientes_bandeja_global,
    escanear_bandeja_global,
    procesar_lote_bandeja_global,
)
from sr_backoffice.gui.components.ingesta_detectors import (
    ResolucionIngesta,
    cargar_catalogo_ingesta,
    construir_destino_manual,
    detectar_insumo_universal,
    detectar_subdiario_iva,
    listar_modulos_ingesta,
    listar_tipos_entrada_modulo,
    recargar_catalogo_ingesta,
)
from sr_backoffice.gui.components.maestros_panel import render_editor_maestros
from sr_backoffice.gui.components.module_flow import (
    escanear_resultados_recientes,
    formatear_tamano,
    render_bloque_entradas,
    render_bloque_resultados,
)
from sr_backoffice.gui.components.ui_kit import (
    actualizar_status_badge,
    empty_state,
    page_header,
    section_card,
    status_badge,
)
from sr_backoffice.gui.components.upload_modal import (
    abrir_modal_carga,
    abrir_modal_carga_inteligente,
    construir_nombre_destino,
    guardar_bytes_ingesta,
    guardar_lote_ingesta,
    sanitizar_comentario,
)
from sr_backoffice.gui.components.window_win32 import (
    aplicar_estilo_ventana_win32,
    calcular_geometria_inicial,
    hex_a_colorref,
    obtener_resolucion_pantalla_win32,
    obtener_ruta_icono_app,
)

__all__ = [
    "ResolucionIngesta",
    "abrir_dialogo_mover_modulo",
    "abrir_dialogo_renombrar_modulo",
    "abrir_modal_carga",
    "abrir_modal_carga_inteligente",
    "abrir_path_so",
    "actualizar_status_badge",
    "aplicar_estilo_ventana_win32",
    "calcular_geometria_inicial",
    "cargar_catalogo_ingesta",
    "construir_cabecera",
    "construir_destino_manual",
    "construir_nombre_destino",
    "construir_panel_consola",
    "contar_pendientes_bandeja_global",
    "crear_ejecutor_tareas",
    "detectar_insumo_universal",
    "detectar_subdiario_iva",
    "empty_state",
    "escanear_bandeja_global",
    "escanear_resultados_recientes",
    "formatear_tamano",
    "guardar_bytes_ingesta",
    "guardar_lote_ingesta",
    "hex_a_colorref",
    "listar_modulos_ingesta",
    "listar_tipos_entrada_modulo",
    "obtener_resolucion_pantalla_win32",
    "obtener_ruta_icono_app",
    "page_header",
    "procesar_lote_bandeja_global",
    "recargar_catalogo_ingesta",
    "render_bloque_entradas",
    "render_bloque_resultados",
    "render_editor_maestros",
    "sanitizar_comentario",
    "section_card",
    "status_badge",
]
