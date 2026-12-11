"""
SR BackOffice Suite — Registro Dinámico de Builders de Pestañas (1:1 con módulos instalados + Config).
"""

from __future__ import annotations

from typing import Any, Callable, Dict, Tuple

from sr_backoffice.gui.tabs.tab_config import construir_tab_config
from sr_backoffice.services.registry import cargar_modulo_servicio, modulo_disponible

TabBuilder = Callable[[Dict[str, Any], Callable[..., Any], Dict[str, Any]], None]

# Mapa declarativo slug -> (ruta_modulo_tab, nombre_funcion_builder)
_TAB_REGISTRY: Dict[str, Tuple[str, str]] = {
    "conciliacion_bancaria": ("sr_backoffice.gui.tabs.tab_bancos", "construir_tab_bancos"),
    "conciliaciones_mp": ("sr_backoffice.gui.tabs.tab_mp", "construir_tab_mp"),
    "facturas_proveedores": ("sr_backoffice.gui.tabs.tab_proveedores", "construir_tab_proveedores"),
    "subdiarios_iva": ("sr_backoffice.gui.tabs.tab_subdiarios", "construir_tab_subdiarios"),
    "analytics_ecommerce": ("sr_backoffice.gui.tabs.tab_analytics", "construir_tab_analytics"),
    "nivelacion_precios": ("sr_backoffice.gui.tabs.tab_precios_web", "construir_tab_precios_web"),
    "etiquetas_zpl": ("sr_backoffice.gui.tabs.tab_etiquetas_zpl", "construir_tab_etiquetas_zpl"),
}


def construir_tab_builders() -> Dict[str, TabBuilder]:
    """
    Carga dinámicamente únicamente los builders cuyas pestañas y paquetes de negocio
    existen físicamente en disco (permite clones limpios incrementales sin ImportError).
    """
    builders: Dict[str, TabBuilder] = {}
    for slug, (tab_module_path, attr_name) in _TAB_REGISTRY.items():
        if not modulo_disponible(f"sr_backoffice.{slug}"):
            continue
        if not modulo_disponible(tab_module_path):
            continue
        mod = cargar_modulo_servicio(tab_module_path)
        fn = getattr(mod, attr_name, None)
        if callable(fn):
            builders[slug] = fn
    return builders


TAB_BUILDERS: Dict[str, TabBuilder] = construir_tab_builders()

# Re-exportar símbolos de builders disponibles para retrocompatibilidad
for _slug, (_mod_path, _attr_name) in _TAB_REGISTRY.items():
    if _slug in TAB_BUILDERS:
        globals()[_attr_name] = TAB_BUILDERS[_slug]

__all__ = [
    "TAB_BUILDERS",
    "construir_tab_builders",
    "construir_tab_config",
] + [
    attr_name
    for slug, (_, attr_name) in _TAB_REGISTRY.items()
    if slug in TAB_BUILDERS
]
