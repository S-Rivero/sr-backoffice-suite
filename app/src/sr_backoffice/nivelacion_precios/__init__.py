"""
SR BackOffice Suite — Módulo 06: Nivelación de Precios Web (nivelacion_precios)
===============================================================================
Pipeline de nivelación unificada de precios (Lista Nueva + tiendas web
habilitadas en `negocio.json`: Mercado Libre, Tienda Nube y WooCommerce) con
aritmética Decimal exacta.
"""

from sr_backoffice.nivelacion_precios.run_actualizar import ejecutar_lote

__all__ = ["ejecutar_lote"]
