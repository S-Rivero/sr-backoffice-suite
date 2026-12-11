"""
Paquete `analytics_ecommerce` — SR BackOffice Suite
Análisis de Ingresos E-Commerce (Subdiarios Ventas vs. Productos por Comprobante)
y Contribución Marginal, Costos Evolutivos y Gastos de Servicios.
"""

from sr_backoffice.analytics_ecommerce import (
    cfg_analytics,
    in_extractor_costos,
    in_matriz_distribucion,
    out_dashboard_cm,
    out_hojas_cm,
    out_reporte_ingresos,
    out_workbook_cm,
    prep_gastos_servicios,
    prep_lista_costos,
    prep_productos_ecommerce,
    prep_segmentar_ventas,
    prep_unificar_comprobantes,
    proc_datos_cm,
    proc_gastos_servicios,
    proc_ingresos_cfinal,
    run_contribucion_marginal,
    run_ingresos,
)

__all__ = [
    "cfg_analytics",
    "prep_segmentar_ventas",
    "prep_productos_ecommerce",
    "prep_unificar_comprobantes",
    "out_reporte_ingresos",
    "run_ingresos",
    "in_extractor_costos",
    "in_matriz_distribucion",
    "prep_lista_costos",
    "proc_gastos_servicios",
    "prep_gastos_servicios",
    "proc_ingresos_cfinal",
    "proc_datos_cm",
    "out_dashboard_cm",
    "out_hojas_cm",
    "out_workbook_cm",
    "run_contribucion_marginal",
]
