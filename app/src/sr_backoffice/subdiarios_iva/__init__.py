"""
Paquete `subdiarios_iva` — SR BackOffice Suite
Conciliación de Subdiarios IVA (ARCA vs. ERP Compras y Ventas) y Auditoría de Correlatividad de Ventas.
"""

from sr_backoffice.subdiarios_iva import (
    in_insumos,
    out_reporte_iva,
    proc_compras,
    proc_correlatividad_ventas,
    proc_motor_iva,
    proc_ventas_arca,
)
from sr_backoffice.subdiarios_iva.proc_compras import (
    buscar_archivos_entrada,
    conciliar_rango_compras,
    ejecutar_conciliacion_subdiario_compras,
    ejecutar_matcheo_jerarquico,
    generar_excel_resultado,
    leer_arca,
)
from sr_backoffice.subdiarios_iva.proc_correlatividad_ventas import (
    analizar_correlatividad_datos,
    buscar_archivos_mensuales,
    ejecutar_verificacion_ventas,
    generar_excel_resultados_ventas,
    leer_subdiario_excel,
)
from sr_backoffice.subdiarios_iva.proc_ventas_arca import (
    buscar_archivos_entrada_ventas,
    conciliar_rango_ventas,
    conciliar_subdiario_ventas,
    ejecutar_matcheo_ventas,
    generar_excel_rango_ventas,
    generar_excel_resultado_ventas,
    leer_arca_ventas,
    leer_erp_ventas,
)

__all__ = [
    "in_insumos",
    "proc_motor_iva",
    "out_reporte_iva",
    "proc_compras",
    "proc_ventas_arca",
    "proc_correlatividad_ventas",
    "buscar_archivos_entrada",
    "leer_arca",
    "ejecutar_matcheo_jerarquico",
    "generar_excel_resultado",
    "ejecutar_conciliacion_subdiario_compras",
    "conciliar_rango_compras",
    "buscar_archivos_entrada_ventas",
    "leer_arca_ventas",
    "leer_erp_ventas",
    "ejecutar_matcheo_ventas",
    "generar_excel_resultado_ventas",
    "generar_excel_rango_ventas",
    "conciliar_subdiario_ventas",
    "conciliar_rango_ventas",
    "buscar_archivos_mensuales",
    "leer_subdiario_excel",
    "analizar_correlatividad_datos",
    "generar_excel_resultados_ventas",
    "ejecutar_verificacion_ventas",
]
