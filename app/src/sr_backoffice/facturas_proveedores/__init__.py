"""
Paquete `facturas_proveedores` — SR BackOffice Suite
Pipeline de ingesta PDF, normalización Decimal, archivo cronológico ISO 8601
y cruce de pendientes contra Subdiarios de Compras del ERP.
"""

from sr_backoffice.facturas_proveedores.in_pdf_andreani import procesar_pdf_andreani
from sr_backoffice.facturas_proveedores.in_pdf_dlocal import procesar_pdf_dlocal
from sr_backoffice.facturas_proveedores.in_pdf_linkedstore import procesar_pdf_linkedstore
from sr_backoffice.facturas_proveedores.in_pdf_mercadolibre import procesar_pdf_mercadolibre
from sr_backoffice.facturas_proveedores.out_excel_facturas import (
    COLUMNAS_CARGA_ERP,
    actualizar_indice_maestro,
    generar_excel_lote_actual,
    generar_excel_pendientes_erp,
)
from sr_backoffice.facturas_proveedores.proc_archivo_pdf import (
    archivar_pdf_cronologico,
    generar_nombre_canonico_iso8601,
    mover_a_duplicados,
    mover_a_error,
)
from sr_backoffice.facturas_proveedores.proc_facturas import (
    REGISTRO_PROVEEDORES,
    CamposFiscalesFaltantesError,
    ComprobanteInvalidoError,
    ErrorFacturaProveedor,
    ProveedorNoSoportadoError,
    normalizar_esquema_factura,
    obtener_tupla_identidad,
    procesar_factura_proveedor,
    to_decimal,
)
from sr_backoffice.facturas_proveedores.proc_pendientes_erp import (
    calcular_pendientes,
    cargar_claves_erp,
    cargar_indice,
    desmarcar_como_cargado,
    marcar_como_cargado,
    marcar_comprobantes_por_terminos,
    marcar_lote_actual,
)
from sr_backoffice.facturas_proveedores.run_facturas import ejecutar_pipeline_facturas

__all__ = [
    "COLUMNAS_CARGA_ERP",
    "REGISTRO_PROVEEDORES",
    "ErrorFacturaProveedor",
    "ProveedorNoSoportadoError",
    "ComprobanteInvalidoError",
    "CamposFiscalesFaltantesError",
    "procesar_pdf_andreani",
    "procesar_pdf_dlocal",
    "procesar_pdf_linkedstore",
    "procesar_pdf_mercadolibre",
    "procesar_factura_proveedor",
    "normalizar_esquema_factura",
    "obtener_tupla_identidad",
    "to_decimal",
    "generar_nombre_canonico_iso8601",
    "archivar_pdf_cronologico",
    "mover_a_duplicados",
    "mover_a_error",
    "generar_excel_lote_actual",
    "actualizar_indice_maestro",
    "generar_excel_pendientes_erp",
    "cargar_indice",
    "cargar_claves_erp",
    "calcular_pendientes",
    "marcar_como_cargado",
    "desmarcar_como_cargado",
    "marcar_comprobantes_por_terminos",
    "marcar_lote_actual",
    "ejecutar_pipeline_facturas",
]
