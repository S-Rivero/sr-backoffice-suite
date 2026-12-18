"""
SR BackOffice Suite — Catálogo Tipado de Servicios (registry.py)
================================================================
Centraliza el registro y resolución de todos los entrypoints ejecutables
de los 7 módulos de negocio (`M1..M7`) + utilidades de `core`, eliminando
llamadas `importlib.import_module` dispersas en `gui/tabs/`.
"""

from __future__ import annotations

import importlib
import importlib.util
from dataclasses import dataclass
from types import ModuleType
from typing import Any, Callable, Dict, List, Optional


@dataclass(frozen=True)
class ServiceSpec:
    """Especificación declarativa de un servicio ejecutable del sistema."""

    id: str
    modulo: str
    titulo: str
    descripcion: str
    module_path: str
    attr_name: str


SERVICIOS_REGISTRADOS: Dict[str, ServiceSpec] = {
    # --- CORE ---
    "core.sync_asegurar": ServiceSpec(
        id="core.sync_asegurar",
        modulo="core",
        titulo="Asegurar Estructura de Carpetas",
        descripcion="Crea carpetas de módulos, subcarpetas, .module_meta.json y accesos directos.",
        module_path="sr_backoffice.core.sync_carpetas",
        attr_name="asegurar_estructura",
    ),
    "core.sync_disco": ServiceSpec(
        id="core.sync_disco",
        modulo="core",
        titulo="Sincronizar Carpetas en Disco",
        descripcion="Sincroniza nombres físicos en datos/ contra modulos.json en 2 fases.",
        module_path="sr_backoffice.core.sync_carpetas",
        attr_name="sincronizar_en_disco",
    ),
    # --- M1: CONCILIACIÓN BANCARIA ---
    "bancos.conciliar": ServiceSpec(
        id="bancos.conciliar",
        modulo="conciliacion_bancaria",
        titulo="Conciliación Bancaria Multientidad",
        descripcion="Ejecuta el pipeline de 4 etapas (ERP vs Extracto bancario + Leave-k-Out).",
        module_path="sr_backoffice.conciliacion_bancaria.run_conciliador",
        attr_name="ejecutar_conciliacion",
    ),
    "bancos.auditar_pdf": ServiceSpec(
        id="bancos.auditar_pdf",
        modulo="conciliacion_bancaria",
        titulo="Auditoría de Extracto contra Resumen PDF",
        descripcion="Valida integridad del extracto bancario contra el resumen PDF oficial.",
        module_path="sr_backoffice.conciliacion_bancaria.tool_auditor_pdf",
        attr_name="auditar_extracto_contra_pdf",
    ),
    # --- M2: CONCILIACIONES MP ---
    "mp.tiendas": ServiceSpec(
        id="mp.tiendas",
        modulo="conciliaciones_mp",
        titulo="Conciliación Tiendas E-Commerce vs MP",
        descripcion="Matcheo contable de Tiendas E-Commerce (Facturas A, Pago Nube) contra Mercado Pago.",
        module_path="sr_backoffice.conciliaciones_mp.tiendas.run_tiendas",
        attr_name="ejecutar_orquestador_tiendas",
    ),
    "mp.billetera": ServiceSpec(
        id="mp.billetera",
        modulo="conciliaciones_mp",
        titulo="Conciliación Billetera MP / Carteras",
        descripcion="Matcheo de carteras bancarias contra movimientos de Mercado Pago.",
        module_path="sr_backoffice.conciliaciones_mp.billetera_mp.run_billetera",
        attr_name="ejecutar_orquestador_billetera",
    ),
    "mp.envios": ServiceSpec(
        id="mp.envios",
        modulo="conciliaciones_mp",
        titulo="Conciliación Envíos Andreani / Visa / MP",
        descripcion="Cruce de fletes Andreani contra extractos Visa y Mercado Pago.",
        module_path="sr_backoffice.conciliaciones_mp.envios.run_envios",
        attr_name="ejecutar_orquestador_visa_envios",
    ),
    "mp.visa_varios": ServiceSpec(
        id="mp.visa_varios",
        modulo="conciliaciones_mp",
        titulo="Conciliación Visa Varios",
        descripcion="Cruce de transferencias y gastos varios contra extractos Visa.",
        module_path="sr_backoffice.conciliaciones_mp.visa_varios.run_visa_varios",
        attr_name="ejecutar_orquestador_visa_varios",
    ),
    "mp.prep_comprobantes": ServiceSpec(
        id="mp.prep_comprobantes",
        modulo="conciliaciones_mp",
        titulo="Preparar Comprobantes Pendientes",
        descripcion="Normaliza y unifica comprobantes pendientes para conciliación MP.",
        module_path="sr_backoffice.conciliaciones_mp.tiendas.prep_comprobantes",
        attr_name="unificar_comprobantes",
    ),
    "mp.prep_movimientos": ServiceSpec(
        id="mp.prep_movimientos",
        modulo="conciliaciones_mp",
        titulo="Preparar Movimientos Mercado Pago",
        descripcion="Normaliza el extracto de movimientos de Mercado Pago.",
        module_path="sr_backoffice.conciliaciones_mp.ingesta_mp.prep_movimientos",
        attr_name="procesar_movimientos_mp",
    ),
    "mp.prep_carteras": ServiceSpec(
        id="mp.prep_carteras",
        modulo="conciliaciones_mp",
        titulo="Preparar Carteras",
        descripcion="Normaliza las planillas de carteras bancarias.",
        module_path="sr_backoffice.conciliaciones_mp.billetera_mp.prep_carteras",
        attr_name="procesar_carteras",
    ),
    "mp.prep_visa": ServiceSpec(
        id="mp.prep_visa",
        modulo="conciliaciones_mp",
        titulo="Preparar Extractos Visa",
        descripcion="Extrae y normaliza extractos PDF de tarjeta Visa.",
        module_path="sr_backoffice.conciliaciones_mp.ingesta_visa.run_preparar_visa",
        attr_name="ejecutar_orquestador_visa",
    ),
    "mp.prep_cancelados": ServiceSpec(
        id="mp.prep_cancelados",
        modulo="conciliaciones_mp",
        titulo="Preparar Cancelados",
        descripcion="Consolida registros de operaciones canceladas para filtrado.",
        module_path="sr_backoffice.conciliaciones_mp.ingesta_mp.prep_cancelados",
        attr_name="procesar_cancelados",
    ),
    # --- M3: FACTURAS DE PROVEEDORES ---
    "proveedores.pipeline": ServiceSpec(
        id="proveedores.pipeline",
        modulo="facturas_proveedores",
        titulo="Pipeline Facturas de Proveedores (PDFs)",
        descripcion="Procesa bandejas PDF (Andreani, LinkedStore, DLocal, ML), archiva y deduplica.",
        module_path="sr_backoffice.facturas_proveedores.run_facturas",
        attr_name="ejecutar_pipeline_facturas",
    ),
    "proveedores.pendientes": ServiceSpec(
        id="proveedores.pendientes",
        modulo="facturas_proveedores",
        titulo="Calcular Pendientes ERP",
        descripcion="Cruza facturas archivadas contra Subdiario de Compras ERP.",
        module_path="sr_backoffice.facturas_proveedores.proc_pendientes_erp",
        attr_name="calcular_pendientes",
    ),
    # --- M4: SUBDIARIOS IVA ---
    "subdiarios.compras": ServiceSpec(
        id="subdiarios.compras",
        modulo="subdiarios_iva",
        titulo="Conciliación Subdiario IVA Compras (Mes Individual)",
        descripcion="Cruza Mis Comprobantes Recibidos (ARCA) vs Libro IVA Compras (ERP) de un mes.",
        module_path="sr_backoffice.subdiarios_iva.proc_compras",
        attr_name="ejecutar_conciliacion_subdiario_compras",
    ),
    "subdiarios.compras_rango": ServiceSpec(
        id="subdiarios.compras_rango",
        modulo="subdiarios_iva",
        titulo="Conciliación Subdiario IVA Compras (Rango)",
        descripcion="Cruza Libro IVA Compras (ERP) vs ARCA consolidado por rango de meses con cruce inter-período.",
        module_path="sr_backoffice.subdiarios_iva.proc_compras",
        attr_name="conciliar_rango_compras",
    ),
    "subdiarios.ventas_arca": ServiceSpec(
        id="subdiarios.ventas_arca",
        modulo="subdiarios_iva",
        titulo="Conciliación Subdiario IVA Ventas (Mes Individual)",
        descripcion="Cruza Libro IVA Ventas (ERP) vs Mis Comprobantes Emitidos (ARCA) de un mes.",
        module_path="sr_backoffice.subdiarios_iva.proc_ventas_arca",
        attr_name="conciliar_subdiario_ventas",
    ),
    "subdiarios.ventas_arca_rango": ServiceSpec(
        id="subdiarios.ventas_arca_rango",
        modulo="subdiarios_iva",
        titulo="Conciliación Subdiario IVA Ventas (Rango)",
        descripcion="Cruza Libro IVA Ventas (ERP) vs ARCA consolidado por rango de meses.",
        module_path="sr_backoffice.subdiarios_iva.proc_ventas_arca",
        attr_name="conciliar_rango_ventas",
    ),
    "subdiarios.correlatividad_ventas": ServiceSpec(
        id="subdiarios.correlatividad_ventas",
        modulo="subdiarios_iva",
        titulo="Verificación Correlatividad de Ventas",
        descripcion="Audita saltos, duplicados e inconsistencias cronológicas de comprobantes.",
        module_path="sr_backoffice.subdiarios_iva.proc_correlatividad_ventas",
        attr_name="ejecutar_verificacion_ventas",
    ),
    # --- M5: ANALYTICS E-COMMERCE ---
    "analytics.lista_costos": ServiceSpec(
        id="analytics.lista_costos",
        modulo="analytics_ecommerce",
        titulo="Procesar Lista de Costos",
        descripcion="Actualiza la base normalizada de listas de costos.",
        module_path="sr_backoffice.analytics_ecommerce.prep_lista_costos",
        attr_name="main",
    ),
    "analytics.gastos_servicios": ServiceSpec(
        id="analytics.gastos_servicios",
        modulo="analytics_ecommerce",
        titulo="Procesar Gastos y Servicios",
        descripcion="Clasifica gastos operativos y servicios de tiendas.",
        module_path="sr_backoffice.analytics_ecommerce.prep_gastos_servicios",
        attr_name="main",
    ),
    "analytics.contribucion_marginal": ServiceSpec(
        id="analytics.contribucion_marginal",
        modulo="analytics_ecommerce",
        titulo="Resumen Estadísticas / Contribución Marginal",
        descripcion="Genera el informe consolidado mensualizado de contribución marginal.",
        module_path="sr_backoffice.analytics_ecommerce.run_contribucion_marginal",
        attr_name="ejecutar_resumen_estadisticas",
    ),
    "analytics.ingresos_pipeline": ServiceSpec(
        id="analytics.ingresos_pipeline",
        modulo="analytics_ecommerce",
        titulo="Pipeline Completo de Ingresos E-Commerce",
        descripcion="Prepara intermedios (Subdiario + Ecommerce) y genera el reporte consolidado.",
        module_path="sr_backoffice.analytics_ecommerce.run_ingresos",
        attr_name="ejecutar_pipeline_ingresos",
    ),
    "analytics.ingresos_reporte": ServiceSpec(
        id="analytics.ingresos_reporte",
        modulo="analytics_ecommerce",
        titulo="Reporte Consolidado de Ingresos",
        descripcion="Unifica los intermedios ya preparados en el reporte consolidado de ingresos.",
        module_path="sr_backoffice.analytics_ecommerce.out_reporte_ingresos",
        attr_name="ejecutar_unificacion",
    ),
    "analytics.segmentar_ventas": ServiceSpec(
        id="analytics.segmentar_ventas",
        modulo="analytics_ecommerce",
        titulo="Segmentar Subdiario de Ventas",
        descripcion="Paso 1 granular: segmenta el subdiario de ventas por canal.",
        module_path="sr_backoffice.analytics_ecommerce.prep_segmentar_ventas",
        attr_name="ejecutar_procesamiento_subdiarios",
    ),
    "analytics.productos_ecommerce": ServiceSpec(
        id="analytics.productos_ecommerce",
        modulo="analytics_ecommerce",
        titulo="Extraer Productos y PDFs Tiendas E-Commerce",
        descripcion="Paso 2 granular: prepara ingresos y productos de tiendas ecommerce.",
        module_path="sr_backoffice.analytics_ecommerce.prep_productos_ecommerce",
        attr_name="preparar_ingresos_ecommerce",
    ),
    "analytics.unificar_comprobantes": ServiceSpec(
        id="analytics.unificar_comprobantes",
        modulo="analytics_ecommerce",
        titulo="Unificar Comprobantes E-Commerce",
        descripcion="Paso 3 granular: unifica ingresos por comprobante.",
        module_path="sr_backoffice.analytics_ecommerce.prep_unificar_comprobantes",
        attr_name="unificar_ingresos_por_comprobante",
    ),
    # --- M6: NIVELACIÓN DE PRECIOS WEB ---
    "precios.actualizar_lote": ServiceSpec(
        id="precios.actualizar_lote",
        modulo="nivelacion_precios",
        titulo="Actualizar Lote de Precios Web",
        descripcion="Ejecuta la nivelación unificada de tiendas web y genera comparativa e importables.",
        module_path="sr_backoffice.nivelacion_precios.run_actualizar",
        attr_name="ejecutar_lote",
    ),
    "precios.crear_lote": ServiceSpec(
        id="precios.crear_lote",
        modulo="nivelacion_precios",
        titulo="Crear Lote de Precios Web",
        descripcion="Crea la estructura de carpetas para un nuevo lote de nivelación.",
        module_path="sr_backoffice.nivelacion_precios.cfg_maestro",
        attr_name="crear_lote",
    ),
    # --- M7: ETIQUETAS ZPL ---
    "etiquetas.formatear": ServiceSpec(
        id="etiquetas.formatear",
        modulo="etiquetas_zpl",
        titulo="Formatear Etiquetas ZPL (3 Columnas)",
        descripcion="Convierte ZPL de Mercado Libre Full a formato térmico 29x20mm 3 columnas.",
        module_path="sr_backoffice.etiquetas_zpl.formateador_zpl",
        attr_name="ejecutar_formateo_etiquetas",
    ),
}


def modulo_disponible(module_path: str) -> bool:
    """Indica si el módulo Python `module_path` existe en disco sin importarlo."""
    if not module_path:
        return False
    try:
        return importlib.util.find_spec(module_path) is not None
    except (ModuleNotFoundError, ValueError, ImportError):
        return False


def servicio_disponible(spec: ServiceSpec) -> bool:
    """Indica si el módulo destino de `spec` está presente en disco."""
    return modulo_disponible(spec.module_path)


def listar_servicios(
    modulo: Optional[str] = None,
    solo_disponibles: bool = False,
) -> List[ServiceSpec]:
    """Devuelve la lista de servicios registrados, opcionalmente filtrados por módulo y disponibilidad."""
    specs = list(SERVICIOS_REGISTRADOS.values())
    if modulo is not None:
        specs = [s for s in specs if s.modulo == modulo]
    if solo_disponibles:
        specs = [s for s in specs if servicio_disponible(s)]
    return specs


def listar_servicios_disponibles(modulo: Optional[str] = None) -> List[ServiceSpec]:
    """Devuelve únicamente los servicios cuyos módulos existen físicamente en disco."""
    return listar_servicios(modulo=modulo, solo_disponibles=True)


def obtener_servicio(service_id: str) -> ServiceSpec:
    """Devuelve el `ServiceSpec` para `service_id` o lanza `KeyError` con mensaje claro."""
    if service_id not in SERVICIOS_REGISTRADOS:
        disponibles = ", ".join(sorted(SERVICIOS_REGISTRADOS.keys()))
        raise KeyError(
            f"Servicio '{service_id}' no registrado. IDs válidos: {disponibles}"
        )
    return SERVICIOS_REGISTRADOS[service_id]


def cargar_modulo_servicio(module_path: str) -> ModuleType:
    """Carga un módulo canónico de `sr_backoffice.*` de forma centralizada."""
    if not module_path.startswith("sr_backoffice."):
        raise ValueError(
            f"Ruta de módulo inválida '{module_path}': debe comenzar con 'sr_backoffice.'."
        )
    return importlib.import_module(module_path)


def resolver_callable(service_id: str) -> Callable[..., Any]:
    """Importa el módulo del servicio y retorna el callable registrado."""
    spec = obtener_servicio(service_id)
    mod = cargar_modulo_servicio(spec.module_path)
    fn = getattr(mod, spec.attr_name, None)
    if fn is None or not callable(fn):
        raise AttributeError(
            f"El servicio '{service_id}' no expone un callable '{spec.attr_name}' en '{spec.module_path}'."
        )
    return fn


def ejecutar_servicio(service_id: str, *args: Any, **kwargs: Any) -> Any:
    """Resuelve y ejecuta directamente el callable registrado bajo `service_id`."""
    fn = resolver_callable(service_id)
    return fn(*args, **kwargs)
