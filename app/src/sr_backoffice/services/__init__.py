"""
SR BackOffice Suite — Capa de Servicios de Negocio (`sr_backoffice.services`).
"""

from __future__ import annotations

from sr_backoffice.services.registry import (
    SERVICIOS_REGISTRADOS,
    ServiceSpec,
    cargar_modulo_servicio,
    ejecutar_servicio,
    listar_servicios,
    listar_servicios_disponibles,
    modulo_disponible,
    obtener_servicio,
    resolver_callable,
    servicio_disponible,
)
from sr_backoffice.services.runner import ServiceResult, TaskRunner

__all__ = [
    "SERVICIOS_REGISTRADOS",
    "ServiceResult",
    "ServiceSpec",
    "TaskRunner",
    "cargar_modulo_servicio",
    "ejecutar_servicio",
    "listar_servicios",
    "listar_servicios_disponibles",
    "modulo_disponible",
    "obtener_servicio",
    "resolver_callable",
    "servicio_disponible",
]
