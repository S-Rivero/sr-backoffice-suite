"""
SR BackOffice Suite — Módulo 01: Conciliación Bancaria (conciliacion_bancaria)
==============================================================================
Pipeline unificado de Conciliación Bancaria v2 (Lectura Extracto + Mayor ERP →
Estandarización → Segregación Operativos vs Impuestos/Comisiones → Motor Conciliador
4 Etapas con Leave-k-Out → Reporte Excel corporativo de hasta 6 solapas).
"""

from sr_backoffice.conciliacion_bancaria import cfg_mapeador
from sr_backoffice.conciliacion_bancaria import registry_bancos
from sr_backoffice.conciliacion_bancaria import run_conciliador
from sr_backoffice.conciliacion_bancaria.registry_bancos import (
    AdaptadorBancoPerfil,
    listar_adaptadores,
    obtener_adaptador,
    obtener_extensiones_banco,
    registrar_adaptador,
)
from sr_backoffice.conciliacion_bancaria.run_conciliador import (
    ejecutar_conciliacion,
    ejecutar_todos_los_listos,
)
from sr_backoffice.conciliacion_bancaria.proc_conciliador import conciliar_movimientos
from sr_backoffice.conciliacion_bancaria.out_reporte import generar_reporte_conciliacion

__all__ = [
    "cfg_mapeador",
    "registry_bancos",
    "run_conciliador",
    "AdaptadorBancoPerfil",
    "listar_adaptadores",
    "obtener_adaptador",
    "obtener_extensiones_banco",
    "registrar_adaptador",
    "ejecutar_conciliacion",
    "ejecutar_todos_los_listos",
    "conciliar_movimientos",
    "generar_reporte_conciliacion",
]
