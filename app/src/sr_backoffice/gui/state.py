"""
SR BackOffice Suite — Estado Reactivo de Sesión y Constantes de Branding.
"""

from __future__ import annotations

from datetime import datetime
from typing import Any, Dict, List

APP_TITLE = "SR BackOffice Suite"
APP_SUBTITLE = "Operaciones, Finanzas & E-Commerce"

BANCOS_BASE: List[str] = ["Galicia", "Comafi", "Macro", "Nacion"]
OPCIONES_MES: Dict[str, str] = {str(m).zfill(2): str(m).zfill(2) for m in range(1, 13)}
OPCIONES_ANIO: List[str] = [str(y) for y in range(2024, 2031)]


def crear_estado_inicial() -> Dict[str, Any]:
    """Genera el diccionario de estado reactivo compartido por la sesión GUI."""
    now = datetime.now()
    mes_default = str(now.month).zfill(2)
    anio_default = str(now.year)

    return {
        "mes": mes_default,
        "anio": anio_default,
        "ignorar_facturas": False,
        "ignorar_movs": False,
        "ejecutando": False,
        "sub_arca_tipo": "compras",
        "modo_ventas": "individual",
        "modo_arca_ventas": "individual",
        "arca_mes_desde": "01",
        "arca_anio_desde": "2026",
        "arca_mes_hasta": "07",
        "arca_anio_hasta": "2026",
        "mes_desde": "01",
        "anio_desde": "2026",
        "mes_hasta": "12",
        "anio_hasta": "2026",
        "cm_mes_desde": "04",
        "cm_anio_desde": "2026",
        "cm_mes_hasta": "06",
        "cm_anio_hasta": "2026",
        "cm_tiendas": "TODAS",
        "cm_incluir_gastos": True,
        "etiqueta_sel": None,
        "ai_mes_desde": "01",
        "ai_anio_desde": "2025",
        "ai_mes_hasta": "08",
        "ai_anio_hasta": "2026",
        "sv_ecom_mes_desde": "01",
        "sv_ecom_anio_desde": "2025",
        "sv_ecom_mes_hasta": "08",
        "sv_ecom_anio_hasta": "2026",
        "banco_sel": "Galicia",
        "cb_periodo_sel": "Auto (Detectar)",
        "cb_tolerancia": 10.0,
        "cb_ventana": 10,
        "lp_lote_sel": None,
        "lp_nuevo_lote": f"L76_{anio_default}-{mes_default}",
        "lp_copiar_plantilla": True,
        "lp_dry_run": False,
        "lp_permitir_parcial": False,
        "lp_usar_mas_reciente": False,
        "lp_aplicar_ajustes": False,
    }
