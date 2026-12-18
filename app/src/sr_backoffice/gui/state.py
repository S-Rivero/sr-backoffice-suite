"""
SR BackOffice Suite — Estado Reactivo de Sesión y Constantes de Branding.
"""

from __future__ import annotations

from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from sr_backoffice.gui.theme import (
    cargar_config_sidebar,
    cargar_densidad_usuario,
    obtener_tema_inicial,
)

APP_TITLE = "SR BackOffice Suite"
APP_SUBTITLE = "Operaciones, Finanzas & E-Commerce"
APP_VERSION = "v0.2.5"

BANCOS_BASE: List[str] = ["Galicia", "Comafi", "Macro", "Nacion"]
OPCIONES_MES: Dict[str, str] = {str(m).zfill(2): str(m).zfill(2) for m in range(1, 13)}
OPCIONES_ANIO: List[str] = [str(y) for y in range(2024, 2031)]


def calcular_periodo_mes_anterior(ahora: Optional[datetime] = None) -> Tuple[str, str]:
    """Retorna `(mes, anio)` del mes anterior al actual (ej. enero -> 12 del año previo)."""
    ref = ahora or datetime.now()
    if ref.month == 1:
        return "12", str(ref.year - 1)
    return str(ref.month - 1).zfill(2), str(ref.year)


def desplazar_periodo(state: Dict[str, Any], delta_meses: int) -> Tuple[str, str]:
    """Desplaza `state['mes']` / `state['anio']` en `delta_meses` y retorna `(mes, anio)`."""
    mes_actual = int(str(state.get("mes", "01")))
    anio_actual = int(str(state.get("anio", datetime.now().year)))
    total_meses = (anio_actual * 12 + (mes_actual - 1)) + int(delta_meses)
    nuevo_anio, nuevo_mes_idx = divmod(total_meses, 12)
    nuevo_mes_str = str(nuevo_mes_idx + 1).zfill(2)
    nuevo_anio_str = str(nuevo_anio)
    state["mes"] = nuevo_mes_str
    state["anio"] = nuevo_anio_str
    return nuevo_mes_str, nuevo_anio_str


def _normalizar_bool(valor: Any, default: bool = False) -> bool:
    if isinstance(valor, bool):
        return valor
    if isinstance(valor, (int, float)):
        return bool(valor)
    if isinstance(valor, str):
        v = valor.strip().lower()
        if v in ("1", "true", "yes", "si", "sí", "on"):
            return True
        if v in ("0", "false", "no", "off", ""):
            return False
    return default


def crear_estado_inicial(
    ahora: Optional[datetime] = None,
    config_dir: Optional[Path] = None,
) -> Dict[str, Any]:
    """Genera el diccionario de estado reactivo compartido por la sesión GUI."""
    mes_default, anio_default = calcular_periodo_mes_anterior(ahora)
    tema_inicial = obtener_tema_inicial(config_dir=config_dir)
    densidad_inicial = cargar_densidad_usuario(config_dir=config_dir)
    sidebar_cfg = cargar_config_sidebar(config_dir=config_dir)

    return {
        "mes": mes_default,
        "anio": anio_default,
        "tema_activo": tema_inicial,
        "densidad_ui": densidad_inicial,
        "vista_activa": None,
        "consola_colapsada": True,
        "sidebar_mode": sidebar_cfg["mode"],
        "sidebar_show_ids": sidebar_cfg["show_ids"],
        "sidebar_categorias": {
            "orden": list(sidebar_cfg["orden"]),
            "asignacion": dict(sidebar_cfg["asignacion"]),
        },
        "sidebar_modulos_orden": dict(sidebar_cfg.get("modulos_orden") or {}),
        "ultima_tarea": None,
        "ignorar_facturas": False,
        "ignorar_movs": False,
        "ejecutando": False,
        "sub_arca_tipo": "compras",
        "modo_ventas": "individual",
        "modo_arca_compras": "individual",
        "compras_mes_desde": "01",
        "compras_anio_desde": "2026",
        "compras_mes_hasta": "07",
        "compras_anio_hasta": "2026",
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
