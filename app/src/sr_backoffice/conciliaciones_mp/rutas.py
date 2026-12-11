"""
Adaptador interno de rutas para el módulo `conciliaciones_mp` (02_Conciliaciones_MP).
Respaldado 100% por `core.paths.get_path("conciliaciones_mp", ...)`.
"""

from __future__ import annotations

import sys
from pathlib import Path

from sr_backoffice.core.paths import get_path as _core_get_path

SLUG_MODULO = "conciliaciones_mp"

# Mapeo oficial de claves internas → subrutas dentro de 02_Conciliaciones_MP/ (Propuesta 1)
SUBRUTAS: dict[str, str] = {
    # Entradas
    "movs_mp": "1_Entrada/reportes_mp",
    "pago_nube": "1_Entrada/pago_nube",
    "movs_visa": "1_Entrada/pdfs_visa",
    "movs_carteras": "1_Entrada/movs_carteras",
    "comprobantes_pendientes": "1_Entrada/comprobantes_pendientes",
    "cancelados_entrada": "1_Entrada/cancelados",
    "facturas_a_tiendas": "1_Entrada/facturas_a_tiendas",
    "facturas_externas": "1_Entrada/facturas_externas",
    # Intermedios (dentro de _cache/, redirigido a 99_Sistema_No_Tocar/_cache/conciliaciones_mp/)
    "comprobantes_procesados": "_cache/comprobantes_procesados",
    "cancelados_procesados": "_cache/cancelados",
    "movs_mp_clasificados": "_cache/mp_clasificados",
    "visa_clasificados": "_cache/visa_clasificados",
    "carteras_procesadas": "_cache/carteras_procesadas",
    # Resultados
    "matcheo_tiendas": "2_Resultados/tiendas",
    "matcheo_billetera": "2_Resultados/billetera_mp",
    "matcheo_envios": "2_Resultados/envios",
    "matcheo_varios": "2_Resultados/varios",
    "resumen_facturas_externas": "_cache/Resumen_Facturas_Externas.xlsx",
}

_CLAVES_DIRECTORIO_CACHE = {
    "comprobantes_procesados",
    "cancelados_procesados",
    "movs_mp_clasificados",
    "visa_clasificados",
    "carteras_procesadas",
}

_CLAVES_ARCHIVO = {
    "resumen_facturas_externas",
}


def asegurar_subcarpetas_cache() -> None:
    """Crea todas las subcarpetas de `_cache/` si todavía no existen."""
    for clave in _CLAVES_DIRECTORIO_CACHE:
        ruta = _core_get_path(SLUG_MODULO, SUBRUTAS[clave])
        ruta.mkdir(parents=True, exist_ok=True)


def obtener_ruta(clave: str, crear: bool = False) -> str:
    """
    Resuelve la ruta absoluta (como str) para la clave solicitada dentro de
    `02_Conciliaciones_MP` usando `core.paths.get_path`.

    Para las claves de `_cache/`, asegura automáticamente la existencia de la
    carpeta (o carpeta padre en caso de archivo) para evitar fallos por falta
    de subdirectorios intermedios.
    """
    if clave not in SUBRUTAS:
        disponibles = ", ".join(sorted(SUBRUTAS.keys()))
        raise KeyError(
            f"[ERROR CRÍTICO DE RUTA] Clave desconocida '{clave}' en conciliaciones_mp. "
            f"Disponibles: {disponibles}"
        )

    ruta = _core_get_path(SLUG_MODULO, SUBRUTAS[clave])

    if clave in _CLAVES_DIRECTORIO_CACHE or (crear and clave not in _CLAVES_ARCHIVO):
        ruta.mkdir(parents=True, exist_ok=True)
    elif clave in _CLAVES_ARCHIVO:
        ruta.parent.mkdir(parents=True, exist_ok=True)

    return str(ruta)
