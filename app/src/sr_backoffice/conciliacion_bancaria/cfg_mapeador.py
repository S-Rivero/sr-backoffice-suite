"""
Mapeador Declarativo de Conceptos Bancarios y Contables.
Módulo: conciliacion_bancaria/cfg_mapeador.py
Responsabilidad: Cargar la configuración `cfg_mapeos.json`, fusionarla dinámicamente
con los overrides locales (`bancos.patrones_erp_extra` en `config_negocio`) y resolver
el concepto canónico estandarizado (`concepto_estandar`) para movimientos del ERP y de
cualquier entidad bancaria.
"""

from __future__ import annotations

import copy
import json
from pathlib import Path
from typing import Any, Dict, List, Optional

from sr_backoffice.core import config_negocio

_RUTA_CONFIG = Path(__file__).resolve().parent / "cfg_mapeos.json"
_CONFIG_BASE_CACHE: Optional[Dict[str, Any]] = None


def _cargar_base_mapeos() -> Dict[str, Any]:
    """Carga y cachea el JSON base `cfg_mapeos.json`."""
    global _CONFIG_BASE_CACHE
    if _CONFIG_BASE_CACHE is None:
        if _RUTA_CONFIG.exists():
            with open(_RUTA_CONFIG, "r", encoding="utf-8") as f:
                _CONFIG_BASE_CACHE = json.load(f)
        else:
            _CONFIG_BASE_CACHE = {"erp": {}, "bancos": {}}
    return copy.deepcopy(_CONFIG_BASE_CACHE)


def _combinar_lista_sin_duplicados(base: List[str], extra: List[str]) -> List[str]:
    """Combina dos listas de strings preservando el orden y evitando duplicados (case-insensitive)."""
    resultado: List[str] = []
    vistos: set[str] = set()
    for item in list(base) + list(extra):
        val = str(item).strip()
        if not val:
            continue
        clave = normalizar_texto(val)
        if clave not in vistos:
            vistos.add(clave)
            resultado.append(val)
    return resultado


def _fusionar_patrones_erp(
    erp_base: Dict[str, Any],
    patrones_extra: Dict[str, Any],
) -> Dict[str, Any]:
    """Fusiona `cfg_mapeos.json["erp"]` con `bancos.patrones_erp_extra` de `negocio*.json`."""
    combinado = copy.deepcopy(erp_base)
    if not isinstance(patrones_extra, dict):
        return combinado

    for concepto, regla_extra in patrones_extra.items():
        if not isinstance(regla_extra, dict):
            continue
        destino = combinado.setdefault(concepto, {})
        for campo in ("comprobantes", "patrones", "clases"):
            vals_extra = regla_extra.get(campo)
            if isinstance(vals_extra, list) and vals_extra:
                vals_base = destino.get(campo, [])
                if not isinstance(vals_base, list):
                    vals_base = []
                destino[campo] = _combinar_lista_sin_duplicados(vals_base, vals_extra)

    return combinado


def _fusionar_mapeos_banco(
    bancos_base: Dict[str, Any],
    mapeos_extra: Dict[str, Any],
) -> Dict[str, Any]:
    """Fusiona `cfg_mapeos.json["bancos"]` con `bancos.mapeos_banco_extra` de `negocio*.json`."""
    combinado = copy.deepcopy(bancos_base)
    if not isinstance(mapeos_extra, dict):
        return combinado

    for banco_slug, reglas_banco in mapeos_extra.items():
        if not isinstance(reglas_banco, dict):
            continue
        key = normalizar_texto(banco_slug).lower()
        if not key:
            continue
        base_banco = combinado.get(key, {})
        combinado[key] = _fusionar_patrones_erp(base_banco, reglas_banco)

    return combinado


def cargar_config_mapeos() -> Dict[str, Any]:
    """
    Carga la configuración declarativa de mapeos y aplica dinámicamente
    `bancos.patrones_erp_extra` y `bancos.mapeos_banco_extra` desde
    `config_negocio.get_bancos_overrides()`.
    """
    datos = _cargar_base_mapeos()
    erp_base = datos.get("erp", {})
    bancos_base = datos.get("bancos", {})
    try:
        overrides = config_negocio.get_bancos_overrides()
        patrones_extra = overrides.get("patrones_erp_extra", {})
        mapeos_banco_extra = overrides.get("mapeos_banco_extra", {})
    except Exception:
        patrones_extra = {}
        mapeos_banco_extra = {}

    datos["erp"] = _fusionar_patrones_erp(erp_base, patrones_extra)
    datos["bancos"] = _fusionar_mapeos_banco(bancos_base, mapeos_banco_extra)
    return datos


# Alias conveniente para verificación y compatibilidad de API del paquete
cargar_mapeos = cargar_config_mapeos


def normalizar_texto(texto: Any) -> str:
    """Normaliza texto a mayúsculas y quita acentos básicos."""
    if not texto:
        return ""
    s = str(texto).upper()
    repls = (("Á", "A"), ("É", "E"), ("Í", "I"), ("Ó", "O"), ("Ú", "U"))
    for a, b in repls:
        s = s.replace(a, b)
    return s.strip()


def resolver_concepto_estandar_erp(comprobante: str, descripcion: str, clase: str) -> str:
    """
    Determina el `concepto_estandar` canónico para una fila del mayor ERP según
    `cfg_mapeos.json["erp"]` fusionado con `bancos.patrones_erp_extra`.
    """
    if clase == "FISCAL_BANCARIO":
        return "FISCAL_Y_COMISIONES"

    cfg = cargar_config_mapeos().get("erp", {})
    comp_norm = normalizar_texto(comprobante)
    desc_norm = normalizar_texto(descripcion)

    for concepto, reglas in cfg.items():
        if concepto == "FISCAL_Y_COMISIONES":
            continue
        # Comprobantes directos
        comps = [normalizar_texto(c) for c in reglas.get("comprobantes", [])]
        if comp_norm and comp_norm in comps:
            return concepto
        # Patrones en la descripción
        for pat in reglas.get("patrones", []):
            if normalizar_texto(pat) in desc_norm:
                return concepto

    reglas_fisc = cfg.get("FISCAL_Y_COMISIONES", {})
    comps_fisc = [normalizar_texto(c) for c in reglas_fisc.get("comprobantes", [])]
    if comp_norm and comp_norm in comps_fisc:
        return "FISCAL_Y_COMISIONES"

    return "OTROS_OPERATIVOS"


def resolver_concepto_estandar_banco(
    banco: str,
    comprobante: str,
    descripcion: str,
    clase: str,
    categoria: str = ""
) -> str:
    """
    Determina el `concepto_estandar` canónico para una fila de extracto bancario según `cfg_mapeos.json`.
    """
    if clase == "FISCAL_BANCARIO":
        return "FISCAL_Y_COMISIONES"

    banco_key = normalizar_texto(banco).lower()
    cfg_bancos = cargar_config_mapeos().get("bancos", {})
    cfg = cfg_bancos.get(banco_key, {})

    comp_norm = normalizar_texto(comprobante)
    desc_norm = normalizar_texto(descripcion)

    for concepto, reglas in cfg.items():
        if concepto == "FISCAL_Y_COMISIONES":
            continue
        # Comprobantes directos
        comps = [normalizar_texto(c) for c in reglas.get("comprobantes", [])]
        if comp_norm and comp_norm in comps:
            return concepto
        # Patrones en descripción
        for pat in reglas.get("patrones", []):
            if normalizar_texto(pat) in desc_norm:
                return concepto

    return "OTROS_OPERATIVOS"
