"""
SR BackOffice Suite — Configuración Declarativa de Negocio (core/config_negocio.py)
===================================================================================
Carga la configuración de negocio (ERP, tiendas, logística, proveedores, bancos y
reglas excepcionales) mediante deep-merge recursivo:

    1. `app/config/negocio.json` (defaults genéricos versionables en Git)
    2. `app/config/negocio.local.json` (overrides privados ignorados por Git)
       — o el archivo indicado por la variable de entorno `SR_NEGOCIO_FILE`.

Permite parametrizar los módulos de negocio sin hardcodear marcas, nombres de ERP,
cuentas contables, CUITs ni excepciones en el código público.
"""

from __future__ import annotations

import copy
import json
import os
from pathlib import Path
from typing import Any, Dict, List, Optional

from sr_backoffice.core.paths import DIR_CONFIG

ENV_NEGOCIO_FILE = "SR_NEGOCIO_FILE"

_CACHE_NEGOCIO: Optional[Dict[str, Any]] = None


def _deep_merge(base: Dict[str, Any], override: Dict[str, Any]) -> Dict[str, Any]:
    """Combina recursivamente dos diccionarios sin mutar los originales."""
    resultado = copy.deepcopy(base)
    for clave, valor in override.items():
        if clave.startswith("_"):
            continue
        if (
            clave in resultado
            and isinstance(resultado[clave], dict)
            and isinstance(valor, dict)
        ):
            resultado[clave] = _deep_merge(resultado[clave], valor)
        else:
            resultado[clave] = copy.deepcopy(valor)
    return resultado


def _leer_json(ruta: Path) -> Dict[str, Any]:
    raw = json.loads(ruta.read_text(encoding="utf-8"))
    if not isinstance(raw, dict):
        raise ValueError(f"[ERROR CONFIG NEGOCIO] Se esperaba un objeto JSON en {ruta}")
    return raw


def cargar_negocio(
    config_dir: Optional[Path] = None,
    negocio_file: Optional[Path] = None,
    forzar: bool = False,
) -> Dict[str, Any]:
    """
    Carga la configuración efectiva de negocio con caché en memoria.

    Precedencia:
    - Si `negocio_file` o `os.environ['SR_NEGOCIO_FILE']` están definidos,
      se aplica deep-merge de `negocio.json` <- ese archivo (si `negocio.json` existe).
    - Caso contrario, se aplica deep-merge de `negocio.json` <- `negocio.local.json`
      (si `negocio.local.json` existe).
    """
    global _CACHE_NEGOCIO

    env_override = os.environ.get(ENV_NEGOCIO_FILE, "").strip()
    usar_cache = config_dir is None and negocio_file is None and not env_override
    if usar_cache and not forzar and _CACHE_NEGOCIO is not None:
        return copy.deepcopy(_CACHE_NEGOCIO)

    base_dir = Path(config_dir) if config_dir is not None else DIR_CONFIG
    archivo_base = base_dir / "negocio.json"
    datos: Dict[str, Any] = _leer_json(archivo_base) if archivo_base.exists() else {}

    ruta_override: Optional[Path] = None
    if negocio_file is not None:
        ruta_override = Path(negocio_file)
    elif env_override and config_dir is None:
        ruta_override = Path(env_override)
    else:
        candidato_local = base_dir / "negocio.local.json"
        if candidato_local.exists():
            ruta_override = candidato_local

    if ruta_override is not None:
        if not ruta_override.exists():
            raise FileNotFoundError(
                f"[ERROR CONFIG NEGOCIO] No se encontró el archivo de override: {ruta_override}"
            )
        datos = _deep_merge(datos, _leer_json(ruta_override))

    if not datos:
        raise FileNotFoundError(
            f"[ERROR CONFIG NEGOCIO] No se encontró configuración de negocio en {base_dir}"
        )

    if usar_cache:
        _CACHE_NEGOCIO = copy.deepcopy(datos)
    return datos


def recargar_negocio() -> Dict[str, Any]:
    """Limpia la caché en memoria y vuelve a cargar la configuración de negocio."""
    global _CACHE_NEGOCIO
    _CACHE_NEGOCIO = None
    return cargar_negocio(forzar=True)


def get_erp_config(
    config_dir: Optional[Path] = None,
    negocio_file: Optional[Path] = None,
) -> Dict[str, Any]:
    """Retorna la sección `erp` (nombre, prefijos, cliente CF y cuentas de billetera)."""
    cfg = cargar_negocio(config_dir=config_dir, negocio_file=negocio_file)
    return dict(cfg.get("erp", {}))


def get_tiendas(
    solo_habilitadas: bool = True,
    config_dir: Optional[Path] = None,
    negocio_file: Optional[Path] = None,
) -> List[Dict[str, Any]]:
    """Retorna la lista de tiendas ordenada por `(orden, codigo)`."""
    cfg = cargar_negocio(config_dir=config_dir, negocio_file=negocio_file)
    tiendas = list(cfg.get("tiendas", []))
    if solo_habilitadas:
        tiendas = [t for t in tiendas if bool(t.get("habilitada", True))]
    tiendas.sort(key=lambda t: (int(t.get("orden", 999)), str(t.get("codigo", ""))))
    return tiendas


def get_tienda(
    codigo: str,
    config_dir: Optional[Path] = None,
    negocio_file: Optional[Path] = None,
) -> Optional[Dict[str, Any]]:
    """Busca una tienda por su `codigo` (insensible a mayúsculas/minúsculas)."""
    objetivo = str(codigo or "").strip().upper()
    if not objetivo:
        return None
    for tienda in get_tiendas(
        solo_habilitadas=False,
        config_dir=config_dir,
        negocio_file=negocio_file,
    ):
        if str(tienda.get("codigo", "")).strip().upper() == objetivo:
            return tienda
    return None


def get_logistica_mp(
    config_dir: Optional[Path] = None,
    negocio_file: Optional[Path] = None,
) -> List[Dict[str, Any]]:
    """Retorna la configuración de reglas de logística y otros movimientos MP."""
    cfg = cargar_negocio(config_dir=config_dir, negocio_file=negocio_file)
    return list(cfg.get("logistica_y_otros_mp", []))


def get_proveedores(
    solo_habilitados: bool = True,
    config_dir: Optional[Path] = None,
    negocio_file: Optional[Path] = None,
) -> List[Dict[str, Any]]:
    """Retorna el catálogo de proveedores configurados."""
    cfg = cargar_negocio(config_dir=config_dir, negocio_file=negocio_file)
    proveedores = list(cfg.get("proveedores", []))
    if solo_habilitados:
        proveedores = [p for p in proveedores if bool(p.get("habilitado", True))]
    return proveedores


def get_bancos_config(
    config_dir: Optional[Path] = None,
    negocio_file: Optional[Path] = None,
) -> Dict[str, Any]:
    """Retorna la sección `bancos` (`entidades_habilitadas` y `patrones_erp_extra`)."""
    cfg = cargar_negocio(config_dir=config_dir, negocio_file=negocio_file)
    return dict(cfg.get("bancos", {}))


def get_bancos_overrides(
    config_dir: Optional[Path] = None,
    negocio_file: Optional[Path] = None,
) -> Dict[str, Any]:
    """Alias de `get_bancos_config` para lectura de entidades y overrides bancarios."""
    return get_bancos_config(config_dir=config_dir, negocio_file=negocio_file)


def get_reglas_excepcionales(
    config_dir: Optional[Path] = None,
    negocio_file: Optional[Path] = None,
) -> Dict[str, Any]:
    """Retorna la sección `reglas_excepcionales` (reclasificaciones y mapeos puntuales)."""
    cfg = cargar_negocio(config_dir=config_dir, negocio_file=negocio_file)
    return dict(cfg.get("reglas_excepcionales", {}))
