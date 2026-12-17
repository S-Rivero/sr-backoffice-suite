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
import unicodedata
from pathlib import Path
from typing import Any, Dict, List, Optional

from sr_backoffice.core.paths import DIR_CONFIG

ENV_NEGOCIO_FILE = "SR_NEGOCIO_FILE"

_CACHE_NEGOCIO: Optional[Dict[str, Any]] = None

_EXTENSIONES_BANCO_DEFAULT = [".xlsx", ".xls", ".csv"]


def _normalizar_clave_banco(texto: Any) -> str:
    """Normaliza un slug o nombre de banco a minúsculas sin tildes."""
    raw = str(texto or "").strip()
    if not raw:
        return ""
    nfkd = unicodedata.normalize("NFKD", raw)
    return "".join(c for c in nfkd if not unicodedata.combining(c)).lower().strip()


def _normalizar_extensiones_banco(exts: Any) -> List[str]:
    if not isinstance(exts, (list, tuple)) or not exts:
        return list(_EXTENSIONES_BANCO_DEFAULT)
    limpias: List[str] = []
    for e in exts:
        s = str(e or "").strip().lower()
        if not s:
            continue
        if not s.startswith("."):
            s = f".{s}"
        if s not in limpias:
            limpias.append(s)
    return limpias or list(_EXTENSIONES_BANCO_DEFAULT)


def _normalizar_entidad_banco(
    item: Any,
    perfiles_extracto: Optional[Dict[str, Any]] = None,
) -> Optional[Dict[str, Any]]:
    """Normaliza una entrada de `bancos.entidades` (dict o slug str) con defaults seguros."""
    perfiles = perfiles_extracto if isinstance(perfiles_extracto, dict) else {}
    perfiles_norm = {_normalizar_clave_banco(k): v for k, v in perfiles.items()}

    if isinstance(item, str):
        slug = _normalizar_clave_banco(item)
        if not slug:
            return None
        data: Dict[str, Any] = {"slug": slug}
    elif isinstance(item, dict):
        slug = _normalizar_clave_banco(item.get("slug") or item.get("id") or item.get("nombre"))
        if not slug:
            return None
        data = copy.deepcopy(item)
    else:
        return None

    perfil = perfiles_norm.get(slug) if isinstance(perfiles_norm.get(slug), dict) else {}
    nombre_default = slug.replace("_", " ").replace("-", " ").title()
    adaptador_default = "perfil" if slug in perfiles_norm else slug
    prefijo_default = (slug[:3] or "BAN").upper()

    return {
        **data,
        "slug": slug,
        "nombre": str(data.get("nombre") or perfil.get("nombre") or nombre_default).strip(),
        "habilitada": bool(data.get("habilitada", True)),
        "adaptador": _normalizar_clave_banco(data.get("adaptador") or adaptador_default) or adaptador_default,
        "prefijo_id": str(data.get("prefijo_id") or perfil.get("prefijo_id") or prefijo_default).strip().upper(),
        "extensiones_extracto": _normalizar_extensiones_banco(
            data.get("extensiones_extracto") or perfil.get("extensiones_extracto")
        ),
        "auditoria_pdf": bool(data.get("auditoria_pdf", perfil.get("auditoria_pdf", False))),
    }


def _reconciliar_bancos_override(datos: Dict[str, Any], override: Dict[str, Any]) -> None:
    """
    Mantiene retrocompatibilidad 100% entre overrides que solo declaran
    `bancos.entidades_habilitadas` (formato legacy) y overrides que declaran
    `bancos.entidades` (formato estructurado).
    """
    bancos_ov = override.get("bancos")
    if not isinstance(bancos_ov, dict):
        return
    bancos = datos.setdefault("bancos", {})
    if not isinstance(bancos, dict):
        return

    tiene_entidades_ov = "entidades" in bancos_ov
    tiene_hab_ov = "entidades_habilitadas" in bancos_ov
    perfiles = bancos.get("perfiles_extracto", {})

    if tiene_hab_ov and not tiene_entidades_ov:
        raw_hab = bancos_ov.get("entidades_habilitadas", [])
        slugs_hab = [
            _normalizar_clave_banco(s)
            for s in (raw_hab if isinstance(raw_hab, list) else [])
            if _normalizar_clave_banco(s)
        ]
        set_hab = set(slugs_hab)
        base_por_slug: Dict[str, Dict[str, Any]] = {}
        for item in bancos.get("entidades", []):
            norm = _normalizar_entidad_banco(item, perfiles_extracto=perfiles)
            if norm:
                base_por_slug[norm["slug"]] = norm

        reconciliadas: List[Dict[str, Any]] = []
        agregados: set[str] = set()
        for slug in slugs_hab:
            if slug in agregados:
                continue
            ent = copy.deepcopy(base_por_slug[slug]) if slug in base_por_slug else _normalizar_entidad_banco(slug, perfiles_extracto=perfiles)
            if ent:
                ent["habilitada"] = True
                reconciliadas.append(ent)
                agregados.add(slug)
        for slug, ent in base_por_slug.items():
            if slug not in set_hab:
                deshab = copy.deepcopy(ent)
                deshab["habilitada"] = False
                reconciliadas.append(deshab)
        bancos["entidades"] = reconciliadas
    elif tiene_entidades_ov and not tiene_hab_ov:
        ents = bancos.get("entidades", [])
        bancos["entidades_habilitadas"] = [
            norm["slug"]
            for item in (ents if isinstance(ents, list) else [])
            if (norm := _normalizar_entidad_banco(item, perfiles_extracto=perfiles)) and norm["habilitada"]
        ]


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
        override_data = _leer_json(ruta_override)
        datos = _deep_merge(datos, override_data)
        _reconciliar_bancos_override(datos, override_data)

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


def get_bancos_perfiles_extracto(
    config_dir: Optional[Path] = None,
    negocio_file: Optional[Path] = None,
) -> Dict[str, Dict[str, Any]]:
    """Retorna el mapa `{slug: perfil_dict}` desde `bancos.perfiles_extracto`."""
    bancos = get_bancos_config(config_dir=config_dir, negocio_file=negocio_file)
    raw = bancos.get("perfiles_extracto", {})
    if not isinstance(raw, dict):
        return {}
    resultado: Dict[str, Dict[str, Any]] = {}
    for k, v in raw.items():
        if str(k).startswith("_") or not isinstance(v, dict):
            continue
        slug = _normalizar_clave_banco(k)
        if slug:
            resultado[slug] = copy.deepcopy(v)
    return resultado


def get_bancos_entidades(
    solo_habilitadas: bool = True,
    config_dir: Optional[Path] = None,
    negocio_file: Optional[Path] = None,
) -> List[Dict[str, Any]]:
    """
    Retorna la lista normalizada de entidades bancarias configuradas.

    Retrocompatibilidad:
    - Si existe `bancos.entidades`, normaliza cada ítem con defaults seguros.
    - Si `bancos.entidades` no existe o está vacía, sintetiza las entidades a
      partir de `bancos.entidades_habilitadas`.
    """
    bancos = get_bancos_config(config_dir=config_dir, negocio_file=negocio_file)
    perfiles = bancos.get("perfiles_extracto", {})
    raw_entidades = bancos.get("entidades")

    entidades: List[Dict[str, Any]] = []
    vistos: set[str] = set()

    if isinstance(raw_entidades, list) and raw_entidades:
        fuente = raw_entidades
    else:
        raw_hab = bancos.get("entidades_habilitadas", [])
        fuente = raw_hab if isinstance(raw_hab, list) else []

    for item in fuente:
        norm = _normalizar_entidad_banco(item, perfiles_extracto=perfiles)
        if not norm or norm["slug"] in vistos:
            continue
        vistos.add(norm["slug"])
        entidades.append(norm)

    if solo_habilitadas:
        entidades = [e for e in entidades if bool(e.get("habilitada", True))]
    return entidades


def get_banco_entidad(
    slug_o_nombre: str,
    config_dir: Optional[Path] = None,
    negocio_file: Optional[Path] = None,
) -> Optional[Dict[str, Any]]:
    """Busca una entidad bancaria por `slug` o `nombre` (insensible a mayúsculas y tildes)."""
    objetivo = _normalizar_clave_banco(slug_o_nombre)
    if not objetivo:
        return None
    for ent in get_bancos_entidades(
        solo_habilitadas=False,
        config_dir=config_dir,
        negocio_file=negocio_file,
    ):
        if ent["slug"] == objetivo or _normalizar_clave_banco(ent.get("nombre")) == objetivo:
            return ent
    return None


def get_reglas_excepcionales(
    config_dir: Optional[Path] = None,
    negocio_file: Optional[Path] = None,
) -> Dict[str, Any]:
    """Retorna la sección `reglas_excepcionales` (reclasificaciones y mapeos puntuales)."""
    cfg = cargar_negocio(config_dir=config_dir, negocio_file=negocio_file)
    return dict(cfg.get("reglas_excepcionales", {}))
