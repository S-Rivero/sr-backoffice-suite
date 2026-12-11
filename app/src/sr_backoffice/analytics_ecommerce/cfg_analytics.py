"""
analytics_ecommerce/cfg_analytics.py
------------------------------------
Helpers declarativos para desacoplar los sub-pipelines de Ingresos y
Contribución Marginal de `analytics_ecommerce` sobre `core/config_negocio.py`.

Todas las consultas leen en caliente desde `core.config_negocio` para reflejar
inmediatamente cambios de `SR_NEGOCIO_FILE` o `recargar_negocio()`.
"""

from __future__ import annotations

import re
from datetime import date
from typing import Any, Dict, List, Optional, Tuple

from sr_backoffice.core.config_negocio import (
    get_erp_config,
    get_logistica_mp,
    get_proveedores,
    get_reglas_excepcionales,
    get_tiendas,
)

# Fallbacks de vendedores por plataforma cuando un override local no los declara
_FALLBACK_VENDEDORES_PLATAFORMA: Dict[str, Dict[str, Any]] = {
    "mercadolibre": {"vendedores": [7000], "vendedor_min": None},
    "tiendanube": {"vendedores": [7001], "vendedor_min": None},
    "woocommerce": {"vendedores": [7003], "vendedor_min": 9000},
    "custom_pdf": {"vendedores": [1009], "vendedor_min": None},
}

FECHA_CORTE_RESIDUAL = date(2026, 7, 1)


def get_erp_nombre() -> str:
    """Retorna el nombre visible del ERP configurado (default 'ERP')."""
    cfg = get_erp_config()
    return str(cfg.get("nombre") or "ERP").strip()


def get_erp_prefijos() -> List[str]:
    """Retorna la lista normalizada de prefijos de archivo del ERP."""
    cfg = get_erp_config()
    prefijos = [str(p).strip().lower() for p in cfg.get("prefijos_archivo", []) if str(p).strip()]
    if "erp" not in prefijos:
        prefijos.append("erp")
    return prefijos


def get_tiendas_analytics(solo_habilitadas: bool = True) -> List[Dict[str, Any]]:
    """Retorna las tiendas configuradas ordenadas por `(orden, codigo)`."""
    return get_tiendas(solo_habilitadas=solo_habilitadas)


def get_codigos_tiendas(solo_habilitadas: bool = True) -> List[str]:
    """Retorna los códigos de tienda en mayúsculas respetando el orden configurado."""
    return [str(t["codigo"]).strip().upper() for t in get_tiendas_analytics(solo_habilitadas) if t.get("codigo")]


def get_orden_tiendas_lower(solo_habilitadas: bool = True) -> List[str]:
    """Retorna los códigos de tienda en minúsculas respetando el orden configurado."""
    return [c.lower() for c in get_codigos_tiendas(solo_habilitadas)]


def obtener_nombre_tienda(tienda_key: str) -> str:
    """Devuelve el nombre legible de una tienda a partir de su código o nombre."""
    clave_raw = str(tienda_key or "").strip()
    if not clave_raw:
        return ""
    clave_low = clave_raw.lower()
    for t in get_tiendas_analytics(solo_habilitadas=False):
        cod = str(t.get("codigo", "")).strip()
        nom = str(t.get("nombre", cod)).strip()
        if clave_low == cod.lower() or clave_low == nom.lower() or clave_low == nom.lower().replace(" ", ""):
            return nom
    return clave_raw.upper()


def normalizar_codigo_tienda(valor: str) -> str:
    """Resuelve un código o nombre de tienda a su código canónico en mayúsculas."""
    clave_raw = str(valor or "").strip()
    if not clave_raw:
        return ""
    clave_low = clave_raw.lower()
    clave_compact = clave_low.replace(" ", "")
    for t in get_tiendas_analytics(solo_habilitadas=False):
        cod = str(t.get("codigo", "")).strip().upper()
        nom = str(t.get("nombre", "")).strip().lower()
        plat = str(t.get("plataforma", "")).strip().lower()
        if clave_low == cod.lower() or clave_low == nom or clave_compact == nom.replace(" ", ""):
            return cod
        if plat and clave_compact == plat:
            return cod
    return clave_raw.upper()


def get_tienda_por_plataforma(plataforma: str, solo_habilitadas: bool = True) -> Optional[Dict[str, Any]]:
    """Retorna la primera tienda cuya `plataforma` coincida (case-insensitive)."""
    objetivo = str(plataforma or "").strip().lower()
    for t in get_tiendas_analytics(solo_habilitadas=solo_habilitadas):
        if str(t.get("plataforma", "")).strip().lower() == objetivo:
            return t
    return None


def get_codigo_por_plataforma(plataforma: str, default: Optional[str] = None) -> Optional[str]:
    """Retorna el código en mayúsculas de la tienda asociada a `plataforma`."""
    t = get_tienda_por_plataforma(plataforma, solo_habilitadas=True)
    if t and t.get("codigo"):
        return str(t["codigo"]).strip().upper()
    return default


def get_tienda_custom_pdf() -> Optional[Dict[str, Any]]:
    """Retorna la tienda configurada con `plataforma == 'custom_pdf'`, o None."""
    return get_tienda_por_plataforma("custom_pdf", solo_habilitadas=True)


def get_tienda_default_web() -> str:
    """Código de tienda web principal no-marketplace (woocommerce -> tiendanube -> primera)."""
    cod_woo = get_codigo_por_plataforma("woocommerce")
    if cod_woo:
        return cod_woo
    cod_tn = get_codigo_por_plataforma("tiendanube")
    if cod_tn:
        return cod_tn
    cods = get_codigos_tiendas()
    return cods[0] if cods else "WEB"


def get_tiendas_envio_compartido() -> List[str]:
    """
    Retorna la lista ordenada de códigos de tiendas que comparten fletes logísticos
    no-marketplace (típicamente `[woocommerce, tiendanube]`).
    """
    cods: List[str] = []
    cod_woo = get_codigo_por_plataforma("woocommerce")
    cod_tn = get_codigo_por_plataforma("tiendanube")
    if cod_woo:
        cods.append(cod_woo)
    if cod_tn and cod_tn not in cods:
        cods.append(cod_tn)
    return cods


def get_clave_grupo_envio_compartido() -> str:
    """
    Clave de grupo de gastos compartidos de logística (ej. 'WC+TN' en público,
    'DS+TN' cuando la tienda woocommerce tiene código 'DS').
    """
    cods = get_tiendas_envio_compartido()
    if len(cods) >= 2:
        return "+".join(cods[:2])
    if len(cods) == 1:
        return cods[0]
    return "LOGISTICA_COMPARTIDA"


def _vendedores_de_tienda(tienda: Dict[str, Any]) -> Tuple[List[int], Optional[int]]:
    """Extrae `(vendedores, vendedor_min)` de una tienda con fallback automático por plataforma."""
    analytics = tienda.get("analytics") or {}
    plat = str(tienda.get("plataforma", "")).strip().lower()
    fb = _FALLBACK_VENDEDORES_PLATAFORMA.get(plat, {"vendedores": [], "vendedor_min": None})

    raw_vends = analytics.get("vendedores")
    if raw_vends is None:
        vendedores = list(fb["vendedores"])
    else:
        vendedores = []
        for v in raw_vends:
            try:
                vendedores.append(int(v))
            except (TypeError, ValueError):
                pass

    if "vendedor_min" in analytics:
        raw_min = analytics.get("vendedor_min")
        v_min = int(raw_min) if raw_min is not None else None
    elif raw_vends is None:
        v_min = fb["vendedor_min"]
    else:
        v_min = None

    return vendedores, v_min


def get_mapa_vendedores_codigo() -> Dict[int, str]:
    """Retorna `{codigo_vendedor: CODIGO_TIENDA}` a partir de las tiendas habilitadas."""
    mapa: Dict[int, str] = {}
    for t in get_tiendas_analytics(solo_habilitadas=True):
        cod = str(t.get("codigo", "")).strip().upper()
        if not cod:
            continue
        vends, _ = _vendedores_de_tienda(t)
        for v in vends:
            mapa[v] = cod
    return mapa


def get_mapa_vendedores_nombre() -> Dict[int, str]:
    """Retorna `{codigo_vendedor: Nombre Tienda}` a partir de las tiendas habilitadas."""
    mapa: Dict[int, str] = {}
    for t in get_tiendas_analytics(solo_habilitadas=True):
        cod = str(t.get("codigo", "")).strip().upper()
        nom = str(t.get("nombre", cod)).strip()
        if not cod:
            continue
        vends, _ = _vendedores_de_tienda(t)
        for v in vends:
            mapa[v] = nom
    return mapa


def get_reglas_vendedor_min() -> List[Tuple[int, str]]:
    """Retorna lista ordenada descendente de `(vendedor_min, CODIGO_TIENDA)`."""
    reglas: List[Tuple[int, str]] = []
    for t in get_tiendas_analytics(solo_habilitadas=True):
        cod = str(t.get("codigo", "")).strip().upper()
        if not cod:
            continue
        _, v_min = _vendedores_de_tienda(t)
        if v_min is not None:
            reglas.append((v_min, cod))
    reglas.sort(key=lambda x: x[0], reverse=True)
    return reglas


def get_vendedor_principal_tienda(codigo_tienda: str) -> int:
    """Devuelve el primer código de vendedor configurado (o fallback) para la tienda."""
    cod_obj = normalizar_codigo_tienda(codigo_tienda)
    for t in get_tiendas_analytics(solo_habilitadas=False):
        if str(t.get("codigo", "")).strip().upper() == cod_obj:
            vends, _ = _vendedores_de_tienda(t)
            if vends:
                return vends[0]
    return 0


def clasificar_vendedor_tienda(
    vend_num: Optional[int],
    fecha_dt: date,
    nombre_archivo: str = "",
) -> Tuple[str, str]:
    """
    Clasifica un registro por vendedor, archivo o fecha residual usando la
    configuración declarativa de tiendas. Retorna `(CODIGO_TIENDA, regla_str)`.
    """
    t_ext = get_tienda_custom_pdf()
    if t_ext is not None:
        cod_ext = str(t_ext.get("codigo", "")).strip().upper()
        vends_ext, _ = _vendedores_de_tienda(t_ext)
        if (vend_num is not None and vend_num in vends_ext) or (
            cod_ext and f"-{cod_ext}" in str(nombre_archivo or "").upper()
        ):
            v_lbl = vend_num if vend_num is not None else (vends_ext[0] if vends_ext else cod_ext)
            return cod_ext, f"VEND_{v_lbl}_{cod_ext}"

    mapa_v = get_mapa_vendedores_codigo()
    if vend_num is not None and vend_num in mapa_v:
        return mapa_v[vend_num], f"VEND_{vend_num}"

    if vend_num is not None:
        for v_min, cod_min in get_reglas_vendedor_min():
            if vend_num >= v_min:
                return cod_min, f"VEND_GE_{v_min} ({vend_num})"

    # Criterio residual por fecha de corte
    vend_tag = f"V={vend_num}" if vend_num is not None else "V=None"
    cod_pre = get_tienda_default_web()
    cod_post = get_codigo_por_plataforma("mercadolibre") or cod_pre
    if fecha_dt < FECHA_CORTE_RESIDUAL:
        return cod_pre, f"FECHA_PRE_07_2026_{cod_pre} ({vend_tag})"
    return cod_post, f"FECHA_POST_07_2026_{cod_post} ({vend_tag})"


def clasificar_factura_a_desde_texto(txt: str) -> Tuple[str, str]:
    """
    Determina `(CODIGO_TIENDA, or_str)` para un PDF de Factura A de tiendas
    usando los códigos de tiendas y vendedores configurados.
    """
    cod_ml = get_codigo_por_plataforma("mercadolibre") or "ML"
    cod_tn = get_codigo_por_plataforma("tiendanube") or "TN"
    cod_woo = get_codigo_por_plataforma("woocommerce") or cod_tn

    t_ml = get_tienda_por_plataforma("mercadolibre")
    ml_prefijo = "200"
    if t_ml:
        raw_pref = ((t_ml.get("mp") or {}).get("clasificar") or {}).get("id_prefijo")
        if raw_pref:
            ml_prefijo = str(raw_pref)

    m_or = re.search(r"OR:\s*(\d+)", txt)
    or_str = m_or.group(1) if m_or else ""

    tienda = cod_tn
    if or_str:
        if len(or_str) >= 10 or (ml_prefijo and or_str.startswith(ml_prefijo)):
            tienda = cod_ml
        else:
            try:
                if int(or_str) >= 5555:
                    tienda = cod_woo
                else:
                    tienda = cod_tn
            except ValueError:
                tienda = cod_tn
    elif "REMML" in txt:
        tienda = cod_ml
    else:
        for vend_cod, t_cod in get_mapa_vendedores_codigo().items():
            if f"V:{vend_cod}" in txt:
                tienda = t_cod
                break

    return tienda, or_str


def get_splits_gastos_proveedor(proveedor_id: str = "linkedstore") -> List[Dict[str, Any]]:
    """
    Lee `tiendas[].analytics.split_gastos` para un proveedor dado (ej. 'linkedstore').
    Retorna lista de dicts `{"codigo", "nombre", "plataforma", "pct"}` ordenada por
    orden de tienda.
    """
    objetivo = str(proveedor_id or "").strip().lower()
    splits: List[Dict[str, Any]] = []
    for t in get_tiendas_analytics(solo_habilitadas=True):
        cod = str(t.get("codigo", "")).strip().upper()
        if not cod:
            continue
        analytics = t.get("analytics") or {}
        raw_split = analytics.get("split_gastos")
        if not raw_split:
            continue
        entradas = raw_split if isinstance(raw_split, list) else [raw_split]
        for ent in entradas:
            if not isinstance(ent, dict):
                continue
            prov = str(ent.get("proveedor", "")).strip().lower()
            if prov == objetivo:
                try:
                    pct = float(ent.get("pct", 0.0))
                except (TypeError, ValueError):
                    pct = 0.0
                if pct > 0:
                    splits.append(
                        {
                            "codigo": cod,
                            "nombre": str(t.get("nombre", cod)).strip(),
                            "plataforma": str(t.get("plataforma", "")).strip().lower(),
                            "pct": pct,
                        }
                    )
    return splits


def get_tokens_logistica_compartida() -> List[str]:
    """
    Construye dinámicamente los tokens de plataforma/concepto asociados al grupo
    de logística compartida a partir de `get_logistica_mp()` y `get_proveedores()`.
    """
    tokens: List[str] = []

    def _add(tok: str) -> None:
        t_clean = re.sub(r"[\s_]+", "", str(tok or "").upper())
        if t_clean and t_clean not in tokens:
            tokens.append(t_clean)

    for item in get_logistica_mp():
        cod = str(item.get("codigo", "")).strip()
        if cod:
            _add(cod)
            if cod.upper() == "ANDREANI":
                _add("CORREOANDR")

    for prov in get_proveedores(solo_habilitados=True):
        pid = str(prov.get("id", "")).strip().lower()
        if pid == "andreani":
            _add("ANDREANI")
            _add("CORREOANDR")
            _add(prov.get("nombre", ""))

    if not tokens:
        tokens = ["ANDREANI", "CORREOANDR"]
    return tokens


def get_tokens_plataforma_gastos() -> Dict[str, List[str]]:
    """
    Retorna los tokens de reconocimiento en mayores contables para marketplace (ML),
    plataforma e-commerce (TN) y logística compartida.
    """
    cod_ml = get_codigo_por_plataforma("mercadolibre") or "ML"
    cod_tn = get_codigo_por_plataforma("tiendanube") or "TN"

    tokens_ml = ["MERCALIBRE", "MELILOG", "MELI", "MERCADOLIBRE", "MARCHESI"]
    tokens_tn = ["TIENDANUBE", "LINKEDSTORE", "LINKED", "DLOCAL"]

    for prov in get_proveedores(solo_habilitados=True):
        pid = str(prov.get("id", "")).strip().lower()
        nom = re.sub(r"[\s_]+", "", str(prov.get("nombre", "")).upper())
        if pid == "mercadolibre" and nom and nom not in tokens_ml:
            tokens_ml.append(nom)
        elif pid in ("linkedstore", "dlocal") and nom and nom not in tokens_tn:
            tokens_tn.append(nom)

    return {
        "cod_ml": cod_ml,
        "cod_tn": cod_tn,
        "clave_compartido": get_clave_grupo_envio_compartido(),
        "tokens_ml": tokens_ml,
        "tokens_tn": tokens_tn,
        "tokens_logistica": get_tokens_logistica_compartida(),
    }


def get_orden_grupos_gastos(grupos_presentes: List[str]) -> List[str]:
    """Ordena los grupos de gastos de forma consistente (tiendas configuradas -> compartido -> resto)."""
    clave_comp = get_clave_grupo_envio_compartido()
    base = get_codigos_tiendas(solo_habilitadas=True) + [clave_comp]
    orden = [g for g in base if g in grupos_presentes]
    for g in grupos_presentes:
        if g not in orden:
            orden.append(g)
    return orden


def get_reclasificaciones_comprobantes() -> List[Dict[str, Any]]:
    """Retorna la lista declarativa de reclasificaciones excepcionales de comprobantes."""
    reglas = get_reglas_excepcionales()
    raw = reglas.get("reclasificaciones_comprobantes", [])
    return [dict(r) for r in raw if isinstance(r, dict)]


def get_mapeo_exacto_facturas_a() -> Dict[str, Tuple[str, str]]:
    """
    Retorna `{descripcion_exacta: (codigo_producto, descripcion_canonica)}` desde
    `reglas_excepcionales.mapeo_exacto_facturas_a`.
    """
    reglas = get_reglas_excepcionales()
    raw = reglas.get("mapeo_exacto_facturas_a", {})
    if not isinstance(raw, dict):
        return {}
    resultado: Dict[str, Tuple[str, str]] = {}
    for k, v in raw.items():
        clave = str(k).strip()
        if not clave:
            continue
        if isinstance(v, (list, tuple)) and len(v) >= 2:
            resultado[clave] = (str(v[0]).strip(), str(v[1]).strip())
        elif isinstance(v, dict):
            cod = str(v.get("codigo", clave)).strip()
            desc = str(v.get("descripcion", clave)).strip()
            resultado[clave] = (cod, desc)
        elif isinstance(v, str) and v.strip():
            resultado[clave] = (v.strip(), clave)
    return resultado
