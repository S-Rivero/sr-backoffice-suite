"""
core/comprobantes.py
Configuración e infraestructura centralizada para mapeo y normalización
de tipos de comprobantes entre Códigos AFIP, ERP, ARCA y formatos canónicos.
"""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

_DIR_ACTUAL = Path(__file__).resolve().parent
PATH_COMPROBANTES_JSON = _DIR_ACTUAL / "comprobantes.json"

_DEFAULT_CODIGOS_AFIP_A_CANONICO: Dict[str, str] = {
    "001": "FACTURA_A",
    "002": "NOTA_DEBITO_A",
    "003": "NOTA_CREDITO_A",
    "004": "RECIBO_A",
    "005": "VENTA_CONTADO_A",
    "006": "FACTURA_B",
    "007": "NOTA_DEBITO_B",
    "008": "NOTA_CREDITO_B",
    "009": "RECIBO_B",
    "011": "FACTURA_C",
    "012": "NOTA_DEBITO_C",
    "013": "NOTA_CREDITO_C",
    "015": "RECIBO_C",
    "017": "FACTURA_A",
    "051": "FACTURA_M",
    "052": "NOTA_DEBITO_M",
    "053": "NOTA_CREDITO_M",
    "063": "LIQUIDACION_A",
    "081": "TIQUE_FACTURA_A",
    "082": "TIQUE_FACTURA_B",
    "090": "NOTA_CREDITO_OTROS",
    "099": "RESUMEN_BANCARIO",
    "201": "FACTURA_A",
    "202": "NOTA_DEBITO_A",
    "203": "NOTA_CREDITO_A",
    "206": "FACTURA_B",
    "207": "NOTA_DEBITO_B",
    "208": "NOTA_CREDITO_B",
    "211": "FACTURA_C",
    "212": "NOTA_DEBITO_C",
    "213": "NOTA_CREDITO_C",
}

_DEFAULT_CANONICO_A_ERP_PROV: Dict[str, str] = {
    "FACTURA_A": "FACPA",
    "NOTA_CREDITO_A": "NCPA",
    "NOTA_DEBITO_A": "NDPA",
    "FACTURA_B": "FACPB",
    "NOTA_CREDITO_B": "NCPB",
    "NOTA_DEBITO_B": "NDPB",
    "FACTURA_C": "FACPM",
    "NOTA_CREDITO_C": "NCPM",
    "FACTURA_M": "FACM",
}

_DEFAULT_CANONICO_A_NOMBRE_ARCHIVO: Dict[str, str] = {
    "FACTURA_A": "Factura_A",
    "NOTA_CREDITO_A": "Nota_de_Credito_A",
    "NOTA_DEBITO_A": "Nota_de_Debito_A",
    "RECIBO_A": "Recibo_A",
    "VENTA_CONTADO_A": "Venta_Contado_A",
    "FACTURA_B": "Factura_B",
    "NOTA_CREDITO_B": "Nota_de_Credito_B",
    "NOTA_DEBITO_B": "Nota_de_Debito_B",
    "RECIBO_B": "Recibo_B",
    "FACTURA_C": "Factura_C",
    "NOTA_CREDITO_C": "Nota_de_Credito_C",
    "NOTA_DEBITO_C": "Nota_de_Debito_C",
    "RECIBO_C": "Recibo_C",
    "FACTURA_M": "Factura_M",
    "NOTA_CREDITO_M": "Nota_de_Credito_M",
    "NOTA_DEBITO_M": "Nota_de_Debito_M",
    "TIQUE_FACTURA_A": "Tique_Factura_A",
    "TIQUE_FACTURA_B": "Tique_Factura_B",
    "RESUMEN_BANCARIO": "Resumen_Bancario",
    "FACTURA_EXTERIOR": "Factura_Exterior",
}

_DEFAULT_ERP_A_CANONICO: Dict[str, str] = {
    "FACPA": "FACTURA_A",
    "1 - FACTURA A": "FACTURA_A",
    "FACTURA A": "FACTURA_A",
    "NCPA": "NOTA_CREDITO_A",
    "N/C P": "NOTA_CREDITO_A",
    "NCEPA": "NOTA_CREDITO_A",
    "3 - NOTA DE CRÉDITO A": "NOTA_CREDITO_A",
    "3 - NOTA DE CREDITO A": "NOTA_CREDITO_A",
    "NOTA DE CRÉDITO A": "NOTA_CREDITO_A",
    "NOTA DE CREDITO A": "NOTA_CREDITO_A",
    "NDPA": "NOTA_DEBITO_A",
    "N/D P": "NOTA_DEBITO_A",
    "NDEPA": "NOTA_DEBITO_A",
    "2 - NOTA DE DÉBITO A": "NOTA_DEBITO_A",
    "2 - NOTA DE DEBITO A": "NOTA_DEBITO_A",
    "NOTA DE DÉBITO A": "NOTA_DEBITO_A",
    "NOTA DE DEBITO A": "NOTA_DEBITO_A",
    "FACPB": "FACTURA_B",
    "6 - FACTURA B": "FACTURA_B",
    "FACTURA B": "FACTURA_B",
    "NCPB": "NOTA_CREDITO_B",
    "8 - NOTA DE CRÉDITO B": "NOTA_CREDITO_B",
    "8 - NOTA DE CREDITO B": "NOTA_CREDITO_B",
    "FACPM": "FACTURA_C",
    "GASPC": "FACTURA_C",
    "11 - FACTURA C": "FACTURA_C",
    "FACTURA C": "FACTURA_C",
    "FACM": "FACTURA_M",
    "51 - FACTURA M": "FACTURA_M",
    "RCTAB": "RESUMEN_BANCARIO",
    "FPE": "FACTURA_EXTERIOR",
    # Mapeos de Ventas ERP
    "FACA": "FACTURA_A",
    "FEB": "FACTURA_B",
    "FEC": "FACTURA_C",
    "FCE": "FACTURA_A",
    "FEAPY": "FACTURA_A",
    "NCAPY": "NOTA_CREDITO_A",
    "NCAPS": "NOTA_CREDITO_A",
    "NCEB": "NOTA_CREDITO_B",
    "NCEC": "NOTA_CREDITO_C",
    "NDBE": "NOTA_DEBITO_B",
    "NDEC": "NOTA_DEBITO_C",
    "NDAE": "NOTA_DEBITO_A",
    "NDEA": "NOTA_DEBITO_A",
}

_DEFAULT_ARCA_A_CANONICO: Dict[str, str] = {
    "1 - FACTURA A": "FACTURA_A",
    "1 - FACTURA": "FACTURA_A",
    "FACTURA A": "FACTURA_A",
    "51 - FACTURA M": "FACTURA_M",
    "FACTURA M": "FACTURA_M",
    "3 - NOTA DE CRÉDITO A": "NOTA_CREDITO_A",
    "3 - NOTA DE CREDITO A": "NOTA_CREDITO_A",
    "NOTA DE CRÉDITO A": "NOTA_CREDITO_A",
    "NOTA DE CREDITO A": "NOTA_CREDITO_A",
    "2 - NOTA DE DÉBITO A": "NOTA_DEBITO_A",
    "2 - NOTA DE DEBITO A": "NOTA_DEBITO_A",
    "NOTA DE DÉBITO A": "NOTA_DEBITO_A",
    "NOTA DE DEBITO A": "NOTA_DEBITO_A",
    "11 - FACTURA C": "FACTURA_C",
    "FACTURA C": "FACTURA_C",
    "6 - FACTURA B": "FACTURA_B",
    "FACTURA B": "FACTURA_B",
    "7 - NOTA DE DÉBITO B": "NOTA_DEBITO_B",
    "7 - NOTA DE DEBITO B": "NOTA_DEBITO_B",
    "8 - NOTA DE CRÉDITO B": "NOTA_CREDITO_B",
    "8 - NOTA DE CREDITO B": "NOTA_CREDITO_B",
    "NOTA DE CRÉDITO B": "NOTA_CREDITO_B",
    "NOTA DE CREDITO B": "NOTA_CREDITO_B",
    "12 - NOTA DE DÉBITO C": "NOTA_DEBITO_C",
    "12 - NOTA DE DEBITO C": "NOTA_DEBITO_C",
    "13 - NOTA DE CRÉDITO C": "NOTA_CREDITO_C",
    "13 - NOTA DE CREDITO C": "NOTA_CREDITO_C",
    "17 - LIQUIDACIÓN DE SERVICIOS PÚBLICOS CLASE A": "FACTURA_A",
    "17 - LIQUIDACION DE SERVICIOS PUBLICOS CLASE A": "FACTURA_A",
    "63 - LIQUIDACIÓN A": "LIQUIDACION_A",
    "63 - LIQUIDACION A": "LIQUIDACION_A",
    "90 - NOTA DE CRÉDITO OTRO COMPROBANTE QUE NO CUMPLE CON LA RG 1415 Y SUS MODIF.": "NOTA_CREDITO_OTROS",
    "90 - NOTA DE CREDITO OTRO COMPROBANTE QUE NO CUMPLE CON LA RG 1415 Y SUS MODIF.": "NOTA_CREDITO_OTROS",
    "99 - OTRO COMPROBANTE QUE NO CUMPLE CON LA RG 1415 Y SUS MODIF.": "RESUMEN_BANCARIO",
    "5 - NOTA DE VENTA AL CONTADO A": "VENTA_CONTADO_A",
    "81 - TIQUE FACTURA A CONTROLADORES FISCALES": "TIQUE_FACTURA_A",
    # MiPyMEs ARCA
    "201 - FACTURA DE CRÉDITO ELECTRÓNICA MIPYMES (FCE) A": "FACTURA_A",
    "201 - FACTURA DE CREDITO ELECTRONICA MIPYMES (FCE) A": "FACTURA_A",
    "202 - NOTA DE DÉBITO ELECTRÓNICA MIPYMES (FCE) A": "NOTA_DEBITO_A",
    "202 - NOTA DE DEBITO ELECTRONICA MIPYMES (FCE) A": "NOTA_DEBITO_A",
    "203 - NOTA DE CRÉDITO ELECTRÓNICA MIPYMES (FCE) A": "NOTA_CREDITO_A",
    "203 - NOTA DE CREDITO ELECTRONICA MIPYMES (FCE) A": "NOTA_CREDITO_A",
    "206 - FACTURA DE CRÉDITO ELECTRÓNICA MIPYMES (FCE) B": "FACTURA_B",
    "206 - FACTURA DE CREDITO ELECTRONICA MIPYMES (FCE) B": "FACTURA_B",
    "207 - NOTA DE DÉBITO ELECTRÓNICA MIPYMES (FCE) B": "NOTA_DEBITO_B",
    "207 - NOTA DE DEBITO ELECTRONICA MIPYMES (FCE) B": "NOTA_DEBITO_B",
    "208 - NOTA DE CRÉDITO ELECTRÓNICA MIPYMES (FCE) B": "NOTA_CREDITO_B",
    "208 - NOTA DE CREDITO ELECTRONICA MIPYMES (FCE) B": "NOTA_CREDITO_B",
}

_DEFAULT_EQUIVALENCIAS_CRUCE: Dict[str, list[str]] = {
    "LIQUIDACION_A": ["FACTURA_A", "RESUMEN_BANCARIO", "LIQUIDACION_A"],
    "VENTA_CONTADO_A": ["FACTURA_A", "VENTA_CONTADO_A"],
    "TIQUE_FACTURA_A": ["FACTURA_A", "TIQUE_FACTURA_A"],
    "TIQUE_FACTURA_B": ["FACTURA_B", "TIQUE_FACTURA_B"],
    "NOTA_CREDITO_OTROS": ["NOTA_CREDITO_A", "NOTA_CREDITO_B", "NOTA_CREDITO_C", "RESUMEN_BANCARIO", "NOTA_CREDITO_OTROS"],
}


def cargar_mapeos() -> Tuple[Dict[str, str], Dict[str, str], Dict[str, str], Dict[str, str], Dict[str, str]]:
    """Carga los mapeos desde core/comprobantes.json con fallback resiliente."""
    if PATH_COMPROBANTES_JSON.exists():
        try:
            with open(PATH_COMPROBANTES_JSON, "r", encoding="utf-8") as f:
                data = json.load(f)
            afip_map = data.get("CODIGOS_AFIP_A_CANONICO", _DEFAULT_CODIGOS_AFIP_A_CANONICO)
            canonico_erp = data.get("CANONICO_A_ERP_PROV", _DEFAULT_CANONICO_A_ERP_PROV)
            canonico_archivo = data.get("CANONICO_A_NOMBRE_ARCHIVO", _DEFAULT_CANONICO_A_NOMBRE_ARCHIVO)
            erp_map = data.get("ERP_A_CANONICO", _DEFAULT_ERP_A_CANONICO)
            arca_map = data.get("ARCA_A_CANONICO", _DEFAULT_ARCA_A_CANONICO)
            return dict(afip_map), dict(canonico_erp), dict(canonico_archivo), dict(erp_map), dict(arca_map)
        except Exception:
            pass
    return (
        dict(_DEFAULT_CODIGOS_AFIP_A_CANONICO),
        dict(_DEFAULT_CANONICO_A_ERP_PROV),
        dict(_DEFAULT_CANONICO_A_NOMBRE_ARCHIVO),
        dict(_DEFAULT_ERP_A_CANONICO),
        dict(_DEFAULT_ARCA_A_CANONICO),
    )


CODIGOS_AFIP_A_CANONICO, CANONICO_A_ERP_PROV, CANONICO_A_NOMBRE_ARCHIVO, MAPEO_TIPO_ERP_A_FISCAL, MAPEO_TIPO_ARCA_A_CANONICO = cargar_mapeos()


def _quitar_tildes(texto: str) -> str:
    return (
        texto.replace("Á", "A")
        .replace("É", "E")
        .replace("Í", "I")
        .replace("Ó", "O")
        .replace("Ú", "U")
    )


def _overrides_negocio_tipos(clave_seccion: str) -> Dict[str, str]:
    """Lee overrides declarativos opcionales desde `erp.<clave_seccion>` en `negocio*.json`."""
    try:
        from sr_backoffice.core.config_negocio import get_erp_config

        raw = get_erp_config().get(clave_seccion)
        if isinstance(raw, dict):
            return {
                _quitar_tildes(str(k).strip().upper()): str(v).strip().upper()
                for k, v in raw.items()
                if str(k).strip() and str(v).strip()
            }
    except Exception:
        pass
    return {}


def normalizar_tipo_erp(tipo_o_prefijo: Any) -> str:
    """Normaliza cualquier sigla, prefijo o descripción del ERP a su tipo canónico."""
    if not tipo_o_prefijo:
        return "DESCONOCIDO"
    limpio = str(tipo_o_prefijo).strip().upper()
    sin_tilde = _quitar_tildes(limpio)
    overrides = _overrides_negocio_tipos("mapeo_tipos_erp")
    if sin_tilde in overrides:
        return overrides[sin_tilde]
    if limpio in MAPEO_TIPO_ERP_A_FISCAL:
        return MAPEO_TIPO_ERP_A_FISCAL[limpio]
    return MAPEO_TIPO_ERP_A_FISCAL.get(sin_tilde, limpio)


def normalizar_tipo_arca(tipo_str: Any) -> str:
    """Normaliza descripciones de comprobantes de ARCA / AFIP a tipo canónico."""
    if not tipo_str:
        return "DESCONOCIDO"
    t_clean = str(tipo_str).strip().upper()
    t_sin_tilde = _quitar_tildes(t_clean)
    overrides = _overrides_negocio_tipos("mapeo_tipos_arca")
    if t_sin_tilde in overrides:
        return overrides[t_sin_tilde]
    if t_clean in MAPEO_TIPO_ARCA_A_CANONICO:
        return MAPEO_TIPO_ARCA_A_CANONICO[t_clean]
    return MAPEO_TIPO_ARCA_A_CANONICO.get(t_sin_tilde, t_clean)


def cargar_equivalencias_cruce() -> Dict[str, set[str]]:
    """
    Carga el maestro de equivalencias de cruce (muchos-a-muchos) desde
    `core/comprobantes.json["EQUIVALENCIAS_CRUCE"]` fusionado con
    `erp.equivalencias_tipos` en `negocio*.json`.
    """
    base: Dict[str, set[str]] = {
        k.strip().upper(): {str(v).strip().upper() for v in vals}
        for k, vals in _DEFAULT_EQUIVALENCIAS_CRUCE.items()
    }
    if PATH_COMPROBANTES_JSON.exists():
        try:
            with open(PATH_COMPROBANTES_JSON, "r", encoding="utf-8") as f:
                data = json.load(f)
            raw_eq = data.get("EQUIVALENCIAS_CRUCE")
            if isinstance(raw_eq, dict):
                for k, vals in raw_eq.items():
                    if isinstance(vals, list):
                        base.setdefault(str(k).strip().upper(), set()).update(
                            str(v).strip().upper() for v in vals if str(v).strip()
                        )
        except Exception:
            pass
    try:
        from sr_backoffice.core.config_negocio import get_erp_config

        raw_ovr = get_erp_config().get("equivalencias_tipos")
        if isinstance(raw_ovr, dict):
            for k, vals in raw_ovr.items():
                k_norm = str(k).strip().upper()
                if k_norm and isinstance(vals, list):
                    vals_norm = {str(v).strip().upper() for v in vals if str(v).strip()}
                    if vals_norm:
                        base[k_norm] = vals_norm
    except Exception:
        pass
    return base


def _cargar_defaults_equivalencias() -> Dict[str, List[str]]:
    """Lee únicamente los valores de fábrica de `EQUIVALENCIAS_CRUCE`."""
    base: Dict[str, set[str]] = {
        k.strip().upper(): {str(v).strip().upper() for v in vals if str(v).strip()}
        for k, vals in _DEFAULT_EQUIVALENCIAS_CRUCE.items()
    }
    if PATH_COMPROBANTES_JSON.exists():
        try:
            with open(PATH_COMPROBANTES_JSON, "r", encoding="utf-8") as f:
                data = json.load(f)
            raw_eq = data.get("EQUIVALENCIAS_CRUCE")
            if isinstance(raw_eq, dict):
                parsed: Dict[str, set[str]] = {}
                for k, vals in raw_eq.items():
                    k_norm = str(k).strip().upper()
                    if k_norm and isinstance(vals, list):
                        vals_norm = {str(v).strip().upper() for v in vals if str(v).strip()}
                        if vals_norm:
                            parsed[k_norm] = vals_norm
                if parsed:
                    base = parsed
        except Exception:
            pass
    return {k: sorted(vals) for k, vals in sorted(base.items())}


def obtener_tipos_canonicos_disponibles() -> List[str]:
    """
    Retorna la lista ordenada y deduplicada de todos los tipos canónicos de comprobante
    conocidos (fábrica + equivalencias + overrides locales vigentes).
    """
    todos: set[str] = set()
    todos.update(CODIGOS_AFIP_A_CANONICO.values())
    todos.update(CANONICO_A_ERP_PROV.keys())
    todos.update(CANONICO_A_NOMBRE_ARCHIVO.keys())
    todos.update(MAPEO_TIPO_ERP_A_FISCAL.values())
    todos.update(MAPEO_TIPO_ARCA_A_CANONICO.values())

    for k, vals in cargar_equivalencias_cruce().items():
        todos.add(k)
        todos.update(vals)

    todos.update(_overrides_negocio_tipos("mapeo_tipos_erp").values())
    todos.update(_overrides_negocio_tipos("mapeo_tipos_arca").values())

    return sorted({str(v).strip().upper() for v in todos if str(v).strip()})


def obtener_tabla_mapeos_vigente(
    config_dir: Optional[Path] = None,
) -> Dict[str, List[Dict[str, Any]]]:
    """
    Construye las 3 tablas vigentes de mapeo para la UI combinando defaults de fábrica
    (`core/comprobantes.json`) con overrides locales (`negocio.local.json`):

    - `erp_a_canonico`
    - `arca_a_canonico`
    - `equivalencias_cruce`

    Cada fila retorna:
    `{clave, valor_vigente, valor_default, es_personalizado, es_solo_local}`.
    """
    from sr_backoffice.core.config_negocio import leer_negocio_local

    _, _, _, default_erp_raw, default_arca_raw = cargar_mapeos()
    default_erp = {
        str(k).strip().upper(): str(v).strip().upper()
        for k, v in default_erp_raw.items()
        if str(k).strip() and str(v).strip()
    }
    default_arca = {
        str(k).strip().upper(): str(v).strip().upper()
        for k, v in default_arca_raw.items()
        if str(k).strip() and str(v).strip()
    }
    default_eq = _cargar_defaults_equivalencias()

    local_data = leer_negocio_local(config_dir=config_dir)
    erp_local = local_data.get("erp") if isinstance(local_data.get("erp"), dict) else {}

    def _limpiar_str_map(raw: Any) -> Dict[str, str]:
        if not isinstance(raw, dict):
            return {}
        return {
            str(k).strip().upper(): str(v).strip().upper()
            for k, v in raw.items()
            if str(k).strip() and str(v).strip()
        }

    def _limpiar_eq_map(raw: Any) -> Dict[str, List[str]]:
        if not isinstance(raw, dict):
            return {}
        res: Dict[str, List[str]] = {}
        for k, vals in raw.items():
            k_norm = str(k).strip().upper()
            if k_norm and isinstance(vals, (list, set, tuple)):
                vals_norm = sorted({str(v).strip().upper() for v in vals if str(v).strip()})
                if vals_norm:
                    res[k_norm] = vals_norm
        return res

    ovr_erp = _limpiar_str_map(erp_local.get("mapeo_tipos_erp"))
    ovr_arca = _limpiar_str_map(erp_local.get("mapeo_tipos_arca"))
    ovr_eq = _limpiar_eq_map(erp_local.get("equivalencias_tipos"))

    def _armar_filas_str(
        defaults: Dict[str, str],
        overrides: Dict[str, str],
    ) -> List[Dict[str, Any]]:
        filas: List[Dict[str, Any]] = []
        for clave in sorted(set(defaults.keys()) | set(overrides.keys())):
            val_def = defaults.get(clave)
            en_ovr = clave in overrides
            val_vig = overrides[clave] if en_ovr else str(val_def)
            es_solo_local = val_def is None
            es_personalizado = es_solo_local or (en_ovr and val_vig != val_def)
            filas.append(
                {
                    "clave": clave,
                    "valor_vigente": val_vig,
                    "valor_default": val_def,
                    "es_personalizado": es_personalizado,
                    "es_solo_local": es_solo_local,
                }
            )
        return filas

    def _armar_filas_eq(
        defaults: Dict[str, List[str]],
        overrides: Dict[str, List[str]],
    ) -> List[Dict[str, Any]]:
        filas: List[Dict[str, Any]] = []
        for clave in sorted(set(defaults.keys()) | set(overrides.keys())):
            val_def = list(defaults[clave]) if clave in defaults else None
            en_ovr = clave in overrides
            val_vig = list(overrides[clave]) if en_ovr else list(val_def or [])
            es_solo_local = val_def is None
            es_personalizado = es_solo_local or (en_ovr and val_vig != val_def)
            filas.append(
                {
                    "clave": clave,
                    "valor_vigente": val_vig,
                    "valor_default": val_def,
                    "es_personalizado": es_personalizado,
                    "es_solo_local": es_solo_local,
                }
            )
        return filas

    return {
        "erp_a_canonico": _armar_filas_str(default_erp, ovr_erp),
        "arca_a_canonico": _armar_filas_str(default_arca, ovr_arca),
        "equivalencias_cruce": _armar_filas_eq(default_eq, ovr_eq),
    }


def calcular_overrides_desde_borrador(
    tabla_tipo: str,
    filas_editadas: List[Dict[str, Any]],
) -> Dict[str, Any]:
    """
    Calcula el diff mínimo contra los defaults de fábrica (`core/comprobantes.json`)
    para persistir en `negocio.local.json` únicamente las altas y modificaciones reales.
    """
    if tabla_tipo not in ("erp_a_canonico", "arca_a_canonico", "equivalencias_cruce"):
        raise ValueError(f"Tipo de tabla de mapeo no soportado: {tabla_tipo}")

    if tabla_tipo in ("erp_a_canonico", "arca_a_canonico"):
        _, _, _, default_erp_raw, default_arca_raw = cargar_mapeos()
        base_raw = default_erp_raw if tabla_tipo == "erp_a_canonico" else default_arca_raw
        defaults_str = {
            str(k).strip().upper(): str(v).strip().upper()
            for k, v in base_raw.items()
            if str(k).strip() and str(v).strip()
        }
        overrides_str: Dict[str, str] = {}
        for fila in filas_editadas:
            clave = str(fila.get("clave", "")).strip().upper()
            valor = str(fila.get("valor_vigente", "")).strip().upper()
            if not clave or not valor:
                continue
            val_def = defaults_str.get(clave)
            if val_def is None or valor != val_def:
                overrides_str[clave] = valor
        return dict(sorted(overrides_str.items()))

    defaults_eq = _cargar_defaults_equivalencias()
    overrides_eq: Dict[str, List[str]] = {}
    for fila in filas_editadas:
        clave = str(fila.get("clave", "")).strip().upper()
        raw_val = fila.get("valor_vigente")
        if isinstance(raw_val, str):
            items = [p.strip().upper() for p in raw_val.split(",") if p.strip()]
        elif isinstance(raw_val, (list, set, tuple)):
            items = [str(p).strip().upper() for p in raw_val if str(p).strip()]
        else:
            items = []
        vals_clean = sorted(set(items))
        if not clave or not vals_clean:
            continue
        val_def = defaults_eq.get(clave)
        if val_def is None or vals_clean != val_def:
            overrides_eq[clave] = vals_clean
    return dict(sorted(overrides_eq.items()))


def son_tipos_compatibles(tipo_a: Any, tipo_b: Any) -> bool:
    """
    Determina si dos tipos de comprobantes canónicos son compatibles para cruce
    ARCA <-> ERP, consultando:
      1. Igualdad exacta de tipo canónico.
      2. Tabla maestra `EQUIVALENCIAS_CRUCE` (simétrica, extensible vía `negocio*.json`).
      3. Misma familia fiscal (`FACTURA`, `NOTA_CREDITO`, `NOTA_DEBITO`, `RECIBO`).
    Nunca cruza `FACTURA` con `NOTA_CREDITO` ni `NOTA_DEBITO`.
    """
    ta = _quitar_tildes(str(tipo_a or "").strip().upper())
    tb = _quitar_tildes(str(tipo_b or "").strip().upper())
    if not ta or not tb:
        return False
    if ta == tb:
        return True
    eq = cargar_equivalencias_cruce()
    if tb in eq.get(ta, set()) or ta in eq.get(tb, set()):
        return True
    fam_a = familia_comprobante(ta)
    fam_b = familia_comprobante(tb)
    if fam_a != "OTRO" and fam_b != "OTRO":
        return fam_a == fam_b
    return False


def familia_comprobante(tipo: Any) -> str:
    """
    Retorna la familia fiscal principal: 'FACTURA', 'NOTA_CREDITO', 'NOTA_DEBITO', 'RECIBO', etc.
    """
    t = str(tipo or "").upper()
    if "CREDITO" in t or "NC" in t:
        return "NOTA_CREDITO"
    if "DEBITO" in t or "ND" in t:
        return "NOTA_DEBITO"
    if "RECIBO" in t or "RC" in t:
        return "RECIBO"
    if "FACTURA" in t or "VENTA_CONTADO" in t or "FAC" in t or "FCE" in t or "FEB" in t or "FEA" in t:
        return "FACTURA"
    return "OTRO"


def tipo_erp_desde_codigo_afip(cod_afip: Any, default: str = "FACPA") -> str:
    """Traduce un código numérico AFIP (ej: '001', '003') a la sigla del ERP (ej: 'FACPA', 'NCPA')."""
    cod = str(cod_afip or "").strip().zfill(3)
    canonico = CODIGOS_AFIP_A_CANONICO.get(cod)
    if canonico and canonico in CANONICO_A_ERP_PROV:
        return CANONICO_A_ERP_PROV[canonico]
    return default


def tipo_archivo_desde_comprobante(tipo_raw: Any, default: str = "Factura_A") -> str:
    """
    Traduce cualquier representación de tipo (ej: 'FACPA', '001', 'FACTURA_A', 'NCPA')
    al nombre fiscal canónico para archivos PDF (ej: 'Factura_A', 'Nota_de_Credito_A').
    """
    if not tipo_raw:
        return default
    t_clean = str(tipo_raw).strip()

    # Si viene código numérico AFIP (ej: '001', '003')
    if t_clean.isdigit():
        cod = t_clean.zfill(3)
        canonico = CODIGOS_AFIP_A_CANONICO.get(cod)
        if canonico and canonico in CANONICO_A_NOMBRE_ARCHIVO:
            return CANONICO_A_NOMBRE_ARCHIVO[canonico]

    t_upper = t_clean.upper()

    # Si ya es un tipo canónico (ej: 'FACTURA_A')
    if t_upper in CANONICO_A_NOMBRE_ARCHIVO:
        return CANONICO_A_NOMBRE_ARCHIVO[t_upper]

    # Si es sigla del ERP (ej: 'FACPA', 'NCPA', 'N/C P')
    canonico = normalizar_tipo_erp(t_upper)
    if canonico in CANONICO_A_NOMBRE_ARCHIVO:
        return CANONICO_A_NOMBRE_ARCHIVO[canonico]

    # Si es texto de ARCA (ej: '1 - FACTURA A')
    canonico = normalizar_tipo_arca(t_upper)
    if canonico in CANONICO_A_NOMBRE_ARCHIVO:
        return CANONICO_A_NOMBRE_ARCHIVO[canonico]

    return default
