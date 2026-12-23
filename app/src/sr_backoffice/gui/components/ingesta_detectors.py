"""
SR BackOffice Suite — Motor Dinámico y Declarativo de Ingesta Inteligente.

Arquitectura 100% dirigida por configuración externa (cero hardcodeos de negocio):
- Los módulos disponibles se resuelven dinámicamente desde `app/config/modulos.json`.
- Las entidades (proveedores, bancos, tiendas y ERP) se expanden dinámicamente desde
  `core/config_negocio.py` (`negocio.json` + `negocio.local.json`).
- Las siglas fiscales ERP se resuelven dinámicamente desde `core/comprobantes.py`
  (`comprobantes.json` + overrides en `negocio.local.json`).
- Los tipos de entrada, subrutas, prefijos y firmas estructurales se cargan desde:
    1. `app/config/ingesta_catalogo.json` (defaults versionables)
    2. `app/config/ingesta.d/*.json` (extensiones modulares opcionales ordenadas por nombre)
    3. `app/config/ingesta_catalogo.local.json` (o `SR_INGESTA_CATALOGO_FILE`, override local)
- Un único evaluador genérico (`_evaluar_firma`) clasifica cualquier archivo contra el
  catálogo expandido, soportando coincidencia en módulo actual, aviso cross-módulo y
  rescate manual estructurado.
"""

from __future__ import annotations

import copy
import csv
import io
import json
import os
import re
import unicodedata
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

import openpyxl

from sr_backoffice.core.comprobantes import (
    CANONICO_A_ERP_PROV,
    obtener_tabla_mapeos_vigente,
)
from sr_backoffice.core.config_negocio import (
    get_bancos_config,
    get_erp_config,
    get_proveedores,
    get_tiendas,
)
from sr_backoffice.core.paths import DIR_CONFIG, cargar_config_modulos, get_path
from sr_backoffice.subdiarios_iva.in_insumos import (
    erp_nombre_y_prefijos,
    extraer_periodo_de_nombre,
    parsear_fecha,
)

ENV_INGESTA_CATALOGO_FILE = "SR_INGESTA_CATALOGO_FILE"

_CACHE_CATALOGO: Optional[Dict[str, Any]] = None

# Patrones genéricos de sintaxis (independientes del negocio)
_RE_COMP_NUMERO = re.compile(r"\b\d{1,5}-\d{4,8}\b")
_RE_CUIT_VALIDO = re.compile(r"(?<!\d)(?:20|23|24|27|30|33|34)-?\d{8}-?\d(?!\d)")
_RE_NUMERO_IMPORTE = re.compile(
    r"-?\d{1,3}(?:[.,]\d{3})*(?:[.,]\d{1,2})?|-?\d+(?:[.,]\d{1,2})?"
)
_RE_FECHA_TEXTO = re.compile(
    r"(?<!\d)(?:(\d{2})[/\-](\d{2})[/\-](20\d{2})|(20\d{2})[/\-](\d{2})[/\-](\d{2}))(?!\d)"
)
_RE_PERIODO_TEXTO = re.compile(r"(?<!\d)(0[1-9]|1[0-2])[/\-](20\d{2})(?!\d)")


@dataclass(frozen=True)
class ResolucionIngesta:
    """Resultado inmutable de la detección automática o asignación manual de un archivo."""

    modulo: str
    tipo_id: str
    destino_dir: Path
    prefijo_fijo: Optional[str]
    etiqueta: str
    valido: bool = True
    motivo_error: str = ""
    compatible_otro_modulo: bool = False


@dataclass(frozen=True)
class _ContextoArchivo:
    """Representación liviana en memoria de un archivo parseado una sola vez."""

    nombre_original: str
    nombre_norm: str
    ext: str
    contenido: bytes
    filas: Tuple[Tuple[Any, ...], ...]
    filas_norm: Tuple[Tuple[str, ...], ...]
    blob_norm: str
    blob_raw: str
    anio_nombre: Optional[str]
    mes_nombre: Optional[str]


def _normalizar_texto(texto: Any) -> str:
    """Convierte a minúsculas y remueve tildes para comparaciones robustas."""
    raw = str(texto or "").strip().lower()
    norm = unicodedata.normalize("NFKD", raw)
    return "".join(ch for ch in norm if not unicodedata.combining(ch))


def _validar_periodo(anio: Optional[str], mes: Optional[str]) -> Tuple[Optional[str], Optional[str]]:
    """Valida y normaliza `(anio, mes)` a `('AAAA', 'MM')` o `(None, None)`."""
    a_txt = str(anio or "").strip()
    m_txt = str(mes or "").strip()
    if not re.fullmatch(r"20\d{2}", a_txt):
        return None, None
    if not re.fullmatch(r"\d{1,2}", m_txt):
        return None, None
    m_int = int(m_txt)
    if m_int < 1 or m_int > 12:
        return None, None
    return a_txt, str(m_int).zfill(2)


# ==============================================================================
# CARGA Y FUSIÓN DECLARATIVA DE CONFIGURACIÓN EXTERNA
# ==============================================================================


def _leer_json_obj(ruta: Path) -> Dict[str, Any]:
    raw = json.loads(ruta.read_text(encoding="utf-8"))
    if not isinstance(raw, dict):
        raise ValueError(f"[INGESTA] Se esperaba un objeto JSON en {ruta}")
    return raw


def _fusionar_catalogos(base: Dict[str, Any], extra: Dict[str, Any]) -> Dict[str, Any]:
    """
    Combina catálogos de ingesta por módulo:
    - Si `extra["modulos"][slug]["tipos"]` define un tipo con el mismo `id`, lo reemplaza.
    - Si define un `id` nuevo (o un módulo nuevo), lo agrega al catálogo.
    """
    res = copy.deepcopy(base)
    mods_res = res.setdefault("modulos", {})
    for slug, mod_data in (extra.get("modulos") or {}).items():
        if not isinstance(mod_data, dict):
            continue
        if slug not in mods_res or not isinstance(mods_res[slug], dict):
            mods_res[slug] = copy.deepcopy(mod_data)
            continue
        tipos_base: List[Dict[str, Any]] = list(mods_res[slug].get("tipos") or [])
        idx_por_clave = {
            (str(t.get("id", "")), str(t.get("expandir_desde", ""))): i
            for i, t in enumerate(tipos_base)
            if isinstance(t, dict)
        }
        for t_extra in mod_data.get("tipos") or []:
            if not isinstance(t_extra, dict):
                continue
            clave = (str(t_extra.get("id", "")), str(t_extra.get("expandir_desde", "")))
            if clave in idx_por_clave:
                tipos_base[idx_por_clave[clave]] = copy.deepcopy(t_extra)
            else:
                idx_por_clave[clave] = len(tipos_base)
                tipos_base.append(copy.deepcopy(t_extra))
        mods_res[slug]["tipos"] = tipos_base
    return res


def cargar_catalogo_ingesta(
    config_dir: Optional[Path] = None,
    catalogo_file: Optional[Path] = None,
    forzar: bool = False,
) -> Dict[str, Any]:
    """
    Carga el catálogo declarativo de ingesta combinando:
      1. `ingesta_catalogo.json`
      2. `ingesta.d/*.json` (opcional, en orden alfabético)
      3. `ingesta_catalogo.local.json` o `SR_INGESTA_CATALOGO_FILE` / `catalogo_file`
    """
    global _CACHE_CATALOGO

    env_override = os.environ.get(ENV_INGESTA_CATALOGO_FILE, "").strip()
    usar_cache = config_dir is None and catalogo_file is None and not env_override
    if usar_cache and not forzar and _CACHE_CATALOGO is not None:
        return copy.deepcopy(_CACHE_CATALOGO)

    base_dir = Path(config_dir) if config_dir is not None else DIR_CONFIG
    datos: Dict[str, Any] = {"modulos": {}}

    archivo_base = base_dir / "ingesta_catalogo.json"
    if archivo_base.exists():
        datos = _fusionar_catalogos(datos, _leer_json_obj(archivo_base))

    dir_dropin = base_dir / "ingesta.d"
    if dir_dropin.exists() and dir_dropin.is_dir():
        for extra_json in sorted(dir_dropin.glob("*.json")):
            if extra_json.is_file():
                datos = _fusionar_catalogos(datos, _leer_json_obj(extra_json))

    ruta_override: Optional[Path] = None
    if catalogo_file is not None:
        ruta_override = Path(catalogo_file)
    elif env_override and config_dir is None:
        ruta_override = Path(env_override)
    else:
        candidato_local = base_dir / "ingesta_catalogo.local.json"
        if candidato_local.exists():
            ruta_override = candidato_local

    if ruta_override is not None:
        if not ruta_override.exists():
            raise FileNotFoundError(
                f"[INGESTA] No se encontró el archivo de override de catálogo: {ruta_override}"
            )
        datos = _fusionar_catalogos(datos, _leer_json_obj(ruta_override))

    if usar_cache:
        _CACHE_CATALOGO = copy.deepcopy(datos)
    return datos


def recargar_catalogo_ingesta() -> Dict[str, Any]:
    """Limpia la caché del catálogo de ingesta y vuelve a leerlo desde disco."""
    global _CACHE_CATALOGO
    _CACHE_CATALOGO = None
    return cargar_catalogo_ingesta(forzar=True)


# ==============================================================================
# RESOLUCIÓN DINÁMICA DE MÓDULOS, ENTIDADES Y VARIABLES DE NEGOCIO
# ==============================================================================


def _erp_contexto_vars() -> Dict[str, Any]:
    nombre, prefijos_upper = erp_nombre_y_prefijos()
    erp_cfg = get_erp_config()
    raw_prefs = erp_cfg.get("prefijos_archivo") or ["erp"]
    pref_lower = str(raw_prefs[0]).strip().lower() if raw_prefs and str(raw_prefs[0]).strip() else "erp"

    # Derivar siglas ERP dinámicamente desde core/comprobantes.py + negocio*.json
    siglas_compras: set[str] = {str(v).strip().upper() for v in CANONICO_A_ERP_PROV.values() if str(v).strip()}
    siglas_ventas: set[str] = set()
    try:
        tabla_erp = obtener_tabla_mapeos_vigente("erp")
        for fila in tabla_erp:
            clave = str(fila.get("clave") or "").strip().upper()
            if not clave or " - " in clave or len(clave) > 12:
                continue
            if re.search(r"P[ABCM]?$|N/[CD]\s*P$", clave):
                siglas_compras.add(clave)
            elif re.match(r"^(?:FAC|FE|NC|ND|N/[CD]|TK|REC|LIQ)[A-Z0-9\s/]*$", clave):
                siglas_ventas.add(clave)
    except Exception:
        pass

    return {
        "erp_nombre": nombre,
        "erp_prefijo": pref_lower,
        "erp_prefijos": [p.lower() for p in prefijos_upper if p],
        "erp_siglas_compras": sorted(siglas_compras),
        "erp_siglas_ventas": sorted(siglas_ventas - siglas_compras),
    }


def _obtener_entidades_dinamicas(fuente: str) -> List[Dict[str, str]]:
    """Expande dinámicamente listas de entidades desde `core/config_negocio.py`."""
    fuente_norm = str(fuente or "").strip().lower()
    salida: List[Dict[str, str]] = []

    if fuente_norm == "proveedores":
        vistos: set[str] = set()
        for p in get_proveedores(solo_habilitados=True):
            slug = str(p.get("carpeta") or p.get("id") or "").strip().lower()
            if not slug or slug in vistos:
                continue
            vistos.add(slug)
            nombre = str(p.get("nombre") or slug.title()).strip()
            salida.append(
                {
                    "entidad": slug,
                    "entidad_nombre": nombre,
                    "entidad_titulo": nombre,
                }
            )
        return salida

    if fuente_norm == "bancos":
        vistos_b: set[str] = set()
        for b in get_bancos_config().get("entidades_habilitadas", []):
            slug = str(b).strip().lower()
            if not slug or slug in vistos_b:
                continue
            vistos_b.add(slug)
            salida.append(
                {
                    "entidad": slug,
                    "entidad_nombre": slug.capitalize(),
                    "entidad_titulo": slug.capitalize(),
                }
            )
        return salida

    if fuente_norm == "tiendas":
        vistos_t: set[str] = set()
        for t in get_tiendas(solo_habilitadas=True):
            slug = str(t.get("codigo") or "").strip().lower()
            if not slug or slug in vistos_t:
                continue
            vistos_t.add(slug)
            nombre = str(t.get("nombre") or slug.upper()).strip()
            salida.append(
                {
                    "entidad": slug,
                    "entidad_nombre": nombre,
                    "entidad_titulo": nombre,
                }
            )
        return salida

    return salida


def _formatear_plantilla(valor: Any, vars_fmt: Dict[str, str]) -> str:
    txt = str(valor or "")
    try:
        return txt.format(**vars_fmt)
    except KeyError:
        return txt


def _expandir_definiciones_modulo(modulo_slug: str) -> List[Dict[str, Any]]:
    """Expande todas las definiciones de tipos de entrada de `modulo_slug` desde el catálogo JSON."""
    slug = str(modulo_slug or "").strip().lower()
    catalogo = cargar_catalogo_ingesta()
    mod_cfg = (catalogo.get("modulos") or {}).get(slug)
    if not isinstance(mod_cfg, dict):
        return []

    erp_vars = _erp_contexto_vars()
    base_fmt = {
        "erp_nombre": str(erp_vars["erp_nombre"]),
        "erp_prefijo": str(erp_vars["erp_prefijo"]),
    }

    expandidas: List[Dict[str, Any]] = []
    for raw in mod_cfg.get("tipos") or []:
        if not isinstance(raw, dict):
            continue
        fuente_exp = raw.get("expandir_desde")
        instancias = (
            _obtener_entidades_dinamicas(str(fuente_exp))
            if fuente_exp
            else [{"entidad": "", "entidad_nombre": "", "entidad_titulo": ""}]
        )
        for ent in instancias:
            fmt = {**base_fmt, **ent}
            item = {
                "modulo": slug,
                "id": _formatear_plantilla(raw.get("id", ""), fmt).strip().lower(),
                "label": _formatear_plantilla(raw.get("label", ""), fmt).strip(),
                "etiqueta_base": _formatear_plantilla(
                    raw.get("etiqueta_base") or raw.get("label", ""), fmt
                ).strip(),
                "requiere_periodo": bool(raw.get("requiere_periodo", False)),
                "extensiones": [
                    str(e).strip().lower()
                    for e in (raw.get("extensiones") or [])
                    if str(e).strip()
                ],
                "subruta_raw": str(raw.get("subruta") or "1_Entrada"),
                "prefijo_raw": raw.get("prefijo_tpl"),
                "firmas": copy.deepcopy(raw.get("firmas") or []),
                "fmt_vars": fmt,
                "erp_vars": erp_vars,
            }
            if item["id"]:
                expandidas.append(item)
    return expandidas


def listar_modulos_ingesta() -> List[Tuple[str, str]]:
    """
    Devuelve la lista dinámica de `(slug, titulo_legible)` desde `app/config/modulos.json`
    (habilitados, ordenados por `orden_gui`), incluyendo cualquier módulo adicional
    declarado en `ingesta_catalogo*.json`.
    """
    salida: List[Tuple[str, str]] = []
    vistos: set[str] = set()

    try:
        cfg_mods = cargar_config_modulos()
        mods = cfg_mods.get("modulos") or {}
        ordenados = sorted(
            mods.items(),
            key=lambda kv: (int(kv[1].get("orden_gui", 999)), str(kv[0])),
        )
        for slug, info in ordenados:
            if not bool(info.get("habilitado", True)):
                continue
            titulo = str(info.get("tab_gui") or info.get("titulo_gui") or slug).strip()
            salida.append((slug, titulo))
            vistos.add(slug)
    except Exception:
        pass

    # Incluir módulos extra declarados por override externo en el catálogo de ingesta
    catalogo = cargar_catalogo_ingesta()
    for slug in (catalogo.get("modulos") or {}).keys():
        if slug not in vistos:
            salida.append((slug, slug.replace("_", " ").title()))
            vistos.add(slug)

    return salida


def _titulo_modulo(slug: str) -> str:
    return dict(listar_modulos_ingesta()).get(slug, slug)


def listar_tipos_entrada_modulo(modulo_slug: str) -> List[Dict[str, Any]]:
    """
    Devuelve la lista pública de tipos de entrada para `modulo_slug`:
    `[{"id", "label", "requiere_periodo", "extensiones"}]`.
    """
    return [
        {
            "id": d["id"],
            "label": d["label"],
            "requiere_periodo": bool(d["requiere_periodo"]),
            "extensiones": list(d["extensiones"]),
        }
        for d in _expandir_definiciones_modulo(modulo_slug)
    ]


def _resolver_subruta_fallback(modulo_slug: str) -> Path:
    try:
        cfg = cargar_config_modulos().get("modulos", {}).get(modulo_slug, {})
        subs = cfg.get("subcarpetas") or []
        primera_entrada = next((s for s in subs if str(s).startswith("1_")), None)
        if primera_entrada:
            return get_path(modulo_slug, str(primera_entrada).split("/")[0])
        return get_path(modulo_slug, "1_Entrada")
    except Exception:
        return Path(".")


def construir_destino_manual(
    modulo_slug: str,
    tipo_id: str,
    nombre_original: str,
    anio: Optional[str] = None,
    mes: Optional[str] = None,
) -> ResolucionIngesta:
    """
    Construye de forma determinista el `ResolucionIngesta` para cualquier combinación
    declarada en el catálogo (mismo módulo o cross-módulo).
    """
    _ = nombre_original
    slug = str(modulo_slug or "").strip().lower()
    tipo_norm = str(tipo_id or "").strip().lower()

    defs = _expandir_definiciones_modulo(slug)
    if not defs:
        return ResolucionIngesta(
            modulo=slug,
            tipo_id=tipo_norm,
            destino_dir=Path("."),
            prefijo_fijo=None,
            etiqueta="Módulo inválido",
            valido=False,
            motivo_error=f"Módulo de ingesta desconocido o sin tipos configurados: '{modulo_slug}'.",
        )

    defn = next((d for d in defs if d["id"] == tipo_norm), None)
    if defn is None:
        return ResolucionIngesta(
            modulo=slug,
            tipo_id=tipo_norm,
            destino_dir=_resolver_subruta_fallback(slug),
            prefijo_fijo=None,
            etiqueta="Tipo inválido",
            valido=False,
            motivo_error=f"Tipo de entrada '{tipo_id}' no existe en el módulo '{slug}'.",
        )

    req_per = bool(defn["requiere_periodo"])
    anio_v, mes_v = _validar_periodo(anio, mes)
    if req_per and (not anio_v or not mes_v):
        return ResolucionIngesta(
            modulo=slug,
            tipo_id=defn["id"],
            destino_dir=_resolver_subruta_fallback(slug),
            prefijo_fijo=None,
            etiqueta=str(defn["etiqueta_base"]),
            valido=False,
            motivo_error="Se requiere especificar Año (AAAA) y Mes (01..12) válidos.",
        )

    fmt_full = {**defn["fmt_vars"], "anio": anio_v or "", "mes": mes_v or ""}
    subruta = _formatear_plantilla(defn["subruta_raw"], fmt_full)

    try:
        destino_dir = get_path(slug, subruta)
    except Exception:
        # Permite módulos custom agregados por JSON externo en tests o despliegues locales
        destino_dir = Path(subruta)

    prefijo_fijo: Optional[str] = None
    if defn["prefijo_raw"]:
        prefijo_fijo = _formatear_plantilla(defn["prefijo_raw"], fmt_full)

    etiqueta_base = str(defn["etiqueta_base"])
    etiqueta = f"{etiqueta_base} · {mes_v}/{anio_v}" if (req_per and anio_v and mes_v) else etiqueta_base

    return ResolucionIngesta(
        modulo=slug,
        tipo_id=defn["id"],
        destino_dir=destino_dir,
        prefijo_fijo=prefijo_fijo,
        etiqueta=etiqueta,
        valido=True,
        motivo_error="",
        compatible_otro_modulo=False,
    )


# ==============================================================================
# LECTURA LIVIANA EN MEMORIA Y EVALUADOR GENÉRICO DE FIRMAS DECLARATIVAS
# ==============================================================================


def _leer_primeras_filas_memoria(
    nombre_original: str,
    contenido: bytes,
    max_filas: int = 25,
) -> List[Tuple[Any, ...]]:
    """Lee hasta `max_filas` no vacías en memoria para `.csv`, `.xlsx` o `.xls`."""
    if not contenido:
        return []

    ext = Path(str(nombre_original or "")).suffix.lower()

    if ext == ".csv":
        raw_text: Optional[str] = None
        for enc in ("utf-8-sig", "utf-8", "cp1252", "latin1"):
            try:
                raw_text = contenido.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        if raw_text is None:
            raw_text = contenido.decode("latin1", errors="replace")

        lineas = [ln for ln in raw_text.splitlines() if ln.strip()][:max_filas]
        if not lineas:
            return []
        muestra = "\n".join(lineas[:10])
        delimiter = ","
        try:
            dialect = csv.Sniffer().sniff(muestra, delimiters=";,\t")
            delimiter = dialect.delimiter
        except csv.Error:
            counts = {sep: sum(ln.count(sep) for ln in lineas[:5]) for sep in (";", ",", "\t")}
            delimiter = max(counts, key=lambda k: counts[k]) if max(counts.values()) > 0 else ","
        reader = csv.reader(lineas, delimiter=delimiter)
        return [tuple(c.strip() if isinstance(c, str) else c for c in row) for row in reader]

    if ext == ".xlsx" or (ext == ".xls" and contenido[:2] == b"PK"):
        try:
            wb = openpyxl.load_workbook(io.BytesIO(contenido), read_only=True, data_only=True)
            try:
                sheet = wb.active
                filas_xl: List[Tuple[Any, ...]] = []
                for row in sheet.iter_rows(values_only=True):
                    if any(c is not None and str(c).strip() != "" for c in row):
                        filas_xl.append(tuple(row))
                        if len(filas_xl) >= max_filas:
                            break
                return filas_xl
            finally:
                wb.close()
        except Exception:
            if ext == ".xlsx":
                return []

    if ext == ".xls":
        try:
            import pandas as pd

            df = None
            for eng in ("calamine", "xlrd", None):
                try:
                    kwargs: Dict[str, Any] = {"header": None, "nrows": max_filas * 3}
                    if eng is not None:
                        kwargs["engine"] = eng
                    df = pd.read_excel(io.BytesIO(contenido), **kwargs)
                    break
                except Exception:
                    df = None
            if df is None:
                return []
            df = df.dropna(how="all").head(max_filas)
            return [tuple(None if pd.isna(v) else v for v in r) for r in df.values]
        except Exception:
            return []

    return []


def _construir_contexto_archivo(nombre_original: str, contenido: bytes) -> _ContextoArchivo:
    ext = Path(str(nombre_original or "")).suffix.lower()
    filas = tuple(_leer_primeras_filas_memoria(nombre_original, contenido, max_filas=25))
    filas_norm: List[Tuple[str, ...]] = []
    textos_norm: List[str] = []
    textos_raw: List[str] = []
    for row in filas:
        r_norm = tuple(_normalizar_texto(c) for c in row if c is not None and str(c).strip())
        if r_norm:
            filas_norm.append(r_norm)
        for cell in row:
            if cell is not None and str(cell).strip():
                s_raw = str(cell).strip()
                textos_raw.append(s_raw)
                textos_norm.append(_normalizar_texto(s_raw))
    anio_n, mes_n = extraer_periodo_de_nombre(nombre_original)
    return _ContextoArchivo(
        nombre_original=nombre_original,
        nombre_norm=_normalizar_texto(nombre_original),
        ext=ext,
        contenido=contenido,
        filas=filas,
        filas_norm=tuple(filas_norm),
        blob_norm=" | ".join(textos_norm),
        blob_raw=" | ".join(textos_raw),
        anio_nombre=anio_n,
        mes_nombre=mes_n,
    )


def _extraer_periodo_de_filas(filas: Sequence[Tuple[Any, ...]]) -> Tuple[Optional[str], Optional[str]]:
    """Extrae `(AAAA, MM)` de encabezados de período o de la primera fecha válida en las filas."""
    for row in filas[:10]:
        for cell in row:
            if cell is None:
                continue
            txt = str(cell).strip()
            txt_norm = _normalizar_texto(txt)
            if any(k in txt_norm for k in ("desde la fecha", "desde:", "periodo", "fecha desde")):
                m = _RE_FECHA_TEXTO.search(txt)
                if m:
                    if m.group(3) and m.group(2):
                        return _validar_periodo(m.group(3), m.group(2))
                    if m.group(4) and m.group(5):
                        return _validar_periodo(m.group(4), m.group(5))
                m_per = _RE_PERIODO_TEXTO.search(txt)
                if m_per:
                    return _validar_periodo(m_per.group(2), m_per.group(1))

    for row in filas[:20]:
        for cell in row:
            if cell is None or cell == "":
                continue
            if isinstance(cell, (datetime, date)):
                d = cell.date() if isinstance(cell, datetime) else cell
                if 2000 <= d.year <= 2099:
                    return str(d.year), str(d.month).zfill(2)
                continue
            if isinstance(cell, (int, float)) and not isinstance(cell, bool):
                if 36526 <= cell <= 73050:
                    _, d_parsed, _ = parsear_fecha(cell)
                    if d_parsed is not None and 2000 <= d_parsed.year <= 2099:
                        return str(d_parsed.year), str(d_parsed.month).zfill(2)
                continue

            txt = str(cell).strip()
            if not txt:
                continue
            _, d_parsed, _ = parsear_fecha(txt)
            if d_parsed is not None and 2000 <= d_parsed.year <= 2099:
                return str(d_parsed.year), str(d_parsed.month).zfill(2)
            m = _RE_FECHA_TEXTO.search(txt)
            if m:
                if m.group(3) and m.group(2):
                    return _validar_periodo(m.group(3), m.group(2))
                if m.group(4) and m.group(5):
                    return _validar_periodo(m.group(4), m.group(5))

    return None, None


def _periodo_ctx(ctx: _ContextoArchivo) -> Tuple[Optional[str], Optional[str]]:
    if ctx.anio_nombre and ctx.mes_nombre:
        return ctx.anio_nombre, ctx.mes_nombre
    if ctx.filas:
        return _extraer_periodo_de_filas(ctx.filas)
    return None, None


def _expandir_tokens_dinamicos(tokens: Sequence[str], defn: Dict[str, Any]) -> List[str]:
    """Expande placeholders (`$ERP_NOMBRE`, `$ERP_PREFIJOS`, `$ERP_SIGLAS_*`, `$ENTIDAD`)."""
    erp_v = defn["erp_vars"]
    fmt_v = defn["fmt_vars"]
    salida: List[str] = []
    for tok in tokens:
        t = str(tok or "").strip()
        if not t:
            continue
        if t == "$ERP_NOMBRE":
            salida.append(_normalizar_texto(erp_v["erp_nombre"]))
        elif t == "$ERP_PREFIJOS":
            salida.extend(_normalizar_texto(p) for p in erp_v["erp_prefijos"] if p)
        elif t == "$ERP_SIGLAS_COMPRAS":
            salida.extend(_normalizar_texto(s) for s in erp_v["erp_siglas_compras"] if s)
        elif t == "$ERP_SIGLAS_VENTAS":
            salida.extend(_normalizar_texto(s) for s in erp_v["erp_siglas_ventas"] if s)
        elif t == "$ENTIDAD":
            ent = _normalizar_texto(fmt_v.get("entidad", ""))
            if ent:
                salida.append(ent)
        else:
            salida.append(_normalizar_texto(t))
    return [x for x in salida if x]


def _contiene_algun_token(texto_norm: str, tokens_norm: Sequence[str]) -> bool:
    for tok in tokens_norm:
        if not tok:
            continue
        # Para siglas muy cortas (<= 4 chars), exigir borde de palabra para evitar falsos positivos
        if len(tok) <= 4 and re.fullmatch(r"[a-z0-9]+", tok):
            if re.search(rf"(?<![a-z0-9]){re.escape(tok)}(?![a-z0-9])", texto_norm):
                return True
        elif tok in texto_norm:
            return True
    return False


def _fila_cumple_grupos_columnas(
    filas_norm: Sequence[Tuple[str, ...]],
    grupos_requeridos: Sequence[Sequence[str]],
    max_filas: int = 15,
) -> Optional[Tuple[str, ...]]:
    """Verifica si alguna fila de cabecera cumple todos los grupos de alias (tolerante a puntos)."""
    if not grupos_requeridos:
        return None
    for fila in filas_norm[:max_filas]:
        if len(fila) < len(grupos_requeridos):
            continue
        celdas_np = tuple(c.replace(".", "").replace(" ", "") for c in fila)
        if all(
            any(
                any(
                    pat in celda or pat.replace(".", "").replace(" ", "") in c_np
                    for pat in grupo
                )
                for celda, c_np in zip(fila, celdas_np)
            )
            for grupo in grupos_requeridos
        ):
            return fila
    return None


def _cumple_posicional(filas: Sequence[Tuple[Any, ...]], regla: Dict[str, Any]) -> bool:
    """Evaluador genérico de filas tabulares posicionales parametrizado desde JSON."""
    min_cols = int(regla.get("min_columnas", 6))
    req_fecha = bool(regla.get("requiere_fecha", True))
    req_comp = bool(regla.get("requiere_comprobante_pv_num", False))
    req_cuit = bool(regla.get("requiere_cuit", False))
    min_importes = int(regla.get("min_importes", 2))

    for row in filas[:20]:
        if len(row) < min_cols:
            continue
        tiene_fecha = not req_fecha
        tiene_comp = not req_comp
        tiene_cuit = not req_cuit
        num_importes = 0
        for idx, cell in enumerate(row):
            if cell is None or cell == "":
                continue
            if idx <= 3:
                if not tiene_fecha:
                    if isinstance(cell, (datetime, date)):
                        tiene_fecha = True
                        continue
                    if isinstance(cell, (int, float)) and not isinstance(cell, bool) and 36526 <= cell <= 73050:
                        tiene_fecha = True
                        continue
                    _, d_p, _ = parsear_fecha(cell)
                    if d_p is not None:
                        tiene_fecha = True
                        continue
                txt = str(cell).strip()
                if not tiene_comp and _RE_COMP_NUMERO.search(txt):
                    tiene_comp = True
                    continue
                if not tiene_cuit and _RE_CUIT_VALIDO.search(txt):
                    tiene_cuit = True
                    continue
            else:
                if isinstance(cell, (int, float)) and not isinstance(cell, bool):
                    num_importes += 1
                else:
                    s_num = str(cell).strip().replace("$", "").replace(" ", "")
                    if _RE_NUMERO_IMPORTE.fullmatch(s_num):
                        num_importes += 1
        if tiene_fecha and tiene_comp and tiene_cuit and num_importes >= min_importes:
            return True
    return False


def _verificar_indicadores(
    ctx: _ContextoArchivo,
    regla: Dict[str, Any],
    defn: Dict[str, Any],
    texto_objetivo: str,
) -> bool:
    """Evalúa `indicadores_texto`, `excluir_indicadores_texto` y fallback de nombre."""
    ind_pos = _expandir_tokens_dinamicos(regla.get("indicadores_texto") or [], defn)
    ind_exc = _expandir_tokens_dinamicos(regla.get("excluir_indicadores_texto") or [], defn)

    if ind_exc and _contiene_algun_token(texto_objetivo, ind_exc):
        return False

    if not ind_pos:
        return True

    if _contiene_algun_token(texto_objetivo, ind_pos):
        return True

    # Fallback de nombre solo si la estructura tabular ya fue confirmada positivamente
    fb_pos = _expandir_tokens_dinamicos(regla.get("indicadores_nombre_fallback") or [], defn)
    fb_exc = _expandir_tokens_dinamicos(regla.get("excluir_nombre_fallback") or [], defn)
    if fb_pos:
        if fb_exc and _contiene_algun_token(ctx.nombre_norm, fb_exc):
            return False
        if _contiene_algun_token(ctx.nombre_norm, fb_pos):
            return True

    return False


def _evaluar_firma(ctx: _ContextoArchivo, regla: Dict[str, Any], defn: Dict[str, Any]) -> bool:
    """Evaluador único y genérico para todas las firmas declarativas del catálogo JSON."""
    tipo = str(regla.get("tipo") or "").strip().lower()

    if tipo == "columnas":
        if not ctx.contenido or not ctx.filas_norm:
            return False
        grupos_req = [
            _expandir_tokens_dinamicos(g, defn) for g in (regla.get("grupos_requeridos") or [])
        ]
        hdr = _fila_cumple_grupos_columnas(ctx.filas_norm, grupos_req)
        if hdr is None:
            return False
        grupos_proh = [
            _expandir_tokens_dinamicos(g, defn) for g in (regla.get("grupos_prohibidos") or [])
        ]
        if grupos_proh and _fila_cumple_grupos_columnas([hdr], grupos_proh, max_filas=1) is not None:
            return False
        return _verificar_indicadores(ctx, regla, defn, f"{' | '.join(hdr)} | {ctx.blob_norm}")

    if tipo == "posicional":
        if not ctx.contenido or not ctx.filas:
            return False
        if not _cumple_posicional(ctx.filas, regla):
            return False
        return _verificar_indicadores(ctx, regla, defn, ctx.blob_norm)

    if tipo == "marcadores_texto":
        if not ctx.contenido:
            return False
        muestra = _normalizar_texto(ctx.contenido[:8192].decode("latin1", errors="ignore"))
        todos = _expandir_tokens_dinamicos(regla.get("todos") or [], defn)
        alguno = _expandir_tokens_dinamicos(regla.get("alguno") or [], defn)
        if todos and not all(t in muestra for t in todos):
            return False
        if alguno and not any(t in muestra for t in alguno):
            return False
        return bool(todos or alguno)

    if tipo == "nombre_sin_contenido":
        if ctx.contenido:
            return False
        excl = _expandir_tokens_dinamicos(regla.get("excluir_tokens") or [], defn)
        if excl and _contiene_algun_token(ctx.nombre_norm, excl):
            return False
        grupos = [
            _expandir_tokens_dinamicos(g, defn) for g in (regla.get("requiere_grupos") or [])
        ]
        if not grupos:
            return False
        return all(_contiene_algun_token(ctx.nombre_norm, g) for g in grupos)

    return False


# ==============================================================================
# CLASIFICADOR UNIVERSAL
# ==============================================================================


def detectar_insumo_universal(
    nombre_original: str,
    contenido: bytes,
    modulo_contexto: Optional[str] = None,
) -> ResolucionIngesta:
    """
    Clasificador universal 100% dinámico dirigido por `app/config/ingesta_catalogo.json`.

    - Evalúa el archivo contra todas las definiciones de módulos configurados.
    - Si coincide con `modulo_contexto` (o no se indicó contexto): devuelve `valido=True`.
    - Si coincide con otro módulo: devuelve `valido=False`, `compatible_otro_modulo=True`
      preservando destino y etiqueta sugeridos para confirmación explícita.
    - Si no coincide con ninguna estructura de entrada: devuelve `valido=False`.
    """
    ctx = _construir_contexto_archivo(nombre_original, contenido)
    mod_ctx = str(modulo_contexto or "").strip().lower() or None

    coincidencias: List[ResolucionIngesta] = []
    for slug, _ in listar_modulos_ingesta():
        for defn in _expandir_definiciones_modulo(slug):
            exts = defn["extensiones"]
            if exts and ctx.ext not in exts:
                continue
            firmas = defn["firmas"]
            if not firmas:
                continue
            if not any(_evaluar_firma(ctx, regla, defn) for regla in firmas):
                continue

            anio: Optional[str] = None
            mes: Optional[str] = None
            if defn["requiere_periodo"]:
                anio, mes = _periodo_ctx(ctx)
                if not (anio and mes):
                    continue

            res = construir_destino_manual(
                modulo_slug=slug,
                tipo_id=defn["id"],
                nombre_original=ctx.nombre_original,
                anio=anio,
                mes=mes,
            )
            if res.valido:
                coincidencias.append(res)

    if coincidencias:
        if mod_ctx is None:
            return coincidencias[0]

        propia = next((r for r in coincidencias if r.modulo == mod_ctx), None)
        if propia is not None:
            return propia

        sug = coincidencias[0]
        return ResolucionIngesta(
            modulo=sug.modulo,
            tipo_id=sug.tipo_id,
            destino_dir=sug.destino_dir,
            prefijo_fijo=sug.prefijo_fijo,
            etiqueta=sug.etiqueta,
            valido=False,
            motivo_error=(
                f"Estructura compatible con otro módulo: {_titulo_modulo(sug.modulo)} ({sug.etiqueta}), "
                f"no corresponde a {_titulo_modulo(mod_ctx)}."
            ),
            compatible_otro_modulo=True,
        )

    slug_fallback = mod_ctx or (listar_modulos_ingesta()[0][0] if listar_modulos_ingesta() else "subdiarios_iva")
    return ResolucionIngesta(
        modulo=slug_fallback,
        tipo_id="",
        destino_dir=_resolver_subruta_fallback(slug_fallback),
        prefijo_fijo=None,
        etiqueta="No reconocido",
        valido=False,
        motivo_error=(
            "La estructura del archivo no coincide con ningún insumo de entrada conocido. "
            "Usá 'Asignar destino' si querés ubicarlo manualmente."
        ),
        compatible_otro_modulo=False,
    )


def detectar_subdiario_iva(nombre_original: str, contenido: bytes) -> ResolucionIngesta:
    """Wrapper de conveniencia para invocar el clasificador universal desde `subdiarios_iva`."""
    return detectar_insumo_universal(
        nombre_original=nombre_original,
        contenido=contenido,
        modulo_contexto="subdiarios_iva",
    )
