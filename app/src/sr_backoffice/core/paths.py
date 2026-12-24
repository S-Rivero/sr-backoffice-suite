"""
SR BackOffice Suite — Hub Central de Rutas Dinámicas (core/paths.py)
====================================================================
Resuelve dinámicamente las carpetas físicas de cada módulo a partir de
`app/config/modulos.json` + `app/config/entorno.json` (+ override opcional
`entorno.local.json` y variables de entorno del sistema).

Principio clave:
- El código SIEMPRE consulta por `slug` inmutable (ej. "bancos", "subdiarios").
- Las variables `id`, `nombre` y `orden_gui` pueden cambiar en `modulos.json`
  y toda ruta o dependencia de solo-lectura se actualiza en cascada sin tocar código.
"""

from __future__ import annotations

import json
import os
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

# Anclas físicas del repositorio local (`app/src/sr_backoffice/core/paths.py`)
DIR_CORE = Path(__file__).resolve().parent
DIR_PAQUETE = DIR_CORE.parent
DIR_SRC = DIR_PAQUETE.parent
DIR_APP = Path(__file__).resolve().parents[3]
DIR_SUITE = DIR_APP.parent
DIR_CONFIG = DIR_APP / "config"
DIR_EXAMPLES = DIR_APP / "examples"

if str(DIR_SRC) not in sys.path:
    sys.path.insert(0, str(DIR_SRC))

_CACHE_MODULOS: Optional[Dict[str, Any]] = None
_CACHE_ENTORNO: Optional[Dict[str, str]] = None

CLAVES_ENTORNO_DEFAULT: Dict[str, str] = {
    "SR_DATA_DIR": "",
    "SR_INGESTA_DIR": "",
    "PROV_ARCHIVE_DIR": "",
    "GOLDEN_MASTER_DIR": "",
    "SR_DEMO_MODE": "0",
}


def _leer_dotenv(env_path: Path) -> Dict[str, str]:
    """
    Parser liviano de archivos `.env` sin dependencias externas.
    Ignora comentarios (`#`) y líneas vacías; soporta `CLAVE=valor`,
    prefijo opcional `export ` y comillas simples o dobles.
    """
    ruta = Path(env_path)
    if not ruta.exists() or not ruta.is_file():
        return {}

    valores: Dict[str, str] = {}
    for linea_raw in ruta.read_text(encoding="utf-8-sig").splitlines():
        linea = linea_raw.strip()
        if not linea or linea.startswith("#"):
            continue
        if linea.startswith(("export ", "export\t")):
            linea = linea[6:].strip()
        if "=" not in linea:
            continue
        clave, valor = linea.split("=", 1)
        clave = clave.strip()
        if not clave:
            continue
        valor = valor.strip()
        if len(valor) >= 2 and valor[0] == valor[-1] and valor[0] in ("'", '"'):
            valor = valor[1:-1]
        else:
            # Soportar comentario inline sin comillas (`CLAVE=valor # nota`)
            if " #" in valor:
                valor = valor.split(" #", 1)[0].rstrip()
        valores[clave] = valor.strip()
    return valores


def _resolver_env_path(
    config_dir: Optional[Path] = None,
    env_path: Optional[Path] = None,
) -> Path:
    """Resuelve la ruta del archivo `.env` respetando aislamiento cuando se pasa `config_dir`."""
    if env_path is not None:
        return Path(env_path)
    if config_dir is None:
        return DIR_SUITE / ".env"
    base_cfg = Path(config_dir).resolve()
    candidato_suite = base_cfg.parent.parent / ".env"
    if candidato_suite.exists():
        return candidato_suite
    return base_cfg.parent / ".env"


def _resolver_ruta_relativa(base: Path, valor: str) -> Path:
    p = Path(valor)
    if p.is_absolute():
        return p.resolve()
    return (base / p).resolve()


def cargar_config_modulos(
    config_path: Optional[Path] = None,
    forzar: bool = False,
) -> Dict[str, Any]:
    """Carga `modulos.json` (con caché en memoria salvo `forzar=True` o ruta custom)."""
    global _CACHE_MODULOS
    ruta = Path(config_path) if config_path else (DIR_CONFIG / "modulos.json")
    if config_path is None and not forzar and _CACHE_MODULOS is not None:
        return _CACHE_MODULOS

    if not ruta.exists():
        raise FileNotFoundError(
            f"[ERROR CRÍTICO] No se encontró la configuración de módulos: {ruta}"
        )

    data = json.loads(ruta.read_text(encoding="utf-8"))
    if config_path is None:
        _CACHE_MODULOS = data
    return data


def cargar_entorno_con_origen(
    config_dir: Optional[Path] = None,
    env_path: Optional[Path] = None,
) -> Dict[str, Tuple[str, str]]:
    """
    Carga variables de entorno junto a su origen efectivo, respetando precedencia estricta:
    1° `os.environ` (SO)
    2° `.env` local (`DIR_SUITE/.env` o `env_path`)
    3° `entorno.local.json` (opcional, ignorado en Git)
    4° `entorno.json` (defaults versionables)
    5° `default` (valor por defecto si no fue definida en ninguna capa)

    Devuelve `{clave: (valor, origen)}`.
    """
    base_cfg = Path(config_dir) if config_dir else DIR_CONFIG
    resultado: Dict[str, Tuple[str, str]] = {
        clave: (default_val, "default")
        for clave, default_val in CLAVES_ENTORNO_DEFAULT.items()
    }

    # Capas 4° y 3°: entorno.json -> entorno.local.json
    for nombre in ("entorno.json", "entorno.local.json"):
        archivo = base_cfg / nombre
        if archivo.exists():
            raw = json.loads(archivo.read_text(encoding="utf-8"))
            for k, v in raw.items():
                if k == "comentario":
                    continue
                if isinstance(v, str) and v.strip():
                    resultado[k] = (v.strip(), nombre)

    # Capa 2°: .env local
    ruta_dotenv = _resolver_env_path(config_dir=config_dir, env_path=env_path)
    for k, v in _leer_dotenv(ruta_dotenv).items():
        if v:
            resultado[k] = (v, ".env")

    # Capa 1°: os.environ (SO)
    claves_env = list(dict.fromkeys(list(CLAVES_ENTORNO_DEFAULT.keys()) + list(resultado.keys())))
    for clave in claves_env:
        env_val = os.environ.get(clave, "").strip()
        if env_val:
            resultado[clave] = (env_val, "os.environ")

    return resultado


def cargar_entorno(
    config_dir: Optional[Path] = None,
    forzar: bool = False,
    env_path: Optional[Path] = None,
) -> Dict[str, str]:
    """
    Carga variables de entorno en orden de precedencia:
    1° Variables de entorno del SO (`os.environ`)
    2° `.env` local (`DIR_SUITE/.env` o `env_path`)
    3° `entorno.local.json` (opcional, ignorado en Git)
    4° `entorno.json` (defaults versionables del sandbox)
    """
    global _CACHE_ENTORNO
    usar_cache = config_dir is None and env_path is None
    if usar_cache and not forzar and _CACHE_ENTORNO is not None:
        return _CACHE_ENTORNO

    con_origen = cargar_entorno_con_origen(config_dir=config_dir, env_path=env_path)
    resultado: Dict[str, str] = {
        k: val
        for k, (val, origen) in con_origen.items()
        if origen != "default" and val
    }

    if usar_cache:
        _CACHE_ENTORNO = resultado
    return resultado


def recargar_paths() -> None:
    """Limpia la caché en memoria para reflejar cambios en `modulos.json` o `entorno.json`."""
    global _CACHE_MODULOS, _CACHE_ENTORNO
    _CACHE_MODULOS = None
    _CACHE_ENTORNO = None
    cargar_config_modulos(forzar=True)
    cargar_entorno(forzar=True)


def get_datos_root(
    config_path: Optional[Path] = None,
    entorno_dir: Optional[Path] = None,
) -> Path:
    """Resuelve la carpeta raíz `datos/` (prioriza `SR_DATA_DIR` si está definido)."""
    ent = cargar_entorno(config_dir=entorno_dir)
    if ent.get("SR_DATA_DIR"):
        base_app = (config_path.parent.parent if config_path else DIR_APP)
        return _resolver_ruta_relativa(base_app, ent["SR_DATA_DIR"])

    cfg = cargar_config_modulos(config_path=config_path)
    base_app = (config_path.parent.parent if config_path else DIR_APP)
    return _resolver_ruta_relativa(base_app, cfg.get("raiz_datos", "../datos"))


def construir_nombre_carpeta(
    modulo_cfg: Dict[str, Any],
    patron: str = "{id}_{nombre}",
) -> str:
    """Ensambla el nombre físico de carpeta a partir del patrón configurable."""
    return patron.format(
        id=str(modulo_cfg["id"]),
        nombre=str(modulo_cfg["nombre"]),
    )


def get_module_dir(
    slug: str,
    config_path: Optional[Path] = None,
    entorno_dir: Optional[Path] = None,
) -> Path:
    """Devuelve la ruta física de un módulo a partir de su `slug` inmutable."""
    cfg = cargar_config_modulos(config_path=config_path)
    modulos = cfg.get("modulos", {})
    if slug not in modulos:
        disponibles = ", ".join(sorted(modulos.keys()))
        raise KeyError(
            f"[ERROR CRÍTICO DE RUTA] Módulo desconocido '{slug}'. Disponibles: {disponibles}"
        )
    patron = cfg.get("patron_carpeta", "{id}_{nombre}")
    nombre_carpeta = construir_nombre_carpeta(modulos[slug], patron=patron)
    return get_datos_root(config_path=config_path, entorno_dir=entorno_dir) / nombre_carpeta


def get_sistema_dir(
    config_path: Optional[Path] = None,
    entorno_dir: Optional[Path] = None,
) -> Path:
    """Resuelve la carpeta técnica aislada del sistema (por defecto `datos/99_Sistema_No_Tocar`)."""
    cfg = cargar_config_modulos(config_path=config_path)
    carpeta_sistema = str(cfg.get("carpeta_sistema", "99_Sistema_No_Tocar") or "99_Sistema_No_Tocar").strip()
    return get_datos_root(config_path=config_path, entorno_dir=entorno_dir) / carpeta_sistema


def get_ingesta_global_dir(
    config_path: Optional[Path] = None,
    entorno_dir: Optional[Path] = None,
    crear: bool = True,
) -> Path:
    """
    Resuelve la Bandeja Global de Ingesta:
    1. Si `SR_INGESTA_DIR` está definido en entorno (os.environ / .env / entorno.local.json / entorno.json), usa esa ruta.
    2. Caso contrario, usa `datos/00_Ingesta_Global`.
    Si `crear=True`, crea el directorio si aún no existe.
    """
    ent = cargar_entorno(config_dir=entorno_dir)
    base_app = config_path.parent.parent if config_path else DIR_APP
    if ent.get("SR_INGESTA_DIR"):
        ruta = _resolver_ruta_relativa(base_app, ent["SR_INGESTA_DIR"])
    else:
        ruta = get_datos_root(config_path=config_path, entorno_dir=entorno_dir) / "00_Ingesta_Global"
    if crear:
        ruta.mkdir(parents=True, exist_ok=True)
    return ruta


_PREFIJOS_SUBRUTA_NEUTROS: Tuple[Tuple[str, str], ...] = (
    ("entrada", "1_Entrada"),
    ("resultados", "2_Resultados"),
    ("maestros", "3_Maestros"),
    ("lotes", "1_Entrada_Lotes"),
    ("_maestro", "3_Maestro"),
    ("_duplicados", "3_Revisar/duplicados"),
    ("_error_revision", "3_Revisar/error_revision"),
)


def _traducir_subruta_neutra(sub_norm: str) -> str:
    """
    Traduce prefijos neutros heredados de módulos aún no migrados (`G1.4..G1.7`)
    al esquema numerado Propuesta 1 (`1_Entrada`, `2_Resultados`, `3_Revisar`, etc.).
    """
    for viejo, nuevo in _PREFIJOS_SUBRUTA_NEUTROS:
        if sub_norm == viejo:
            return nuevo
        if sub_norm.startswith(viejo + "/"):
            return nuevo + sub_norm[len(viejo):]
    return sub_norm


def _resolver_subruta_compat(
    base: Path,
    slug: str,
    subruta: str,
    entorno_dir: Optional[Path] = None,
) -> Path:
    """
    Aplica alias declarativos opcionales (`compat_subcarpetas_legacy` en `negocio*.json`)
    y la traducción neutra de prefijos Propuesta 1 para mantener compatibilidad
    con módulos aún no migrados sin hardcodear siglas privadas.
    """
    sub_norm = subruta.replace("\\", "/").strip("/")
    if not sub_norm:
        return base

    mapa_slug: Dict[str, str] = {}
    try:
        from sr_backoffice.core.config_negocio import cargar_negocio

        cfg_neg = cargar_negocio(config_dir=entorno_dir)
        raw_compat = cfg_neg.get("compat_subcarpetas_legacy", {})
        if isinstance(raw_compat, dict):
            raw_slug = raw_compat.get(slug, {})
            if isinstance(raw_slug, dict):
                mapa_slug = {
                    str(k).replace("\\", "/").strip("/"): str(v).replace("\\", "/").strip("/")
                    for k, v in raw_slug.items()
                    if k and v
                }
    except Exception:
        mapa_slug = {}

    for old_sub, new_sub in mapa_slug.items():
        if sub_norm == old_sub or sub_norm.startswith(old_sub + "/"):
            resto = sub_norm[len(old_sub):]
            new_trad = _traducir_subruta_neutra(new_sub)
            old_trad = _traducir_subruta_neutra(old_sub)
            candidato_nuevo = base / Path(new_trad + resto)
            candidato_viejo = base / Path(old_trad + resto)
            if (base / Path(new_trad)).exists():
                return candidato_nuevo
            if (base / Path(old_trad)).exists():
                return candidato_viejo
            return candidato_nuevo

    return base / Path(_traducir_subruta_neutra(sub_norm))


def get_path(
    slug: str,
    subruta: str = "",
    config_path: Optional[Path] = None,
    entorno_dir: Optional[Path] = None,
) -> Path:
    """
    Resuelve una ruta dentro de un módulo por su `slug` inmutable.
    Ejemplo: `get_path("subdiarios_iva", "1_Entrada/erp")`

    Toda subruta bajo `_cache` se redirige automáticamente al directorio técnico aislado
    `datos/<carpeta_sistema>/_cache/<slug>/...` para mantener limpias las carpetas de usuario.
    """
    base = get_module_dir(slug, config_path=config_path, entorno_dir=entorno_dir)
    if not subruta:
        return base
    sub_norm = subruta.replace("\\", "/").strip("/")
    if sub_norm == "_cache" or sub_norm.startswith("_cache/"):
        resto = sub_norm[len("_cache"):].lstrip("/")
        cache_base = get_sistema_dir(config_path=config_path, entorno_dir=entorno_dir) / "_cache" / slug
        return (cache_base / Path(resto)) if resto else cache_base
    return _resolver_subruta_compat(base, slug, subruta, entorno_dir=entorno_dir)


def get_external_path(
    clave: str,
    config_dir: Optional[Path] = None,
) -> Path:
    """Resuelve una ruta externa configurable (ej. `PROV_ARCHIVE_DIR`, `GOLDEN_MASTER_DIR`)."""
    ent = cargar_entorno(config_dir=config_dir)
    if clave not in ent or not ent[clave]:
        raise KeyError(
            f"[ERROR CRÍTICO DE ENTORNO] Variable de ruta '{clave}' no configurada en entorno.json ni en el SO."
        )
    base_app = (Path(config_dir).parent if config_dir else DIR_APP)
    return _resolver_ruta_relativa(base_app, ent[clave])


def get_dependencias_modulo(
    slug: str,
    config_path: Optional[Path] = None,
    entorno_dir: Optional[Path] = None,
) -> List[Dict[str, Any]]:
    """Resuelve en cascada todas las rutas de solo-lectura declaradas por un módulo."""
    cfg = cargar_config_modulos(config_path=config_path)
    mod = cfg["modulos"][slug]
    resueltas = []
    for dep in mod.get("dependencias_lectura", []):
        dep_slug = dep["modulo"]
        dep_sub = dep.get("subcarpeta", "")
        resueltas.append({
            "modulo": dep_slug,
            "subcarpeta": dep_sub,
            "ruta": get_path(dep_slug, dep_sub, config_path=config_path, entorno_dir=entorno_dir),
        })
    return resueltas


def listar_modulos(
    orden: str = "id",
    solo_habilitados: bool = False,
    config_path: Optional[Path] = None,
    entorno_dir: Optional[Path] = None,
) -> List[Dict[str, Any]]:
    """
    Lista todos los módulos ordenados por `'id'` (posición de carpeta) o `'gui'` (`orden_gui`).
    """
    cfg = cargar_config_modulos(config_path=config_path)
    patron = cfg.get("patron_carpeta", "{id}_{nombre}")
    raiz = get_datos_root(config_path=config_path, entorno_dir=entorno_dir)

    items = []
    for slug, info in cfg.get("modulos", {}).items():
        if solo_habilitados and not info.get("habilitado", True):
            continue
        carpeta = construir_nombre_carpeta(info, patron=patron)
        items.append({
            "slug": slug,
            "id": str(info["id"]),
            "id_num": int(str(info["id"])),
            "nombre": str(info["nombre"]),
            "carpeta": carpeta,
            "ruta": raiz / carpeta,
            "orden_gui": int(info.get("orden_gui", int(str(info["id"])))),
            "tab_gui": info.get("tab_gui", info.get("titulo_gui", info["nombre"])),
            "titulo_gui": info.get("titulo_gui", info["nombre"]),
            "icono_gui": info.get("icono_gui", "folder"),
            "habilitado": bool(info.get("habilitado", True)),
        })

    if orden == "gui":
        items.sort(key=lambda x: (x["orden_gui"], x["id_num"], x["slug"]))
    else:
        items.sort(key=lambda x: (x["id_num"], x["slug"]))
    return items


if __name__ == "__main__":
    cfg_main = cargar_config_modulos()
    print(f"=== SR BackOffice Suite — Rutas Resueltas ===")
    print(f"Raíz Suite : {DIR_SUITE}")
    print(f"Raíz Datos : {get_datos_root()}")
    print(f"Sistema    : {get_sistema_dir()}")
    print(f"Prov Arch. : {get_external_path('PROV_ARCHIVE_DIR')}")
    print(f"Golden Mst : {get_external_path('GOLDEN_MASTER_DIR')}\n")
    for m in listar_modulos(orden="id"):
        estado = "OK" if m["ruta"].exists() else "PENDIENTE"
        subs = cfg_main["modulos"][m["slug"]].get("subcarpetas", [])
        print(f"  [{m['id']}] {m['slug']:<22} -> {m['carpeta']:<30} (GUI #{m['orden_gui']}) [{estado}]")
        if subs:
            print(f"       ↳ subcarpetas: {', '.join(subs)}")
        print(f"       ↳ cache: {get_path(m['slug'], '_cache')}")
        for dep in get_dependencias_modulo(m["slug"]):
            print(f"       ↳ lee (solo-lectura): {dep['ruta']}")
